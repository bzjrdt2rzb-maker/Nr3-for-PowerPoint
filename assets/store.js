/*
 * Speicherung im Browser des Moderators (IndexedDB).
 *   presentations: { id, title, theme, slides, createdAt, updatedAt }
 *   live:          { id, code, slideIndex, locked, reveal, responses }   – Ergebnisse, getrennt vom Editor
 *   images:        { ref, blob }                                          – ref = "idb:<sha256>"
 */
'use strict';

const SLIDE_TYPES = ['content', 'image', 'canvas', 'join', 'choice', 'scale', 'wordcloud', 'open', 'qa', 'quiz', 'leaderboard'];
const INTERACTIVE = ['choice', 'scale', 'wordcloud', 'open', 'qa', 'quiz'];
const CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

const Store = (() => {
  let dbPromise = null;
  const channel = 'BroadcastChannel' in window ? new BroadcastChannel('nr3') : null;

  // Fehler mit Fehlercode (siehe ERROR_CODES in common.js)
  const coded = (code, msg, name) => Object.assign(new Error(msg), { code }, name ? { name } : {});
  const wrapErr = (e, code, msg) => coded(e && e.name === 'QuotaExceededError' ? 'E114' : code, (e && e.message) || msg, e && e.name);
  const HANG = 'Der Browser-Speicher antwortet nicht. Vermutlich hält ein anderes Nr3-Fenster ihn noch fest – bitte andere Nr3-Fenster/Tabs schließen und diese Seite neu laden.';

  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (!window.indexedDB) { reject(coded('E110', 'Dieser Browser erlaubt keinen Speicher für Webseiten (privater Modus oder Einstellungen). Bitte in einem normalen Browserfenster öffnen.')); return; }
        let req;
        try { req = indexedDB.open('nr3', 1); } catch (e) { reject(coded('E110', 'Browser-Speicher nicht verfügbar: ' + e.message)); return; }
        // Safari hängt hier gelegentlich ohne jede Rückmeldung – dann nicht ewig warten
        const dog = setTimeout(() => reject(coded('E112', HANG)), 10000);
        req.onblocked = () => { clearTimeout(dog); reject(coded('E111', 'Der Browser-Speicher ist gerade blockiert. Bitte andere Nr3-Tabs schließen und neu laden.')); };
        req.onupgradeneeded = () => {
          const d = req.result;
          d.createObjectStore('presentations', { keyPath: 'id' });
          d.createObjectStore('live', { keyPath: 'id' });
          d.createObjectStore('images', { keyPath: 'ref' });
        };
        req.onsuccess = () => {
          clearTimeout(dog);
          const d = req.result;
          // Verbindung verloren (z. B. iPad nach Standby) → beim nächsten Zugriff neu öffnen
          d.onclose = () => { dbPromise = null; };
          d.onversionchange = () => { try { d.close(); } catch { /* egal */ } dbPromise = null; };
          resolve(d);
        };
        req.onerror = () => { clearTimeout(dog); reject(coded('E110', 'Browser-Speicher nicht verfügbar (privates Fenster?). ' + ((req.error && req.error.message) || ''))); };
      });
      dbPromise.catch(() => { dbPromise = null; });
    }
    return dbPromise;
  }

  async function tx(store, mode, fn, retried) {
    const d = await db();
    let t;
    try { t = d.transaction(store, mode); } catch (e) {
      // Verbindung inzwischen geschlossen: einmal neu öffnen
      dbPromise = null;
      if (!retried) return tx(store, mode, fn, true);
      throw coded('E110', 'Browser-Speicher nicht verfügbar: ' + e.message);
    }
    return new Promise((resolve, reject) => {
      let result, done = false;
      const finish = (f, v) => { if (!done) { done = true; clearTimeout(dog); f(v); } };
      // Hängt ein Vorgang (z. B. weil eine gerade verlassene Seite ihn festhält), nicht ewig warten
      const dog = setTimeout(() => finish(reject, coded('E112', HANG)), 15000);
      const s = t.objectStore(store);
      Promise.resolve(fn(s)).then(r => { result = r; }, () => { /* meldet onerror */ });
      t.oncomplete = () => finish(resolve, result);
      t.onerror = () => finish(reject, wrapErr(t.error, 'E113', 'Speichern fehlgeschlagen'));
      t.onabort = () => finish(reject, wrapErr(t.error, 'E113', 'Speichern fehlgeschlagen (Speicher voll?)'));
    });
  }
  const req = r => new Promise((resolve, reject) => { r.onsuccess = () => resolve(r.result); r.onerror = () => reject(r.error); });

  // ---------------- Präsentationen ----------------
  const list = () => tx('presentations', 'readonly', s => req(s.getAll())).then(a => a.sort((x, y) => (y.updatedAt || 0) - (x.updatedAt || 0)));
  const get = id => tx('presentations', 'readonly', s => req(s.get(id))).then(p => p ? normalize(p) : null);

  async function save(p) {
    p.updatedAt = Date.now();
    await tx('presentations', 'readwrite', s => req(s.put(JSON.parse(JSON.stringify(p)))));
    if (channel) channel.postMessage({ t: 'saved', id: p.id });
    return p;
  }

  /** extra: { design, theme, surveyMode } */
  async function create(title, slides, extra) {
    const p = normalize(Object.assign({
      id: randomId(12),
      title: (title || '').trim() || 'Neue Präsentation',
      theme: 'light',
      createdAt: Date.now(),
      slides: slides || [
        { type: 'content', title: (title || '').trim() || 'Willkommen!', text: 'Macht mit: Handy zücken und QR-Code scannen.' },
        { type: 'choice', title: 'Wie geht es euch heute?', options: ['Super', 'Gut', 'Geht so', 'Brauche Kaffee'] },
        { type: 'wordcloud', title: 'Was erwartet ihr von diesem Termin?' },
      ],
    }, extra || {}));
    return save(p);
  }

  async function remove(id) {
    await tx('presentations', 'readwrite', s => req(s.delete(id)));
    await tx('live', 'readwrite', s => req(s.delete(id)));
    await gcImages();
    if (channel) channel.postMessage({ t: 'deleted', id });
  }

  async function duplicate(id) {
    const p = await get(id);
    if (!p) return null;
    return create(p.title + ' (Kopie)', p.slides.map(s => Object.assign({}, s, { id: newSlideId() })), { theme: p.theme, design: p.design, surveyMode: p.surveyMode });
  }

  // ---------------- Live-Daten / Ergebnisse ----------------
  async function getLive(id) {
    const l = await tx('live', 'readonly', s => req(s.get(id)));
    return Object.assign({ id, code: '', slideIndex: 0, locked: {}, reveal: {}, responses: {}, quiz: {}, names: {} }, l || {});
  }
  const saveLive = l => tx('live', 'readwrite', s => req(s.put(JSON.parse(JSON.stringify(l)))));

  /** Fester Raumcode pro Präsentation – wird beim ersten Bedarf angelegt (auch schon vor dem Präsentieren) */
  async function ensureRoomCode(id) {
    const l = await getLive(id);
    if (!l.code) { l.code = makeRoomCode(); await saveLive(l); }
    return l.code;
  }

  // ---------------- Bilder ----------------
  const urls = new Map();
  /** Speichert ein Bild (Blob, ArrayBuffer oder Uint8Array) und liefert eine Referenz "idb:<hash>". */
  async function putImage(data, type) {
    let buf;
    if (data instanceof Blob) { type = type || data.type; buf = await (data.arrayBuffer ? data.arrayBuffer() : new Response(data).arrayBuffer()); }
    else if (data instanceof ArrayBuffer) buf = data.slice(0);
    else buf = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength);
    type = type || 'image/png';
    const ref = 'idb:' + (await hashBytes(buf));
    // Als ArrayBuffer speichern – Blobs lehnt Safari in manchen Modi ab
    await tx('images', 'readwrite', s => req(s.put({ ref, type, data: buf })));
    if (!urls.has(ref)) urls.set(ref, URL.createObjectURL(new Blob([buf], { type })));
    return ref;
  }
  const recordBlob = rec => (rec.blob ? rec.blob : new Blob([rec.data], { type: rec.type || 'image/png' }));
  async function loadImages(refs) {
    const missing = [...new Set(refs.filter(r => r && r.startsWith('idb:') && !urls.has(r)))];
    if (!missing.length) return;
    await tx('images', 'readonly', async s => {
      for (const ref of missing) {
        const rec = await req(s.get(ref));
        if (rec) urls.set(ref, URL.createObjectURL(recordBlob(rec)));
      }
    });
  }
  const preload = p => loadImages(presRefs(p));
  async function getImageBlob(ref) { const r = await tx('images', 'readonly', s => req(s.get(ref))); return r ? recordBlob(r) : null; }

  async function gcImages() {
    const used = new Set();
    for (const p of await list()) for (const r of presRefs(p)) used.add(r);
    await tx('images', 'readwrite', async s => {
      const keys = await req(s.getAllKeys());
      for (const k of keys) if (!used.has(k)) s.delete(k);
    });
  }

  // ---------------- Datei-Export / -Import (Sicherung, anderer Rechner) ----------------
  const blobToDataUrl = b => new Promise((resolve, reject) => { const r = new FileReader(); r.onload = () => resolve(r.result); r.onerror = reject; r.readAsDataURL(b); });

  async function exportFile(id) {
    const p = await get(id);
    const images = {};
    for (const ref of new Set(presRefs(p))) {
      const b = await getImageBlob(ref);
      if (b) images[ref] = await blobToDataUrl(b);
    }
    return new Blob([JSON.stringify({ format: 'nr3', version: 1, presentation: p, images })], { type: 'application/json' });
  }

  async function importFile(file) {
    let data;
    try { data = JSON.parse(await file.text()); } catch { throw new Error('Keine gültige Nr3-Datei.'); }
    if (!data || data.format !== 'nr3' || !data.presentation) throw new Error('Keine gültige Nr3-Datei.');
    const map = {};
    for (const [ref, dataUrl] of Object.entries(data.images || {})) {
      const m = /^data:([^;,]+)?(;base64)?,(.*)$/.exec(dataUrl);
      if (!m) continue;
      const bin = m[2] ? atob(m[3]) : decodeURIComponent(m[3]);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      map[ref] = await putImage(bytes, m[1] || 'image/png');
    }
    const src = data.presentation;
    const slides = (src.slides || []).map(s => remapRefs(Object.assign({}, s, { id: newSlideId() }), map));
    const design = src.design ? remapRefs(JSON.parse(JSON.stringify(src.design)), map) : null;
    return create(src.title, slides, { theme: src.theme || 'light', design, surveyMode: !!src.surveyMode });
  }

  return { list, get, save, create, remove, duplicate, getLive, saveLive, ensureRoomCode, putImage, loadImages, preload, exportFile, importFile, gcImages, urls, channel };
})();

/** Alle Bild-Referenzen einer Präsentation (Folien + Design) */
function presRefs(p) { return (p.slides || []).flatMap(slideRefs).concat(p.design ? slideRefs(p.design) : []); }

/** Alle Bild-Referenzen einer Folie */
function slideRefs(s) {
  const out = [];
  if (!s) return out;
  if (s.image) out.push(s.image);
  if (s.bg && s.bg.image) out.push(s.bg.image);
  for (const it of Array.isArray(s.items) ? s.items : []) { if (it && it.src) out.push(it.src); if (it && it.fillImage) out.push(it.fillImage); }
  return out.filter(r => typeof r === 'string' && r.startsWith('idb:'));
}
function remapRefs(s, map) {
  const m = r => (r ? map[r] || '' : '');
  if (s.image) s.image = m(s.image);
  if (s.bg && s.bg.image) s.bg = Object.assign({}, s.bg, { image: m(s.bg.image) });
  if (Array.isArray(s.items)) s.items = s.items.map(it => Object.assign({}, it, it.src ? { src: m(it.src) } : {}, it.fillImage ? { fillImage: m(it.fillImage) } : {})).filter(it => it.kind !== 'image' || it.src);
  return s;
}

/** Kurzer Inhalts-Hash (SHA-256, Fallback FNV-1a falls crypto.subtle fehlt, z. B. ohne HTTPS) */
async function hashBytes(buf) {
  const hex = a => Array.from(a, b => b.toString(16).padStart(2, '0')).join('');
  try {
    if (window.crypto && crypto.subtle) return hex(new Uint8Array(await crypto.subtle.digest('SHA-256', buf)).slice(0, 12));
  } catch { /* Fallback */ }
  const u8 = new Uint8Array(buf);
  let h1 = 0x811c9dc5, h2 = 0x01000193 ^ u8.length;
  for (let i = 0; i < u8.length; i++) { h1 = Math.imul(h1 ^ u8[i], 16777619); h2 = Math.imul(h2 ^ u8[i], 2246822519); }
  return ((h1 >>> 0).toString(16).padStart(8, '0') + (h2 >>> 0).toString(16).padStart(8, '0') + u8.length.toString(16).padStart(8, '0')).slice(0, 24);
}

function imgSrc(ref) {
  if (!ref) return '';
  if (ref.startsWith('idb:')) return Store.urls.get(ref) || '';
  return '';
}

function randomId(n) {
  const a = new Uint8Array(n);
  crypto.getRandomValues(a);
  return Array.from(a, b => 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'[b % 62]).join('');
}

function makeRoomCode() {
  const a = new Uint8Array(4);
  crypto.getRandomValues(a);
  return Array.from(a, b => CODE_CHARS[b % CODE_CHARS.length]).join('');
}

// ---------------------------------------------------------------------------
// Datenmodell (wie zuvor im Server)
// ---------------------------------------------------------------------------

const str = (v, max = 2000) => (typeof v === 'string' ? v : v == null ? '' : String(v)).slice(0, max);
const clampInt = (v, min, max, def) => { const n = parseInt(v, 10); return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : def; };

function sanitizeSlide(s) {
  const type = SLIDE_TYPES.includes(s && s.type) ? s.type : 'content';
  const slide = {
    id: typeof s.id === 'string' && /^[A-Za-z0-9]{4,20}$/.test(s.id) ? s.id : newSlideId(),
    type, title: str(s.title, 300), text: str(s.text, 4000),
    image: typeof s.image === 'string' && /^idb:[0-9a-f]{8,64}$/.test(s.image) ? s.image : '',
    notes: str(s.notes, 4000),
  };
  if (type === 'choice') {
    slide.options = (Array.isArray(s.options) ? s.options : []).slice(0, 12).map(o => str(o, 120));
    if (!slide.options.length) slide.options = ['Option A', 'Option B'];
    slide.multiple = !!s.multiple;
    slide.chart = ['bars', 'donut'].includes(s.chart) ? s.chart : 'bars';
  }
  if (type === 'quiz') {
    slide.options = (Array.isArray(s.options) ? s.options : []).slice(0, 6).map(o => str(o, 80));
    while (slide.options.length < 2) slide.options.push('Antwort ' + (slide.options.length + 1));
    slide.correct = clampInt(s.correct, 0, slide.options.length - 1, 0);
    slide.time = clampInt(s.time, 5, 120, 20);
  }
  if (type === 'scale') { slide.max = clampInt(s.max, 3, 10, 5); slide.minLabel = str(s.minLabel, 60); slide.maxLabel = str(s.maxLabel, 60); }
  if (type === 'wordcloud') slide.maxWords = clampInt(s.maxWords, 1, 5, 3);
  if (type === 'open') slide.maxEntries = clampInt(s.maxEntries, 1, 10, 3);
  if (INTERACTIVE.includes(type)) slide.hideResults = !!s.hideResults;
  if (s.box && typeof s.box === 'object' && !['canvas', 'image'].includes(type)) {
    // vom Nutzer verschobene Bereiche (Prozent der Folie)
    const num = (v, lo, hi) => (typeof v === 'number' && isFinite(v) ? Math.min(hi, Math.max(lo, Math.round(v * 100) / 100)) : null);
    const rect = r => {
      if (!r || typeof r !== 'object') return null;
      const x = num(r.x, -20, 100), y = num(r.y, -20, 100), w = num(r.w, 3, 120), h = num(r.h, 3, 120);
      return [x, y, w, h].includes(null) ? null : { x, y, w, h };
    };
    const box = {};
    const t = rect(s.box.title), b = rect(s.box.body);
    if (t) box.title = t;
    if (b) box.body = b;
    const j = s.box.join;
    if (j && typeof j === 'object' && num(j.x, -20, 100) !== null && num(j.y, -20, 100) !== null) box.join = { x: num(j.x, -20, 100), y: num(j.y, -20, 100), f: num(j.f, 0.4, 3) || 1 };
    if (Object.keys(box).length) slide.box = box;
  }
  if (type === 'canvas') {
    if (typeof Canvas !== 'undefined') Canvas.sanitizeSlideData(s, slide);
    else { slide.aspect = s.aspect; slide.bg = s.bg; slide.items = Array.isArray(s.items) ? s.items : []; }
  }
  return slide;
}

function normalize(p) {
  p.slides = (p.slides || []).map(sanitizeSlide);
  if (p.design && typeof Canvas !== 'undefined') p.design = Canvas.sanitizeDesign(p.design);
  if (!p.design || typeof p.design !== 'object') delete p.design;
  const themes = ['light', 'dark', 'blue', 'green'].concat(p.design ? ['design'] : []);
  p.theme = themes.includes(p.theme) ? p.theme : 'light';
  p.surveyMode = !!p.surveyMode;
  return p;
}

/** Design der Präsentation, falls als Design gewählt */
const designOf = p => (p && p.theme === 'design' && p.design ? p.design : null);
