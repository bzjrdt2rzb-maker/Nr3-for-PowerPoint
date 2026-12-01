/*
 * Speicherung im Browser des Moderators (IndexedDB).
 *   presentations: { id, title, theme, slides, createdAt, updatedAt }
 *   live:          { id, code, slideIndex, locked, reveal, responses }   – Ergebnisse, getrennt vom Editor
 *   images:        { ref, blob }                                          – ref = "idb:<sha256>"
 */
'use strict';

const SLIDE_TYPES = ['content', 'image', 'choice', 'scale', 'wordcloud', 'open', 'qa'];
const INTERACTIVE = ['choice', 'scale', 'wordcloud', 'open', 'qa'];
const CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

const Store = (() => {
  let dbPromise = null;
  const channel = 'BroadcastChannel' in window ? new BroadcastChannel('nr3') : null;

  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        const req = indexedDB.open('nr3', 1);
        req.onupgradeneeded = () => {
          const d = req.result;
          d.createObjectStore('presentations', { keyPath: 'id' });
          d.createObjectStore('live', { keyPath: 'id' });
          d.createObjectStore('images', { keyPath: 'ref' });
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(new Error('Browser-Speicher nicht verfügbar (privates Fenster?).'));
      });
    }
    return dbPromise;
  }

  async function tx(store, mode, fn) {
    const d = await db();
    return new Promise((resolve, reject) => {
      const t = d.transaction(store, mode);
      const s = t.objectStore(store);
      let result;
      Promise.resolve(fn(s)).then(r => { result = r; });
      t.oncomplete = () => resolve(result);
      t.onerror = () => reject(t.error);
      t.onabort = () => reject(t.error || new Error('Speichern fehlgeschlagen (Speicher voll?)'));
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

  async function create(title, slides) {
    const p = normalize({
      id: randomId(12),
      title: (title || '').trim() || 'Neue Präsentation',
      theme: 'light',
      createdAt: Date.now(),
      slides: slides || [
        { type: 'content', title: (title || '').trim() || 'Willkommen!', text: 'Macht mit: Handy zücken und QR-Code scannen.' },
        { type: 'choice', title: 'Wie geht es euch heute?', options: ['Super', 'Gut', 'Geht so', 'Brauche Kaffee'] },
        { type: 'wordcloud', title: 'Was erwartet ihr von diesem Termin?' },
      ],
    });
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
    return create(p.title + ' (Kopie)', p.slides.map(s => Object.assign({}, s, { id: newSlideId() }))).then(c => { c.theme = p.theme; return save(c); });
  }

  // ---------------- Live-Daten / Ergebnisse ----------------
  async function getLive(id) {
    const l = await tx('live', 'readonly', s => req(s.get(id)));
    return Object.assign({ id, code: '', slideIndex: 0, locked: {}, reveal: {}, responses: {} }, l || {});
  }
  const saveLive = l => tx('live', 'readwrite', s => req(s.put(JSON.parse(JSON.stringify(l)))));

  // ---------------- Bilder ----------------
  const urls = new Map();
  async function putImage(blob) {
    const buf = await blob.arrayBuffer();
    const hash = Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', buf)).slice(0, 12), b => b.toString(16).padStart(2, '0')).join('');
    const ref = 'idb:' + hash;
    await tx('images', 'readwrite', s => req(s.put({ ref, blob })));
    if (!urls.has(ref)) urls.set(ref, URL.createObjectURL(blob));
    return ref;
  }
  async function loadImages(refs) {
    const missing = [...new Set(refs.filter(r => r && r.startsWith('idb:') && !urls.has(r)))];
    if (!missing.length) return;
    await tx('images', 'readonly', async s => {
      for (const ref of missing) {
        const rec = await req(s.get(ref));
        if (rec) urls.set(ref, URL.createObjectURL(rec.blob));
      }
    });
  }
  const preload = p => loadImages(p.slides.map(s => s.image));
  async function getImageBlob(ref) { const r = await tx('images', 'readonly', s => req(s.get(ref))); return r ? r.blob : null; }

  async function gcImages() {
    const used = new Set();
    for (const p of await list()) for (const s of p.slides || []) if (s.image) used.add(s.image);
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
    for (const s of p.slides) if (s.image && !images[s.image]) {
      const b = await getImageBlob(s.image);
      if (b) images[s.image] = await blobToDataUrl(b);
    }
    return new Blob([JSON.stringify({ format: 'nr3', version: 1, presentation: p, images })], { type: 'application/json' });
  }

  async function importFile(file) {
    let data;
    try { data = JSON.parse(await file.text()); } catch { throw new Error('Keine gültige Nr3-Datei.'); }
    if (!data || data.format !== 'nr3' || !data.presentation) throw new Error('Keine gültige Nr3-Datei.');
    const map = {};
    for (const [ref, dataUrl] of Object.entries(data.images || {})) {
      const blob = await (await fetch(dataUrl)).blob();
      map[ref] = await putImage(blob);
    }
    const src = data.presentation;
    const slides = (src.slides || []).map(s => Object.assign({}, s, { id: newSlideId(), image: s.image ? (map[s.image] || '') : '' }));
    const p = await create(src.title, slides);
    p.theme = src.theme || 'light';
    return save(p);
  }

  return { list, get, save, create, remove, duplicate, getLive, saveLive, putImage, loadImages, preload, exportFile, importFile, urls, channel };
})();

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
  if (type === 'scale') { slide.max = clampInt(s.max, 3, 10, 5); slide.minLabel = str(s.minLabel, 60); slide.maxLabel = str(s.maxLabel, 60); }
  if (type === 'wordcloud') slide.maxWords = clampInt(s.maxWords, 1, 5, 3);
  if (type === 'open') slide.maxEntries = clampInt(s.maxEntries, 1, 10, 3);
  if (INTERACTIVE.includes(type)) slide.hideResults = !!s.hideResults;
  return slide;
}

function normalize(p) {
  p.slides = (p.slides || []).map(sanitizeSlide);
  p.theme = ['light', 'dark', 'blue', 'green'].includes(p.theme) ? p.theme : 'light';
  return p;
}
