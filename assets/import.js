/*
 * Import von Präsentationen – komplett im Browser, nichts wird hochgeladen.
 *   .pdf  → jede Seite wird als Bild übernommen (originalgetreu; in PowerPoint "Speichern unter → PDF")
 *   .pptx → Titel, Texte, Tabellen, Bilder und Notizen werden als bearbeitbare Folien übernommen
 *   Bilder → je ein Bild pro Folie
 */
'use strict';

const PPT_RE = /\.(pptx|pptm|ppsx|ppsm|potx)$/i;
const PDF_RE = /\.pdf$/i;
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const IMPORT_ACCEPT = ['.pptx', '.pptm', '.ppsx', '.ppsm', '.pdf', '.key', '.ppt', PPTX_MIME, 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
  'application/vnd.ms-powerpoint', 'application/pdf', 'image/png', 'image/jpeg', 'image/gif', 'image/webp'].join(',');
const isPowerPoint = f => PPT_RE.test(f.name || '') || /presentationml|ms-powerpoint\.presentation\.macro/.test(f.type || '');
const isPdf = f => PDF_RE.test(f.name || '') || f.type === 'application/pdf';
const isImage = f => /^image\/(png|jpeg|gif|webp)$/.test(f.type || '') || /\.(png|jpe?g|gif|webp)$/i.test(f.name || '');
const imageType = f => (/^image\//.test(f.type || '') ? f.type : ({ png: 'image/png', gif: 'image/gif', webp: 'image/webp' }[(f.name || '').split('.').pop().toLowerCase()] || 'image/jpeg'));

// ---------------------------------------------------------------------------
// ZIP lesen (PPTX ist ein ZIP-Archiv)
// ---------------------------------------------------------------------------

async function inflateRaw(data) {
  // fflate (reines JavaScript) funktioniert in allen Browsern, auch älteren Safari-Versionen
  if (window.fflate) return window.fflate.inflateSync(data);
  const ds = new DecompressionStream('deflate-raw');
  const stream = new Blob([data]).stream().pipeThrough(ds);
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

function readZip(buf) {
  const u8 = new Uint8Array(buf);
  const dv = new DataView(buf);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Die Datei ist beschädigt oder keine .pptx-Datei.');
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const entries = new Map();
  const dec = new TextDecoder();
  for (let i = 0; i < count; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true);
    const compSize = dv.getUint32(p + 20, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOffset = dv.getUint32(p + 42, true);
    entries.set(dec.decode(u8.subarray(p + 46, p + 46 + nameLen)), { method, compSize, localOffset });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return {
    async read(name) {
      const e = entries.get(name);
      if (!e) return null;
      const lo = e.localOffset;
      if (dv.getUint32(lo, true) !== 0x04034b50) return null;
      const start = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      const data = u8.subarray(start, start + e.compSize);
      if (e.method === 0) return data;
      if (e.method === 8) return inflateRaw(data);
      return null;
    },
    async text(name) { const d = await this.read(name); return d ? dec.decode(d) : null; },
  };
}

// ---------------------------------------------------------------------------
// PPTX-Inhalte lesen
// ---------------------------------------------------------------------------

const xmlDecode = s => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, x) => String.fromCodePoint(parseInt(x, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d))
  .replace(/&amp;/g, '&');
const xmlAttr = (tag, name) => { const m = tag.match(new RegExp(`\\s${name}="([^"]*)"`)); return m ? xmlDecode(m[1]) : null; };

function posixJoin(base, rel) {
  if (rel.startsWith('/')) return rel.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of rel.split('/')) {
    if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

async function readRels(zip, file) {
  const dir = file.split('/').slice(0, -1).join('/');
  const relFile = (dir ? dir + '/' : '') + '_rels/' + file.split('/').pop() + '.rels';
  const xml = (await zip.text(relFile)) || '';
  const out = new Map();
  for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = xmlAttr(m[0], 'Id'), target = xmlAttr(m[0], 'Target');
    if (id && target && xmlAttr(m[0], 'TargetMode') !== 'External') out.set(id, { target: posixJoin(file, target), type: xmlAttr(m[0], 'Type') || '' });
  }
  return out;
}

function pptParagraphs(spXml) {
  const body = spXml.match(/<p:txBody>([\s\S]*?)<\/p:txBody>/);
  if (!body) return [];
  const out = [];
  for (const pm of body[1].matchAll(/<a:p>([\s\S]*?)<\/a:p>|<a:p\s[^>]*>([\s\S]*?)<\/a:p>/g)) {
    const inner = pm[1] != null ? pm[1] : pm[2];
    let text = '';
    for (const t of inner.matchAll(/<a:t>([\s\S]*?)<\/a:t>|<a:t\s[^>]*>([\s\S]*?)<\/a:t>|<a:br\b[^>]*\/>/g)) {
      text += t[0].startsWith('<a:br') ? ' ' : xmlDecode(t[1] != null ? t[1] : t[2]);
    }
    text = text.replace(/\s+/g, ' ').trim();
    if (text) out.push(text);
  }
  return out;
}

function pptPlaceholder(spXml) {
  const ph = spXml.match(/<p:ph\b[^>]*>/);
  return ph ? (xmlAttr(ph[0], 'type') || 'body') : null;
}

async function parsePptxSlide(zip, file) {
  const xml = (await zip.text(file)) || '';
  const root = (xml.match(/<p:sld\b[^>]*>/) || [''])[0];
  const rels = await readRels(zip, file);
  let title = '';
  const lines = [];
  for (const m of xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
    const type = pptPlaceholder(m[0]);
    if (['sldNum', 'dt', 'ftr', 'hdr'].includes(type)) continue;
    const paras = pptParagraphs(m[0]);
    if (!paras.length) continue;
    if ((type === 'title' || type === 'ctrTitle') && !title) { title = paras.join(' '); continue; }
    if (lines.length) lines.push('');
    if (type === 'body' || type === 'obj') paras.forEach(p => lines.push('- ' + p)); else lines.push(...paras);
  }
  for (const m of xml.matchAll(/<a:tbl>[\s\S]*?<\/a:tbl>/g)) {
    for (const row of m[0].matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/g)) {
      const cells = [...row[0].matchAll(/<a:tc\b[\s\S]*?<\/a:tc>/g)].map(c => pptParagraphs('<p:txBody>' + c[0] + '</p:txBody>').join(' '));
      if (cells.some(Boolean)) lines.push('- ' + cells.join(' | '));
    }
  }
  const pictures = [];
  for (const m of xml.matchAll(/<a:blip\b[^>]*r:embed="([^"]+)"/g)) {
    const r = rels.get(m[1]);
    if (r && /\.(png|jpe?g|gif)$/i.test(r.target)) pictures.push(r.target);
  }
  let notes = '';
  for (const r of rels.values()) {
    if (!/\/notesSlide$/.test(r.type)) continue;
    const nx = (await zip.text(r.target)) || '';
    notes = [...nx.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)].filter(m => pptPlaceholder(m[0]) === 'body').map(m => pptParagraphs(m[0]).join('\n')).filter(Boolean).join('\n').trim();
  }
  return { hidden: xmlAttr(root, 'show') === '0', title, text: lines.join('\n').replace(/\n{3,}/g, '\n\n').trim(), pictures, notes };
}

async function importPptx(file, progress) {
  const zip = readZip(file.buf);
  const presFile = 'ppt/presentation.xml';
  const pres = await zip.text(presFile);
  if (!pres) throw new Error('Die Datei ist beschädigt oder keine .pptx-Datei.');
  const rels = await readRels(zip, presFile);
  const ids = [...pres.matchAll(/<p:sldId\b[^>]*>/g)].map(m => rels.get(xmlAttr(m[0], 'r:id'))).filter(Boolean);
  const slides = [];
  for (let i = 0; i < ids.length; i++) {
    progress && progress(`Folie ${i + 1} von ${ids.length} wird gelesen …`, (i + 1) / ids.length);
    const s = await parsePptxSlide(zip, ids[i].target);
    if (s.hidden) continue;
    let image = '';
    // größtes Bild der Folie übernehmen
    let best = null;
    for (const pic of s.pictures) {
      const d = await zip.read(pic).catch(() => null);
      if (d && (!best || d.length > best.d.length)) best = { pic, d };
    }
    if (best) {
      const ext = best.pic.split('.').pop().toLowerCase();
      image = await Store.putImage(best.d, ext === 'png' ? 'image/png' : ext === 'gif' ? 'image/gif' : 'image/jpeg');
    }
    if (image && !s.title && !s.text) slides.push({ type: 'image', image, title: '', notes: s.notes });
    else slides.push({ type: 'content', title: s.title, text: s.text, image, notes: s.notes });
  }
  let title = '';
  const core = await zip.text('docProps/core.xml');
  if (core) { const t = core.match(/<dc:title>([\s\S]*?)<\/dc:title>/); if (t) title = xmlDecode(t[1]).trim(); }
  return {
    method: 'pptx', slides, title,
    warnings: ['Aus der .pptx wurden Texte, Bilder und Notizen als bearbeitbare Folien übernommen – Design und Layout weichen ab. Für ein originalgetreues Aussehen in PowerPoint „Speichern unter → PDF“ wählen und die PDF importieren.'],
  };
}

// ---------------------------------------------------------------------------
// PDF (originalgetreu)
// ---------------------------------------------------------------------------

let pdfjsLoading = null;
function loadPdfJs() {
  if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
  if (!pdfjsLoading) {
    pdfjsLoading = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = new URL('vendor/pdf.min.js', appBase()).href;
      s.onload = () => {
        if (!window.pdfjsLib) return reject(new Error('PDF-Bibliothek nicht geladen'));
        window.pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('vendor/pdf.worker.min.js', appBase()).href;
        resolve(window.pdfjsLib);
      };
      s.onerror = () => { pdfjsLoading = null; reject(new Error('PDF-Bibliothek konnte nicht geladen werden.')); };
      document.head.append(s);
    });
  }
  return pdfjsLoading;
}

function canvasToBlob(canvas) {
  return new Promise((resolve, reject) => {
    if (canvas.toBlob) canvas.toBlob(b => (b ? resolve(b) : reject(new Error('Bild konnte nicht erzeugt werden (zu wenig Speicher?)'))), 'image/jpeg', 0.9);
    else fetch(canvas.toDataURL('image/jpeg', 0.9)).then(r => r.blob()).then(resolve, reject);
  });
}

async function importPdf(file, progress) {
  const pdfjs = await loadPdfJs();
  const doc = await pdfjs.getDocument({ data: new Uint8Array(file.buf.slice(0)), isEvalSupported: false }).promise;
  const slides = [];
  for (let i = 1; i <= doc.numPages; i++) {
    progress && progress(`Seite ${i} von ${doc.numPages} wird übernommen …`, i / doc.numPages);
    const page = await doc.getPage(i);
    const base = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: 1920 / Math.max(base.width, base.height * 16 / 9) });
    const canvas = document.createElement('canvas');
    canvas.width = Math.round(viewport.width);
    canvas.height = Math.round(viewport.height);
    const ctx = canvas.getContext('2d');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    const blob = await canvasToBlob(canvas);
    canvas.width = canvas.height = 0; // Speicher auf iPad/iPhone sofort freigeben
    // Folientitel: größte Schrift im oberen Bereich als einfache Schätzung
    let title = '';
    try {
      const tc = await page.getTextContent();
      const items = tc.items.filter(t => t.str && t.str.trim());
      if (items.length) {
        const maxH = Math.max(...items.map(t => Math.abs(t.transform[3])));
        title = items.filter(t => Math.abs(t.transform[3]) >= maxH * 0.9).map(t => t.str).join(' ').replace(/\s+/g, ' ').trim().slice(0, 200);
      }
    } catch { /* ohne Titel */ }
    slides.push({ type: 'image', image: await Store.putImage(blob, 'image/jpeg'), title, notes: '' });
    page.cleanup();
  }
  let title = '';
  try { const meta = await doc.getMetadata(); title = (meta.info && meta.info.Title) || ''; } catch { /* egal */ }
  doc.destroy();
  return { method: 'pdf', slides, title, warnings: [] };
}

// ---------------------------------------------------------------------------
// Einstieg
// ---------------------------------------------------------------------------

/** Liest eine Datei sofort komplett ein (wichtig für iPhone/iPad: die Auswahl ist dort nur kurz lesbar). */
function readFileBuffer(f) {
  if (f.arrayBuffer) return f.arrayBuffer();
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(r.error || new Error('Datei konnte nicht gelesen werden.'));
    r.readAsArrayBuffer(f);
  });
}

function describeError(e) {
  if (!e) return 'Unbekannter Fehler';
  const msg = e.message || String(e);
  if (e.name === 'NotReadableError' || e.name === 'NotFoundError') return 'Die Datei konnte nicht gelesen werden. Liegt sie in einer Cloud (OneDrive, iCloud, Teams)? Dann zuerst herunterladen und erneut auswählen. (' + e.name + ')';
  if (e.name === 'QuotaExceededError') return 'Der Browser-Speicher ist voll. Bitte alte Präsentationen löschen. (' + e.name + ')';
  return msg + (e.name && e.name !== 'Error' && !msg.includes(e.name) ? ' (' + e.name + ')' : '');
}

/**
 * Importiert Dateien (PPTX, PDF, Bilder).
 * Liefert { slides, messages, warnings, errors, title }.
 * errors: [{ file, message }] – Dateien, die gar nicht übernommen werden konnten.
 */
async function importFiles(fileList, overlay) {
  const out = { slides: [], messages: [], warnings: [], errors: [], title: '' };
  const progress = (text, frac) => { if (overlay) { overlay.set(text); overlay.progress(frac); } };

  // 1. Alles sofort einlesen
  const items = [];
  for (const f of [...fileList]) {
    if (overlay) { overlay.set('Datei wird gelesen …', f.name); overlay.progress(null); }
    try {
      items.push({ name: f.name || 'Datei', type: f.type || '', size: f.size, buf: await readFileBuffer(f) });
    } catch (e) {
      out.errors.push({ file: f.name, message: describeError(e) });
    }
  }

  // 2. Präsentationen
  for (const f of items.filter(f => !isImage(f))) {
    if (overlay) overlay.set('Wird umgewandelt …', f.name);
    try {
      let r;
      if (!f.size && !f.buf.byteLength) throw new Error('Die Datei ist leer.');
      if (isPdf(f)) r = await importPdf(f, progress);
      else if (isPowerPoint(f)) r = await importPptx(f, progress);
      else if (/\.ppt$/i.test(f.name)) throw new Error('Das alte .ppt-Format wird nicht unterstützt. Bitte in PowerPoint als .pptx oder als PDF speichern.');
      else if (/\.key$/i.test(f.name)) throw new Error('Keynote-Dateien werden nicht unterstützt. Bitte in Keynote „Exportieren → PDF“ wählen.');
      else throw new Error(`Dateityp wird nicht unterstützt (${f.type || f.name.split('.').pop() || 'unbekannt'}). Bitte .pptx, PDF oder Bilder wählen.`);
      if (!r.slides.length) throw new Error('In der Datei wurden keine (sichtbaren) Folien gefunden.');
      out.slides.push(...r.slides);
      out.messages.push(importSummary(r));
      out.warnings.push(...r.warnings);
      if (!out.title) out.title = r.title || f.name.replace(/\.[^.]+$/, '');
    } catch (e) {
      console.error(e);
      out.errors.push({ file: f.name, message: describeError(e) });
    }
  }

  // 3. Bilder
  const images = items.filter(isImage).sort((a, b) => a.name.localeCompare(b.name, 'de', { numeric: true }));
  let added = 0;
  for (let i = 0; i < images.length; i++) {
    progress(`Bild ${i + 1} von ${images.length} …`, (i + 1) / images.length);
    try {
      out.slides.push({ type: 'image', title: '', image: await Store.putImage(images[i].buf, imageType(images[i])) });
      added++;
    } catch (e) { out.errors.push({ file: images[i].name, message: describeError(e) }); }
  }
  if (added) {
    out.messages.push(plural(added, 'Bild', 'Bilder') + ' übernommen');
    if (!out.title) out.title = images[0].name.replace(/\.[^.]+$/, '');
  }
  out.slides = out.slides.map(s => Object.assign({ id: newSlideId() }, s));
  return out;
}

/** Fehlerliste als Text für die Fehleranzeige */
function importErrorText(r) {
  return r.errors.map(e => `• ${e.file}: ${e.message}`).join('\n');
}
