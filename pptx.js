/*
 * PowerPoint-Import für Nr3 – ohne externe Abhängigkeiten.
 *
 * Reihenfolge der Umwandlung:
 *   1. Windows + installiertes PowerPoint: Folien werden von PowerPoint selbst als PNG exportiert (originalgetreu).
 *   2. LibreOffice (+ pdftoppm): PPTX → PDF → PNG.
 *   3. Fallback: Titel, Text, Bilder und Notizen werden direkt aus der PPTX-Datei gelesen
 *      und als bearbeitbare Text-Folien angelegt.
 *
 * In allen Fällen werden – soweit lesbar – Folientitel und Sprechernotizen übernommen,
 * ausgeblendete Folien werden übersprungen.
 */
'use strict';

const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');
const { spawn } = require('child_process');

// ---------------------------------------------------------------------------
// Minimaler ZIP-Leser (PPTX ist ein ZIP-Archiv)
// ---------------------------------------------------------------------------

function readZip(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Keine gültige PowerPoint-Datei (.pptx).');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const entries = new Map();
  for (let i = 0; i < count; i++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) break;
    const method = buf.readUInt16LE(p + 10);
    const compSize = buf.readUInt32LE(p + 20);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    const localOffset = buf.readUInt32LE(p + 42);
    const name = buf.toString('utf8', p + 46, p + 46 + nameLen);
    entries.set(name, { method, compSize, localOffset });
    p += 46 + nameLen + extraLen + commentLen;
  }
  return {
    has: name => entries.has(name),
    names: () => [...entries.keys()],
    read(name) {
      const e = entries.get(name);
      if (!e) return null;
      const lo = e.localOffset;
      if (buf.readUInt32LE(lo) !== 0x04034b50) return null;
      const start = lo + 30 + buf.readUInt16LE(lo + 26) + buf.readUInt16LE(lo + 28);
      const data = buf.subarray(start, start + e.compSize);
      if (e.method === 0) return data;
      if (e.method === 8) return zlib.inflateRawSync(data);
      return null;
    },
    text(name) { const d = this.read(name); return d ? d.toString('utf8') : null; },
  };
}

// ---------------------------------------------------------------------------
// PPTX-Struktur lesen
// ---------------------------------------------------------------------------

const decode = s => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d))
  .replace(/&amp;/g, '&');

const attr = (tag, name) => { const m = tag.match(new RegExp(`\\s${name}="([^"]*)"`)); return m ? decode(m[1]) : null; };

function resolveTarget(baseFile, target) {
  if (target.startsWith('/')) return target.slice(1);
  return path.posix.normalize(path.posix.join(path.posix.dirname(baseFile), target));
}

function readRels(zip, file) {
  const relFile = path.posix.join(path.posix.dirname(file), '_rels', path.posix.basename(file) + '.rels');
  const xml = zip.text(relFile) || '';
  const out = new Map();
  for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], 'Id'), target = attr(m[0], 'Target'), type = attr(m[0], 'Type') || '';
    if (id && target && attr(m[0], 'TargetMode') !== 'External') out.set(id, { target: resolveTarget(file, target), type });
  }
  return out;
}

/** Absätze einer Form als Textzeilen */
function paragraphs(spXml) {
  const body = spXml.match(/<p:txBody>([\s\S]*?)<\/p:txBody>/);
  if (!body) return [];
  const out = [];
  for (const pm of body[1].matchAll(/<a:p>([\s\S]*?)<\/a:p>|<a:p\s[^>]*>([\s\S]*?)<\/a:p>/g)) {
    const inner = pm[1] != null ? pm[1] : pm[2];
    let text = '';
    for (const t of inner.matchAll(/<a:t>([\s\S]*?)<\/a:t>|<a:t\s[^>]*>([\s\S]*?)<\/a:t>|<a:br\b[^>]*\/>/g)) {
      text += t[0].startsWith('<a:br') ? ' ' : decode(t[1] != null ? t[1] : t[2]);
    }
    text = text.replace(/\s+/g, ' ').trim();
    if (text) out.push(text);
  }
  return out;
}

function placeholderType(spXml) {
  const ph = spXml.match(/<p:ph\b[^>]*>/);
  if (!ph) return null;
  return attr(ph[0], 'type') || 'body';
}

function parseSlide(zip, file) {
  const xml = zip.text(file) || '';
  const rootTag = (xml.match(/<p:sld\b[^>]*>/) || [''])[0];
  const hidden = attr(rootTag, 'show') === '0';
  const rels = readRels(zip, file);
  let title = '';
  const lines = [];
  for (const m of xml.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
    const sp = m[0];
    const type = placeholderType(sp);
    if (['sldNum', 'dt', 'ftr', 'hdr'].includes(type)) continue;
    const paras = paragraphs(sp);
    if (!paras.length) continue;
    if ((type === 'title' || type === 'ctrTitle') && !title) { title = paras.join(' '); continue; }
    if (type === 'body' || type === 'obj') {
      if (lines.length) lines.push('');
      paras.forEach(p => lines.push('- ' + p));
    } else {
      if (lines.length) lines.push('');
      lines.push(...paras);
    }
  }
  // Tabellen-Text (grob)
  for (const m of xml.matchAll(/<a:tbl>[\s\S]*?<\/a:tbl>/g)) {
    for (const row of m[0].matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/g)) {
      const cells = [...row[0].matchAll(/<a:tc\b[\s\S]*?<\/a:tc>/g)].map(c => paragraphs('<p:txBody>' + c[0] + '</p:txBody>').join(' '));
      if (cells.some(Boolean)) lines.push('- ' + cells.join(' | '));
    }
  }
  // Bilder
  const pictures = [];
  for (const m of xml.matchAll(/<a:blip\b[^>]*r:embed="([^"]+)"/g)) {
    const r = rels.get(m[1]);
    if (r && /\.(png|jpe?g|gif)$/i.test(r.target)) pictures.push(r.target);
  }
  // Notizen
  let notes = '';
  for (const r of rels.values()) {
    if (!/\/notesSlide$/.test(r.type)) continue;
    const nx = zip.text(r.target) || '';
    const parts = [];
    for (const m of nx.matchAll(/<p:sp\b[\s\S]*?<\/p:sp>/g)) {
      if (placeholderType(m[0]) === 'body') parts.push(paragraphs(m[0]).join('\n'));
    }
    notes = parts.filter(Boolean).join('\n').trim();
  }
  return { hidden, title, text: lines.join('\n').replace(/\n{3,}/g, '\n\n').trim(), pictures, notes };
}

function parsePptx(buf) {
  const zip = readZip(buf);
  const presFile = 'ppt/presentation.xml';
  const pres = zip.text(presFile);
  if (!pres) throw new Error('Keine gültige PowerPoint-Datei (.pptx).');
  const size = pres.match(/<p:sldSz\b[^>]*>/);
  const cx = size ? +attr(size[0], 'cx') : 12192000;
  const cy = size ? +attr(size[0], 'cy') : 6858000;
  const rels = readRels(zip, presFile);
  const slides = [];
  for (const m of pres.matchAll(/<p:sldId\b[^>]*>/g)) {
    const rid = attr(m[0], 'r:id');
    const r = rid && rels.get(rid);
    if (r) slides.push(parseSlide(zip, r.target));
  }
  let docTitle = '';
  const core = zip.text('docProps/core.xml');
  if (core) { const t = core.match(/<dc:title>([\s\S]*?)<\/dc:title>/); if (t) docTitle = decode(t[1]).trim(); }
  return { zip, slides, aspect: cx && cy ? cx / cy : 16 / 9, docTitle };
}

// ---------------------------------------------------------------------------
// Externe Umwandler
// ---------------------------------------------------------------------------

function run(cmd, args, opts = {}) {
  return new Promise((resolve, reject) => {
    let child;
    try {
      child = spawn(cmd, args, Object.assign({ windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] }, opts));
    } catch (e) { reject(e); return; }
    let out = '', err = '';
    child.stdout.on('data', d => { out += d; });
    child.stderr.on('data', d => { err += d; });
    const timer = setTimeout(() => { child.kill(); reject(new Error('Zeitüberschreitung')); }, opts.timeout || 5 * 60 * 1000);
    child.on('error', e => { clearTimeout(timer); reject(e); });
    child.on('close', code => {
      clearTimeout(timer);
      if (code === 0) resolve(out); else reject(new Error((err || out || `Exit-Code ${code}`).trim().slice(0, 500)));
    });
  });
}

function exists(p) { try { fs.accessSync(p); return true; } catch { return false; } }

function findInPath(names) {
  const dirs = (process.env.PATH || '').split(path.delimiter);
  for (const n of names) for (const d of dirs) {
    const f = path.join(d, n);
    if (d && exists(f)) return f;
  }
  return null;
}

// PowerShell-Skript: nur einfache Anführungszeichen, Parameter kommen über Umgebungsvariablen.
const PS_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  '$app = New-Object -ComObject PowerPoint.Application',
  '$pres = $null',
  'try {',
  '  try { $app.AutomationSecurity = 3 } catch { }',
  '  $pres = $app.Presentations.Open($env:NR3_IN, -1, 0, 0)',
  '  $n = 0',
  '  foreach ($s in $pres.Slides) {',
  '    if ($s.SlideShowTransition.Hidden -eq -1) { continue }',
  '    $n++',
  "    $s.Export((Join-Path $env:NR3_OUT ('slide{0:D4}.png' -f $n)), 'PNG', [int]$env:NR3_W, [int]$env:NR3_H)",
  '  }',
  "  Write-Output ('OK ' + $n)",
  '} finally {',
  '  if ($pres) { $pres.Close() }',
  '  if ($app.Presentations.Count -eq 0) { $app.Quit() }',
  '  [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)',
  '}',
].join('\n');

async function convertWithPowerPoint(file, outDir, w, h) {
  if (process.platform !== 'win32') throw new Error('nur unter Windows');
  const ps = findInPath(['powershell.exe']) || path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
  await run(ps, ['-NoProfile', '-NonInteractive', '-Command', PS_SCRIPT], {
    env: Object.assign({}, process.env, { NR3_IN: path.resolve(file), NR3_OUT: path.resolve(outDir), NR3_W: String(w), NR3_H: String(h) }),
  });
}

function findSoffice() {
  const candidates = process.platform === 'win32'
    ? [process.env.ProgramFiles, process.env['ProgramFiles(x86)']].filter(Boolean).map(p => path.join(p, 'LibreOffice', 'program', 'soffice.exe'))
    : process.platform === 'darwin' ? ['/Applications/LibreOffice.app/Contents/MacOS/soffice'] : [];
  return findInPath(process.platform === 'win32' ? ['soffice.exe'] : ['soffice', 'libreoffice']) || candidates.find(exists) || null;
}

async function convertWithLibreOffice(file, outDir, w) {
  const soffice = findSoffice();
  if (!soffice) throw new Error('LibreOffice nicht gefunden');
  const pdftoppm = findInPath(process.platform === 'win32' ? ['pdftoppm.exe'] : ['pdftoppm']);
  if (!pdftoppm) throw new Error('pdftoppm nicht gefunden');
  const profile = path.join(outDir, 'lo-profile');
  await run(soffice, ['-env:UserInstallation=file://' + (process.platform === 'win32' ? '/' : '') + profile.replace(/\\/g, '/'),
    '--headless', '--norestore', '--convert-to', 'pdf', '--outdir', outDir, file]);
  const pdf = fs.readdirSync(outDir).find(f => f.toLowerCase().endsWith('.pdf'));
  if (!pdf) throw new Error('LibreOffice hat keine PDF erzeugt');
  await run(pdftoppm, ['-png', '-scale-to-x', String(w), '-scale-to-y', '-1', path.join(outDir, pdf), path.join(outDir, 'slide')]);
}

// ---------------------------------------------------------------------------
// Öffentliche Funktion
// ---------------------------------------------------------------------------

function storeImage(buf, ext, uploadDir) {
  const name = crypto.createHash('sha256').update(buf).digest('hex').slice(0, 24) + '.' + ext;
  const dest = path.join(uploadDir, name);
  if (!exists(dest)) fs.writeFileSync(dest, buf);
  return '/uploads/' + name;
}

/**
 * @param {string} file       Pfad zur hochgeladenen Datei
 * @param {string} originalName
 * @param {{tmpDir: string, uploadDir: string, log?: Function}} opts
 */
async function importPresentation(file, originalName, opts) {
  const log = opts.log || (() => {});
  const ext = path.extname(originalName || '').toLowerCase();
  const warnings = [];

  // Struktur (Titel, Notizen, ausgeblendete Folien) lesen – klappt nur bei .pptx/.pptm/.ppsx
  const head = Buffer.alloc(8);
  const fd = fs.openSync(file, 'r');
  fs.readSync(fd, head, 0, 8, 0);
  fs.closeSync(fd);
  const isZip = head.readUInt32LE(0) === 0x04034b50;
  const isOle = head.toString('hex') === 'd0cf11e0a1b11ae1'; // altes .ppt-Format
  const invalid = () => Object.assign(new Error('Die Datei ist beschädigt oder keine PowerPoint-Präsentation.'), { status: 422 });
  if (['.ppt', '.pps'].includes(ext) ? !isOle : !isZip) throw invalid();

  let parsed = null;
  if (isZip && ext !== '.odp') {
    try { parsed = parsePptx(fs.readFileSync(file)); } catch (e) {
      log('PPTX-Struktur nicht lesbar: ' + e.message);
      throw invalid();
    }
  }
  const visible = parsed ? parsed.slides.filter(s => !s.hidden) : null;
  const aspect = parsed ? parsed.aspect : 16 / 9;
  const W = 1920, H = Math.round(W / aspect);

  const workDir = fs.mkdtempSync(path.join(opts.tmpDir, 'import-'));
  // Umwandler brauchen eine Datei mit passender Endung
  const input = path.join(workDir, 'input' + (ext || '.pptx'));
  fs.copyFileSync(file, input);

  try {
    // PPT_CONVERTER: auto (Standard) | powerpoint | libreoffice | text
    const wanted = (process.env.PPT_CONVERTER || 'auto').toLowerCase();
    const converters = [
      ['powerpoint', () => convertWithPowerPoint(input, workDir, W, H)],
      ['libreoffice', () => convertWithLibreOffice(input, workDir, W)],
    ].filter(([m]) => wanted === 'auto' || wanted === m);
    for (const [method, fn] of converters) {
      try {
        await fn();
      } catch (e) {
        log(`Umwandlung mit ${method} nicht möglich: ${e.message}`);
        continue;
      }
      const images = fs.readdirSync(workDir).filter(f => /^slide.*\.png$/i.test(f))
        .sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
      if (!images.length) { log(`${method}: keine Bilder erzeugt`); continue; }
      const meta = visible && visible.length === images.length ? visible : null;
      if (visible && !meta) warnings.push('Titel und Notizen konnten den Folien nicht zugeordnet werden.');
      const slides = images.map((img, i) => ({
        type: 'image',
        image: storeImage(fs.readFileSync(path.join(workDir, img)), 'png', opts.uploadDir),
        title: meta ? meta[i].title : '',
        notes: meta ? meta[i].notes : '',
      }));
      return { method, slides, warnings, title: parsed ? parsed.docTitle : '' };
    }

    // Fallback: Inhalte direkt aus der Datei
    if (!parsed) throw Object.assign(new Error('Diese Datei konnte nicht gelesen werden. Bitte als .pptx speichern oder die Folien in PowerPoint als PNG exportieren.'), { status: 422 });
    warnings.push('PowerPoint/LibreOffice war für eine originalgetreue Umwandlung nicht verfügbar. Texte und Bilder wurden als bearbeitbare Folien übernommen – Layout und Design können abweichen.');
    const slides = visible.map(s => {
      let image = '';
      if (s.pictures.length) {
        // größtes Bild der Folie verwenden
        const pics = s.pictures.map(p => { try { return { p, d: parsed.zip.read(p) }; } catch { return { p, d: null }; } }).filter(x => x.d).sort((a, b) => b.d.length - a.d.length);
        if (pics.length) {
          const pext = path.extname(pics[0].p).slice(1).toLowerCase().replace('jpeg', 'jpg');
          image = storeImage(pics[0].d, pext, opts.uploadDir);
        }
      }
      if (image && !s.title && !s.text) return { type: 'image', image, title: '', notes: s.notes };
      return { type: 'content', title: s.title, text: s.text, image, notes: s.notes };
    });
    return { method: 'text', slides, warnings, title: parsed.docTitle };
  } finally {
    fs.rmSync(workDir, { recursive: true, force: true });
  }
}

module.exports = { importPresentation, parsePptx };
