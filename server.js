#!/usr/bin/env node
/*
 * Nr3 for PowerPoint – einfache Präsentationen mit Live-Abstimmungen im lokalen Netz.
 *
 * Keine externen Abhängigkeiten: nur Node.js (>= 18) wird benötigt.
 * Start:  node server.js     (Port per PORT=xxxx änderbar)
 */
'use strict';

const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');
const crypto = require('crypto');
const { importPresentation } = require('./pptx');

const PORT = parseInt(process.env.PORT || '3000', 10);
const HOST = process.env.HOST || '0.0.0.0';
const ADMIN_PASSWORD = process.env.ADMIN_PASSWORD || '';
const PUBLIC_URL = (process.env.PUBLIC_URL || '').replace(/\/+$/, '');
const DATA_DIR = path.resolve(process.env.DATA_DIR || path.join(__dirname, 'data'));
const PRES_DIR = path.join(DATA_DIR, 'presentations');
const UPLOAD_DIR = path.join(DATA_DIR, 'uploads');
const PUBLIC_DIR = path.join(__dirname, 'public');
const TMP_DIR = path.join(DATA_DIR, 'tmp');

const MAX_JSON = 2 * 1024 * 1024;
const MAX_UPLOAD = 25 * 1024 * 1024;
const MAX_PPT = 500 * 1024 * 1024;
const MAX_TEXT = 280;
const MAX_WORD = 30;

const SLIDE_TYPES = ['content', 'image', 'choice', 'scale', 'wordcloud', 'open', 'qa'];
const INTERACTIVE = ['choice', 'scale', 'wordcloud', 'open', 'qa'];

fs.mkdirSync(PRES_DIR, { recursive: true });
fs.mkdirSync(UPLOAD_DIR, { recursive: true });
fs.rmSync(TMP_DIR, { recursive: true, force: true });
fs.mkdirSync(TMP_DIR, { recursive: true });

// ---------------------------------------------------------------------------
// Persistenz
// ---------------------------------------------------------------------------

/** @type {Map<string, any>} */
const presentations = new Map();
const saveTimers = new Map();

function loadAll() {
  for (const file of fs.readdirSync(PRES_DIR)) {
    if (!file.endsWith('.json')) continue;
    try {
      const p = JSON.parse(fs.readFileSync(path.join(PRES_DIR, file), 'utf8'));
      normalizePresentation(p);
      presentations.set(p.id, p);
    } catch (err) {
      console.error(`Konnte ${file} nicht laden:`, err.message);
    }
  }
}

function scheduleSave(p) {
  p.updatedAt = Date.now();
  clearTimeout(saveTimers.get(p.id));
  saveTimers.set(p.id, setTimeout(() => saveNow(p), 300));
}

function saveNow(p) {
  saveTimers.delete(p.id);
  const file = path.join(PRES_DIR, p.id + '.json');
  const tmp = file + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(p, null, 1));
  fs.renameSync(tmp, file);
}

function flushAll() {
  for (const [id, t] of saveTimers) {
    clearTimeout(t);
    const p = presentations.get(id);
    if (p) saveNow(p);
  }
}

// ---------------------------------------------------------------------------
// Hilfsfunktionen
// ---------------------------------------------------------------------------

const newId = (n = 10) => crypto.randomBytes(16).toString('base64url').replace(/[-_]/g, '').slice(0, n);

function newJoinCode() {
  const used = new Set([...presentations.values()].map(p => p.code));
  for (;;) {
    const code = String(crypto.randomInt(100000, 1000000));
    if (!used.has(code)) return code;
  }
}

const str = (v, max = 2000) => (typeof v === 'string' ? v : v == null ? '' : String(v)).slice(0, max);
const clampInt = (v, min, max, def) => {
  const n = parseInt(v, 10);
  return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : def;
};

function lanAddresses() {
  const out = [];
  for (const list of Object.values(os.networkInterfaces())) {
    for (const a of list || []) {
      if (a.family === 'IPv4' && !a.internal) out.push(a.address);
    }
  }
  // Private Netze bevorzugen
  const score = ip => (/^192\.168\./.test(ip) ? 0 : /^10\./.test(ip) ? 1 : /^172\.(1[6-9]|2\d|3[01])\./.test(ip) ? 2 : 3);
  return out.sort((a, b) => score(a) - score(b));
}

function joinBaseUrls() {
  if (PUBLIC_URL) return [PUBLIC_URL];
  const portPart = PORT === 80 ? '' : ':' + PORT;
  const ips = lanAddresses();
  const urls = ips.map(ip => `http://${ip}${portPart}`);
  const host = os.hostname();
  if (host) urls.push(`http://${host}${portPart}`);
  if (!urls.length) urls.push(`http://localhost${portPart}`);
  return urls;
}

// ---------------------------------------------------------------------------
// Datenmodell
// ---------------------------------------------------------------------------

function sanitizeSlide(s) {
  const type = SLIDE_TYPES.includes(s && s.type) ? s.type : 'content';
  const slide = {
    id: typeof s.id === 'string' && /^[A-Za-z0-9]{4,20}$/.test(s.id) ? s.id : newId(),
    type,
    title: str(s.title, 300),
    text: str(s.text, 4000),
    image: typeof s.image === 'string' && /^\/uploads\/[A-Za-z0-9]+\.(png|jpe?g|gif|webp|svg)$/.test(s.image) ? s.image : '',
    notes: str(s.notes, 4000),
  };
  if (type === 'choice') {
    slide.options = (Array.isArray(s.options) ? s.options : []).slice(0, 12).map(o => str(o, 120));
    if (!slide.options.length) slide.options = ['Option A', 'Option B'];
    slide.multiple = !!s.multiple;
    slide.chart = ['bars', 'donut'].includes(s.chart) ? s.chart : 'bars';
  }
  if (type === 'scale') {
    slide.max = clampInt(s.max, 3, 10, 5);
    slide.minLabel = str(s.minLabel, 60);
    slide.maxLabel = str(s.maxLabel, 60);
  }
  if (type === 'wordcloud') slide.maxWords = clampInt(s.maxWords, 1, 5, 3);
  if (type === 'open') slide.maxEntries = clampInt(s.maxEntries, 1, 10, 3);
  if (INTERACTIVE.includes(type)) slide.hideResults = !!s.hideResults;
  return slide;
}

function normalizePresentation(p) {
  p.slides = (p.slides || []).map(sanitizeSlide);
  p.responses = p.responses && typeof p.responses === 'object' ? p.responses : {};
  p.live = Object.assign({ slideIndex: 0, locked: {}, reveal: {} }, p.live || {});
  if (!p.code) p.code = newJoinCode();
  p.theme = ['light', 'dark', 'blue', 'green'].includes(p.theme) ? p.theme : 'light';
  return p;
}

function createPresentation(title, empty) {
  const p = normalizePresentation({
    id: newId(12),
    title: str(title, 200) || 'Neue Präsentation',
    code: newJoinCode(),
    createdAt: Date.now(),
    theme: 'light',
    slides: empty ? [] : [
      { type: 'content', title: str(title, 200) || 'Willkommen!', text: 'Macht mit: Handy zücken und QR-Code scannen.' },
      { type: 'choice', title: 'Wie geht es euch heute?', options: ['Super', 'Gut', 'Geht so', 'Brauche Kaffee'] },
      { type: 'wordcloud', title: 'Was erwartet ihr von diesem Termin?' },
    ],
  });
  presentations.set(p.id, p);
  scheduleSave(p);
  return p;
}

function currentSlide(p) {
  if (!p.slides.length) return null;
  p.live.slideIndex = Math.min(Math.max(0, p.live.slideIndex | 0), p.slides.length - 1);
  return p.slides[p.live.slideIndex];
}

function responsesFor(p, slide) {
  let r = p.responses[slide.id];
  if (!r) {
    r = slide.type === 'qa' ? { questions: [] } : slide.type === 'open' ? { entries: [] } : { byPid: {} };
    p.responses[slide.id] = r;
  }
  if (slide.type === 'qa' && !Array.isArray(r.questions)) r.questions = [];
  if (slide.type === 'open' && !Array.isArray(r.entries)) r.entries = [];
  if (!['qa', 'open'].includes(slide.type) && (!r.byPid || typeof r.byPid !== 'object')) r.byPid = {};
  return r;
}

const normWord = w => w.trim().replace(/\s+/g, ' ').replace(/^[^\p{L}\p{N}#+]+|[^\p{L}\p{N}#+]+$/gu, '').slice(0, MAX_WORD);

function aggregate(p, slide) {
  if (!slide || !INTERACTIVE.includes(slide.type)) return null;
  const r = responsesFor(p, slide);
  switch (slide.type) {
    case 'choice': {
      const counts = slide.options.map(() => 0);
      let voters = 0;
      for (const v of Object.values(r.byPid)) {
        if (!Array.isArray(v) || !v.length) continue;
        voters++;
        for (const i of v) if (i >= 0 && i < counts.length) counts[i]++;
      }
      return { type: 'choice', counts, voters };
    }
    case 'scale': {
      const counts = Array.from({ length: slide.max }, () => 0);
      let sum = 0, n = 0;
      for (const v of Object.values(r.byPid)) {
        if (v >= 1 && v <= slide.max) { counts[v - 1]++; sum += v; n++; }
      }
      return { type: 'scale', counts, voters: n, average: n ? sum / n : null };
    }
    case 'wordcloud': {
      const map = new Map();
      let voters = 0;
      for (const words of Object.values(r.byPid)) {
        if (!Array.isArray(words) || !words.length) continue;
        voters++;
        for (const w of words) {
          const key = w.toLocaleLowerCase('de');
          const e = map.get(key) || { word: w, count: 0 };
          e.count++;
          map.set(key, e);
        }
      }
      const words = [...map.values()].sort((a, b) => b.count - a.count).slice(0, 80);
      return { type: 'wordcloud', words, voters };
    }
    case 'open': {
      const voters = new Set(r.entries.map(e => e.pid)).size;
      return { type: 'open', entries: r.entries.slice(-200).map(e => ({ id: e.id, text: e.text, ts: e.ts })), voters, total: r.entries.length };
    }
    case 'qa': {
      const questions = r.questions
        .map(q => ({ id: q.id, text: q.text, votes: q.votes.length, answered: !!q.answered, ts: q.ts }))
        .sort((a, b) => (a.answered - b.answered) || (b.votes - a.votes) || (a.ts - b.ts));
      return { type: 'qa', questions, voters: new Set(r.questions.map(q => q.pid)).size };
    }
  }
  return null;
}

function myState(p, slide, pid) {
  if (!slide || !pid || !INTERACTIVE.includes(slide.type)) return null;
  const r = responsesFor(p, slide);
  switch (slide.type) {
    case 'choice': return { selected: r.byPid[pid] || [] };
    case 'scale': return { value: r.byPid[pid] || null };
    case 'wordcloud': return { words: r.byPid[pid] || [] };
    case 'open': return { count: r.entries.filter(e => e.pid === pid).length };
    case 'qa': return {
      voted: r.questions.filter(q => q.votes.includes(pid)).map(q => q.id),
      mine: r.questions.filter(q => q.pid === pid).map(q => q.id),
    };
  }
  return null;
}

function publicSlide(slide) {
  if (!slide) return null;
  const s = { id: slide.id, type: slide.type, title: slide.title };
  if (slide.type === 'content') s.text = slide.text;
  if (slide.type === 'choice') { s.options = slide.options; s.multiple = slide.multiple; }
  if (slide.type === 'scale') { s.max = slide.max; s.minLabel = slide.minLabel; s.maxLabel = slide.maxLabel; }
  if (slide.type === 'wordcloud') s.maxWords = slide.maxWords;
  if (slide.type === 'open') s.maxEntries = slide.maxEntries;
  return s;
}

function resultsVisibleToAudience(p, slide) {
  if (!slide || !INTERACTIVE.includes(slide.type)) return false;
  if (slide.type === 'qa') return true;
  return !slide.hideResults || !!p.live.reveal[slide.id];
}

// ---------------------------------------------------------------------------
// Live-Verbindungen (Server-Sent Events)
// ---------------------------------------------------------------------------

/** presentationId -> Set<{res, pid, admin}> */
const streams = new Map();
const broadcastTimers = new Map();

function addStream(p, client) {
  if (!streams.has(p.id)) streams.set(p.id, new Set());
  streams.get(p.id).add(client);
}

function removeStream(p, client) {
  const set = streams.get(p.id);
  if (set) set.delete(client);
}

function audienceCount(p) {
  const set = streams.get(p.id);
  if (!set) return 0;
  const pids = new Set();
  for (const c of set) if (!c.admin && c.pid) pids.add(c.pid);
  return pids.size;
}

function adminPayload(p) {
  const slide = currentSlide(p);
  return {
    kind: 'admin',
    version: p.version || 0,
    code: p.code,
    slideIndex: p.live.slideIndex,
    slideCount: p.slides.length,
    slideId: slide ? slide.id : null,
    locked: !!(slide && p.live.locked[slide.id]),
    revealed: !!(slide && p.live.reveal[slide.id]),
    results: aggregate(p, slide),
    audience: audienceCount(p),
  };
}

function audienceBase(p) {
  const slide = currentSlide(p);
  return {
    kind: 'audience',
    title: p.title,
    theme: p.theme,
    slideIndex: p.live.slideIndex,
    slideCount: p.slides.length,
    slide: publicSlide(slide),
    locked: !!(slide && p.live.locked[slide.id]),
    results: resultsVisibleToAudience(p, slide) ? aggregate(p, slide) : null,
  };
}

function send(res, data) {
  res.write(`data: ${JSON.stringify(data)}\n\n`);
}

function sendToClient(p, client, base, admin) {
  if (client.admin) send(client.res, admin);
  else send(client.res, Object.assign({}, base, { me: myState(p, currentSlide(p), client.pid) }));
}

function broadcast(p) {
  if (broadcastTimers.has(p.id)) return;
  broadcastTimers.set(p.id, setTimeout(() => {
    broadcastTimers.delete(p.id);
    const set = streams.get(p.id);
    if (!set || !set.size) return;
    const base = audienceBase(p);
    const admin = adminPayload(p);
    for (const c of set) sendToClient(p, c, base, admin);
  }, 120));
}

setInterval(() => {
  for (const set of streams.values()) for (const c of set) c.res.write(': ping\n\n');
}, 20000).unref();

function openStream(req, res, p, client) {
  res.writeHead(200, {
    'Content-Type': 'text/event-stream; charset=utf-8',
    'Cache-Control': 'no-cache, no-transform',
    Connection: 'keep-alive',
    'X-Accel-Buffering': 'no',
  });
  res.write('retry: 2000\n\n');
  client.res = res;
  addStream(p, client);
  sendToClient(p, client, audienceBase(p), adminPayload(p));
  broadcast(p); // Teilnehmerzahl beim Moderator aktualisieren
  req.on('close', () => { removeStream(p, client); broadcast(p); });
}

// ---------------------------------------------------------------------------
// Admin-Zugang
// ---------------------------------------------------------------------------

const adminTokens = new Set();

function isLoopback(req) {
  const a = req.socket.remoteAddress || '';
  return a === '127.0.0.1' || a === '::1' || a === '::ffff:127.0.0.1';
}

function cookies(req) {
  const out = {};
  for (const part of (req.headers.cookie || '').split(';')) {
    const i = part.indexOf('=');
    if (i > 0) out[part.slice(0, i).trim()] = decodeURIComponent(part.slice(i + 1).trim());
  }
  return out;
}

function isAdmin(req) {
  if (isLoopback(req)) return true;
  if (!ADMIN_PASSWORD) return false;
  const t = cookies(req).nr3admin;
  return !!t && adminTokens.has(t);
}

// ---------------------------------------------------------------------------
// HTTP
// ---------------------------------------------------------------------------

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.ico': 'image/x-icon',
  '.json': 'application/json; charset=utf-8',
};

const SECURITY_HEADERS = {
  'X-Content-Type-Options': 'nosniff',
  'Referrer-Policy': 'no-referrer',
};

function json(res, status, data) {
  res.writeHead(status, Object.assign({ 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }, SECURITY_HEADERS));
  res.end(JSON.stringify(data));
}

function readBody(req, limit) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', c => {
      size += c.length;
      if (size > limit) { reject(Object.assign(new Error('Zu groß'), { status: 413 })); req.destroy(); return; }
      chunks.push(c);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

function saveBodyToFile(req, file, limit) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const out = fs.createWriteStream(file);
    req.on('data', c => {
      size += c.length;
      if (size > limit) { req.unpipe(out); out.destroy(); req.destroy(); reject(Object.assign(new Error('Datei zu groß'), { status: 413 })); }
    });
    req.pipe(out);
    out.on('finish', () => resolve(size));
    out.on('error', reject);
    req.on('error', reject);
  });
}

async function readJson(req) {
  const buf = await readBody(req, MAX_JSON);
  if (!buf.length) return {};
  try { return JSON.parse(buf.toString('utf8')); } catch { throw Object.assign(new Error('Ungültiges JSON'), { status: 400 }); }
}

function serveFile(res, file, extraHeaders) {
  fs.stat(file, (err, st) => {
    if (err || !st.isFile()) { res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }); res.end('Nicht gefunden'); return; }
    const ext = path.extname(file).toLowerCase();
    const headers = Object.assign({
      'Content-Type': MIME[ext] || 'application/octet-stream',
      'Content-Length': st.size,
      'Cache-Control': 'no-cache',
    }, SECURITY_HEADERS, extraHeaders || {});
    if (ext === '.svg') headers['Content-Security-Policy'] = "default-src 'none'; style-src 'unsafe-inline'";
    res.writeHead(200, headers);
    fs.createReadStream(file).pipe(res);
  });
}

function serveStatic(res, rel) {
  const file = path.normalize(path.join(PUBLIC_DIR, rel));
  if (!file.startsWith(PUBLIC_DIR + path.sep)) { res.writeHead(403); res.end(); return; }
  serveFile(res, file);
}

function byCode(code) {
  for (const p of presentations.values()) if (p.code === code) return p;
  return null;
}

const validPid = pid => typeof pid === 'string' && /^[A-Za-z0-9_-]{8,64}$/.test(pid);

function csvCell(v) {
  const s = v == null ? '' : String(v);
  const safe = /^[=+\-@\t\r]/.test(s) ? "'" + s : s; // Schutz vor Formel-Injection in Excel
  return '"' + safe.replace(/"/g, '""') + '"';
}

function exportCsv(p) {
  const rows = [['Folie', 'Typ', 'Frage', 'Antwort', 'Anzahl']];
  p.slides.forEach((slide, idx) => {
    if (!INTERACTIVE.includes(slide.type)) return;
    const a = aggregate(p, slide);
    const n = idx + 1;
    if (a.type === 'choice') slide.options.forEach((o, i) => rows.push([n, 'Auswahl', slide.title, o, a.counts[i]]));
    if (a.type === 'scale') {
      a.counts.forEach((c, i) => rows.push([n, 'Skala', slide.title, String(i + 1), c]));
      rows.push([n, 'Skala', slide.title, 'Durchschnitt', a.average == null ? '' : a.average.toFixed(2).replace('.', ',')]);
    }
    if (a.type === 'wordcloud') a.words.forEach(w => rows.push([n, 'Wortwolke', slide.title, w.word, w.count]));
    if (a.type === 'open') responsesFor(p, slide).entries.forEach(e => rows.push([n, 'Freitext', slide.title, e.text, 1]));
    if (a.type === 'qa') a.questions.forEach(q => rows.push([n, 'Fragen', slide.title, q.text + (q.answered ? ' (beantwortet)' : ''), q.votes]));
  });
  return '﻿' + rows.map(r => r.map(csvCell).join(';')).join('\r\n');
}

// --- Teilnehmer-Aktionen ----------------------------------------------------

function handleVote(p, body) {
  const slide = currentSlide(p);
  if (!slide || slide.id !== body.slideId) return [409, { error: 'Diese Frage ist nicht mehr aktiv.' }];
  if (!INTERACTIVE.includes(slide.type)) return [400, { error: 'Keine Abstimmung auf dieser Folie.' }];
  if (p.live.locked[slide.id]) return [423, { error: 'Die Abstimmung ist geschlossen.' }];
  const pid = body.pid;
  const r = responsesFor(p, slide);

  switch (slide.type) {
    case 'choice': {
      let sel = Array.isArray(body.value) ? body.value : [body.value];
      sel = [...new Set(sel.map(Number).filter(i => Number.isInteger(i) && i >= 0 && i < slide.options.length))];
      if (!slide.multiple) sel = sel.slice(0, 1);
      if (sel.length) r.byPid[pid] = sel; else delete r.byPid[pid];
      break;
    }
    case 'scale': {
      const v = parseInt(body.value, 10);
      if (!(v >= 1 && v <= slide.max)) return [400, { error: 'Ungültiger Wert.' }];
      r.byPid[pid] = v;
      break;
    }
    case 'wordcloud': {
      const existing = r.byPid[pid] || [];
      const incoming = (Array.isArray(body.value) ? body.value : [body.value]).map(w => normWord(str(w, 200))).filter(Boolean);
      if (!incoming.length) return [400, { error: 'Bitte ein Wort eingeben.' }];
      const room = slide.maxWords - existing.length;
      if (room <= 0) return [429, { error: 'Du hast schon alle Wörter abgegeben.' }];
      r.byPid[pid] = existing.concat(incoming.slice(0, room));
      break;
    }
    case 'open': {
      const text = str(body.value, MAX_TEXT).trim();
      if (!text) return [400, { error: 'Bitte einen Text eingeben.' }];
      if (r.entries.filter(e => e.pid === pid).length >= slide.maxEntries) return [429, { error: 'Maximale Anzahl Antworten erreicht.' }];
      r.entries.push({ id: newId(), pid, text, ts: Date.now() });
      break;
    }
    case 'qa': {
      if (body.action === 'upvote') {
        const q = r.questions.find(x => x.id === body.questionId);
        if (!q) return [404, { error: 'Frage nicht gefunden.' }];
        const i = q.votes.indexOf(pid);
        if (i >= 0) q.votes.splice(i, 1); else q.votes.push(pid);
      } else {
        const text = str(body.value, MAX_TEXT).trim();
        if (!text) return [400, { error: 'Bitte eine Frage eingeben.' }];
        if (r.questions.filter(q => q.pid === pid).length >= 20) return [429, { error: 'Zu viele Fragen.' }];
        r.questions.push({ id: newId(), pid, text, votes: [], answered: false, ts: Date.now() });
      }
      break;
    }
  }
  scheduleSave(p);
  broadcast(p);
  return [200, { ok: true }];
}

// --- Moderator-Steuerung ----------------------------------------------------

function handleControl(p, body) {
  const slide = currentSlide(p);
  switch (body.action) {
    case 'goto': {
      p.live.slideIndex = clampInt(body.index, 0, Math.max(0, p.slides.length - 1), 0);
      break;
    }
    case 'next': p.live.slideIndex = Math.min(p.slides.length - 1, p.live.slideIndex + 1); break;
    case 'prev': p.live.slideIndex = Math.max(0, p.live.slideIndex - 1); break;
    case 'lock': if (slide) p.live.locked[slide.id] = !p.live.locked[slide.id]; break;
    case 'reveal': if (slide) p.live.reveal[slide.id] = !p.live.reveal[slide.id]; break;
    case 'resetSlide': {
      const s = p.slides.find(x => x.id === body.slideId) || slide;
      if (s) { delete p.responses[s.id]; delete p.live.locked[s.id]; delete p.live.reveal[s.id]; }
      break;
    }
    case 'resetAll': p.responses = {}; p.live.locked = {}; p.live.reveal = {}; break;
    case 'deleteEntry': {
      const s = p.slides.find(x => x.id === body.slideId);
      if (!s) break;
      const r = responsesFor(p, s);
      if (s.type === 'open') r.entries = r.entries.filter(e => e.id !== body.entryId);
      if (s.type === 'qa') r.questions = r.questions.filter(q => q.id !== body.entryId);
      break;
    }
    case 'deleteWord': {
      const s = p.slides.find(x => x.id === body.slideId);
      if (!s || s.type !== 'wordcloud') break;
      const key = str(body.word, 100).toLocaleLowerCase('de');
      const r = responsesFor(p, s);
      for (const pid of Object.keys(r.byPid)) r.byPid[pid] = r.byPid[pid].filter(w => w.toLocaleLowerCase('de') !== key);
      break;
    }
    case 'answered': {
      const s = p.slides.find(x => x.id === body.slideId);
      if (!s || s.type !== 'qa') break;
      const q = responsesFor(p, s).questions.find(x => x.id === body.entryId);
      if (q) q.answered = !q.answered;
      break;
    }
    case 'newCode': p.code = newJoinCode(); break;
    default: return [400, { error: 'Unbekannte Aktion' }];
  }
  scheduleSave(p);
  broadcast(p);
  return [200, { ok: true, slideIndex: p.live.slideIndex, code: p.code }];
}

function summary(p) {
  return {
    id: p.id, title: p.title, code: p.code, slideCount: p.slides.length,
    interactiveCount: p.slides.filter(s => INTERACTIVE.includes(s.type)).length,
    updatedAt: p.updatedAt, createdAt: p.createdAt, audience: audienceCount(p),
  };
}

function fullPresentation(p) {
  return { id: p.id, title: p.title, code: p.code, theme: p.theme, slides: p.slides, live: p.live, updatedAt: p.updatedAt };
}

// --- Router -----------------------------------------------------------------

async function route(req, res) {
  const url = new URL(req.url, 'http://x');
  const parts = url.pathname.split('/').filter(Boolean).map(decodeURIComponent);
  const method = req.method;

  // ---- Seiten
  if (method === 'GET' && (url.pathname === '/' || parts[0] === 'j')) return serveStatic(res, 'join.html');
  if (method === 'GET' && url.pathname === '/admin') { res.writeHead(302, { Location: '/admin/' }); return res.end(); }
  if (method === 'GET' && parts[0] === 'admin') {
    const page = { undefined: 'admin.html', edit: 'editor.html', present: 'present.html', login: 'login.html' }[parts[1]];
    if (!page) { res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }); return res.end('Nicht gefunden'); }
    if (page !== 'login.html' && !isAdmin(req)) { res.writeHead(302, { Location: '/admin/login' }); return res.end(); }
    return serveStatic(res, page);
  }
  if (method === 'GET' && parts[0] === 'static') return serveStatic(res, parts.slice(1).join('/'));
  if (method === 'GET' && parts[0] === 'vendor') return serveStatic(res, 'vendor/' + parts.slice(1).join('/'));
  if (method === 'GET' && parts[0] === 'uploads' && parts.length === 2 && /^[A-Za-z0-9]+\.(png|jpe?g|gif|webp|svg)$/.test(parts[1])) {
    return serveFile(res, path.join(UPLOAD_DIR, parts[1]), { 'Cache-Control': 'public, max-age=31536000, immutable' });
  }
  if (method === 'GET' && url.pathname === '/favicon.ico') return serveStatic(res, 'favicon.svg');

  if (parts[0] !== 'api') { res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }); return res.end('Nicht gefunden'); }

  // ---- Teilnehmer-API
  if (parts[1] === 'join' && method === 'GET') {
    const p = byCode(parts[2]);
    return p ? json(res, 200, { ok: true, title: p.title }) : json(res, 404, { error: 'Code nicht gefunden.' });
  }
  if (parts[1] === 'stream' && method === 'GET') {
    const p = byCode(parts[2]);
    const pid = url.searchParams.get('pid');
    if (!p) return json(res, 404, { error: 'Code nicht gefunden.' });
    if (!validPid(pid)) return json(res, 400, { error: 'Ungültige Teilnehmer-ID' });
    return openStream(req, res, p, { pid, admin: false });
  }
  if (parts[1] === 'respond' && method === 'POST') {
    const p = byCode(parts[2]);
    if (!p) return json(res, 404, { error: 'Code nicht gefunden.' });
    const body = await readJson(req);
    if (!validPid(body.pid)) return json(res, 400, { error: 'Ungültige Teilnehmer-ID' });
    const [status, data] = handleVote(p, body);
    return json(res, status, data);
  }

  // ---- Login
  if (parts[1] === 'login' && method === 'POST') {
    const body = await readJson(req);
    const ok = ADMIN_PASSWORD && typeof body.password === 'string' &&
      crypto.timingSafeEqual(crypto.createHash('sha256').update(body.password).digest(), crypto.createHash('sha256').update(ADMIN_PASSWORD).digest());
    if (!ok) return json(res, 401, { error: ADMIN_PASSWORD ? 'Falsches Passwort.' : 'Moderation ist nur direkt auf dem Rechner möglich, auf dem der Server läuft (oder ADMIN_PASSWORD setzen).' });
    const token = newId(32);
    adminTokens.add(token);
    res.setHeader('Set-Cookie', `nr3admin=${token}; HttpOnly; SameSite=Strict; Path=/`);
    return json(res, 200, { ok: true });
  }

  // ---- Admin-API
  if (parts[1] !== 'admin') return json(res, 404, { error: 'Nicht gefunden' });
  if (!isAdmin(req)) return json(res, 401, { error: 'Nicht angemeldet' });
  // Einfacher CSRF-Schutz: schreibende Admin-Anfragen nur mit eigenem Header
  if (method !== 'GET' && req.headers['x-nr3'] !== '1') return json(res, 403, { error: 'Ungültige Anfrage' });

  const [, , resource, id, sub] = parts;

  if (resource === 'info' && method === 'GET') return json(res, 200, { joinUrls: joinBaseUrls(), port: PORT, passwordSet: !!ADMIN_PASSWORD });

  if (resource === 'upload' && method === 'POST') {
    const type = (req.headers['content-type'] || '').split(';')[0].trim();
    const ext = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/webp': 'webp', 'image/svg+xml': 'svg' }[type];
    if (!ext) return json(res, 415, { error: 'Nur Bilder (PNG, JPG, GIF, WebP, SVG) erlaubt.' });
    const buf = await readBody(req, MAX_UPLOAD);
    if (!buf.length) return json(res, 400, { error: 'Leere Datei' });
    const name = crypto.createHash('sha256').update(buf).digest('hex').slice(0, 24) + '.' + ext;
    fs.writeFileSync(path.join(UPLOAD_DIR, name), buf);
    return json(res, 200, { url: '/uploads/' + name });
  }

  if (resource === 'import-pptx' && method === 'POST') {
    let name = 'praesentation.pptx';
    try { name = decodeURIComponent(req.headers['x-filename'] || name); } catch { /* Standardname */ }
    if (!/\.(pptx|pptm|ppsx|ppsm|ppt|pps|odp)$/i.test(name)) return json(res, 415, { error: 'Bitte eine PowerPoint-Datei (.pptx) wählen.' });
    const tmp = path.join(TMP_DIR, newId(16) + path.extname(name).toLowerCase());
    try {
      const size = await saveBodyToFile(req, tmp, MAX_PPT);
      if (!size) return json(res, 400, { error: 'Leere Datei' });
      const started = Date.now();
      const result = await importPresentation(tmp, name, { tmpDir: TMP_DIR, uploadDir: UPLOAD_DIR, log: m => console.log('  [Import] ' + m) });
      console.log(`  [Import] ${name}: ${result.slides.length} Folien über "${result.method}" in ${((Date.now() - started) / 1000).toFixed(1)} s`);
      return json(res, 200, Object.assign(result, { fileName: name }));
    } finally {
      fs.rmSync(tmp, { force: true });
    }
  }

  if (resource === 'presentations') {
    if (!id) {
      if (method === 'GET') return json(res, 200, [...presentations.values()].sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0)).map(summary));
      if (method === 'POST') {
        const body = await readJson(req);
        return json(res, 200, fullPresentation(createPresentation(body.title, !!body.empty)));
      }
    }
    const p = presentations.get(id);
    if (!p) return json(res, 404, { error: 'Präsentation nicht gefunden' });

    if (!sub) {
      if (method === 'GET') return json(res, 200, fullPresentation(p));
      if (method === 'PUT') {
        const body = await readJson(req);
        if (typeof body.title === 'string') p.title = str(body.title, 200) || 'Ohne Titel';
        if (['light', 'dark', 'blue', 'green'].includes(body.theme)) p.theme = body.theme;
        if (Array.isArray(body.slides)) {
          const seen = new Set();
          p.slides = body.slides.slice(0, 300).map(sanitizeSlide).map(s => { if (seen.has(s.id)) s.id = newId(); seen.add(s.id); return s; });
          const ids = new Set(p.slides.map(s => s.id));
          for (const k of Object.keys(p.responses)) if (!ids.has(k)) delete p.responses[k];
          currentSlide(p);
        }
        p.version = (p.version || 0) + 1;
        scheduleSave(p);
        broadcast(p);
        return json(res, 200, fullPresentation(p));
      }
      if (method === 'DELETE') {
        presentations.delete(p.id);
        clearTimeout(saveTimers.get(p.id));
        saveTimers.delete(p.id);
        fs.rmSync(path.join(PRES_DIR, p.id + '.json'), { force: true });
        const set = streams.get(p.id);
        if (set) for (const c of set) c.res.end();
        streams.delete(p.id);
        return json(res, 200, { ok: true });
      }
    }
    if (sub === 'duplicate' && method === 'POST') {
      const copy = normalizePresentation(JSON.parse(JSON.stringify({
        title: p.title + ' (Kopie)', theme: p.theme, slides: p.slides.map(s => Object.assign({}, s, { id: undefined })),
      })));
      copy.id = newId(12);
      copy.createdAt = Date.now();
      presentations.set(copy.id, copy);
      scheduleSave(copy);
      return json(res, 200, summary(copy));
    }
    if (sub === 'control' && method === 'POST') {
      const [status, data] = handleControl(p, await readJson(req));
      return json(res, status, data);
    }
    if (sub === 'stream' && method === 'GET') return openStream(req, res, p, { admin: true });
    if (sub === 'export.csv' && method === 'GET') {
      const fname = (p.title.replace(/[^\p{L}\p{N} _-]/gu, '').trim() || 'ergebnisse') + '.csv';
      res.writeHead(200, Object.assign({
        'Content-Type': 'text/csv; charset=utf-8',
        'Content-Disposition': `attachment; filename="ergebnisse.csv"; filename*=UTF-8''${encodeURIComponent(fname)}`,
      }, SECURITY_HEADERS));
      return res.end(exportCsv(p));
    }
  }
  return json(res, 404, { error: 'Nicht gefunden' });
}

const server = http.createServer((req, res) => {
  route(req, res).catch(err => {
    if (!res.headersSent) json(res, err.status || 500, { error: err.status ? err.message : 'Interner Fehler' });
    else res.end();
    if (!err.status) console.error(err);
  });
});

loadAll();

server.listen(PORT, HOST, () => {
  const urls = joinBaseUrls();
  console.log('');
  console.log('  Nr3 for PowerPoint läuft!');
  console.log('');
  console.log(`  Moderation (nur auf diesem Rechner):  http://localhost:${PORT}/admin/`);
  console.log('  Teilnehmer im gleichen Netz öffnen:');
  for (const u of urls) console.log(`      ${u}`);
  if (ADMIN_PASSWORD) console.log('  Moderation von anderen Geräten: mit ADMIN_PASSWORD unter /admin/login');
  console.log('');
  console.log('  Beenden mit Strg+C');
  console.log('');
  if (process.env.OPEN_BROWSER === '1') openBrowser(`http://localhost:${PORT}/admin/`);
});

function openBrowser(url) {
  const { exec } = require('child_process');
  const cmd = process.platform === 'win32' ? `start "" "${url}"` : process.platform === 'darwin' ? `open "${url}"` : `xdg-open "${url}"`;
  exec(cmd, () => { /* Fehler ignorieren – Adresse steht in der Konsole */ });
}

server.on('error', err => {
  if (err.code === 'EADDRINUSE') console.error(`Port ${PORT} ist belegt. Starte mit anderem Port, z. B.:  PORT=3001 node server.js`);
  else console.error(err);
  process.exit(1);
});

for (const sig of ['SIGINT', 'SIGTERM']) {
  process.on(sig, () => { flushAll(); process.exit(0); });
}
