/* Gemeinsame Hilfsfunktionen und Folien-Renderer für Nr3 for PowerPoint */
'use strict';

// Versionsprüfung: Seite und Programmdateien müssen zusammenpassen (sonst einmal neu laden,
// z. B. wenn der Browser noch alte Dateien zwischengespeichert hat)
const APP_VERSION = '2026-12-03d';
(() => {
  const meta = document.querySelector('meta[name="nr3-version"]');
  const pageVersion = meta && meta.content;
  if (!pageVersion || pageVersion === APP_VERSION) return;
  const key = 'nr3-reload-' + APP_VERSION + '-' + pageVersion;
  try {
    if (sessionStorage.getItem(key)) return;
    sessionStorage.setItem(key, '1');
  } catch { return; }
  location.reload();
})();

/** Läuft als App vom Home-Bildschirm (iPhone/iPad): neue Fenster öffnen dort Safari mit anderem Speicher */
const IOS_HOME_APP = navigator.standalone === true;

const TYPE_INFO = {
  content: { label: 'Text-Folie', icon: '📝', interactive: false },
  image: { label: 'Bild-Folie', icon: '🖼️', interactive: false },
  canvas: { label: 'PowerPoint-Folie', icon: '🎨', interactive: false },
  join: { label: 'Einladung (QR-Code)', icon: '📲', interactive: false },
  choice: { label: 'Abstimmung', icon: '📊', interactive: true },
  scale: { label: 'Skala', icon: '🎚️', interactive: true },
  wordcloud: { label: 'Wortwolke', icon: '☁️', interactive: true },
  open: { label: 'Freitext', icon: '💬', interactive: true },
  qa: { label: 'Fragen (Q&A)', icon: '🙋', interactive: true },
  quiz: { label: 'Quiz-Frage', icon: '🏆', interactive: true },
  leaderboard: { label: 'Rangliste', icon: '🥇', interactive: false },
};

// Raum-Verbindung (PeerJS): gleicher Präfix für Moderator und Teilnehmende
const PEER_PREFIX = 'nr3-praesentation-v1-';
// Verbindungswege: direkt (WLAN), über STUN (Internet) und – falls das Netzwerk direkte Verbindungen
// blockiert – über die Relais-Server von PeerJS (auch per TCP, das lassen manche Firewalls eher durch).
const ICE_SERVERS = [
  { urls: ['stun:stun.l.google.com:19302', 'stun:stun1.l.google.com:19302'] },
  { urls: 'stun:stun.cloudflare.com:3478' },
  {
    urls: ['turn:eu-0.turn.peerjs.com:3478', 'turn:us-0.turn.peerjs.com:3478', 'turn:eu-0.turn.peerjs.com:3478?transport=tcp', 'turn:us-0.turn.peerjs.com:3478?transport=tcp'],
    username: 'peerjs', credential: 'peerjsp',
  },
];
const peerOptions = () => Object.assign({ debug: 0, config: { iceServers: ICE_SERVERS } }, window.NR3_PEER || {});

// ---------------------------------------------------------------------------
// Ausweichweg („Relais“): Lässt das Netzwerk keine direkte Verbindung zu (Mobilfunk mit geteilten
// Adressen, strenge Firewalls, gesperrte TURN-Server), laufen die kleinen Live-Nachrichten über die
// ohnehin bestehende Verbindung zur Vermittlung. Der PeerJS-Server leitet Signalisierungs-Nachrichten
// an die Ziel-ID weiter; den Absender setzt der Server selbst – er ist nicht fälschbar.
// Wichtig (am echten Server 0.peerjs.com geprüft): Er prüft die Form jeder Nachricht und trennt die
// Verbindung bei allem, was nicht wie ein echter ICE-Kandidat aussieht oder größer als ~20 kB ist.
// Deshalb: Form eines Kandidaten (Zusatzfelder werden durchgereicht) und große Nachrichten in Teilen.
// ---------------------------------------------------------------------------
const RELAY_TAG = 'nr3r';
const RELAY_CID = 'nr3relay'; // eigene Verbindungs-ID – gehört zu keiner echten PeerJS-Verbindung
const RELAY_GAP = 400; // Zustands-Updates über den Ausweichweg höchstens ~2–3 pro Sekunde
function relaySend(peer, dst, payload) {
  const s = peer && peer.socket;
  if (!s || peer.destroyed || peer.disconnected) return false;
  const body = Object.assign({}, payload, {
    candidate: { candidate: '', sdpMid: '0', sdpMLineIndex: 0 }, type: 'data', connectionId: RELAY_CID, [RELAY_TAG]: 1,
  });
  try { s.send({ type: 'CANDIDATE', dst, payload: body }); return true; } catch { return false; }
}
/** Daten über den Ausweichweg – große Nachrichten in Teilen */
function relayData(peer, dst, msg) { sendParts(m => relaySend(peer, dst, { k: 'd', m }), msg); }
/** Relais-Nachrichten empfangen: fn(payload, absenderId). „expire“ = Ziel war nicht (mehr) erreichbar. */
function relayListen(peer, fn) {
  const s = peer && peer.socket;
  if (!s || !s.on) return () => {};
  const handler = m => {
    if (!m || typeof m.src !== 'string') return;
    if (m.type === 'EXPIRE') fn({ k: 'expire' }, m.src);
    else if (m.type === 'CANDIDATE' && m.payload && m.payload[RELAY_TAG] === 1) {
      // PeerJS hebt Kandidaten ohne passende Verbindung auf – unsere nicht aufheben (Speicher)
      try { if (peer._lostMessages) peer._lostMessages.delete(RELAY_CID); } catch { /* egal */ }
      fn(m.payload, m.src);
    }
  };
  s.on('message', handler);
  return () => { try { s.off('message', handler); } catch { /* egal */ } };
}

// Große Nachrichten in Teilen senden: Die direkte Verbindung (PeerJS/JSON) verwirft alles ab ~16 kB,
// die Vermittlung trennt ab ~20 kB. 5000 Zeichen bleiben auch mit Umlauten/Emojis sicher darunter.
const PART_SIZE = 5000;
function sendParts(sendFn, msg) {
  const s = JSON.stringify(msg);
  if (s.length <= PART_SIZE) { sendFn(msg); return; }
  const id = newSlideId(), n = Math.ceil(s.length / PART_SIZE);
  for (let i = 0; i < n; i++) sendFn({ t: '_part', id, i, n, d: s.slice(i * PART_SIZE, (i + 1) * PART_SIZE) });
}
/** Teile wieder zusammensetzen: gibt die ganze Nachricht zurück, null solange noch Teile fehlen */
function partJoiner() {
  const open = new Map();
  return msg => {
    if (!msg || msg.t !== '_part') return msg;
    const { id, i, n, d } = msg;
    if (typeof id !== 'string' || typeof d !== 'string' || !(n > 0 && n <= 400) || !(i >= 0 && i < n)) return null;
    let e = open.get(id);
    if (!e) {
      const now = Date.now();
      for (const [k, v] of open) if (now - v.t > 60000) open.delete(k);
      e = { n, got: 0, d: [], t: now };
      open.set(id, e);
    }
    if (e.d[i] == null) { e.d[i] = d; e.got++; }
    if (e.got < e.n) return null;
    open.delete(id);
    try { return JSON.parse(e.d.join('')); } catch { return null; }
  };
}

/** Präsentations-Seite: nimmt Verbindungen über den Ausweichweg an (wie peer.on('connection')). */
class RelayHub {
  constructor(peer, onConn) {
    this.peer = peer;
    this.onConn = onConn;
    this.conns = new Map(); // Absender-ID -> RelayConn
    this.unlisten = relayListen(peer, (p, src) => this.inbound(p, src));
    // Wer sich ~50 s nicht meldet (Handy aus, Seite zu), ist weg
    this.sweep = setInterval(() => { const now = Date.now(); for (const c of [...this.conns.values()]) if (now - c.last > 50000) c.end(); }, 10000);
  }
  inbound(p, src) {
    let c = this.conns.get(src);
    if (p.k === 'expire') { if (c) c.end(); return; }
    if (p.k === 'syn') {
      const sid = String(p.s || '').slice(0, 40);
      if (c && c.sid === sid) { relaySend(this.peer, src, { k: 'ack', s: sid }); return; } // doppelt angekommen
      if (c) c.end();
      if (this.conns.size >= 400) return;
      c = new RelayConn(this, src, sid);
      c.metadata = { v: String(p.v || '').slice(0, 24) };
      this.conns.set(src, c);
      relaySend(this.peer, src, { k: 'ack', s: sid });
      this.onConn(c);
      return;
    }
    if (!c) { if (p.k !== 'bye') relaySend(this.peer, src, { k: 'bye' }); return; } // unbekannt (z. B. nach Neuladen)
    c.last = Date.now();
    if (p.k === 'd') c.emit('data', p.m);
    else if (p.k === 'ping') relaySend(this.peer, src, { k: 'pong' });
    else if (p.k === 'bye') c.end();
  }
  has(peerId) { return this.conns.has(peerId); }
  destroy() {
    clearInterval(this.sweep);
    for (const c of [...this.conns.values()]) c.close();
    this.unlisten();
  }
}

/** Eine Verbindung über den Ausweichweg – verhält sich wie eine PeerJS-DataConnection. */
class RelayConn {
  constructor(hub, peerId, sid) {
    Object.assign(this, { hub, peer: peerId, sid, open: true, relay: true, last: Date.now(), handlers: {}, pending: {}, timer: null, lastFlush: 0 });
  }
  on(ev, fn) { (this.handlers[ev] = this.handlers[ev] || []).push(fn); return this; }
  emit(ev, ...a) { for (const fn of this.handlers[ev] || []) { try { fn(...a); } catch (e) { console.error(e); } } }
  send(msg) {
    if (!this.open) return;
    if (msg && (msg.t === 'state' || msg.t === 'mod')) {
      // Zustand: nur der neueste zählt – zusammenfassen, um die Vermittlung zu schonen
      this.pending[msg.t] = msg;
      if (!this.timer) this.timer = setTimeout(() => this.flush(), Math.max(0, this.lastFlush + RELAY_GAP - Date.now()));
    } else relayData(this.hub.peer, this.peer, msg);
  }
  flush() {
    this.timer = null;
    this.lastFlush = Date.now();
    const list = Object.values(this.pending);
    this.pending = {};
    for (const m of list) relayData(this.hub.peer, this.peer, m);
  }
  close() { if (this.open) relaySend(this.hub.peer, this.peer, { k: 'bye' }); this.end(); }
  end() {
    if (!this.open) return;
    this.open = false;
    clearTimeout(this.timer);
    if (this.hub.conns.get(this.peer) === this) this.hub.conns.delete(this.peer);
    this.emit('close');
  }
}

/**
 * Handy / Fernbedienung: Verbindung zum Raum. Erst direkt (WebRTC); kommt die nicht schnell zustande,
 * automatisch über den Ausweichweg. Verhält sich wie eine PeerJS-Verbindung: .open, .via ('direct' |
 * 'relay'), .send(), .close(), .on('open' | 'data' | 'close'). 'open' kann ein zweites Mal kommen,
 * wenn die direkte Verbindung doch noch klappt (dann wird gewechselt – z. B. „hello“ neu senden).
 */
function roomLink(peer, hostId, opts = {}) {
  const log = opts.log || (() => {});
  const handlers = {};
  const emit = (ev, ...a) => { for (const fn of handlers[ev] || []) { try { fn(...a); } catch (e) { console.error(e); } } };
  const sid = newSlideId();
  const join = partJoiner(); // große Nachrichten der Präsentation kommen in Teilen
  let ended = false, relayState = null, synTries = 0, synTimer = null, pingTimer = null, lastHeard = 0, unlisten = null, relayAnswered = false;
  // Version mitschicken: so erkennt die Präsentation Handys mit veralteter Seite (ohne Ausweichweg)
  const direct = peer.connect(hostId, { serialization: 'json', reliable: true, metadata: { v: APP_VERSION } });
  const L = {
    open: false, via: null, direct,
    /** Hat die Präsentation geantwortet? (Dann gibt es den Raum – es hakt an der Verbindung selbst) */
    get answered() { return relayAnswered || !!(direct.peerConnection && direct.peerConnection.remoteDescription); },
    get iceState() { return direct.peerConnection ? direct.peerConnection.iceConnectionState : 'unbekannt'; },
    on(ev, fn) { (handlers[ev] = handlers[ev] || []).push(fn); return L; },
    send(msg) {
      if (L.via === 'direct') { if (direct.open) sendParts(m => direct.send(m), msg); }
      else if (L.via === 'relay') relayData(peer, hostId, msg);
    },
    close() { finish(false); },
  };
  const stopRelay = bye => {
    clearTimeout(synTimer); clearInterval(pingTimer);
    if (relayState && bye) relaySend(peer, hostId, { k: 'bye' });
    relayState = null;
    if (unlisten) { unlisten(); unlisten = null; }
  };
  const finish = notify => {
    if (ended) return;
    ended = true;
    clearTimeout(relayTimer);
    const was = L.open;
    L.open = false;
    stopRelay(true);
    try { direct.close(); } catch { /* egal */ }
    if (notify && was) emit('close');
  };
  const lost = why => { log('Ausweichweg getrennt: ' + why); finish(true); };
  const startRelay = why => {
    if (ended || relayState || L.via === 'direct' || peer.destroyed) return;
    clearTimeout(relayTimer);
    log('Direkte Verbindung klappt nicht (' + why + ') – nutze den Ausweichweg über die Vermittlung');
    relayState = 'wait';
    unlisten = relayListen(peer, (p, src) => {
      if (src !== hostId || ended) return;
      if (p.k === 'expire') { if (relayState === 'open' && L.via === 'relay') lost('Präsentation nicht erreichbar'); return; }
      lastHeard = Date.now();
      if (p.k === 'ack' && p.s === sid && relayState === 'wait') {
        relayState = 'open';
        relayAnswered = true;
        clearTimeout(synTimer);
        pingTimer = setInterval(() => {
          if (Date.now() - lastHeard > 40000) lost('keine Antwort mehr');
          else relaySend(peer, hostId, { k: 'ping' });
        }, 15000);
        L.via = 'relay'; L.open = true;
        log('Verbunden über den Ausweichweg ✓');
        emit('open');
      } else if (p.k === 'd' && L.via === 'relay') { const m = join(p.m); if (m) emit('data', m); }
      else if (p.k === 'bye' && relayState === 'open') lost('von der Präsentation beendet');
    });
    const syn = () => {
      if (relayState !== 'wait' || synTries++ >= 4) return;
      relaySend(peer, hostId, { k: 'syn', s: sid, v: APP_VERSION });
      synTimer = setTimeout(syn, 3000);
    };
    syn();
  };
  const relayTimer = setTimeout(() => startRelay('dauert zu lange'), opts.relayAfter == null ? 5000 : opts.relayAfter);
  direct.on('iceStateChanged', st => { log('Direkte Verbindung: ' + st); if (st === 'failed') startRelay('blockiert'); });
  direct.on('open', () => {
    if (ended) return;
    clearTimeout(relayTimer);
    if (relayState) { log('Direkte Verbindung klappt doch – wechsle'); stopRelay(true); }
    L.via = 'direct'; L.open = true;
    log('Direkt verbunden ✓');
    emit('open');
  });
  direct.on('data', m => { if (L.via === 'direct' && (m = join(m))) emit('data', m); });
  direct.on('close', () => { if (L.via === 'direct') finish(true); else if (!L.open) startRelay('nicht zustande gekommen'); });
  direct.on('error', () => { if (L.via === 'direct') finish(true); });
  // Vermittlung weg: der Ausweichweg ist damit auch weg
  peer.on('disconnected', () => { if (L.via === 'relay') lost('Vermittlung getrennt'); });
  return L;
}

function newSlideId() {
  const a = new Uint8Array(10);
  crypto.getRandomValues(a);
  return Array.from(a, b => 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789'[b % 62]).join('');
}

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function h(tag, attrs, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') {
      for (const [prop, val] of Object.entries(v)) {
        if (prop.startsWith('--')) el.style.setProperty(prop, val); else el.style[prop] = val;
      }
    }
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'html') el.innerHTML = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat()) if (c != null && c !== false) el.append(c instanceof Node ? c : document.createTextNode(c));
  return el;
}

let toastTimer;
function toast(msg, ms) {
  let el = document.querySelector('.toast');
  if (!el) { el = h('div', { class: 'toast', role: 'status' }); document.body.append(el); }
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), ms || 2600);
}

/** Einfaches Text-Format: Zeilen mit "- " oder "* " werden Aufzählungen, **fett**, _kursiv_. */
function textToHtml(text) {
  const inline = s => esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/(^|\s)_(.+?)_(?=\s|$)/g, '$1<i>$2</i>');
  const out = [];
  let list = null, para = [];
  const flushPara = () => { if (para.length) { out.push('<p>' + para.map(inline).join('<br>') + '</p>'); para = []; } };
  const flushList = () => { if (list) { out.push('<ul>' + list.map(l => '<li>' + inline(l) + '</li>').join('') + '</ul>'); list = null; } };
  for (const raw of String(text || '').split(/\r?\n/)) {
    const m = raw.match(/^\s*(?:[-*•–]\s+)(.*)$/);
    if (m) { flushPara(); (list = list || []).push(m[1]); }
    else if (!raw.trim()) { flushPara(); flushList(); }
    else { flushList(); para.push(raw.trim()); }
  }
  flushPara(); flushList();
  return out.join('');
}

function qrSvg(text) {
  if (typeof qrcode !== 'function') return '';
  const qr = qrcode(0, 'M');
  qr.addData(text);
  qr.make();
  const n = qr.getModuleCount();
  let d = '';
  for (let y = 0; y < n; y++) for (let x = 0; x < n; x++) if (qr.isDark(y, x)) d += `M${x} ${y}h1v1h-1z`;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="-1 -1 ${n + 2} ${n + 2}" shape-rendering="crispEdges"><rect x="-1" y="-1" width="${n + 2}" height="${n + 2}" fill="#fff"/><path d="${d}" fill="#000"/></svg>`;
}

const COLORS = ['var(--c1)', 'var(--c2)', 'var(--c3)', 'var(--c4)', 'var(--c5)', 'var(--c6)', 'var(--c7)', 'var(--c8)'];
const col = i => COLORS[i % COLORS.length];
/** Schriftfarbe auf einer farbigen Fläche: Weiß, außer die Fläche ist zu hell */
function inkFor(hex) {
  const m = /^#([0-9a-f]{6})$/i.exec(hex || '');
  if (!m) return '#fff';
  const v = [0, 2, 4].map(i => parseInt(m[1].substr(i, 2), 16) / 255).map(c => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  const L = 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2];
  const white = 1.05 / (L + 0.05), dark = (L + 0.05) / 0.064;
  return white >= 3 || white >= dark ? '#fff' : '#1c2030';
}
const pct = (n, total) => (total ? Math.round((n / total) * 100) : 0);
const plural = (n, one, many) => `${n} ${n === 1 ? one : many}`;

// ---------------------------------------------------------------------------
// Ergebnis-Renderer – jeder liefert { el, update(results) }
// ---------------------------------------------------------------------------

function barsRenderer(labels, opts = {}) {
  const el = h('div', { class: 'r-bars' + (labels.length > 6 ? ' many' : '') });
  const bars = labels.map((lab, i) => {
    const fill = h('div', { class: 'fill' });
    const val = h('div', { class: 'val' }, '0');
    const bar = h('div', { class: 'r-bar', style: { '--col': opts.color ? opts.color(i) : col(i) } }, val, fill, h('div', { class: 'lab' }, lab));
    el.append(bar);
    return { fill, val };
  });
  const total = h('div', { class: 'total' });
  el.append(total);
  return {
    el,
    update(counts, voters, mode) {
      const max = Math.max(1, ...counts);
      counts.forEach((c, i) => {
        bars[i].fill.style.height = `calc(${(c / max) * 100}% - 3.5cqw)`;
        bars[i].val.textContent = mode === 'pct' ? pct(c, voters) + ' %' : c;
      });
      total.textContent = plural(voters, 'Stimme', 'Stimmen');
    },
  };
}

function choiceRenderer(slide) {
  if (slide.chart === 'donut') {
    const R = 15.9155; // Umfang = 100
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('viewBox', '0 0 42 42');
    const circles = slide.options.map((_, i) => {
      const c = document.createElementNS('http://www.w3.org/2000/svg', 'circle');
      Object.entries({ cx: 21, cy: 21, r: R, fill: 'none', 'stroke-width': 7, 'stroke-dasharray': '0 100', 'stroke-dashoffset': 25 }).forEach(([k, v]) => c.setAttribute(k, v));
      c.style.stroke = col(i);
      svg.append(c);
      return c;
    });
    const items = slide.options.map((o, i) => {
      const p = h('span', { class: 'pct' }, '0 %');
      return { li: h('li', { style: { '--col': col(i) } }, h('i'), h('span', {}, o), p), p };
    });
    const el = h('div', { class: 'r-donut' }, svg, h('ul', { class: 'r-legend' }, items.map(x => x.li)));
    return {
      el,
      update(r) {
        const sum = r.counts.reduce((a, b) => a + b, 0);
        let offset = 25;
        r.counts.forEach((c, i) => {
          const share = sum ? (c / sum) * 100 : 0;
          circles[i].setAttribute('stroke-dasharray', `${share} ${100 - share}`);
          circles[i].setAttribute('stroke-dashoffset', offset);
          offset -= share;
          items[i].p.textContent = `${c} · ${pct(c, sum)} %`;
        });
      },
    };
  }
  const bars = barsRenderer(slide.options);
  return { el: bars.el, update: r => bars.update(r.counts, r.voters) };
}

function scaleRenderer(slide) {
  const labels = Array.from({ length: slide.max }, (_, i) => String(i + 1));
  const bars = barsRenderer(labels, { color: () => 'var(--s-accent)' });
  const avg = h('div', { class: 'avg' });
  const el = h('div', { class: 'r-scale' }, bars.el,
    h('div', { class: 'ends' }, h('span', {}, slide.minLabel || ''), h('span', {}, slide.maxLabel || '')), avg);
  return {
    el,
    update(r) {
      bars.update(r.counts, r.voters);
      avg.innerHTML = r.average == null ? 'Noch keine Bewertungen' : `Durchschnitt <b>${r.average.toFixed(1).replace('.', ',')}</b> von ${slide.max} <span style="color:var(--s-muted);font-size:.7em">· ${plural(r.voters, 'Stimme', 'Stimmen')}</span>`;
    },
  };
}

function cloudRenderer(slide, ctx) {
  const el = h('div', { class: 'r-cloud' });
  const nodes = new Map();
  return {
    el,
    update(r) {
      const max = Math.max(1, ...r.words.map(w => w.count));
      const shrink = r.words.length > 40 ? 0.65 : r.words.length > 20 ? 0.8 : 1;
      const keep = new Set();
      r.words.forEach((w, i) => {
        const key = w.word.toLocaleLowerCase('de');
        keep.add(key);
        let n = nodes.get(key);
        if (!n) {
          n = h('span', { style: { '--col': col(nodes.size) } }, w.word);
          if (ctx.admin) {
            n.classList.add('admin');
            n.title = 'Klicken zum Entfernen';
            n.addEventListener('click', () => ctx.onModerate && ctx.onModerate('deleteWord', { slideId: slide.id, word: w.word }));
          }
          nodes.set(key, n);
          // zufällige, aber stabile Position: abwechselnd vorne/hinten einfügen
          if (i % 2 && el.firstChild) el.insertBefore(n, el.firstChild); else el.append(n);
        }
        const size = (1.8 + Math.sqrt(w.count / max) * 6.2) * shrink;
        n.style.fontSize = size.toFixed(2) + 'cqw';
        n.title = ctx.admin ? `${w.count}× – klicken zum Entfernen` : `${w.count}×`;
      });
      for (const [key, n] of nodes) if (!keep.has(key)) { n.remove(); nodes.delete(key); }
    },
  };
}

function wallRenderer(slide, ctx) {
  const el = h('div', { class: 'r-wall' });
  const nodes = new Map();
  return {
    el,
    update(r) {
      const keep = new Set(r.entries.map(e => e.id));
      for (const [id, n] of nodes) if (!keep.has(id)) { n.remove(); nodes.delete(id); }
      // neueste zuerst
      [...r.entries].reverse().forEach((e, i) => {
        let n = nodes.get(e.id);
        if (!n) {
          n = h('div', { class: 'note', style: { '--col': col(nodes.size) } }, e.text,
            h('div', { class: 'mod' }, h('button', { title: 'Entfernen', onclick: () => ctx.onModerate('deleteEntry', { slideId: slide.id, entryId: e.id }) }, '✕')));
          nodes.set(e.id, n);
        }
        if (el.children[i] !== n) el.insertBefore(n, el.children[i] || null);
      });
    },
  };
}

function qaRenderer(slide, ctx) {
  const el = h('div', { class: 'r-qa' });
  const nodes = new Map();
  return {
    el,
    update(r) {
      const keep = new Set(r.questions.map(q => q.id));
      for (const [id, n] of nodes) if (!keep.has(id)) { n.el.remove(); nodes.delete(id); }
      r.questions.forEach((q, i) => {
        let n = nodes.get(q.id);
        if (!n) {
          const votes = h('div', { class: 'votes' });
          const done = h('button', { title: 'Als beantwortet markieren', onclick: () => ctx.onModerate('answered', { slideId: slide.id, entryId: q.id }) }, '✓');
          n = {
            votes, done,
            el: h('div', { class: 'q' }, votes, h('div', { class: 'txt' }, q.text),
              h('div', { class: 'mod' }, done, h('button', { title: 'Entfernen', onclick: () => ctx.onModerate('deleteEntry', { slideId: slide.id, entryId: q.id }) }, '✕'))),
          };
          nodes.set(q.id, n);
        }
        n.votes.textContent = '▲ ' + q.votes;
        n.el.classList.toggle('answered', q.answered);
        if (el.children[i] !== n.el) el.insertBefore(n.el, el.children[i] || null);
      });
    },
  };
}

const QUIZ_SHAPES = ['▲', '◆', '●', '■', '★', '⬟'];

/** Quiz: Antwort-Kacheln, Countdown, nach Ablauf Verteilung und richtige Antwort */
function quizRenderer(slide) {
  const timer = h('div', { class: 'q-timer' }, h('span', { class: 'q-sec' }), h('span', { class: 'q-cnt' }));
  const ring = h('div', { class: 'q-bar' }, h('i'));
  const tiles = slide.options.map((o, i) => {
    const count = h('span', { class: 'q-count' });
    const fill = h('i', { class: 'q-fill' });
    const el = h('div', { class: 'q-tile', style: { '--col': col(i), '--ink': `var(--k${(i % 8) + 1}, #fff)` } }, h('span', { class: 'q-shape' }, QUIZ_SHAPES[i % QUIZ_SHAPES.length]), h('span', { class: 'q-label' }, o), count, fill);
    return { el, count, fill };
  });
  const el = h('div', { class: 'r-quiz' + (slide.options.length > 4 ? ' many' : '') }, h('div', { class: 'q-head' }, timer, ring), h('div', { class: 'q-grid' }, tiles.map(t => t.el)));
  let deadline = 0, dur = 1, iv = null;
  const tick = () => {
    if (!el.isConnected && iv) { clearInterval(iv); iv = null; return; }
    const left = Math.max(0, deadline - Date.now());
    timer.firstChild.textContent = Math.ceil(left / 1000) + ' s';
    ring.firstChild.style.width = (left / dur * 100) + '%';
  };
  return {
    el,
    update(r) {
      dur = r.dur || 1;
      timer.lastChild.textContent = plural(r.voters, 'Antwort', 'Antworten');
      el.classList.toggle('done', r.state === 'done');
      if (r.state === 'running') {
        deadline = Date.now() + r.remaining;
        if (!iv) iv = setInterval(tick, 200);
        tick();
      } else {
        if (iv) { clearInterval(iv); iv = null; }
        timer.firstChild.textContent = r.state === 'done' ? '⏱ Zeit um' : Math.round(dur / 1000) + ' s';
        ring.firstChild.style.width = r.state === 'done' ? '0%' : '100%';
      }
      const max = Math.max(1, ...r.counts);
      tiles.forEach((t, i) => {
        const done = r.state === 'done';
        t.count.textContent = done ? String(r.counts[i]) : '';
        t.fill.style.width = done ? (r.counts[i] / max * 100) + '%' : '0';
        t.el.classList.toggle('right', done && i === r.correct);
        t.el.classList.toggle('wrong', done && i !== r.correct);
      });
    },
  };
}

/** Rangliste (Top 10) */
function renderBoard(box, board) {
  box.innerHTML = '';
  if (!board || !board.length) { box.append(h('div', { class: 'r-empty' }, h('div', { class: 'big' }, '🏆'), 'Noch keine Punkte – erst nach einer Quiz-Frage')); return; }
  const max = Math.max(1, board[0].points);
  const medal = r => (r === 1 ? '🥇' : r === 2 ? '🥈' : r === 3 ? '🥉' : r + '.');
  box.append(h('div', { class: 'r-board' }, board.map((e, i) => h('div', { class: 'b-row' + (e.rank <= 3 ? ' top' : ''), style: { '--col': col(i), animationDelay: (i * 70) + 'ms' } },
    h('span', { class: 'b-rank' }, medal(e.rank)), h('span', { class: 'b-name' }, e.name),
    h('span', { class: 'b-bar' }, h('i', { style: { width: (e.points / max * 100) + '%' } })), h('span', { class: 'b-pts' }, e.points.toLocaleString('de-DE'))))));
}

function emptyHint(slide, voters) {
  const msgs = {
    choice: 'Noch keine Stimmen',
    scale: 'Noch keine Bewertungen',
    wordcloud: 'Noch keine Wörter – schickt eure Begriffe!',
    open: 'Noch keine Antworten',
    qa: 'Noch keine Fragen – stellt sie über euer Handy',
  };
  return h('div', { class: 'r-empty' }, h('div', { class: 'big' }, '0'), msgs[slide.type] || '');
}

function hasData(slide, r) {
  if (slide.type === 'quiz') return !!r;
  if (!r) return false;
  if (slide.type === 'wordcloud') return r.words.length > 0;
  if (slide.type === 'open') return r.entries.length > 0;
  if (slide.type === 'qa') return r.questions.length > 0;
  return r.voters > 0;
}

const RENDERERS = { choice: choiceRenderer, scale: scaleRenderer, wordcloud: cloudRenderer, open: wallRenderer, qa: qaRenderer, quiz: quizRenderer };

// ---------------------------------------------------------------------------
// SlideView: rendert eine Folie in ein .stage-Element und aktualisiert Ergebnisse
// ---------------------------------------------------------------------------

class SlideView {
  constructor(stage, ctx = {}) {
    this.stage = stage;
    this.ctx = Object.assign({ admin: false, onModerate: () => {} }, ctx);
    this.key = null;
    if (this.ctx.admin) stage.classList.add('admin-mode');
  }

  /**
   * @param {object} o  { slide, theme, design, results, code, locked, hideResults, hiddenText, audience, showJoin }
   *   design: Design aus einer importierten PowerPoint (Hintergrund, Grafiken, Farben, Schriften, Bereiche)
   */
  render(o) {
    const slide = o.slide;
    this.stage.dataset.theme = o.theme || 'light';
    this.applyPalette(o.design);
    if (!slide) {
      this.stage.innerHTML = '';
      this.stage.append(h('div', { class: 's-inner s-cover' }, h('div', { class: 's-title s-placeholder' }, 'Keine Folien')));
      this.key = null;
      return;
    }
    const info = TYPE_INFO[slide.type];
    const key = JSON.stringify([slide, o.code, o.theme, o.design ? o.design.id : '', !!o.hideResults, o.hiddenText || '', o.showJoin !== false]);
    if (key !== this.key) {
      this.key = key;
      this.build(o);
    }
    if (info.interactive) this.updateResults(o);
    if (slide.type === 'leaderboard' && this.boardBox) {
      const bk = JSON.stringify(o.board || null);
      if (bk !== this.boardKey) { this.boardKey = bk; renderBoard(this.boardBox, o.board); }
    }
    if (this.meta) {
      this.meta.innerHTML = '';
      if (info.interactive) {
        if (o.locked) this.meta.append(h('span', { class: 's-badge locked' }, '🔒 Abstimmung geschlossen'));
        if (o.audience != null) this.meta.append(h('span', { class: 's-badge' }, `👥 ${o.audience} online`));
      }
    }
  }

  /** Farben & Schriften der Präsentation als CSS-Variablen setzen (oder entfernen) */
  applyPalette(design) {
    const st = this.stage.style;
    const names = ['--s-bg', '--s-text', '--s-muted', '--s-accent', '--s-panel', '--s-font', '--s-head-font', ...[1, 2, 3, 4, 5, 6, 7, 8].flatMap(i => ['--c' + i, '--k' + i])];
    const p = design && design.palette;
    this.stage.classList.toggle('designed', !!p);
    if (!p) { names.forEach(n => st.removeProperty(n)); return; }
    st.setProperty('--s-bg', p.bg);
    st.setProperty('--s-text', p.text);
    st.setProperty('--s-muted', p.muted);
    st.setProperty('--s-accent', p.accent);
    st.setProperty('--s-panel', p.panel);
    const fc = typeof Canvas !== 'undefined' ? Canvas.fontCss : (f => (f ? `"${f}", sans-serif` : 'inherit'));
    st.setProperty('--s-font', p.font ? fc(p.font) : 'inherit');
    st.setProperty('--s-head-font', p.headFont ? fc(p.headFont) : 'inherit');
    const cols = p.colors.length ? p.colors : [p.accent];
    for (let i = 0; i < 8; i++) { st.setProperty('--c' + (i + 1), cols[i % cols.length]); st.setProperty('--k' + (i + 1), inkFor(cols[i % cols.length])); }
  }

  build(o) {
    this.parts = {};
    this.layoutRoot = this.stage;
    this.stage.classList.remove('boxed');
    this.buildSlide(o);
    this.applyBox(o.slide.box);
  }

  /** Vom Nutzer verschobene/vergrößerte Bereiche (Titel, Ergebnis, QR-Kasten) anwenden – Angaben in % der Folie */
  applyBox(box) {
    const P = this.parts;
    if (!box || !P) return;
    let any = false;
    for (const k of ['title', 'body']) {
      const r = box[k], el = P[k];
      if (!r || !el) continue;
      any = true;
      el.classList.add('boxed-part');
      Object.assign(el.style, { position: 'absolute', left: r.x + '%', top: r.y + '%', width: r.w + '%', height: r.h + '%', right: 'auto', bottom: 'auto' });
    }
    const j = box.join;
    if (j && P.join) {
      any = true;
      Object.assign(P.join.style, { left: j.x + '%', top: j.y + '%', right: 'auto', bottom: 'auto', transformOrigin: '0 0', transform: j.f && j.f !== 1 ? `scale(${j.f})` : '' });
    }
    if (any) this.stage.classList.add('boxed');
    if (box.body && this.meta && this.metaFollowsBody) {
      Object.assign(this.meta.style, { left: box.body.x + '%', top: `calc(${Math.min(box.body.y + box.body.h, 95)}% + 0.6cqw)` });
    }
  }

  buildSlide(o) {
    const { slide } = o;
    const info = TYPE_INFO[slide.type];
    const st = this.stage;
    st.innerHTML = '';
    st.classList.toggle('interactive', info.interactive && o.showJoin !== false);
    this.renderer = null;
    this.metaFollowsBody = false;
    this.resultBox = null;
    this.boardBox = null;
    this.boardKey = null;
    this.meta = null;

    if (slide.type === 'canvas') {
      if (typeof Canvas !== 'undefined') st.append(Canvas.render(slide).wrap);
      return;
    }

    if (o.design && typeof Canvas !== 'undefined' && (info.interactive || ['join', 'content', 'leaderboard'].includes(slide.type))) {
      this.buildDesigned(o, o.design);
      return;
    }

    if (slide.type === 'join') {
      st.append(h('div', { class: 's-inner s-joinslide' }, joinText(slide, o.code), h('div', { class: 'js-qr', html: o.code ? qrSvg(joinLink(o.code)) : '' })));
      return;
    }

    if (slide.type === 'image') {
      if (slide.image) st.append(h('img', { class: 's-full', src: imgSrc(slide.image), alt: slide.title || '' }));
      else st.append(h('div', { class: 's-inner s-cover' }, h('div', { class: 's-title s-placeholder' }, 'Bild hochladen …')));
      return;
    }

    const inner = h('div', { class: 's-inner' });
    st.append(inner);

    if (slide.type === 'leaderboard') {
      this.parts.title = h('div', { class: 's-title' }, slide.title || 'Rangliste');
      this.boardBox = this.parts.body = h('div', { class: 's-body' });
      inner.append(this.parts.title, this.boardBox);
      return;
    }

    if (slide.type === 'content') {
      const hasText = !!(slide.text || '').trim();
      const title = this.parts.title = h('div', { class: 's-title' + (slide.title ? '' : ' s-placeholder') }, slide.title || (slide.image || hasText ? '' : 'Titel'));
      const text = h('div', { class: 's-text', html: textToHtml(slide.text) });
      if (slide.image) {
        this.parts.body = h('div', { class: 's-body' }, h('div', { class: 's-split' }, text, h('img', { src: imgSrc(slide.image), alt: '' })));
        inner.append(title, this.parts.body);
      } else if (!hasText || (slide.text.split('\n').length <= 2 && !/^\s*[-*•–]\s/m.test(slide.text))) {
        inner.classList.add('s-cover');
        inner.append(title, text);
        if (hasText) this.parts.body = text;
      } else {
        this.parts.body = h('div', { class: 's-body' }, text);
        inner.append(title, this.parts.body);
      }
      return;
    }

    // interaktiv
    this.parts.title = h('div', { class: 's-title' + (slide.title ? '' : ' s-placeholder') }, slide.title || 'Deine Frage …');
    this.resultBox = this.parts.body = h('div', { class: 's-body' });
    inner.append(this.parts.title, this.resultBox);
    if (o.showJoin !== false) { this.parts.join = joinBox(o.code); st.append(this.parts.join); }
    this.meta = h('div', { class: 's-meta' });
    st.append(this.meta);
    this.renderer = RENDERERS[slide.type](slide, this.ctx);
    this.showingEmpty = null;
  }

  /** Folie im Design der importierten PowerPoint: Hintergrund + Vorlagen-Grafiken, Titel- und Inhaltsbereich */
  /**
   * Folie im Look der importierten PowerPoint: Hintergrund, Schriften, Titelfarbe und kleine Elemente am Rand
   * (Logo, Fußzeile) aus der Vorlage – aber ein festes, gut lesbares Layout. Große Deko-Grafiken der Vorlage
   * werden weggelassen, damit nichts überlappt.
   */
  buildDesigned(o, d) {
    const { slide } = o;
    const info = TYPE_INFO[slide.type];
    const st = this.stage;
    st.classList.remove('interactive');
    st.classList.toggle('designed-dark', !!d.dark);
    const T = d.title, ar = d.aspect;
    const H = v => v * ar; // Höhe in % der Folienhöhe aus cqw (Breiten-%) umrechnen
    const place = (el, r) => Object.assign(el.style, { left: r.x + '%', top: r.y + '%', width: r.w + '%', height: r.h + '%' });

    // feste Bereiche: Titel oben, Inhalt darunter (in % der Folie)
    const mx = 5.5, top = H(4.2);
    const titleH = H(9.5);
    const bodyTop = top + titleH + H(1.8);
    const bodyBottom = 100 - H(6.5);
    const showJoin = info.interactive && o.showJoin !== false;
    const titleW = 100 - 2 * mx - (showJoin ? 36 : 0);

    // Hintergrund + kleine Randelemente der Vorlage – aber nichts, was unter Titel, QR-Kasten oder Inhalt läge
    const B = slide.box || {};
    const busy = [B.title || { x: mx, y: top, w: titleW, h: titleH }, B.body || { x: mx, y: bodyTop, w: 100 - 2 * mx, h: bodyBottom - bodyTop }];
    if (showJoin) busy.push(Object.assign(B.join ? { x: B.join.x, y: B.join.y, w: 32 * (B.join.f || 1), h: H(10.5) * (B.join.f || 1) } : { x: 62, y: 0, w: 38, h: top + H(10.5) }, { join: true }));
    const rectOf = it => it.kind === 'line'
      ? { x: Math.min(it.x1, it.x2), y: Math.min(it.y1, it.y2), w: Math.max(0.5, Math.abs(it.x2 - it.x1)), h: Math.max(0.5, Math.abs(it.y2 - it.y1)) }
      : it;
    const overlap = (a, b) => Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)) * Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y));
    // Linien und durchgehende Balken dürfen unter dem QR-Kasten weiterlaufen (er hat einen eigenen Hintergrund)
    const free = it => { const r = rectOf(it); const area = Math.max(0.01, r.w * r.h); const band = Math.min(r.w, r.h) <= 3 || r.w >= 50 || r.h >= 50; return busy.every(b => (b.join && band) || overlap(r, b) / area < 0.2); };
    const deco = (d.items || []).filter(it => Canvas.isDecoration(it) && (Canvas.isBackdrop(it) || free(it)));
    const { wrap, cv } = Canvas.render({ aspect: d.aspect, bg: d.bg, items: deco });
    st.append(wrap);
    const lay = h('div', { class: 's-design' });
    cv.append(lay);
    this.layoutRoot = lay;

    let join = null;
    if (showJoin) {
      const q = 8; // QR-Größe in cqw
      join = joinBox(o.code, q);
      join.classList.add('d-join');
      Object.assign(join.style, { right: '2.5%', top: `calc(${top}% - 0.8cqw)` });
    }
    const titleText = slide.title || (info.interactive ? 'Deine Frage …' : slide.type === 'join' ? 'Macht mit!' : slide.type === 'leaderboard' ? 'Rangliste' : 'Titel');
    const title = h('div', { class: 'd-title' + (slide.title ? '' : ' s-placeholder') }, h('div', {}, titleText));
    place(title, { x: mx, y: top, w: titleW, h: titleH });
    // Schriftgröße: wie in der Vorlage, aber begrenzt – lange Titel etwas kleiner
    let size = Math.min(Math.max(T.size || 4.2, 3), 4.6);
    if (titleText.length > 45) size = Math.min(size, 3.4);
    if (titleText.length > 80) size = Math.min(size, 2.8);
    Object.assign(title.style, {
      fontSize: size + 'cqw', fontWeight: T.bold ? '700' : '600', fontStyle: T.italic ? 'italic' : '',
      textAlign: 'left', color: T.color || '', alignItems: 'flex-end', justifyContent: 'flex-start',
      textTransform: T.caps ? 'uppercase' : '', fontFamily: T.font ? Canvas.fontCss(T.font) : '',
    });
    lay.append(title);
    if (join) lay.append(join);
    this.parts.title = title;
    this.parts.join = join;

    const body = h('div', { class: 's-body d-body' });
    place(body, { x: mx, y: bodyTop, w: 100 - 2 * mx, h: bodyBottom - bodyTop });
    if (d.body && d.body.color) body.style.color = d.body.color;
    if (d.body && d.body.font) body.style.fontFamily = Canvas.fontCss(d.body.font);
    lay.append(body);
    this.parts.body = body;

    if (slide.type === 'join') {
      body.classList.add('s-joinslide');
      body.append(joinText(slide, o.code, true), h('div', { class: 'js-qr', html: o.code ? qrSvg(joinLink(o.code)) : '' }));
      return;
    }
    if (slide.type === 'leaderboard') { this.boardBox = body; return; }
    if (slide.type === 'content') {
      const text = h('div', { class: 's-text', html: textToHtml(slide.text) });
      if (slide.image) body.append(h('div', { class: 's-split' }, text, h('img', { src: imgSrc(slide.image), alt: '' })));
      else body.append(text);
      return;
    }
    this.resultBox = body;
    this.meta = h('div', { class: 's-meta d-meta' });
    Object.assign(this.meta.style, { left: mx + '%', top: `calc(${bodyBottom}% + 0.6cqw)` });
    this.metaFollowsBody = true;
    lay.append(this.meta);
    this.renderer = RENDERERS[slide.type](slide, this.ctx);
    this.showingEmpty = null;
  }

  updateResults(o) {
    if (!this.resultBox) return;
    const r = o.results;
    if (o.hideResults && o.slide.type !== 'qa') {
      const n = r ? r.voters : 0;
      this.resultBox.innerHTML = '';
      this.resultBox.append(h('div', { class: 'r-hidden' }, h('div', { class: 'big' }, String(n)), n === 1 ? 'Antwort' : 'Antworten', h('div', { style: { fontSize: '1.5cqw', marginTop: '1.5cqw' } }, o.hiddenText || 'Ergebnisse werden gleich gezeigt')));
      this.showingEmpty = 'hidden';
      return;
    }
    const empty = !hasData(o.slide, r);
    if (empty) {
      if (this.showingEmpty !== true) { this.resultBox.innerHTML = ''; this.resultBox.append(emptyHint(o.slide)); this.showingEmpty = true; }
      return;
    }
    if (this.showingEmpty !== false) {
      this.resultBox.innerHTML = '';
      this.resultBox.append(this.renderer.el);
      this.showingEmpty = false;
    }
    this.renderer.update(r);
  }
}

/** Kasten "Mitmachen auf … Code …" (oben rechts auf Abstimmungsfolien) */
function joinBox(code, qrSize) {
  const qr = h('div', { class: 'qr', html: code ? qrSvg(joinLink(code)) : '' });
  if (qrSize) { qr.style.width = qrSize + 'cqw'; qr.style.height = qrSize + 'cqw'; }
  return h('div', { class: 's-join' }, qr,
    h('div', {}, 'Mitmachen auf', h('div', { class: 'url' }, shortJoinUrl()), code ? ['Code ', h('b', {}, formatCode(code))] : 'Raum wird geöffnet …'));
}

/** Text der Einladungsfolie */
function joinText(slide, code, noTitle) {
  return h('div', { class: 'js-text' },
    noTitle ? null : h('div', { class: 's-title' }, slide.title || 'Macht mit!'),
    h('div', { class: 'js-step' }, '1. Handy-Kamera auf den QR-Code richten'),
    h('div', { class: 'js-step' }, '2. oder ', h('b', {}, shortJoinUrl()), ' öffnen'),
    h('div', { class: 'js-step' }, '3. Code eingeben:'),
    h('div', { class: 'js-code' }, code ? formatCode(code) : '…'));
}

function formatCode(code) {
  return String(code || '');
}

/** Basis-Adresse der App (Ordner von index.html), z. B. https://name.github.io/repo/ */
function appBase() { return new URL('.', location.href).href; }
// Mit Versionsangabe: ein frisch gescannter QR-Code lädt sicher die aktuelle Seite (nicht aus dem Browser-Zwischenspeicher)
function joinLink(code) { return appBase() + '?r=' + encodeURIComponent(code) + '&v=' + encodeURIComponent(APP_VERSION); }
function shortJoinUrl() { return appBase().replace(/^https?:\/\//, '').replace(/\/$/, ''); }

/** Beispiel-Rangliste für die Vorschau im Editor */
const DEMO_BOARD = [['Sonnenschein', 4720], ['Kaffeejunkie', 4310], ['Team Nord', 3980], ['Mia', 3105], ['Anonym 482', 2600]].map(([name, points], i) => ({ name, points, rank: i + 1 }));

/** Beispiel-Ergebnisse für die Vorschau im Editor */
function demoResults(slide) {
  const rnd = (i, m) => ((i * 7919 + 13) % m) + 1;
  switch (slide.type) {
    case 'choice': { const counts = slide.options.map((_, i) => rnd(i + 3, 12)); return { type: 'choice', counts, voters: counts.reduce((a, b) => a + b, 0) }; }
    case 'scale': { const counts = Array.from({ length: slide.max }, (_, i) => rnd(i + 1, 9)); const n = counts.reduce((a, b) => a + b, 0); return { type: 'scale', counts, voters: n, average: counts.reduce((a, c, i) => a + c * (i + 1), 0) / n }; }
    case 'wordcloud': return { type: 'wordcloud', voters: 12, words: ['Austausch', 'Ideen', 'Klarheit', 'Kaffee', 'Ergebnisse', 'Spaß', 'Neues lernen', 'Feedback', 'Motivation', 'Teamgeist'].map((w, i) => ({ word: w, count: Math.max(1, 9 - i) })) };
    case 'open': return { type: 'open', voters: 3, entries: [{ id: 'a', text: 'Mehr Zeit für Fragen wäre super.' }, { id: 'b', text: 'Die Beispiele aus der Praxis haben sehr geholfen!' }, { id: 'c', text: 'Gerne die Folien danach teilen.' }] };
    case 'quiz': { const counts = slide.options.map((_, i) => (i === slide.correct ? 9 : rnd(i + 2, 4))); return { type: 'quiz', counts, voters: counts.reduce((a, b) => a + b, 0), state: 'done', remaining: 0, dur: slide.time * 1000, correct: slide.correct }; }
    case 'qa': return { type: 'qa', voters: 2, questions: [{ id: 'a', text: 'Wann geht es mit Phase 2 los?', votes: 7, answered: false }, { id: 'b', text: 'Wer ist unser Ansprechpartner?', votes: 3, answered: false }] };
  }
  return null;
}

// ---------------------------------------------------------------------------
// PowerPoint-Import
// ---------------------------------------------------------------------------


/** Overlay mit Fortschrittsanzeige */
function busyOverlay(text, opts = {}) {
  const label = h('div', { class: 'busy-text' }, text);
  const sub = h('div', { class: 'busy-sub' });
  const bar = h('div', { class: 'busy-bar' }, h('i'));
  const o = {
    cancelled: false,
    set(t, s) { label.textContent = t; if (s !== undefined) sub.textContent = s; },
    progress(frac) { bar.classList.toggle('indeterminate', frac == null); bar.firstChild.style.width = frac == null ? '' : Math.round(frac * 100) + '%'; },
    close() { el.remove(); },
  };
  const cancel = opts.cancel === false ? null : h('button', { class: 'btn small ghost', style: { marginTop: '12px' }, onclick: () => { o.cancelled = true; cancel.disabled = true; cancel.textContent = 'Wird abgebrochen …'; } }, 'Abbrechen');
  const el = h('div', { class: 'busy', role: 'status', 'aria-live': 'polite' }, h('div', { class: 'busy-box card' }, h('div', { class: 'spinner' }), label, bar, sub, cancel));
  document.body.append(el);
  return o;
}

/** Fehler für „vom Nutzer abgebrochen“ */
const abortError = () => Object.assign(new Error('Abgebrochen'), { name: 'AbortError' });

function importSummary(result) {
  const how = { pdf: 'aus PDF, originalgetreu als Bild', pptx: 'formatgetreu und bearbeitbar', images: 'Bilder' }[result.method] || '';
  return `${plural(result.slides.length, 'Folie', 'Folien')} importiert (${how})`;
}

// ---------------------------------------------------------------------------
// Fehleranzeige (bleibt stehen, bis sie geschlossen wird)
// ---------------------------------------------------------------------------

// ---------------------------------------------------------------------------
// Fehlercodes: Jede Fehlermeldung hat eine kurze Nummer, die man einfach weitergeben kann.
// Alle Fehler werden auf dem Gerät gespeichert (Systemcheck → „Letzte Fehler“), auch wenn die
// Meldung schnell wieder verschwindet. Liste der Codes: README.md → „Fehlercodes“.
// ---------------------------------------------------------------------------
const ERROR_CODES = {
  E100: 'Unerwarteter Programmfehler',
  E110: 'Browser-Speicher nicht verfügbar (privates Fenster?)',
  E111: 'Browser-Speicher blockiert (anderes Nr3-Fenster)',
  E112: 'Browser-Speicher antwortet nicht',
  E113: 'Speichern fehlgeschlagen',
  E114: 'Browser-Speicher voll',
  E120: 'Präsentation nicht gefunden',
  E121: 'Präsentation konnte nicht geladen werden',
  E130: 'Import fehlgeschlagen',
  E131: 'Datei konnte nicht übernommen werden',
  E132: 'Bild konnte nicht übernommen werden',
  E133: 'Gesicherte Datei konnte nicht geöffnet werden',
  E140: 'Präsentation konnte nicht angelegt werden',
  E141: 'Einladung nicht möglich',
  E200: 'Präsentation: Vermittlung nicht erreichbar',
  E201: 'Präsentation: Verbindung zur Vermittlung unterbrochen',
  E210: 'Präsentation: Handy mit alter Mitmach-Seite',
  E211: 'Präsentation: Handy konnte nicht verbinden (auch nicht über den Ausweichweg)',
  E300: 'Handy: Vermittlung nicht erreichbar',
  E301: 'Handy: Raum nicht geöffnet',
  E302: 'Handy: Raum gefunden, Netzwerk lässt keine Verbindung zu',
  E303: 'Handy: Verbindung fehlgeschlagen',
  E304: 'Handy: Verbindung zur Präsentation unterbrochen',
  E310: 'Fernbedienung: Präsentation nicht erreichbar',
  E311: 'Fernbedienung: Zugang verweigert',
};
const ERROR_LOG_KEY = 'nr3-errors';
/** Fehler mit Code merken (max. 40, neueste zuletzt) – liefert den Code zurück */
function logError(code, detail) {
  code = ERROR_CODES[code] ? code : 'E100';
  try {
    const list = JSON.parse(localStorage.getItem(ERROR_LOG_KEY) || '[]');
    const page = location.pathname.split('/').pop() || 'index.html';
    const d = String(detail || '').slice(0, 600);
    const last = list[list.length - 1];
    // gleiche Meldung kurz hintereinander nur einmal
    if (!(last && last.code === code && last.detail === d && Date.now() - last.t < 30000)) {
      list.push({ t: Date.now(), code, page, v: APP_VERSION, detail: d });
      localStorage.setItem(ERROR_LOG_KEY, JSON.stringify(list.slice(-40)));
    }
  } catch { /* ohne Speicher */ }
  return code;
}
function errorLog() { try { return JSON.parse(localStorage.getItem(ERROR_LOG_KEY) || '[]'); } catch { return []; } }
/** Code eines Fehlers (Fehler aus dem Speicher bringen ihren eigenen Code mit) */
const codeOf = (e, fallback) => (e && ERROR_CODES[e.code] ? e.code : e && e.name === 'QuotaExceededError' ? 'E114' : fallback || 'E100');
/** Kleines Code-Schildchen für Meldungen */
const errBadge = code => h('span', { class: 'err-code', title: ERROR_CODES[code] || '' }, 'Fehlercode ' + code);

function showError(title, details, hint, code) {
  code = logError(code || 'E100', title + (details ? ' – ' + details : ''));
  document.querySelectorAll('.err-dialog').forEach(d => d.remove());
  const pre = details ? h('pre', { class: 'err-details' }, details) : null;
  const copy = h('button', { class: 'btn small', onclick: async () => {
    const text = `Fehlercode ${code}: ${title}\n${details || ''}\n\nVersion ${APP_VERSION}\n${navigator.userAgent}\n${location.href}`;
    try { await navigator.clipboard.writeText(text); toast('Kopiert'); }
    catch { if (pre) { const r = document.createRange(); r.selectNodeContents(pre); const s = getSelection(); s.removeAllRanges(); s.addRange(r); toast('Text markiert – jetzt kopieren'); } }
  } }, 'Fehlertext kopieren');
  const close = () => el.remove();
  const el = h('div', { class: 'err-dialog', role: 'alertdialog', 'aria-modal': 'true' },
    h('div', { class: 'card err-box' },
      h('h2', {}, '⚠️ ' + title),
      errBadge(code),
      hint ? h('p', {}, hint) : null,
      pre,
      h('div', { class: 'err-actions' }, copy, h('a', { class: 'btn small ghost', href: appBase() + 'check.html' }, 'Systemcheck'), h('button', { class: 'btn primary', onclick: close }, 'OK'))));
  el.addEventListener('click', e => { if (e.target === el) close(); });
  document.body.append(el);
}

/** Fehler als Hinweis unten (bleibt länger stehen als ein normaler Hinweis und wird gemerkt) */
function errorToast(code, msg) {
  code = logError(code, msg);
  toast(msg + ' · Fehlercode ' + code, 9000);
}

// Unerwartete Fehler sichtbar machen statt stillschweigend zu scheitern
(() => {
  let last = '';
  const report = (msg, stack) => {
    const text = String(msg || 'Unbekannter Fehler');
    if (text === last || /ResizeObserver|Script error\.?$/i.test(text)) return;
    last = text;
    if (!document.body) { logError('E100', text); return; }
    showError('Etwas ist schiefgelaufen', text + (stack ? '\n\n' + String(stack).split('\n').slice(0, 4).join('\n') : ''),
      'Bitte die Seite neu laden. Falls es wieder passiert, schick mir den Fehlercode (oder kopiere den Fehlertext).', 'E100');
  };
  window.addEventListener('error', e => { if (e.error || e.message) report(e.message, e.error && e.error.stack); });
  window.addEventListener('unhandledrejection', e => { const r = e.reason; report(r && r.message ? r.message : r, r && r.stack); });
})();


// ---------------------------------------------------------------------------
// Einladen: QR-Code, Link, Raumcode
// ---------------------------------------------------------------------------

/** QR-Code als PNG-Bild (mit Raumcode darunter) */
function qrPngBlob(text, caption) {
  const qr = qrcode(0, 'M');
  qr.addData(text);
  qr.make();
  const n = qr.getModuleCount(), cell = Math.max(8, Math.floor(1000 / (n + 8))), margin = cell * 4;
  const size = n * cell + margin * 2, capH = caption ? Math.round(cell * 9) : 0;
  const c = document.createElement('canvas');
  c.width = size; c.height = size + capH;
  const x = c.getContext('2d');
  x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
  x.fillStyle = '#000';
  for (let r = 0; r < n; r++) for (let k = 0; k < n; k++) if (qr.isDark(r, k)) x.fillRect(margin + k * cell, margin + r * cell, cell, cell);
  if (caption) {
    x.font = `700 ${Math.round(cell * 4.2)}px "Segoe UI", Helvetica, Arial, sans-serif`;
    x.textAlign = 'center';
    x.fillText(caption, size / 2, size + capH * 0.45);
  }
  return new Promise(res => c.toBlob(b => res(b), 'image/png'));
}

async function copyText(text, fallbackInput) {
  try { await navigator.clipboard.writeText(text); toast('Kopiert'); return true; }
  catch {
    if (fallbackInput) { fallbackInput.focus(); fallbackInput.select(); try { document.execCommand('copy'); toast('Kopiert'); return true; } catch { /* egal */ } }
    toast('Bitte Link markieren und kopieren');
    return false;
  }
}

/** Einladungsfenster: QR-Code, Link, Raumcode, Kopieren/Teilen/Speichern */
function inviteDialog({ code, title, live }) {
  document.querySelectorAll('.invite-dialog').forEach(d => d.remove());
  const link = joinLink(code);
  const onKey = e => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); close(); } };
  const close = () => { el.remove(); document.removeEventListener('keydown', onKey, true); };
  const input = h('input', { type: 'text', readonly: true, value: link, 'aria-label': 'Teilnehmer-Link', onclick: e => e.target.select() });
  const canShare = !!navigator.share;
  const share = async () => {
    try { await navigator.share({ title: 'Mitmachen: ' + (title || 'Präsentation'), text: `Mach mit bei „${title || 'Präsentation'}“ – Code ${code}`, url: link }); }
    catch (e) { if (e && e.name !== 'AbortError') copyText(link, input); }
  };
  const saveQr = async () => {
    const blob = await qrPngBlob(link, 'Code ' + code);
    const name = `QR-Code ${(title || 'Nr3').replace(/[\\/:*?"<>|]/g, '')}.png`;
    const file = typeof File === 'function' ? new File([blob], name, { type: 'image/png' }) : null;
    // iPad/iPhone: über "Teilen" lässt sich das Bild sichern oder direkt in eine App geben
    if (file && navigator.canShare && navigator.canShare({ files: [file] }) && /iPad|iPhone|Macintosh.*Mobile|Android/i.test(navigator.userAgent + (navigator.maxTouchPoints > 1 ? ' Mobile' : ''))) {
      try { await navigator.share({ files: [file], title: name }); return; } catch (e) { if (e && e.name === 'AbortError') return; }
    }
    downloadFile(blob, name);
  };
  const el = h('div', { class: 'invite-dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Teilnehmer einladen' },
    h('div', { class: 'card invite-box' },
      h('button', { class: 'btn ghost small invite-x', onclick: close, 'aria-label': 'Schließen' }, '✕'),
      h('h2', {}, '📲 Teilnehmer einladen'),
      title ? h('p', { class: 'hint' }, title) : null,
      h('div', { class: 'invite-qr', html: qrSvg(link) }),
      h('div', { class: 'invite-code' }, 'Raumcode ', h('b', {}, code)),
      input,
      h('div', { class: 'invite-actions' },
        h('button', { class: 'btn primary', onclick: () => copyText(link, input) }, '🔗 Link kopieren'),
        canShare ? h('button', { class: 'btn', onclick: share }, '📤 Teilen') : null,
        h('button', { class: 'btn', onclick: saveQr }, '⬇ QR-Code als Bild')),
      h('p', { class: 'hint invite-note' }, live
        ? 'Der Raum ist offen – wer den QR-Code scannt, ist sofort dabei.'
        : 'Du kannst Link und QR-Code schon jetzt verschicken oder in deine eigene PowerPoint einfügen. Mitmachen geht, sobald du auf „▶ Präsentieren“ klickst – der Code bleibt gleich.')));
  el.addEventListener('click', e => { if (e.target === el) close(); });
  document.addEventListener('keydown', onKey, true);
  document.body.append(el);
  const first = el.querySelector('.invite-actions .btn');
  if (first) first.focus({ preventScroll: true });
  return el;
}

/** Datei herunterladen (unabhängig von live.js) */
function downloadFile(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
