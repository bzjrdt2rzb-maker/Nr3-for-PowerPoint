/*
 * Live-Raum im Browser des Moderators.
 * Teilnehmende verbinden sich per Raumcode direkt mit diesem Browser (PeerJS / WebRTC).
 * Der öffentliche PeerJS-Dienst vermittelt nur den Verbindungsaufbau;
 * Fragen und Antworten laufen direkt zwischen den Geräten.
 */
'use strict';


const MAX_TEXT = 280;
const REACTIONS = ['👍', '❤️', '😂', '👏', '😮', '❓'];
const MAX_WORD = 30;

// ---------------------------------------------------------------------------
// Abstimmungslogik
// ---------------------------------------------------------------------------

function responsesFor(live, slide) {
  let r = live.responses[slide.id];
  if (!r) {
    r = slide.type === 'qa' ? { questions: [] } : slide.type === 'open' ? { entries: [] } : { byPid: {} };
    live.responses[slide.id] = r;
  }
  if (slide.type === 'qa' && !Array.isArray(r.questions)) r.questions = [];
  if (slide.type === 'open' && !Array.isArray(r.entries)) r.entries = [];
  if (!['qa', 'open'].includes(slide.type) && (!r.byPid || typeof r.byPid !== 'object')) r.byPid = {};
  return r;
}

const normWord = w => w.trim().replace(/\s+/g, ' ').replace(/^[^\p{L}\p{N}#+]+|[^\p{L}\p{N}#+]+$/gu, '').slice(0, MAX_WORD);

// ---------------------------------------------------------------------------
// Quiz: Zeit, Punkte, Rangliste
// ---------------------------------------------------------------------------
const QUIZ_MAX = 1000;
function quizTiming(live, slide) {
  const q = (live.quiz || {})[slide.id];
  const dur = slide.time * 1000;
  if (!q) return { state: 'ready', remaining: dur, dur };
  const remaining = Math.max(0, q.start + q.dur - Date.now());
  const done = q.done || remaining <= 0;
  return { state: done ? 'done' : 'running', remaining: done ? 0 : remaining, dur: q.dur };
}
/** Richtig = 500–1000 Punkte, je schneller desto mehr */
function quizPoints(slide, a, dur) {
  return a && a.a === slide.correct ? Math.round(QUIZ_MAX * (1 - Math.min(1, Math.max(0, a.t) / dur) / 2)) : 0;
}
const cleanName = n => str(n, 24).replace(/[\u0000-\u001f<>"]/g, '').replace(/\s+/g, ' ').trim();
function displayName(live, pid) {
  const n = (live.names || {})[pid];
  if (n) return n;
  let h = 0;
  for (const ch of pid) h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return 'Anonym ' + (100 + (h % 900));
}
/** Punkte aller beendeten Quiz-Fragen; Plätze mit Gleichstand */
function leaderboard(pres, live) {
  const scores = {};
  for (const s of pres.slides) {
    if (s.type !== 'quiz') continue;
    const tm = quizTiming(live, s);
    if (tm.state !== 'done') continue;
    for (const [pid, v] of Object.entries(responsesFor(live, s).byPid)) scores[pid] = (scores[pid] || 0) + quizPoints(s, v, tm.dur);
  }
  const list = Object.entries(scores).map(([pid, points]) => ({ pid, points, name: displayName(live, pid) })).sort((a, b) => b.points - a.points);
  let rank = 0, prev = null;
  list.forEach((e, i) => { if (e.points !== prev) { rank = i + 1; prev = e.points; } e.rank = rank; });
  return list;
}

function aggregate(live, slide) {
  if (!slide || !INTERACTIVE.includes(slide.type)) return null;
  const r = responsesFor(live, slide);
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
      for (const v of Object.values(r.byPid)) if (v >= 1 && v <= slide.max) { counts[v - 1]++; sum += v; n++; }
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
      return { type: 'wordcloud', words: [...map.values()].sort((a, b) => b.count - a.count).slice(0, 80), voters };
    }
    case 'open':
      return { type: 'open', entries: r.entries.slice(-200).map(e => ({ id: e.id, text: e.text, ts: e.ts })), voters: new Set(r.entries.map(e => e.pid)).size, total: r.entries.length };
    case 'quiz': {
      const tm = quizTiming(live, slide);
      const counts = slide.options.map(() => 0);
      let voters = 0;
      for (const v of Object.values(r.byPid)) if (v && v.a >= 0 && v.a < counts.length) { counts[v.a]++; voters++; }
      return { type: 'quiz', counts, voters, state: tm.state, remaining: tm.remaining, dur: tm.dur, correct: tm.state === 'done' ? slide.correct : null };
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

function myState(live, slide, pid) {
  if (!slide || !pid || !INTERACTIVE.includes(slide.type)) return null;
  const r = responsesFor(live, slide);
  switch (slide.type) {
    case 'choice': return { selected: r.byPid[pid] || [] };
    case 'scale': return { value: r.byPid[pid] || null };
    case 'wordcloud': return { words: r.byPid[pid] || [] };
    case 'open': return { count: r.entries.filter(e => e.pid === pid).length };
    case 'qa': return { voted: r.questions.filter(q => q.votes.includes(pid)).map(q => q.id), mine: r.questions.filter(q => q.pid === pid).map(q => q.id) };
    case 'quiz': {
      const tm = quizTiming(live, slide);
      const v = r.byPid[pid];
      const done = tm.state === 'done';
      return { answer: v ? v.a : null, correct: done ? slide.correct : null, points: done && v ? quizPoints(slide, v, tm.dur) : null };
    }
  }
  return null;
}

function publicSlide(slide) {
  if (!slide) return null;
  const s = { id: slide.id, type: slide.type, title: slide.title };
  if (slide.type === 'choice') { s.options = slide.options; s.multiple = slide.multiple; }
  if (slide.type === 'scale') { s.max = slide.max; s.minLabel = slide.minLabel; s.maxLabel = slide.maxLabel; }
  if (slide.type === 'wordcloud') s.maxWords = slide.maxWords;
  if (slide.type === 'open') s.maxEntries = slide.maxEntries;
  if (slide.type === 'quiz') { s.options = slide.options; s.time = slide.time; }
  return s;
}

function handleResponse(pres, live, slide, pid, body) {
  if (pres.surveyMode && !(slide && slide.type === 'quiz' && slide.id === body.slideId)) {
    // Umfrage-Modus: alle Fragen gleichzeitig beantwortbar, unabhängig von der aktuellen Folie
    slide = pres.slides.find(x => x.id === body.slideId && INTERACTIVE.includes(x.type) && x.type !== 'quiz');
    if (!slide) return 'Diese Frage gibt es nicht mehr.';
    if (live.surveyLocked) return 'Die Umfrage ist geschlossen.';
  }
  if (!slide || slide.id !== body.slideId) return 'Diese Frage ist nicht mehr aktiv.';
  if (!INTERACTIVE.includes(slide.type)) return 'Keine Abstimmung auf dieser Folie.';
  if (live.locked[slide.id]) return 'Die Abstimmung ist geschlossen.';
  const r = responsesFor(live, slide);
  switch (slide.type) {
    case 'choice': {
      let sel = Array.isArray(body.value) ? body.value : [body.value];
      sel = [...new Set(sel.map(Number).filter(i => Number.isInteger(i) && i >= 0 && i < slide.options.length))];
      if (!slide.multiple) sel = sel.slice(0, 1);
      if (sel.length) r.byPid[pid] = sel; else delete r.byPid[pid];
      return null;
    }
    case 'quiz': {
      const tm = quizTiming(live, slide);
      if (tm.state === 'ready') return 'Das Quiz startet gleich.';
      if (tm.state === 'done') return 'Die Zeit ist abgelaufen.';
      if (r.byPid[pid]) return 'Du hast schon geantwortet.';
      const a = parseInt(body.value, 10);
      if (!(a >= 0 && a < slide.options.length)) return 'Ungültige Antwort.';
      r.byPid[pid] = { a, t: Date.now() - live.quiz[slide.id].start };
      return null;
    }
    case 'scale': {
      const v = parseInt(body.value, 10);
      if (!(v >= 1 && v <= slide.max)) return 'Ungültiger Wert.';
      r.byPid[pid] = v;
      return null;
    }
    case 'wordcloud': {
      const existing = r.byPid[pid] || [];
      const incoming = (Array.isArray(body.value) ? body.value : [body.value]).map(w => normWord(str(w, 200))).filter(Boolean);
      if (!incoming.length) return 'Bitte ein Wort eingeben.';
      const room = slide.maxWords - existing.length;
      if (room <= 0) return 'Du hast schon alle Wörter abgegeben.';
      r.byPid[pid] = existing.concat(incoming.slice(0, room));
      return null;
    }
    case 'open': {
      const text = str(body.value, MAX_TEXT).trim();
      if (!text) return 'Bitte einen Text eingeben.';
      if (r.entries.filter(e => e.pid === pid).length >= slide.maxEntries) return 'Maximale Anzahl Antworten erreicht.';
      r.entries.push({ id: randomId(10), pid, text, ts: Date.now() });
      return null;
    }
    case 'qa': {
      if (body.action === 'upvote') {
        const q = r.questions.find(x => x.id === body.questionId);
        if (!q) return 'Frage nicht gefunden.';
        const i = q.votes.indexOf(pid);
        if (i >= 0) q.votes.splice(i, 1); else q.votes.push(pid);
        return null;
      }
      const text = str(body.value, MAX_TEXT).trim();
      if (!text) return 'Bitte eine Frage eingeben.';
      if (r.questions.filter(q => q.pid === pid).length >= 20) return 'Zu viele Fragen.';
      r.questions.push({ id: randomId(10), pid, text, votes: [], answered: false, ts: Date.now() });
      return null;
    }
  }
  return 'Unbekannt';
}

// ---------------------------------------------------------------------------
// Raum (Host)
// ---------------------------------------------------------------------------

class LiveRoom {
  constructor(pres, live, onChange) {
    this.pres = pres;
    this.live = live;
    this.onChange = onChange || (() => {});
    this.conns = new Map(); // conn -> { pid, tokens, last }
    this.status = 'connecting';
    this.failedPeers = new Set(); // Handys, die den Raum gefunden haben, aber gar nicht verbinden konnten
    this.stalePeers = new Set();  // … und dabei noch eine alte Seite ohne Ausweichweg geöffnet hatten
    this.statusText = 'Raum wird geöffnet …';
    this.peer = null;
    this.saveTimer = null;
    this.bcTimer = null;
    this.reactionCounts = {};   // Reaktionen in dieser Sitzung
    this.ui = { black: false, qr: false }; // Zustand der Leinwand (Schwarzbild, großer QR-Code)
    this.onReaction = null;     // (emoji) => Anzeige auf der Leinwand
    this.onRemoteUi = null;     // (aktion) => Schwarzbild/QR auf der Leinwand umschalten
    this.onRemoteState = null;  // (zustand) => z. B. an die Moderator-Ansicht im gleichen Browser
    if (!this.live.remoteKey) { this.live.remoteKey = randomId(16); Store.saveLive(this.live); }
    this.live.quiz = this.live.quiz || {};
    this.live.names = this.live.names || {};
    this.clamp();
    this.syncQuiz();
  }

  hasQuiz() { return this.pres.slides.some(s => s.type === 'quiz'); }
  /** Quiz auf der aktuellen Folie starten (beim ersten Zeigen) und das Ende der Zeit planen */
  syncQuiz() {
    clearTimeout(this.quizTimer);
    const s = this.slide();
    if (!s || s.type !== 'quiz') return;
    if (!this.live.quiz[s.id]) this.live.quiz[s.id] = { start: Date.now(), dur: s.time * 1000 };
    const tm = quizTiming(this.live, s);
    if (tm.state === 'running') this.quizTimer = setTimeout(() => this.changed(), tm.remaining + 60);
  }
  boardTop() { return leaderboard(this.pres, this.live).slice(0, 10).map(e => ({ name: e.name, points: e.points, rank: e.rank })); }

  // ----- Zustand -----
  clamp() {
    const n = this.pres.slides.length;
    this.live.slideIndex = n ? Math.min(Math.max(0, this.live.slideIndex | 0), n - 1) : 0;
    const ids = new Set(this.pres.slides.map(s => s.id));
    for (const k of Object.keys(this.live.responses)) if (!ids.has(k)) delete this.live.responses[k];
  }
  slide() { return this.pres.slides[this.live.slideIndex] || null; }
  audience() { const s = new Set(); for (const c of this.conns.values()) if (c.pid) s.add(c.pid); return s.size; }
  /** Wie viele Teilnehmende laufen über den Ausweichweg (Vermittlung statt direkt)? */
  relayed() { const s = new Set(); for (const [conn, c] of this.conns) if (c.pid && conn.relay) s.add(c.pid); return s.size; }

  view() {
    const slide = this.slide();
    return {
      slide, slideIndex: this.live.slideIndex, slideCount: this.pres.slides.length,
      code: this.status === 'open' ? this.live.code : '',
      locked: !!(slide && this.live.locked[slide.id]),
      revealed: !!(slide && this.live.reveal[slide.id]),
      results: aggregate(this.live, slide),
      audience: this.audience(),
      status: this.status, statusText: this.statusText, failedJoins: this.failedPeers.size, staleJoins: this.stalePeers.size, relayed: this.relayed(),
      board: slide && slide.type === 'leaderboard' ? this.boardTop() : null,
      survey: this.pres.surveyMode ? { released: !!this.live.released, locked: !!this.live.surveyLocked, participants: this.surveyParticipants(), questions: this.questions().length } : null,
    };
  }

  // ----- Umfrage-Modus
  questions() { return this.pres.slides.filter(x => INTERACTIVE.includes(x.type) && x.type !== 'quiz'); }
  surveyParticipants() {
    const pids = new Set();
    for (const q of this.questions()) {
      const r = this.live.responses[q.id];
      if (!r) continue;
      if (r.byPid) for (const [pid, v] of Object.entries(r.byPid)) if (v != null && (!Array.isArray(v) || v.length)) pids.add(pid);
      if (r.entries) for (const e of r.entries) pids.add(e.pid);
      if (r.questions) for (const q2 of r.questions) { pids.add(q2.pid); q2.votes.forEach(v => pids.add(v)); }
    }
    return pids.size;
  }
  surveyBase() {
    const qs = this.questions();
    const released = !!this.live.released;
    const results = {};
    // Ergebnisse erst nach Freigabe; Fragen (Q&A) sind immer sichtbar, damit man abstimmen kann
    for (const q of qs) if (released || q.type === 'qa') results[q.id] = aggregate(this.live, q);
    return { questions: qs.map(publicSlide), released, locked: !!this.live.surveyLocked, results };
  }
  surveyMe(pid) {
    const me = {};
    for (const q of this.questions()) me[q.id] = myState(this.live, q, pid);
    return me;
  }

  audienceBase() {
    const slide = this.slide();
    const visible = slide && INTERACTIVE.includes(slide.type) && (slide.type === 'qa' || !slide.hideResults || !!this.live.reveal[slide.id]);
    const d = designOf(this.pres);
    return {
      t: 'state', title: this.pres.title, slideIndex: this.live.slideIndex, slideCount: this.pres.slides.length,
      slide: publicSlide(slide), locked: !!(slide && this.live.locked[slide.id]),
      results: slide && slide.type === 'quiz'
        ? (quizTiming(this.live, slide).state === 'done' ? aggregate(this.live, slide) : null)
        : (visible && !this.pres.surveyMode ? aggregate(this.live, slide) : null),
      accent: d ? d.palette.accent : null,
      survey: this.pres.surveyMode ? this.surveyBase() : null,
      reactions: !this.live.reactionsOff,
      needsName: this.hasQuiz(),
      quiz: slide && slide.type === 'quiz' ? (() => { const tm = quizTiming(this.live, slide); return { state: tm.state, remaining: tm.remaining, dur: tm.dur, answered: aggregate(this.live, slide).voters }; })() : null,
      board: slide && slide.type === 'leaderboard' ? this.boardTop() : null,
    };
  }

  // ----- Moderator-Ansicht / Fernbedienung
  /** Zustand für die Moderator-Ansicht: aktuelle & nächste Folie, Notizen, Ergebnisse (auch wenn noch verborgen) */
  modState() {
    const slide = this.slide();
    const next = this.pres.slides[this.live.slideIndex + 1] || null;
    const v = this.view();
    return {
      t: 'mod', title: this.pres.title, slideIndex: this.live.slideIndex, slideCount: this.pres.slides.length,
      cur: slide ? { id: slide.id, type: slide.type, title: slide.title || '', notes: slide.notes || '', hideResults: !!slide.hideResults, options: slide.options, max: slide.max, correct: slide.correct } : null,
      board: v.board,
      next: next ? { type: next.type, title: next.title || '' } : null,
      results: v.results, audience: v.audience, locked: v.locked, revealed: v.revealed, survey: v.survey,
      status: this.status, code: this.live.code, ui: this.ui, reactions: this.reactionCounts, reactionsOff: !!this.live.reactionsOff,
    };
  }
  slidesMsg() { return { t: 'slides', list: this.pres.slides.map(s => ({ type: s.type, title: s.title || '' })) }; }
  /** Moderator-Zustand an alle Fernbedienungen (und die Moderator-Ansicht im gleichen Browser) schicken */
  pushMod() {
    if (this.modTimer) return;
    this.modTimer = setTimeout(() => {
      this.modTimer = null;
      const st = this.modState();
      for (const [conn, c] of this.conns) if (c.remote) this.send(conn, st);
      if (this.onRemoteState) this.onRemoteState(st);
    }, 100);
  }
  /** Befehl von einer Fernbedienung / Moderator-Ansicht */
  remoteCommand(msg) {
    if (!msg || typeof msg.action !== 'string') return;
    if (msg.action === 'black' || msg.action === 'qr') { if (this.onRemoteUi) this.onRemoteUi(msg.action); return; }
    if (['goto', 'next', 'prev', 'lock', 'reveal', 'release', 'surveyLock', 'reactions', 'answered', 'deleteEntry', 'deleteWord', 'quizEnd', 'quizRestart'].includes(msg.action)) {
      this.control(msg.action, msg.params && typeof msg.params === 'object' ? msg.params : {});
    }
  }

  changed(save = true) {
    if (this.stopped) return;
    if (save) {
      clearTimeout(this.saveTimer);
      this.saveTimer = setTimeout(() => { this.saveTimer = null; Store.saveLive(this.live).catch(e => errorToast(codeOf(e, 'E113'), 'Ergebnisse konnten nicht gespeichert werden')); }, 400);
    }
    this.onChange(this.view());
    if (!this.bcTimer) {
      this.bcTimer = setTimeout(() => {
        this.bcTimer = null;
        const base = this.audienceBase();
        const slide = this.slide();
        const lb = this.hasQuiz() ? new Map(leaderboard(this.pres, this.live).map(e => [e.pid, e])) : null;
        for (const [conn, c] of this.conns) if (c.pid) this.send(conn, this.personal(base, slide, c.pid, lb));
      }, 120);
    }
    this.pushMod();
  }

  setPresentation(pres) {
    this.pres = pres;
    this.clamp();
    this.syncQuiz();
    const sm = this.slidesMsg();
    for (const [conn, c] of this.conns) if (c.remote) this.send(conn, sm);
    if (this.onRemoteState) this.onRemoteState(sm);
    this.changed();
  }

  control(action, p = {}) {
    const live = this.live, slide = this.slide();
    const find = id => this.pres.slides.find(x => x.id === id);
    switch (action) {
      case 'goto': live.slideIndex = clampInt(p.index, 0, Math.max(0, this.pres.slides.length - 1), 0); break;
      case 'next': live.slideIndex = Math.min(this.pres.slides.length - 1, live.slideIndex + 1); break;
      case 'prev': live.slideIndex = Math.max(0, live.slideIndex - 1); break;
      case 'lock': if (slide) live.locked[slide.id] = !live.locked[slide.id]; break;
      case 'reveal': if (slide) live.reveal[slide.id] = !live.reveal[slide.id]; break;
      case 'release': live.released = !live.released; live.surveyLocked = live.released; break;
      case 'surveyLock': live.surveyLocked = !live.surveyLocked; break;
      case 'reactions': live.reactionsOff = !live.reactionsOff; break;
      case 'quizEnd': if (slide && slide.type === 'quiz' && live.quiz[slide.id]) live.quiz[slide.id].done = true; break;
      case 'quizRestart': if (slide && slide.type === 'quiz') { delete live.quiz[slide.id]; delete live.responses[slide.id]; } break;
      case 'resetSlide': { const s = find(p.slideId) || slide; if (s) { delete live.responses[s.id]; delete live.locked[s.id]; delete live.reveal[s.id]; delete live.quiz[s.id]; } break; }
      case 'deleteEntry': {
        const s = find(p.slideId);
        if (!s) break;
        const r = responsesFor(live, s);
        if (s.type === 'open') r.entries = r.entries.filter(e => e.id !== p.entryId);
        if (s.type === 'qa') r.questions = r.questions.filter(q => q.id !== p.entryId);
        break;
      }
      case 'deleteWord': {
        const s = find(p.slideId);
        if (!s || s.type !== 'wordcloud') break;
        const key = str(p.word, 100).toLocaleLowerCase('de');
        const r = responsesFor(live, s);
        for (const pid of Object.keys(r.byPid)) r.byPid[pid] = r.byPid[pid].filter(w => w.toLocaleLowerCase('de') !== key);
        break;
      }
      case 'answered': {
        const s = find(p.slideId);
        if (!s || s.type !== 'qa') break;
        const q = responsesFor(live, s).questions.find(x => x.id === p.entryId);
        if (q) q.answered = !q.answered;
        break;
      }
    }
    this.syncQuiz();
    this.changed();
  }

  personal(base, slide, pid, lb) {
    // appV: Handys mit älterer Seite laden sich damit selbst neu
    const o = Object.assign({}, base, { me: myState(this.live, slide, pid), appV: APP_VERSION });
    if (base.survey) o.surveyMe = this.surveyMe(pid);
    if (this.hasQuiz()) {
      if (!lb) lb = new Map(leaderboard(this.pres, this.live).map(e => [e.pid, e]));
      const e = lb.get(pid);
      o.score = { points: e ? e.points : 0, rank: e ? e.rank : null, of: lb.size, name: displayName(this.live, pid), named: !!this.live.names[pid] };
    }
    return o;
  }

  // ----- Netzwerk -----
  // große Nachrichten in Teilen (die direkte Verbindung verwirft sonst alles ab ~16 kB); der Ausweichweg
  // fasst selbst zusammen und teilt dann
  send(conn, msg) { try { if (conn.open) { if (conn.relay) conn.send(msg); else sendParts(m => conn.send(m), msg); } } catch { /* egal */ } }

  setStatus(status, text) {
    if (status === 'error' || status === 'reconnecting') logError(status === 'error' ? 'E200' : 'E201', text);
    this.status = status; this.statusText = text; this.onChange(this.view());
  }

  start(attempt = 0) {
    if (!window.Peer) { this.setStatus('error', 'Live-Verbindung nicht verfügbar (Bibliothek nicht geladen).'); return; }
    // Der Code bleibt möglichst gleich (er wurde evtl. schon verschickt) – erst nach ~30 s ein neuer
    if (!this.live.code || attempt >= 12) { this.live.code = makeRoomCode(); Store.saveLive(this.live); if (attempt >= 12) toast('Raumcode war belegt – neuer Code: ' + this.live.code); }
    this.setStatus('connecting', attempt ? `Raum ${this.live.code} wird geöffnet … (Versuch ${attempt + 1})` : 'Raum wird geöffnet …');
    const peer = new window.Peer(PEER_PREFIX + this.live.code, peerOptions());
    this.peer = peer;
    if (this.hub) this.hub.destroy();
    this.hub = new RelayHub(peer, conn => { if (this.peer === peer) this.accept(conn); });
    let opened = false;
    peer.on('open', () => { opened = true; this.setStatus('open', ''); this.changed(false); });
    // iPad/Handy: nach Standby oder App-Wechsel die Vermittlung sofort wieder verbinden
    if (!this.visHandler) {
      this.visHandler = () => { if (document.visibilityState === 'visible' && this.peer && this.peer.disconnected && !this.peer.destroyed) { try { this.peer.reconnect(); } catch { /* egal */ } } };
      document.addEventListener('visibilitychange', this.visHandler);
    }
    peer.on('connection', conn => this.accept(conn));
    peer.on('disconnected', () => {
      // Vermittlung weg – bestehende Verbindungen bleiben bestehen, neue Teilnehmende können aber nicht beitreten
      if (this.peer !== peer || peer.destroyed) return;
      this.setStatus('reconnecting', 'Verbindung zur Vermittlung unterbrochen – neue Teilnehmende können gerade nicht beitreten. Verbinde neu …');
      const again = () => { if (this.peer === peer && !peer.destroyed && peer.disconnected) { try { peer.reconnect(); } catch { /* egal */ } setTimeout(again, 5000); } };
      setTimeout(again, 1000);
    });
    peer.on('error', err => {
      const type = err && err.type;
      if (opened && type !== 'unavailable-id') return;
      try { peer.destroy(); } catch { /* egal */ }
      if (this.peer !== peer) return;
      if (type === 'unavailable-id') {
        // Code belegt (z. B. Seite gerade neu geladen): kurz warten, dann ggf. neuen Code nehmen
        setTimeout(() => this.start(attempt + 1), attempt < 11 ? 2500 : 0);
      } else {
        this.setStatus('error', 'Keine Verbindung zum Vermittlungsdienst. Versuche es erneut …');
        setTimeout(() => { if (this.peer === peer) this.start(attempt); }, 5000);
      }
    });
  }

  newCode() {
    this.live.code = makeRoomCode();
    Store.saveLive(this.live);
    if (this.peer) { const p = this.peer; this.peer = null; try { p.destroy(); } catch { /* egal */ } }
    for (const conn of this.conns.keys()) try { conn.close(); } catch { /* egal */ }
    this.conns.clear();
    this.failedPeers.clear();
    this.stalePeers.clear();
    this.start(0);
  }

  accept(conn) {
    const c = { pid: null, tokens: 10, last: Date.now() };
    this.conns.set(conn, c);
    if (conn.relay) {
      // Über den Ausweichweg verbunden – ein vorher gescheiterter Direktversuch zählt nicht mehr als Problem
      if (this.failedPeers.delete(conn.peer)) this.onChange(this.view());
    } else {
      // Handy hat den Raum gefunden – kommt die direkte Verbindung zustande?
      // (Wenn nicht, wechselt es von selbst auf den Ausweichweg; nur wer auch das nicht schafft, zählt.)
      let done = false;
      const failed = () => {
        if (done || conn.open) return;
        done = true;
        this.conns.delete(conn);
        // Ohne Versionsangabe = alte Mitmach-Seite (kennt den Ausweichweg noch nicht)
        const fresh = conn.metadata && typeof conn.metadata.v === 'string';
        if (!(this.hub && this.hub.has(conn.peer))) {
          (fresh ? this.failedPeers : this.stalePeers).add(conn.peer);
          logError(fresh ? 'E211' : 'E210', fresh ? 'Handy-Version ' + conn.metadata.v : 'Handy ohne Versionsangabe');
        }
        this.onChange(this.view());
      };
      const t = setTimeout(failed, 20000);
      conn.on('open', () => { clearTimeout(t); if (this.failedPeers.delete(conn.peer)) this.onChange(this.view()); });
      conn.on('iceStateChanged', st => { if (st === 'failed') { clearTimeout(t); failed(); } });
    }
    conn.on('data', msg => {
      // einfache Begrenzung: max. ~10 Nachrichten pro Sekunde
      const now = Date.now();
      c.tokens = Math.min(10, c.tokens + (now - c.last) / 100);
      c.last = now;
      if (c.tokens < 1) return;
      c.tokens--;
      if (!msg || typeof msg !== 'object') return;
      if (msg.t === 'hello' && typeof msg.pid === 'string' && /^[A-Za-z0-9_-]{8,64}$/.test(msg.pid)) {
        c.pid = msg.pid;
        if (typeof msg.name === 'string' && cleanName(msg.name)) this.live.names[c.pid] = cleanName(msg.name);
        this.send(conn, this.personal(this.audienceBase(), this.slide(), c.pid));
        this.onChange(this.view());
      } else if (msg.t === 'name' && c.pid && typeof msg.name === 'string') {
        const n = cleanName(msg.name);
        if (n) this.live.names[c.pid] = n; else delete this.live.names[c.pid];
        this.changed();
      } else if (msg.t === 'react' && c.pid && !this.live.reactionsOff && REACTIONS.includes(msg.e)) {
        // höchstens ~3 Reaktionen pro Sekunde und Person
        if (now - (c.lastReact || 0) < 300) return;
        c.lastReact = now;
        this.reactionCounts[msg.e] = (this.reactionCounts[msg.e] || 0) + 1;
        if (this.onReaction) this.onReaction(msg.e);
        this.pushMod();
      } else if (msg.t === 'remote') {
        // Fernbedienung (Moderator-Ansicht auf einem anderen Gerät) – nur mit geheimem Schlüssel
        if (typeof msg.key === 'string' && msg.key === this.live.remoteKey) {
          c.remote = true;
          this.send(conn, this.slidesMsg());
          this.send(conn, this.modState());
        } else this.send(conn, { t: 'denied' });
      } else if (msg.t === 'ctrl' && c.remote) {
        this.remoteCommand(msg);
      } else if (msg.t === 'respond' && c.pid) {
        const error = handleResponse(this.pres, this.live, this.slide(), c.pid, msg);
        this.send(conn, { t: 'ack', id: msg.id, ok: !error, error });
        if (!error) this.changed();
      }
    });
    const drop = () => { if (this.conns.delete(conn)) this.onChange(this.view()); };
    conn.on('close', drop);
    conn.on('error', drop);
  }

  /** Raum schließen. Speichert nur, wenn noch etwas offen ist – ein Speichervorgang, der beim Verlassen
   *  der Seite noch läuft, kann in Safari den Speicher für die nächste Seite blockieren. */
  stop() {
    if (this.stopped) return this.stopping;
    this.stopped = true;
    clearTimeout(this.quizTimer); clearTimeout(this.bcTimer); clearTimeout(this.modTimer);
    const dirty = !!this.saveTimer;
    clearTimeout(this.saveTimer); this.saveTimer = null;
    // erst abmelden, dann zerstören – sonst meldet die Seite kurz „Verbindung unterbrochen“
    const peer = this.peer, hub = this.hub;
    this.peer = null; this.hub = null;
    if (hub) hub.destroy();
    if (peer) { try { peer.destroy(); } catch { /* egal */ } }
    this.stopping = dirty ? Store.saveLive(this.live).catch(e => logError(codeOf(e, 'E113'), 'Live-Ergebnisse speichern: ' + e.message)) : Promise.resolve();
    return this.stopping;
  }
}

// ---------------------------------------------------------------------------
// CSV-Export der Ergebnisse
// ---------------------------------------------------------------------------

function exportCsv(pres, live) {
  const cell = v => { const s = v == null ? '' : String(v); return '"' + (/^[=+\-@\t\r]/.test(s) ? "'" + s : s).replace(/"/g, '""') + '"'; };
  const rows = [['Folie', 'Typ', 'Frage', 'Antwort', 'Anzahl']];
  pres.slides.forEach((slide, idx) => {
    if (!INTERACTIVE.includes(slide.type)) return;
    const a = aggregate(live, slide), n = idx + 1;
    if (a.type === 'choice') slide.options.forEach((o, i) => rows.push([n, 'Auswahl', slide.title, o, a.counts[i]]));
    if (a.type === 'scale') {
      a.counts.forEach((c, i) => rows.push([n, 'Skala', slide.title, String(i + 1), c]));
      rows.push([n, 'Skala', slide.title, 'Durchschnitt', a.average == null ? '' : a.average.toFixed(2).replace('.', ',')]);
    }
    if (a.type === 'wordcloud') a.words.forEach(w => rows.push([n, 'Wortwolke', slide.title, w.word, w.count]));
    if (a.type === 'open') responsesFor(live, slide).entries.forEach(e => rows.push([n, 'Freitext', slide.title, e.text, 1]));
    if (a.type === 'qa') a.questions.forEach(q => rows.push([n, 'Fragen', slide.title, q.text + (q.answered ? ' (beantwortet)' : ''), q.votes]));
    if (a.type === 'quiz') slide.options.forEach((o, i) => rows.push([n, 'Quiz', slide.title, o + (i === slide.correct ? ' (richtig)' : ''), a.counts[i]]));
  });
  const lb = leaderboard(pres, live);
  lb.forEach(e => rows.push(['', 'Rangliste', 'Platz ' + e.rank, e.name, e.points]));
  return new Blob(['﻿' + rows.map(r => r.map(cell).join(';')).join('\r\n')], { type: 'text/csv;charset=utf-8' });
}

function downloadBlob(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
