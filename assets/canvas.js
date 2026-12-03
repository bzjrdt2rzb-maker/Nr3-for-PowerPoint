/*
 * Freie Folien ("canvas"): formatgetreue Darstellung importierter PowerPoint-Folien
 * und Bearbeitung direkt auf der Folie.
 *
 * Positionen: % der Folienbreite/-höhe. Längen (Schrift, Linien, Abstände): cqw = 1 % der Folienbreite.
 */
'use strict';

const Canvas = (() => {
  // ---------------------------------------------------------------- Prüfen & Bereinigen
  const COLOR_RE = /^(#[0-9a-f]{3,8}|rgba?\(\s*[\d.]+\s*,\s*[\d.]+\s*,\s*[\d.]+\s*(,\s*[\d.]+\s*)?\))$/i;
  const okColor = c => (typeof c === 'string' && COLOR_RE.test(c.trim()) ? c.trim() : null);
  const okRef = r => (typeof r === 'string' && /^idb:[0-9a-f]{8,64}$/.test(r) ? r : null);
  const okNum = (v, min, max, d = 0) => { const n = Number(v); return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : d; };
  const okStr = (v, max) => (typeof v === 'string' ? v.slice(0, max) : '');
  const SHAPES = ['rect', 'roundRect', 'ellipse', 'path', 'triangle', 'rtTriangle', 'diamond', 'parallelogram', 'trapezoid', 'pentagon', 'homePlate', 'chevron', 'hexagon', 'octagon', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'star5', 'plus', 'flowChartDecision', 'flowChartTerminator', 'flowChartAlternateProcess', 'flowChartProcess', 'snip1Rect', 'round1Rect', 'round2SameRect', 'plaque', 'can', 'cube', 'heart', 'wedgeRectCallout', 'wedgeRoundRectCallout', 'cloudCallout'];

  function okGradient(g) {
    if (!g || typeof g !== 'object' || !Array.isArray(g.stops)) return null;
    const stops = g.stops.slice(0, 10).map(s => [okNum(s && s[0], 0, 100), okColor(s && s[1])]).filter(s => s[1]);
    return stops.length >= 2 ? { ang: okNum(g.ang, -720, 720, 90), stops, radial: g.radial ? 1 : 0 } : null;
  }
  function okStroke(s) {
    if (!s || typeof s !== 'object' || !okColor(s.color)) return null;
    const o = { color: okColor(s.color), width: okNum(s.width, 0.02, 5, 0.1) };
    if (s.dash === 'dash' || s.dash === 'dot') o.dash = s.dash;
    if (s.head) o.head = 1;
    if (s.tail) o.tail = 1;
    return o;
  }
  function okChart(c) {
    if (!c || typeof c !== 'object') return null;
    const type = ['col', 'bar', 'line', 'area', 'pie', 'doughnut'].includes(c.type) ? c.type : 'col';
    const series = (Array.isArray(c.series) ? c.series : []).slice(0, 20).map(s => ({
      name: okStr(s && s.name, 80), color: okColor(s && s.color) || '#3b5bdb',
      values: (Array.isArray(s && s.values) ? s.values : []).slice(0, 100).map(v => okNum(v, -1e12, 1e12)),
      points: Array.isArray(s && s.points) ? s.points.slice(0, 100).map(p => ({ idx: okNum(p && p.idx, 0, 100), c: okColor(p && p.c) })).filter(p => p.c) : undefined,
    }));
    if (!series.length) return null;
    return {
      type, series, stacked: [0, 1, 2].includes(c.stacked) ? c.stacked : 0,
      title: okStr(c.title, 200), categories: (Array.isArray(c.categories) ? c.categories : []).slice(0, 100).map(x => okStr(String(x), 80)),
      legend: ['r', 'l', 't', 'b', 'tr'].includes(c.legend) ? c.legend : null, labels: ['val', 'pct'].includes(c.labels) ? c.labels : null,
      fs: okNum(c.fs, 0.3, 6, 1.4), palette: (Array.isArray(c.palette) ? c.palette : []).map(okColor).filter(Boolean).slice(0, 12),
      text: okColor(c.text) || '#333333', font: okStr(c.font, 60).replace(/["';{}<>\\]/g, ''),
    };
  }

  /** Einzelnes Element prüfen (beim Laden/Speichern) */
  function sanitizeItem(it) {
    if (!it || typeof it !== 'object') return null;
    const kind = ['shape', 'image', 'line', 'table', 'chart', 'missing'].includes(it.kind) ? it.kind : null;
    if (!kind) return null;
    const o = { kind, id: typeof it.id === 'string' && /^[A-Za-z0-9]{4,20}$/.test(it.id) ? it.id : newSlideId() };
    if (kind === 'line') {
      for (const k of ['x1', 'y1', 'x2', 'y2']) o[k] = okNum(it[k], -100, 200);
      o.stroke = okStroke(it.stroke) || { color: '#000000', width: 0.1 };
      return o;
    }
    for (const k of ['x', 'y']) o[k] = okNum(it[k], -100, 200);
    for (const k of ['w', 'h']) o[k] = okNum(it[k], 0, 300);
    if (it.rot) o.rot = okNum(it.rot, -360, 360);
    if (it.flipH) o.flipH = 1;
    if (it.flipV) o.flipV = 1;
    if (it.shadow && /^drop-shadow\([-\d.\s]+cqw [-\d.\s]+cqw [-\d.\s]+cqw (#[0-9a-f]{3,8}|rgba?\([\d.,\s]+\))\)$/i.test(it.shadow)) o.shadow = it.shadow;
    const stroke = okStroke(it.stroke); if (stroke) o.stroke = stroke;
    if (kind === 'shape') {
      o.shape = SHAPES.includes(it.shape) ? it.shape : 'rect';
      if (o.shape === 'path') { if (typeof it.path === 'string' && /^[MLCQAZ\d.\s-]+$/i.test(it.path) && it.path.length < 20000) o.path = it.path; else o.shape = 'rect'; }
      if (it.adj != null) o.adj = okNum(it.adj, 0, 0.5, 0.16667);
      const f = okColor(it.fill); if (f) o.fill = f;
      const g = okGradient(it.gradient); if (g) o.gradient = g;
      const fi = okRef(it.fillImage); if (fi) o.fillImage = fi;
      if (typeof it.html === 'string' && it.html) {
        o.html = it.html.slice(0, 100000);
        o.anchor = ['t', 'ctr', 'b'].includes(it.anchor) ? it.anchor : 't';
        o.pad = Array.isArray(it.pad) ? it.pad.slice(0, 4).map(v => okNum(v, 0, 20, 0.5)) : [0.75, 0.375, 0.75, 0.375];
        if (it.nowrap) o.nowrap = 1;
        if (['vert', 'vert270', 'eaVert', 'wordArtVert'].includes(it.vert)) o.vert = it.vert;
      }
    } else if (kind === 'image') {
      o.src = okRef(it.src);
      if (!o.src) return null;
      if (Array.isArray(it.crop)) o.crop = it.crop.slice(0, 4).map(v => okNum(v, -2, 0.99));
      if (SHAPES.includes(it.shape)) o.shape = it.shape;
    } else if (kind === 'table') {
      o.html = typeof it.html === 'string' ? it.html.slice(0, 200000) : '<table></table>';
    } else if (kind === 'chart') {
      o.chart = okChart(it.chart);
      if (!o.chart) return null;
    } else if (kind === 'missing') {
      o.label = okStr(it.label, 60);
    }
    return o;
  }

  function sanitizeSlideData(s, out) {
    out.aspect = okNum(s.aspect, 0.3, 4, 16 / 9);
    const bg = s.bg && typeof s.bg === 'object' ? s.bg : {};
    out.bg = {};
    if (okColor(bg.color)) out.bg.color = okColor(bg.color);
    if (okGradient(bg.gradient)) out.bg.gradient = okGradient(bg.gradient);
    if (okRef(bg.image)) out.bg.image = okRef(bg.image);
    out.items = (Array.isArray(s.items) ? s.items : []).slice(0, 600).map(sanitizeItem).filter(Boolean);
    return out;
  }

  // ---- HTML (Texte & Tabellen): nur erlaubte Elemente und Formatierungen
  const KEEP = new Set(['P', 'DIV', 'SPAN', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'BR', 'SUB', 'SUP', 'TABLE', 'COLGROUP', 'COL', 'TBODY', 'THEAD', 'TR', 'TD', 'TH', 'UL', 'OL', 'LI']);
  const DROP = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG', 'MATH', 'TEMPLATE', 'LINK', 'META', 'IMG', 'VIDEO', 'AUDIO', 'CANVAS', 'INPUT', 'BUTTON', 'SELECT', 'TEXTAREA', 'FORM', 'NOSCRIPT', 'TITLE', 'HEAD']);
  const CSS_OK = /^(font-size|font-weight|font-style|font-family|font-variant|color|background-color|text-align|text-indent|text-transform|text-decoration-line|text-decoration-style|text-decoration-color|line-height|letter-spacing|vertical-align|margin-top|margin-bottom|padding-(top|right|bottom|left)|border-(top|right|bottom|left)-(width|style|color)|width|height|white-space|--bu-c|--bu-s|--bu-w)$/;

  function fontFallback(name) {
    const n = name.toLowerCase();
    if (/calibri|carlito/.test(n)) return '"Carlito", "Segoe UI", sans-serif';
    if (/cambria|caladea/.test(n)) return '"Caladea", Georgia, serif';
    if (/times|georgia|garamond|palatino|antiqua|serif|bodoni|baskerville|minion|constantia|didot/.test(n)) return 'Georgia, "Times New Roman", serif';
    if (/courier|consolas|mono|lucida console/.test(n)) return '"Courier New", monospace';
    return '"Segoe UI", "Helvetica Neue", Helvetica, Arial, sans-serif';
  }
  function cleanFamily(v) {
    const first = v.split(',')[0].replace(/["'\\;{}<>]/g, '').trim();
    if (!first || /^(sans-serif|serif|monospace|system-ui|inherit|initial)$/i.test(first)) return null;
    return `"${first}", ${fontFallback(first)}`;
  }

  const htmlCache = new Map();
  function sanitizeHtml(html) {
    if (!html) return '';
    if (htmlCache.has(html)) return htmlCache.get(html);
    const doc = new DOMParser().parseFromString('<!doctype html><body>' + html, 'text/html');
    const out = document.createElement('div');
    const walk = (src, dst) => {
      for (const n of Array.from(src.childNodes)) {
        if (n.nodeType === 3) { dst.append(n.nodeValue); continue; }
        if (n.nodeType !== 1) continue;
        const tag = n.tagName.toUpperCase();
        if (DROP.has(tag)) continue;
        let el;
        if (tag === 'FONT') { el = document.createElement('span'); const c = okColor(n.getAttribute('color') || ''); if (c) el.style.color = c; }
        else if (KEEP.has(tag)) el = document.createElement(tag.toLowerCase());
        else { walk(n, dst); continue; } // unbekannt: nur Inhalt übernehmen
        const st = n.style;
        if (st) {
          const parts = [];
          for (let i = 0; i < st.length; i++) {
            const prop = st[i];
            if (!CSS_OK.test(prop)) continue;
            let v = st.getPropertyValue(prop).trim();
            if (!v || v.length > 160 || /url\s*\(|expression|javascript:|[<>{}\\]|@import|image-set|attr\(/i.test(v)) continue;
            if (prop === 'font-family') { v = cleanFamily(v); if (!v) continue; }
            parts.push(prop + ':' + v);
          }
          if (parts.length) el.setAttribute('style', parts.join(';'));
        }
        const bu = n.getAttribute('data-bu');
        if (bu && bu.length <= 8) el.setAttribute('data-bu', bu);
        for (const a of ['colspan', 'rowspan']) { const v = parseInt(n.getAttribute(a), 10); if (v > 1 && v < 100) el.setAttribute(a, String(v)); }
        if (tag !== 'BR') walk(n, el);
        dst.append(el);
      }
    };
    walk(doc.body, out);
    const res = out.innerHTML;
    if (htmlCache.size > 2000) htmlCache.clear();
    htmlCache.set(html, res);
    return res;
  }

  // ---------------------------------------------------------------- Darstellung
  const gradientCss = g => g.radial
    ? `radial-gradient(circle, ${g.stops.map(s => `${s[1]} ${s[0]}%`).join(', ')})`
    : `linear-gradient(${g.ang + 90}deg, ${g.stops.map(s => `${s[1]} ${s[0]}%`).join(', ')})`;

  function presetPath(shape) {
    switch (shape) {
      case 'triangle': return 'M50 0L100 100L0 100Z';
      case 'rtTriangle': return 'M0 0L100 100L0 100Z';
      case 'diamond': case 'flowChartDecision': return 'M50 0L100 50L50 100L0 50Z';
      case 'parallelogram': return 'M25 0L100 0L75 100L0 100Z';
      case 'trapezoid': return 'M25 0L75 0L100 100L0 100Z';
      case 'pentagon': return 'M50 0L100 38L81 100L19 100L0 38Z';
      case 'homePlate': return 'M0 0L80 0L100 50L80 100L0 100Z';
      case 'chevron': return 'M0 0L75 0L100 50L75 100L0 100L25 50Z';
      case 'hexagon': return 'M25 0L75 0L100 50L75 100L25 100L0 50Z';
      case 'octagon': return 'M29 0L71 0L100 29L100 71L71 100L29 100L0 71L0 29Z';
      case 'rightArrow': return 'M0 25L65 25L65 0L100 50L65 100L65 75L0 75Z';
      case 'leftArrow': return 'M100 25L35 25L35 0L0 50L35 100L35 75L100 75Z';
      case 'upArrow': return 'M25 100L25 35L0 35L50 0L100 35L75 35L75 100Z';
      case 'downArrow': return 'M25 0L25 65L0 65L50 100L100 65L75 65L75 0Z';
      case 'leftRightArrow': return 'M0 50L20 0L20 25L80 25L80 0L100 50L80 100L80 75L20 75L20 100Z';
      case 'plus': return 'M35 0H65V35H100V65H65V100H35V65H0V35H35Z';
      case 'heart': return 'M50 25C50 0 0 0 0 30C0 60 50 80 50 100C50 80 100 60 100 30C100 0 50 0 50 25Z';
      case 'snip1Rect': return 'M0 0L83 0L100 17L100 100L0 100Z';
      case 'star5': {
        let d = '';
        for (let i = 0; i < 10; i++) { const r = i % 2 ? 19 : 50, a = -Math.PI / 2 + i * Math.PI / 5; d += (i ? 'L' : 'M') + (50 + r * Math.cos(a)).toFixed(1) + ' ' + (50 + r * Math.sin(a) * 1.05 + 3).toFixed(1); }
        return d + 'Z';
      }
      case 'wedgeRectCallout': case 'wedgeRoundRectCallout': return 'M0 0H100V75H40L25 100L25 75H0Z';
      case 'cloudCallout': return 'M20 80C0 80 0 50 15 45C5 20 35 5 50 20C60 0 95 10 85 35C100 45 95 80 75 80Z';
      default: return null;
    }
  }

  function applyBox(el, it) {
    el.style.left = it.x + '%';
    el.style.top = it.y + '%';
    el.style.width = it.w + '%';
    el.style.height = it.h + '%';
    el.style.transform = it.rot ? `rotate(${it.rot}deg)` : '';
  }

  let gradSeq = 0;
  function shapeGeometry(it, ar) {
    const geo = document.createElement('div');
    geo.className = 'cv-geo';
    const flip = (it.flipH || it.flipV) ? `scale(${it.flipH ? -1 : 1},${it.flipV ? -1 : 1})` : '';
    const d = it.shape === 'path' ? it.path : presetPath(it.shape);
    const fillCss = it.gradient ? gradientCss(it.gradient) : it.fill || null;
    if (!d) {
      if (fillCss) geo.style.background = fillCss;
      if (it.fillImage) { geo.style.backgroundImage = `url("${imgSrc(it.fillImage)}")`; geo.style.backgroundSize = '100% 100%'; }
      if (it.stroke) geo.style.border = `${it.stroke.width}cqw ${it.stroke.dash === 'dot' ? 'dotted' : it.stroke.dash ? 'dashed' : 'solid'} ${it.stroke.color}`;
      if (it.shape === 'ellipse') geo.style.borderRadius = '50%';
      else if (/roundRect|flowChartAlternateProcess|round/.test(it.shape)) geo.style.borderRadius = `${(it.adj != null ? it.adj : 0.16667) * Math.min(it.w, it.h / ar)}cqw`;
      else if (it.shape === 'flowChartTerminator' || it.shape === 'plaque') geo.style.borderRadius = `${Math.min(it.w, it.h / ar) / 2}cqw`;
      if (flip) geo.style.transform = flip;
      return geo;
    }
    const ns = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(ns, 'svg');
    svg.setAttribute('viewBox', '0 0 100 100');
    svg.setAttribute('preserveAspectRatio', 'none');
    const p = document.createElementNS(ns, 'path');
    p.setAttribute('d', d);
    let fill = 'none';
    if (it.gradient || it.fillImage) {
      const defs = document.createElementNS(ns, 'defs');
      const id = 'cvg' + (++gradSeq);
      if (it.fillImage) {
        const pat = document.createElementNS(ns, 'pattern');
        pat.setAttribute('id', id); pat.setAttribute('patternUnits', 'objectBoundingBox'); pat.setAttribute('width', '1'); pat.setAttribute('height', '1');
        const im = document.createElementNS(ns, 'image');
        im.setAttribute('href', imgSrc(it.fillImage)); im.setAttribute('width', '100'); im.setAttribute('height', '100'); im.setAttribute('preserveAspectRatio', 'none');
        pat.append(im); defs.append(pat);
      } else {
        const g = document.createElementNS(ns, it.gradient.radial ? 'radialGradient' : 'linearGradient');
        g.setAttribute('id', id);
        if (!it.gradient.radial) {
          const a = it.gradient.ang * Math.PI / 180;
          g.setAttribute('x1', String(0.5 - Math.cos(a) / 2)); g.setAttribute('y1', String(0.5 - Math.sin(a) / 2));
          g.setAttribute('x2', String(0.5 + Math.cos(a) / 2)); g.setAttribute('y2', String(0.5 + Math.sin(a) / 2));
        }
        for (const [pos, c] of it.gradient.stops) { const st = document.createElementNS(ns, 'stop'); st.setAttribute('offset', pos + '%'); st.setAttribute('stop-color', c); g.append(st); }
        defs.append(g);
      }
      svg.append(defs);
      fill = `url(#${id})`;
    } else if (it.fill) fill = it.fill;
    p.setAttribute('fill', fill);
    if (it.stroke) {
      p.setAttribute('stroke', it.stroke.color);
      p.style.strokeWidth = it.stroke.width + 'cqw';
      p.setAttribute('vector-effect', 'non-scaling-stroke');
      p.setAttribute('stroke-linejoin', 'round');
      if (it.stroke.dash) p.style.strokeDasharray = it.stroke.dash === 'dot' ? `${it.stroke.width}cqw ${it.stroke.width}cqw` : `${it.stroke.width * 4}cqw ${it.stroke.width * 2}cqw`;
    }
    svg.append(p);
    if (flip) svg.style.transform = flip;
    geo.append(svg);
    return geo;
  }

  /** Innerer Textbereich je Form (wie PowerPoint), in cqw: [links, oben, rechts, unten] */
  function textInset(it, ar) {
    const w = it.w, h = it.h / ar, ss = Math.min(w, h);
    switch (it.shape) {
      case 'ellipse': return [w * 0.1464, h * 0.1464, w * 0.1464, h * 0.1464];
      case 'roundRect': return Array(4).fill((it.adj != null ? it.adj : 0.16667) * ss * 0.2929);
      case 'chevron': return [ss * 0.5, 0, ss * 0.5, 0];
      case 'homePlate': return [0, 0, ss * 0.25, 0];
      case 'diamond': case 'flowChartDecision': return [w / 4, h / 4, w / 4, h / 4];
      case 'triangle': return [w / 4, h / 2, w / 4, 0];
      case 'rtTriangle': return [w / 12, h * 7 / 12, w * 7 / 12, h / 12];
      case 'hexagon': case 'octagon': return [ss * 0.25, ss * 0.12, ss * 0.25, ss * 0.12];
      case 'pentagon': return [w * 0.19, h * 0.25, w * 0.19, 0];
      case 'parallelogram': case 'trapezoid': return [ss * 0.35, ss * 0.15, ss * 0.35, ss * 0.15];
      case 'rightArrow': return [0, h * 0.25, ss * 0.25, h * 0.25];
      case 'leftArrow': return [ss * 0.25, h * 0.25, 0, h * 0.25];
      case 'upArrow': return [w * 0.25, ss * 0.25, w * 0.25, 0];
      case 'downArrow': return [w * 0.25, 0, w * 0.25, ss * 0.25];
      case 'star5': return [w * 0.3, h * 0.38, w * 0.3, h * 0.2];
      case 'plus': return [0, h * 0.35, 0, h * 0.35];
      default: return [0, 0, 0, 0];
    }
  }

  function textLayer(it, ar) {
    const tx = document.createElement('div');
    tx.className = 'cv-tx cv-a-' + (it.anchor || 't');
    const base = it.pad || [0.75, 0.375, 0.75, 0.375];
    const ins = textInset(it, ar);
    const pad = base.map((v, i) => Math.round((v + ins[i]) * 1000) / 1000);
    tx.style.padding = `${pad[1]}cqw ${pad[2]}cqw ${pad[3]}cqw ${pad[0]}cqw`;
    if (it.vert) tx.classList.add('cv-vert', 'cv-' + it.vert);
    const inner = document.createElement('div');
    inner.className = 'cv-txi' + (it.nowrap ? ' cv-nowrap' : '');
    inner.innerHTML = sanitizeHtml(it.html);
    tx.append(inner);
    return tx;
  }

  function lineEl(it, ar) {
    const el = document.createElement('div');
    el.className = 'cv-it cv-line';
    const dx = it.x2 - it.x1, dy = (it.y2 - it.y1) / ar; // in cqw
    const len = Math.sqrt(dx * dx + dy * dy);
    const ang = Math.atan2(dy, dx) * 180 / Math.PI;
    const s = it.stroke;
    el.style.left = it.x1 + '%';
    el.style.top = it.y1 + '%';
    el.style.width = len + 'cqw';
    el.style.transform = `rotate(${ang}deg)`;
    const bar = document.createElement('div');
    bar.className = 'cv-line-bar';
    bar.style.borderTop = `${s.width}cqw ${s.dash === 'dot' ? 'dotted' : s.dash ? 'dashed' : 'solid'} ${s.color}`;
    bar.style.top = `${-s.width / 2}cqw`;
    el.append(bar);
    const head = (end) => {
      const a = document.createElement('div');
      a.className = 'cv-arrow ' + end;
      const size = Math.max(0.6, s.width * 3);
      a.style.borderWidth = `${size / 2}cqw 0 ${size / 2}cqw ${size}cqw`;
      a.style.borderLeftColor = s.color;
      a.style.top = `${-size / 2}cqw`;
      el.append(a);
    };
    if (s.tail) head('end');
    if (s.head) head('start');
    return el;
  }

  function itemEl(it, ar) {
    if (it.kind === 'line') return lineEl(it, ar);
    const el = document.createElement('div');
    el.className = 'cv-it cv-' + it.kind;
    applyBox(el, it);
    if (it.shadow) el.style.filter = it.shadow;
    if (it.kind === 'shape') {
      if (it.fill || it.gradient || it.fillImage || it.stroke) el.append(shapeGeometry(it, ar));
      if (it.html) el.append(textLayer(it, ar));
    } else if (it.kind === 'image') {
      const box = document.createElement('div');
      box.className = 'cv-imgbox';
      if (it.shape === 'ellipse') box.style.borderRadius = '50%';
      else if (it.shape && /round/i.test(it.shape)) box.style.borderRadius = `${0.16667 * Math.min(it.w, it.h / ar)}cqw`;
      if (it.stroke) box.style.outline = `${it.stroke.width}cqw solid ${it.stroke.color}`;
      const img = document.createElement('img');
      img.alt = '';
      img.draggable = false;
      img.src = imgSrc(it.src);
      const [l, t, r, b] = it.crop || [0, 0, 0, 0];
      const fw = 1 - l - r, fh = 1 - t - b;
      img.style.width = (100 / (fw || 1)) + '%';
      img.style.height = (100 / (fh || 1)) + '%';
      img.style.left = (-l / (fw || 1) * 100) + '%';
      img.style.top = (-t / (fh || 1) * 100) + '%';
      if (it.flipH || it.flipV) img.style.transform = `scale(${it.flipH ? -1 : 1},${it.flipV ? -1 : 1})`;
      box.append(img);
      el.append(box);
    } else if (it.kind === 'table') {
      const tx = document.createElement('div');
      tx.className = 'cv-txi cv-table-in';
      tx.innerHTML = sanitizeHtml(it.html);
      el.append(tx);
    } else if (it.kind === 'chart') {
      el.innerHTML = chartSvg(it.chart, it.w, it.h / ar);
    } else if (it.kind === 'missing') {
      el.append(Object.assign(document.createElement('span'), { textContent: it.label || 'nicht übernommen' }));
    }
    return el;
  }

  /** Folie darstellen. Liefert { wrap, cv } */
  function render(slide) {
    const ar = slide.aspect || 16 / 9;
    const wrap = document.createElement('div');
    wrap.className = 'cv-wrap';
    const cv = document.createElement('div');
    cv.className = 'cv';
    cv.style.width = (ar >= 16 / 9 ? 100 : (ar / (16 / 9)) * 100) + '%';
    cv.style.aspectRatio = String(ar);
    const bg = slide.bg || {};
    cv.style.background = bg.gradient ? gradientCss(bg.gradient) : (bg.color || '#ffffff');
    if (bg.image) { cv.style.backgroundImage = `url("${imgSrc(bg.image)}")`; cv.style.backgroundSize = '100% 100%'; }
    for (const it of slide.items || []) {
      const el = itemEl(it, ar);
      el._item = it;
      cv.append(el);
    }
    wrap.append(cv);
    return { wrap, cv };
  }

  // ---------------------------------------------------------------- Diagramme (SVG)
  function chartSvg(c, wCqw, hCqw) {
    const U = 10; // 1 cqw = 10 Einheiten
    const W = Math.max(1, wCqw * U), H = Math.max(1, hCqw * U);
    const fs = c.fs * U;
    const font = `font-family="${esc((c.font ? `'${c.font}', ` : '') + 'Carlito, Segoe UI, sans-serif')}" fill="${c.text}"`;
    const parts = [];
    const txt = (x, y, s, anchor = 'middle', size = fs, extra = '') => parts.push(`<text x="${x.toFixed(1)}" y="${y.toFixed(1)}" font-size="${size.toFixed(1)}" text-anchor="${anchor}" ${extra}>${esc(s)}</text>`);
    let top = fs * 0.6, bottom = H - fs * 0.4, left = fs * 0.6, right = W - fs * 0.6;
    if (c.title) { txt(W / 2, top + fs * 1.1, c.title, 'middle', fs * 1.3, 'font-weight="600"'); top += fs * 2; }
    const pie = c.type === 'pie' || c.type === 'doughnut';
    const pal = c.palette.length ? c.palette : ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];
    const legendItems = pie ? (c.categories.length ? c.categories : c.series[0].values.map((_, i) => String(i + 1))).map((n, i) => ({ n, c: (c.series[0].points || []).find(p => p.idx === i)?.c || pal[i % pal.length] })) : c.series.map(s => ({ n: s.name, c: s.color }));
    if (c.legend) {
      const sw = fs * 0.8;
      if (c.legend === 'b' || c.legend === 't') {
        const widths = legendItems.map(l => sw + fs * 0.4 + l.n.length * fs * 0.55 + fs);
        const total = widths.reduce((a, b) => a + b, 0);
        let x = Math.max(left, (W - total) / 2);
        const y = c.legend === 'b' ? bottom - fs * 0.3 : top + fs;
        legendItems.forEach((l, i) => { parts.push(`<rect x="${x.toFixed(1)}" y="${(y - sw * 0.85).toFixed(1)}" width="${sw}" height="${sw}" fill="${l.c}"/>`); txt(x + sw + fs * 0.3, y, l.n, 'start'); x += widths[i]; });
        if (c.legend === 'b') bottom -= fs * 1.8; else top += fs * 1.8;
      } else {
        const lw = Math.min(W * 0.4, Math.max(...legendItems.map(l => l.n.length)) * fs * 0.55 + sw + fs * 1.2);
        const x0 = c.legend === 'l' ? left : right - lw;
        let y = (top + bottom) / 2 - legendItems.length * fs * 0.75 + fs;
        legendItems.forEach(l => { parts.push(`<rect x="${x0.toFixed(1)}" y="${(y - sw * 0.85).toFixed(1)}" width="${sw}" height="${sw}" fill="${l.c}"/>`); txt(x0 + sw + fs * 0.3, y, l.n, 'start'); y += fs * 1.5; });
        if (c.legend === 'l') left += lw + fs * 0.5; else right -= lw + fs * 0.5;
      }
    }
    if (pie) {
      const vals = c.series[0].values.map(v => Math.max(0, v));
      const sum = vals.reduce((a, b) => a + b, 0) || 1;
      const cx = (left + right) / 2, cy = (top + bottom) / 2, r = Math.max(1, Math.min(right - left, bottom - top) / 2 - fs * 0.3);
      let a0 = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a1 = a0 + v / sum * Math.PI * 2;
        const col = legendItems[i] ? legendItems[i].c : pal[i % pal.length];
        if (v / sum > 0.9999) parts.push(`<circle cx="${cx}" cy="${cy}" r="${r}" fill="${col}"/>`);
        else if (v > 0) {
          const large = a1 - a0 > Math.PI ? 1 : 0;
          parts.push(`<path d="M${cx} ${cy}L${(cx + r * Math.cos(a0)).toFixed(1)} ${(cy + r * Math.sin(a0)).toFixed(1)}A${r} ${r} 0 ${large} 1 ${(cx + r * Math.cos(a1)).toFixed(1)} ${(cy + r * Math.sin(a1)).toFixed(1)}Z" fill="${col}" stroke="#fff" stroke-width="${(fs * 0.08).toFixed(1)}"/>`);
        }
        if (c.labels && v > 0) {
          const am = (a0 + a1) / 2, rr = c.type === 'doughnut' ? r * 0.78 : r * 0.62;
          txt(cx + rr * Math.cos(am), cy + rr * Math.sin(am) + fs * 0.35, c.labels === 'pct' ? Math.round(v / sum * 100) + ' %' : formatNum(v), 'middle', fs, 'fill="#fff"');
        }
        a0 = a1;
      });
      if (c.type === 'doughnut') parts.push(`<circle cx="${cx}" cy="${cy}" r="${(r * 0.55).toFixed(1)}" fill="#fff"/>`);
    } else {
      const cats = c.categories.length ? c.categories : c.series[0].values.map((_, i) => String(i + 1));
      const n = cats.length;
      const stacked = c.stacked;
      let max = 0, min = 0;
      for (let i = 0; i < n; i++) {
        if (stacked) {
          const tot = c.series.reduce((a, s) => a + Math.max(0, s.values[i] || 0), 0);
          max = Math.max(max, stacked === 2 ? 100 : tot);
        } else for (const s of c.series) { max = Math.max(max, s.values[i] || 0); min = Math.min(min, s.values[i] || 0); }
      }
      const step = niceStep((max - min) / 5 || 1);
      max = Math.ceil(max / step) * step || step; min = Math.floor(min / step) * step;
      const horiz = c.type === 'bar';
      const labW = horiz ? Math.min((right - left) * 0.35, Math.max(...cats.map(x => x.length)) * fs * 0.55 + fs * 0.6) : Math.max(...[max, min].map(v => formatNum(v).length)) * fs * 0.6 + fs * 0.6;
      const x0 = left + labW, y0 = top + fs * 0.5, x1 = right, y1 = bottom - fs * 1.8;
      const val2pos = v => horiz ? x0 + (v - min) / (max - min) * (x1 - x0) : y1 - (v - min) / (max - min) * (y1 - y0);
      for (let v = min; v <= max + step / 2; v += step) {
        const p = val2pos(v);
        if (horiz) { parts.push(`<line x1="${p.toFixed(1)}" y1="${y0}" x2="${p.toFixed(1)}" y2="${y1}" stroke="#d9d9d9" stroke-width="${fs * 0.06}"/>`); txt(p, y1 + fs * 1.3, formatNum(v)); }
        else { parts.push(`<line x1="${x0}" y1="${p.toFixed(1)}" x2="${x1}" y2="${p.toFixed(1)}" stroke="#d9d9d9" stroke-width="${fs * 0.06}"/>`); txt(x0 - fs * 0.4, p + fs * 0.35, formatNum(v), 'end'); }
      }
      const band = (horiz ? (y1 - y0) : (x1 - x0)) / n;
      cats.forEach((cat, i) => {
        if (horiz) txt(x0 - fs * 0.4, y0 + band * (i + 0.5) + fs * 0.35, cat, 'end');
        else txt(x0 + band * (i + 0.5), y1 + fs * 1.3, cat);
      });
      if (c.type === 'col' || c.type === 'bar') {
        const groups = stacked ? 1 : c.series.length;
        const gw = band * 0.7, bw = gw / groups;
        cats.forEach((_, i) => {
          let acc = 0;
          const tot = stacked === 2 ? c.series.reduce((a, s) => a + Math.max(0, s.values[i] || 0), 0) || 1 : 1;
          c.series.forEach((s, si) => {
            let v = s.values[i] || 0;
            if (stacked === 2) v = v / tot * 100;
            const from = stacked ? acc : Math.max(0, min), to = stacked ? acc + v : v;
            acc += stacked ? v : 0;
            const pa = val2pos(from), pb = val2pos(to);
            const off = (horiz ? y0 : x0) + band * i + (band - gw) / 2 + (stacked ? 0 : bw * si);
            const col = (s.points || []).find(p => p.idx === i)?.c || s.color;
            if (horiz) parts.push(`<rect x="${Math.min(pa, pb).toFixed(1)}" y="${off.toFixed(1)}" width="${Math.abs(pb - pa).toFixed(1)}" height="${(bw * 0.92).toFixed(1)}" fill="${col}"/>`);
            else parts.push(`<rect x="${off.toFixed(1)}" y="${Math.min(pa, pb).toFixed(1)}" width="${(bw * 0.92).toFixed(1)}" height="${Math.abs(pb - pa).toFixed(1)}" fill="${col}"/>`);
            if (c.labels) {
              if (horiz) txt(Math.max(pa, pb) + fs * 0.3, off + bw * 0.46 + fs * 0.35, formatNum(s.values[i] || 0), 'start');
              else txt(off + bw * 0.46, Math.min(pa, pb) - fs * 0.3, formatNum(s.values[i] || 0));
            }
          });
        });
      } else {
        const acc = cats.map(() => 0);
        c.series.forEach(s => {
          const pts = cats.map((_, i) => {
            let v = s.values[i] || 0;
            if (stacked) { acc[i] += v; v = acc[i]; }
            return [x0 + band * (i + 0.5), val2pos(v)];
          });
          const d = pts.map((p, i) => (i ? 'L' : 'M') + p[0].toFixed(1) + ' ' + p[1].toFixed(1)).join('');
          if (c.type === 'area') parts.push(`<path d="${d}L${pts[pts.length - 1][0].toFixed(1)} ${val2pos(Math.max(0, min)).toFixed(1)}L${pts[0][0].toFixed(1)} ${val2pos(Math.max(0, min)).toFixed(1)}Z" fill="${s.color}" fill-opacity="0.85"/>`);
          else {
            parts.push(`<path d="${d}" fill="none" stroke="${s.color}" stroke-width="${(fs * 0.22).toFixed(1)}" stroke-linejoin="round"/>`);
            pts.forEach(p => parts.push(`<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="${(fs * 0.28).toFixed(1)}" fill="${s.color}"/>`));
          }
        });
      }
      parts.push(`<line x1="${x0}" y1="${y1}" x2="${x1}" y2="${y1}" stroke="#bfbfbf" stroke-width="${fs * 0.08}"/>`);
    }
    return `<svg class="cv-chart" viewBox="0 0 ${W.toFixed(1)} ${H.toFixed(1)}" preserveAspectRatio="none" ${font}>${parts.join('')}</svg>`;
  }
  function niceStep(raw) {
    const p = Math.pow(10, Math.floor(Math.log10(raw)));
    const f = raw / p;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
  }
  const formatNum = v => (Math.abs(v) >= 1000 || Number.isInteger(v) ? Math.round(v).toLocaleString('de-DE') : (Math.round(v * 100) / 100).toLocaleString('de-DE'));

  // ---------------------------------------------------------------- Editor
  class Editor {
    /**
     * @param {HTMLElement} stage   .stage-Element
     * @param {object} slide        canvas-Folie (wird direkt verändert)
     * @param {{onChange: Function, onSelect: Function}} opts
     */
    constructor(stage, slide, opts) {
      this.stage = stage;
      this.slide = slide;
      this.opts = opts || {};
      this.sel = null;
      this.editing = null;
      this.undoStack = [];
      this.mount();
    }

    get ar() { return this.slide.aspect || 16 / 9; }

    mount() {
      this.stopEditing(true);
      this.stage.innerHTML = '';
      this.stage.classList.add('cv-editing');
      const { wrap, cv } = render(this.slide);
      this.cv = cv;
      this.stage.append(wrap);
      this.overlay = document.createElement('div');
      this.overlay.className = 'cv-sel';
      cv.append(this.overlay);
      cv.addEventListener('pointerdown', e => this.down(e));
      cv.addEventListener('dblclick', e => { const el = e.target.closest('.cv-it'); if (el && el._item) this.startEditing(el._item, true); });
      if (this.sel && !this.slide.items.includes(this.sel)) this.sel = null;
      this.drawSel();
    }

    elOf(it) { return [...this.cv.children].find(c => c._item === it) || null; }

    refreshItem(it) {
      const old = this.elOf(it);
      const el = itemEl(it, this.ar);
      el._item = it;
      if (old) old.replaceWith(el); else this.cv.insertBefore(el, this.overlay);
      return el;
    }

    snapshot() {
      this.undoStack.push(JSON.stringify({ items: this.slide.items, bg: this.slide.bg }));
      if (this.undoStack.length > 60) this.undoStack.shift();
    }
    undo() {
      const s = this.undoStack.pop();
      if (!s) return false;
      const d = JSON.parse(s);
      this.slide.items.splice(0, this.slide.items.length, ...d.items);
      this.slide.bg = d.bg;
      this.sel = null;
      this.mount();
      this.changed();
      return true;
    }

    changed() { if (this.opts.onChange) this.opts.onChange(); }

    saveRange() {
      const s = getSelection();
      this.savedRange = this.editing && s.rangeCount && this.textNode(this.editing) && this.textNode(this.editing).contains(s.anchorNode) ? s.getRangeAt(0).cloneRange() : null;
    }
    restoreRange() {
      if (!this.savedRange || !this.editing) return;
      const node = this.textNode(this.editing);
      if (!node) return;
      node.focus();
      const s = getSelection(); s.removeAllRanges(); s.addRange(this.savedRange);
    }

    select(it) {
      if (this.editing && this.editing !== it) this.stopEditing();
      this.sel = it;
      this.drawSel();
      if (this.opts.onSelect) this.opts.onSelect(it);
    }

    drawSel() {
      const o = this.overlay;
      if (!o) return;
      o.innerHTML = '';
      const it = this.sel;
      if (!it) { o.style.display = 'none'; return; }
      o.style.display = 'block';
      o.classList.toggle('is-editing', this.editing === it);
      if (it.kind === 'line') {
        Object.assign(o.style, { left: '0', top: '0', width: '100%', height: '100%', transform: '' });
        o.classList.add('line-sel');
        for (const [k, x, y] of [['p1', it.x1, it.y1], ['p2', it.x2, it.y2]]) {
          const hd = document.createElement('div');
          hd.className = 'cv-h cv-h-pt';
          hd.dataset.h = k;
          hd.style.left = x + '%'; hd.style.top = y + '%';
          o.append(hd);
        }
        return;
      }
      o.classList.remove('line-sel');
      applyBox(o, it);
      for (const k of ['nw', 'ne', 'sw', 'se', 'n', 's', 'e', 'w']) {
        const hd = document.createElement('div');
        hd.className = 'cv-h cv-h-' + k;
        hd.dataset.h = k;
        o.append(hd);
      }
    }

    pct(e) {
      const r = this.cv.getBoundingClientRect();
      return { x: (e.clientX - r.left) / r.width * 100, y: (e.clientY - r.top) / r.height * 100 };
    }

    down(e) {
      if (e.button > 0) return;
      const handle = e.target.closest('.cv-h');
      const itEl = e.target.closest('.cv-it');
      if (this.editing && itEl && itEl._item === this.editing && !handle) return; // Text bearbeiten: normaler Cursor
      if (!handle && !itEl) { this.stopEditing(); this.select(null); return; }
      const it = handle ? this.sel : itEl._item;
      const wasSelected = this.sel === it;
      if (!wasSelected) this.select(it);
      e.preventDefault();
      const start = this.pct(e);
      const orig = JSON.parse(JSON.stringify(it));
      let moved = false;
      const mode = handle ? handle.dataset.h : 'move';
      this.cv.setPointerCapture(e.pointerId);
      const move = ev => {
        const p = this.pct(ev);
        const dx = p.x - start.x, dy = p.y - start.y;
        if (!moved && Math.abs(dx) + Math.abs(dy) < 0.4) return;
        if (!moved) { moved = true; this.snapshot(); if (this.editing) this.stopEditing(); }
        this.applyDrag(it, orig, mode, dx, dy, ev.shiftKey);
        if (it.kind === 'line' || mode !== 'move') this.refreshItem(it); else applyBox(this.elOf(it), it);
        this.drawSel();
      };
      const up = () => {
        this.cv.removeEventListener('pointermove', move);
        this.cv.removeEventListener('pointerup', up);
        this.cv.removeEventListener('pointercancel', up);
        if (moved) this.changed();
        else if (wasSelected && !handle && (it.kind === 'shape' || it.kind === 'table')) this.startEditing(it);
      };
      this.cv.addEventListener('pointermove', move);
      this.cv.addEventListener('pointerup', up);
      this.cv.addEventListener('pointercancel', up);
    }

    applyDrag(it, o, mode, dx, dy, shift) {
      const r = v => Math.round(v * 100) / 100;
      if (it.kind === 'line') {
        if (mode === 'move' || mode === 'p1') { it.x1 = r(o.x1 + dx); it.y1 = r(o.y1 + dy); }
        if (mode === 'move' || mode === 'p2') { it.x2 = r(o.x2 + dx); it.y2 = r(o.y2 + dy); }
        return;
      }
      if (mode === 'move') { it.x = r(o.x + dx); it.y = r(o.y + dy); return; }
      let { x, y, w, h } = o;
      if (/e/.test(mode)) w = o.w + dx;
      if (/w/.test(mode)) { w = o.w - dx; x = o.x + dx; }
      if (/s/.test(mode)) h = o.h + dy;
      if (/^n/.test(mode)) { h = o.h - dy; y = o.y + dy; }
      // Bilder (und mit Umschalt alles) proportional an den Ecken
      if ((it.kind === 'image' || shift) && mode.length === 2 && o.w && o.h) {
        const k = Math.max(w / o.w, h / o.h);
        w = o.w * k; h = o.h * k;
        if (/w/.test(mode)) x = o.x + o.w - w;
        if (/^n/.test(mode)) y = o.y + o.h - h;
      }
      if (w < 1) { if (/w/.test(mode)) x -= 1 - w; w = 1; }
      if (h < 1) { if (/^n/.test(mode)) y -= 1 - h; h = 1; }
      Object.assign(it, { x: r(x), y: r(y), w: r(w), h: r(h) });
    }

    // ---- Text bearbeiten
    textNode(it) {
      const el = this.elOf(it);
      return el && el.querySelector('.cv-txi');
    }

    startEditing(it, selectAll) {
      if (!it || (it.kind !== 'shape' && it.kind !== 'table')) return;
      if (this.editing === it) return;
      this.stopEditing();
      this.snapshot();
      if (it.kind === 'shape' && !it.html) {
        it.html = `<p style="font-size:${(1800 * 12700 / 12192000).toFixed(3)}cqw;text-align:center"><br></p>`;
        it.anchor = 'ctr';
        it.pad = [0.75, 0.375, 0.75, 0.375];
        this.refreshItem(it);
        selectAll = false;
      }
      const node = this.textNode(it);
      if (!node) return;
      this.editing = it;
      node.contentEditable = 'true';
      node.spellcheck = true;
      node.focus();
      try {
        const range = document.createRange();
        range.selectNodeContents(node);
        if (!selectAll) range.collapse(false);
        const s = getSelection(); s.removeAllRanges(); s.addRange(range);
      } catch { /* egal */ }
      node.oninput = () => { clearTimeout(this.inputTimer); this.inputTimer = setTimeout(() => this.syncText(), 250); };
      node.onblur = () => setTimeout(() => { if (this.editing === it && !this.keepFocus) this.stopEditing(); }, 150);
      node.addEventListener('paste', e => {
        // nur reinen Text einfügen
        e.preventDefault();
        const t = (e.clipboardData || window.clipboardData).getData('text/plain');
        document.execCommand('insertText', false, t);
      });
      this.drawSel();
      if (this.opts.onSelect) this.opts.onSelect(this.sel);
    }

    syncText() {
      const it = this.editing;
      if (!it) return;
      const node = this.textNode(it);
      if (!node) return;
      it.html = sanitizeHtml(node.innerHTML);
      this.changed();
    }

    stopEditing(silent) {
      const it = this.editing;
      if (!it) return;
      clearTimeout(this.inputTimer);
      const node = this.textNode(it);
      if (node) { it.html = sanitizeHtml(node.innerHTML); node.contentEditable = 'false'; }
      this.editing = null;
      // leere Textfelder ohne Füllung entfernen
      if (it.kind === 'shape' && !(node && node.textContent.trim()) && !it.fill && !it.gradient && !it.stroke && !it.fillImage) {
        const i = this.slide.items.indexOf(it);
        if (i >= 0) this.slide.items.splice(i, 1);
        if (node) node.closest('.cv-it').remove();
        if (this.sel === it) this.sel = null;
      }
      if (!silent) { this.drawSel(); this.changed(); if (this.opts.onSelect) this.opts.onSelect(this.sel); }
    }

    // ---- Befehle
    /** Formatierung auf Auswahl (beim Bearbeiten) oder ganzes Element anwenden */
    exec(cmd, value) {
      const it = this.sel;
      if (!it || (it.kind !== 'shape' && it.kind !== 'table')) return false;
      const editingNow = this.editing === it;
      if (!it.html && it.kind === 'shape') { this.startEditing(it); }
      const node = this.textNode(it);
      if (!node) return false;
      if (!editingNow) this.snapshot();
      const sel = getSelection();
      const hasRange = editingNow && sel.rangeCount && !sel.isCollapsed && node.contains(sel.anchorNode);
      const wasEditable = node.isContentEditable;
      if (!hasRange) {
        node.contentEditable = 'true';
        const range = document.createRange();
        range.selectNodeContents(node);
        sel.removeAllRanges(); sel.addRange(range);
      }
      try { document.execCommand('styleWithCSS', false, true); } catch { /* egal */ }
      document.execCommand(cmd, false, value);
      it.html = sanitizeHtml(node.innerHTML);
      if (!hasRange && !wasEditable) { node.contentEditable = 'false'; sel.removeAllRanges(); }
      this.changed();
      return true;
    }

    /** Stil für alle Absätze/Textteile im Element setzen */
    styleAll(fn) {
      const it = this.sel;
      if (!it || !it.html) return;
      if (this.editing !== it) this.snapshot();
      const node = this.textNode(it);
      fn(node);
      it.html = sanitizeHtml(node.innerHTML);
      this.changed();
    }

    fontSize(factor) {
      this.styleAll(node => {
        for (const el of [node, ...node.querySelectorAll('*')]) {
          const fs = el.style.fontSize;
          const m = /^([\d.]+)cqw$/.exec(fs || '');
          if (m) el.style.fontSize = Math.max(0.3, Math.round(parseFloat(m[1]) * factor * 1000) / 1000) + 'cqw';
          else if (/px$/.test(fs || '')) el.style.fontSize = '';
        }
      });
    }

    align(v) { this.styleAll(node => node.querySelectorAll('p,div,li').forEach(p => { p.style.textAlign = v; })); }

    color(c) {
      this.restoreRange();
      if (this.editing === this.sel) { const s = getSelection(); if (s.rangeCount && !s.isCollapsed) { this.exec('foreColor', c); return; } }
      this.styleAll(node => node.querySelectorAll('p,span,div,li,b,i,u,td').forEach(el => { el.style.color = c; }));
    }

    setFill(c) {
      const it = this.sel;
      if (!it || it.kind !== 'shape') return;
      this.snapshot();
      delete it.gradient; delete it.fillImage;
      if (c) it.fill = c; else delete it.fill;
      this.refreshItem(it);
      this.changed();
    }

    setBackground(c) {
      this.snapshot();
      this.slide.bg = { color: c };
      this.mount();
      this.changed();
    }

    order(dir) {
      const it = this.sel;
      if (!it) return;
      this.snapshot();
      const a = this.slide.items, i = a.indexOf(it);
      a.splice(i, 1);
      if (dir === 'front') a.push(it); else a.unshift(it);
      this.mount();
      this.changed();
    }

    remove() {
      const it = this.sel;
      if (!it) return;
      this.snapshot();
      this.editing = null;
      const i = this.slide.items.indexOf(it);
      if (i >= 0) this.slide.items.splice(i, 1);
      const el = this.elOf(it); if (el) el.remove();
      this.sel = null;
      this.drawSel();
      this.changed();
    }

    duplicate() {
      const it = this.sel;
      if (!it) return;
      this.snapshot();
      const c = JSON.parse(JSON.stringify(it));
      c.id = newSlideId();
      if (c.kind === 'line') { c.x1 += 2; c.x2 += 2; c.y1 += 2; c.y2 += 2; } else { c.x += 2; c.y += 2; }
      this.slide.items.push(c);
      this.refreshItem(c);
      this.select(c);
      this.changed();
    }

    nudge(dx, dy) {
      const it = this.sel;
      if (!it || this.editing) return;
      this.snapshot();
      if (it.kind === 'line') { it.x1 += dx; it.x2 += dx; it.y1 += dy; it.y2 += dy; this.refreshItem(it); }
      else { it.x += dx; it.y += dy; applyBox(this.elOf(it), it); }
      this.drawSel();
      this.changed();
    }

    add(item, edit) {
      this.snapshot();
      item.id = newSlideId();
      this.slide.items.push(item);
      this.refreshItem(item);
      this.select(item);
      this.changed();
      if (edit) this.startEditing(item, true);
    }

    addText() {
      const fs = (2400 * 12700 / 12192000).toFixed(3);
      this.add({ kind: 'shape', shape: 'rect', x: 25, y: 40, w: 50, h: 14, anchor: 't', pad: [0.75, 0.375, 0.75, 0.375], html: `<p style="font-size:${fs}cqw;text-align:left"><span>Neuer Text</span></p>` }, true);
    }
    addShape(shape, fill) { this.add({ kind: 'shape', shape, x: 40, y: 35, w: 20, h: 20 * this.ar, fill }); }
    addImage(ref, natW, natH) {
      const ar = this.ar;
      let w = 40, h = natW && natH ? w * ar * natH / natW : 30;
      if (h > 80) { w = w * 80 / h; h = 80; }
      this.add({ kind: 'image', src: ref, x: (100 - w) / 2, y: (100 - h) / 2, w, h });
    }
  }

  /** Schriftname → CSS font-family mit passendem Ersatz */
  function fontCss(name) { return (typeof name === 'string' && cleanFamily(name)) || 'inherit'; }

  /** Design einer importierten PowerPoint prüfen (Hintergrund, Grafiken, Bereiche, Farben, Schriften) */
  function sanitizeDesign(d) {
    if (!d || typeof d !== 'object') return null;
    const okFont = v => (typeof v === 'string' ? v.replace(/["';{}<>\\]/g, '').slice(0, 60) : '');
    const rect = (r, def) => (r && typeof r === 'object'
      ? { x: okNum(r.x, -10, 110, def.x), y: okNum(r.y, -10, 110, def.y), w: okNum(r.w, 2, 120, def.w), h: okNum(r.h, 2, 120, def.h) }
      : Object.assign({}, def));
    const base = sanitizeSlideData({ aspect: d.aspect, bg: d.bg, items: d.items }, {});
    const t = d.title || {}, b = d.body || {}, p = d.palette || {};
    return {
      id: (typeof d.id === 'string' ? d.id.replace(/[^A-Za-z0-9]/g, '') : '').slice(0, 20) || newSlideId(),
      v: [2, 3].includes(d.v) ? d.v : 1, dark: !!d.dark,
      orig: Array.isArray(d.orig) ? d.orig.map(okColor).filter(Boolean).slice(0, 8) : undefined,
      aspect: base.aspect, bg: base.bg, items: base.items.filter(i => i.kind !== 'missing'),
      title: Object.assign(rect(t, { x: 5, y: 4, w: 90, h: 15 }), {
        font: okFont(t.font), size: okNum(t.size, 1.5, 8, 4.2), color: okColor(t.color), bold: !!t.bold, italic: !!t.italic,
        align: ['left', 'center', 'right'].includes(t.align) ? t.align : 'left', anchor: ['t', 'ctr', 'b'].includes(t.anchor) ? t.anchor : 'ctr', caps: !!t.caps,
      }),
      body: Object.assign(rect(b, { x: 5, y: 24, w: 90, h: 68 }), { font: okFont(b.font), color: okColor(b.color) }),
      palette: {
        bg: okColor(p.bg) || '#ffffff', text: okColor(p.text) || '#1c2030', muted: okColor(p.muted) || '#6b7183',
        accent: okColor(p.accent) || '#3b5bdb', panel: okColor(p.panel) || '#f1f3f7',
        colors: (Array.isArray(p.colors) ? p.colors : []).map(okColor).filter(Boolean).slice(0, 8),
        font: okFont(p.font), headFont: okFont(p.headFont),
      },
    };
  }

  // ---------------------------------------------------------------- Design auswerten
  const hexRgb = c => {
    let m = /^#([0-9a-f]{6})/i.exec(c || '');
    if (m) { const n = parseInt(m[1], 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255].map(v => v / 255); }
    m = /^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)/i.exec(c || '');
    return m ? [m[1], m[2], m[3]].map(v => Math.min(1, +v / 255)) : null;
  };
  const lin = v => (v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4));
  const relLum = rgb => 0.2126 * lin(rgb[0]) + 0.7152 * lin(rgb[1]) + 0.0722 * lin(rgb[2]);
  const contrast = (a, b) => { const x = relLum(a), y = relLum(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); };
  const toHex = rgb => '#' + rgb.map(v => Math.round(v * 255).toString(16).padStart(2, '0')).join('');

  /** Durchschnittsfarbe eines gespeicherten Bildes (für Hintergrundbilder) */
  function sampleImage(ref) {
    return new Promise(resolve => {
      const url = imgSrc(ref);
      if (!url) { resolve(null); return; }
      const img = new Image();
      img.onload = () => {
        try {
          const c = document.createElement('canvas');
          c.width = 24; c.height = 24;
          const x = c.getContext('2d');
          x.drawImage(img, 0, 0, 24, 24);
          const d = x.getImageData(0, 0, 24, 24).data;
          let r = 0, g = 0, b = 0, n = 0;
          for (let i = 0; i < d.length; i += 4) { if (d[i + 3] < 128) continue; r += d[i]; g += d[i + 1]; b += d[i + 2]; n++; }
          resolve(n ? [r / n / 255, g / n / 255, b / n / 255] : null);
        } catch { resolve(null); }
      };
      img.onerror = () => resolve(null);
      img.src = url;
    });
  }

  /** Großes Bild über (fast) die ganze Folie = Hintergrundbild */
  const isBackdrop = it => it.kind === 'image' && it.w >= 85 && it.h >= 85;
  /** Für Abstimmungsfolien nur Hintergrund und kleine Elemente am Rand (Logo, Fußzeile, Seitenzahl) übernehmen */
  function isDecoration(it) {
    if (isBackdrop(it)) return true;
    if (it.kind === 'missing' || it.kind === 'chart' || it.kind === 'table') return false;
    if (it.kind === 'line') {
      const ys = [it.y1, it.y2], xs = [it.x1, it.x2];
      return Math.max(...ys) <= 14 || Math.min(...ys) >= 86 || Math.max(...xs) <= 10 || Math.min(...xs) >= 90;
    }
    const area = (it.w * it.h) / 100;
    const nearEdge = it.y + it.h <= 14 || it.y >= 86 || it.x + it.w <= 10 || it.x >= 90;
    return area <= 8 && nearEdge;
  }

  // Ergänzungsfarben (eher sanft, damit sie zu den Vorlagenfarben passen)
  const DARK_SET = ['#74c0fc', '#63e6be', '#faa2c1', '#ffd43b', '#ffa94d', '#8ce99a'];
  const LIGHT_SET = ['#3b5bdb', '#1098ad', '#e64980', '#f08c00', '#2f9e44', '#7048e8'];
  // Ergänzungsfarben der ersten Version – beim Neuberechnen wieder herausnehmen
  const OLD_FILL = new Set(['#ffd43b', '#74c0fc', '#8ce99a', '#faa2c1', '#b197fc', '#ffa94d', '#3b5bdb', '#f08c00', '#2f9e44', '#e64980', '#7048e8', '#1098ad']);
  const DESIGN_V = 3;
  /** Farbton (0–360), Sättigung und Helligkeit (0–1) */
  function hsl(rgb) {
    const [r, g, b] = rgb, mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2, dd = mx - mn;
    if (!dd) return [0, 0, l];
    const s = dd / (1 - Math.abs(2 * l - 1));
    let hh = mx === r ? ((g - b) / dd) % 6 : mx === g ? (b - r) / dd + 2 : (r - g) / dd + 4;
    hh *= 60; if (hh < 0) hh += 360;
    return [hh, s, l];
  }

  /**
   * Tatsächliche Hintergrundhelligkeit bestimmen (auch bei Bildern) und Farben mit genug Kontrast wählen.
   * Ergebnis: d.dark, d.palette (Text, gedämpfter Text, Flächen, Diagrammfarben), d.v = 2
   */
  async function analyzeDesign(d) {
    if (!d) return d;
    let rgb = null;
    const back = (d.items || []).find(isBackdrop);
    if (back) rgb = await sampleImage(back.src);
    if (!rgb && d.bg && d.bg.image) rgb = await sampleImage(d.bg.image);
    if (!rgb && d.bg && d.bg.gradient) {
      const cols = d.bg.gradient.stops.map(s => hexRgb(s[1])).filter(Boolean);
      if (cols.length) rgb = [0, 1, 2].map(i => cols.reduce((a, c) => a + c[i], 0) / cols.length);
    }
    if (!rgb && d.bg && d.bg.color) rgb = hexRgb(d.bg.color);
    if (!rgb) rgb = [1, 1, 1];
    const dark = contrast(rgb, [1, 1, 1]) > contrast(rgb, [0, 0, 0]);
    const p = d.palette;
    const pick = (c, min) => { const v = hexRgb(c); return v && contrast(v, rgb) >= min ? c : null; };
    p.text = pick(p.text, 4.5) || (dark ? '#ffffff' : '#1c2030');
    if (d.title) d.title.color = pick(d.title.color, 3) || p.text;
    if (d.body) d.body.color = pick(d.body.color, 4.5) || p.text;
    p.bg = toHex(rgb);
    p.muted = dark ? 'rgba(255,255,255,0.72)' : 'rgba(0,0,0,0.6)';
    p.panel = dark ? 'rgba(255,255,255,0.13)' : 'rgba(0,0,0,0.055)';
    // Diagrammfarben: Akzentfarben der Vorlage mit genug Kontrast (keine Grautöne, keine fast gleichen Farben),
    // ergänzt um sanfte Standardfarben
    if (!d.orig) d.orig = (d.v === 2 ? p.colors.filter(c => !OLD_FILL.has(String(c).toLowerCase())) : p.colors).slice(0, 8);
    const usable = [], seen = [];
    const distinct = v => { const [hh, , l] = hsl(v); return seen.every(([h2, , l2]) => Math.min(Math.abs(hh - h2), 360 - Math.abs(hh - h2)) >= 18 || Math.abs(l - l2) >= 0.17); };
    const take = (c, minC) => {
      const v = hexRgb(c);
      if (!v || usable.length >= 6 || usable.includes(c) || contrast(v, rgb) < minC || hsl(v)[1] < 0.15 || !distinct(v)) return;
      usable.push(c); seen.push(hsl(v));
    };
    for (const c of d.orig) take(c, 2.4);
    for (const c of dark ? DARK_SET : LIGHT_SET) take(c, 1.5);
    p.colors = usable.length ? usable : (dark ? DARK_SET : LIGHT_SET).slice();
    // Akzent (Timer, Zahlen): Farbton der Vorlage behalten, bei zu wenig Kontrast aufhellen bzw. abdunkeln
    const strengthen = (c, min) => {
      let v = hexRgb(c);
      if (!v) return null;
      const to = dark ? 1 : 0;
      for (let k = 0; k < 12 && contrast(v, rgb) < min; k++) v = v.map(x => x + (to - x) * 0.15);
      return contrast(v, rgb) >= min ? toHex(v) : null;
    };
    p.accent = strengthen(p.accent, 3) || usable[0];
    d.dark = dark;
    d.v = DESIGN_V;
    return d;
  }

  return { render, sanitizeHtml, sanitizeSlideData, sanitizeItem, sanitizeDesign, analyzeDesign, DESIGN_V, isDecoration, isBackdrop, fontCss, Editor, chartSvg };
})();
