/*
 * PowerPoint (.pptx) → formatgetreue, bearbeitbare Folien (Folientyp "canvas").
 *
 * Ausgewertet werden: Foliengröße, Master/Layout/Design (Farbschema, Schriften, Textstile),
 * Platzhalter-Vererbung, Hintergründe, Formen (inkl. Freiformen), Gruppen, Linien, Bilder
 * (mit Zuschnitt), Tabellen, Diagramme (Säulen/Balken/Linie/Fläche/Kreis/Ring), SmartArt
 * (über die gespeicherte Zeichnung), Aufzählungen/Nummerierung, Notizen.
 *
 * Positionen werden in % der Folienbreite/-höhe gespeichert, Schrift- und Linienstärken in
 * "cqw" (1 % der Folienbreite) – so skaliert alles mit jeder Bildschirmgröße.
 */
'use strict';

const PptxImport = (() => {
  // ---------------------------------------------------------------- XML-Helfer
  const parseXml = text => new DOMParser().parseFromString(text, 'application/xml');
  const kids = (el, name) => (el ? Array.from(el.children).filter(c => !name || c.localName === name) : []);
  const kid = (el, name) => (el ? Array.from(el.children).find(c => c.localName === name) || null : null);
  const path = (el, ...names) => { for (const n of names) { el = kid(el, n); if (!el) return null; } return el; };
  const desc = (el, name) => (el ? el.getElementsByTagNameNS('*', name)[0] || null : null);
  const descAll = (el, name) => (el ? Array.from(el.getElementsByTagNameNS('*', name)) : []);
  const at = (el, name) => {
    if (!el) return null;
    if (el.hasAttribute(name)) return el.getAttribute(name);
    for (const a of el.attributes) if (a.localName === name) return a.value;
    return null;
  };
  /** r:id (Verweis-Attribut im Relationships-Namensraum) */
  const rid = el => { if (!el) return null; for (const a of el.attributes) if (a.localName === 'id' && /relationships/.test(a.namespaceURI || '')) return a.value; return null; };
  const num = (v, d) => { const n = parseFloat(v); return Number.isFinite(n) ? n : d; };
  const isOn = v => v === '1' || v === 'true' || v === 'on';
  const r2 = n => Math.round(n * 1000) / 1000;

  // ---------------------------------------------------------------- Farben
  const PRESET = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', darkGray: 'A9A9A9', lightGray: 'D3D3D3', orange: 'FFA500', navy: '000080', darkBlue: '00008B', darkRed: '8B0000', darkGreen: '006400', purple: '800080', silver: 'C0C0C0', maroon: '800000', teal: '008080', olive: '808000', cyan: '00FFFF', magenta: 'FF00FF', ltGray: 'C0C0C0', dkGray: '808080' };
  const CLR_TAGS = ['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'scrgbClr', 'hslClr'];

  function hexToRgb(h) { const n = parseInt(h, 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255].map(v => v / 255); }
  function rgbToHsl([r, g, b]) {
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2;
    if (mx === mn) return [0, 0, l];
    const d = mx - mn, s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    const h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return [h / 6, s, l];
  }
  function hslToRgb([h, s, l]) {
    if (!s) return [l, l, l];
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
    const f = t => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
    return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
  }
  const clamp01 = v => Math.min(1, Math.max(0, v));
  const toLin = v => (v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4));
  const toSrgb = v => clamp01(v <= 0.0031308 ? v * 12.92 : 1.055 * Math.pow(v, 1 / 2.4) - 0.055);

  /** Farbe aus einem Element, das ein Farb-Kind enthält (solidFill, fgClr, …) oder selbst eins ist */
  function color(el, ctx, phClr) {
    if (!el) return null;
    const c = CLR_TAGS.includes(el.localName) ? el : kids(el).find(k => CLR_TAGS.includes(k.localName));
    if (!c) return null;
    let rgb, alpha = 1;
    switch (c.localName) {
      case 'srgbClr': rgb = hexToRgb(at(c, 'val') || '000000'); break;
      case 'sysClr': rgb = hexToRgb(at(c, 'lastClr') || (at(c, 'val') === 'window' ? 'FFFFFF' : '000000')); break;
      case 'prstClr': rgb = hexToRgb(PRESET[at(c, 'val')] || '000000'); break;
      case 'scrgbClr': rgb = ['r', 'g', 'b'].map(k => clamp01(num(at(c, k), 0) / 100000)); break;
      case 'hslClr': rgb = hslToRgb([num(at(c, 'hue'), 0) / 21600000, num(at(c, 'sat'), 0) / 100000, num(at(c, 'lum'), 0) / 100000]); break;
      case 'schemeClr': {
        const v = at(c, 'val');
        if (v === 'phClr') { if (!phClr) return null; rgb = phClr.rgb.slice(); alpha = phClr.a; }
        else rgb = hexToRgb(ctx.scheme(v));
        break;
      }
    }
    for (const m of kids(c)) {
      const val = num(at(m, 'val'), 0) / 100000;
      switch (m.localName) {
        case 'lumMod': case 'lumOff': {
          const hsl = rgbToHsl(rgb);
          hsl[2] = m.localName === 'lumMod' ? hsl[2] * val : hsl[2] + val;
          hsl[2] = clamp01(hsl[2]); rgb = hslToRgb(hsl); break;
        }
        case 'satMod': { const hsl = rgbToHsl(rgb); hsl[1] = clamp01(hsl[1] * val); rgb = hslToRgb(hsl); break; }
        // Aufhellen/Abdunkeln wie PowerPoint im linearen Farbraum
        case 'tint': rgb = rgb.map(v => toSrgb(toLin(v) * val + (1 - val))); break;
        case 'shade': rgb = rgb.map(v => toSrgb(toLin(v) * val)); break;
        case 'alpha': alpha = val; break;
        case 'alphaMod': alpha *= val; break;
        case 'inv': rgb = rgb.map(v => 1 - v); break;
        case 'gray': { const g = rgb[0] * 0.3 + rgb[1] * 0.59 + rgb[2] * 0.11; rgb = [g, g, g]; break; }
      }
    }
    return { rgb: rgb.map(clamp01), a: clamp01(alpha) };
  }
  function css(c) {
    if (!c) return null;
    const [r, g, b] = c.rgb.map(v => Math.round(v * 255));
    return c.a >= 0.999 ? '#' + [r, g, b].map(v => v.toString(16).padStart(2, '0')).join('') : `rgba(${r},${g},${b},${r2(c.a)})`;
  }

  // ---------------------------------------------------------------- Paket
  class Pkg {
    constructor(zip) { this.zip = zip; this.xmlCache = new Map(); this.relCache = new Map(); this.imgCache = new Map(); this.stats = { unsupportedImages: 0, charts: 0, other: 0 }; }
    async xml(p) {
      if (!this.xmlCache.has(p)) {
        const t = await this.zip.text(p);
        this.xmlCache.set(p, t ? parseXml(t) : null);
      }
      return this.xmlCache.get(p);
    }
    async rels(p) {
      if (!this.relCache.has(p)) this.relCache.set(p, await readRels(this.zip, p));
      return this.relCache.get(p);
    }
    async rel(part, id) { return id ? (await this.rels(part)).get(id) || null : null; }
    /** Bild aus dem Paket in den Browser-Speicher übernehmen */
    async image(part, rid) {
      const r = await this.rel(part, rid);
      if (!r) return null;
      if (this.imgCache.has(r.target)) return this.imgCache.get(r.target);
      const ext = r.target.split('.').pop().toLowerCase();
      const type = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' }[ext];
      let ref = null;
      if (type && type !== 'image/svg+xml') {
        const data = await this.zip.read(r.target).catch(() => null);
        if (data) ref = await Store.putImage(data, type);
      } else this.stats.unsupportedImages++;
      this.imgCache.set(r.target, ref);
      return ref;
    }
  }

  // ---------------------------------------------------------------- Design (Theme)
  function parseTheme(doc) {
    const t = { colors: {}, major: 'Calibri Light', minor: 'Calibri', fill: [], line: [], bg: [], effect: [] };
    if (!doc) return t;
    const cs = desc(doc, 'clrScheme');
    for (const c of kids(cs)) {
      const s = kid(c, 'srgbClr'), y = kid(c, 'sysClr');
      t.colors[c.localName] = s ? at(s, 'val') : y ? (at(y, 'lastClr') || '000000') : '000000';
    }
    const fs = desc(doc, 'fontScheme');
    if (fs) {
      const mj = path(fs, 'majorFont', 'latin'), mn = path(fs, 'minorFont', 'latin');
      if (mj && at(mj, 'typeface')) t.major = at(mj, 'typeface');
      if (mn && at(mn, 'typeface')) t.minor = at(mn, 'typeface');
    }
    const fmt = desc(doc, 'fmtScheme');
    if (fmt) {
      t.fill = kids(kid(fmt, 'fillStyleLst'));
      t.line = kids(kid(fmt, 'lnStyleLst'));
      t.bg = kids(kid(fmt, 'bgFillStyleLst'));
      t.effect = kids(kid(fmt, 'effectStyleLst'));
    }
    return t;
  }

  const DEFAULT_MAP = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2', accent1: 'accent1', accent2: 'accent2', accent3: 'accent3', accent4: 'accent4', accent5: 'accent5', accent6: 'accent6', hlink: 'hlink', folHlink: 'folHlink' };
  function clrMapOf(el) {
    if (!el) return null;
    const m = {};
    for (const a of el.attributes) m[a.localName] = a.value;
    return m;
  }

  function makeCtx(theme, clrMap, cx) {
    const map = Object.assign({}, DEFAULT_MAP, clrMap || {});
    return {
      theme, cx,
      scheme(v) { const k = map[v] || v; return theme.colors[k] || theme.colors[v] || '000000'; },
      font(face) {
        if (!face) return null;
        if (face === '+mj-lt' || face === '+mj-ea' || face === '+mj-cs') return theme.major;
        if (face === '+mn-lt' || face === '+mn-ea' || face === '+mn-cs') return theme.minor;
        return face;
      },
      cqw(emu) { return r2((emu / cx) * 100); },          // Länge (EMU) → cqw
      pt(hundredths) { return r2((hundredths * 12700) / cx); }, // Schriftgröße (1/100 pt) → cqw
    };
  }

  // ---------------------------------------------------------------- Füllung & Linie
  /** Verlauf → { color } bei nur einer Farbe, sonst { gradient: { ang, stops: [[pos, farbe]], radial } } */
  function gradientOf(g, ctx, phClr) {
    const stops = kids(kid(g, 'gsLst'), 'gs').map(s => [r2(num(at(s, 'pos'), 0) / 1000), css(color(s, ctx, phClr))]).filter(s => s[1]).sort((a, b) => a[0] - b[0]).slice(0, 10);
    if (!stops.length) return null;
    if (stops.length === 1) return { color: stops[0][1] };
    const lin = kid(g, 'lin');
    return { gradient: { ang: lin ? r2(num(at(lin, 'ang'), 0) / 60000) : 90, stops, radial: kid(g, 'path') ? 1 : 0 } };
  }

  /** Liefert { color, gradient, image } oder null (keine Füllung) bzw. undefined (nicht angegeben) */
  async function fillOf(container, ctx, pkg, part, phClr) {
    if (!container) return undefined;
    if (kid(container, 'noFill')) return null;
    const sf = kid(container, 'solidFill');
    if (sf) return { color: css(color(sf, ctx, phClr)) };
    const gf = kid(container, 'gradFill');
    if (gf) return gradientOf(gf, ctx, phClr);
    const pf = kid(container, 'pattFill');
    if (pf) return { color: css(color(kid(pf, 'fgClr'), ctx, phClr)) };
    const bf = kid(container, 'blipFill');
    if (bf) { const ref = await pkg.image(part, at(kid(bf, 'blip'), 'embed')); return ref ? { image: ref } : null; }
    return undefined;
  }

  async function styleFill(styleRef, ctx, pkg, part, list) {
    if (!styleRef) return undefined;
    const idx = num(at(styleRef, 'idx'), 0);
    if (!idx) return null;
    const ph = color(styleRef, ctx);
    const tpl = idx >= 1000 ? ctx.theme.bg[idx - 1001] : list[idx - 1];
    if (tpl) {
      // Vorlage auswerten (phClr = Farbe der Referenz)
      if (tpl.localName === 'solidFill') return { color: css(color(tpl, ctx, ph)) };
      if (tpl.localName === 'gradFill') return gradientOf(tpl, ctx, ph) || (ph ? { color: css(ph) } : null);
      if (tpl.localName === 'noFill') return null;
    }
    return ph ? { color: css(ph) } : null;
  }

  function lineOf(spPr, styleLn, ctx) {
    const ln = kid(spPr, 'ln');
    if (ln && kid(ln, 'noFill')) return null;
    let col = ln && kid(ln, 'solidFill') ? css(color(kid(ln, 'solidFill'), ctx)) : null;
    if (!col && ln && kid(ln, 'gradFill')) col = css(color(kid(kid(kid(ln, 'gradFill'), 'gsLst'), 'gs'), ctx));
    let w = ln ? num(at(ln, 'w'), NaN) : NaN;
    if (styleLn && num(at(styleLn, 'idx'), 0) > 0) {
      const tpl = ctx.theme.line[num(at(styleLn, 'idx'), 1) - 1];
      if (!col) {
        const ph = color(styleLn, ctx);
        col = tpl && kid(tpl, 'solidFill') ? css(color(kid(tpl, 'solidFill'), ctx, ph)) : css(ph);
      }
      if (!Number.isFinite(w)) w = tpl ? num(at(tpl, 'w'), 9525) : 9525;
    }
    if (!col) return null;
    if (!Number.isFinite(w)) w = 9525;
    const dash = ln && kid(ln, 'prstDash') ? at(kid(ln, 'prstDash'), 'val') : 'solid';
    const out = { color: col, width: Math.max(0.05, ctx.cqw(w)) };
    if (dash && dash !== 'solid') out.dash = /dot/i.test(dash) && !/dash/i.test(dash) ? 'dot' : 'dash';
    const tail = ln && kid(ln, 'tailEnd'), head = ln && kid(ln, 'headEnd');
    if (tail && at(tail, 'type') && at(tail, 'type') !== 'none') out.tail = 1;
    if (head && at(head, 'type') && at(head, 'type') !== 'none') out.head = 1;
    return out;
  }

  function shadowOf(spPr, ctx, effectRef) {
    let sh = path(spPr, 'effectLst', 'outerShdw');
    let ph = null;
    if (!sh && spPr && kid(spPr, 'effectLst')) return null; // ausdrücklich keine Effekte
    if (!sh && effectRef && num(at(effectRef, 'idx'), 0) > 0) {
      const tpl = ctx.theme.effect[num(at(effectRef, 'idx'), 0) - 1];
      sh = tpl ? desc(tpl, 'outerShdw') : null;
      ph = color(effectRef, ctx);
    }
    if (!sh) return null;
    const c = css(color(sh, ctx, ph)) || 'rgba(0,0,0,0.35)';
    const dist = num(at(sh, 'dist'), 0), dir = num(at(sh, 'dir'), 0) / 60000 * Math.PI / 180, blur = num(at(sh, 'blurRad'), 0);
    return `drop-shadow(${ctx.cqw(dist * Math.cos(dir))}cqw ${ctx.cqw(dist * Math.sin(dir))}cqw ${ctx.cqw(blur / 2)}cqw ${c})`;
  }

  // ---------------------------------------------------------------- Text
  const WINGDINGS = { 'Ø': '➢', '§': '▪', 'ü': '✓', 'q': '❑', 'v': '❖', 'n': '■', 'l': '●', 'Ÿ': '•', 'ð': '➔', 'à': '➔', 'è': '➜', 'Ü': '✓', 'o': '□', 'p': '◆', 'u': '◆', '': '•' };
  const SYMBOL = { '·': '•', 'Þ': '⇒', 'o': '○', '-': '–' };

  function parseRPr(el, ctx, phClr) {
    if (!el) return {};
    const r = {};
    const sz = at(el, 'sz'); if (sz) r.sz = num(sz, 1800);
    const b = at(el, 'b'); if (b != null) r.b = isOn(b);
    const i = at(el, 'i'); if (i != null) r.i = isOn(i);
    const u = at(el, 'u'); if (u != null) r.u = u !== 'none';
    const s = at(el, 'strike'); if (s != null) r.s = s !== 'noStrike';
    const cap = at(el, 'cap'); if (cap) r.cap = cap;
    const spc = at(el, 'spc'); if (spc) r.spc = num(spc, 0);
    const bl = at(el, 'baseline'); if (bl) r.baseline = num(bl, 0);
    const sf = kid(el, 'solidFill') || kid(el, 'gradFill');
    if (sf) { const c = sf.localName === 'solidFill' ? color(sf, ctx, phClr) : color(kid(kid(sf, 'gsLst'), 'gs'), ctx, phClr); if (c) r.color = css(c); }
    const hl = kid(el, 'highlight'); if (hl) { const c = color(hl, ctx); if (c) r.hl = css(c); }
    const lat = kid(el, 'latin'); if (lat && at(lat, 'typeface')) r.font = ctx.font(at(lat, 'typeface'));
    return r;
  }

  function parseLvl(el, ctx, phClr) {
    if (!el) return {};
    const o = {};
    for (const k of ['algn', 'marL', 'indent']) { const v = at(el, k); if (v != null) o[k] = k === 'algn' ? v : num(v, 0); }
    const ls = path(el, 'lnSpc', 'spcPct'), lp = path(el, 'lnSpc', 'spcPts');
    if (ls) o.lnPct = num(at(ls, 'val'), 100000) / 100000;
    if (lp) o.lnPts = num(at(lp, 'val'), 0);
    for (const k of ['spcBef', 'spcAft']) {
      const p = path(el, k, 'spcPts'), q = path(el, k, 'spcPct');
      if (p) o[k] = { pts: num(at(p, 'val'), 0) };
      else if (q) o[k] = { pct: num(at(q, 'val'), 0) / 100000 };
    }
    if (kid(el, 'buNone')) o.bu = { none: true };
    const bc = kid(el, 'buChar');
    if (bc) o.bu = { char: at(bc, 'char') || '•' };
    const ba = kid(el, 'buAutoNum');
    if (ba) o.bu = { auto: at(ba, 'type') || 'arabicPeriod', start: num(at(ba, 'startAt'), 1) };
    const bf = kid(el, 'buFont'); if (bf) o.buFont = at(bf, 'typeface');
    const bcl = kid(el, 'buClr'); if (bcl) { const c = color(bcl, ctx, phClr); if (c) o.buClr = css(c); }
    const bsz = kid(el, 'buSzPct'); if (bsz) o.buSz = num(at(bsz, 'val'), 100000) / 100000;
    const d = kid(el, 'defRPr'); if (d) o.rpr = parseRPr(d, ctx, phClr);
    return o;
  }
  function mergeLvl(a, b) {
    const o = Object.assign({}, a, b);
    o.rpr = Object.assign({}, a.rpr || {}, b.rpr || {});
    return o;
  }
  function lvlFrom(list, lvl, ctx, phClr) {
    if (!list) return {};
    return mergeLvl(parseLvl(kid(list, 'defPPr'), ctx, phClr), parseLvl(kid(list, 'lvl' + (lvl + 1) + 'pPr'), ctx, phClr));
  }

  function parseBodyPr(el) {
    if (!el) return {};
    const o = {};
    for (const k of ['lIns', 'tIns', 'rIns', 'bIns']) { const v = at(el, k); if (v != null) o[k] = num(v, 0); }
    for (const k of ['anchor', 'wrap', 'vert']) { const v = at(el, k); if (v != null) o[k] = v; }
    if (at(el, 'anchorCtr') != null) o.anchorCtr = isOn(at(el, 'anchorCtr'));
    const na = kid(el, 'normAutofit');
    if (na) { o.fontScale = num(at(na, 'fontScale'), 100000) / 100000; o.lnRed = num(at(na, 'lnSpcReduction'), 0) / 100000; }
    if (kid(el, 'spAutoFit')) o.spAuto = true;
    return o;
  }

  const ROMAN = n => { const m = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]; let s = ''; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s; };
  const ALPHA = n => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); } return s; };
  function autoNum(type, n) {
    let core;
    if (/^alphaLc/.test(type)) core = ALPHA(n); else if (/^alphaUc/.test(type)) core = ALPHA(n).toUpperCase();
    else if (/^romanLc/.test(type)) core = ROMAN(n); else if (/^romanUc/.test(type)) core = ROMAN(n).toUpperCase();
    else core = String(n);
    if (/ParenBoth$/.test(type)) return `(${core})`;
    if (/ParenR$/.test(type)) return core + ')';
    if (/Plain$/.test(type)) return core;
    if (/Minus$/.test(type)) return '- ' + core + ' -';
    return core + '.';
  }

  function fontStack(f) {
    if (!f) return null;
    const clean = f.replace(/["';{}<>\\]/g, '').trim();
    return clean ? `'${clean}'` : null; // einfache Anführungszeichen: steht im style="…"-Attribut
  }

  function runStyle(r, ctx, scale) {
    const st = [];
    if (r.sz) st.push(`font-size:${r2(ctx.pt(r.sz) * scale)}cqw`);
    if (r.b) st.push('font-weight:700'); else if (r.b === false) st.push('font-weight:400');
    if (r.i) st.push('font-style:italic');
    const deco = [r.u && 'underline', r.s && 'line-through'].filter(Boolean);
    if (deco.length) st.push('text-decoration:' + deco.join(' '));
    if (r.color) st.push('color:' + r.color);
    if (r.font) { const fs = fontStack(r.font); if (fs) st.push('font-family:' + fs); }
    if (r.cap === 'all') st.push('text-transform:uppercase');
    if (r.cap === 'small') st.push('font-variant:small-caps');
    if (r.spc) st.push(`letter-spacing:${r2(ctx.pt(r.spc) * scale)}cqw`);
    if (r.hl) st.push('background-color:' + r.hl);
    return st.join(';');
  }

  /**
   * Textkörper → HTML.
   * inh: { lists: [lstStyle-Elemente, niedrige → hohe Priorität], bodies: [bodyPr…], fontColor, slideNo }
   */
  function textBody(txBody, ctx, inh) {
    if (!txBody) return null;
    const body = Object.assign({}, ...inh.bodies.map(parseBodyPr), parseBodyPr(kid(txBody, 'bodyPr')));
    const scale = body.fontScale || 1;
    const ownList = kid(txBody, 'lstStyle');
    const lists = inh.lists.concat(ownList ? [ownList] : []);
    const out = [];
    let hasText = false;
    const counters = {};
    let prevAuto = null;
    const paras = kids(txBody, 'p');
    paras.forEach((p, pi) => {
      const pPr = kid(p, 'pPr');
      const lvl = Math.min(8, num(at(pPr, 'lvl'), 0));
      let L = {};
      for (const list of lists) {
        if (list === ownList && inh.fontColor) L = mergeLvl(L, { rpr: { color: inh.fontColor } });
        L = mergeLvl(L, lvlFrom(list, lvl, ctx, inh.phClr));
      }
      if (!ownList && inh.fontColor) L = mergeLvl(L, { rpr: { color: inh.fontColor } });
      L = mergeLvl(L, parseLvl(pPr, ctx, inh.phClr));
      const base = L.rpr || {};
      const runs = [];
      let plain = '';
      for (const r of kids(p)) {
        if (r.localName === 'r' || r.localName === 'fld') {
          let t = (kid(r, 't') || {}).textContent || '';
          if (r.localName === 'fld' && /slidenum/i.test(at(r, 'type') || '') && inh.slideNo) t = String(inh.slideNo);
          if (!t) continue;
          const rp = Object.assign({}, base, parseRPr(kid(r, 'rPr'), ctx, inh.phClr));
          if (rp.baseline) {
            runs.push(`<span style="${runStyle(Object.assign({}, rp, { sz: (rp.sz || 1800) * 0.65 }), ctx, scale)};vertical-align:${rp.baseline > 0 ? 'super' : 'sub'}">${esc(t)}</span>`);
          } else runs.push(`<span style="${runStyle(rp, ctx, scale)}">${esc(t)}</span>`);
          plain += t;
        } else if (r.localName === 'br') runs.push('<br>');
      }
      if (plain.trim()) hasText = true;
      const endR = Object.assign({}, base, parseRPr(kid(p, 'endParaRPr'), ctx, inh.phClr));
      const sizeCqw = r2(ctx.pt((runs.length ? base.sz : endR.sz) || base.sz || 1800) * scale);
      const pst = [`font-size:${sizeCqw}cqw`];
      const algn = L.algn || 'l';
      pst.push('text-align:' + ({ ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[algn] || 'left'));
      const marL = L.marL || 0, ind = L.indent || 0;
      if (marL) pst.push(`padding-left:${ctx.cqw(marL)}cqw`);
      if (ind) pst.push(`text-indent:${ctx.cqw(ind)}cqw`);
      let lh = 1.2;
      if (L.lnPct) lh = 1.2 * L.lnPct;
      if (body.lnRed) lh = Math.max(0.6, lh * (1 - body.lnRed));
      if (L.lnPts) pst.push(`line-height:${r2(ctx.pt(L.lnPts) * scale)}cqw`); else pst.push(`line-height:${r2(lh)}`);
      if (pi > 0 && L.spcBef) pst.push('margin-top:' + (L.spcBef.pts != null ? `${r2(ctx.pt(L.spcBef.pts) * scale)}cqw` : `${r2(L.spcBef.pct * lh)}em`));
      if (L.spcAft && pi < paras.length - 1) pst.push('margin-bottom:' + (L.spcAft.pts != null ? `${r2(ctx.pt(L.spcAft.pts) * scale)}cqw` : `${r2(L.spcAft.pct * lh)}em`));
      const fam = base.font && fontStack(base.font);
      if (fam) pst.push('font-family:' + fam);
      if (base.color) pst.push('color:' + base.color);
      let bu = '';
      if (L.bu && !L.bu.none && plain.trim()) {
        if (L.bu.char) {
          let ch = L.bu.char;
          if (/wingdings/i.test(L.buFont || '')) ch = WINGDINGS[ch] || '•';
          else if (/symbol/i.test(L.buFont || '')) ch = SYMBOL[ch] || '•';
          bu = ch;
          prevAuto = null;
        } else if (L.bu.auto) {
          const key = lvl + ':' + L.bu.auto;
          counters[key] = prevAuto === key ? counters[key] + 1 : L.bu.start;
          prevAuto = key;
          bu = autoNum(L.bu.auto, counters[key]);
        }
      } else prevAuto = null;
      let attrs = '';
      if (bu) {
        attrs += ` data-bu="${esc(bu)}"`;
        if (L.buClr) pst.push('--bu-c:' + L.buClr);
        if (L.buSz && L.buSz !== 1) pst.push('--bu-s:' + r2(L.buSz));
        pst.push('--bu-w:' + (ind < 0 ? ctx.cqw(-ind) + 'cqw' : '1em'));
      }
      out.push(`<p${attrs} style="${pst.join(';')}">${runs.join('') || '<br>'}</p>`);
    });
    const ins = k => ctx.cqw(body[k] != null ? body[k] : (k === 'lIns' || k === 'rIns' ? 91440 : 45720));
    return {
      html: out.join(''), hasText,
      anchor: body.anchor || 't', pad: [ins('lIns'), ins('tIns'), ins('rIns'), ins('bIns')],
      nowrap: body.wrap === 'none', vert: body.vert && body.vert !== 'horz' ? body.vert : null,
    };
  }

  // ---------------------------------------------------------------- Formen
  function xfrmOf(el) {
    const x = el ? (kid(el, 'xfrm') || null) : null;
    if (!x) return null;
    const off = kid(x, 'off'), ext = kid(x, 'ext');
    if (!off || !ext) return null;
    return {
      x: num(at(off, 'x'), 0), y: num(at(off, 'y'), 0), w: num(at(ext, 'cx'), 0), h: num(at(ext, 'cy'), 0),
      rot: num(at(x, 'rot'), 0) / 60000, flipH: isOn(at(x, 'flipH')), flipV: isOn(at(x, 'flipV')),
      chOff: kid(x, 'chOff'), chExt: kid(x, 'chExt'),
    };
  }

  function placeholderOf(sp) {
    const nv = kid(sp, 'nvSpPr') || kid(sp, 'nvPicPr') || kid(sp, 'nvGraphicFramePr') || kid(sp, 'nvCxnSpPr');
    const ph = nv ? path(nv, 'nvPr', 'ph') : null;
    if (!ph) return null;
    return { type: at(ph, 'type') || 'obj', idx: at(ph, 'idx') };
  }
  const isTitle = t => t === 'title' || t === 'ctrTitle';

  /** Platzhalter auf Layout/Master suchen */
  function findPh(tree, ph, byTypeOnly) {
    if (!tree) return null;
    const all = descAll(tree, 'sp').map(sp => ({ sp, ph: placeholderOf(sp) })).filter(x => x.ph);
    if (!byTypeOnly && ph.idx != null) {
      const m = all.find(x => x.ph.idx === ph.idx);
      if (m) return m.sp;
    }
    const same = all.find(x => x.ph.type === ph.type) ||
      (isTitle(ph.type) ? all.find(x => isTitle(x.ph.type)) : null) ||
      (['obj', 'body', 'subTitle'].includes(ph.type) ? all.find(x => x.ph.type === 'body') : null);
    return same ? same.sp : null;
  }

  // Normierte Freiform-Pfade (custGeom) → SVG-Pfad in 0..100
  function customPath(spPr) {
    const lst = path(spPr, 'custGeom', 'pathLst');
    if (!lst) return null;
    let d = '';
    for (const p of kids(lst, 'path')) {
      const w = num(at(p, 'w'), 0) || 1, h = num(at(p, 'h'), 0) || 1;
      const X = v => r2(num(v, 0) / w * 100), Y = v => r2(num(v, 0) / h * 100);
      let cx = 0, cy = 0;
      for (const c of kids(p)) {
        const pts = kids(c, 'pt');
        if (c.localName === 'moveTo' && pts[0]) { cx = num(at(pts[0], 'x'), 0); cy = num(at(pts[0], 'y'), 0); d += `M${X(cx)} ${Y(cy)}`; }
        else if (c.localName === 'lnTo' && pts[0]) { cx = num(at(pts[0], 'x'), 0); cy = num(at(pts[0], 'y'), 0); d += `L${X(cx)} ${Y(cy)}`; }
        else if (c.localName === 'cubicBezTo' && pts.length === 3) { d += 'C' + pts.map(q => `${X(at(q, 'x'))} ${Y(at(q, 'y'))}`).join(' '); cx = num(at(pts[2], 'x'), 0); cy = num(at(pts[2], 'y'), 0); }
        else if (c.localName === 'quadBezTo' && pts.length === 2) { d += 'Q' + pts.map(q => `${X(at(q, 'x'))} ${Y(at(q, 'y'))}`).join(' '); cx = num(at(pts[1], 'x'), 0); cy = num(at(pts[1], 'y'), 0); }
        else if (c.localName === 'arcTo') {
          const wR = num(at(c, 'wR'), 0), hR = num(at(c, 'hR'), 0), st = num(at(c, 'stAng'), 0) / 60000 * Math.PI / 180, sw = num(at(c, 'swAng'), 0) / 60000 * Math.PI / 180;
          const ccx = cx - wR * Math.cos(st), ccy = cy - hR * Math.sin(st);
          const ex = ccx + wR * Math.cos(st + sw), ey = ccy + hR * Math.sin(st + sw);
          d += `A${r2(wR / w * 100)} ${r2(hR / h * 100)} 0 ${Math.abs(sw) > Math.PI ? 1 : 0} ${sw > 0 ? 1 : 0} ${X(ex)} ${Y(ey)}`;
          cx = ex; cy = ey;
        } else if (c.localName === 'close') d += 'Z';
      }
    }
    return d || null;
  }

  // ---------------------------------------------------------------- Diagramme
  async function chartItem(pkg, part, rid, ctx) {
    const r = await pkg.rel(part, rid);
    if (!r) return null;
    const doc = await pkg.xml(r.target);
    if (!doc) return null;
    const plot = desc(doc, 'plotArea');
    if (!plot) return null;
    const kinds = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'ofPieChart'];
    const ch = kids(plot).find(k => kinds.includes(k.localName));
    if (!ch) return null;
    let type = ch.localName.replace('3D', '').replace('Chart', '');
    if (type === 'bar') type = at(kid(ch, 'barDir'), 'val') === 'bar' ? 'bar' : 'col';
    if (type === 'ofPie') type = 'pie';
    const grouping = at(kid(ch, 'grouping'), 'val') || 'clustered';
    const strPts = cache => kids(cache, 'pt').sort((a, b) => num(at(a, 'idx'), 0) - num(at(b, 'idx'), 0)).map(p => (kid(p, 'v') || {}).textContent || '');
    const cacheOf = el => el && (desc(el, 'strCache') || desc(el, 'numCache'));
    let categories = [];
    const series = [];
    const sers = kids(ch, 'ser');
    sers.forEach((s, i) => {
      const cat = cacheOf(kid(s, 'cat'));
      if (cat && !categories.length) categories = strPts(cat);
      const vals = desc(kid(s, 'val'), 'numCache');
      const values = vals ? strPts(vals).map(v => num(v, 0)) : [];
      const name = (desc(kid(s, 'tx'), 'v') || {}).textContent || `Reihe ${i + 1}`;
      const spPr = kid(s, 'spPr');
      const col = spPr && kid(spPr, 'solidFill') ? css(color(kid(spPr, 'solidFill'), ctx)) : (type === 'line' && spPr && path(spPr, 'ln', 'solidFill') ? css(color(path(spPr, 'ln', 'solidFill'), ctx)) : null);
      const pointColors = kids(s, 'dPt').map(dp => ({ idx: num(at(kid(dp, 'idx'), 'val'), 0), c: kid(kid(dp, 'spPr'), 'solidFill') ? css(color(kid(kid(dp, 'spPr'), 'solidFill'), ctx)) : null })).filter(x => x.c);
      series.push({ name, values, color: col || css({ rgb: hexToRgb(ctx.scheme('accent' + ((i % 6) + 1))), a: 1 }), points: pointColors.length ? pointColors : undefined });
    });
    if (!series.length) return null;
    const titleEl = desc(doc, 'title');
    const autoDel = at(desc(doc, 'autoTitleDeleted'), 'val');
    let title = titleEl ? descAll(titleEl, 't').map(t => t.textContent).join('') : '';
    if (!title && !isOn(autoDel) && series.length === 1 && (titleEl || desc(doc, 'autoTitleDeleted'))) title = series[0].name;
    const legend = desc(doc, 'legend');
    const lpos = legend ? (at(desc(legend, 'legendPos'), 'val') || 'r') : null;
    const showVal = descAll(ch, 'showVal').some(e => isOn(at(e, 'val')));
    const showPct = descAll(ch, 'showPercent').some(e => isOn(at(e, 'val')));
    const txSz = desc(desc(doc, 'txPr'), 'defRPr');
    return {
      fs: ctx.pt(num(at(txSz, 'sz'), 1200)),
      palette: [1, 2, 3, 4, 5, 6].map(n => css({ rgb: hexToRgb(ctx.scheme('accent' + n)), a: 1 })),
      type, stacked: grouping === 'stacked' ? 1 : grouping === 'percentStacked' ? 2 : 0,
      title: title.slice(0, 200), categories: categories.slice(0, 100).map(c => c.slice(0, 80)),
      series: series.slice(0, 20).map(s => ({ name: s.name.slice(0, 80), color: s.color, values: s.values.slice(0, 100), points: s.points })),
      legend: lpos, labels: showVal ? 'val' : showPct ? 'pct' : null,
      font: ctx.theme.minor, text: css({ rgb: hexToRgb(ctx.scheme('tx1')), a: 1 }),
    };
  }

  // ---------------------------------------------------------------- Tabellen
  const BUILTIN_TABLE = { '5C22544A-7EE6-4342-B048-85BDC9FD1C3A': 'accent1', '21E4AEA4-8DFA-4A89-87EB-49C32662AFE8': 'accent2', 'F5AB1C69-6EDB-4FF4-983F-18BD219EF322': 'accent3', '00A15C55-8517-42AA-B614-E9B94910E393': 'accent4', '7DF18680-E054-41AD-8BC1-D1AEF772440D': 'accent5', '93296810-A885-4BE3-A3E7-6D5BEEA58F35': 'accent6', '073A0DAA-6AF3-43AB-8588-CEC1D06C72B9': 'dk1' };

  async function tableItem(tbl, ctx, pkg, part, inhText, frameW, frameH) {
    const tblPr = kid(tbl, 'tblPr');
    const styleId = ((tblPr && (kid(tblPr, 'tableStyleId') || {}).textContent) || '').replace(/[{}]/g, '').toUpperCase();
    const firstRow = isOn(at(tblPr, 'firstRow')), bandRow = isOn(at(tblPr, 'bandRow')), firstCol = isOn(at(tblPr, 'firstCol')), lastRow = isOn(at(tblPr, 'lastRow'));
    // Tabellenformat: aus tableStyles.xml oder eingebautes "Mittel 2"
    let style = null;
    const ts = await pkg.xml('ppt/tableStyles.xml');
    if (ts && styleId) {
      const def = descAll(ts, 'tblStyle').find(s => (at(s, 'styleId') || '').replace(/[{}]/g, '').toUpperCase() === styleId);
      if (def) {
        const part_ = n => { const e = kid(def, n); if (!e) return null; const f = path(e, 'tcStyle', 'fill'); const tx = kid(e, 'tcTxStyle'); return { fill: f ? css(color(kid(f, 'solidFill'), ctx)) : null, b: tx && at(tx, 'b') === 'on', color: tx ? css(color(tx, ctx)) : null }; };
        style = { whole: part_('wholeTbl'), band: part_('band1H'), first: part_('firstRow'), last: part_('lastRow'), firstCol: part_('firstCol') };
      }
    }
    if (!style && (BUILTIN_TABLE[styleId] || styleId === '' || styleId)) {
      const acc = BUILTIN_TABLE[styleId] || 'accent1';
      const base = hexToRgb(ctx.scheme(acc));
      const mix = (t) => css({ rgb: base.map(v => toSrgb(toLin(v) * t + (1 - t))), a: 1 });
      style = { whole: { fill: mix(0.2) }, band: { fill: mix(0.4) }, first: { fill: css({ rgb: base, a: 1 }), b: true, color: '#ffffff' }, last: { b: true }, firstCol: { b: true } };
    }
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map(c => num(at(c, 'w'), 0));
    const totalW = cols.reduce((a, b) => a + b, 0) || frameW;
    const rows = kids(tbl, 'tr');
    const totalH = rows.reduce((a, r) => a + num(at(r, 'h'), 0), 0) || frameH;
    let html = '<table><colgroup>' + cols.map(w => `<col style="width:${r2(w / totalW * 100)}%">`).join('') + '</colgroup><tbody>';
    for (let ri = 0; ri < rows.length; ri++) {
      const tr = rows[ri];
      html += `<tr style="height:${r2(num(at(tr, 'h'), 0) / totalH * 100)}%">`;
      const cells = kids(tr, 'tc');
      for (let ci = 0; ci < cells.length; ci++) {
        const tc = cells[ci];
        if (isOn(at(tc, 'hMerge')) || isOn(at(tc, 'vMerge'))) continue;
        const tcPr = kid(tc, 'tcPr');
        const isFirst = firstRow && ri === 0, isLast = lastRow && ri === rows.length - 1, isFirstCol = firstCol && ci === 0;
        const banded = bandRow && !isFirst && ((ri - (firstRow ? 1 : 0)) % 2 === 0);
        const sty = Object.assign({}, style && style.whole, banded && style && style.band, isFirstCol && style && style.firstCol, isLast && style && style.last, isFirst && style && style.first);
        const fill = await fillOf(tcPr, ctx, pkg, part);
        const bg = fill === undefined ? sty.fill : fill && fill.color;
        const txt = textBody(kid(tc, 'txBody'), ctx, Object.assign({}, inhText, { fontColor: sty.color || inhText.fontColor }));
        let inner = txt ? txt.html : '';
        if (sty.b) inner = inner.replace(/<span style="/g, '<span style="font-weight:700;');
        const st = [];
        if (bg) st.push('background-color:' + bg);
        const mar = k => ctx.cqw(num(at(tcPr, k), k === 'marL' || k === 'marR' ? 91440 : 45720));
        st.push(`padding:${mar('marT')}cqw ${mar('marR')}cqw ${mar('marB')}cqw ${mar('marL')}cqw`);
        const anchor = at(tcPr, 'anchor');
        st.push('vertical-align:' + (anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top'));
        for (const [k, side] of [['lnL', 'left'], ['lnR', 'right'], ['lnT', 'top'], ['lnB', 'bottom']]) {
          const ln = kid(tcPr, k);
          if (!ln) continue;
          if (kid(ln, 'noFill')) { st.push(`border-${side}:none`); continue; }
          const c = kid(ln, 'solidFill') ? css(color(kid(ln, 'solidFill'), ctx)) : null;
          if (c) st.push(`border-${side}:${Math.max(0.05, ctx.cqw(num(at(ln, 'w'), 12700)))}cqw solid ${c}`);
        }
        const span = num(at(tc, 'gridSpan'), 1), rspan = num(at(tc, 'rowSpan'), 1);
        html += `<td${span > 1 ? ` colspan="${span}"` : ''}${rspan > 1 ? ` rowspan="${rspan}"` : ''} style="${st.join(';')}">${inner}</td>`;
      }
      html += '</tr>';
    }
    html += '</tbody></table>';
    return html;
  }

  // ---------------------------------------------------------------- Baum durchlaufen
  /**
   * level: 'master' | 'layout' | 'slide'
   * env: { ctx, pkg, part, level, layoutTree, masterTree, txStyles, defaultText, slideNo, items, xf }
   */
  async function walk(tree, env) {
    for (const el of kids(tree)) {
      try {
        switch (el.localName) {
          case 'sp': case 'cxnSp': await doShape(el, env); break;
          case 'pic': await doPic(el, env); break;
          case 'grpSp': await doGroup(el, env); break;
          case 'graphicFrame': await doFrame(el, env); break;
          case 'AlternateContent': {
            const fb = kid(el, 'Fallback') || kid(el, 'Choice');
            if (fb) await walk(fb, env);
            break;
          }
        }
      } catch (e) { console.warn('Element übersprungen:', e); env.pkg.stats.other++; }
    }
  }

  function place(env, xf) {
    // xf in EMU (Gruppen-Transformation angewandt) → % der Folie
    const p = env.xf(xf);
    const W = env.slideW, H = env.slideH;
    return { x: r2(p.x / W * 100), y: r2(p.y / H * 100), w: r2(p.w / W * 100), h: r2(p.h / H * 100), rot: r2(xf.rot || 0), flipH: xf.flipH ? 1 : 0, flipV: xf.flipV ? 1 : 0 };
  }

  async function doGroup(g, env) {
    const xf = xfrmOf(kid(g, 'grpSpPr'));
    if (!xf) return walk(g, env);
    const chOff = { x: num(at(xf.chOff, 'x'), 0), y: num(at(xf.chOff, 'y'), 0) };
    const chExt = { w: num(at(xf.chExt, 'cx'), xf.w) || 1, h: num(at(xf.chExt, 'cy'), xf.h) || 1 };
    const sx = xf.w / chExt.w, sy = xf.h / chExt.h;
    const parent = env.xf;
    const sub = Object.assign({}, env, {
      xf: c => parent({ x: xf.x + (c.x - chOff.x) * sx, y: xf.y + (c.y - chOff.y) * sy, w: c.w * sx, h: c.h * sy }),
    });
    await walk(g, sub);
  }

  async function doShape(sp, env) {
    const { ctx, pkg, part } = env;
    const ph = placeholderOf(sp);
    // Auf Master/Layout werden Platzhalter nicht gezeichnet
    if (ph && env.level !== 'slide') return;
    let spPr = kid(sp, 'spPr');
    let xf = xfrmOf(spPr);
    const layoutPh = ph ? findPh(env.layoutTree, ph) : null;
    const masterPh = ph ? findPh(env.masterTree, ph, true) : null;
    if (!xf && ph) xf = xfrmOf(kid(layoutPh, 'spPr')) || xfrmOf(kid(masterPh, 'spPr'));
    if (!xf) return;
    const pos = place(env, xf);
    const style = kid(sp, 'style');
    const fontRef = style && kid(style, 'fontRef');
    const fontColor = fontRef ? css(color(fontRef, ctx)) : null;

    // Füllung
    let fill = await fillOf(spPr, ctx, pkg, part);
    if (fill === undefined && ph) {
      for (const [inheritSp, inheritPart] of [[layoutPh, env.layoutPart], [masterPh, env.masterPart]]) {
        if (fill !== undefined || !inheritSp) continue;
        fill = await fillOf(kid(inheritSp, 'spPr'), ctx, pkg, inheritPart);
      }
    }
    if (fill === undefined) fill = await styleFill(style && kid(style, 'fillRef'), ctx, pkg, part, ctx.theme.fill);
    let line = lineOf(spPr, style && kid(style, 'lnRef'), ctx);
    if (!line && ph && !kid(spPr, 'ln')) line = layoutPh ? lineOf(kid(layoutPh, 'spPr'), null, ctx) : null;

    // Geometrie
    const geom = kid(spPr, 'prstGeom');
    let shape = geom ? at(geom, 'prst') || 'rect' : 'rect';
    let d = null;
    if (kid(spPr, 'custGeom')) { d = customPath(spPr); shape = d ? 'path' : 'rect'; }
    const isLine = sp.localName === 'cxnSp' || /^(line|straightConnector1)$/.test(shape) || /Connector/.test(shape);

    // Text
    let text = null;
    const tx = kid(sp, 'txBody');
    if (tx) {
      const lists = [];
      const bodies = [];
      if (ph) {
        lists.push(isTitle(ph.type) ? env.txStyles.title : ['dt', 'ftr', 'sldNum', 'hdr'].includes(ph.type) ? env.txStyles.other : env.txStyles.body);
        if (masterPh) { lists.push(path(masterPh, 'txBody', 'lstStyle')); bodies.push(path(masterPh, 'txBody', 'bodyPr')); }
        if (layoutPh) { lists.push(path(layoutPh, 'txBody', 'lstStyle')); bodies.push(path(layoutPh, 'txBody', 'bodyPr')); }
      } else {
        lists.push(env.defaultText);
      }
      text = textBody(tx, ctx, { lists: lists.filter(Boolean), bodies: bodies.filter(Boolean), fontColor, slideNo: env.slideNo });
    }
    const hasText = text && text.hasText;
    const visibleFill = fill && (fill.color || fill.gradient || fill.image);
    if (!hasText && !visibleFill && !line) return;

    if (isLine) {
      if (!line) return;
      env.items.push(lineItem(pos, line, env.slideW / env.slideH));
      return;
    }
    const item = Object.assign({ kind: 'shape', shape }, pos);
    if (d) item.path = d;
    if (shape === 'roundRect') item.adj = num(at(desc(geom, 'gd'), 'fmla') ? at(desc(geom, 'gd'), 'fmla').replace(/\D+/g, '') : 16667, 16667) / 100000;
    if (fill) Object.assign(item, fill.color ? { fill: fill.color } : {}, fill.gradient ? { gradient: fill.gradient } : {}, fill.image ? { fillImage: fill.image } : {});
    if (line) item.stroke = line;
    const sh = shadowOf(spPr, ctx, style && kid(style, 'effectRef')); if (sh) item.shadow = sh;
    if (hasText) Object.assign(item, { html: text.html, anchor: text.anchor, pad: text.pad }, text.nowrap ? { nowrap: 1 } : {}, text.vert ? { vert: text.vert } : {});
    if (ph && isTitle(ph.type) && hasText && !env.meta.title) env.meta.title = (tx.textContent || '').replace(/\s+/g, ' ').trim();
    env.items.push(item);
  }

  /** Linie: Begrenzungsrahmen + Spiegelung + Drehung → zwei Endpunkte (in % der Folie) */
  function lineItem(pos, stroke, ar) {
    let x1 = pos.x, y1 = pos.y, x2 = pos.x + pos.w, y2 = pos.y + pos.h;
    if (pos.flipH) [x1, x2] = [x2, x1];
    if (pos.flipV) [y1, y2] = [y2, y1];
    if (pos.rot) {
      // in gleichmäßigen Einheiten drehen (y in Breiten-Prozent umrechnen)
      const cx = pos.x + pos.w / 2, cy = (pos.y + pos.h / 2) / ar, a = pos.rot * Math.PI / 180;
      const rot = (x, y) => { const dx = x - cx, dy = y / ar - cy; return [r2(cx + dx * Math.cos(a) - dy * Math.sin(a)), r2((cy + dx * Math.sin(a) + dy * Math.cos(a)) * ar)]; };
      [x1, y1] = rot(x1, y1); [x2, y2] = rot(x2, y2);
    }
    return { kind: 'line', x1, y1, x2, y2, stroke };
  }

  async function doPic(pic, env) {
    const { ctx, pkg, part } = env;
    const spPr = kid(pic, 'spPr');
    let xf = xfrmOf(spPr);
    const ph = placeholderOf(pic);
    if (!xf && ph) xf = xfrmOf(kid(findPh(env.layoutTree, ph), 'spPr'));
    if (!xf) return;
    const bf = kid(pic, 'blipFill');
    const ref = await pkg.image(part, at(kid(bf, 'blip'), 'embed'));
    if (!ref) { env.missing.push(Object.assign({ kind: 'missing', label: 'Bild (Format nicht unterstützt)' }, place(env, xf))); return; }
    const item = Object.assign({ kind: 'image', src: ref }, place(env, xf));
    const sr = kid(bf, 'srcRect');
    if (sr) {
      const c = ['l', 't', 'r', 'b'].map(k => r2(num(at(sr, k), 0) / 100000));
      if (c.some(v => v)) item.crop = c;
    }
    const geom = kid(spPr, 'prstGeom');
    if (geom && at(geom, 'prst') && at(geom, 'prst') !== 'rect') item.shape = at(geom, 'prst');
    const ln = lineOf(spPr, null, ctx); if (ln) item.stroke = ln;
    const sh = shadowOf(spPr, ctx); if (sh) item.shadow = sh;
    env.items.push(item);
  }

  async function doFrame(fr, env) {
    const { ctx, pkg, part } = env;
    let xf = xfrmOf(fr);
    const ph = placeholderOf(fr);
    if (!xf && ph) xf = xfrmOf(kid(findPh(env.layoutTree, ph), 'spPr'));
    if (!xf) return;
    const gd = path(fr, 'graphic', 'graphicData');
    if (!gd) return;
    const uri = at(gd, 'uri') || '';
    const pos = place(env, xf);
    if (/table/.test(uri) && kid(gd, 'tbl')) {
      const html = await tableItem(kid(gd, 'tbl'), ctx, pkg, part, { lists: [env.defaultText].filter(Boolean), bodies: [], fontColor: null, slideNo: env.slideNo }, xf.w, xf.h);
      env.items.push(Object.assign({ kind: 'table', html }, pos));
    } else if (/chart/.test(uri)) {
      const c = kid(gd, 'chart');
      const chart = c ? await chartItem(pkg, part, rid(c), ctx) : null;
      if (chart) env.items.push(Object.assign({ kind: 'chart', chart }, pos));
      else { pkg.stats.charts++; env.missing.push(Object.assign({ kind: 'missing', label: 'Diagramm' }, pos)); }
    } else if (/diagram/.test(uri)) {
      // SmartArt: die von PowerPoint gespeicherte Zeichnung verwenden
      const drawing = await diagramDrawing(pkg, part, gd);
      if (drawing) {
        const base = env.xf;
        const sub = Object.assign({}, env, { part: drawing.part, xf: c => base({ x: xf.x + c.x, y: xf.y + c.y, w: c.w, h: c.h }) });
        await walk(drawing.tree, sub);
      } else { pkg.stats.other++; env.missing.push(Object.assign({ kind: 'missing', label: 'SmartArt' }, pos)); }
    } else {
      // OLE-Objekte o. ä.: Vorschaubild, falls vorhanden
      const blip = desc(fr, 'blip');
      const ref = blip ? await pkg.image(part, at(blip, 'embed')) : null;
      if (ref) env.items.push(Object.assign({ kind: 'image', src: ref }, pos));
      else { pkg.stats.other++; env.missing.push(Object.assign({ kind: 'missing', label: 'Objekt' }, pos)); }
    }
  }

  async function diagramDrawing(pkg, part, gd) {
    const rels = await pkg.rels(part);
    const relIds = desc(gd, 'relIds');
    let target = null;
    if (relIds) {
      const dm = rels.get(at(relIds, 'dm'));
      if (dm) {
        const data = await pkg.xml(dm.target);
        const ext = data && desc(data, 'dataModelExt');
        const rid = ext && at(ext, 'relId');
        if (rid && rels.get(rid)) target = rels.get(rid).target;
      }
    }
    if (!target) {
      const list = [...rels.values()].filter(r => /diagramDrawing$/.test(r.type));
      if (list.length === 1) target = list[0].target;
    }
    if (!target) return null;
    const doc = await pkg.xml(target);
    const tree = doc && desc(doc, 'spTree');
    return tree ? { tree, part: target } : null;
  }

  // ---------------------------------------------------------------- Hintergrund
  async function backgroundOf(doc, ctx, pkg, part) {
    const bg = desc(doc, 'bg');
    if (!bg) return undefined;
    const pr = kid(bg, 'bgPr');
    if (pr) {
      const f = await fillOf(pr, ctx, pkg, part);
      return f === undefined ? undefined : (f || {});
    }
    const ref = kid(bg, 'bgRef');
    if (ref) { const f = await styleFill(ref, ctx, pkg, part, ctx.theme.fill); return f || {}; }
    return undefined;
  }

  // ---------------------------------------------------------------- Design der Vorlage
  const lum = rgb => { const l = rgb.map(toLin); return 0.2126 * l[0] + 0.7152 * l[1] + 0.0722 * l[2]; };
  const contrast = (a, b) => { const x = lum(a), y = lum(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); };
  const parseCss = c => (c && /^#[0-9a-f]{6}$/i.test(c) ? hexToRgb(c.slice(1)) : null);
  const mixRgb = (a, b, t) => a.map((v, i) => v * (1 - t) + b[i] * t);

  /**
   * Design für Abstimmungs-, Text- und Einladungsfolien: Hintergrund und Grafiken von Master/Layout
   * ("Titel und Inhalt"), Titel- und Inhaltsbereich, Textformat, Farbpalette, Schriften.
   */
  async function extractDesign(pkg, masterPart, master, fallbackLayout, W, H, defaultText) {
    const mrels = await pkg.rels(masterPart);
    let layoutPart = null;
    for (const r of mrels.values()) {
      if (!/\/slideLayout$/.test(r.type)) continue;
      const d = await pkg.xml(r.target);
      if (d && at(d.documentElement, 'type') === 'obj') { layoutPart = r.target; break; }
    }
    layoutPart = layoutPart || fallbackLayout;
    const ldoc = layoutPart ? await pkg.xml(layoutPart) : null;
    const ctx = makeCtx(master.theme, master.clrMap, W);
    const env = {
      ctx, pkg, slideW: W, slideH: H, slideNo: 0, items: [], missing: [], meta: { title: '' },
      layoutTree: ldoc && desc(ldoc, 'spTree'), masterTree: master.doc && desc(master.doc, 'spTree'),
      layoutPart, masterPart, txStyles: master.txStyles, defaultText, xf: c => c,
    };
    let bg = ldoc ? await backgroundOf(ldoc, ctx, pkg, layoutPart) : undefined;
    if (bg === undefined && master.doc) bg = await backgroundOf(master.doc, ctx, pkg, masterPart);
    if (master.doc && (!ldoc || at(ldoc.documentElement, 'showMasterSp') !== '0')) await walk(desc(master.doc, 'spTree'), Object.assign({}, env, { level: 'master', part: masterPart }));
    if (ldoc) await walk(desc(ldoc, 'spTree'), Object.assign({}, env, { level: 'layout', part: layoutPart }));

    const area = (ph, fallback) => {
      const l = findPh(env.layoutTree, ph), m = findPh(env.masterTree, ph, true);
      const xf = xfrmOf(kid(l, 'spPr')) || xfrmOf(kid(m, 'spPr'));
      const r = xf ? { x: r2(xf.x / W * 100), y: r2(xf.y / H * 100), w: r2(xf.w / W * 100), h: r2(xf.h / H * 100) } : fallback;
      return { r, l, m };
    };
    const T = area({ type: 'title' }, { x: 5, y: 4, w: 90, h: 15 });
    const B = area({ type: 'body', idx: '1' }, { x: 5, y: 24, w: 90, h: 68 });
    const styleOf = (base, a) => {
      let L = lvlFrom(base, 0, ctx);
      for (const sp of [a.m, a.l]) if (sp) L = mergeLvl(L, lvlFrom(path(sp, 'txBody', 'lstStyle'), 0, ctx));
      const body = Object.assign({}, ...[a.m, a.l].filter(Boolean).map(sp => parseBodyPr(path(sp, 'txBody', 'bodyPr'))));
      return { L, body };
    };
    const ts = styleOf(master.txStyles.title, T), bs = styleOf(master.txStyles.body, B);
    const tx1 = css({ rgb: hexToRgb(ctx.scheme('tx1')), a: 1 });

    // Farbpalette: Hintergrund, Text, Akzentfarben mit ausreichendem Kontrast
    const bgCss = bg && bg.color ? bg.color : bg && bg.gradient ? bg.gradient.stops[0][1] : css({ rgb: hexToRgb(ctx.scheme('bg1')), a: 1 });
    const bgRgb = parseCss(bgCss) || [1, 1, 1];
    const textCss = (bs.L.rpr && bs.L.rpr.color) || tx1;
    const textRgb = parseCss(textCss) || (lum(bgRgb) > 0.4 ? [0.1, 0.1, 0.12] : [1, 1, 1]);
    const accents = [1, 2, 3, 4, 5, 6].map(n => hexToRgb(ctx.scheme('accent' + n)));
    const usable = accents.filter(a => contrast(a, bgRgb) >= 1.6);
    const colors = (usable.length >= 2 ? usable : accents).map(a => css({ rgb: a, a: 1 }));
    const accent = (accents.find(a => contrast(a, bgRgb) >= 2.5) && css({ rgb: accents.find(a => contrast(a, bgRgb) >= 2.5), a: 1 })) || css({ rgb: textRgb, a: 1 });
    const tr = ts.L.rpr || {};
    return {
      id: Math.random().toString(36).slice(2, 10),
      aspect: r2(W / H),
      bg: bg && (bg.color || bg.gradient || bg.image) ? bg : { color: bgCss },
      items: env.items,
      title: Object.assign({}, T.r, {
        font: tr.font || master.theme.major, size: ctx.pt(tr.sz || 4400), color: tr.color || tx1, bold: !!tr.b, italic: !!tr.i,
        align: { ctr: 'center', r: 'right' }[ts.L.algn] || 'left', anchor: ts.body.anchor || 'ctr', caps: tr.cap === 'all',
      }),
      body: Object.assign({}, B.r, { font: (bs.L.rpr && bs.L.rpr.font) || master.theme.minor, color: textCss }),
      palette: {
        bg: bgCss, text: css({ rgb: textRgb, a: 1 }), muted: css({ rgb: mixRgb(textRgb, bgRgb, 0.42), a: 1 }),
        panel: css({ rgb: mixRgb(bgRgb, textRgb, 0.07), a: 1 }), accent, colors,
        font: (bs.L.rpr && bs.L.rpr.font) || master.theme.minor, headFont: tr.font || master.theme.major,
      },
    };
  }

  // ---------------------------------------------------------------- Einstieg
  async function importDeck(zip, progress) {
    const pkg = new Pkg(zip);
    const presFile = 'ppt/presentation.xml';
    const pres = await pkg.xml(presFile);
    if (!pres) throw new Error('Die Datei ist beschädigt oder keine .pptx-Datei.');
    const sz = desc(pres, 'sldSz');
    const W = num(at(sz, 'cx'), 12192000), H = num(at(sz, 'cy'), 6858000);
    const defaultText = desc(pres, 'defaultTextStyle');
    const presRels = await pkg.rels(presFile);
    const slideRefs = descAll(desc(pres, 'sldIdLst'), 'sldId').map(s => presRels.get(rid(s))).filter(Boolean);
    const slides = [];
    const masters = new Map();
    let firstMaster = null;

    for (let i = 0; i < slideRefs.length; i++) {
      if (progress) await progress(`Folie ${i + 1} von ${slideRefs.length} wird übernommen …`, (i + 1) / slideRefs.length);
      const slidePart = slideRefs[i].target;
      const sdoc = await pkg.xml(slidePart);
      if (!sdoc) continue;
      const root = sdoc.documentElement;
      if (at(root, 'show') === '0') continue;
      const srels = await pkg.rels(slidePart);
      const layoutRel = [...srels.values()].find(r => /\/slideLayout$/.test(r.type));
      const layoutPart = layoutRel ? layoutRel.target : null;
      const ldoc = layoutPart ? await pkg.xml(layoutPart) : null;
      const lrels = layoutPart ? await pkg.rels(layoutPart) : new Map();
      const masterRel = [...lrels.values()].find(r => /\/slideMaster$/.test(r.type));
      const masterPart = masterRel ? masterRel.target : null;
      if (masterPart && !masters.has(masterPart)) {
        const mdoc = await pkg.xml(masterPart);
        const mrels = await pkg.rels(masterPart);
        const themeRel = [...mrels.values()].find(r => /\/theme$/.test(r.type));
        const theme = parseTheme(themeRel ? await pkg.xml(themeRel.target) : null);
        const tx = mdoc && desc(mdoc, 'txStyles');
        masters.set(masterPart, { doc: mdoc, theme, clrMap: clrMapOf(mdoc && desc(mdoc, 'clrMap')), txStyles: { title: kid(tx, 'titleStyle'), body: kid(tx, 'bodyStyle'), other: kid(tx, 'otherStyle') } });
      }
      const master = masters.get(masterPart) || { doc: null, theme: parseTheme(null), clrMap: null, txStyles: {} };
      if (!firstMaster && masterPart) firstMaster = { part: masterPart, layout: layoutPart };
      const ovr = desc(sdoc, 'overrideClrMapping') || (ldoc && desc(ldoc, 'overrideClrMapping'));
      const ctx = makeCtx(master.theme, ovr ? clrMapOf(ovr) : master.clrMap, W);

      const env = {
        ctx, pkg, slideW: W, slideH: H, slideNo: i + 1, items: [], missing: [], meta: { title: '' },
        layoutTree: ldoc && desc(ldoc, 'spTree'), masterTree: master.doc && desc(master.doc, 'spTree'),
        layoutPart, masterPart, txStyles: master.txStyles, defaultText,
        xf: c => c,
      };

      // Hintergrund: Folie → Layout → Master
      let bg = await backgroundOf(sdoc, ctx, pkg, slidePart);
      if (bg === undefined && ldoc) bg = await backgroundOf(ldoc, ctx, pkg, layoutPart);
      if (bg === undefined && master.doc) bg = await backgroundOf(master.doc, ctx, pkg, masterPart);

      // Master- und Layout-Grafiken (Logos, Balken …), sofern nicht ausgeblendet
      const showMaster = at(root, 'showMasterSp') !== '0';
      if (showMaster && master.doc && (!ldoc || at(ldoc.documentElement, 'showMasterSp') !== '0')) {
        await walk(desc(master.doc, 'spTree'), Object.assign({}, env, { level: 'master', part: masterPart }));
      }
      if (showMaster && ldoc) await walk(desc(ldoc, 'spTree'), Object.assign({}, env, { level: 'layout', part: layoutPart }));
      const slideEnv = Object.assign(env, { level: 'slide', part: slidePart });
      await walk(desc(sdoc, 'spTree'), slideEnv);

      // Notizen
      let notes = '';
      const notesRel = [...srels.values()].find(r => /\/notesSlide$/.test(r.type));
      if (notesRel) {
        const ndoc = await pkg.xml(notesRel.target);
        if (ndoc) {
          notes = descAll(ndoc, 'sp').filter(sp => { const p = placeholderOf(sp); return p && p.type === 'body'; })
            .map(sp => kids(kid(sp, 'txBody'), 'p').map(p => p.textContent).join('\n')).join('\n').trim();
        }
      }
      const slide = {
        type: 'canvas', title: env.meta.title.slice(0, 300), notes: notes.slice(0, 4000),
        aspect: r2(W / H), items: env.items.concat(env.missing),
      };
      if (bg && (bg.color || bg.gradient || bg.image)) slide.bg = Object.assign({}, bg.color ? { color: bg.color } : {}, bg.gradient ? { gradient: bg.gradient } : {}, bg.image ? { image: bg.image } : {});
      else slide.bg = { color: '#ffffff' };
      slides.push(slide);
    }

    let title = '';
    const core = await pkg.xml('docProps/core.xml');
    if (core) { const t = desc(core, 'title'); if (t) title = t.textContent.trim(); }
    const warnings = [];
    const st = pkg.stats;
    if (st.charts) warnings.push(`${st.charts} Diagramm(e) konnten nicht übernommen werden.`);
    if (st.other) warnings.push(`${st.other} Objekt(e) (z. B. SmartArt, eingebettete Objekte) konnten nicht übernommen werden.`);
    if (st.unsupportedImages) warnings.push(`${st.unsupportedImages} Bild(er) im Format EMF/WMF/SVG konnten nicht übernommen werden.`);
    if (warnings.length) warnings.push('Nicht übernommene Stellen sind im Editor gestrichelt markiert und erscheinen beim Präsentieren nicht.');
    let design = null;
    try {
      if (firstMaster) design = await extractDesign(pkg, firstMaster.part, masters.get(firstMaster.part), firstMaster.layout, W, H, defaultText);
    } catch (e) { console.warn('Design nicht übernommen:', e); }
    return { method: 'pptx', slides, title, warnings, design };
  }

  return { importDeck };
})();
