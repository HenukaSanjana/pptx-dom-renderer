// A chart inside an Office file, drawn from the chart's own numbers. Pure:
// it takes the chart part's parsed XML (`ppt/charts/chart1.xml`, or a Word
// file's `word/charts/chart1.xml`) and a size, and gives back SVG markup — or
// null for a kind of chart it cannot draw, which the slide shows as the grey
// "can't be shown" box.
//
// Drawn: column and bar charts (clustered, stacked, 100% stacked), line and
// area charts (stacked too), pie, doughnut and pie-of-pie charts (one pie),
// scatter and bubble charts, radar charts, stock charts (their lines, high-low
// lines and up-down bars), and a plot area that mixes columns, lines and areas
// on one set of axes. A 3-D chart is drawn flat. With them: the title, the
// legend, axis titles, data labels (values, categories, series names,
// percentages), the file's own number formats, axis limits and steps, its
// placed plot area and legend, and its text sizes, faces and colours. Not
// drawn: secondary axes (their series share the main one), trend lines, error
// bars, surface charts, and the kinds added in 2016 (waterfall, treemap,
// sunburst, …) — those never reach here.
//
// Colours are the file's own, read through the theme the caller gives (a
// slide's), else Office's; a series without one takes the chart style's
// automatic colour as Office does: the six accents, or one accent in shades
// (darker for the first series, lighter for the last). Like a slide, a chart
// is the document's look, so none of it follows the host page's light or dark
// mode.

import { darker, hexOf, lighter, readColour } from './slides/slideColour.js';

const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

// Office's theme accents (2013 onwards), in order: a series or a slice with no
// colour of its own takes the next.
export const CHART_PALETTE = Object.freeze([
  '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47',
  '#264478', '#9E480E', '#636363', '#997300',
]);
const OFFICE_SCHEME = Object.freeze({
  dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6',
  accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47',
  hlink: '0563C1', folHlink: '954F72',
});
const FACE = "Calibri, Carlito, 'Segoe UI', Arial, sans-serif";
// Office's chart text when the file names no size: 10 pt, the title larger.
const BASE_PT = 10;
const GRID = '#868686';
const AXIS = '#868686';
const NONE = Object.freeze({ none: true });
// An upright value axis keeps about one text height between its numbers, and
// at most ten steps, as Office does.
const STEP_ROOM = 1.1;
// Where Office puts the parts of a chart that the file leaves to it, measured
// on PowerPoint's own drawing of some 160 charts of many sizes. In points:
const EDGE = 6; // the chart's edge to its title or legend
const PLOT_GAP = 10.8; // clear space on each side of the plot
const LABEL_EDGE = 6.7; // an axis's labels to the edge, the title or the legend
// In heights of the text itself:
const LINE = 1.15; // a line of it
const LABEL_GAP = 0.85; // the plot to the labels beside it
const LABEL_DROP = 0.56; // the plot to the labels under it
const TICK = 0.29; // a tick mark's length
// The share of a chart its categories' names may take.
const NAMES_SHARE = 0.43;

const CATEGORY_KINDS = new Set(['barChart', 'lineChart', 'areaChart', 'stockChart']);
const ROUND_KINDS = new Set(['pieChart', 'doughnutChart', 'ofPieChart']);
const XY_KINDS = new Set(['scatterChart', 'bubbleChart']);
const MARKERS = ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus', 'dot', 'dash'];

const kids = (el, name, ns = C) =>
  el ? [...el.childNodes].filter((n) => n.nodeType === 1 && n.localName === name && n.namespaceURI === ns) : [];
const kid = (el, name, ns = C) => kids(el, name, ns)[0] || null;
const valOf = (el, name, fallback = null) => kid(el, name)?.getAttribute('val') ?? fallback;
const numOf = (el, name, fallback = null) => {
  const raw = valOf(el, name);
  const n = raw === null ? NaN : Number(raw);
  return Number.isFinite(n) ? n : fallback;
};
const isOn = (el, name, fallback = false) => {
  const node = kid(el, name);
  if (!node) return fallback;
  const v = node.getAttribute('val');
  return v === null || v === '1' || v === 'true';
};
const deep = (el, name, ns = C) => (el ? [...el.getElementsByTagNameNS(ns, name)] : []);

const esc = (text) =>
  String(text ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const n2 = (value) => Math.round(value * 100) / 100;
const clamp = (v, lo, hi) => (v < lo ? lo : v > hi ? hi : v);

// ── Colours ──

const upper = (c) => `#${hexOf(c).toUpperCase()}`;
const paintOf = (c) => (c ? { hex: upper(c), a: c.a ?? 1 } : null);

// Lighter (t > 0) or darker (t < 0) by a share — how a chart style steps one
// colour through its series: Office's own tint and shade, worked in linear
// light (a 42% tint keeps 58% of the colour, the rest white).
function tintShade(c, t) {
  if (!t) return c;
  return t > 0 ? lighter(c, 1 - t) : darker(c, 1 + t);
}

function makeColours(opts) {
  const ctx = { scheme: { ...OFFICE_SCHEME, ...(opts.scheme || {}) }, map: opts.map || {} };
  const read = (holder) => readColour(holder, ctx);
  const cache = new Map();
  const named = (name) => {
    if (!cache.has(name)) cache.set(name, read(new DOMParser().parseFromString(`<a:schemeClr xmlns:a="${A}" val="${name}"/>`, 'application/xml').documentElement));
    return cache.get(name);
  };
  return { read, named };
}

// A shape's fill (`c:spPr`): a paint, NONE, or null when it names none. A
// gradient or pattern is drawn as its middle colour.
function fillOf(spPr, colours) {
  if (!spPr) return null;
  if (kid(spPr, 'noFill', A)) return NONE;
  const solid = kid(spPr, 'solidFill', A);
  if (solid) return paintOf(colours.read(solid));
  const grad = kid(spPr, 'gradFill', A);
  if (grad) {
    const stops = kids(kid(grad, 'gsLst', A), 'gs', A);
    return stops.length ? paintOf(colours.read(stops[Math.floor((stops.length - 1) / 2)])) : null;
  }
  const patt = kid(spPr, 'pattFill', A);
  if (patt) return paintOf(colours.read(kid(patt, 'fgClr', A)));
  return null;
}

// A shape's line: `{ paint, width (pt), dash }`, NONE, or null when it names none.
function lineOf(spPr, colours) {
  const ln = kid(spPr, 'ln', A);
  if (!ln) return null;
  if (kid(ln, 'noFill', A)) return NONE;
  const w = Number(ln.getAttribute('w'));
  const solid = kid(ln, 'solidFill', A);
  const grad = kid(ln, 'gradFill', A);
  const paint = solid ? paintOf(colours.read(solid))
    : grad ? paintOf(colours.read(kids(kid(grad, 'gsLst', A), 'gs', A)[0])) : null;
  const dash = kid(ln, 'prstDash', A)?.getAttribute('val') || 'solid';
  return { paint, width: Number.isFinite(w) && w >= 0 ? w / 12700 : null, dash };
}

const fillAttr = (paint, name = 'fill') => {
  if (!paint || paint.none) return `${name}="none"`;
  return `${name}="${paint.hex}"${paint.a < 1 ? ` ${name}-opacity="${n2(paint.a)}"` : ''}`;
};
const DASHES = { dash: [4, 3], sysDash: [3, 1], sysDot: [1, 1], dot: [1, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1] };
function strokeAttr(line, px, fallbackWidthPt = 0.75) {
  if (!line || line.none || !line.paint) return '';
  const w = Math.max(0.5, (line.width ?? fallbackWidthPt) * px);
  const dash = DASHES[line.dash];
  return ` ${fillAttr(line.paint, 'stroke')} stroke-width="${n2(w)}"${dash ? ` stroke-dasharray="${dash.map((d) => n2(d * w)).join(' ')}"` : ''}`;
}

// ── Text ──

// The look one text properties holder gives (`c:txPr`, `c:rich`): its first
// paragraph's own run defaults, then its first run's.
function runLook(holder, colours) {
  if (!holder) return {};
  const p = deep(holder, 'p', A)[0];
  const out = {};
  for (const rPr of [kid(kid(p, 'pPr', A), 'defRPr', A), kid(kid(p, 'r', A), 'rPr', A)]) {
    if (!rPr) continue;
    const sz = Number(rPr.getAttribute('sz'));
    if (Number.isFinite(sz) && sz > 0) out.size = sz / 100;
    if (rPr.hasAttribute('b')) out.bold = /^(1|true)$/.test(rPr.getAttribute('b'));
    if (rPr.hasAttribute('i')) out.italic = /^(1|true)$/.test(rPr.getAttribute('i'));
    const solid = kid(rPr, 'solidFill', A);
    if (solid) out.paint = paintOf(colours.read(solid)) || out.paint;
    const face = kid(rPr, 'latin', A)?.getAttribute('typeface');
    if (face) out.face = face;
  }
  return out;
}

const paragraphsOf = (el) => deep(el, 'p', A).map((p) => deep(p, 't', A).map((t) => t.textContent).join('')).filter((t) => t.trim());

// ── Numbers ──

function general(v) {
  if (v === 0) return '0';
  const abs = Math.abs(v);
  if (abs >= 1e11 || abs < 1e-9) return v.toExponential(4).replace(/\.?0+e/, 'E').replace('E+', 'E+');
  return String(Number(v.toPrecision(10)));
}

/** A number in an Office number format (the parts charts use). */
export function formatNumber(value, code = 'General') {
  if (!Number.isFinite(value)) return '';
  const sections = String(code || 'General').split(';');
  let v = value;
  let fmt = sections[0];
  if (v < 0 && sections.length > 1) {
    fmt = sections[1];
    v = Math.abs(v);
  } else if (v === 0 && sections.length > 2) fmt = sections[2];
  fmt = fmt.replace(/\[(?!\$)[^\]]*\]/g, ''); // colours and conditions
  fmt = fmt.replace(/\[\$([^\]-]*)(?:-[^\]]*)?\]/g, (_, sym) => `"${sym}"`);
  if (!fmt.trim() || /general/i.test(fmt)) {
    const lit = fmt.replace(/general/i, '\u0000');
    const text = general(v);
    return lit.includes('\u0000') ? unquote(lit).replace('\u0000', text) : text;
  }
  // The number's own part: from the first digit sign to the last.
  const plain = fmt.replace(/"[^"]*"|\\./g, (m) => '\u0001'.repeat(m.length));
  const first = plain.search(/[0#?]/);
  if (first < 0) return unquote(fmt);
  let last = first;
  for (let i = first; i < plain.length; i += 1) if (/[0#?.,]/.test(plain[i])) last = i; else if (plain[i] !== '\u0001' && !/[%E+-]/.test(plain[i])) break;
  const body = plain.slice(first, last + 1);
  const percent = (plain.match(/%/g) || []).length;
  if (percent) v *= 100 ** percent;
  const dot = body.indexOf('.');
  const decimals = dot < 0 ? 0 : (body.slice(dot + 1).match(/[0#?]/g) || []).length;
  const minDecimals = dot < 0 ? 0 : (body.slice(dot + 1).match(/0/g) || []).length;
  const grouping = /[0#?],[0#?]/.test(body);
  // Trailing commas divide by a thousand each.
  const scale = (body.replace(/\.[\s\S]*$/, '').match(/,+$/) || [''])[0].length;
  if (scale) v /= 1000 ** scale;
  let text = Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: minDecimals, maximumFractionDigits: decimals, useGrouping: grouping });
  if (v < 0 && !(value < 0 && sections.length > 1)) text = `-${text}`;
  return `${unquote(fmt.slice(0, first))}${text}${unquote(fmt.slice(last + 1))}`;
}
// A format's words around the number: quoted and escaped text kept, digit
// signs dropped, `_x` (room for x) a space, `*x` (fill) nothing.
const unquote = (part) => part.replace(/"([^"]*)"|\\(.)|_.|\*.|[#0?,]/g, (m, q, e) => (q !== undefined ? q : e !== undefined ? e : m[0] === '_' ? ' ' : ''));

// A cache's points (`c:pt idx` · `c:v`) in index order, as strings, and its format.
function cachePoints(el) {
  if (!el) return { pts: [], format: null };
  // A multi-level category axis: its first level is the one shown.
  const level = deep(el, 'lvl')[0];
  const source = level || el;
  const count = Number(deep(source, 'ptCount')[0]?.getAttribute('val'));
  const pts = deep(source, 'pt');
  const out = Number.isFinite(count) && count > 0 ? new Array(Math.min(count, 10000)).fill('') : [];
  pts.forEach((pt, i) => {
    const idx = Number(pt.getAttribute('idx'));
    const at = Number.isInteger(idx) && idx >= 0 && idx < 10000 ? idx : i;
    out[at] = kid(pt, 'v')?.textContent ?? '';
  });
  return { pts: out, format: deep(el, 'formatCode')[0]?.textContent || null };
}

// ── Reading the chart ──

// The data labels a level asks for (`c:dLbls` of a chart group, a series, or
// one point's `c:dLbl`), over what the level above asked.
function labelsAt(el, above, colours) {
  if (!el) return above;
  if (isOn(el, 'delete')) return { ...above, show: false };
  const out = { ...above };
  const flag = (name, key) => {
    if (kid(el, name)) out[key] = isOn(el, name);
  };
  flag('showVal', 'val');
  flag('showCatName', 'cat');
  flag('showSerName', 'ser');
  flag('showPercent', 'pct');
  out.show = Boolean(out.val || out.cat || out.ser || out.pct);
  const pos = valOf(el, 'dLblPos');
  if (pos) out.pos = pos;
  const fmt = kid(el, 'numFmt');
  if (fmt && fmt.getAttribute('sourceLinked') !== '1') out.format = fmt.getAttribute('formatCode');
  const sep = kid(el, 'separator')?.textContent;
  if (sep !== undefined && sep !== null) out.sep = sep;
  const txPr = kid(el, 'txPr');
  if (txPr) out.look = { ...(out.look || {}), ...runLook(txPr, colours) };
  return out;
}

function readSeries(group, offset, colours, groupLabels) {
  return kids(group, 'ser').map((ser, i) => {
    const spPr = kid(ser, 'spPr');
    const tx = kid(ser, 'tx');
    const name = cachePoints(tx).pts[0] || kid(tx, 'v')?.textContent || `Series ${offset + i + 1}`;
    const cat = cachePoints(kid(ser, 'cat') || kid(ser, 'xVal'));
    const val = cachePoints(kid(ser, 'val') || kid(ser, 'yVal'));
    const sizes = cachePoints(kid(ser, 'bubbleSize'));
    const labels = labelsAt(kid(ser, 'dLbls'), groupLabels, colours);
    const pointLabels = new Map(kids(kid(ser, 'dLbls'), 'dLbl').map((d) => [numOf(d, 'idx', -1), labelsAt(d, labels, colours)]));
    const points = new Map(kids(ser, 'dPt').map((dPt) => [numOf(dPt, 'idx', -1), {
      fill: fillOf(kid(dPt, 'spPr'), colours),
      line: lineOf(kid(dPt, 'spPr'), colours),
    }]));
    const marker = kid(ser, 'marker');
    return {
      index: offset + i,
      name,
      cats: cat.pts,
      vals: val.pts.map((v) => (v === '' ? null : Number(v))),
      sizes: sizes.pts.map((v) => (v === '' ? null : Number(v))),
      format: val.format,
      fill: fillOf(spPr, colours),
      line: lineOf(spPr, colours),
      points,
      labels,
      pointLabels,
      smooth: isOn(ser, 'smooth'),
      marker: marker ? {
        symbol: valOf(marker, 'symbol'),
        size: numOf(marker, 'size', null),
        fill: fillOf(kid(marker, 'spPr'), colours),
        line: lineOf(kid(marker, 'spPr'), colours),
      } : null,
      deleted: new Set(),
    };
  });
}

// The chart style's automatic colours (styles 1–48, eight colour sets): the
// six accents, one accent, or greys — stepped darker to lighter when the
// series outnumber the colours.
function autoColours(styleId, colours) {
  const set = ((Math.round(styleId || 2) - 1) % 8 + 8) % 8;
  const pattern = set === 0 ? [{ r: 128, g: 128, b: 128, a: 1 }]
    : set === 1 ? [1, 2, 3, 4, 5, 6].map((n) => colours.named(`accent${n}`))
      : [colours.named(`accent${set - 1}`)];
  return (index, max) => {
    const base = pattern[index % pattern.length] || { r: 68, g: 114, b: 196, a: 1 };
    const cycle = Math.floor(index / pattern.length);
    const cycles = Math.floor(Math.max(max, index) / pattern.length);
    const t = ((cycle + 1) / (cycles + 2)) * 1.4 - 0.7;
    return paintOf(tintShade(base, Math.abs(t) < 1e-9 ? 0 : t));
  };
}

function chartStyle(doc) {
  const own = deep(doc, 'style')[0];
  const n = Number(own?.getAttribute('val'));
  return Number.isFinite(n) && n > 0 ? (n > 100 ? n - 100 : n) : 2;
}

// A manual layout (`c:layout/c:manualLayout`) in edge mode → a box in the
// chart's px, and whether it is the inner (plot only) box; null when automatic.
function manualBox(el, W, H) {
  const m = kid(kid(el, 'layout'), 'manualLayout');
  if (!m) return null;
  const x = numOf(m, 'x');
  const y = numOf(m, 'y');
  if (x === null || y === null) return null;
  if (valOf(m, 'xMode', 'factor') !== 'edge' || valOf(m, 'yMode', 'factor') !== 'edge') return null;
  const w = numOf(m, 'w');
  const h = numOf(m, 'h');
  return {
    x: x * W, y: y * H, w: w === null ? null : w * W, h: h === null ? null : h * H,
    inner: valOf(m, 'layoutTarget', 'outer') === 'inner',
  };
}

/**
 * The chart in `chartDoc` (a parsed chart part) as SVG markup `width` ×
 * `height` px, or null when it is a kind this drawer does not draw.
 *
 * `opts`: `{ ptPx, scheme, map, face, measure }` — px per point (1 on a slide,
 * 96 / 72 on a Word page); the theme's colours `{ dk1: 'rrggbb', … }` and the
 * colour map (Office's when absent); `face(name)` → a CSS font list for a
 * typeface named in the chart ('' or `+mn-lt`: the theme's body face); and
 * `measure(text, { size, family, bold, italic })` → its width in px, or null.
 */
export function chartSvg(chartDoc, width, height, opts = {}) {
  const W = Math.round(Number(width));
  const H = Math.round(Number(height));
  if (!chartDoc || !(W > 20) || !(H > 20)) return null;
  const space = deep(chartDoc, 'chartSpace')[0] || chartDoc.documentElement;
  const chartEl = deep(chartDoc, 'chart')[0];
  const plotEl = kid(chartEl, 'plotArea');
  if (!plotEl) return null;
  const groups = [...plotEl.childNodes].filter((n) => n.nodeType === 1 && n.namespaceURI === C && /Chart$/.test(n.localName));
  if (!groups.length) return null;
  const kindOf = (g) => g.localName.replace('3D', '');
  const known = (g) => CATEGORY_KINDS.has(kindOf(g)) || ROUND_KINDS.has(kindOf(g)) || XY_KINDS.has(kindOf(g)) || kindOf(g) === 'radarChart';
  if (!groups.every(known)) return null;
  const round = groups.find((g) => ROUND_KINDS.has(kindOf(g)));
  const xy = groups.find((g) => XY_KINDS.has(kindOf(g)));
  const radar = groups.find((g) => kindOf(g) === 'radarChart');
  const category = groups.filter((g) => CATEGORY_KINDS.has(kindOf(g)));
  const main = round || xy || radar;
  if (main && groups.length > 1 && !(xy && groups.every((g) => XY_KINDS.has(kindOf(g))))) {
    // A pie or radar mixed with other kinds: the first group alone.
    groups.splice(0, groups.length, main);
  }

  const px = Number(opts.ptPx) > 0 ? Number(opts.ptPx) : 1;
  const colours = makeColours(opts);
  const faceOf = (name) => (opts.face ? opts.face(name || '') || FACE : name && !/^\+/.test(name) ? `'${name.replace(/'/g, '')}', ${FACE}` : FACE);
  const rootFace = faceOf('');
  const ink = paintOf(colours.named('tx1')) || { hex: '#000000', a: 1 };

  // The chart's own text look, then each part's.
  const base = {
    size: BASE_PT, bold: false, italic: false, paint: ink, face: '',
    ...runLook(kid(space, 'txPr'), colours),
  };
  const look = (over) => {
    const st = { ...base, ...over };
    const family = st.face ? faceOf(st.face) : rootFace;
    return { ...st, px: st.size * px, family };
  };
  const measure = (text, st) => {
    const got = opts.measure?.(String(text), { size: st.px, family: st.family, bold: st.bold, italic: st.italic });
    return Number.isFinite(got) ? got : String(text).length * st.px * (st.bold ? 0.56 : 0.52);
  };
  const text = (x, y, words, st, { anchor = 'start', rotate = 0, middle = true } = {}) => {
    const baseline = middle ? y + st.px * 0.35 : y;
    return `<text x="${n2(x)}" y="${n2(baseline)}" text-anchor="${anchor}" font-size="${n2(st.px)}"`
      + `${st.bold ? ' font-weight="700"' : ''}${st.italic ? ' font-style="italic"' : ''}`
      + `${st.family !== rootFace ? ` font-family="${esc(st.family)}"` : ''} ${fillAttr(st.paint)}`
      + `${rotate ? ` transform="rotate(${rotate} ${n2(x)} ${n2(y)})"` : ''}>${esc(words)}</text>`;
  };
  // Words broken onto lines no wider than `maxW`, at most `maxLines`.
  const wrap = (words, st, maxW, maxLines = 3) => {
    const parts = String(words ?? '').split(/\s+/).filter(Boolean);
    const lines = [];
    let line = '';
    for (const part of parts) {
      const next = line ? `${line} ${part}` : part;
      if (line && measure(next, st) > maxW) {
        lines.push(line);
        line = part;
      } else line = next;
    }
    if (line) lines.push(line);
    if (lines.length > maxLines) {
      lines.length = maxLines;
      lines[maxLines - 1] = `${lines[maxLines - 1]}…`;
    }
    return lines.map((l) => clipTo(l, st, maxW));
  };
  const clipTo = (words, st, maxW) => {
    let s = String(words ?? '');
    // (A hair over is rounding: a room worked out from the words' own width.)
    if (measure(s, st) <= maxW + 0.01 || s.length <= 1) return s;
    while (s.length > 1 && measure(`${s}…`, st) > maxW) s = s.slice(0, -1);
    return `${s}…`;
  };

  // ── The series ──
  const auto = autoColours(chartStyle(chartDoc), colours);
  let offset = 0;
  const layers = groups.map((group) => {
    const groupLabels = labelsAt(kid(group, 'dLbls'), { show: false }, colours);
    const series = readSeries(group, offset, colours, groupLabels);
    offset += series.length;
    return { group, kind: kindOf(group), series };
  });
  const allSeries = layers.flatMap((l) => l.series);
  if (!allSeries.length || !allSeries.some((s) => s.vals.some(Number.isFinite))) return null;
  const maxIndex = allSeries.length - 1;
  const lineKinds = new Set(['lineChart', 'scatterChart', 'radarChart', 'stockChart']);
  for (const layer of layers) {
    for (const s of layer.series) {
      const autoPaint = auto(s.index, maxIndex);
      s.lineLike = lineKinds.has(layer.kind) && !(layer.kind === 'radarChart' && valOf(layer.group, 'radarStyle') === 'filled');
      s.paint = (s.lineLike ? (s.line && !s.line.none && s.line.paint) : (s.fill && !s.fill.none && s.fill)) || autoPaint;
      s.autoPaint = autoPaint;
    }
  }
  const varies = (layer) => {
    const own = kid(layer.group, 'varyColors');
    const on = own ? isOn(layer.group, 'varyColors') : ROUND_KINDS.has(layer.kind);
    return on && layer.series.length === 1 && !lineKinds.has(layer.kind);
  };
  const pointPaint = (layer, s, i, count) => {
    const own = s.points.get(i)?.fill;
    if (own && !own.none) return own;
    if (own?.none) return NONE;
    if (varies(layer)) return auto(i, count - 1);
    return s.fill?.none ? NONE : s.paint;
  };

  let body = '';
  // The chart's own background and border, when the file gives them.
  const spaceFill = fillOf(kid(space, 'spPr'), colours);
  const spaceLine = lineOf(kid(space, 'spPr'), colours);
  if ((spaceFill && !spaceFill.none) || (spaceLine && !spaceLine.none)) {
    body += `<rect x="0.5" y="0.5" width="${W - 1}" height="${H - 1}" ${fillAttr(spaceFill)}${strokeAttr(spaceLine, px)}/>`;
  }

  // What the title and the legend leave free.
  const edge = EDGE * px;
  let top = 0;
  let bottom = H;
  let left = 0;
  let right = W;

  // ── Title ──
  const titleEl = kid(chartEl, 'title');
  let titleLines = [];
  if (titleEl && !isOn(chartEl, 'autoTitleDeleted')) {
    const rich = kid(kid(titleEl, 'tx'), 'rich');
    titleLines = rich ? paragraphsOf(rich) : [];
    if (!titleLines.length && !rich && allSeries.length === 1) titleLines = [allSeries[0].name];
  }
  if (titleLines.length) {
    const st = look({ size: base.size * 1.2, bold: true, ...runLook(kid(titleEl, 'txPr'), colours), ...runLook(kid(kid(titleEl, 'tx'), 'rich'), colours) });
    const lines = titleLines.flatMap((l) => wrap(l, st, W * 0.9, 3)).slice(0, 4);
    const placed = manualBox(titleEl, W, H);
    const lineH = st.px * 1.12;
    const margin = 1.55 * px;
    const cx = placed ? placed.x + Math.max(...lines.map((l) => measure(l, st))) / 2 : W / 2;
    let y = (placed ? placed.y : edge) + margin + lineH / 2;
    for (const line of lines) {
      body += text(cx, y, line, st, { anchor: 'middle' });
      y += lineH;
    }
    if (!placed && !isOn(titleEl, 'overlay')) top = edge + lines.length * lineH + 2 * margin;
  }

  // ── Legend ──
  const legendEl = kid(chartEl, 'legend');
  if (legendEl) {
    const hidden = new Set(kids(legendEl, 'legendEntry').filter((e) => isOn(e, 'delete')).map((e) => numOf(e, 'idx', -1)));
    const st = look(runLook(kid(legendEl, 'txPr'), colours));
    const firstRound = layers[0];
    const perPoint = varies(firstRound);
    const entries = (perPoint
      ? firstRound.series[0].cats.map((c, i, arr) => ({
        name: c || String(i + 1),
        paint: pointPaint(firstRound, firstRound.series[0], i, Math.max(arr.length, firstRound.series[0].vals.length)),
        line: false,
      }))
      : allSeries.map((s) => ({ name: s.name, paint: s.paint, line: s.lineLike, marker: s }))
    ).filter((_, i) => !hidden.has(i));
    const pos = valOf(legendEl, 'legendPos', 'r');
    const overlay = isOn(legendEl, 'overlay');
    const keyW = st.px * 0.62;
    const lineKey = st.px * 1.6;
    const keyGap = st.px * 0.2;
    const keyOf = (e) => (e.line ? lineKey : keyW);
    const entryW = (e) => keyOf(e) + keyGap + measure(e.name, st);
    const lineH = st.px * 1.2 + 5.6 * px;
    const placed = manualBox(legendEl, W, H);
    const drawEntry = (e, x, y) => {
      let out = '';
      if (e.line) {
        out += `<line x1="${n2(x)}" x2="${n2(x + lineKey)}" y1="${n2(y)}" y2="${n2(y)}" ${fillAttr(e.paint, 'stroke')} stroke-width="${n2(2 * px)}"/>`;
      } else {
        out += `<rect x="${n2(x)}" y="${n2(y - keyW / 2)}" width="${n2(keyW)}" height="${n2(keyW)}" ${fillAttr(e.paint && !e.paint.none ? e.paint : null)}/>`;
      }
      return out + text(x + keyOf(e) + keyGap, y, e.name, st);
    };
    if (entries.length) {
      const vertical = placed ? (placed.h ?? 0) > (placed.w ?? 0) * 0.6 || pos === 'r' || pos === 'l' : pos === 'r' || pos === 'l' || pos === 'tr';
      if (vertical) {
        const before = st.px * 0.42;
        const maxW = Math.min(W * 0.4, before + Math.max(...entries.map(entryW)) + 5 * px);
        const shown = entries.slice(0, Math.max(1, Math.floor((H - 2 * edge) / lineH)));
        const totalH = shown.length * lineH;
        let x;
        let y;
        if (placed) {
          x = placed.x;
          y = placed.y + ((placed.h ?? totalH) - totalH) / 2;
        } else {
          x = pos === 'l' ? edge : W - edge - maxW;
          y = pos === 'tr' ? top + edge : top + (bottom - top - totalH) / 2;
        }
        for (const e of shown) {
          body += drawEntry({ ...e, name: clipTo(e.name, st, maxW - before - keyOf(e) - keyGap) }, x + before, y + lineH / 2);
          y += lineH;
        }
        if (!placed && !overlay) {
          if (pos === 'l') left = edge + maxW;
          else right = W - edge - maxW;
        }
      } else {
        // One row, centred — its entries drawn closer if they must be — else
        // even columns, as few as keep the number of rows.
        const widths = entries.map(entryW);
        const rowW = (gap) => widths.reduce((sum, w) => sum + w, 0) + gap * (entries.length - 1);
        const room = placed?.w || W - 2 * edge;
        const mid = placed ? placed.x + (placed.w || Math.min(rowW(st.px), room)) / 2 : W / 2;
        const gap = [0.9, 0.6].map((g) => g * st.px).find((g) => rowW(g) + g <= room + px);
        const spots = []; // each entry's place: its x, its row and its width
        if (gap !== undefined || entries.length === 1) {
          const own = Math.min(rowW(gap || 0), room);
          let x = mid - own / 2 + st.px * 0.42 - 2.5 * px;
          for (const w of widths) {
            spots.push({ x, row: 0, w: Math.min(w, room) });
            x += w + (gap || 0);
          }
        } else {
          const widest = Math.max(...widths) + st.px * 0.3;
          const most = Math.max(1, Math.floor(room / widest));
          const columns = Math.ceil(entries.length / Math.ceil(entries.length / most));
          const pitch = Math.min(widest, room / columns);
          entries.forEach((_, i) => spots.push({
            x: mid + (i % columns - columns / 2) * pitch + st.px * 0.3, row: Math.floor(i / columns), w: pitch - st.px * 0.3,
          }));
        }
        const rows = Math.min(3, spots[spots.length - 1].row + 1);
        const totalH = rows * lineH;
        const y = placed ? placed.y + ((placed.h ?? totalH) - totalH) / 2 : pos === 't' ? top + edge : H - edge - totalH;
        entries.forEach((e, i) => {
          const { x, row, w } = spots[i];
          if (row < rows) body += drawEntry({ ...e, name: clipTo(e.name, st, w - keyOf(e) - keyGap) }, x, y + lineH * (row + 0.5));
        });
        if (!placed && !overlay) {
          if (pos === 't') top += edge + totalH;
          else bottom = H - edge - totalH;
        }
      }
    }
  }

  // ── The plot area ──
  // `gap`, `edge`: the space kept clear inside it, round the plot and past an
  // axis's labels — none when the file placed the plot itself.
  let area = { x: left, y: top, w: right - left, h: bottom - top, gap: PLOT_GAP * px, edge: LABEL_EDGE * px };
  const placedPlot = manualBox(plotEl, W, H);
  if (placedPlot && placedPlot.w > 10 && placedPlot.h > 10) area = { x: placedPlot.x, y: placedPlot.y, w: placedPlot.w, h: placedPlot.h, inner: placedPlot.inner, gap: 0, edge: 0 };
  if (area.w < 20 || area.h < 20) return null;
  const plotFill = fillOf(kid(plotEl, 'spPr'), colours);
  const plotLine = lineOf(kid(plotEl, 'spPr'), colours);
  const ctx = { W, H, px, colours, look, measure, text, wrap, clipTo, pointPaint, auto, chartEl, plotEl, plotFill, plotLine };
  body += round ? drawRound(layers[0], area, ctx)
    : xy ? drawXY(layers, area, ctx)
      : radar ? drawRadar(layers[0], area, ctx)
        : category.length ? drawCategory(layers, area, ctx) : '';

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" width="${W}" height="${H}" font-family="${esc(rootFace)}" role="img" aria-label="${esc(titleLines.join(' ') || 'Chart')}">${body}</svg>`;
}

// ── Axes ──

function axisNamed(plotEl, tags, id) {
  const all = tags.flatMap((t) => kids(plotEl, t));
  return all.find((ax) => valOf(ax, 'axId') === id) || null;
}

// The axes a chart group draws on: its category (or x) axis and value (or y) axis.
function axesOf(group, plotEl) {
  const ids = kids(group, 'axId').map((a) => a.getAttribute('val'));
  const cat = axisNamed(plotEl, ['catAx', 'dateAx', 'valAx'], ids[0]);
  const val = axisNamed(plotEl, ['valAx'], ids[1]);
  return { cat, val };
}

// An axis's labels show unless it is deleted or set to none (a chart that
// names no axis at all still shows its numbers and categories).
const axisShown = (ax) => !ax || (!isOn(ax, 'delete') && valOf(ax, 'tickLblPos', 'nextTo') !== 'none');

// The value axis's range and step: the file's own limits, else Excel's way —
// from zero unless the values sit far from it, a little room past the largest,
// and the smallest round step whose labels fit along `length`.
function scaleOf(values, ax, length, labelSize, { percent = false, fromZero = true } = {}) {
  const scaling = kid(ax, 'scaling');
  const ownMin = numOf(scaling, 'min');
  const ownMax = numOf(scaling, 'max');
  const ownStep = numOf(ax, 'majorUnit');
  let lo;
  let hi;
  if (percent) {
    lo = 0;
    hi = 1;
    if (values.some((v) => v < 0)) lo = -1;
  } else {
    const finite = values.filter(Number.isFinite);
    lo = finite.length ? Math.min(...finite) : 0;
    hi = finite.length ? Math.max(...finite) : 1;
    if (lo === hi) {
      if (hi === 0) hi = 1;
      else if (hi > 0) lo = 0;
      else hi = 0;
    }
    const spread = hi - lo;
    if (fromZero) {
      if (lo > 0 && spread / hi >= 1 / 6) lo = 0;
      if (hi < 0 && spread / -lo >= 1 / 6) hi = 0;
    }
    if (hi > 0 || lo < 0) {
      if (hi > 0 && ownMax === null) hi += spread * 0.05;
      if (lo < 0 && ownMin === null) lo -= spread * 0.05;
    }
    if (lo > 0 && ownMin === null && !(fromZero && lo === 0)) lo -= spread * 0.05;
  }
  if (ownMin !== null) lo = ownMin;
  if (ownMax !== null) hi = ownMax;
  if (!(hi > lo)) hi = lo + 1;
  let step = ownStep && ownStep > 0 ? ownStep : null;
  if (!step) {
    const most = Math.max(2, Math.min(10, Math.floor(length / Math.max(1, labelSize))));
    const raw = (hi - lo) / most;
    const mag = 10 ** Math.floor(Math.log10(raw));
    step = [1, 2, 5, 10, 20].map((m) => m * mag).find((s) => Math.ceil(hi / s - 1e-9) - Math.floor(lo / s + 1e-9) <= most) || raw;
  }
  if (ownMin === null) lo = Math.floor(lo / step + 1e-9) * step;
  if (ownMax === null) hi = Math.ceil(hi / step - 1e-9) * step;
  if (!(hi > lo)) hi = lo + step;
  const count = Math.min(200, Math.round((hi - lo) / step));
  const ticks = [];
  for (let i = 0; i <= count; i += 1) {
    const v = lo + i * step;
    if (v <= hi + step * 1e-6) ticks.push(Math.round(v / step) * step === 0 ? 0 : Number(v.toPrecision(12)));
  }
  return { lo, hi, step, ticks };
}

// The format an axis's numbers are shown in.
function axisFormat(ax, series, percent) {
  const fmt = kid(ax, 'numFmt');
  let code = fmt?.getAttribute('formatCode') || null;
  if ((!code || fmt.getAttribute('sourceLinked') === '1') && series?.format) code = series.format;
  if (percent && !/%/.test(code || '')) code = '0%';
  return code || 'General';
}

function axisTitle(ax, ctx) {
  const title = kid(ax, 'title');
  if (!title) return null;
  const lines = paragraphsOf(kid(kid(title, 'tx'), 'rich'));
  if (!lines.length) return null;
  const st = ctx.look({ bold: true, ...runLook(kid(title, 'txPr'), ctx.colours), ...runLook(kid(kid(title, 'tx'), 'rich'), ctx.colours) });
  return { text: lines.join(' '), st };
}

function axisLook(ax, ctx) {
  return ctx.look(runLook(kid(ax, 'txPr'), ctx.colours));
}

// How the categories' names go under a plot, `band` to each and at most `most`
// deep: `{ angle, lines, deep, side }` — each name's lines (none when it is
// skipped), how deep they go and how far each reaches to its side. Level, if
// every word fits its band; else on a slant, else upright; and where none of
// these leaves room for every name, the one that skips the fewest. The file
// can fix the angle and the skipping.
function layNames(names, ax, st, band, most, { measure, wrap, clipTo }) {
  const lineH = st.px * LINE;
  const body = kid(kid(ax, 'txPr'), 'bodyPr', A);
  const upright = { vert: 90, vert270: -90 }[body?.getAttribute('vert')];
  const turned = Number(body?.getAttribute('rot') || NaN) / 60000;
  const own = upright ?? (Math.abs(turned) <= 90 ? turned : null); // (-1000 degrees: as it fits)
  const rad = (angle) => (Math.abs(angle) * Math.PI) / 180;
  const word = Math.max(0, ...names.flatMap((name) => String(name).split(/\s+/)).map((w) => measure(w, st)));
  // (Slanted, they may all but touch.)
  const every = (angle) => Math.max(1, Math.ceil((angle ? (0.98 * lineH) / Math.sin(rad(angle)) : word) / band - 1e-6));
  const angles = own === null ? [0, -45, -90] : [own];
  const ownSkip = numOf(ax, 'tickLblSkip');
  const angle = ownSkip
    ? angles.find((a) => every(a) <= ownSkip) ?? angles[angles.length - 1]
    : angles.reduce((best, a) => (every(a) < every(best) ? a : best));
  const skip = ownSkip || every(angle);
  const [sin, cos] = [Math.sin(rad(angle)), Math.cos(rad(angle))];
  const lines = names.map((name, i) => {
    if (i % skip) return [];
    if (!angle) return wrap(name, st, band * skip, Math.max(1, Math.floor(most / lineH)));
    return [clipTo(name, st, Math.max(st.px, (most - cos * lineH) / sin))];
  });
  return {
    angle,
    lines,
    deep: Math.max(0, ...lines.map((mine) => (angle ? sin * measure(mine[0] || '', st) + cos * lineH : mine.length * lineH))),
    side: lines.map((mine) => (angle && mine.length ? cos * measure(mine[0], st) + (sin * lineH) / 2 : 0)),
  };
}

// The room an axis takes at the plot's side or under it: `labels` is `{ shown,
// st, width | deep, title }`.
const titleRoom = (title, px) => (title ? title.st.px * 1.12 + 9.3 * px : 0);
const labelsBeside = ({ shown, st, width }) => (shown ? width + st.px * LABEL_GAP : 0);
const labelsBelow = ({ shown, st, deep = st.px * LINE }) => (shown ? deep + st.px * LABEL_DROP : 0);
const roomBeside = (labels, area, px) => (labels.shown ? area.edge : area.gap) + labelsBeside(labels) + titleRoom(labels.title, px);
const roomBelow = (labels, area, px) => (labels.shown ? area.edge : area.gap) + labelsBelow(labels) + titleRoom(labels.title, px);
// Over the plot, half of the top number of an upright axis.
const roomAbove = (labels, area, px) => (labels.shown ? Math.max(area.gap, labels.st.px * (LINE / 2) + (area.gap ? 4.6 * px : 0)) : area.gap);
// The middle of the first line of labels under the plot.
const labelLine = (st, plot, k = 0) => plot.y + plot.h + st.px * (1.19 + LINE * k);

// An axis's title: turned, left of its labels, or under them.
function titleBeside(labels, plot, { px, text, clipTo }) {
  const { title } = labels;
  if (!title) return '';
  const x = plot.x - labelsBeside(labels) - title.st.px * 0.43 - 4.3 * px;
  return text(x, plot.y + plot.h / 2, clipTo(title.text, title.st, plot.h), title.st, { anchor: 'middle', rotate: -90 });
}
function titleBelow(labels, plot, { px, text }) {
  const { title } = labels;
  if (!title) return '';
  return text(plot.x + plot.w / 2, plot.y + plot.h + labelsBelow(labels) + title.st.px * 0.64 + 3.2 * px, title.text, title.st, { anchor: 'middle' });
}

function gridLine(ax, ctx) {
  const grid = kid(ax, 'majorGridlines');
  if (!grid) return null;
  const line = lineOf(kid(grid, 'spPr'), ctx.colours);
  if (line?.none) return null;
  return { paint: line?.paint || { hex: GRID, a: 1 }, width: line?.width ?? 0.75, dash: line?.dash || 'solid' };
}

function axisLine(ax, ctx) {
  if (!ax || isOn(ax, 'delete')) return null;
  const line = lineOf(kid(ax, 'spPr'), ctx.colours);
  if (line?.none) return null;
  return { paint: line?.paint || { hex: AXIS, a: 1 }, width: line?.width ?? 0.75, dash: line?.dash || 'solid' };
}

// An axis's tick marks: short lines across it (`at`) at each of `spots`,
// pointing away from the plot ('out'), into it ('in') or both ('cross').
function tickMarks(ax, line, at, spots, upright, ctx) {
  const { px } = ctx;
  const kind = valOf(ax, 'majorTickMark', 'none');
  if (!line || kind === 'none') return '';
  const length = TICK * axisLook(ax, ctx).px;
  const out = kind === 'in' ? 0 : length;
  const into = kind === 'out' ? 0 : length;
  return spots.map((spot) => (upright
    ? `<line x1="${n2(at - out)}" x2="${n2(at + into)}" y1="${n2(spot)}" y2="${n2(spot)}"${strokeAttr(line, px)}/>`
    : `<line x1="${n2(spot)}" x2="${n2(spot)}" y1="${n2(at - into)}" y2="${n2(at + out)}"${strokeAttr(line, px)}/>`)).join('');
}

function plotBackground(box, ctx) {
  const { plotFill, plotLine, px } = ctx;
  if ((!plotFill || plotFill.none) && (!plotLine || plotLine.none)) return '';
  return `<rect x="${n2(box.x)}" y="${n2(box.y)}" width="${n2(box.w)}" height="${n2(box.h)}" ${fillAttr(plotFill)}${strokeAttr(plotLine, px)}/>`;
}

// ── Marks ──

function markerSvg(symbol, x, y, size, fill, line, px) {
  const r = size / 2;
  const f = fillAttr(fill);
  const s = line && !line.none && line.paint ? strokeAttr(line, px, 0.75) : '';
  switch (symbol) {
    case 'none': return '';
    case 'square': return `<rect x="${n2(x - r)}" y="${n2(y - r)}" width="${n2(size)}" height="${n2(size)}" ${f}${s}/>`;
    case 'diamond': return `<polygon points="${n2(x)},${n2(y - r)} ${n2(x + r)},${n2(y)} ${n2(x)},${n2(y + r)} ${n2(x - r)},${n2(y)}" ${f}${s}/>`;
    case 'triangle': return `<polygon points="${n2(x)},${n2(y - r)} ${n2(x + r)},${n2(y + r)} ${n2(x - r)},${n2(y + r)}" ${f}${s}/>`;
    case 'x': case 'star': case 'plus': case 'dash': {
      const stroke = fill && !fill.none ? fill : line?.paint || fill;
      const sw = ` ${fillAttr(stroke, 'stroke')} stroke-width="${n2(Math.max(1, px))}"`;
      if (symbol === 'dash') return `<line x1="${n2(x - r)}" x2="${n2(x + r)}" y1="${n2(y)}" y2="${n2(y)}"${sw}/>`;
      const cross = `M${n2(x - r)},${n2(y - r)} L${n2(x + r)},${n2(y + r)} M${n2(x - r)},${n2(y + r)} L${n2(x + r)},${n2(y - r)}`;
      const plus = `M${n2(x - r)},${n2(y)} L${n2(x + r)},${n2(y)} M${n2(x)},${n2(y - r)} L${n2(x)},${n2(y + r)}`;
      const d = symbol === 'x' ? cross : symbol === 'plus' ? plus : `${cross} M${n2(x)},${n2(y - r)} L${n2(x)},${n2(y + r)}`;
      return `<path d="${d}" fill="none"${sw}/>`;
    }
    case 'dot': return `<circle cx="${n2(x)}" cy="${n2(y)}" r="${n2(Math.max(1, r / 2))}" ${f}/>`;
    default: return `<circle cx="${n2(x)}" cy="${n2(y)}" r="${n2(r)}" ${f}${s}/>`;
  }
}

// A series' marker: its own symbol, else the group's automatic one.
function markerFor(s, groupMarkers, px) {
  const own = s.marker;
  let symbol = own?.symbol || null;
  if (!symbol || symbol === 'auto') symbol = groupMarkers ? MARKERS[s.index % MARKERS.length] : 'none';
  const size = (own?.size ?? 5) * px;
  const fill = own?.fill && !own.fill.none ? own.fill : own?.fill?.none ? NONE : s.paint;
  const line = own?.line || null;
  return { symbol, size, fill, line };
}

// Points through a smooth curve (Office's smoothed line: a Catmull-Rom spline).
function smoothPath(pts) {
  if (pts.length < 3) return `M${pts.map(([x, y]) => `${n2(x)},${n2(y)}`).join(' L')}`;
  let d = `M${n2(pts[0][0])},${n2(pts[0][1])}`;
  for (let i = 0; i < pts.length - 1; i += 1) {
    const p0 = pts[i - 1] || pts[i];
    const p1 = pts[i];
    const p2 = pts[i + 1];
    const p3 = pts[i + 2] || p2;
    const c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6];
    const c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6];
    d += ` C${n2(c1[0])},${n2(c1[1])} ${n2(c2[0])},${n2(c2[1])} ${n2(p2[0])},${n2(p2[1])}`;
  }
  return d;
}

function seriesLine(s, d, px, widthPt = 2.25) {
  const line = s.line && !s.line.none ? { ...s.line, paint: s.line.paint || s.paint } : { paint: s.paint, width: widthPt, dash: 'solid' };
  return `<path d="${d}" fill="none"${strokeAttr(line, px, widthPt)} stroke-linejoin="round" stroke-linecap="round"/>`;
}

// One data label's words.
function labelWords(cfg, { value, cat, ser, pct, format }, sep = ', ') {
  const parts = [];
  if (cfg.ser && ser) parts.push(ser);
  if (cfg.cat && cat !== undefined && cat !== '') parts.push(String(cat));
  if (cfg.val && Number.isFinite(value)) parts.push(formatNumber(value, cfg.format || format || 'General'));
  if (cfg.pct && Number.isFinite(pct)) parts.push(formatNumber(pct, cfg.format && /%/.test(cfg.format) ? cfg.format : '0%'));
  return parts.join(cfg.sep ?? sep);
}

const labelOf = (s, i) => s.pointLabels.get(i) || s.labels;

// ── Category charts: columns, bars, lines, areas, stock ──

function drawCategory(layers, area, ctx) {
  const { px, look, measure, text, wrap, clipTo, pointPaint } = ctx;
  const first = layers[0];
  const { cat: catAx, val: valAx } = axesOf(first.group, ctx.plotEl);
  const bars = layers.find((l) => l.kind === 'barChart');
  const horizontal = Boolean(bars) && valOf(bars.group, 'barDir', 'col') === 'bar';
  const groupingOf = (l) => valOf(l.group, 'grouping', l.kind === 'barChart' ? 'clustered' : 'standard');
  const stackedOf = (l) => /stacked/i.test(groupingOf(l));
  const percentOf = (l) => groupingOf(l) === 'percentStacked';
  const percent = layers.some(percentOf);
  const allSeries = layers.flatMap((l) => l.series);
  const cats = allSeries.reduce((best, s) => (s.cats.length > best.length ? s.cats : best), []);
  const count = Math.max(cats.length, ...allSeries.map((s) => s.vals.length), 1);

  // Each series' drawn values: stacked ones on what is under them.
  const drawn = new Map();
  const values = [];
  for (const layer of layers) {
    const stacked = stackedOf(layer);
    const pct = percentOf(layer);
    const up = new Array(count).fill(0);
    const down = new Array(count).fill(0);
    const totals = new Array(count).fill(0);
    if (pct) for (const s of layer.series) s.vals.forEach((v, i) => { if (Number.isFinite(v)) totals[i] += Math.abs(v); });
    for (const s of layer.series) {
      const spans = [];
      for (let i = 0; i < count; i += 1) {
        let v = s.vals[i];
        if (!Number.isFinite(v)) {
          spans.push(null);
          continue;
        }
        if (pct) v = totals[i] ? v / totals[i] : 0;
        let from = 0;
        if (stacked) {
          if (v >= 0 || layer.kind !== 'barChart') {
            from = up[i];
            up[i] += v;
          } else {
            from = down[i];
            down[i] += v;
          }
        }
        spans.push([from, from + v]);
        values.push(from + v, from);
      }
      drawn.set(s, spans);
    }
  }

  const valShown = axisShown(valAx);
  const catShown = axisShown(catAx);
  const valSt = axisLook(valAx, ctx);
  const catSt = axisLook(catAx, ctx);
  const valTitle = axisTitle(valAx, ctx);
  const catTitle = axisTitle(catAx, ctx);
  const reversed = valOf(kid(catAx, 'scaling'), 'orientation') === 'maxMin';
  const valReversed = valOf(kid(valAx, 'scaling'), 'orientation') === 'maxMin';
  const fmt = axisFormat(valAx, allSeries[0], percent);

  // Room for the axes' labels and titles, unless the file placed the inner plot.
  const plot = { ...area };
  // A first guess at the range, for the labels' width.
  const guess = scaleOf(values, valAx, horizontal ? area.w : area.h, horizontal ? valSt.px * 4 : valSt.px * STEP_ROOM, { percent, fromZero: true });
  const valWidths = guess.ticks.map((v) => measure(formatNumber(v, fmt), valSt));
  const valLabels = { shown: valShown, st: valSt, title: valTitle, width: Math.max(...valWidths) };
  const catLabels = { shown: catShown, st: catSt, title: catTitle };
  // Category i's place along its axis: left to right, or bottom to top for
  // bars (as Office draws them) — the other way when reversed.
  const slot = (i) => (reversed ? count - 1 - i : i);
  let names = null; // how the categories' names are laid out
  // Beside bars: as many lines as fit, as wide as the widest of them.
  const namesBeside = (band) => {
    const lineH = catSt.px * LINE;
    const skip = numOf(catAx, 'tickLblSkip') || Math.max(1, Math.ceil((0.98 * lineH) / band));
    const lines = cats.map((c, i) => (i % skip ? [] : wrap(c, catSt, area.w * NAMES_SHARE, Math.max(1, Math.floor((band * skip) / lineH)))));
    return { angle: 0, lines, width: Math.max(1, ...lines.flat().map((line) => measure(line, catSt))) };
  };
  if (horizontal) {
    names = namesBeside((area.h - (area.inner ? 0 : area.gap + roomBelow(valLabels, area, px))) / count);
    catLabels.width = names.width;
  }
  const [beside, below] = horizontal ? [catLabels, valLabels] : [valLabels, catLabels];
  if (!area.inner) {
    const halfLast = horizontal && valShown ? valWidths[valWidths.length - 1] / 2 : 0;
    const room = roomBeside(beside, area, px);
    plot.x += room;
    plot.w -= room + area.gap + halfLast;
    if (!horizontal && catShown) {
      const [from, to] = [plot.x, plot.x + plot.w];
      // Slanted names reach past their column: the plot makes way for them.
      for (let pass = 0; pass < 3; pass += 1) {
        names = layNames(cats, catAx, catSt, plot.w / count, area.h * NAMES_SHARE, ctx);
        const reach = (i) => names.side[i] + px;
        const share = (i) => (slot(i) + 0.5) / count;
        const shown = names.lines.map((_, i) => i).filter((i) => names.side[i]);
        if (names.angle < 0) {
          plot.x = clamp(Math.max(from, ...shown.map((i) => (area.x + reach(i) - to * share(i)) / (1 - share(i)))), from, from + area.w * 0.35);
          plot.w = to - plot.x;
        } else if (names.angle > 0) {
          plot.w = clamp(Math.min(to - from, ...shown.map((i) => (area.x + area.w - reach(i) - from) / share(i))), (to - from) * 0.6, to - from);
        }
      }
      catLabels.deep = names.deep;
    }
    const above = horizontal ? area.gap : roomAbove(valLabels, area, px);
    plot.y += above;
    plot.h -= above + roomBelow(below, area, px);
  }
  if (plot.w < 10 || plot.h < 10) return '';
  if (area.inner && !horizontal && catShown) {
    const under = ctx.H - plot.y - plot.h - catSt.px * LABEL_DROP;
    names = layNames(cats, catAx, catSt, plot.w / count, Math.max(under, catSt.px * LINE), ctx);
    catLabels.deep = names.deep;
  }

  const range = scaleOf(values, valAx, horizontal ? plot.w : plot.h, horizontal ? Math.max((valLabels.width + 5 * px) * 1.6, valSt.px * 3) : valSt.px * STEP_ROOM, { percent, fromZero: true });
  const span = range.hi - range.lo;
  const length = horizontal ? plot.w : plot.h;
  const along = (v) => {
    const t = (clamp(v, range.lo, range.hi) - range.lo) / span;
    return (valReversed ? 1 - t : t) * length;
  };
  const band = (horizontal ? plot.h : plot.w) / count;
  // The middle of category i.
  const centre = (i) => (horizontal ? plot.y + plot.h - band * (slot(i) + 0.5) : plot.x + band * (slot(i) + 0.5));
  const valuePos = (v) => (horizontal ? plot.x + along(v) : plot.y + plot.h - along(v));

  let out = plotBackground(plot, ctx);
  const grid = gridLine(valAx, ctx);
  range.ticks.forEach((v) => {
    const at = valuePos(v);
    if (grid) {
      out += horizontal
        ? `<line x1="${n2(at)}" x2="${n2(at)}" y1="${n2(plot.y)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(grid, px)}/>`
        : `<line x1="${n2(plot.x)}" x2="${n2(plot.x + plot.w)}" y1="${n2(at)}" y2="${n2(at)}"${strokeAttr(grid, px)}/>`;
    }
    if (valShown) {
      const words = formatNumber(v, fmt);
      out += horizontal
        ? text(at, labelLine(valSt, plot), words, valSt, { anchor: 'middle' })
        : text(plot.x - valSt.px * LABEL_GAP, at, words, valSt, { anchor: 'end' });
    }
  });
  const catGrid = gridLine(catAx, ctx);
  if (catGrid) {
    for (let i = 0; i <= count; i += 1) {
      const at = horizontal ? plot.y + band * i : plot.x + band * i;
      out += horizontal
        ? `<line x1="${n2(plot.x)}" x2="${n2(plot.x + plot.w)}" y1="${n2(at)}" y2="${n2(at)}"${strokeAttr(catGrid, px)}/>`
        : `<line x1="${n2(at)}" x2="${n2(at)}" y1="${n2(plot.y)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(catGrid, px)}/>`;
    }
  }
  if (catShown) {
    names.lines.forEach((lines, i) => {
      lines.forEach((line, k) => {
        if (horizontal) out += text(plot.x - catSt.px * LABEL_GAP, centre(i) + catSt.px * LINE * (k - (lines.length - 1) / 2), line, catSt, { anchor: 'end' });
        else if (!names.angle) out += text(centre(i), labelLine(catSt, plot, k), line, catSt, { anchor: 'middle' });
        else {
          const drop = LABEL_DROP + (LINE / 2) * Math.cos((names.angle * Math.PI) / 180);
          out += text(centre(i), plot.y + plot.h + catSt.px * drop, line, catSt, { anchor: names.angle < 0 ? 'end' : 'start', rotate: names.angle });
        }
      });
    });
  }
  out += titleBeside(beside, plot, ctx) + titleBelow(below, plot, ctx);

  const labels = [];
  for (const layer of layers) {
    if (layer.kind === 'barChart') {
      const stacked = stackedOf(layer);
      const n = layer.series.length;
      const gap = clamp(numOf(layer.group, 'gapWidth', 150), 0, 500) / 100;
      const overlap = stacked ? 1 : clamp(numOf(layer.group, 'overlap', 0), -100, 100) / 100;
      const thick = band / (n - (n - 1) * overlap + gap);
      layer.series.forEach((s, si) => {
        const spans = drawn.get(s);
        for (let i = 0; i < count; i += 1) {
          const sp = spans[i];
          if (!sp) continue;
          const a = along(sp[0]);
          const b = along(sp[1]);
          const lo = Math.min(a, b);
          const len = Math.abs(b - a);
          const start = band * slot(i) + (thick * gap) / 2 + (stacked ? 0 : thick * (1 - overlap) * si);
          const paint = pointPaint(layer, s, i, count);
          const line = s.points.get(i)?.line || s.line;
          const rect = horizontal
            ? { x: plot.x + lo, y: plot.y + plot.h - start - thick, w: len, h: thick }
            : { x: plot.x + start, y: plot.y + plot.h - lo - len, w: thick, h: len };
          out += `<rect x="${n2(rect.x)}" y="${n2(rect.y)}" width="${n2(rect.w)}" height="${n2(rect.h)}" ${fillAttr(paint)}${strokeAttr(line, px)}/>`;
          const cfg = labelOf(s, i);
          if (cfg.show) {
            const pos = cfg.pos || (stacked ? 'ctr' : 'outEnd');
            const neg = sp[1] < sp[0];
            const st = look(cfg.look || {});
            const words = labelWords(cfg, { value: s.vals[i], cat: cats[i], ser: s.name, format: s.format });
            if (horizontal) {
              const endX = neg ? rect.x : rect.x + rect.w;
              const x = pos === 'ctr' ? rect.x + rect.w / 2 : pos === 'inBase' ? (neg ? rect.x + rect.w - 3 * px : rect.x + 3 * px)
                : pos === 'inEnd' ? endX + (neg ? 3 : -3) * px : endX + (neg ? -3 : 3) * px;
              const anchor = pos === 'ctr' ? 'middle' : (pos === 'outEnd') !== neg ? 'start' : 'end';
              labels.push(text(x, rect.y + rect.h / 2, words, st, { anchor: pos === 'inBase' ? (neg ? 'end' : 'start') : anchor }));
            } else {
              const endY = neg ? rect.y + rect.h : rect.y;
              const y = pos === 'ctr' ? rect.y + rect.h / 2 : pos === 'inBase' ? (neg ? rect.y + st.px * 0.7 : rect.y + rect.h - st.px * 0.7)
                : pos === 'inEnd' ? endY + (neg ? -1 : 1) * st.px * 0.7 : endY + (neg ? 1 : -1) * st.px * 0.75;
              labels.push(text(rect.x + rect.w / 2, y, words, st, { anchor: 'middle' }));
            }
          }
        }
      });
      continue;
    }
    if (layer.kind === 'stockChart') {
      out += stockMarks(layer, count, centre, valuePos, band, ctx);
    }
    const groupMarkers = layer.kind === 'lineChart' ? isOn(layer.group, 'marker', true) : false;
    for (const s of layer.series) {
      const spans = drawn.get(s);
      const pts = [];
      spans.forEach((sp, i) => {
        if (sp) pts.push([centre(i), valuePos(sp[1]), i, sp]);
      });
      if (!pts.length) continue;
      if (layer.kind === 'areaChart') {
        const lower = pts.map(([x, , , sp]) => [x, valuePos(sp[0])]).reverse();
        const d = `M${pts.map(([x, y]) => `${n2(x)},${n2(y)}`).join(' L')} L${lower.map(([x, y]) => `${n2(x)},${n2(y)}`).join(' L')} Z`;
        out += `<path d="${d}" ${fillAttr(s.fill?.none ? NONE : s.paint)}${strokeAttr(s.line, px)}/>`;
      } else {
        const lineOn = !(s.line?.none) && !(layer.kind === 'stockChart' && !s.line);
        if (lineOn && pts.length > 1) out += seriesLine(s, s.smooth ? smoothPath(pts) : `M${pts.map(([x, y]) => `${n2(x)},${n2(y)}`).join(' L')}`, px);
        const mark = markerFor(s, groupMarkers, px);
        if (mark.symbol !== 'none' && pts.length <= 400) {
          for (const [x, y] of pts) out += markerSvg(mark.symbol, x, y, mark.size, mark.fill, mark.line, px);
        }
      }
      for (const [x, y, i] of pts) {
        const cfg = labelOf(s, i);
        if (!cfg.show) continue;
        const st = look(cfg.look || {});
        const words = labelWords(cfg, { value: s.vals[i], cat: cats[i], ser: s.name, format: s.format });
        const pos = cfg.pos || (layer.kind === 'areaChart' ? 'ctr' : 'r');
        if (pos === 't') labels.push(text(x, y - st.px * 0.9, words, st, { anchor: 'middle' }));
        else if (pos === 'b') labels.push(text(x, y + st.px * 0.9, words, st, { anchor: 'middle' }));
        else if (pos === 'l') labels.push(text(x - 5 * px, y, words, st, { anchor: 'end' }));
        else if (pos === 'ctr') labels.push(text(x, y, words, st, { anchor: 'middle' }));
        else labels.push(text(x + 5 * px, y, words, st));
      }
    }
  }
  // The axis lines: the category axis where the values cross zero, the value axis at the plot's edge.
  const catLine = axisLine(catAx, ctx);
  const zero = valuePos(clamp(0, range.lo, range.hi));
  if (catLine) {
    out += horizontal
      ? `<line x1="${n2(zero)}" x2="${n2(zero)}" y1="${n2(plot.y)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(catLine, px)}/>`
      : `<line x1="${n2(plot.x)}" x2="${n2(plot.x + plot.w)}" y1="${n2(zero)}" y2="${n2(zero)}"${strokeAttr(catLine, px)}/>`;
    // Tick marks between the categories, fewer where they would run together.
    const step = Math.max(1, numOf(catAx, 'tickMarkSkip', Math.ceil((3 * px) / band)));
    const spots = [];
    for (let i = 0; i <= count; i += step) spots.push((horizontal ? plot.y : plot.x) + band * i);
    out += tickMarks(catAx, catLine, zero, spots, horizontal, ctx);
  }
  const valLine = axisLine(valAx, ctx);
  if (valLine && valAx && kid(kid(valAx, 'spPr'), 'ln', A)) {
    out += horizontal
      ? `<line x1="${n2(plot.x)}" x2="${n2(plot.x + plot.w)}" y1="${n2(plot.y + plot.h)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(valLine, px)}/>`
      : `<line x1="${n2(plot.x)}" x2="${n2(plot.x)}" y1="${n2(plot.y)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(valLine, px)}/>`;
    out += tickMarks(valAx, valLine, horizontal ? plot.y + plot.h : plot.x, range.ticks.map(valuePos), !horizontal, ctx);
  }
  return out + labels.join('');
}

// A stock chart's high-low lines and up-down bars (open → close).
function stockMarks(layer, count, centre, valuePos, band, ctx) {
  const { px } = ctx;
  let out = '';
  const series = layer.series;
  const hiLow = kid(layer.group, 'hiLowLines');
  if (hiLow) {
    const line = lineOf(kid(hiLow, 'spPr'), ctx.colours);
    const stroke = line && !line.none ? line : { paint: { hex: '#000000', a: 1 }, width: 0.75, dash: 'solid' };
    for (let i = 0; i < count; i += 1) {
      const vs = series.map((s) => s.vals[i]).filter(Number.isFinite);
      if (vs.length < 2) continue;
      out += `<line x1="${n2(centre(i))}" x2="${n2(centre(i))}" y1="${n2(valuePos(Math.max(...vs)))}" y2="${n2(valuePos(Math.min(...vs)))}"${strokeAttr(stroke, px)}/>`;
    }
  }
  const updown = kid(layer.group, 'upDownBars');
  if (updown && series.length >= 2) {
    const gap = clamp(numOf(updown, 'gapWidth', 150), 0, 500) / 100;
    const w = band / (1 + gap);
    const upFill = fillOf(kid(kid(updown, 'upBars'), 'spPr'), ctx.colours) || { hex: '#FFFFFF', a: 1 };
    const downFill = fillOf(kid(kid(updown, 'downBars'), 'spPr'), ctx.colours) || { hex: '#000000', a: 1 };
    const open = series[0];
    const close = series[series.length - 1];
    for (let i = 0; i < count; i += 1) {
      const o = open.vals[i];
      const c = close.vals[i];
      if (!Number.isFinite(o) || !Number.isFinite(c)) continue;
      const y0 = valuePos(Math.max(o, c));
      const y1 = valuePos(Math.min(o, c));
      out += `<rect x="${n2(centre(i) - w / 2)}" y="${n2(Math.min(y0, y1))}" width="${n2(w)}" height="${n2(Math.max(1, Math.abs(y1 - y0)))}" ${fillAttr(c >= o ? upFill : downFill)} stroke="#000000" stroke-width="${n2(0.75 * px)}"/>`;
    }
  }
  return out;
}

// ── Pies ──

// The middle of a pie slice's label, from the pie's centre: `mid` is the angle
// down the slice's middle, `spread` half its angle, `half` half the label's
// width and height. Inside its end, the label's box just meets the rim. Past
// its end, the corner nearest the pie does. The best fit is inside if the
// slice can hold the label.
function pieLabelSpot(pos, r, mid, spread, half, px) {
  const [cos, sin] = [Math.cos(mid), Math.sin(mid)];
  const [flat, steep] = [Math.max(Math.abs(cos), 1e-6), Math.max(Math.abs(sin), 1e-6)];
  if (pos !== 'outEnd') {
    const [padX, padY] = pos === 'inEnd' ? [6.2, 4.8] : [4.4, 3.8];
    const reach = r - Math.min((half.w + padX * px) / flat, (half.h + padY * px) / steep);
    const spot = [reach * cos, reach * sin];
    const holds = () => spread >= Math.PI / 2 || [-1, 1].every((i) => [-1, 1].every((j) => {
      const [x, y] = [spot[0] + i * half.w, spot[1] + j * half.h];
      // The corner's angle from the slice's middle, and its distance (a
      // corner of the box is empty: it may just cross the rim).
      return Math.abs(Math.atan2(y * cos - x * sin, x * cos + y * sin)) <= spread && Math.hypot(x, y) <= r + 3 * px;
    }));
    if (pos === 'inEnd' || holds()) return spot;
  }
  const aside = Math.sign(cos) * Math.min(1, (2.8 * flat) / steep) * (half.w + 4.4 * px);
  const along = Math.sign(sin) * Math.min(1, steep / flat) * (half.h + 1.85 * px);
  return [(r + 3.8 * px) * cos + aside, (r + 3.8 * px) * sin + along];
}

function drawRound(layer, area, ctx) {
  const { group, kind } = layer;
  const { W, H, px, look, measure, text, pointPaint } = ctx;
  const s = layer.series[0];
  const vals = s.vals.map((v) => (Number.isFinite(v) && v > 0 ? v : 0));
  const total = vals.reduce((a, b) => a + b, 0);
  if (!total) return '';
  // As big a circle as fits. A doughnut with labels is drawn smaller; a pie
  // keeps its size, its outer labels lying over the edge if they must.
  let across = Math.min(area.w, area.h) - 2 * area.gap;
  if (area.gap && kind === 'doughnutChart' && vals.some((_, i) => labelOf(s, i).show)) across = (across * 7) / 8 - 3 * px;
  const r = Math.max(4, across / 2);
  const cx = area.x + area.w / 2;
  const cy = area.y + area.h / 2;
  const hole = kind === 'doughnutChart' ? clamp(numOf(group, 'holeSize', 50), 10, 90) / 100 : 0;
  const ri = r * hole;
  let a0 = ((numOf(group, 'firstSliceAng', 0) || 0) - 90) * (Math.PI / 180);
  const at = (radius, a) => `${n2(cx + radius * Math.cos(a))},${n2(cy + radius * Math.sin(a))}`;
  let out = plotBackground({ x: cx - r, y: cy - r, w: 2 * r, h: 2 * r }, ctx);
  const labels = [];
  vals.forEach((v, i) => {
    if (!v) return;
    const paint = pointPaint(layer, s, i, vals.length);
    const line = s.points.get(i)?.line || s.line;
    const stroke = line && !line.none ? strokeAttr(line, px) : line?.none ? '' : ` stroke="#FFFFFF" stroke-width="${n2(px)}"`;
    const a1 = a0 + (v / total) * Math.PI * 2;
    if (v === total) {
      out += `<circle cx="${n2(cx)}" cy="${n2(cy)}" r="${n2(r)}" ${fillAttr(paint)}${stroke}/>`;
      if (ri) out += `<circle cx="${n2(cx)}" cy="${n2(cy)}" r="${n2(ri)}" fill="#FFFFFF"/>`;
    } else {
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const d = ri
        ? `M${at(r, a0)} A${n2(r)},${n2(r)} 0 ${large} 1 ${at(r, a1)} L${at(ri, a1)} A${n2(ri)},${n2(ri)} 0 ${large} 0 ${at(ri, a0)} Z`
        : `M${n2(cx)},${n2(cy)} L${at(r, a0)} A${n2(r)},${n2(r)} 0 ${large} 1 ${at(r, a1)} Z`;
      out += `<path d="${d}" ${fillAttr(paint)}${stroke}/>`;
    }
    const cfg = labelOf(s, i);
    if (cfg.show) {
      const st = look(cfg.look || {});
      const mid = (a0 + a1) / 2;
      const pos = cfg.pos || (kind === 'doughnutChart' ? 'ctr' : 'bestFit');
      // A share goes on a line of its own.
      const words = labelWords(cfg, { value: s.vals[i], cat: s.cats[i], ser: s.name, pct: v / total, format: s.format }, cfg.pct ? '\n' : ', ');
      const lines = words.split(/\r?\n/);
      const half = { w: Math.max(...lines.map((l) => measure(l, st))) / 2, h: (st.px * LINE * lines.length) / 2 };
      const [dx, dy] = pos === 'ctr' || kind === 'doughnutChart'
        ? [((r + ri) / 2) * Math.cos(mid), ((r + ri) / 2) * Math.sin(mid)]
        : pieLabelSpot(pos, r, mid, (a1 - a0) / 2, half, px);
      // Kept inside the chart.
      const inside = (at, size, own) => clamp(at, Math.min(own + 2.8 * px, size / 2), Math.max(size - own - 2.8 * px, size / 2));
      const x = inside(cx + dx, W, half.w);
      const y = inside(cy + dy, H, half.h);
      lines.forEach((line, k) => labels.push(text(x, y + st.px * LINE * (k - (lines.length - 1) / 2), line, st, { anchor: 'middle' })));
    }
    a0 = a1;
  });
  return out + labels.join('');
}

// ── Scatter and bubble charts ──

function drawXY(layers, area, ctx) {
  const { px, look, measure, text } = ctx;
  const { cat: xAx, val: yAx } = axesOf(layers[0].group, ctx.plotEl);
  const all = layers.flatMap((l) => l.series.map((s) => ({ s, layer: l })));
  // A series whose x values are words is plotted at 1, 2, 3, … as Office does.
  const xsOf = (s) => {
    const nums = s.cats.map((c) => (c === '' ? NaN : Number(c)));
    return s.cats.length && nums.every(Number.isFinite) ? nums : s.vals.map((_, i) => i + 1);
  };
  const xs = all.flatMap(({ s }) => xsOf(s)).filter(Number.isFinite);
  const ys = all.flatMap(({ s }) => s.vals).filter(Number.isFinite);
  if (!xs.length || !ys.length) return '';
  const xSt = axisLook(xAx, ctx);
  const ySt = axisLook(yAx, ctx);
  const xFmt = axisFormat(xAx, null, false);
  const yFmt = axisFormat(yAx, all[0].s, false);
  const plot = { ...area };
  const guess = scaleOf(ys, yAx, area.h, ySt.px * STEP_ROOM, { fromZero: true });
  const yLabels = { shown: axisShown(yAx), st: ySt, title: axisTitle(yAx, ctx), width: Math.max(...guess.ticks.map((v) => measure(formatNumber(v, yFmt), ySt))) };
  const xLabels = { shown: axisShown(xAx), st: xSt, title: axisTitle(xAx, ctx) };
  if (!area.inner) {
    const room = roomBeside(yLabels, area, px);
    const halfLast = xLabels.shown ? measure(formatNumber(Math.max(...xs), xFmt), xSt) / 2 : 0;
    const above = roomAbove(yLabels, area, px);
    plot.x += room;
    plot.w -= room + area.gap + halfLast;
    plot.y += above;
    plot.h -= above + roomBelow(xLabels, area, px);
  }
  if (plot.w < 10 || plot.h < 10) return '';
  const xLabelW = Math.max(...xs.map((v) => measure(formatNumber(v, xFmt), xSt)));
  const rx = scaleOf(xs, xAx, plot.w, Math.max(xLabelW * 1.6, xSt.px * 3), { fromZero: true });
  const ry = scaleOf(ys, yAx, plot.h, ySt.px * STEP_ROOM, { fromZero: true });
  const pxOf = (v) => plot.x + ((v - rx.lo) / (rx.hi - rx.lo)) * plot.w;
  const pyOf = (v) => plot.y + plot.h - ((v - ry.lo) / (ry.hi - ry.lo)) * plot.h;
  let out = plotBackground(plot, ctx);
  const yGrid = gridLine(yAx, ctx);
  const xGrid = gridLine(xAx, ctx);
  ry.ticks.forEach((v) => {
    if (yGrid) out += `<line x1="${n2(plot.x)}" x2="${n2(plot.x + plot.w)}" y1="${n2(pyOf(v))}" y2="${n2(pyOf(v))}"${strokeAttr(yGrid, px)}/>`;
    if (yLabels.shown) out += text(plot.x - ySt.px * LABEL_GAP, pyOf(v), formatNumber(v, yFmt), ySt, { anchor: 'end' });
  });
  rx.ticks.forEach((v) => {
    if (xGrid) out += `<line x1="${n2(pxOf(v))}" x2="${n2(pxOf(v))}" y1="${n2(plot.y)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(xGrid, px)}/>`;
    if (xLabels.shown) out += text(pxOf(v), labelLine(xSt, plot), formatNumber(v, xFmt), xSt, { anchor: 'middle' });
  });
  out += titleBeside(yLabels, plot, ctx) + titleBelow(xLabels, plot, ctx);
  const xLine = axisLine(xAx, ctx);
  const yLine = axisLine(yAx, ctx);
  const y0 = pyOf(clamp(0, ry.lo, ry.hi));
  const x0 = pxOf(clamp(0, rx.lo, rx.hi));
  if (xLine) out += `<line x1="${n2(plot.x)}" x2="${n2(plot.x + plot.w)}" y1="${n2(y0)}" y2="${n2(y0)}"${strokeAttr(xLine, px)}/>`;
  if (yLine) out += `<line x1="${n2(x0)}" x2="${n2(x0)}" y1="${n2(plot.y)}" y2="${n2(plot.y + plot.h)}"${strokeAttr(yLine, px)}/>`;
  out += tickMarks(xAx, xLine, y0, rx.ticks.map(pxOf), false, ctx) + tickMarks(yAx, yLine, x0, ry.ticks.map(pyOf), true, ctx);

  const labels = [];
  const sizes = all.flatMap(({ s }) => s.sizes).filter((v) => Number.isFinite(v) && v > 0);
  const maxSize = sizes.length ? Math.max(...sizes) : 1;
  for (const { s, layer } of all) {
    const sx = xsOf(s);
    const pts = s.vals.map((v, i) => [sx[i], v, i]).filter(([x, y]) => Number.isFinite(x) && Number.isFinite(y))
      .map(([x, y, i]) => [pxOf(x), pyOf(y), i]);
    if (layer.kind === 'bubbleChart') {
      const scale = clamp(numOf(layer.group, 'bubbleScale', 100), 0, 300) / 100;
      const maxR = Math.min(plot.w, plot.h) * 0.125 * scale;
      for (const [x, y, i] of pts) {
        const size = s.sizes[i];
        if (!Number.isFinite(size) || size <= 0) continue;
        const rr = Math.sqrt(size / maxSize) * maxR;
        out += `<circle cx="${n2(x)}" cy="${n2(y)}" r="${n2(rr)}" ${fillAttr(ctx.pointPaint(layer, s, i, s.vals.length))}${strokeAttr(s.line, px)}/>`;
      }
    } else {
      const style = valOf(layer.group, 'scatterStyle', 'marker');
      const lineOn = !s.line?.none && (s.line || style === 'lineMarker' || style === 'line' || style === 'smooth' || style === 'smoothMarker');
      if (lineOn && pts.length > 1) out += seriesLine(s, s.smooth ? smoothPath(pts) : `M${pts.map(([x, y]) => `${n2(x)},${n2(y)}`).join(' L')}`, px);
      const mark = markerFor(s, style !== 'line' && style !== 'smooth', px);
      if (mark.symbol !== 'none' && pts.length <= 1000) for (const [x, y] of pts) out += markerSvg(mark.symbol, x, y, mark.size, mark.fill, mark.line, px);
    }
    for (const [x, y, i] of pts) {
      const cfg = labelOf(s, i);
      if (!cfg.show) continue;
      const st = look(cfg.look || {});
      labels.push(text(x + 5 * px, y, labelWords(cfg, { value: s.vals[i], cat: s.cats[i], ser: s.name, format: s.format }), st));
    }
  }
  return out + labels.join('');
}

// ── Radar charts ──

function drawRadar(layer, area, ctx) {
  const { px, measure, text } = ctx;
  const { cat: catAx, val: valAx } = axesOf(layer.group, ctx.plotEl);
  const series = layer.series;
  const cats = series.reduce((best, s) => (s.cats.length > best.length ? s.cats : best), []);
  const count = Math.max(cats.length, ...series.map((s) => s.vals.length), 3);
  const values = series.flatMap((s) => s.vals).filter(Number.isFinite);
  if (!values.length) return '';
  const catSt = axisLook(catAx, ctx);
  const valSt = axisLook(valAx, ctx);
  const names = axisShown(catAx) ? cats : [];
  const catW = Math.min(area.w * 0.25, Math.max(...names.map((c) => measure(c, catSt)), 0));
  const catH = names.length ? catSt.px * LINE + 3.5 * px : 0;
  const r = Math.max(4, Math.min(area.w / 2 - catW - 1.4 * px, area.h / 2 - catH) - area.gap);
  const cx = area.x + area.w / 2;
  const cy = area.y + area.h / 2;
  const range = scaleOf(values, valAx, r, valSt.px * STEP_ROOM, { fromZero: true });
  const radius = (v) => ((clamp(v, range.lo, range.hi) - range.lo) / (range.hi - range.lo)) * r;
  const angle = (i) => -Math.PI / 2 + (i / count) * Math.PI * 2;
  const point = (i, rr) => [cx + rr * Math.cos(angle(i)), cy + rr * Math.sin(angle(i))];
  const poly = (rr) => Array.from({ length: count }, (_, i) => point(i, rr).map(n2).join(',')).join(' ');
  let out = plotBackground({ x: cx - r, y: cy - r, w: 2 * r, h: 2 * r }, ctx);
  const grid = gridLine(valAx, ctx);
  const spokes = gridLine(catAx, ctx) || axisLine(catAx, ctx);
  if (grid) for (const v of range.ticks) if (radius(v) > 0) out += `<polygon points="${poly(radius(v))}" fill="none"${strokeAttr(grid, px)}/>`;
  if (spokes) {
    for (let i = 0; i < count; i += 1) {
      const [x, y] = point(i, r);
      out += `<line x1="${n2(cx)}" y1="${n2(cy)}" x2="${n2(x)}" y2="${n2(y)}"${strokeAttr(spokes, px)}/>`;
    }
  }
  if (axisShown(valAx)) {
    const fmt = axisFormat(valAx, series[0], false);
    for (const v of range.ticks) out += text(cx - valSt.px * 1.1, cy - radius(v), formatNumber(v, fmt), valSt, { anchor: 'end' });
  }
  names.forEach((c, i) => {
    const [x, y] = point(i, r);
    const [cos, sin] = [Math.cos(angle(i)), Math.sin(angle(i))];
    const side = Math.abs(cos) < 0.2 ? 0 : Math.sign(cos);
    const off = side ? 2.2 * px * sin : Math.sign(sin) * (catSt.px * (LINE / 2) + 3.5 * px);
    out += text(x + 3.2 * px * cos, y + off, ctx.clipTo(c, catSt, catW), catSt, { anchor: side > 0 ? 'start' : side < 0 ? 'end' : 'middle' });
  });
  const filled = valOf(layer.group, 'radarStyle') === 'filled';
  for (const s of series) {
    const pts = [];
    s.vals.forEach((v, i) => {
      if (Number.isFinite(v)) pts.push([...point(i, radius(v)), i]);
    });
    if (!pts.length) continue;
    const list = pts.map(([x, y]) => `${n2(x)},${n2(y)}`).join(' ');
    if (filled) out += `<polygon points="${list}" ${fillAttr(s.paint)}${strokeAttr(s.line, px)}/>`;
    else {
      if (!s.line?.none) out += seriesLine(s, `M${list.replace(/ /g, ' L')} Z`, px);
      const mark = markerFor(s, valOf(layer.group, 'radarStyle') === 'marker', px);
      if (mark.symbol !== 'none') for (const [x, y] of pts) out += markerSvg(mark.symbol, x, y, mark.size, mark.fill, mark.line, px);
    }
  }
  return out;
}
