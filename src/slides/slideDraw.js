import { cssColour, hexOf } from './slideColour.js';
import {
  SLIDE_FRAME, reflectionOf, shadowFilter, softEdgeMask, svgEffectFilter, textShadow, turnFrame,
} from './slideDrawEffects.js';
import { drawGeometry } from './slideGeometry.js';
import { PATTERN_DOT, patternPath } from './slidePatterns.js';
import { layoutWarp, warpGuides } from './textWarp.js';

/**
 * A slide model drawn as DOM: one box per item, placed in the slide's own
 * units (points, one per px — the host scales the page). Outlines, fills, lines and arrowheads are inline SVG;
 * words are real HTML text, so they can be selected; pictures are `<img>`s of
 * the file's own bytes (`blob:`).
 *
 * Built with `createElement` / `createElementNS` and `textContent` only — never
 * `innerHTML` — so nothing in the file can become markup. A link is only ever
 * a data attribute (`linkAttr`), which the host opens.
 *
 * `opts`: `{ width, height, mediaUrl(path) → url|null, chartNode(path, w, h,
 * item) → Element|null (`item`: the chart, with its slide's theme), inkStrokes(path) → slideInk's ink|null, fontStack(fonts, script) → CSS font list (`script` a run
 * piece's 'ea' / 'cs', whose face goes first), linkAttr, idPrefix,
 * measure?(text, { size, family, bold, italic }) → px, metrics?({ size,
 * family, bold, italic }) → { ascent, descent }|null, mathNode?(latex,
 * display) → Element|null }` — without `measure` (tests), tab stops fall back
 * to the browser's own tabs, and bent letters take a rough width; without
 * `metrics`, a rough ascent; without `mathNode`, an equation shows its words.
 */

const SVG = 'http://www.w3.org/2000/svg';
const r2 = (n) => Math.round(n * 100) / 100;
const px = (n) => `${r2(n)}px`;

const svgEl = (name, attrs = {}) => {
  const el = document.createElementNS(SVG, name);
  for (const [k, v] of Object.entries(attrs)) if (v !== undefined && v !== null) el.setAttribute(k, String(v));
  return el;
};

const box = (className, item) => {
  const el = document.createElement('div');
  el.className = className;
  el.style.left = px(item.x);
  el.style.top = px(item.y);
  el.style.width = px(Math.max(item.w, 0));
  el.style.height = px(Math.max(item.h, 0));
  if (item.rot) el.style.transform = `rotate(${r2(item.rot)}deg)`;
  return el;
};

const flipTransform = (item) => (item.flipH || item.flipV ? `scale(${item.flipH ? -1 : 1}, ${item.flipV ? -1 : 1})` : '');

// A pattern fill drawn as the mix of its two colours, by how much of the
// pattern is ink (pctN says so; the rest are about half).
function patternMix(fill) {
  const m = /^pct(\d+)$/.exec(fill.preset || '');
  const k = m ? Number(m[1]) / 100 : 0.5;
  const mix = (a, b) => a * k + b * (1 - k);
  return { r: mix(fill.fg.r, fill.bg.r), g: mix(fill.fg.g, fill.bg.g), b: mix(fill.fg.b, fill.bg.b), a: mix(fill.fg.a, fill.bg.a) };
}

/** The solid colour standing for a fill (a gradient's first stop, a pattern's mix), or null. */
export function fillColour(fill) {
  if (!fill) return null;
  if (fill.type === 'solid') return fill.colour;
  if (fill.type === 'gradient') return fill.stops[0]?.colour || null;
  if (fill.type === 'pattern') return patternMix(fill);
  return null;
}

// A pattern fill as an SVG pattern of PowerPoint's own dots, its grid laid
// from the slide's corner (`at`: the box's place on the slide).
function svgPattern(fill, defs, nextId, at) {
  const d = patternPath(fill.preset);
  if (!d) return null;
  const id = nextId('p');
  const size = PATTERN_DOT * 8;
  const offset = (v) => r2(-(((v % size) + size) % size));
  const pattern = svgEl('pattern', { id, patternUnits: 'userSpaceOnUse', width: size, height: size, x: offset(at.x), y: offset(at.y) });
  const ink = (c) => ({ fill: `#${hexOf(c)}`, 'fill-opacity': c.a < 1 ? r2(c.a) : null });
  pattern.append(svgEl('rect', { width: size, height: size, ...ink(fill.bg) }));
  pattern.append(svgEl('path', { d, ...ink(fill.fg), 'shape-rendering': 'crispEdges' }));
  defs.append(pattern);
  return { paint: `url(#${id})`, opacity: 1 };
}

const gradientStops = (grad, stops) => {
  for (const stop of stops) {
    grad.append(svgEl('stop', { offset: r2(stop.pos), 'stop-color': `#${hexOf(stop.colour)}`, 'stop-opacity': r2(stop.colour.a) }));
  }
  return grad;
};

// A rectangle gradient — its colours in nested rectangles, from the focus
// frame (the first stop) out to the box's edges (the last) — as a pattern of
// four wedges, each a straight gradient from the frame to its own edge, and
// the frame itself in the first colour. A shape-following gradient is drawn
// the same way. `box`: the box it is laid over (the drawn outline's).
function rectGradient(fill, box, defs, nextId) {
  const { w, h } = box;
  const f = fill.focus;
  const x0 = f.l * w;
  const y0 = f.t * h;
  const x1 = Math.max(x0, (1 - f.r) * w);
  const y1 = Math.max(y0, (1 - f.b) * h);
  const id = nextId('g');
  const pattern = svgEl('pattern', {
    id, patternUnits: 'userSpaceOnUse', x: r2(box.x), y: r2(box.y), width: r2(Math.max(w, 0.01)), height: r2(Math.max(h, 0.01)),
  });
  const wedges = [
    [`0,0 ${r2(w)},0 ${r2(x1)},${r2(y0)} ${r2(x0)},${r2(y0)}`, [0, y0, 0, 0]],
    [`${r2(w)},0 ${r2(w)},${r2(h)} ${r2(x1)},${r2(y1)} ${r2(x1)},${r2(y0)}`, [x1, 0, w, 0]],
    [`${r2(w)},${r2(h)} 0,${r2(h)} ${r2(x0)},${r2(y1)} ${r2(x1)},${r2(y1)}`, [0, y1, 0, h]],
    [`0,${r2(h)} 0,0 ${r2(x0)},${r2(y0)} ${r2(x0)},${r2(y1)}`, [x0, 0, 0, 0]],
  ];
  for (const [points, [ax, ay, bx, by]] of wedges) {
    const gid = nextId('g');
    defs.append(gradientStops(svgEl('linearGradient', {
      id: gid, gradientUnits: 'userSpaceOnUse', x1: r2(ax), y1: r2(ay), x2: r2(bx), y2: r2(by),
    }), fill.stops));
    // A hair over its edges, so no seam shows between wedges.
    pattern.append(svgEl('polygon', { points, fill: `url(#${gid})`, stroke: `url(#${gid})`, 'stroke-width': 0.5 }));
  }
  const first = fill.stops[0].colour;
  if (x1 > x0 && y1 > y0) {
    pattern.append(svgEl('rect', {
      x: r2(x0), y: r2(y0), width: r2(x1 - x0), height: r2(y1 - y0), fill: `#${hexOf(first)}`, 'fill-opacity': first.a < 1 ? r2(first.a) : null,
    }));
  }
  defs.append(pattern);
  return `url(#${id})`;
}

// An SVG paint for a fill in a w × h box: `{ paint, opacity }` (`paint` a
// colour or `url(#id)`), adding any gradient or pattern to `defs`. `at`:
// the box's place on the slide; `box`: the part a gradient is laid over —
// the drawn outline's own box, as PowerPoint does (a pie's slice).
function svgPaint(fill, w, h, defs, nextId, at = { x: 0, y: 0 }, box = { x: 0, y: 0, w, h }) {
  if (!fill || fill.type === 'none' || fill.type === 'picture' || fill.type === 'group') return { paint: 'none', opacity: 1 };
  if (fill.type === 'pattern') {
    const pattern = svgPattern(fill, defs, nextId, at);
    if (pattern) return pattern;
  }
  if (fill.type === 'gradient' && fill.stops.length > 1 && (fill.kind === 'rect' || fill.kind === 'shape')) {
    return { paint: rectGradient(fill, box, defs, nextId), opacity: 1 };
  }
  if (fill.type === 'gradient' && fill.stops.length > 1) {
    const id = nextId('g');
    let grad;
    if (fill.kind === 'linear') {
      const a = (fill.angle * Math.PI) / 180;
      const cos = Math.cos(a);
      const sin = Math.sin(a);
      if (fill.scaled) {
        const half = (Math.abs(cos) + Math.abs(sin)) / 2;
        grad = svgEl('linearGradient', {
          id, gradientUnits: 'objectBoundingBox',
          x1: r2(0.5 - cos * half), y1: r2(0.5 - sin * half), x2: r2(0.5 + cos * half), y2: r2(0.5 + sin * half),
        });
      } else {
        const half = (Math.abs(box.w * cos) + Math.abs(box.h * sin)) / 2;
        const mx = box.x + box.w / 2;
        const my = box.y + box.h / 2;
        grad = svgEl('linearGradient', {
          id, gradientUnits: 'userSpaceOnUse',
          x1: r2(mx - cos * half), y1: r2(my - sin * half), x2: r2(mx + cos * half), y2: r2(my + sin * half),
        });
      }
    } else {
      // A path gradient (measured on PowerPoint's own drawing):
      // the colours run from the focus out to the circle round the tile — the
      // box, unless `tileRect` moves its sides (Google Slides centres the
      // circle on a corner that way) — an SVG focal point. A true circle,
      // even in a wide box.
      const f = fill.focus;
      const t = fill.tile || { l: 0, t: 0, r: 0, b: 0 };
      const x0 = box.x + t.l * box.w;
      const y0 = box.y + t.t * box.h;
      const x1 = box.x + (1 - t.r) * box.w;
      const y1 = box.y + (1 - t.b) * box.h;
      const r = Math.hypot(x1 - x0, y1 - y0) / 2;
      grad = svgEl('radialGradient', {
        id,
        gradientUnits: 'userSpaceOnUse',
        cx: r2((x0 + x1) / 2),
        cy: r2((y0 + y1) / 2),
        r: r2(Math.max(r, 0.01)),
        fx: r2(box.x + ((f.l + (1 - f.r)) / 2) * box.w),
        fy: r2(box.y + ((f.t + (1 - f.b)) / 2) * box.h),
      });
    }
    defs.append(gradientStops(grad, fill.stops));
    return { paint: `url(#${id})`, opacity: 1 };
  }
  const colour = fillColour(fill);
  if (!colour) return { paint: 'none', opacity: 1 };
  return { paint: `#${hexOf(colour)}`, opacity: colour.a };
}

const ARROW_SIZE = { sm: 2, med: 3, lg: 5 };

// An arrowhead marker for one end of a line.
function arrowMarker(end, colour, defs, nextId, atStart) {
  const id = nextId('m');
  const len = ARROW_SIZE[end.len] || 3;
  const wid = ARROW_SIZE[end.w] || 3;
  const marker = svgEl('marker', {
    id,
    viewBox: `0 0 ${len} ${wid}`,
    markerWidth: len,
    markerHeight: wid,
    markerUnits: 'strokeWidth',
    orient: atStart ? 'auto-start-reverse' : 'auto',
    refY: wid / 2,
    refX: end.type === 'diamond' || end.type === 'oval' ? len / 2 : len * 0.9,
    overflow: 'visible',
  });
  const paint = { fill: colour, stroke: 'none' };
  switch (end.type) {
    case 'oval': marker.append(svgEl('ellipse', { cx: len / 2, cy: wid / 2, rx: len / 2, ry: wid / 2, ...paint })); break;
    case 'diamond': marker.append(svgEl('polygon', { points: `0,${wid / 2} ${len / 2},0 ${len},${wid / 2} ${len / 2},${wid}`, ...paint })); break;
    case 'stealth': marker.append(svgEl('polygon', { points: `0,0 ${len},${wid / 2} 0,${wid} ${len * 0.35},${wid / 2}`, ...paint })); break;
    case 'arrow':
      marker.append(svgEl('polyline', {
        points: `0,0 ${len},${wid / 2} 0,${wid}`, fill: 'none', stroke: colour, 'stroke-width': 1, 'stroke-linejoin': 'round',
      }));
      break;
    default: marker.append(svgEl('polygon', { points: `0,0 ${len},${wid / 2} 0,${wid}`, ...paint }));
  }
  defs.append(marker);
  return `url(#${id})`;
}

const SHADE = { darken: ['#000', 0.4], darkenLess: ['#000', 0.2], lighten: ['#fff', 0.4], lightenLess: ['#fff', 0.2] };

// A compound line's gaps as a mask over its stroke: a double line's middle
// third, a triple line's two gaps; a thick-and-thin line's one gap (drawn in
// the middle).
function compoundMask(d, line, w, h, defs, nextId) {
  const gaps = {
    dbl: [['black', line.width / 3]],
    tri: [['black', (line.width * 3) / 5], ['white', line.width / 5]],
    thickThin: [['black', line.width / 4]],
    thinThick: [['black', line.width / 4]],
  }[line.compound];
  if (!gaps) return null;
  const id = nextId('k');
  const pad = line.width * 2 + 2;
  const mask = svgEl('mask', { id, maskUnits: 'userSpaceOnUse', x: r2(-pad), y: r2(-pad), width: r2(w + 2 * pad), height: r2(h + 2 * pad) });
  const stroke = (colour, width) => svgEl('path', {
    d, fill: 'none', stroke: colour, 'stroke-width': r2(width), 'stroke-linecap': line.cap, 'stroke-linejoin': line.join,
    'stroke-dasharray': line.dash ? line.dash.map((g) => r2(g * line.width)).join(' ') : null,
  });
  mask.append(stroke('white', line.width));
  for (const [colour, width] of gaps) mask.append(stroke(colour, width));
  defs.append(mask);
  return `url(#${id})`;
}

// The outline, fill, shading and line of a shape, as one SVG. `frame`: the
// box's frame on the slide (slideDrawEffects.js), `at` its place there.
function shapeSvg(item, drawn, opts, nextId, {
  fill = item.fill, line = item.line, effects = null, frame = SLIDE_FRAME, at = { x: 0, y: 0 },
} = {}) {
  const w = Math.max(item.w, 0);
  const h = Math.max(item.h, 0);
  // No viewBox: the box is already in px, and a flat line's 0-wide box would
  // scale everything in it to nothing. At least 1 px: the browser rounds a
  // smaller box to 0, and an svg of size 0 is not drawn at all.
  const svg = svgEl('svg', {
    class: 'sd-svg', width: r2(Math.max(w, 1)), height: r2(Math.max(h, 1)),
    overflow: 'visible', 'aria-hidden': 'true', focusable: 'false',
  });
  const flip = flipTransform(item);
  if (flip) svg.style.transform = flip;
  const defs = svgEl('defs');
  const paint = svgPaint(fill, w, h, defs, nextId, at, drawn.box);
  const stroke = line ? svgPaint(line.fill, w, h, defs, nextId, at) : null;
  const strokeColour = line ? fillColour(line.fill) : null;
  // Glow, an inner shadow and soft edges: one filter over the whole drawing.
  const own = turnFrame(SLIDE_FRAME, 0, item.flipH, item.flipV);
  const filter = svgEffectFilter(effects, {
    w, h, reach: line ? line.width : 0, frame: turnFrame(frame, 0, item.flipH, item.flipV), own,
  }, defs, nextId);
  const into = filter ? svgEl('g', { filter }) : svg;
  if (filter) svg.append(into);
  for (const p of drawn.paths) {
    const filled = p.filled && paint.paint !== 'none';
    const stroked = p.stroked && stroke && stroke.paint !== 'none';
    if (!filled && !stroked) continue;
    if (filled) {
      into.append(svgEl('path', { d: p.d, fill: paint.paint, 'fill-opacity': paint.opacity < 1 ? r2(paint.opacity) : null, stroke: 'none' }));
      const shade = p.shade && SHADE[p.shade];
      if (shade) into.append(svgEl('path', { d: p.d, fill: shade[0], 'fill-opacity': shade[1], stroke: 'none' }));
    }
    if (stroked) {
      const el = svgEl('path', {
        d: p.d,
        fill: 'none',
        stroke: stroke.paint,
        'stroke-opacity': stroke.opacity < 1 ? r2(stroke.opacity) : null,
        'stroke-width': r2(line.width),
        'stroke-linecap': line.cap,
        'stroke-linejoin': line.join,
        'stroke-dasharray': line.dash ? line.dash.map((d) => r2(d * line.width)).join(' ') : null,
      });
      const open = !/Z\s*$/.test(p.d);
      if (open && strokeColour && line.head) el.setAttribute('marker-start', arrowMarker(line.head, `#${hexOf(strokeColour)}`, defs, nextId, true));
      if (open && strokeColour && line.tail) el.setAttribute('marker-end', arrowMarker(line.tail, `#${hexOf(strokeColour)}`, defs, nextId, false));
      const mask = line.compound ? compoundMask(p.d, line, w, h, defs, nextId) : null;
      if (mask) el.setAttribute('mask', mask);
      into.append(el);
    }
  }
  if (filter && !into.childNodes.length) into.remove();
  if (defs.childNodes.length) svg.prepend(defs);
  return [...svg.childNodes].some((n) => n.localName !== 'defs') ? svg : null;
}

const r3 = (n) => Math.round(n * 1000) / 1000;
const LUMA = '0.3 0.59 0.11 0 0';

// The SVG filter recolouring a picture — greyscale, duotone, brightness and
// contrast, black and white, in the file's order — added to `defs`; its
// `url(#…)`, or null.
function recolourFilter(steps, defs, nextId) {
  if (!steps?.length) return null;
  const id = nextId('r');
  const filter = svgEl('filter', { id, 'color-interpolation-filters': 'sRGB' });
  const grey = () => filter.append(svgEl('feColorMatrix', { type: 'matrix', values: `${LUMA} ${LUMA} ${LUMA} 0 0 0 1 0` }));
  const transfer = (attrsOf) => {
    const t = svgEl('feComponentTransfer');
    for (const ch of ['r', 'g', 'b']) t.append(svgEl(`feFunc${ch.toUpperCase()}`, attrsOf(ch)));
    filter.append(t);
  };
  for (const step of steps) {
    if (step.kind === 'grayscale') grey();
    else if (step.kind === 'duotone') {
      grey();
      transfer((ch) => ({ type: 'table', tableValues: `${r3(step.dark[ch] / 255)} ${r3(step.light[ch] / 255)}` }));
    } else if (step.kind === 'lum') {
      const k = step.contrast >= 0 ? 1 / Math.max(0.01, 1 - step.contrast) : 1 + step.contrast;
      transfer(() => ({ type: 'linear', slope: r3(k), intercept: r3(0.5 - 0.5 * k + step.bright) }));
    } else if (step.kind === 'biLevel') {
      grey();
      const values = Array.from({ length: 100 }, (_, i) => (i / 100 < step.thresh ? 0 : 1)).join(' ');
      transfer(() => ({ type: 'discrete', tableValues: values }));
    }
  }
  if (!filter.childNodes.length) return null;
  defs.append(filter);
  return `url(#${id})`;
}

const TILE_X = { tl: 0, l: 0, bl: 0, tr: 1, r: 1, br: 1 };
const TILE_Y = { tl: 0, t: 0, tr: 0, bl: 1, b: 1, br: 1 };

// A tiled picture fill as an SVG pattern: each tile the picture's own size
// times the file's scale, laid from the corner `align` names, mirrored every
// other tile when the file flips them. Null when the size is unknown.
function tilePattern(fill, size, w, h, url, defs, nextId) {
  const t = fill.tile;
  const tw = size.w * t.sx;
  const th = size.h * t.sy;
  if (!(tw > 0.5 && th > 0.5)) return null;
  const flipX = /x/.test(t.flip);
  const flipY = /y/.test(t.flip);
  const id = nextId('t');
  const pattern = svgEl('pattern', {
    id, patternUnits: 'userSpaceOnUse',
    width: r2(tw * (flipX ? 2 : 1)), height: r2(th * (flipY ? 2 : 1)),
    x: r2((TILE_X[t.align] ?? 0.5) * (w - tw) + t.tx), y: r2((TILE_Y[t.align] ?? 0.5) * (h - th) + t.ty),
  });
  for (const [mx, my] of [[0, 0], [1, 0], [0, 1], [1, 1]]) {
    if ((mx && !flipX) || (my && !flipY)) continue;
    pattern.append(svgEl('image', {
      href: url, width: r2(tw), height: r2(th), preserveAspectRatio: 'none',
      transform: mx || my ? `translate(${r2(mx ? 2 * tw : 0)} ${r2(my ? 2 * th : 0)}) scale(${mx ? -1 : 1} ${my ? -1 : 1})` : null,
    }));
  }
  defs.append(pattern);
  return `url(#${id})`;
}

// The frame a stretched picture fills inside its w × h box: the box with the
// file's shares taken off each side (a negative share reaches past it).
function stretchFrame(fill, w, h) {
  const s = fill.stretch || { l: 0, t: 0, r: 0, b: 0 };
  return { x: s.l * w, y: s.t * h, w: Math.max(0.001, w * (1 - s.l - s.r)), h: Math.max(0.001, h * (1 - s.t - s.b)) };
}

const isRectangle = (drawn) => drawn.paths.length === 1 && /^M0 0 L[\d.]+ 0 L[\d.]+ [\d.]+ L0 [\d.]+ Z$/.test(drawn.paths[0].d);

// The grey "can't be shown" box. One standing in for a picture with alt text
// still says what the picture shows.
function missingBox(alt = '') {
  const missing = document.createElement('div');
  missing.className = 'doc-missing';
  if (alt) {
    missing.setAttribute('role', 'img');
    missing.setAttribute('aria-label', alt);
  }
  return missing;
}

// A picture drawn in SVG — tiled, or recoloured — cut to its outline. With
// alt text it is an image to a screen reader; without, it is left out.
function pictureSvg(item, fill, drawn, url, opts, nextId, alt = '') {
  const w = Math.max(item.w, 0);
  const h = Math.max(item.h, 0);
  const svg = svgEl('svg', {
    class: 'sd-svg is-clipped', width: r2(Math.max(w, 1)), height: r2(Math.max(h, 1)), focusable: 'false',
    ...(alt ? { role: 'img', 'aria-label': alt } : { 'aria-hidden': 'true' }),
  });
  const flip = flipTransform(item);
  if (flip) svg.style.transform = flip;
  const defs = svgEl('defs');
  svg.append(defs);
  const recolour = recolourFilter(fill.recolour, defs, nextId);
  const holder = svgEl('g', { filter: recolour, opacity: fill.alpha < 1 ? r2(fill.alpha) : null });
  svg.append(holder);
  const outline = drawn.paths.filter((p) => p.filled).map((p) => p.d).join(' ')
    || `M0 0 L${r2(w)} 0 L${r2(w)} ${r2(h)} L0 ${r2(h)} Z`;
  const size = fill.tile && fill.media ? opts.mediaSize?.(fill.media) : null;
  const tiles = size ? tilePattern(fill, size, w, h, url, defs, nextId) : null;
  if (tiles) {
    holder.append(svgEl('path', { d: outline, fill: tiles }));
    return svg;
  }
  const frame = stretchFrame(fill, w, h);
  const { l, t, r, b } = fill.crop;
  const W = frame.w / Math.max(0.001, 1 - l - r);
  const H = frame.h / Math.max(0.001, 1 - t - b);
  let clip = null;
  if (!isRectangle(drawn)) {
    clip = nextId('c');
    const clipPath = svgEl('clipPath', { id: clip });
    clipPath.append(svgEl('path', { d: outline }));
    defs.append(clipPath);
  }
  holder.append(svgEl('image', {
    href: url, x: r2(frame.x - l * W), y: r2(frame.y - t * H), width: r2(W), height: r2(H), preserveAspectRatio: 'none',
    'clip-path': clip ? `url(#${clip})` : null,
  }));
  return svg;
}

// A picture (or a picture fill) cut to its outline and cropped as the file
// says; tiled or recoloured ones are drawn in SVG. `alt`: what it shows, for
// a screen reader ('' for a fill, a decorative picture or one with no alt
// text, which a screen reader then skips).
function pictureLayer(item, fill, drawn, opts, nextId, alt = '') {
  const url = fill.media ? opts.mediaUrl(fill.media) : null;
  if (!url) return missingBox(alt);
  if ((fill.tile && opts.mediaSize?.(fill.media)) || fill.recolour?.length) return pictureSvg(item, fill, drawn, url, opts, nextId, alt);
  const layer = document.createElement('div');
  layer.className = 'sd-pic';
  const flip = flipTransform(item);
  if (flip) layer.style.transform = flip;
  if (!isRectangle(drawn)) {
    const outline = drawn.paths.filter((p) => p.filled).map((p) => p.d).join(' ');
    if (outline) layer.style.clipPath = `path('${outline}')`;
  }
  const img = document.createElement('img');
  img.alt = alt;
  img.draggable = false;
  img.src = url;
  const frame = stretchFrame(fill, item.w, item.h);
  const { l, t, r, b } = fill.crop;
  const W = frame.w / Math.max(0.001, 1 - l - r);
  const H = frame.h / Math.max(0.001, 1 - t - b);
  img.style.left = px(frame.x - l * W);
  img.style.top = px(frame.y - t * H);
  img.style.width = px(W);
  img.style.height = px(H);
  if (fill.alpha < 1) img.style.opacity = String(r2(fill.alpha));
  layer.append(img);
  return layer;
}

const ANCHOR = { t: 'flex-start', ctr: 'center', b: 'flex-end', just: 'flex-start', dist: 'flex-start' };
const SELF = { left: 'flex-start', center: 'center', right: 'flex-end', justify: 'flex-start' };
// Text-align in a vertical writing mode runs along the line: logical ends.
const LOGICAL = { left: 'start', right: 'end', center: 'center', justify: 'justify' };

const lineHeight = (spacing, reduce) => (spacing.pts !== undefined
  ? px(spacing.pts)
  : String(r2(Math.max(0.1, spacing.pct - reduce) * 1.2)));

const gap = (spacing, size) => (spacing.pts !== undefined ? spacing.pts : spacing.pct * size * 1.2);

// The underline styles a file can name, as CSS line styles.
const UNDERLINE = {
  sng: 'solid', heavy: 'solid', words: 'solid', dbl: 'double',
  dotted: 'dotted', dottedHeavy: 'dotted',
  dash: 'dashed', dashHeavy: 'dashed', dashLong: 'dashed', dashLongHeavy: 'dashed',
  dotDash: 'dashed', dotDashHeavy: 'dashed', dotDotDash: 'dashed', dotDotDashHeavy: 'dashed',
  wavy: 'wavy', wavyHeavy: 'wavy', wavyDbl: 'wavy',
};

const WORD_JOINER = String.fromCharCode(0x2060);
const ZERO_WIDTH_SPACE = String.fromCharCode(0x200b);

// Super / subscript letters are drawn at two thirds of their size.
const SCRIPT_SIZE = 2 / 3;

// A gradient fill as a CSS gradient (for gradient-filled words).
function cssGradient(fill) {
  const stops = fill.stops.map((s) => `${cssColour(s.colour)} ${r2(s.pos * 100)}%`).join(', ');
  return fill.kind === 'linear' ? `linear-gradient(${r2(fill.angle + 90)}deg, ${stops})` : `radial-gradient(circle, ${stops})`;
}

// A run's look on a span: face, size, weight, colour, lines, spacing, …
function styleRun(span, run, scale, opts) {
  const script = run.baseline ? SCRIPT_SIZE : 1;
  span.style.fontSize = px(run.size * scale * script);
  const family = opts.fontStack(run.fonts, run.script);
  if (family) span.style.fontFamily = family;
  if (run.lang) span.lang = run.lang;
  if (run.bold) span.style.fontWeight = '700';
  if (run.italic) span.style.fontStyle = 'italic';
  if (run.underline) {
    span.style.textDecorationLine = 'underline';
    span.style.textDecorationStyle = UNDERLINE[run.underline] || 'solid';
    if (/Heavy|heavy/.test(run.underline)) span.style.textDecorationThickness = '0.1em';
    if (run.underlineColour) span.style.textDecorationColor = cssColour(run.underlineColour);
  }
  if (run.fill) {
    span.style.backgroundImage = cssGradient(run.fill);
    span.style.webkitBackgroundClip = 'text';
    span.style.backgroundClip = 'text';
    span.style.color = 'transparent';
  } else {
    span.style.color = run.noFill ? 'transparent' : (run.colour ? cssColour(run.colour) : '#000');
  }
  if (run.outline) {
    const c = fillColour(run.outline.fill);
    if (c) span.style.webkitTextStroke = `${px(run.outline.width * scale)} ${cssColour(c)}`;
  }
  if (run.highlight) span.style.backgroundColor = cssColour(run.highlight);
  if (run.shadow) span.style.textShadow = textShadow(run.shadow, SLIDE_FRAME) || 'none';
  if (run.spacing) span.style.letterSpacing = px(run.spacing * scale);
  if (run.kern && run.size < run.kern) span.style.fontKerning = 'none';
  if (run.caps === 'all') span.style.textTransform = 'uppercase';
  else if (run.caps === 'small') span.style.fontVariantCaps = 'small-caps';
  if (run.baseline) {
    span.style.position = 'relative';
    span.style.top = px(-run.baseline * run.size * scale);
  }
}

// The span for a run's words — with an inner span for a strike, so its line
// and the underline keep their own styles.
function runSpan(run, text, scale, opts) {
  const span = document.createElement('span');
  styleRun(span, run, scale, opts);
  if (run.strike) {
    const inner = document.createElement('span');
    inner.textContent = text;
    inner.style.textDecorationLine = 'line-through';
    if (run.strike === 'dblStrike') inner.style.textDecorationStyle = 'double';
    span.append(inner);
  } else {
    span.textContent = text;
  }
  if (run.link && opts.linkAttr) span.setAttribute(opts.linkAttr, run.link);
  return span;
}

// KaTeX draws its maths at 1.21 times the size around it.
const KATEX_EM = 1.21;

// An equation, drawn by KaTeX (`mathNode`) at its run's size and colour — or
// its words when it can't be drawn.
function mathSpan(run, scale, opts) {
  const node = opts.mathNode?.(run.latex, run.display) || null;
  if (!node) return runSpan({ ...run, kind: 'text' }, run.text, scale, opts);
  const span = document.createElement('span');
  span.className = 'sd-math';
  span.style.fontSize = px((run.size * scale) / KATEX_EM);
  span.style.color = run.colour ? cssColour(run.colour) : '#000';
  span.append(node);
  return span;
}

// A run's width in px, or null when there is no measurer.
function runWidth(run, text, scale, opts) {
  if (!opts.measure || !text) return text ? null : 0;
  const size = run.size * scale * (run.baseline ? SCRIPT_SIZE : 1);
  const shown = run.caps === 'all' ? text.toUpperCase() : text;
  const w = opts.measure(shown, { size, family: opts.fontStack(run.fonts, run.script), bold: run.bold, italic: run.italic });
  return w === null || w === undefined ? null : w + (run.spacing || 0) * scale * [...shown].length;
}

const nextDefaultStop = (x, defTab) => (Math.floor(x / defTab + 1e-6) + 1) * defTab;

// The tab stop after `x`: the paragraph's own first, then the default ones.
function nextStop(x, para) {
  const own = para.tabs.find((t) => t.pos > x + 0.5);
  if (own) return own;
  return { pos: nextDefaultStop(x, para.defTab), align: 'left' };
}

// A paragraph's bullet as an inline box — hanging out by the first-line
// indent, pushed to the next tab stop when it is wider (PowerPoint's way).
function bulletBox(para, scale, opts) {
  const b = para.bullet;
  const el = document.createElement('span');
  el.className = 'sd-bullet';
  const size = b.size * scale;
  if (b.kind === 'picture') {
    const url = opts.mediaUrl(b.media);
    if (url) {
      const img = document.createElement('img');
      img.alt = '';
      img.draggable = false;
      img.src = url;
      img.style.height = px(size);
      img.style.width = 'auto';
      img.style.verticalAlign = px(-size * 0.15);
      el.append(img);
    }
  } else {
    el.textContent = b.text;
    el.style.fontSize = px(size);
    const family = opts.fontStack(b.fonts);
    if (family) el.style.fontFamily = family;
    if (b.bold) el.style.fontWeight = '700';
    el.style.color = b.colour ? cssColour(b.colour) : '#000';
  }
  const start = para.marL + para.indent;
  const hang = -para.indent;
  const measured = b.kind === 'picture' ? size : (opts.measure
    ? opts.measure(b.text, { size, family: opts.fontStack(b.fonts), bold: b.bold, italic: false })
    : null);
  let width;
  if (measured === null || measured === undefined) width = Math.max(hang, 0);
  else if (hang > 0 && measured <= hang) width = hang;
  else width = nextStop(start + measured, para).pos - start;
  if (b.kind !== 'picture' && measured !== null && measured !== undefined) {
    // Plain text with a measured gap after it: no line break can fall
    // between it and the first word, which stays beside it as in PowerPoint.
    el.classList.add('is-text');
    // (Its gap on the words' side: the left in a right-to-left paragraph.)
    if (width > measured) el.style[para.rtl ? 'marginLeft' : 'marginRight'] = px(width - measured);
  } else if (width > 0) {
    el.style.minWidth = px(width);
  }
  return { el, end: start + Math.max(width, measured || 0) };
}

// The width of the words from `runs[i]` (text after `from`) up to the next
// tab or line break — what a right, centre or decimal stop lines up.
function followingWidth(runs, i, from, scale, opts, decimal) {
  let width = 0;
  for (let k = i; k < runs.length; k += 1) {
    const run = runs[k];
    if (run.kind === 'br') break;
    if (run.kind === 'math') return null;
    const text = k === i ? run.text.slice(from) : run.text;
    const cut = text.indexOf('\t');
    const piece = cut >= 0 ? text.slice(0, cut) : text;
    const dot = decimal ? piece.indexOf('.') : -1;
    const w = runWidth(run, dot >= 0 ? piece.slice(0, dot) : piece, scale, opts);
    if (w === null) return null;
    width += w;
    if (cut >= 0 || dot >= 0) break;
  }
  return width;
}

// A paragraph's runs, with each tab drawn as a gap to its stop when the text
// can be measured (else the browser's own tab, a default stop wide).
function appendRuns(p, para, scale, opts, startX) {
  let x = startX;
  let measuring = Boolean(opts.measure);
  const hasTab = para.runs.some((r) => r.kind === 'text' && r.text.includes('\t'));
  if (hasTab && !measuring) p.style.tabSize = px(para.defTab);
  para.runs.forEach((run, i) => {
    if (run.kind === 'br') {
      p.append(document.createElement('br'));
      x = para.marL;
      return;
    }
    if (run.kind === 'math') {
      // Its width is the browser's: tabs after it fall back to the browser's own.
      p.append(mathSpan(run, scale, opts));
      measuring = false;
      return;
    }
    if (!hasTab || !measuring || !run.text.includes('\t')) {
      p.append(runSpan(run, run.text, scale, opts));
      if (measuring) {
        const w = runWidth(run, run.text, scale, opts);
        if (w === null) measuring = false;
        else x += w;
      }
      return;
    }
    const pieces = run.text.split('\t');
    let offset = 0;
    pieces.forEach((piece, k) => {
      if (k > 0) {
        offset += 1;
        const stop = nextStop(x, para);
        let lead = 0;
        if (stop.align !== 'left') {
          const follow = followingWidth(para.runs, i, offset, scale, opts, stop.align === 'decimal');
          if (follow !== null) lead = stop.align === 'center' ? follow / 2 : follow;
        }
        const space = Math.max(0, stop.pos - x - lead);
        const tab = document.createElement('span');
        tab.className = 'sd-tab';
        tab.style.width = px(space);
        p.append(tab);
        x += space;
      }
      if (piece) {
        p.append(runSpan(run, piece, scale, opts));
        const w = runWidth(run, piece, scale, opts);
        if (w !== null) x += w;
      }
      offset += piece.length;
    });
  });
}

const VERTICAL_MODES = {
  eaVert: ['vertical-rl', null],
  mongolianVert: ['vertical-lr', null],
  wordArtVert: ['vertical-lr', 'upright'],
  wordArtVertRtl: ['vertical-rl', 'upright'],
};

// A shape's words, in the text box its outline gives, less the insets.
function textLayer(item, text, drawn, opts) {
  const tb = drawn.text;
  // WordArt's bent words: each letter placed on (or into) the bend, which
  // spans the whole text box, margins and all (PowerPoint's way).
  const bent = text.warp ? warpGuides(text.warp, Math.max(0, tb.r - tb.l), Math.max(0, tb.b - tb.t)) : null;
  const insets = bent ? { l: 0, t: 0, r: 0, b: 0 } : text.insets;
  let left = tb.l + insets.l;
  let top = tb.t + insets.t;
  let w = tb.r - tb.l - insets.l - insets.r;
  let h = tb.b - tb.t - insets.t - insets.b;
  // A box smaller than its insets keeps its words on the box's middle.
  if (w < 0) {
    left += w / 2;
    w = 0;
  }
  if (h < 0) {
    top += h / 2;
    h = 0;
  }
  const el = document.createElement('div');
  el.className = 'sd-text';
  const turns = [];
  // Sideways text lays out in the turned box, then turns into place.
  if (!bent && (text.vert === 'vert' || text.vert === 'vert270')) {
    el.style.left = px(left + (w - h) / 2);
    el.style.top = px(top + (h - w) / 2);
    el.style.width = px(h);
    el.style.height = px(w);
    turns.push(text.vert === 'vert' ? 90 : -90);
  } else {
    el.style.left = px(left);
    el.style.top = px(top);
    el.style.width = px(w);
    el.style.height = px(h);
  }
  const mode = bent ? null : VERTICAL_MODES[text.vert];
  if (mode) {
    el.style.writingMode = mode[0];
    if (mode[1]) el.style.textOrientation = mode[1];
  }
  if (text.rot) turns.push(text.rot);
  if (text.upright && item.rot) turns.push(-item.rot);
  if (item.flipV) turns.push(180);
  const turn = turns.reduce((a, b) => a + b, 0) % 360;
  if (turn) el.style.transform = `rotate(${r2(turn)}deg)`;
  el.style.justifyContent = ANCHOR[text.anchor] || 'flex-start';

  const scale = text.autofit.kind === 'norm' ? text.autofit.scale : 1;
  const reduce = text.autofit.kind === 'norm' ? text.autofit.lineReduce : 0;
  if (bent) {
    el.classList.add('sd-warp');
    drawWarp(el, text, bent, scale, opts);
    return el;
  }
  // Columns, or a block centred as one (`anchorCtr`), hold the paragraphs.
  let holder = el;
  if (text.columns.count > 1) {
    holder = document.createElement('div');
    holder.className = 'sd-cols';
    holder.style.columnCount = String(text.columns.count);
    holder.style.columnGap = px(text.columns.gap);
    el.append(holder);
  } else if (text.anchorCtr) {
    holder = document.createElement('div');
    holder.className = 'sd-block';
    el.append(holder);
  }
  // Shrink on overflow is drawn at the size the file saved, never worked out
  // again: PowerPoint itself draws a box with no saved size at full size,
  // spilling (LibreOffice's TextFittingStored deck).
  fillParagraphs(holder, el, text, { scale, reduce, mode }, opts);
  return el;
}

// A bent text's letters, one span each (still words to select and copy), on
// the places textWarp.js gives them. A letter's box runs from the top of its
// font's ascent to the bottom of its descent — its line height exactly, so
// its baseline sits where the place expects it.
function drawWarp(el, text, guides, scale, opts) {
  const lines = [];
  for (const para of text.paras) {
    let line = { align: para.align, glyphs: [] };
    lines.push(line);
    for (const run of para.runs) {
      if (run.kind === 'br') {
        line = { align: para.align, glyphs: [] };
        lines.push(line);
        continue;
      }
      const plain = { ...run, kind: 'text', baseline: 0 };
      const size = run.size * scale;
      const family = opts.fontStack(run.fonts, run.script);
      const words = run.text.replace(/\t/g, ' ');
      const metrics = opts.metrics?.({ size, family, bold: run.bold, italic: run.italic, text: words.trim() }) || null;
      // How far the line's letters reach (a stretched bend fills that).
      if (words.trim() && Number.isFinite(metrics?.inkAscent)) {
        line.ink = {
          a: Math.max(line.ink?.a ?? -Infinity, metrics.inkAscent),
          d: Math.max(line.ink?.d ?? -Infinity, metrics.inkDescent),
        };
      }
      for (const ch of Array.from(words)) {
        const w = runWidth(plain, ch, scale, opts);
        line.glyphs.push({
          run: plain,
          ch,
          w: w ?? size * 0.55,
          a: metrics?.ascent ?? size * 0.8,
          d: metrics?.descent ?? size * 0.2,
        });
      }
    }
  }
  const placed = layoutWarp(guides, lines);
  lines.forEach((line, i) => {
    // (A break between lines: copied words keep their lines.)
    if (i > 0) el.append(document.createElement('br'));
    line.glyphs.forEach((g, k) => {
      const m = placed[i][k];
      if (!m) return;
      const span = runSpan(g.run, g.ch, scale, opts);
      span.classList.add('sd-glyph');
      span.style.lineHeight = px(g.a + g.d);
      span.style.transform = `matrix(${m.join(', ')})`;
      el.append(span);
    });
  });
}

// A text box's paragraphs, at a font scale and a line-spacing reduction (the
// reduction takes the space between paragraphs down with it). Space above the
// first and below the last is left out, as PowerPoint does.
function fillParagraphs(holder, el, text, { scale, reduce, mode }, opts) {
  text.paras.forEach((para, i) => {
    const p = document.createElement('div');
    p.className = 'sd-p';
    p.style.textAlign = mode ? LOGICAL[para.align] : para.align;
    if (para.rtl) p.dir = 'rtl';
    const firstSize = (para.runs.find((r) => r.kind === 'text' || r.kind === 'math')?.size ?? para.endSize) * scale;
    // The paragraph's own size and face set its line's least height (not the
    // page's): a second face's different ascent would make every line taller.
    p.style.fontSize = px(firstSize);
    const firstRun = para.runs.find((r) => r.kind === 'text' || r.kind === 'math');
    const firstFamily = firstRun ? opts.fontStack(firstRun.fonts, firstRun.script) : null;
    if (firstFamily) p.style.fontFamily = firstFamily;
    p.style.lineHeight = lineHeight(para.lineSpacing, reduce);
    const before = gap(para.before, firstSize);
    const after = gap(para.after, firstSize);
    if (before && i > 0) p.style.marginTop = px(before);
    if (after && i < text.paras.length - 1) p.style.marginBottom = px(after);
    if (para.marL) p.style[para.rtl ? 'paddingRight' : 'paddingLeft'] = px(para.marL);
    if (para.indent) p.style.textIndent = px(para.indent);
    if (!text.wrap) {
      p.classList.add('is-nowrap');
      if (holder === el) p.style.alignSelf = SELF[para.align] || 'flex-start';
    }
    let x = para.marL + para.indent;
    if (para.bullet) {
      const bullet = bulletBox(para, scale, opts);
      p.append(bullet.el);
      // A word joiner: the first word stays beside its bullet, broken there if
      // it is too long, as PowerPoint does — never moved under it.
      p.append(document.createTextNode(WORD_JOINER));
      x = bullet.end;
    }
    if (para.runs.some((r) => r.kind === 'text' || r.kind === 'math')) {
      appendRuns(p, para, scale, opts, x);
    } else {
      // An empty paragraph still takes a line of its own size.
      const blank = document.createElement('span');
      blank.textContent = ZERO_WIDTH_SPACE;
      blank.style.fontSize = px(para.endSize * scale);
      p.append(blank);
    }
    holder.append(p);
  });
}

// A fill as CSS background settings (a table cell's): `{ color?, image?, size? }`.
function cssBackground(fill, opts) {
  if (!fill || fill.type === 'none' || fill.type === 'group') return {};
  if (fill.type === 'gradient' && fill.stops.length > 1) return { image: cssGradient(fill) };
  if (fill.type === 'picture') {
    const url = fill.media ? opts.mediaUrl(fill.media) : null;
    return url ? { image: `url("${url}")`, size: '100% 100%' } : {};
  }
  const colour = fillColour(fill);
  return colour ? { color: cssColour(colour) } : {};
}

function applyBackground(el, fill, opts) {
  const bg = cssBackground(fill, opts);
  if (bg.color) el.style.backgroundColor = bg.color;
  if (bg.image) el.style.backgroundImage = bg.image;
  if (bg.size) el.style.backgroundSize = bg.size;
}

// A line's strokes across its width: one, or a compound line's two or three,
// each `{ offset, width }` from the line's middle.
function strokesOf(line) {
  const w = line.width;
  switch (line.compound) {
    case 'dbl': return [{ offset: -w / 3, width: w / 3 }, { offset: w / 3, width: w / 3 }];
    case 'thickThin': return [{ offset: -w / 4, width: w / 2 }, { offset: (3 * w) / 8, width: w / 4 }];
    case 'thinThick': return [{ offset: (-3 * w) / 8, width: w / 4 }, { offset: w / 4, width: w / 2 }];
    case 'tri': return [-1, 0, 1].map((k) => ({ offset: (k * 2 * w) / 5, width: w / 5 }));
    default: return [{ offset: 0, width: w }];
  }
}

// A table rule or diagonal as SVG lines (coordinates may be percentages).
// (At least 1 px across: the browser draws nothing in an svg of size 0.)
function ruleSvg(line, ends, width = '100%', height = '100%') {
  const svg = svgEl('svg', { class: 'sd-svg', width, height, overflow: 'visible', 'aria-hidden': 'true', focusable: 'false' });
  const colour = fillColour(line.fill);
  if (!colour) return null;
  for (const s of strokesOf(line)) {
    for (const [x1, y1, x2, y2] of ends(s.offset)) {
      svg.append(svgEl('line', {
        x1, y1, x2, y2,
        stroke: `#${hexOf(colour)}`,
        'stroke-opacity': colour.a < 1 ? r2(colour.a) : null,
        'stroke-width': r2(s.width),
        'stroke-linecap': line.dash ? 'butt' : 'square',
        'stroke-dasharray': line.dash ? line.dash.map((d) => r2(d * line.width)).join(' ') : null,
      }));
    }
  }
  return svg;
}

const VERTICAL_CELL = { vert: ['vertical-rl', 0], vert270: ['vertical-rl', 180], eaVert: ['vertical-rl', 0], wordArtVert: ['vertical-lr', 0] };

// A table as a grid: fixed columns, rows at least their saved height that
// grow with their words; rules drawn over the cells, each once.
function drawTable(item, opts) {
  const el = box('sd-item', item);
  const grid = document.createElement('div');
  grid.className = 'sd-table';
  grid.style.gridTemplateColumns = item.cols.map(px).join(' ');
  grid.style.gridTemplateRows = item.rows.map((h) => `minmax(${px(h)}, auto)`).join(' ');
  if (item.background) applyBackground(grid, item.background, opts);
  const nRows = item.rows.length;
  const nCols = item.cols.length;
  const area = (row, col, rowSpan = 1, colSpan = 1) => ({ gridRow: `${row + 1} / span ${rowSpan}`, gridColumn: `${col + 1} / span ${colSpan}` });
  for (const cell of item.cells) {
    const td = document.createElement('div');
    td.className = 'sd-cell';
    Object.assign(td.style, area(cell.row, cell.col, cell.rowSpan, cell.colSpan));
    applyBackground(td, cell.fill, opts);
    if (cell.text) {
      const { insets } = cell.text;
      const vertical = VERTICAL_CELL[cell.text.vert];
      // Sideways words don't size the row (PowerPoint saved its height).
      const holder = vertical ? document.createElement('div') : td;
      if (vertical) {
        holder.className = 'sd-cell-turned';
        holder.style.writingMode = vertical[0];
        if (vertical[1]) holder.style.transform = `rotate(${vertical[1]}deg)`;
        if (cell.text.vert === 'wordArtVert') holder.style.textOrientation = 'upright';
        td.append(holder);
      }
      holder.classList.add('sd-cell-text');
      holder.style.padding = `${px(insets.t)} ${px(insets.r)} ${px(insets.b)} ${px(insets.l)}`;
      holder.style.justifyContent = ANCHOR[cell.text.anchor] || 'flex-start';
      fillParagraphs(holder, holder, cell.text, { scale: 1, reduce: 0, mode: vertical ? [vertical[0]] : null }, opts);
    }
    grid.append(td);
    for (const [line, ends] of [
      [cell.tlbr, () => [['0', '0', '100%', '100%']]],
      [cell.bltr, () => [['0', '100%', '100%', '0']]],
    ]) {
      if (!line) continue;
      const svg = ruleSvg(line, ends);
      if (!svg) continue;
      const diag = document.createElement('div');
      diag.className = 'sd-rule';
      Object.assign(diag.style, area(cell.row, cell.col, cell.rowSpan, cell.colSpan));
      diag.append(svg);
      grid.append(diag);
    }
  }
  for (const { at, col, line } of item.hLines) {
    const svg = ruleSvg(line, (o) => [['0', r2(o), '100%', r2(o)]], '100%', '1');
    if (!svg) continue;
    const rule = document.createElement('div');
    rule.className = 'sd-rule is-h';
    Object.assign(rule.style, area(Math.min(at, nRows - 1), col));
    rule.style.alignSelf = at < nRows ? 'start' : 'end';
    rule.append(svg);
    grid.append(rule);
  }
  for (const { at, row, line } of item.vLines) {
    const svg = ruleSvg(line, (o) => [[r2(o), '0', r2(o), '100%']], '1', '100%');
    if (!svg) continue;
    const rule = document.createElement('div');
    rule.className = 'sd-rule is-v';
    Object.assign(rule.style, area(row, Math.min(at, nCols - 1)));
    rule.style.justifySelf = at < nCols ? 'start' : 'end';
    rule.append(svg);
    grid.append(rule);
  }
  el.append(grid);
  return el;
}

// Pen strokes fitted to their box: the strokes' own extent stretched to it.
function inkSvg(item, ink) {
  if (!ink) return null;
  const { bounds } = ink;
  const kx = bounds.w > 0 ? item.w / bounds.w : 1;
  const ky = bounds.h > 0 ? item.h / bounds.h : 1;
  const svg = svgEl('svg', {
    class: 'sd-svg', width: r2(Math.max(item.w, 1)), height: r2(Math.max(item.h, 1)), overflow: 'visible', 'aria-hidden': 'true', focusable: 'false',
  });
  for (const stroke of ink.strokes) {
    const points = stroke.points.map(([x, y]) => `${r2((x - bounds.x) * kx)},${r2((y - bounds.y) * ky)}`);
    if (points.length === 1) points.push(points[0]);
    svg.append(svgEl('polyline', {
      points: points.join(' '), fill: 'none', stroke: `#${stroke.colour}`, 'stroke-opacity': stroke.alpha < 1 ? r2(stroke.alpha) : null,
      'stroke-width': r2(Math.max(0.75, (stroke.width || 1) * Math.min(kx, ky))), 'stroke-linecap': 'round', 'stroke-linejoin': 'round',
    }));
  }
  return svg;
}

const BLEND = { mult: 'multiply', screen: 'screen', darken: 'darken', lighten: 'lighten' };

// A fill laid over the shape's own and blended with it alone (an isolated
// group, so it never blends with what lies under the shape): `parts` → the
// parts to draw.
function withOverlay(parts, item, drawn, opts, nextId, frame, at) {
  const overlay = item.effects?.overlay;
  if (!overlay || !parts.length) return parts;
  const svg = shapeSvg(item, drawn, opts, nextId, { fill: overlay.fill, line: null, frame, at });
  if (!svg) return parts;
  svg.style.mixBlendMode = BLEND[overlay.blend] || 'normal';
  const group = document.createElement('div');
  group.className = 'sd-fx';
  group.style.isolation = 'isolate';
  group.append(...parts, svg);
  return [group];
}

// An item's drawing — its picture and outline, never its words — put in the
// box, wrapped in its outer shadow when it casts one.
function appendDrawing(el, parts, item, frame) {
  const filter = item.effects?.outer ? shadowFilter(item.effects.outer, frame) : '';
  if (!filter || !parts.length) {
    el.append(...parts);
    return;
  }
  const fx = document.createElement('div');
  fx.className = 'sd-fx';
  fx.style.filter = filter;
  fx.append(...parts);
  el.append(fx);
}

// A reflection under the whole box, words and all.
function reflect(el, item) {
  const mirror = reflectionOf(item.effects?.reflection);
  if (!mirror || !el.childNodes.length) return;
  const { above, dist, fade } = mirror;
  if (globalThis.CSS?.supports?.('-webkit-box-reflect', 'below') === false) el.prepend(mirrorCopy(el, item, mirror));
  else el.style.setProperty('-webkit-box-reflect', `${above ? 'above' : 'below'} ${dist}px ${fade}`);
}

// The box's drawing again, turned over beside it, for a browser that has no
// `-webkit-box-reflect`. Only for show: it can't be selected, clicked, found
// or read aloud, and it shares the ids (gradients, clips) of the first.
function mirrorCopy(el, item, { above, dist, fade }) {
  const copy = document.createElement('div');
  copy.className = 'sd-fx sd-mirror';
  copy.setAttribute('aria-hidden', 'true');
  copy.setAttribute('inert', '');
  copy.append(...[...el.childNodes].map((node) => node.cloneNode(true)));
  for (const node of copy.querySelectorAll('[id]')) node.removeAttribute('id');
  copy.style.top = px(above ? -item.h - dist : item.h + dist);
  copy.style.transform = 'scaleY(-1)';
  copy.style.maskImage = fade;
  return copy;
}

// A video or a sound plays in its slide: a video over its own box (its
// picture the poster) with the player's own controls; a sound keeps its icon,
// its player bar just under it (above it at the slide's foot). One that only
// links to a file elsewhere is the grey box — as is one the browser can't
// play (the player's media error).
const AUDIO_BAR = { w: 240, h: 36, gap: 4 };
function clipPlayer(el, item, opts) {
  const src = item.clip.path ? opts.mediaUrl?.(item.clip.path) : null;
  if (!src) {
    el.replaceChildren(missingBox(item.alt));
    return el;
  }
  const player = document.createElement(item.clip.kind === 'audio' ? 'audio' : 'video');
  if (item.alt) player.setAttribute('aria-label', item.alt);
  player.controls = true;
  player.preload = 'metadata';
  player.src = src;
  player.style.position = 'absolute';
  if (item.clip.kind === 'audio') {
    const below = item.y + item.h + AUDIO_BAR.gap + AUDIO_BAR.h <= (opts.height || Infinity);
    const left = Math.min(Math.max((item.w - AUDIO_BAR.w) / 2, -item.x), (opts.width || Infinity) - item.x - AUDIO_BAR.w);
    player.style.left = px(left);
    player.style.top = px(below ? item.h + AUDIO_BAR.gap : -AUDIO_BAR.h - AUDIO_BAR.gap);
    player.style.width = px(AUDIO_BAR.w);
    player.style.height = px(AUDIO_BAR.h);
  } else {
    player.setAttribute('playsinline', '');
    const poster = item.fill?.media ? opts.mediaUrl?.(item.fill.media) : null;
    if (poster) player.poster = poster;
    player.style.left = '0';
    player.style.top = '0';
    player.style.width = '100%';
    player.style.height = '100%';
    player.style.objectFit = 'fill';
  }
  el.append(player);
  return el;
}

// `frame`: the frame the item's box sits in (slideDrawEffects.js); `at`: the
// place on the slide its coordinates start from.
function drawItem(item, opts, nextId, frame = SLIDE_FRAME, at = { x: 0, y: 0 }) {
  const here = { x: at.x + (item.x || 0), y: at.y + (item.y || 0) };
  const boxFrame = turnFrame(frame, item.rot || 0);
  switch (item.kind) {
    case 'table': return drawTable(item, opts);
    case 'group': {
      const el = box('sd-item sd-group', item);
      const inner = document.createElement('div');
      inner.className = 'sd-group-inner';
      const flip = flipTransform(item);
      if (flip) inner.style.transform = flip;
      const childFrame = turnFrame(boxFrame, 0, item.flipH, item.flipV);
      for (const child of item.items) {
        const node = drawItem(child, opts, nextId, childFrame, here);
        if (node) inner.append(node);
      }
      const shadow = item.effects?.outer
        ? shadowFilter(item.effects.outer, childFrame, turnFrame(SLIDE_FRAME, 0, item.flipH, item.flipV)) : '';
      if (shadow) inner.style.filter = shadow;
      el.append(inner);
      reflect(el, item);
      return el;
    }
    case 'chart': {
      const el = box('sd-item', item);
      const chart = opts.chartNode?.(item.path, item.w, item.h, item) || null;
      // The chart's own alt text says more than the name its title gives it.
      if (chart && item.alt) chart.setAttribute('aria-label', item.alt);
      el.append(chart || missingBox(item.alt));
      return el;
    }
    case 'ink': {
      const el = box('sd-item', item);
      const svg = inkSvg(item, opts.inkStrokes?.(item.path));
      if (svg) el.append(svg);
      return svg ? el : null;
    }
    case 'missing': {
      const el = box('sd-item', item);
      const missing = document.createElement('div');
      missing.className = 'doc-missing';
      el.append(missing);
      return el;
    }
    case 'picture': {
      const el = box('sd-item', item);
      const drawn = drawGeometry(item.geometry, item.w, item.h);
      // A video's or sound's alt text goes on its player (clipPlayer), not on its poster too.
      const layer = pictureLayer(item, item.fill, drawn, opts, nextId, item.clip ? '' : item.alt || '');
      const soft = softEdgeMask(item.effects?.softEdge, item.w, item.h);
      if (soft) {
        layer.style.webkitMaskImage = soft.image;
        layer.style.maskImage = soft.image;
        layer.style.webkitMaskComposite = 'source-in';
        layer.style.maskComposite = 'intersect';
      }
      const parts = [layer];
      const outline = item.line ? shapeSvg(item, drawn, opts, nextId, { fill: { type: 'none' }, frame: boxFrame, at: here }) : null;
      if (outline) parts.push(outline);
      appendDrawing(el, parts, item, boxFrame);
      reflect(el, item);
      if (item.clip) return clipPlayer(el, item, opts);
      return el;
    }
    case 'shape': {
      const el = box('sd-item', item);
      const drawn = drawGeometry(item.geometry, item.w, item.h);
      const parts = [];
      if (item.fill?.type === 'picture') parts.push(pictureLayer(item, item.fill, drawn, opts, nextId));
      const svg = shapeSvg(item, drawn, opts, nextId, { effects: item.effects, frame: boxFrame, at: here });
      if (svg) parts.push(svg);
      appendDrawing(el, withOverlay(parts, item, drawn, opts, nextId, boxFrame, here), item, boxFrame);
      if (item.text) {
        const text = textLayer(item, item.text, drawn, opts);
        // A shape with no fill and no line casts its shadow from its words.
        const shadow = !parts.length && item.effects?.outer ? textShadow(item.effects.outer, boxFrame) : '';
        if (shadow) text.style.textShadow = shadow;
        el.append(text);
      }
      reflect(el, item);
      return el.childNodes.length ? el : null;
    }
    default: return null;
  }
}

// The slide's background, under everything.
function backgroundLayer(fill, opts, nextId) {
  const { width: w, height: h } = opts;
  if (!fill || fill.type === 'none') return null;
  if (fill.type === 'picture') {
    return pictureLayer({ x: 0, y: 0, w, h }, fill, drawGeometry(null, w, h), opts, nextId);
  }
  const svg = svgEl('svg', { class: 'sd-svg', width: r2(w), height: r2(h), 'aria-hidden': 'true', focusable: 'false' });
  const defs = svgEl('defs');
  const paint = svgPaint(fill, w, h, defs, nextId);
  if (defs.childNodes.length) svg.append(defs);
  svg.append(svgEl('rect', { x: 0, y: 0, width: w, height: h, fill: paint.paint, 'fill-opacity': paint.opacity < 1 ? r2(paint.opacity) : null }));
  return svg;
}

/** Draw a slide model → a `div.sd-slide` of the slide's size. */
export function drawSlide(model, opts) {
  let counter = 0;
  const prefix = opts.idPrefix || 'sd';
  const nextId = (kind) => `${prefix}-${kind}${(counter += 1)}`;
  const slide = document.createElement('div');
  slide.className = 'sd-slide';
  slide.style.width = px(opts.width);
  slide.style.height = px(opts.height);
  const bg = backgroundLayer(model.background, opts, nextId);
  if (bg) {
    bg.classList?.add('sd-bg');
    slide.append(bg);
  }
  for (const item of model.items) {
    const node = drawItem(item, opts, nextId);
    if (node) slide.append(node);
  }
  return slide;
}
