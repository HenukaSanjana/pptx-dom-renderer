import { cssColour, hexOf } from './slideColour.js';

/**
 * Effects drawn: an outer shadow
 * is a CSS `drop-shadow` on the item's drawing (its outline, fill and line or
 * its picture — never its words, which PowerPoint leaves unshadowed on a
 * filled shape); glow, an inner shadow and soft edges are one SVG filter
 * inside the shape's own SVG; a reflection is the box's `-webkit-box-reflect`.
 *
 * A shadow that doesn't turn with its shape (`rotWithShape="0"`, the usual
 * kind) keeps its slide direction however its box is turned or flipped: each
 * box is drawn in a *frame* — the 2 × 2 matrix from its own units to the
 * slide's, built up through its groups — and the offset is taken back through
 * it.
 */

const SVG = 'http://www.w3.org/2000/svg';
const r2 = (n) => Math.round(n * 100) / 100;
const svgEl = (name, attrs = {}) => {
  const el = document.createElementNS(SVG, name);
  for (const [k, v] of Object.entries(attrs)) if (v !== undefined && v !== null) el.setAttribute(k, String(v));
  return el;
};

/** The slide's own frame. Matrices are `[a, b, c, d]`: (x, y) → (a·x + c·y, b·x + d·y). */
export const SLIDE_FRAME = Object.freeze([1, 0, 0, 1]);

const times = ([a, b, c, d], [e, f, g, h]) => [a * e + c * f, b * e + d * f, a * g + c * h, b * g + d * h];

/** A box's frame inside `frame`: turned by `rot` degrees, then flipped. */
export function turnFrame(frame, rot = 0, flipH = false, flipV = false) {
  const t = (rot * Math.PI) / 180;
  const turned = rot ? times(frame, [Math.cos(t), Math.sin(t), -Math.sin(t), Math.cos(t)]) : frame;
  return flipH || flipV ? times(turned, [flipH ? -1 : 1, 0, 0, flipV ? -1 : 1]) : turned;
}

/** A slide direction in a box's own units. */
export function toLocal([a, b, c, d], dx, dy) {
  const det = a * d - b * c || 1;
  return { dx: (d * dx - c * dy) / det, dy: (-b * dx + a * dy) / det };
}

// A shadow's offset in a box's own units: kept on the slide unless it turns
// with its shape, when only the box's own flips are taken off.
function shadowOffset(shadow, frame, own) {
  if (shadow.rotWithShape) return toLocal(own, shadow.dx, shadow.dy);
  return toLocal(frame, shadow.dx, shadow.dy);
}

// A shadow PowerPoint scales (a "perspective" one, `sx` / `sy`) is not drawn:
// a full-size copy where PowerPoint lays a flat one on the floor looks wrong.
const drawable = (shadow) => shadow && Math.abs(Math.abs(shadow.sx) - 1) < 0.01 && Math.abs(Math.abs(shadow.sy) - 1) < 0.01;

/**
 * The CSS filter for an outer shadow on a box drawn in `frame` (`own`: the
 * box's flips alone, for a shadow that turns with its shape), or ''.
 * PowerPoint's blur is how far the edge fades; `drop-shadow` takes the blur's
 * standard deviation, half of that. (`text-shadow` halves it itself.)
 */
export function shadowFilter(shadow, frame, own = SLIDE_FRAME) {
  if (!drawable(shadow)) return '';
  const { dx, dy } = shadowOffset(shadow, frame, own);
  return `drop-shadow(${r2(dx)}px ${r2(dy)}px ${r2(shadow.blur / 2)}px ${cssColour(shadow.colour)})`;
}

/** An outer shadow as a CSS text shadow, or ''. */
export function textShadow(shadow, frame, own = SLIDE_FRAME) {
  if (!drawable(shadow)) return '';
  const { dx, dy } = shadowOffset(shadow, frame, own);
  return `${r2(dx)}px ${r2(dy)}px ${r2(shadow.blur)}px ${cssColour(shadow.colour)}`;
}

/**
 * A reflection as a `-webkit-box-reflect` value: below (or above) the box,
 * `dist` away, fading from `startAlpha` at the box's edge to `endAlpha` at
 * `endPos` of its height. Only a turned-over copy is a reflection: one that
 * isn't (`sy` not negative — an empty `<a:reflection/>`) lies on the shape
 * itself, and PowerPoint shows nothing. (The mask is laid on the box before
 * it is turned over, so a reflection below has its near edge at the mask's
 * bottom.)
 */
export function reflectionCss(reflection) {
  if (!reflection || !(reflection.sy < 0)) return '';
  const dir = ((reflection.dir % 360) + 360) % 360;
  const below = Math.abs(dir - 90) < 45;
  const above = Math.abs(dir - 270) < 45;
  if (!below && !above) return '';
  const share = (v) => Math.min(1, Math.max(0, v));
  const a = (alpha) => `rgba(0, 0, 0, ${r2(share(alpha))})`;
  const near = r2(share(reflection.startPos) * 100);
  const far = r2(share(reflection.endPos) * 100);
  if (above) {
    return `above ${r2(reflection.dist)}px linear-gradient(to bottom, ${a(reflection.startAlpha)} ${near}%, ${a(reflection.endAlpha)} ${far}%, transparent ${far}%)`;
  }
  return `below ${r2(reflection.dist)}px linear-gradient(to top, ${a(reflection.startAlpha)} ${near}%, ${a(reflection.endAlpha)} ${far}%, transparent ${far}%)`;
}

/**
 * Soft edges for a rectangular box (a picture) as a CSS mask: the edges fade
 * out over `radius`. `{ image, composite }` or null.
 */
export function softEdgeMask(radius, w, h) {
  if (!(radius > 0)) return null;
  // Clear for the outer 0.35 of the radius, whole from 1.35 of it in — the
  // shapes' measured fade, drawn straight.
  const ramp = (to, size) => {
    const from = r2(Math.min(radius * 0.35, size / 2));
    const full = r2(Math.min(radius * 1.35, size / 2));
    return `linear-gradient(${to}, transparent ${from}px, black ${full}px, black calc(100% - ${full}px), transparent calc(100% - ${from}px))`;
  };
  return { image: `${ramp('to right', w)}, ${ramp('to bottom', h)}` };
}

/**
 * Glow, an inner shadow and soft edges as one SVG filter, added to `defs`;
 * its `url(#…)`, or null when there are none. `frame` / `own` as for
 * `shadowFilter`; `w` × `h` the box; `reach` how far its line pokes out.
 */
export function svgEffectFilter(effects, { w, h, reach = 0, frame, own }, defs, nextId) {
  if (!effects) return null;
  const { glow, inner, softEdge } = effects;
  if (!glow && !inner && !softEdge) return null;
  const pad = reach + (glow ? glow.radius * 2 : 0) + 4;
  const id = nextId('f');
  const filter = svgEl('filter', {
    id,
    filterUnits: 'userSpaceOnUse',
    x: r2(-pad), y: r2(-pad), width: r2(w + 2 * pad), height: r2(h + 2 * pad),
    'color-interpolation-filters': 'sRGB',
  });
  const add = (name, attrs) => filter.append(svgEl(name, attrs));
  const flood = (colour, result) => add('feFlood', { 'flood-color': `#${hexOf(colour)}`, 'flood-opacity': r2(colour.a), result });
  const layers = [];
  if (glow) {
    // The outline grown by the glow's reach, its outer half fading out.
    add('feMorphology', { in: 'SourceAlpha', operator: 'dilate', radius: r2(glow.radius / 2), result: 'glowGrown' });
    add('feGaussianBlur', { in: 'glowGrown', stdDeviation: r2(glow.radius / 4), result: 'glowSoft' });
    flood(glow.colour, 'glowInk');
    add('feComposite', { in: 'glowInk', in2: 'glowSoft', operator: 'in', result: 'glow' });
    layers.push('glow');
  }
  let source = 'SourceGraphic';
  if (softEdge) {
    // The drawing faded out over its outer `softEdge` points: half faded
    // 0.85 of the way in, fading over about the whole width — measured on
    // PowerPoint's own picture of a soft-edged square.
    add('feMorphology', { in: 'SourceAlpha', operator: 'erode', radius: r2(softEdge * 0.85), result: 'softShrunk' });
    add('feGaussianBlur', { in: 'softShrunk', stdDeviation: r2(softEdge * 0.38), result: 'softMask' });
    add('feComposite', { in: 'SourceGraphic', in2: 'softMask', operator: 'in', result: 'soft' });
    source = 'soft';
  }
  layers.push(source);
  if (inner && drawable(inner)) {
    // Where the shape, moved by the offset and blurred, no longer covers it.
    const { dx, dy } = shadowOffset(inner, frame, own);
    add('feGaussianBlur', { in: 'SourceAlpha', stdDeviation: r2(inner.blur / 2), result: 'innerBlur' });
    add('feOffset', { in: 'innerBlur', dx: r2(dx), dy: r2(dy), result: 'innerMoved' });
    add('feComposite', { in: 'SourceAlpha', in2: 'innerMoved', operator: 'out', result: 'innerEdge' });
    flood(inner.colour, 'innerInk');
    add('feComposite', { in: 'innerInk', in2: 'innerEdge', operator: 'in', result: 'inner' });
    layers.push('inner');
  }
  const merge = svgEl('feMerge');
  for (const name of layers) merge.append(svgEl('feMergeNode', { in: name }));
  filter.append(merge);
  defs.append(filter);
  return `url(#${id})`;
}
