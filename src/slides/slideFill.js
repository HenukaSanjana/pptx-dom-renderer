import { readColour } from './slideColour.js';
import { angleAttr, bool, emuAttr, kid, kids, num, relId, shareAttr, str } from './slideXml.js';

/**
 * Fills and lines, read into plain data:
 *
 *   fill: { type: 'none' }
 *       | { type: 'solid', colour }
 *       | { type: 'gradient', kind: 'linear'|'circle'|'rect'|'shape', stops: [{ pos, colour }],
 *           angle, scaled, focus: { l, t, r, b }, tile: { l, t, r, b } }
 *         focus / tile: shares of the box taken off each side — the focus
 *         (`fillToRect`) and the frame a path gradient's circle is drawn round
 *         (`tileRect`; negative: past the box).
 *       | { type: 'picture', media, crop: { l, t, r, b }, alpha, recolour: [step],
 *           stretch: { l, t, r, b }, tile: null|{ sx, sy, tx, ty, flip, align } }
 *         stretch: the frame the picture is stretched to, as shares of the box
 *         taken off each side (negative: past it — the picture is bigger).
 *         step: { kind: 'grayscale' } | { kind: 'duotone', dark, light }
 *             | { kind: 'lum', bright, contrast } | { kind: 'biLevel', thresh }
 *       | { type: 'pattern', preset, fg, bg }
 *       | { type: 'group' }                       (the group's own fill)
 *   line: { width, fill, compound, dash, cap, join, head, tail } — `compound`
 *         null (one line) or 'dbl' | 'thickThin' | 'thinThick' | 'tri'; a read line holds only
 *         what its element says, so it can lie over a theme style's line.
 *
 * `ctx`: the colour context (`scheme`, `map`, `ph`) plus `rels` (to find a
 * picture's part) and `theme` (for style references).
 */
const FILL_TAGS = new Set(['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill']);

const percentRect = (el) => ({
  l: shareAttr(el, 'l', 0),
  t: shareAttr(el, 't', 0),
  r: shareAttr(el, 'r', 0),
  b: shareAttr(el, 'b', 0),
});

/** The fill element among `el`'s children, or null. */
export const fillElement = (el) => [...(el?.children || [])].find((c) => FILL_TAGS.has(c.localName)) || null;

/** A fill element (`a:solidFill`, …) → a fill, or null when it can't be read. */
export function readFillElement(fill, ctx) {
  if (!fill) return null;
  switch (fill.localName) {
    case 'noFill': return { type: 'none' };
    case 'grpFill': return { type: 'group' };
    case 'solidFill': {
      const colour = readColour(fill, ctx);
      return colour ? { type: 'solid', colour } : { type: 'none' };
    }
    case 'gradFill': {
      const stops = kids(kid(fill, 'gsLst'), 'gs')
        .map((gs) => ({ pos: shareAttr(gs, 'pos', 0), colour: readColour(gs, ctx) }))
        .filter((s) => s.colour)
        .sort((a, b) => a.pos - b.pos);
      if (!stops.length) return { type: 'none' };
      const lin = kid(fill, 'lin');
      const path = kid(fill, 'path');
      return {
        type: 'gradient',
        kind: path ? (str(path, 'path') || 'circle') : 'linear',
        stops,
        angle: angleAttr(lin, 'ang', 0),
        scaled: bool(lin, 'scaled', false),
        focus: percentRect(kid(path, 'fillToRect')),
        tile: percentRect(kid(fill, 'tileRect')),
        rotWithShape: bool(fill, 'rotWithShape', true),
      };
    }
    case 'blipFill': return readPictureFill(fill, ctx);
    case 'pattFill': {
      const fg = readColour(kid(fill, 'fgClr'), ctx) || { r: 0, g: 0, b: 0, a: 1 };
      const bg = readColour(kid(fill, 'bgClr'), ctx) || { r: 255, g: 255, b: 255, a: 1 };
      return { type: 'pattern', preset: str(fill, 'prst', 'pct5'), fg, bg };
    }
    default: return null;
  }
}

// A blip's picture part: the SVG version when the file has one (Office keeps a
// PNG beside it for older readers), else the picture itself.
export function blipMedia(blip, rels) {
  if (!blip) return null;
  for (const ext of kid(blip, 'extLst')?.children || []) {
    for (const child of ext.children) {
      if (child.localName === 'svgBlip') {
        const target = rels?.get(relId(child, 'embed'))?.target;
        if (target) return target;
      }
    }
  }
  const rel = rels?.get(relId(blip, 'embed'));
  return rel && !rel.external ? rel.target : null;
}

// A picture's recolouring, in the file's order: greyscale, duotone (dark →
// light), brightness / contrast (each −1…1) and black and white (`thresh`).
function readRecolour(blip, ctx) {
  const out = [];
  for (const el of blip?.children || []) {
    switch (el.localName) {
      case 'grayscl': out.push({ kind: 'grayscale' }); break;
      case 'duotone': {
        const [dark, light] = [...el.children].map((c) => readColour(c, ctx)).filter(Boolean);
        if (dark && light) out.push({ kind: 'duotone', dark, light });
        break;
      }
      case 'lum': {
        const bright = num(el, 'bright', 0) / 100000;
        const contrast = num(el, 'contrast', 0) / 100000;
        if (bright || contrast) out.push({ kind: 'lum', bright, contrast });
        break;
      }
      case 'biLevel': out.push({ kind: 'biLevel', thresh: shareAttr(el, 'thresh', 0.5) }); break;
      default: break;
    }
  }
  return out;
}

/** A blip fill (a picture's own, or a shape's picture fill). */
export function readPictureFill(blipFill, ctx) {
  const blip = kid(blipFill, 'blip');
  const media = blipMedia(blip, ctx.rels);
  const alphaFix = kid(blip, 'alphaModFix');
  const tile = kid(blipFill, 'tile');
  return {
    type: 'picture',
    media,
    crop: percentRect(kid(blipFill, 'srcRect')),
    stretch: percentRect(kid(kid(blipFill, 'stretch'), 'fillRect')),
    alpha: alphaFix ? shareAttr(alphaFix, 'amt', 1) : 1,
    recolour: readRecolour(blip, ctx),
    tile: tile ? {
      sx: shareAttr(tile, 'sx', 1),
      sy: shareAttr(tile, 'sy', 1),
      tx: emuAttr(tile, 'tx', 0),
      ty: emuAttr(tile, 'ty', 0),
      flip: str(tile, 'flip', 'none'),
      align: str(tile, 'algn', 'tl'),
    } : null,
  };
}

/** The fill set directly in a properties element (`spPr`, `bgPr`, `tcPr`, …), or null. */
export const readFill = (props, ctx) => readFillElement(fillElement(props), ctx);

// Theme style lists, picked by number with the colour they are used with.
function styleColourCtx(ref, ctx) {
  const ph = readColour(ref, ctx);
  return ph ? { ...ctx, ph } : ctx;
}

/** A shape style's `fillRef` → a fill from the theme, or null. */
export function styleFill(ref, ctx) {
  const idx = num(ref, 'idx', 0);
  if (!ref || idx === 0) return idx === 0 && ref ? { type: 'none' } : null;
  const theme = ctx.theme;
  const el = idx >= 1001 ? theme?.bgFills?.[idx - 1001] : theme?.fills?.[idx - 1];
  // A picture in a theme fill is found through the theme's links.
  return readFillElement(el, { ...styleColourCtx(ref, ctx), rels: theme?.rels || ctx.rels });
}

const DASHES = {
  solid: null,
  dot: [1, 3],
  dash: [4, 3],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDash: [3, 1],
  sysDot: [1, 1],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
};

const arrowEnd = (el) => {
  const type = str(el, 'type', 'none');
  if (!el || type === 'none') return null;
  return { type, w: str(el, 'w', 'med'), len: str(el, 'len', 'med') };
};

/**
 * A line element (`a:ln`) → only what it says: `{ width?, fill?, dash?, cap?,
 * join?, head?, tail? }`, widths in points, a dash as multiples of the width.
 */
export function readLine(ln, ctx) {
  if (!ln) return {};
  const line = {};
  const w = emuAttr(ln, 'w');
  if (w !== undefined) line.width = w;
  const cmpd = str(ln, 'cmpd');
  if (cmpd) line.compound = cmpd;
  const fill = readFill(ln, ctx);
  if (fill) line.fill = fill;
  const dash = kid(ln, 'prstDash');
  if (dash) line.dash = DASHES[str(dash, 'val', 'solid')] ?? null;
  const cap = str(ln, 'cap');
  if (cap) line.cap = { rnd: 'round', sq: 'square', flat: 'butt' }[cap] || 'butt';
  if (kid(ln, 'round')) line.join = 'round';
  else if (kid(ln, 'bevel')) line.join = 'bevel';
  else if (kid(ln, 'miter')) line.join = 'miter';
  if (kid(ln, 'headEnd')) line.head = arrowEnd(kid(ln, 'headEnd'));
  if (kid(ln, 'tailEnd')) line.tail = arrowEnd(kid(ln, 'tailEnd'));
  return line;
}

/** A shape style's `lnRef` → the theme's line with its colour, or {}. */
export function styleLine(ref, ctx) {
  const idx = num(ref, 'idx', 0);
  if (!ref || idx === 0) return {};
  return readLine(ctx.theme?.lines?.[idx - 1], styleColourCtx(ref, ctx));
}

/**
 * The line to draw, from the theme style's (under) and the shape's own
 * (over); null when there is none or it has no fill. Default width ¾ pt.
 */
export function finishLine(...layers) {
  const line = Object.assign({}, ...layers.filter(Boolean));
  if (!line.fill || line.fill.type === 'none') return null;
  return {
    width: line.width ?? 0.75,
    fill: line.fill,
    compound: line.compound && line.compound !== 'sng' ? line.compound : null,
    dash: line.dash ?? null,
    cap: line.cap ?? 'butt',
    join: line.join ?? 'round',
    head: line.head ?? null,
    tail: line.tail ?? null,
  };
}
