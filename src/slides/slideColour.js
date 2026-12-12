import { num, str } from './slideXml.js';

/**
 * Colours in a PowerPoint file: every way a
 * colour is written (`srgbClr`, `schemeClr`, `sysClr`, `prstClr`, `hslClr`,
 * `scrgbClr`) and every change laid on it (lighter, darker, see-through, …),
 * resolved to `{ r, g, b, a }` — channels 0–255, `a` 0–1. Pure.
 *
 * A scheme colour goes through the slide's colour map first (`bg1` → `lt1`, …)
 * — a map that swaps them is how a dark slide says "background = dark 1".
 * `phClr` is the colour a theme style is used with (a shape's `fillRef`).
 *
 * Darker (`shade`) and lighter (`tint`) work on light as it adds up (linear
 * RGB), as Office does; `lumMod` / `lumOff` — the colour picker's "Lighter
 * 40%" — and the saturation and hue changes work on HSL.
 */

const COLOUR_TAGS = new Set(['srgbClr', 'schemeClr', 'sysClr', 'prstClr', 'hslClr', 'scrgbClr']);

// The standard's preset colours (ST_PresetColorVal), by lower-cased name.
// Office's own short spellings (dkBlue, ltGray, medPurple, …) are read through
// `presetKey`.
const PRESET = Object.fromEntries(`aliceblue f0f8ff antiquewhite faebd7 aqua 00ffff aquamarine 7fffd4 azure f0ffff
beige f5f5dc bisque ffe4c4 black 000000 blanchedalmond ffebcd blue 0000ff blueviolet 8a2be2 brown a52a2a
burlywood deb887 cadetblue 5f9ea0 chartreuse 7fff00 chocolate d2691e coral ff7f50 cornflowerblue 6495ed
cornsilk fff8dc crimson dc143c cyan 00ffff darkblue 00008b darkcyan 008b8b darkgoldenrod b8860b darkgray a9a9a9
darkgrey a9a9a9 darkgreen 006400 darkkhaki bdb76b darkmagenta 8b008b darkolivegreen 556b2f darkorange ff8c00
darkorchid 9932cc darkred 8b0000 darksalmon e9967a darkseagreen 8fbc8f darkslateblue 483d8b darkslategray 2f4f4f
darkslategrey 2f4f4f darkturquoise 00ced1 darkviolet 9400d3 deeppink ff1493 deepskyblue 00bfff dimgray 696969
dimgrey 696969 dodgerblue 1e90ff firebrick b22222 floralwhite fffaf0 forestgreen 228b22 fuchsia ff00ff
gainsboro dcdcdc ghostwhite f8f8ff gold ffd700 goldenrod daa520 gray 808080 grey 808080 green 008000
greenyellow adff2f honeydew f0fff0 hotpink ff69b4 indianred cd5c5c indigo 4b0082 ivory fffff0 khaki f0e68c
lavender e6e6fa lavenderblush fff0f5 lawngreen 7cfc00 lemonchiffon fffacd lightblue add8e6 lightcoral f08080
lightcyan e0ffff lightgoldenrodyellow fafad2 lightgray d3d3d3 lightgrey d3d3d3 lightgreen 90ee90 lightpink ffb6c1
lightsalmon ffa07a lightseagreen 20b2aa lightskyblue 87cefa lightslategray 778899 lightslategrey 778899
lightsteelblue b0c4de lightyellow ffffe0 lime 00ff00 limegreen 32cd32 linen faf0e6 magenta ff00ff maroon 800000
mediumaquamarine 66cdaa mediumblue 0000cd mediumorchid ba55d3 mediumpurple 9370db mediumseagreen 3cb371
mediumslateblue 7b68ee mediumspringgreen 00fa9a mediumturquoise 48d1cc mediumvioletred c71585 midnightblue 191970
mintcream f5fffa mistyrose ffe4e1 moccasin ffe4b5 navajowhite ffdead navy 000080 oldlace fdf5e6 olive 808000
olivedrab 6b8e23 orange ffa500 orangered ff4500 orchid da70d6 palegoldenrod eee8aa palegreen 98fb98
paleturquoise afeeee palevioletred db7093 papayawhip ffefd5 peachpuff ffdab9 peru cd853f pink ffc0cb plum dda0dd
powderblue b0e0e6 purple 800080 red ff0000 rosybrown bc8f8f royalblue 4169e1 saddlebrown 8b4513 salmon fa8072
sandybrown f4a460 seagreen 2e8b57 seashell fff5ee sienna a0522d silver c0c0c0 skyblue 87ceeb slateblue 6a5acd
slategray 708090 slategrey 708090 snow fffafa springgreen 00ff7f steelblue 4682b4 tan d2b48c teal 008080
thistle d8bfd8 tomato ff6347 turquoise 40e0d0 violet ee82ee wheat f5deb3 white ffffff whitesmoke f5f5f5
yellow ffff00 yellowgreen 9acd32`.split(/\s+/).reduce((pairs, word, i, words) => {
  if (i % 2 === 0) pairs.push([word, words[i + 1]]);
  return pairs;
}, []));

const presetKey = (name) => String(name || '').toLowerCase()
  .replace(/^dk/, 'dark').replace(/^lt/, 'light').replace(/^med/, 'medium');

const clamp = (v, lo, hi) => (v < lo ? lo : v > hi ? hi : v);

/** '1F2A3B' (or '#1f2a3b', or a 3-digit form) → a colour, or null. */
export function hexColour(hex, a = 1) {
  let text = String(hex || '').trim().replace(/^#/, '');
  if (/^[0-9a-f]{3}$/i.test(text)) text = text.replace(/./g, '$&$&');
  if (!/^[0-9a-f]{6}$/i.test(text)) return null;
  const n = Number.parseInt(text, 16);
  return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255, a };
}

// sRGB channel (0–255) ↔ linear light (0–1).
const toLinear = (c) => {
  const v = c / 255;
  return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
};
const fromLinear = (v) => {
  const s = v <= 0.0031308 ? v * 12.92 : 1.055 * (v ** (1 / 2.4)) - 0.055;
  return clamp(s * 255, 0, 255);
};

function toHsl({ r, g, b }) {
  const R = r / 255;
  const G = g / 255;
  const B = b / 255;
  const max = Math.max(R, G, B);
  const min = Math.min(R, G, B);
  const l = (max + min) / 2;
  if (max === min) return { h: 0, s: 0, l };
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h;
  if (max === R) h = (G - B) / d + (G < B ? 6 : 0);
  else if (max === G) h = (B - R) / d + 2;
  else h = (R - G) / d + 4;
  return { h: h * 60, s, l };
}

function fromHsl({ h, s, l }, a) {
  const hue = ((h % 360) + 360) % 360 / 360;
  if (s === 0) return { r: l * 255, g: l * 255, b: l * 255, a };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (t0) => {
    let t = t0;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return { r: channel(hue + 1 / 3) * 255, g: channel(hue) * 255, b: channel(hue - 1 / 3) * 255, a };
}

// One change laid on a colour (`val` a share, 1 = 100%; hue in degrees).
function transform(c, name, val) {
  switch (name) {
    case 'alpha': return { ...c, a: clamp(val, 0, 1) };
    case 'alphaMod': return { ...c, a: clamp(c.a * val, 0, 1) };
    case 'alphaOff': return { ...c, a: clamp(c.a + val, 0, 1) };
    case 'shade': {
      const k = clamp(val, 0, 1);
      return { r: fromLinear(toLinear(c.r) * k), g: fromLinear(toLinear(c.g) * k), b: fromLinear(toLinear(c.b) * k), a: c.a };
    }
    case 'tint': {
      const k = clamp(val, 0, 1);
      const up = (ch) => fromLinear(1 - (1 - toLinear(ch)) * k);
      return { r: up(c.r), g: up(c.g), b: up(c.b), a: c.a };
    }
    case 'lumMod': case 'lumOff': case 'lum':
    case 'satMod': case 'satOff': case 'sat':
    case 'hueMod': case 'hueOff': case 'hue': case 'comp': {
      const hsl = toHsl(c);
      if (name === 'lumMod') hsl.l = clamp(hsl.l * val, 0, 1);
      else if (name === 'lumOff') hsl.l = clamp(hsl.l + val, 0, 1);
      else if (name === 'lum') hsl.l = clamp(val, 0, 1);
      else if (name === 'satMod') hsl.s = clamp(hsl.s * val, 0, 1);
      else if (name === 'satOff') hsl.s = clamp(hsl.s + val, 0, 1);
      else if (name === 'sat') hsl.s = clamp(val, 0, 1);
      else if (name === 'hueMod') hsl.h *= val;
      else if (name === 'hueOff') hsl.h += val;
      else if (name === 'hue') hsl.h = val;
      else hsl.h += 180;
      return fromHsl(hsl, c.a);
    }
    case 'inv': return { r: 255 - c.r, g: 255 - c.g, b: 255 - c.b, a: c.a };
    case 'gray': {
      const y = 0.299 * c.r + 0.587 * c.g + 0.114 * c.b;
      return { r: y, g: y, b: y, a: c.a };
    }
    case 'red': case 'green': case 'blue': {
      const key = name[0];
      return { ...c, [key]: fromLinear(clamp(val, 0, 1)) };
    }
    case 'redMod': case 'greenMod': case 'blueMod': {
      const key = name[0];
      return { ...c, [key]: fromLinear(clamp(toLinear(c[key]) * val, 0, 1)) };
    }
    case 'redOff': case 'greenOff': case 'blueOff': {
      const key = name[0];
      return { ...c, [key]: fromLinear(clamp(toLinear(c[key]) + val, 0, 1)) };
    }
    default: return c; // gamma / invGamma and anything newer: left as is.
  }
}

const ANGLE_CHANGES = new Set(['hue', 'hueOff']);

function applyChanges(colour, el) {
  let c = colour;
  for (const change of el.children) {
    const raw = num(change, 'val');
    const name = change.localName;
    if (name === 'comp' || name === 'inv' || name === 'gray') {
      c = transform(c, name, 0);
    } else if (raw !== undefined) {
      c = transform(c, name, ANGLE_CHANGES.has(name) ? raw / 60000 : raw / 100000);
    }
  }
  return c;
}

/**
 * The colour named by a colour element, or by the first colour element inside
 * `el` (a `solidFill`, a gradient stop, …). `ctx`: `{ scheme: { dk1: 'hex', …
 * }, map: { bg1: 'lt1', … }, ph: colour|null }`. Null when there is none.
 */
export function readColour(el, ctx = {}) {
  if (!el) return null;
  const node = COLOUR_TAGS.has(el.localName) ? el : [...el.children].find((c) => COLOUR_TAGS.has(c.localName));
  if (!node) return null;
  let base = null;
  switch (node.localName) {
    case 'srgbClr': base = hexColour(str(node, 'val')); break;
    case 'sysClr': base = hexColour(str(node, 'lastClr')) || hexColour(str(node, 'val') === 'window' ? 'ffffff' : '000000'); break;
    case 'prstClr': base = hexColour(PRESET[presetKey(str(node, 'val'))]); break;
    case 'hslClr':
      base = fromHsl({ h: num(node, 'hue', 0) / 60000, s: num(node, 'sat', 0) / 100000, l: num(node, 'lum', 0) / 100000 }, 1);
      break;
    case 'scrgbClr':
      base = {
        r: fromLinear(num(node, 'r', 0) / 100000),
        g: fromLinear(num(node, 'g', 0) / 100000),
        b: fromLinear(num(node, 'b', 0) / 100000),
        a: 1,
      };
      break;
    case 'schemeClr': base = schemeColour(str(node, 'val'), ctx); break;
    default: break;
  }
  return base ? applyChanges(base, node) : null;
}

/** A scheme colour's name → its colour through the map, or null. */
export function schemeColour(name, { scheme = {}, map = {}, ph = null } = {}) {
  if (name === 'phClr') return ph ? { ...ph } : null;
  const key = map[name] || { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' }[name] || name;
  return hexColour(scheme[key]);
}

/** A theme's colour scheme (`a:clrScheme`) → `{ dk1: 'rrggbb', … }`. */
export function readColourScheme(clrScheme) {
  const scheme = {};
  for (const slot of clrScheme?.children || []) {
    const c = readColour(slot);
    if (c) scheme[slot.localName] = hexOf(c);
  }
  return scheme;
}

/** A colour map element (`p:clrMap`, or `a:overrideClrMapping`) → `{ bg1: 'lt1', … }`. */
export function readColourMap(el) {
  const map = {};
  for (const name of ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) {
    const to = str(el, name);
    if (to) map[name] = to;
  }
  return map;
}

const hex2 = (v) => Math.round(clamp(v, 0, 255)).toString(16).padStart(2, '0');

/** A colour's '#rrggbb' (its alpha left out). */
export const hexOf = (c) => `${hex2(c.r)}${hex2(c.g)}${hex2(c.b)}`;

/** A colour as CSS: '#rrggbb', or 'rgba(…)' when see-through. */
export function cssColour(c) {
  if (!c) return 'transparent';
  if (c.a >= 0.999) return `#${hexOf(c)}`;
  return `rgba(${Math.round(c.r)}, ${Math.round(c.g)}, ${Math.round(c.b)}, ${Math.round(c.a * 1000) / 1000})`;
}

/** The colour's own shade change, kept for shapes' shaded parts (`fm`). */
export const darker = (c, k) => transform(c, 'shade', k);
export const lighter = (c, k) => transform(c, 'tint', k);

