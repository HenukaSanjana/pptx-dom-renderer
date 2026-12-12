import { readColourScheme } from './slideColour.js';
import { find, kid, kids, str } from './slideXml.js';

/**
 * A theme: its twelve colours, its heading
 * and body fonts (Latin, East Asian and complex-script faces), and its style
 * lists — the fills, lines and backgrounds a shape or slide picks by number
 * (`fillRef idx="2"`). The lists stay elements: each is read with the colour
 * it is used with (`phClr`).
 */
const EMPTY = Object.freeze({
  colours: {},
  fonts: { major: {}, minor: {} },
  fills: [],
  lines: [],
  effects: [],
  bgFills: [],
});

const faces = (font) => ({
  latin: str(kid(font, 'latin'), 'typeface', '') || '',
  ea: str(kid(font, 'ea'), 'typeface', '') || '',
  cs: str(kid(font, 'cs'), 'typeface', '') || '',
  // The face for each script (`Sinh`, `Jpan`, …), used where `ea` / `cs` is empty.
  scripts: Object.fromEntries(kids(font, 'font')
    .map((f) => [str(f, 'script', ''), str(f, 'typeface', '')])
    .filter(([script, face]) => script && face)),
});

/**
 * A theme document → `{ colours, fonts: { major, minor }, fills, lines,
 * effects, bgFills }`; each font set `{ latin, ea, cs, scripts }`.
 */
export function readTheme(doc) {
  const root = doc?.documentElement;
  if (!root) return EMPTY;
  const elements = kid(root, 'themeElements') || find(root, 'themeElements');
  const fontScheme = kid(elements, 'fontScheme');
  const fmt = kid(elements, 'fmtScheme');
  const list = (name) => [...(kid(fmt, name)?.children || [])];
  return {
    colours: readColourScheme(kid(elements, 'clrScheme')),
    fonts: { major: faces(kid(fontScheme, 'majorFont')), minor: faces(kid(fontScheme, 'minorFont')) },
    fills: list('fillStyleLst'),
    lines: kids(kid(fmt, 'lnStyleLst'), 'ln'),
    effects: list('effectStyleLst'),
    bgFills: list('bgFillStyleLst'),
  };
}

/**
 * A theme font reference (`+mj-lt`, `+mn-ea`, …) → the face; any other name
 * as it is; '' for none.
 */
export function themeFace(name, fonts) {
  const m = /^\+(mj|mn)-(lt|ea|cs)$/.exec(String(name || ''));
  if (!m) return name || '';
  const set = m[1] === 'mj' ? fonts.major : fonts.minor;
  return set?.[{ lt: 'latin', ea: 'ea', cs: 'cs' }[m[2]]] || '';
}
