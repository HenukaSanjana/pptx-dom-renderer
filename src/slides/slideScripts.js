/**
 * Which writing system each piece of a run is in. PowerPoint draws every character in one of a run's three
 * faces — Latin, East Asian (`ea`) or complex script (`cs`: Arabic, Hebrew,
 * the Indic scripts with Sinhala and Tamil, Thai, …) — by the character's
 * script, and when the theme leaves the East Asian or complex face empty it
 * takes the theme's face for that script (`<a:font script="Sinh" …/>`).
 *
 * A run is split where its script changes, so each piece can be drawn in its
 * own face. Spaces, digits and marks belong to the piece they sit in (or the
 * next one, at the start), so a Sinhala word's joiners and the spaces between
 * its words stay with it. Pure.
 */

// [first, last, kind, theme script code]
const RANGES = [
  [0x0590, 0x05ff, 'cs', 'Hebr'], [0x0600, 0x06ff, 'cs', 'Arab'], [0x0700, 0x074f, 'cs', 'Syrc'],
  [0x0750, 0x077f, 'cs', 'Arab'], [0x0780, 0x07bf, 'cs', 'Thaa'], [0x08a0, 0x08ff, 'cs', 'Arab'],
  [0x0900, 0x097f, 'cs', 'Deva'], [0x0980, 0x09ff, 'cs', 'Beng'], [0x0a00, 0x0a7f, 'cs', 'Guru'],
  [0x0a80, 0x0aff, 'cs', 'Gujr'], [0x0b00, 0x0b7f, 'cs', 'Orya'], [0x0b80, 0x0bff, 'cs', 'Taml'],
  [0x0c00, 0x0c7f, 'cs', 'Telu'], [0x0c80, 0x0cff, 'cs', 'Knda'], [0x0d00, 0x0d7f, 'cs', 'Mlym'],
  [0x0d80, 0x0dff, 'cs', 'Sinh'], [0x0e00, 0x0e7f, 'cs', 'Thai'], [0x0e80, 0x0eff, 'cs', 'Laoo'],
  [0x0f00, 0x0fff, 'cs', 'Tibt'], [0x1000, 0x109f, 'cs', 'Mymr'], [0x1100, 0x11ff, 'ea', 'Hang'],
  [0x1780, 0x17ff, 'cs', 'Khmr'], [0x1800, 0x18af, 'cs', 'Mong'],
  [0x2e80, 0x2fdf, 'ea', 'Han'], [0x3000, 0x303f, 'ea', 'Han'], [0x3040, 0x30ff, 'ea', 'Jpan'],
  [0x3100, 0x312f, 'ea', 'Hant'], [0x3130, 0x318f, 'ea', 'Hang'], [0x3190, 0x31ef, 'ea', 'Han'],
  [0x31f0, 0x31ff, 'ea', 'Jpan'], [0x3200, 0x4dbf, 'ea', 'Han'], [0x4e00, 0x9fff, 'ea', 'Han'],
  [0xa000, 0xa4cf, 'ea', 'Yiii'], [0xac00, 0xd7af, 'ea', 'Hang'], [0xf900, 0xfaff, 'ea', 'Han'],
  [0xfb1d, 0xfb4f, 'cs', 'Hebr'], [0xfb50, 0xfdff, 'cs', 'Arab'], [0xfe30, 0xfe4f, 'ea', 'Han'],
  [0xfe70, 0xfefe, 'cs', 'Arab'], [0xff00, 0xffef, 'ea', 'Han'], [0x20000, 0x3ffff, 'ea', 'Han'],
];

const LETTER = /\p{L}/u;

// A character → { kind, script }, or null for one that takes its neighbour's.
function classify(char) {
  const cp = char.codePointAt(0);
  if (cp >= 0x0590) {
    let lo = 0;
    let hi = RANGES.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const [first, last, kind, script] = RANGES[mid];
      if (cp < first) hi = mid - 1;
      else if (cp > last) lo = mid + 1;
      else return { kind, script };
    }
  }
  return LETTER.test(char) ? { kind: 'latin', script: null } : null;
}

// Han characters are Japanese, Korean or Chinese by the run's language.
function hanScript(langs) {
  for (const lang of langs) {
    const l = String(lang || '').toLowerCase();
    if (l.startsWith('ja')) return 'Jpan';
    if (l.startsWith('ko')) return 'Hang';
    if (/^zh-(tw|hk|mo|hant)/.test(l)) return 'Hant';
    if (l.startsWith('zh')) return 'Hans';
  }
  return 'Hans';
}

/**
 * A run's text → its pieces, `[{ text, kind: 'latin'|'ea'|'cs', script }]`
 * (`script` the theme's code — 'Sinh', 'Jpan', … — or null for Latin).
 * `langs` the run's languages (`lang`, `altLang`) for Han characters.
 */
export function splitScripts(text, langs = []) {
  const pieces = [];
  let current = null;
  let pending = '';
  for (const char of String(text)) {
    const c = classify(char);
    if (!c) {
      if (current) current.text += char;
      else pending += char;
      continue;
    }
    const sameCs = current?.kind === 'cs' && c.kind === 'cs' && current.script === c.script;
    if (current && current.kind === c.kind && (c.kind !== 'cs' || sameCs)) {
      current.text += char;
      if (c.kind === 'ea') current.marks.add(c.script);
      continue;
    }
    current = { text: pending + char, kind: c.kind, script: c.script, marks: new Set([c.script]) };
    pending = '';
    pieces.push(current);
  }
  if (!current) return [{ text: pending, kind: 'latin', script: null }];
  return pieces.map(({ text: t, kind, script, marks }) => {
    if (kind !== 'ea') return { text: t, kind, script };
    // An East Asian piece: kana makes it Japanese, Hangul Korean, Bopomofo
    // Traditional Chinese; plain Han follows the language.
    let s = null;
    for (const mark of ['Jpan', 'Hang', 'Hant', 'Yiii']) if (!s && marks.has(mark)) s = mark;
    return { text: t, kind, script: s || hanScript(langs) };
  });
}
