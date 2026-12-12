// Fonts an Office file names that this computer may not have. Pure.
//
// Every name in a font list keeps its close Windows twin right after it, and
// the list ends in the generic family its first font belongs to — so a font
// that is missing is drawn in the nearest one Windows has, never in the
// browser's default serif. LibreOffice packs its own alternatives into one
// name with ';' ("Liberation Sans;Arial"), so each name is split there too.

// A font Office or LibreOffice writes → the Windows font that looks most like it.
const CLOSE_FONTS = new Map([
  ['liberation sans', 'Arial'],
  ['liberation sans narrow', 'Arial Narrow'],
  ['liberation serif', 'Times New Roman'],
  ['liberation mono', 'Courier New'],
  ['arimo', 'Arial'],
  ['tinos', 'Times New Roman'],
  ['cousine', 'Courier New'],
  ['dejavu sans', 'Verdana'],
  ['dejavu serif', 'Georgia'],
  ['dejavu sans mono', 'Consolas'],
  ['carlito', 'Calibri'],
  ['caladea', 'Cambria'],
  ['helvetica', 'Arial'],
  ['helvetica neue', 'Arial'],
  ['times', 'Times New Roman'],
  ['courier', 'Courier New'],
  ['aptos', 'Segoe UI'],
  ['aptos display', 'Segoe UI'],
  ['aptos narrow', 'Arial Narrow'],
  ['open sans', 'Segoe UI'],
  ['noto sans', 'Segoe UI'],
  ['roboto', 'Segoe UI'],
  ['lato', 'Segoe UI'],
  ['source sans pro', 'Segoe UI'],
  ['noto serif', 'Georgia'],
  ['palatino', 'Palatino Linotype'],
  ['book antiqua', 'Palatino Linotype'],
  ['menlo', 'Consolas'],
  ['monaco', 'Consolas'],
  ['sf mono', 'Consolas'],
]);

const GENERIC = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui|ui-serif|ui-sans-serif|ui-monospace|math|emoji|fangsong|inherit|initial|unset|revert)$/i;
const MONO = /mono|courier|consol|code/;
const SERIF = /serif|times|georgia|cambria|garamond|book|palatino|minion|constantia|caladea|tinos|baskerville|bodoni|caslon|literata|merriweather|playfair/;

/** A CSS font list's names, in order, unquoted ("'A B', C;D" → [A B, C, D]). */
export function fontNames(value) {
  const names = [];
  String(value ?? '').replace(/\s*(?:'([^']*)'|"([^"]*)"|([^,]+))/g, (_m, single, double, bare) => {
    names.push(single ?? double ?? bare);
    return '';
  });
  return names
    .flatMap((name) => name.split(';'))
    .map((name) => name.trim())
    .filter(Boolean);
}

// The generic family a font belongs to, from its name.
function genericFor(name) {
  const key = String(name || '').toLowerCase();
  if (MONO.test(key)) return 'monospace';
  if (SERIF.test(key) && !/sans/.test(key)) return 'serif';
  return 'sans-serif';
}

/**
 * A font list with each name's Windows twin after it and a generic family at
 * the end. A list that uses a variable (`var(--…)`) is left as it is: the
 * variable's own value is mended where it is declared.
 */
export function withFontFallback(value) {
  const text = String(value ?? '').trim();
  if (!text || /var\(/i.test(text)) return text;
  const list = [];
  let generic = null;
  for (const name of fontNames(text)) {
    if (GENERIC.test(name)) {
      generic = generic || name.toLowerCase();
      continue;
    }
    if (/droid sans fallback/i.test(name)) continue;
    if (!list.some((n) => n.toLowerCase() === name.toLowerCase())) list.push(name);
    const close = CLOSE_FONTS.get(name.toLowerCase());
    if (close && !list.some((n) => n.toLowerCase() === close.toLowerCase())) list.push(close);
  }
  if (!list.length) return generic || text;
  const tail = generic && !/^(inherit|initial|unset|revert)$/.test(generic) ? generic : genericFor(list[0]);
  return [...list.map((name) => `"${name.replace(/["\\]/g, '')}"`), tail].join(', ');
}

/**
 * A stylesheet with every `font-family` (and every `--…-font` variable a
 * Word theme declares) given its fallbacks.
 */
export function fixFontFamiliesInCss(css) {
  return String(css ?? '').replace(
    /((?:^|[;{\s])(?:font-family|--[\w-]*font)\s*:\s*)((?:'[^']*'|"[^"]*"|[^;}'"])+)/gi,
    (_m, head, value) => {
      const trail = /\s*$/.exec(value)[0];
      const important = /!\s*important\s*$/i.test(value);
      const list = value.replace(/!\s*important\s*$/i, '').trim();
      return `${head}${withFontFallback(list)}${important ? ' !important' : ''}${trail}`;
    },
  );
}
