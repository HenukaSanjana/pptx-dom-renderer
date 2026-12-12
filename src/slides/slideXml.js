/**
 * Small readers over a PowerPoint part's XML: children by local name — the drawer reads `p:`, `a:` and `dsp:`
 * shapes alike — numbers, and the file's units turned into points, the unit a
 * slide is laid out in (one point drawn as one px; the host scales the page).
 */
export const EMU_PER_PT = 12700;
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** An element's children named `name` (any namespace). */
export const kids = (el, name) => {
  const out = [];
  for (const child of el?.children || []) if (child.localName === name) out.push(child);
  return out;
};

/** The first child named `name`, or null. */
export const kid = (el, name) => {
  for (const child of el?.children || []) if (child.localName === name) return child;
  return null;
};

/** Down a path of children: `path(sp, 'spPr', 'xfrm', 'off')`. */
export const path = (el, ...names) => names.reduce((at, name) => kid(at, name), el);

/** The first descendant named `name`, or null. */
export const find = (el, name) => (el ? el.getElementsByTagNameNS('*', name)[0] || null : null);

/** Every descendant named `name`. */
export const findAll = (el, name) => (el ? [...el.getElementsByTagNameNS('*', name)] : []);

/** An attribute as a number, or `fallback` when absent or not a number. */
export const num = (el, name, fallback = undefined) => {
  const raw = el?.getAttribute?.(name);
  if (raw === null || raw === undefined || raw === '') return fallback;
  const n = Number(raw);
  return Number.isFinite(n) ? n : fallback;
};

/** An attribute's text, or `fallback` when absent. */
export const str = (el, name, fallback = undefined) => {
  const raw = el?.getAttribute?.(name);
  return raw === null || raw === undefined ? fallback : raw;
};

/** An OOXML boolean ("1" / "true" / "on"), or `fallback` when absent. */
export const bool = (el, name, fallback = undefined) => {
  const raw = el?.getAttribute?.(name);
  if (raw === null || raw === undefined) return fallback;
  return raw === '1' || raw === 'true' || raw === 'on';
};

/** EMUs → points. */
export const emu = (value) => value / EMU_PER_PT;

/** An attribute in EMUs, as points. */
export const emuAttr = (el, name, fallback = undefined) => {
  const n = num(el, name);
  return n === undefined ? fallback : emu(n);
};

/** A relationship id (`r:id`, `r:embed`, `r:link`, …) on an element. */
export const relId = (el, name = 'id') => el?.getAttributeNS?.(NS_R, name) || el?.getAttribute?.(`r:${name}`) || '';

/** A 60000ths-of-a-degree angle attribute, in degrees. */
export const angleAttr = (el, name, fallback = 0) => {
  const n = num(el, name);
  return n === undefined ? fallback : n / 60000;
};

/** A percentage attribute (100000 = 100%), as a share (1 = 100%). */
export const shareAttr = (el, name, fallback = undefined) => {
  const raw = el?.getAttribute?.(name);
  if (raw === null || raw === undefined || raw === '') return fallback;
  // Strict files write "50%"; transitional ones 50000.
  if (/%$/.test(raw)) return Number.parseFloat(raw) / 100;
  const n = Number(raw);
  return Number.isFinite(n) ? n / 100000 : fallback;
};
