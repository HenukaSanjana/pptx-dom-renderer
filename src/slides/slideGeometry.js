import { OFFICE_PRESET_GEOMETRY } from '../data/officePresetGeometry.js';
import { evaluatePreset } from '../presetEval.js';
import { kid, kids, num, str } from './slideXml.js';

/**
 * A shape's outline: one of Office's 187 preset shapes (`a:prstGeom`, with
 * the file's own handle values) or an outline the file draws itself
 * (`a:custGeom`), evaluated at the shape's size by the shapes engine
 * (presetEval.js).
 *
 *   geometry: { def, adjust }   (read from the file; null → a plain rectangle)
 *   drawn:    { paths: [{ d, filled, stroked, shade }], text: { l, t, r, b } }
 */

const asToken = (v) => (typeof v === 'string' && /^-?\d+(\.\d+)?$/.test(v) ? Number(v) : v);

const guides = (list) => kids(list, 'gd').map((gd) => [str(gd, 'name', ''), String(str(gd, 'fmla', 'val 0')).trim()]);

// A handle value written as a plain number (`val 25000`); anything else is
// left to the definition. (WordArt's bends read theirs the same way.)
export function adjustValues(avLst) {
  const out = {};
  for (const [name, fmla] of guides(avLst)) {
    const m = /^val\s+(-?\d+(?:\.\d+)?)$/.exec(fmla);
    if (name && m) out[name] = Number(m[1]);
  }
  return out;
}

const OPS = { moveTo: 'M', lnTo: 'L', quadBezTo: 'Q', cubicBezTo: 'C' };

/** An `a:custGeom` → a definition the engine reads (`{ av, gd, p, t }`). */
export function readCustomGeometry(custGeom) {
  const paths = kids(kid(custGeom, 'pathLst'), 'path').map((el) => {
    const out = { c: [] };
    const w = num(el, 'w');
    const h = num(el, 'h');
    if (w) out.w = w;
    if (h) out.h = h;
    const fill = str(el, 'fill');
    if (fill === 'none') out.nf = 1;
    else if (fill && fill !== 'norm') out.fm = fill;
    if (str(el, 'stroke') === 'false' || str(el, 'stroke') === '0') out.ns = 1;
    for (const step of el.children) {
      const op = OPS[step.localName];
      if (op) {
        out.c.push([op, ...kids(step, 'pt').flatMap((pt) => [asToken(str(pt, 'x', '0')), asToken(str(pt, 'y', '0'))])]);
      } else if (step.localName === 'arcTo') {
        out.c.push(['A', ...['wR', 'hR', 'stAng', 'swAng'].map((a) => asToken(str(step, a, '0')))]);
      } else if (step.localName === 'close') {
        out.c.push(['Z']);
      }
    }
    return out;
  });
  const rect = kid(custGeom, 'rect');
  const def = { av: guides(kid(custGeom, 'avLst')), gd: guides(kid(custGeom, 'gdLst')), p: paths };
  if (rect) def.t = ['l', 't', 'r', 'b'].map((a) => asToken(str(rect, a, a)));
  return def;
}

/** A properties element's outline (`spPr`) → `{ def, adjust }`, or null for a plain rectangle. */
export function readGeometry(spPr) {
  const prst = kid(spPr, 'prstGeom');
  if (prst) {
    const def = OFFICE_PRESET_GEOMETRY[str(prst, 'prst', 'rect')];
    return def ? { def, adjust: adjustValues(kid(prst, 'avLst')) } : null;
  }
  const cust = kid(spPr, 'custGeom');
  if (cust) {
    const def = readCustomGeometry(cust);
    return def.p.some((p) => p.c.length) ? { def, adjust: null } : null;
  }
  return null;
}

/** The name of a preset outline (`ellipse`, `line`, …), or '' (a rectangle or the file's own). */
export const presetName = (spPr) => str(kid(spPr, 'prstGeom'), 'prst', '');

const r2 = (n) => Math.round(n * 100) / 100;

function pathText(cmds) {
  return cmds.map(([op, ...a]) => {
    if (op === 'Z') return 'Z';
    if (op === 'A') return `A${r2(a[0])} ${r2(a[1])} 0 0 ${a[2]} ${r2(a[3])} ${r2(a[4])}`;
    return op + a.map(r2).join(' ');
  }).join(' ');
}

const RECT_PATHS = (w, h) => [{ d: `M0 0 L${r2(w)} 0 L${r2(w)} ${r2(h)} L0 ${r2(h)} Z`, filled: true, stroked: true, shade: null }];

/**
 * A geometry at w × h (points) → `{ paths, text, box }`; a broken definition
 * draws as a rectangle rather than not at all. `box` ({ x, y, w, h }): the box
 * of what is drawn — the one PowerPoint lays a gradient over (a pie's drawn
 * slice, not the whole circle's box).
 */
export function drawGeometry(geometry, w, h) {
  const whole = { l: 0, t: 0, r: w, b: h };
  const wholeBox = { x: 0, y: 0, w, h };
  if (!geometry) return { paths: RECT_PATHS(w, h), text: whole, box: wholeBox };
  try {
    const evaluated = evaluatePreset(geometry.def, w, h, { adjust: geometry.adjust, min: 0.01 });
    const paths = evaluated.paths
      .filter((p) => p.cmds.length)
      .map((p) => ({ d: pathText(p.cmds), filled: p.filled, stroked: p.stroked, shade: p.shade || null }));
    const t = evaluated.text;
    const ok = t && [t.l, t.t, t.r, t.b].every(Number.isFinite);
    const b = evaluated.bounds;
    const box = b && b.x1 - b.x0 > 0.01 && b.y1 - b.y0 > 0.01
      ? { x: b.x0, y: b.y0, w: b.x1 - b.x0, h: b.y1 - b.y0 } : wholeBox;
    return { paths, text: ok ? t : whole, box };
  } catch {
    return { paths: RECT_PATHS(w, h), text: whole, box: wholeBox };
  }
}
