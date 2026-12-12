import { OFFICE_TEXT_WARPS } from '../data/officePresetGeometry.js';
import { evaluatePreset } from '../presetEval.js';
import { adjustValues } from './slideGeometry.js';
import { kid, str } from './slideXml.js';

/**
 * WordArt's bends: the 40 shapes
 * PowerPoint's Text Effects → Transform lays words along or into
 * (`a:prstTxWarp`), from the standard's definitions (OFFICE_TEXT_WARPS,
 * generated into data/officePresetGeometry.js) evaluated at the text box's
 * size by the shapes engine. Pure: it places letters, the drawer draws them.
 *
 * Two kinds, as PowerPoint draws them:
 *   follow — Arch Up / Down, Circle, Button: each line's letters stand on a
 *            path at their own size, from its start (or its middle / end for
 *            a centred / right-aligned line), shrunk only if the line is
 *            longer than the path; Button's three paths take a line each.
 *   fill   — every other bend: its paths come in pairs, a top and a bottom
 *            edge, and each pair's band is filled by its line(s), stretched
 *            to the band's whole width and height — the height of the
 *            letters' own ink (`line.ink`: how far they reach above and
 *            below the baseline) when it was measured.
 *
 * A letter's place is a CSS matrix that takes its box — its width, from the
 * top of the font's ascent (0) to the bottom of its descent (a + d), the
 * baseline at a — onto the slide.
 *
 *   warp:   { prst, adjust }
 *   guides: { kind: 'follow'|'fill', paths: [{ pts, lens, length, byX }] }
 *   line:   { align, glyphs: [{ w, a, d }], ink?: { a, d } }
 *           →  [[a, b, c, d, e, f] per glyph]
 */

const FOLLOW = new Set(['textArchUp', 'textArchDown', 'textCircle', 'textButton']);

/** A body's bend (`a:prstTxWarp`) → `{ prst, adjust }`, or null for none (`textNoShape`) or one unknown. */
export function readTextWarp(el) {
  const prst = str(el, 'prst', 'textNoShape');
  if (!OFFICE_TEXT_WARPS[prst]) return null;
  return { prst, adjust: adjustValues(kid(el, 'avLst')) };
}

// A path's sampled points, with the length run up to each.
function polyline(path) {
  const pts = path.parts.flatMap((part, i) => (i === 0 ? part.points : part.points.slice(1)));
  const lens = [0];
  for (let i = 1; i < pts.length; i += 1) {
    lens.push(lens[i - 1] + Math.hypot(pts[i][0] - pts[i - 1][0], pts[i][1] - pts[i - 1][1]));
  }
  // A path of lines and curves is followed across (by x), an arc around (by length).
  const byX = !path.cmds.some(([op]) => op === 'A') && pts.length > 1 && pts.at(-1)[0] - pts[0][0] > 1e-6
    && pts.every((p, i) => i === 0 || p[0] >= pts[i - 1][0] - 1e-6);
  return { pts, lens, length: lens.at(-1), byX };
}

/**
 * A bend evaluated in a w × h text box (the whole box: PowerPoint bends over
 * its margins), or null when it has nothing to follow. Its arcs' angles are
 * the ellipse's own — PowerPoint's arches are twice as long as the shapes'
 * reading would make them (measured on its pictures).
 */
export function warpGuides(warp, w, h) {
  const def = OFFICE_TEXT_WARPS[warp?.prst];
  if (!def) return null;
  const evaluated = evaluatePreset(def, w, h, { adjust: warp.adjust, min: 0.01, fine: true, plainAngles: true });
  const paths = evaluated.paths.map(polyline).filter((p) => p.pts.length > 1);
  if (!paths.length) return null;
  const kind = FOLLOW.has(warp.prst) ? 'follow' : 'fill';
  if (kind === 'fill' && paths.length < 2) return null;
  return { kind, paths };
}

// The point `s` along a path, and the way it runs there (radians).
function atLength(path, s) {
  const { pts, lens, length } = path;
  const at = Math.max(0, Math.min(length, s));
  let i = 1;
  while (i < pts.length - 1 && lens[i] < at) i += 1;
  const [x0, y0] = pts[i - 1];
  const [x1, y1] = pts[i];
  const span = lens[i] - lens[i - 1];
  const k = span > 1e-9 ? (at - lens[i - 1]) / span : 0;
  return { x: x0 + (x1 - x0) * k, y: y0 + (y1 - y0) * k, angle: Math.atan2(y1 - y0, x1 - x0) };
}

// The point a share `t` (0–1) of the way along a path: across it by x, or along it.
function atShare(path, t) {
  if (!path.byX) return atLength(path, t * path.length);
  const { pts } = path;
  const x = pts[0][0] + t * (pts.at(-1)[0] - pts[0][0]);
  let i = 1;
  while (i < pts.length - 1 && pts[i][0] < x) i += 1;
  const [x0, y0] = pts[i - 1];
  const [x1, y1] = pts[i];
  const k = x1 - x0 > 1e-9 ? (x - x0) / (x1 - x0) : 0;
  return { x, y: y0 + (y1 - y0) * k };
}

const r4 = (v) => Math.round(v * 1e4) / 1e4;
const height = (line) => Math.max(0, ...line.glyphs.map((g) => g.a + g.d));
const width = (line) => line.glyphs.reduce((sum, g) => sum + g.w, 0);
// How far a line's letters reach above and below its baseline: their own
// ink when it was measured, else the font's ascent and descent.
const inkOf = (line) => line.ink || { a: Math.max(0, ...line.glyphs.map((g) => g.a)), d: Math.max(0, ...line.glyphs.map((g) => g.d)) };

// Follow: each letter stands on its path, turned with it.
function followLines(guides, lines) {
  const { paths } = guides;
  let drop = 0;
  return lines.map((line, i) => {
    const path = paths[Math.min(i, paths.length - 1)];
    // Lines past the last path stand under the one before, a line lower.
    if (i >= paths.length) drop += height(lines[i - 1]);
    const total = width(line);
    if (!total) return line.glyphs.map(() => null);
    const k = total > path.length ? path.length / total : 1;
    const slack = path.length - total * k;
    let s = line.align === 'center' ? slack / 2 : line.align === 'right' ? slack : 0;
    return line.glyphs.map((g) => {
      const p = atLength(path, s + (g.w * k) / 2);
      s += g.w * k;
      const cos = Math.cos(p.angle) * k;
      const sin = Math.sin(p.angle) * k;
      // The letter's foot (its width's middle, on the baseline) on the point,
      // pushed down (to the right of the way the path runs) for a later line.
      const x = p.x - Math.sin(p.angle) * drop;
      const y = p.y + Math.cos(p.angle) * drop;
      const u = g.w / 2;
      return [cos, sin, -sin, cos, x - cos * u + sin * g.a, y - sin * u - cos * g.a].map(r4);
    });
  });
}

// Fill: each band's lines share its height; each line spans its width.
function fillLines(guides, lines) {
  const { paths } = guides;
  const bands = [];
  for (let i = 0; i + 1 < paths.length; i += 2) bands.push([paths[i], paths[i + 1]]);
  const placed = lines.map(() => null);
  // A line with no words takes no room; the rest go one to a band, the last
  // band taking any left over.
  const shown = lines.map((line, i) => i).filter((i) => width(lines[i]) > 0);
  bands.forEach(([top, bottom], b) => {
    const mine = shown.filter((_, n) => Math.min(n, bands.length - 1) === b);
    const tall = (line) => {
      const ink = inkOf(line);
      return ink.a + ink.d || 1;
    };
    const total = mine.reduce((sum, i) => sum + tall(lines[i]), 0);
    let from = 0;
    for (const i of mine) {
      const line = lines[i];
      const ink = inkOf(line);
      const share = tall(line) / total;
      const v0 = from;
      const v1 = from + share;
      from = v1;
      const W = width(line);
      const at = (t, v) => {
        const p = atShare(top, t);
        const q = atShare(bottom, t);
        return [p.x + (q.x - p.x) * v, p.y + (q.y - p.y) * v];
      };
      let x = 0;
      placed[i] = line.glyphs.map((g) => {
        const t0 = x / W;
        const t1 = (x + g.w) / W;
        x += g.w;
        if (!g.w) return null;
        const tm = (t0 + t1) / 2;
        const vm = (v0 + v1) / 2;
        // The line's ink, in the letter's box: from its top (a − ink.a) to
        // its foot (a + ink.d), stretched over the band.
        const gh = ink.a + ink.d || 1;
        const inkTop = g.a - ink.a;
        const [lx, ly] = at(t0, vm);
        const [rx, ry] = at(t1, vm);
        const [tx, ty] = at(tm, v0);
        const [bx, by] = at(tm, v1);
        const [cx, cy] = at(tm, vm);
        const a = (rx - lx) / g.w;
        const bb = (ry - ly) / g.w;
        const c = (bx - tx) / gh;
        const d = (by - ty) / gh;
        const mid = inkTop + gh / 2;
        return [a, bb, c, d, cx - a * (g.w / 2) - c * mid, cy - bb * (g.w / 2) - d * mid].map(r4);
      });
    }
  });
  return placed.map((p, i) => p || lines[i].glyphs.map(() => null));
}

/**
 * Every letter's matrix, line by line (null for one not drawn — a letter of a
 * line with no room). `lines` are the text's lines, each its letters' sizes.
 */
export function layoutWarp(guides, lines) {
  return guides.kind === 'follow' ? followLines(guides, lines) : fillLines(guides, lines);
}
