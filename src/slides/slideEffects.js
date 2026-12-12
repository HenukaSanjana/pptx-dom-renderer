import { readColour } from './slideColour.js';
import { readFill } from './slideFill.js';
import { angleAttr, bool, emuAttr, kid, shareAttr } from './slideXml.js';

/**
 * Shape and word effects, read into plain data — shadows, glow, soft edges
 * and reflections; 3D bevels and turns are drawn flat, so they are not read
 * at all.
 *
 *   effects: { outer, inner, glow, softEdge, reflection, overlay } (each null when absent)
 *     outer / inner: { colour, blur, dx, dy, sx, sy, rotWithShape }
 *     glow:          { colour, radius }
 *     softEdge:      radius
 *     reflection:    { blur, startAlpha, startPos, endAlpha, endPos, dist, dir, sx, sy }
 *     overlay:       { fill, blend } — a fill laid over the shape's own, blended
 *                    ('mult', 'screen', 'darken', 'lighten', 'over')
 *
 * Lengths in points; `dx` / `dy` the shadow's offset on the slide.
 */

// A shadow's offset from its distance and direction (clockwise from the right).
function offset(el) {
  const dist = emuAttr(el, 'dist', 0);
  const dir = (angleAttr(el, 'dir', 0) * Math.PI) / 180;
  return { dx: dist * Math.cos(dir), dy: dist * Math.sin(dir) };
}

function shadow(el, ctx) {
  const colour = readColour(el, ctx);
  if (!colour) return null;
  return {
    colour,
    blur: emuAttr(el, 'blurRad', 0),
    ...offset(el),
    sx: shareAttr(el, 'sx', 1),
    sy: shareAttr(el, 'sy', 1),
    rotWithShape: bool(el, 'rotWithShape', true),
  };
}

/** An `a:effectLst` → effects, or null when it draws nothing. */
export function readEffectList(effectLst, ctx) {
  if (!effectLst) return null;
  const outerEl = kid(effectLst, 'outerShdw') || kid(effectLst, 'prstShdw');
  const innerEl = kid(effectLst, 'innerShdw');
  const glowEl = kid(effectLst, 'glow');
  const softEl = kid(effectLst, 'softEdge');
  const reflEl = kid(effectLst, 'reflection');
  const overlayEl = kid(effectLst, 'fillOverlay');
  const overlayFill = overlayEl ? readFill(overlayEl, ctx) : null;
  const glowColour = glowEl ? readColour(glowEl, ctx) : null;
  const effects = {
    outer: outerEl ? shadow(outerEl, ctx) : null,
    inner: innerEl ? shadow(innerEl, ctx) : null,
    glow: glowColour ? { colour: glowColour, radius: emuAttr(glowEl, 'rad', 0) } : null,
    softEdge: softEl ? emuAttr(softEl, 'rad', 0) || null : null,
    reflection: reflEl ? {
      blur: emuAttr(reflEl, 'blurRad', 0),
      startAlpha: shareAttr(reflEl, 'stA', 1),
      startPos: shareAttr(reflEl, 'stPos', 0),
      endAlpha: shareAttr(reflEl, 'endA', 0),
      endPos: shareAttr(reflEl, 'endPos', 1),
      dist: emuAttr(reflEl, 'dist', 0),
      dir: angleAttr(reflEl, 'dir', 0),
      sx: shareAttr(reflEl, 'sx', 1),
      sy: shareAttr(reflEl, 'sy', 1),
    } : null,
    overlay: overlayFill && overlayFill.type !== 'none' ? { fill: overlayFill, blend: overlayEl.getAttribute('blend') || 'over' } : null,
  };
  if (effects.glow && !(effects.glow.radius > 0)) effects.glow = null;
  return Object.values(effects).some(Boolean) ? effects : null;
}

/**
 * A shape's effects: the first of its property elements (`spPr`, highest
 * first) that has an effect list — an empty one means none — else its shape
 * style's `effectRef`, a theme effect style read with the reference's colour.
 */
export function shapeEffects(props, style, ctx) {
  for (const p of props) {
    const list = kid(p, 'effectLst');
    if (list) return readEffectList(list, ctx);
  }
  const ref = kid(style, 'effectRef');
  const idx = Number(ref?.getAttribute('idx') || 0);
  if (!ref || !(idx > 0)) return null;
  const effectStyle = ctx.theme?.effects?.[idx - 1];
  const ph = readColour(ref, ctx);
  return readEffectList(kid(effectStyle, 'effectLst'), ph ? { ...ctx, ph } : ctx);
}
