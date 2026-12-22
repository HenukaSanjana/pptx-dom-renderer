import { describe, expect, test } from 'vitest';
import { OFFICE_PRESET_GEOMETRY, OFFICE_TEXT_WARPS } from '../src/data/officePresetGeometry.js';
import { evaluatePreset } from '../src/presetEval.js';

// Box sizes to draw every shape at: square, wide and tall, and flat (a line).
const SIZES = [[100, 100], [300, 40], [20, 200], [120, 0]];

// Every number in a shape's drawing commands, its bounds and its text box.
const numbersIn = ({ paths, bounds, text }) => [
  ...paths.flatMap((p) => p.cmds.flatMap(([, ...args]) => args)),
  ...Object.values(bounds),
  ...Object.values(text || {}),
];

describe('preset shapes', () => {
  test('all 187 Office shapes and 40 WordArt bends are there, as the README promises', () => {
    expect(Object.keys(OFFICE_PRESET_GEOMETRY)).toHaveLength(187);
    expect(Object.keys(OFFICE_TEXT_WARPS)).toHaveLength(40);
  });

  test('a rectangle is drawn corner to corner', () => {
    const rect = evaluatePreset(OFFICE_PRESET_GEOMETRY.rect, 100, 50);
    expect(rect.paths[0].cmds).toEqual([['M', 0, 0], ['L', 100, 0], ['L', 100, 50], ['L', 0, 50], ['Z']]);
    expect(rect.text).toEqual({ l: 0, t: 0, r: 100, b: 50 });
  });

  test('an adjust handle changes the shape (a rounded rectangle\'s corner)', () => {
    const corner = (adj) => evaluatePreset(OFFICE_PRESET_GEOMETRY.roundRect, 100, 100, { adjust: { adj } }).paths[0].cmds[0][2];
    expect(corner(0)).toBe(0);
    expect(corner(50000)).toBe(50); // 50% of the short side → fully round
  });

  // Its arcs are set out on a grid of its own, then stretched to the box.
  test.each([[100, 100], [220, 160], [100, 200]])('a cloud fills its box at %d × %d', (w, h) => {
    const { x0, y0, x1, y1 } = evaluatePreset(OFFICE_PRESET_GEOMETRY.cloud, w, h).bounds;
    expect(Math.abs(x0) / w).toBeLessThan(0.005);
    expect(Math.abs(y0) / h).toBeLessThan(0.005);
    expect(x1 / w).toBeCloseTo(1, 2);
    expect(y1 / h).toBeCloseTo(1, 2);
  });

  // The same options the drawer uses (slideGeometry.js and textWarp.js).
  test.each(Object.keys(OFFICE_PRESET_GEOMETRY))('shape "%s" draws at every size with real numbers', (name) => {
    for (const [w, h] of SIZES) {
      const drawn = evaluatePreset(OFFICE_PRESET_GEOMETRY[name], w, h, { min: 0.01 });
      expect(drawn.paths.length).toBeGreaterThan(0);
      expect(numbersIn(drawn).every(Number.isFinite)).toBe(true);
    }
  });

  test.each(Object.keys(OFFICE_TEXT_WARPS))('WordArt bend "%s" draws at every size with real numbers', (name) => {
    for (const [w, h] of SIZES) {
      const drawn = evaluatePreset(OFFICE_TEXT_WARPS[name], w, h, { min: 0.01, fine: true, plainAngles: true });
      expect(numbersIn(drawn).every(Number.isFinite)).toBe(true);
    }
  });
});
