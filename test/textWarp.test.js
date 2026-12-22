// WordArt's bends: the bend read from the body, letters standing on an arch
// from its start, and letters stretched to fill a band between two edges.

import { describe, expect, test } from 'vitest';
import { OFFICE_TEXT_WARPS } from '../src/data/officePresetGeometry.js';
import { layoutWarp, readTextWarp, warpGuides } from '../src/slides/textWarp.js';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const el = (xml) => new DOMParser().parseFromString(xml, 'application/xml').documentElement;
// Where a matrix takes a point of a letter's box.
const at = ([a, b, c, d, e, f], u, v) => [a * u + c * v + e, b * u + d * v + f];
const glyphs = (n, w = 10, a = 8, d = 2) => Array.from({ length: n }, () => ({ w, a, d }));

describe('textWarp', () => {
  test('has all forty bends and reads one with its handle', () => {
    expect(Object.keys(OFFICE_TEXT_WARPS)).toHaveLength(40);
    expect(readTextWarp(el(`<a:prstTxWarp ${A} prst="textArchUp"><a:avLst><a:gd name="adj" fmla="val 12795000"/></a:avLst></a:prstTxWarp>`)))
      .toEqual({ prst: 'textArchUp', adjust: { adj: 12795000 } });
    expect(readTextWarp(el(`<a:prstTxWarp ${A} prst="textNoShape"/>`))).toBeNull();
    expect(readTextWarp(el(`<a:prstTxWarp ${A} prst="textSparkle"/>`))).toBeNull();
  });

  test('stands an arch’s letters on its top half, from its left end, turned with it', () => {
    const guides = warpGuides({ prst: 'textArchUp', adjust: {} }, 200, 100);
    expect(guides.kind).toBe('follow');
    const [line] = layoutWarp(guides, [{ align: 'left', glyphs: glyphs(3) }]);
    // The first letter's foot is on the ellipse's left end, standing outward (up and left).
    const [fx, fy] = at(line[0], 5, 8);
    expect(Math.hypot(fx - 0, fy - 50)).toBeLessThan(6);
    const [hx] = at(line[0], 5, 0);
    expect(hx).toBeLessThan(fx);
    // Every foot lies on the ellipse.
    for (const m of line) {
      const [x, y] = at(m, 5, 8);
      expect(((x - 100) / 100) ** 2 + ((y - 50) / 50) ** 2).toBeCloseTo(1, 1);
    }
    // Centred: the middle letter's foot at the top of the arch.
    const [mid] = layoutWarp(guides, [{ align: 'center', glyphs: glyphs(3) }]);
    const [cx, cy] = at(mid[1], 5, 8);
    expect(cx).toBeCloseTo(100, 0);
    expect(cy).toBeCloseTo(0, 0);
  });

  test('shrinks a line longer than its path to fit it', () => {
    const guides = warpGuides({ prst: 'textArchUp', adjust: {} }, 200, 100);
    const [line] = layoutWarp(guides, [{ align: 'left', glyphs: glyphs(100) }]);
    const scale = Math.hypot(line[0][0], line[0][1]);
    expect(scale).toBeLessThan(0.3);
    const [x, y] = at(line.at(-1), 5, 8);
    expect(Math.hypot(x - 200, y - 50)).toBeLessThan(3);
  });

  test('stretches a line to fill a band, its letters from the top edge to the bottom', () => {
    const guides = warpGuides({ prst: 'textPlain', adjust: {} }, 300, 60);
    expect(guides.kind).toBe('fill');
    const [line] = layoutWarp(guides, [{ align: 'left', glyphs: glyphs(3) }]);
    expect(at(line[0], 0, 0)).toEqual([0, 0]);
    expect(at(line[2], 10, 10)).toEqual([300, 60]);
    // Two lines share the band; a line with no words takes none of it.
    const two = layoutWarp(guides, [{ glyphs: glyphs(2) }, { glyphs: [] }, { glyphs: glyphs(4) }]);
    expect(at(two[0][0], 0, 10)[1]).toBeCloseTo(30, 5);
    expect(at(two[2][0], 0, 0)[1]).toBeCloseTo(30, 5);
    expect(two[1]).toEqual([]);
    // Measured ink: the letters' tops to their baseline fill the band, not the font's box.
    const [inked] = layoutWarp(guides, [{ glyphs: glyphs(3), ink: { a: 6, d: 0 } }]);
    expect(at(inked[0], 0, 2)[1]).toBeCloseTo(0, 5);
    expect(at(inked[0], 0, 8)[1]).toBeCloseTo(60, 5);
  });

  test('follows a curved edge: an inflated band is taller in the middle', () => {
    const guides = warpGuides({ prst: 'textInflate', adjust: {} }, 200, 100);
    const [line] = layoutWarp(guides, [{ glyphs: glyphs(5) }]);
    const tall = (m) => Math.hypot(m[2], m[3]);
    expect(tall(line[2])).toBeGreaterThan(tall(line[0]) * 1.1);
  });
});
