// A shape's outline: every Office preset shape is there with its text box, a
// file's own handle values change it, an outline the file draws itself is
// read, and a broken one still draws.

import { describe, expect, test } from 'vitest';
import { OFFICE_PRESET_GEOMETRY } from '../src/data/officePresetGeometry.js';
import { drawGeometry, readCustomGeometry, readGeometry } from '../src/slides/slideGeometry.js';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const spPr = (inner) => new DOMParser().parseFromString(`<p:spPr xmlns:p="urn:p" ${A}>${inner}</p:spPr>`, 'application/xml').documentElement;

describe('slide geometry', () => {
  test('has every preset shape, each drawing something finite at a slide’s sizes', () => {
    const names = Object.keys(OFFICE_PRESET_GEOMETRY);
    expect(names.length).toBe(187);
    for (const name of names) {
      const drawn = drawGeometry({ def: OFFICE_PRESET_GEOMETRY[name], adjust: null }, 120, 80);
      expect(drawn.paths.length, name).toBeGreaterThan(0);
      expect(drawn.paths.every((p) => !/NaN|Infinity/.test(p.d)), name).toBe(true);
    }
  });

  test('reads a preset with the file’s own handle value, and its text box', () => {
    const plain = drawGeometry(readGeometry(spPr('<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>')), 200, 100);
    const round = drawGeometry(readGeometry(spPr('<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>')), 200, 100);
    expect(round.paths[0].d).not.toBe(plain.paths[0].d);
    // An ellipse's words sit inside it, not in its corners.
    const ellipse = drawGeometry(readGeometry(spPr('<a:prstGeom prst="ellipse"/>')), 200, 100);
    expect(ellipse.text.l).toBeGreaterThan(20);
    expect(ellipse.text.r).toBeLessThan(180);
    // A flat line keeps its 0 height.
    const line = drawGeometry(readGeometry(spPr('<a:prstGeom prst="line"/>')), 200, 0);
    expect(line.paths[0].d).toMatch(/^M0 0 L200 0(\.0\d)?$/);
  });

  test('reads an outline the file draws itself, in its own coordinate space', () => {
    const cust = spPr(`<a:custGeom><a:avLst/><a:gdLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst>
<a:path w="10" h="10"><a:moveTo><a:pt x="0" y="10"/></a:moveTo><a:lnTo><a:pt x="5" y="0"/></a:lnTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo><a:close/></a:path>
<a:path w="10" h="10" fill="none" stroke="0"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="0"/></a:lnTo></a:path></a:pathLst></a:custGeom>`);
    const def = readCustomGeometry(cust.firstElementChild);
    expect(def.p[1]).toMatchObject({ nf: 1, ns: 1 });
    const drawn = drawGeometry(readGeometry(cust), 100, 50);
    expect(drawn.paths[0].d).toBe('M0 50 L50 0 L100 50 Z');
    expect(drawn.text).toEqual({ l: 0, t: 0, r: 100, b: 50 });
  });

  test('draws a rectangle for no outline or a broken one', () => {
    expect(drawGeometry(null, 10, 5).paths[0].d).toBe('M0 0 L10 0 L10 5 L0 5 Z');
    const broken = { def: { av: [], gd: [['x', 'nonsense 1 2']], p: [{ c: [['M', 'x', 0]] }] }, adjust: null };
    expect(drawGeometry(broken, 10, 5).paths[0].d).toBe('M0 0 L10 0 L10 5 L0 5 Z');
    expect(readGeometry(spPr('<a:prstGeom prst="notAShape"/>'))).toBeNull();
  });
});
