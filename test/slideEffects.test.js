// Shape effects: shadows, glow, soft edges and reflections from the shape,
// else from its theme effect style.

import { describe, expect, test } from 'vitest';
import { hexOf } from '../src/slides/slideColour.js';
import { reflectionOf } from '../src/slides/slideDrawEffects.js';
import { readEffectList, shapeEffects } from '../src/slides/slideEffects.js';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const parse = (xml) => new DOMParser().parseFromString(xml.replace(/^<a:(\w+)/, `<a:$1 ${NS}`), 'application/xml').documentElement;
const ctx = { scheme: { accent1: '4472C4' }, map: {}, theme: { effects: [] } };

describe('readEffectList', () => {
  test('reads a shadow’s offset, blur and colour, a glow, a soft edge and a reflection', () => {
    const fx = readEffectList(parse(`<a:effectLst>
<a:outerShdw blurRad="50800" dist="38100" dir="5400000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>
<a:glow rad="127000"><a:schemeClr val="accent1"/></a:glow><a:softEdge rad="63500"/>
<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dist="12700" dir="5400000" sy="-100000"/></a:effectLst>`), ctx);
    expect(fx.outer).toMatchObject({ blur: 4, rotWithShape: false });
    expect(fx.outer.dx).toBeCloseTo(0);
    expect(fx.outer.dy).toBeCloseTo(3);
    expect(fx.outer.colour.a).toBeCloseTo(0.4);
    expect(fx.glow.radius).toBe(10);
    expect(hexOf(fx.glow.colour)).toBe('4472c4');
    expect(fx.softEdge).toBe(5);
    expect(fx.reflection).toMatchObject({ startAlpha: 0.5, endAlpha: 0.003, endPos: 0.55, dist: 1 });
    expect(fx.inner).toBeNull();
  });

  test('is null for an empty list', () => {
    expect(readEffectList(parse('<a:effectLst/>'), ctx)).toBeNull();
  });
});

describe('reflectionOf', () => {
  const reflection = { blur: 0, startAlpha: 0.5, startPos: 0, endAlpha: 0, endPos: 0.35, dist: 4, dir: 90, sx: 1, sy: -1 };

  test('lays a turned-over copy below the box, fading out by its end position', () => {
    expect(reflectionOf(reflection)).toEqual({
      above: false, dist: 4, fade: 'linear-gradient(to top, rgba(0, 0, 0, 0.5) 0%, rgba(0, 0, 0, 0) 35%, transparent 35%)',
    });
    expect(reflectionOf({ ...reflection, dir: 270 })).toMatchObject({ above: true, fade: expect.stringContaining('to bottom') });
  });

  test('draws nothing for a copy that isn’t turned over — it lies on the shape itself', () => {
    expect(reflectionOf({ ...reflection, sy: 1, dir: 0 })).toBeNull();
    expect(reflectionOf(null)).toBeNull();
  });
});

describe('shapeEffects', () => {
  const theme = { effects: [parse('<a:effectStyle><a:effectLst/></a:effectStyle>'),
    parse('<a:effectStyle><a:effectLst><a:outerShdw dist="12700"><a:schemeClr val="phClr"/></a:outerShdw></a:effectLst></a:effectStyle>')] };
  const style = parse('<a:style><a:effectRef idx="2"><a:schemeClr val="accent1"/></a:effectRef></a:style>');

  test('takes the theme’s effect style, in the reference’s colour', () => {
    const fx = shapeEffects([parse('<a:spPr/>')], style, { ...ctx, theme });
    expect(hexOf(fx.outer.colour)).toBe('4472c4');
  });

  test('lets a shape’s own empty list turn the theme’s effects off', () => {
    expect(shapeEffects([parse('<a:spPr><a:effectLst/></a:spPr>')], style, { ...ctx, theme })).toBeNull();
  });
});
