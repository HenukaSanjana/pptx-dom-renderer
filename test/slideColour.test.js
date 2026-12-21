import { describe, expect, test } from 'vitest';
import { parseXml } from '../src/pptxDeck.js';
import { cssColour, hexColour, readColour, schemeColour } from '../src/slides/slideColour.js';

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
// Adds the drawing namespace to the first tag, then reads the colour.
const colourFrom = (xml, ctx) => readColour(parseXml(xml.replace(/^<a:(\w+)/, `<a:$1 ${A}`)).documentElement, ctx);

describe('hexColour', () => {
  test('reads 6-digit and 3-digit hex colours', () => {
    expect(hexColour('1F2A3B')).toEqual({ r: 31, g: 42, b: 59, a: 1 });
    expect(hexColour('#abc')).toEqual({ r: 170, g: 187, b: 204, a: 1 });
  });

  test('gives null for something that is not a colour', () => {
    expect(hexColour('zzz')).toBeNull();
    expect(hexColour('')).toBeNull();
  });
});

describe('cssColour', () => {
  test('a solid colour becomes #rrggbb', () => {
    expect(cssColour({ r: 255, g: 0, b: 0, a: 1 })).toBe('#ff0000');
  });

  test('a see-through colour becomes rgba()', () => {
    expect(cssColour({ r: 255, g: 0, b: 0, a: 0.5 })).toBe('rgba(255, 0, 0, 0.5)');
  });

  test('no colour is transparent', () => {
    expect(cssColour(null)).toBe('transparent');
  });
});

describe('schemeColour', () => {
  const scheme = { dk1: '000000', lt1: 'FFFFFF', accent1: '4472C4' };

  test('"tx1" (text) is the dark colour by default', () => {
    expect(cssColour(schemeColour('tx1', { scheme }))).toBe('#000000');
  });

  test("a slide's colour map can swap it (white text on a dark slide)", () => {
    expect(cssColour(schemeColour('tx1', { scheme, map: { tx1: 'lt1' } }))).toBe('#ffffff');
  });
});

describe('readColour', () => {
  test('reads a plain colour', () => {
    expect(cssColour(colourFrom('<a:srgbClr val="4472C4"/>'))).toBe('#4472c4');
  });

  test('applies changes inside it, like "50% brightness"', () => {
    expect(cssColour(colourFrom('<a:srgbClr val="FF0000"><a:lumMod val="50000"/></a:srgbClr>'))).toBe('#800000');
  });

  test('applies see-through (alpha)', () => {
    expect(cssColour(colourFrom('<a:srgbClr val="000000"><a:alpha val="25000"/></a:srgbClr>'))).toBe('rgba(0, 0, 0, 0.25)');
  });

  test('reads a theme colour through the theme', () => {
    expect(cssColour(colourFrom('<a:schemeClr val="accent1"/>', { scheme: { accent1: '4472C4' } }))).toBe('#4472c4');
  });

  test('reads a named colour', () => {
    expect(cssColour(colourFrom('<a:prstClr val="black"/>'))).toBe('#000000');
  });
});
