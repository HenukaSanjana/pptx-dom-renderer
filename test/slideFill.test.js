// Picture fills: a picture's recolouring is read in the file's order, and
// nothing is invented.

import { describe, expect, test } from 'vitest';
import { hexOf } from '../src/slides/slideColour.js';
import { readFillElement, readPictureFill } from '../src/slides/slideFill.js';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const parse = (xml) => new DOMParser().parseFromString(xml.replace(/^<a:(\w+)/, `<a:$1 ${NS}`), 'application/xml').documentElement;
const ctx = { scheme: { accent1: '4472C4' }, map: {}, rels: new Map([['rId1', { target: 'ppt/media/a.png' }]]) };

describe('readPictureFill', () => {
  test('reads greyscale, duotone, brightness / contrast and black and white, in order', () => {
    const fill = readPictureFill(parse(`<a:blipFill><a:blip r:embed="rId1"><a:grayscl/>
<a:duotone><a:prstClr val="black"/><a:schemeClr val="accent1"/></a:duotone>
<a:lum bright="20000" contrast="-40000"/><a:biLevel thresh="25000"/></a:blip></a:blipFill>`), ctx);
    expect(fill.media).toBe('ppt/media/a.png');
    expect(fill.recolour.map((s) => s.kind)).toEqual(['grayscale', 'duotone', 'lum', 'biLevel']);
    expect(hexOf(fill.recolour[1].dark)).toBe('000000');
    expect(hexOf(fill.recolour[1].light)).toBe('4472c4');
    expect(fill.recolour[2]).toEqual({ kind: 'lum', bright: 0.2, contrast: -0.4 });
    expect(fill.recolour[3].thresh).toBe(0.25);
  });

  test('has no recolouring for a plain picture, nor for an empty brightness setting', () => {
    const fill = readPictureFill(parse('<a:blipFill><a:blip r:embed="rId1"><a:lum/></a:blip><a:stretch/></a:blipFill>'), ctx);
    expect(fill.recolour).toEqual([]);
    expect(fill.tile).toBeNull();
  });
});

describe('readFillElement', () => {
  test('reads a path gradient’s focus and its tile frame, past the box when negative (Google Slides’ "%" form too)', () => {
    const fill = readFillElement(parse(`<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"/></a:gs>
<a:gs pos="100000"><a:srgbClr val="000000"/></a:gs></a:gsLst>
<a:path path="circle"><a:fillToRect b="0%" l="0%" r="100%" t="100%"/></a:path><a:tileRect b="-100%" l="-100%" r="0%" t="0%"/></a:gradFill>`), ctx);
    expect(fill).toMatchObject({ type: 'gradient', kind: 'circle', focus: { l: 0, t: 1, r: 1, b: 0 }, tile: { l: -1, t: 0, r: 0, b: -1 } });
    const plain = readFillElement(parse('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'), ctx);
    expect(plain.tile).toEqual({ l: 0, t: 0, r: 0, b: 0 });
  });
});
