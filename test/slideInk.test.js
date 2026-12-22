// Pen ink drawn from its strokes when PowerPoint saved no picture of it:
// InkML traces, their shorthand, and each brush's colour and width.

import { describe, expect, test } from 'vitest';
import { parseTrace, readInk } from '../src/slides/slideInk.js';

describe('parseTrace', () => {
  test('reads plain points, differences and differences of differences', () => {
    expect(parseTrace('10 20, 11 22, 13 25')).toEqual([[10, 20], [11, 22], [13, 25]]);
    // '1 '2 → moves of 1 and 2; then "1 "0 → the move grows by 1 (x) and stays (y).
    expect(parseTrace("10 20, '1 '2, '1 '2, \"1 \"0")).toEqual([[10, 20], [11, 22], [12, 24], [14, 26]]);
  });

  test('splits numbers a sign runs together, and keeps only X and Y', () => {
    expect(parseTrace('5-3 7, 6-4 9')).toEqual([[5, -3], [6, -4]]);
  });
});

describe('readInk', () => {
  test('reads each stroke with its brush, and the strokes’ bounds', () => {
    const doc = new DOMParser().parseFromString(`<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML">
<inkml:definitions>
  <inkml:context xml:id="ctx0"><inkml:inkSource xml:id="s"><inkml:channelProperties>
    <inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/>
  </inkml:channelProperties></inkml:inkSource></inkml:context>
  <inkml:brush xml:id="br0"><inkml:brushProperty name="width" value="0.05" units="cm"/><inkml:brushProperty name="color" value="#E71224"/></inkml:brush>
</inkml:definitions>
<inkml:trace contextRef="#ctx0" brushRef="#br0">100 200, 300 250</inkml:trace>
<inkml:trace>150 400</inkml:trace>
</inkml:ink>`, 'application/xml');
    const ink = readInk(doc);
    expect(ink.strokes).toHaveLength(2);
    expect(ink.strokes[0]).toMatchObject({ colour: 'e71224', width: 50, alpha: 1 });
    expect(ink.strokes[1]).toMatchObject({ colour: '000000', width: null });
    expect(ink.bounds).toEqual({ x: 100, y: 200, w: 200, h: 200 });
  });

  test('is null for something that isn’t ink', () => {
    expect(readInk(new DOMParser().parseFromString('<a/>', 'application/xml'))).toBeNull();
  });
});
