// Fonts saved inside a PowerPoint file: the font is cut out of its Embedded
// OpenType wrapper — as it is, or with its XOR undone — and one that doesn't
// read is null.

import { describe, expect, test } from 'vitest';
import { readEmbeddedFont, readRawFont } from '../src/slides/slideFonts.js';

const FONT = Uint8Array.from([0x00, 0x01, 0x00, 0x00, 1, 2, 3, 4, 5, 6, 7, 8]);

// A minimal EOT: an 82-byte header (sizes, flags, weight, the magic), a short
// name block, then the font.
function eot(font, { flags = 0, magic = 0x504c, weight = 700, italic = 1 } = {}) {
  const head = new Uint8Array(82 + 6);
  const total = head.length + font.length;
  const view = new DataView(head.buffer);
  view.setUint32(0, total, true);
  view.setUint32(4, font.length, true);
  view.setUint32(8, 0x00020002, true);
  view.setUint32(12, flags, true);
  head[27] = italic;
  view.setUint32(28, weight, true);
  view.setUint16(34, magic, true);
  const out = new Uint8Array(total);
  out.set(head);
  out.set(font, head.length);
  return out;
}

describe('readEmbeddedFont', () => {
  test('cuts the font out of its wrapper', () => {
    const read = readEmbeddedFont(eot(FONT));
    expect(read).toMatchObject({ compressed: false, weight: 700, italic: true });
    expect([...read.data]).toEqual([...FONT]);
  });

  test('undoes the XOR some writers lay over the font', () => {
    const read = readEmbeddedFont(eot(FONT.map((b) => b ^ 0x50), { flags: 0x10000000 }));
    expect([...read.data]).toEqual([...FONT]);
  });

  test('knows a squeezed font (MicroType Express) without reading it yet', () => {
    expect(readEmbeddedFont(eot(FONT, { flags: 0x4 }))).toMatchObject({ compressed: true, data: null });
  });

  test('refuses what is not a wrapped font', () => {
    expect(readEmbeddedFont(eot(FONT, { magic: 0x1234 }))).toBeNull();
    expect(readEmbeddedFont(eot(Uint8Array.from([9, 9, 9, 9, 9, 9])))).toBeNull();
    expect(readEmbeddedFont(new Uint8Array(10))).toBeNull();
    expect(readRawFont(FONT)).toMatchObject({ data: FONT });
    expect(readRawFont(new Uint8Array(20))).toBeNull();
  });
});
