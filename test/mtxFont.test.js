// Google Slides' squeezed fonts: the font inside an MTX file is rebuilt as a
// TrueType font the browser can use — glyphs written out point by point with
// no hinting, `loca` made again, the hinting tables dropped — and anything
// that doesn't read is null, never a wrong font. (The packing itself,
// LZCOMP, is not tested here: no encoder exists to build a sample.)

import { describe, expect, test } from 'vitest';
import { ctfToTrueType, decodeMtx } from '../src/slides/mtxFont.js';

const be16 = (v) => [(v >> 8) & 0xff, v & 0xff];
const be32 = (v) => [(v >>> 24) & 0xff, (v >> 16) & 0xff, (v >> 8) & 0xff, v & 0xff];

// A font file in CTF from its tables (no checksums: CTF's reader skips them).
function ctf(tables) {
  const tags = Object.keys(tables);
  const out = [...be32(0x00010000), ...be16(tags.length), 0, 0, 0, 0, 0, 0];
  let offset = 12 + 16 * tags.length;
  const data = [];
  for (const tag of tags) {
    const bytes = tables[tag];
    out.push(...[...tag].map((c) => c.charCodeAt(0)), ...be32(0), ...be32(offset), ...be32(bytes.length));
    data.push(...bytes);
    offset += bytes.length;
  }
  return Uint8Array.from([...out, ...data]);
}

const head = () => new Array(54).fill(0).map((_, i) => (i === 8 ? 0x12 : 0)); // a stale checkSumAdjustment
const maxp = (glyphs) => [...be32(0x00005000), ...be16(glyphs)];

// An sfnt's tables by tag.
function tablesOf(font) {
  const view = new DataView(font.buffer, font.byteOffset, font.byteLength);
  const map = new Map();
  for (let i = 0; i < view.getUint16(4); i += 1) {
    const at = 12 + 16 * i;
    const tag = String.fromCharCode(...font.subarray(at, at + 4));
    map.set(tag, font.subarray(view.getUint32(at + 8), view.getUint32(at + 8) + view.getUint32(at + 12)));
  }
  return map;
}

const words = (bytes) => {
  const list = [];
  for (let i = 0; i < bytes.length; i += 2) {
    const v = (bytes[i] << 8) | bytes[i + 1];
    list.push(v >= 0x8000 ? v - 0x10000 : v);
  }
  return list;
};

// Glyph 0 is empty; glyph 1 a triangle (0,0) → (100,0) → (50,100), its moves
// as triplets: flag 0 + one byte, flag 11 + one byte, flag 86 + two bytes.
const triangle = [...be16(1), 2, 0, 11, 86, 0, 100, 49, 99, 0, 0];

describe('ctfToTrueType', () => {
  test('writes each glyph out point by point, makes loca again and drops the hinting', () => {
    const font = ctfToTrueType(ctf({
      head: head(), maxp: maxp(2), 'cvt ': [1, 2], fpgm: [3, 4], name: [5, 6, 7, 8],
      glyf: [...be16(0), ...triangle],
    }));
    const tables = tablesOf(font);
    expect([...tables.keys()]).toEqual(['glyf', 'head', 'loca', 'maxp', 'name']);
    expect([...tables.get('loca')]).toEqual([...be32(0), ...be32(0), ...be32(32)]);
    const glyph = tables.get('glyf');
    // One contour and its box, its last point, no instructions …
    expect(words(glyph.subarray(0, 14))).toEqual([1, 0, 0, 100, 100, 2, 0]);
    // … every point on the curve, then the moves in x and in y.
    expect([...glyph.subarray(14, 17)]).toEqual([1, 1, 1]);
    expect(words(glyph.subarray(17, 29))).toEqual([0, 100, -50, 0, 0, 100]);
    expect(tables.get('head')[51]).toBe(1);
    // The whole font sums to TrueType's magic number.
    let sum = 0;
    for (let i = 0; i < font.length; i += 4) sum = (sum + new DataView(font.buffer).getUint32(i)) >>> 0;
    expect(sum).toBe(0xb1b0afba);
  });

  test('copies a glyph made of other glyphs as it is, without its hinting', () => {
    const composite = [...be16(-1 & 0xffff), ...be16(0), ...be16(0), ...be16(100), ...be16(100),
      ...be16(0x0102), ...be16(1), 5, 6, 3, 9]; // ARGS_ARE_XY_VALUES + WE_HAVE_INSTRUCTIONS, glyph 1, push/code sizes
    const tables = tablesOf(ctfToTrueType(ctf({ head: head(), maxp: maxp(3), glyf: [...be16(0), ...triangle, ...composite] })));
    const glyf = tables.get('glyf');
    expect(words(glyf.subarray(32, 48))).toEqual([-1, 0, 0, 100, 100, 0x0102, 1, (5 << 8) | 6]);
    expect(words(glyf.subarray(48, 50))).toEqual([0]);
  });

  test('refuses glyphs that don’t use up their table, and a font with no maxp', () => {
    expect(ctfToTrueType(ctf({ head: head(), maxp: maxp(2), glyf: [...be16(0), ...triangle, 1, 2, 3, 4, 5] }))).toBeNull();
    expect(ctfToTrueType(ctf({ head: head(), glyf: [...be16(0)] }))).toBeNull();
  });
});

describe('decodeMtx', () => {
  test('is null for anything that is not an MTX font', () => {
    expect(decodeMtx(null)).toBeNull();
    expect(decodeMtx(Uint8Array.of(3, 0, 0))).toBeNull();
    expect(decodeMtx(Uint8Array.of(3, 0, 0, 0, 0xff, 0xff, 0xff, 0, 0, 0, 1, 2))).toBeNull();
    const noise = Uint8Array.from({ length: 400 }, (_, i) => (i * 97 + 13) & 0xff);
    noise.set([3, 0, 0, 0, 0, 1, 0x80], 0);
    expect(decodeMtx(noise)).toBeNull();
  });
});
