import { describe, expect, test } from 'vitest';
import { metafileKind } from '../src/metafile.js';

// Writes little-endian numbers into a byte array (how EMF and WMF headers store them).
const bytesWith = (length, values) => {
  const bytes = new Uint8Array(length);
  const view = new DataView(bytes.buffer);
  for (const [at, size, value] of values) {
    if (size === 2) view.setUint16(at, value, true);
    else view.setUint32(at, value, true);
  }
  return bytes;
};

describe('metafileKind', () => {
  test('recognises an EMF picture', () => {
    const emf = bytesWith(88, [[0, 4, 1], [40, 4, 0x464d4520]]); // record type 1, then " EMF"
    expect(metafileKind(emf)).toBe('emf');
  });

  test('recognises a plain WMF picture', () => {
    const wmf = bytesWith(18, [[0, 2, 1], [2, 2, 9], [4, 2, 0x0300]]);
    expect(metafileKind(wmf)).toBe('wmf');
  });

  test('recognises a WMF picture with the 22-byte "placeable" header', () => {
    const wmf = bytesWith(40, [[0, 4, 0x9ac6cdd7], [22, 2, 1], [24, 2, 9], [26, 2, 0x0300]]);
    expect(metafileKind(wmf)).toBe('wmf');
  });

  test('says null for other pictures and for wrong input', () => {
    const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...new Array(80).fill(0)]);
    expect(metafileKind(png)).toBeNull();
    expect(metafileKind(new Uint8Array(0))).toBeNull();
    expect(metafileKind('not bytes')).toBeNull();
  });
});
