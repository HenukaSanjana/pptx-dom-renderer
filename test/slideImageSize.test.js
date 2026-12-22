import { describe, expect, test } from 'vitest';
import { imageSize } from '../src/slides/slideImageSize.js';

// Just enough of a PNG file for its size: the signature and the IHDR chunk.
function pngHeader(width, height) {
  const bytes = new Uint8Array(33);
  bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0);
  const view = new DataView(bytes.buffer);
  view.setUint32(8, 13); // the chunk's length
  bytes.set([0x49, 0x48, 0x44, 0x52], 12); // "IHDR"
  view.setUint32(16, width);
  view.setUint32(20, height);
  return bytes;
}

// Just enough of a GIF file for its size.
function gifHeader(width, height) {
  const bytes = new Uint8Array(26);
  bytes.set([0x47, 0x49, 0x46, 0x38, 0x39, 0x61], 0); // "GIF89a"
  const view = new DataView(bytes.buffer);
  view.setUint16(6, width, true);
  view.setUint16(8, height, true);
  return bytes;
}

describe('imageSize', () => {
  // With no resolution saved, Office counts 96 pixels per inch (72 points).
  test('reads a PNG size in points', () => {
    expect(imageSize(pngHeader(96, 48))).toEqual({ w: 72, h: 36 });
  });

  test('reads a GIF size in points', () => {
    expect(imageSize(gifHeader(192, 96))).toEqual({ w: 144, h: 72 });
  });

  test('gives null for too few bytes or an unknown format', () => {
    expect(imageSize(new Uint8Array(10))).toBeNull();
    expect(imageSize(new Uint8Array(100))).toBeNull();
    expect(imageSize(null)).toBeNull();
  });
});

describe('a picture with its resolution saved', () => {
  const be32 = (n) => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
  const chunk = (type, data) => [...be32(data.length), ...[...type].map((c) => c.charCodeAt(0)), ...data, 0, 0, 0, 0];

  test('a PNG at 300 dots per inch', () => {
    const size = imageSize(new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
      ...chunk('IHDR', [...be32(300), ...be32(150), 8, 6, 0, 0, 0]),
      ...chunk('pHYs', [...be32(11811), ...be32(11811), 1]),
      ...chunk('IDAT', [0]),
    ]));
    expect(size.w).toBeCloseTo(72, 1);
    expect(size.h).toBeCloseTo(36, 1);
  });

  test('a JPEG at 144 dots per inch', () => {
    const jfif = [0xff, 0xe0, 0, 16, 0x4a, 0x46, 0x49, 0x46, 0, 1, 1, 1, 0, 144, 0, 144, 0, 0];
    const frame = [0xff, 0xc0, 0, 17, 8, 0, 72, 0, 144, 3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1];
    expect(imageSize(new Uint8Array([0xff, 0xd8, ...jfif, ...frame, 0, 0, 0, 0]))).toEqual({ w: 72, h: 36 });
  });
});
