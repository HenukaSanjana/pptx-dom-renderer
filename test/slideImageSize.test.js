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
