/**
 * A picture's own size in points, read from its first bytes — what a tiled picture fill is measured in: a
 * tile is the picture at its size, times the file's scale. Pixels count at
 * the picture's saved resolution, else 96 per inch, as Office counts them.
 * PNG, JPEG, GIF and BMP; null for anything else or a damaged header.
 */

const PT_PER_INCH = 72;
const DEFAULT_DPI = 96;

const u16be = (b, i) => (b[i] << 8) | b[i + 1];
const u32be = (b, i) => ((b[i] << 24) >>> 0) + (b[i + 1] << 16) + (b[i + 2] << 8) + b[i + 3];
const u16le = (b, i) => b[i] | (b[i + 1] << 8);
const i32le = (b, i) => b[i] | (b[i + 1] << 8) | (b[i + 2] << 16) | (b[i + 3] << 24);

const points = (w, h, dpiX = DEFAULT_DPI, dpiY = dpiX) => {
  const okX = dpiX > 10 && dpiX < 10000 ? dpiX : DEFAULT_DPI;
  const okY = dpiY > 10 && dpiY < 10000 ? dpiY : DEFAULT_DPI;
  return w > 0 && h > 0 ? { w: (w * PT_PER_INCH) / okX, h: (h * PT_PER_INCH) / okY } : null;
};

function png(b) {
  const w = u32be(b, 16);
  const h = u32be(b, 20);
  // pHYs (pixels per metre) when it comes before the picture data.
  for (let i = 8; i + 12 <= b.length;) {
    const len = u32be(b, i);
    const type = String.fromCharCode(b[i + 4], b[i + 5], b[i + 6], b[i + 7]);
    if (type === 'pHYs' && b[i + 16] === 1) return points(w, h, u32be(b, i + 8) * 0.0254, u32be(b, i + 12) * 0.0254);
    if (type === 'IDAT' || type === 'IEND') break;
    i += 12 + len;
  }
  return points(w, h);
}

function jpeg(b) {
  let dpi = null;
  for (let i = 2; i + 9 < b.length;) {
    if (b[i] !== 0xff) return null;
    const marker = b[i + 1];
    const len = u16be(b, i + 2);
    // JFIF density, in dots per inch (unit 1) or per centimetre (2).
    if (marker === 0xe0 && b[i + 4] === 0x4a && b[i + 5] === 0x46) {
      const unit = b[i + 11];
      const x = u16be(b, i + 12);
      const y = u16be(b, i + 14);
      if (unit === 1) dpi = [x, y];
      else if (unit === 2) dpi = [x * 2.54, y * 2.54];
    }
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      const h = u16be(b, i + 5);
      const w = u16be(b, i + 7);
      return dpi ? points(w, h, dpi[0], dpi[1]) : points(w, h);
    }
    i += 2 + len;
  }
  return null;
}

/** A picture's size in points `{ w, h }`, or null. `bytes` a Uint8Array. */
export function imageSize(bytes) {
  const b = bytes;
  if (!b || b.length < 26) return null;
  try {
    if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return png(b);
    if (b[0] === 0xff && b[1] === 0xd8) return jpeg(b);
    if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return points(u16le(b, 6), u16le(b, 8));
    if (b[0] === 0x42 && b[1] === 0x4d) {
      const ppm = i32le(b, 38);
      return points(i32le(b, 18), Math.abs(i32le(b, 22)), ppm > 0 ? ppm * 0.0254 : DEFAULT_DPI);
    }
  } catch {
    return null;
  }
  return null;
}
