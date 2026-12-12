/**
 * Fonts saved inside a PowerPoint file.
 * PowerPoint saves each as an Embedded OpenType file (`.fntdata`): a header
 * — sizes, flags, the font's names — and then the font itself. Browsers read
 * only the font, so it is cut out here:
 *
 *   - flags 0 (Canva's): the font as it is;
 *   - flag 0x10000000: XOR-ed with 0x50, undone;
 *   - flag 0x4 (Google Slides'): squeezed with MicroType Express — unpacked
 *     by `mtxFont.js` (without its hinting); one that does not unpack comes
 *     back `data: null`, and the face falls back to its nearest twin.
 *
 * Pure: bytes in, bytes out.
 */
import { decodeMtx } from './mtxFont.js';

const MAGIC = 0x504c;
const FLAG_COMPRESSED = 0x4;
const FLAG_XOR = 0x10000000;
const FONT_SIGNATURES = new Set([0x00010000, 0x4f54544f /* OTTO */, 0x74727565 /* true */]);

/**
 * An EOT file → `{ data, compressed, weight, italic }`, or null when the bytes
 * are not one. `data` is the font (null for a squeezed one that would not
 * unpack).
 */
export function readEmbeddedFont(bytes) {
  if (!(bytes instanceof Uint8Array) || bytes.length < 82) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const fontSize = view.getUint32(4, true);
  const flags = view.getUint32(12, true);
  if (view.getUint16(34, true) !== MAGIC || !fontSize || fontSize > bytes.length) return null;
  const italic = bytes[27] === 1;
  const weight = view.getUint32(28, true) || 400;
  // The font is the file's last `fontSize` bytes (whatever version the header).
  const data = bytes.slice(bytes.length - fontSize);
  if (flags & FLAG_XOR) for (let i = 0; i < data.length; i += 1) data[i] ^= 0x50;
  if (flags & FLAG_COMPRESSED) return { data: decodeMtx(data), compressed: true, weight, italic };
  const sig = new DataView(data.buffer).getUint32(0, false);
  if (!FONT_SIGNATURES.has(sig)) return null;
  return { data, compressed: false, weight, italic };
}

/**
 * A raw font file saved as-is (some writers skip the EOT wrapper) →
 * `{ data, compressed: false }`, or null.
 */
export function readRawFont(bytes) {
  if (!(bytes instanceof Uint8Array) || bytes.length < 12) return null;
  const sig = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(0, false);
  return FONT_SIGNATURES.has(sig) ? { data: bytes, compressed: false, weight: 400, italic: false } : null;
}
