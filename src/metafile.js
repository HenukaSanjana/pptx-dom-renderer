// Old Windows pictures — EMF and WMF metafiles. Office files keep charts and
// drawings in these formats, which no browser can draw: the deck hands each to
// the host's `drawMetafile` option, and shows the grey "can't be shown" box
// when there is none or it draws nothing. This file only tells them apart.

const u16 = (bytes, at) => (at + 2 <= bytes.length ? bytes[at] | (bytes[at + 1] << 8) : -1);
const u32 = (bytes, at) => (at + 4 <= bytes.length
  ? (bytes[at] | (bytes[at + 1] << 8) | (bytes[at + 2] << 16) | (bytes[at + 3] << 24)) >>> 0
  : -1);

const plainWmf = (bytes, at) => bytes.length - at >= 18
  && [1, 2].includes(u16(bytes, at))
  && u16(bytes, at + 2) === 9
  && [0x0100, 0x0300].includes(u16(bytes, at + 4));

/**
 * `'emf'`, `'wmf'` or null — what kind of metafile the bytes are, read from
 * their header (a placeable WMF's 22-byte header is skipped). Pure.
 */
export function metafileKind(bytes) {
  if (!(bytes instanceof Uint8Array)) return null;
  if (bytes.length >= 88 && u32(bytes, 0) === 1 && u32(bytes, 40) === 0x464d4520) return 'emf';
  if (u32(bytes, 0) === 0x9ac6cdd7) return plainWmf(bytes, 22) ? 'wmf' : null;
  return plainWmf(bytes, 0) ? 'wmf' : null;
}
