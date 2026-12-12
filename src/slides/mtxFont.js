/**
 * MicroType Express fonts: the squeezed
 * fonts Google Slides saves inside a PowerPoint file (an EOT with flag 0x4),
 * turned back into a TrueType font the browser can use.
 *
 * Written from the W3C Member Submission "MicroType Express (MTX) Font Format"
 * (2008): the file is three blocks, each packed with LZCOMP (adaptive Huffman
 * codes over an LZ77-style copy scheme, with an optional run-length layer).
 * The first block is the font in Compact Table Format — the font's own tables
 * except that `glyf` is packed glyph by glyph (points as triplets, the same
 * coding WOFF2 later took over), `loca` is left out, and `cvt `, `hdmx` and
 * `VDMX` are coded too. The other two blocks hold only the glyphs' hinting
 * (push data and instructions).
 *
 * Hinting only matters for tiny sizes on screen, so it is left out: the
 * glyphs are rebuilt with no instructions and the hinting tables (`cvt `,
 * `fpgm`, `prep`, `hdmx`, `VDMX`) are dropped — blocks 2 and 3 are never
 * read. Pure: bytes in, bytes out; null for anything that does not read.
 */

const PRELOAD = 2 * 32 * 96 + 4 * 256;
const MAX_TWO_BYTE_DIST = 512;
const MAX_OUT = 64 * 1024 * 1024;

class Bits {
  constructor(bytes) {
    this.bytes = bytes;
    this.index = 0;
    this.count = 0;
    this.buffer = 0;
  }

  bit() {
    if (this.count === 0) {
      if (this.index >= this.bytes.length) throw new Error('MTX: out of data');
      this.buffer = this.bytes[this.index];
      this.index += 1;
      this.count = 8;
    }
    this.count -= 1;
    return (this.buffer >> this.count) & 1;
  }

  value(n) {
    let v = 0;
    for (let i = 0; i < n; i += 1) v = (v * 2) + this.bit();
    return v;
  }
}

// The adaptive Huffman coder ("AHUFF"), node for node as the reference code.
class AdaptiveHuffman {
  constructor(bits, range) {
    this.bits = bits;
    const size = 2 * range;
    this.up = new Int32Array(size);
    this.left = new Int32Array(size);
    this.right = new Int32Array(size);
    this.code = new Int32Array(size);
    this.weight = new Float64Array(size);
    this.symbolIndex = new Int32Array(range);
    for (let i = 2; i < size; i += 1) {
      this.up[i] = i >> 1;
      this.weight[i] = 1;
    }
    for (let i = 1; i < range; i += 1) {
      this.left[i] = 2 * i;
      this.right[i] = 2 * i + 1;
    }
    for (let i = 0; i < range; i += 1) {
      this.code[i] = -1;
      this.code[range + i] = i;
      this.left[range + i] = -1;
      this.right[range + i] = -1;
      this.symbolIndex[i] = range + i;
    }
    for (let i = range - 1; i >= 1; i -= 1) this.weight[i] = this.weight[this.left[i]] + this.weight[this.right[i]];
    if (range > 256 && range < 512) {
      this.update(this.symbolIndex[256]);
      this.update(this.symbolIndex[257]);
      for (let i = 0; i < 12; i += 1) this.update(this.symbolIndex[range - 3]);
      for (let i = 0; i < 6; i += 1) this.update(this.symbolIndex[range - 2]);
    } else {
      for (let j = 0; j < 2; j += 1) for (let i = 0; i < range; i += 1) this.update(this.symbolIndex[i]);
    }
  }

  swap(a, b) {
    const { up, left, right, code, weight } = this;
    const upa = up[a];
    const upb = up[b];
    for (const arr of [left, right, code, weight]) {
      const t = arr[a];
      arr[a] = arr[b];
      arr[b] = t;
    }
    up[a] = upa;
    up[b] = upb;
    for (const n of [a, b]) {
      if (code[n] < 0) {
        up[left[n]] = n;
        up[right[n]] = n;
      } else {
        this.symbolIndex[code[n]] = n;
      }
    }
  }

  update(start) {
    const { weight } = this;
    let a = start;
    while (a !== 1) {
      let w = weight[a];
      let b = a - 1;
      if (weight[b] === w) {
        do b -= 1; while (b > 0 && weight[b] === w);
        b += 1;
        if (b > 1) {
          this.swap(a, b);
          a = b;
        }
      }
      w += 1;
      weight[a] = w;
      a = this.up[a];
    }
    weight[a] += 1;
  }

  read() {
    let a = 1;
    let symbol;
    do {
      a = this.bits.bit() ? this.right[a] : this.left[a];
      if (a < 0) throw new Error('MTX: bad code');
      symbol = this.code[a];
    } while (symbol < 0);
    this.update(a);
    return symbol;
  }
}

/** One LZCOMP block → its bytes (exported for tests). */
export function lzcompUnpack(data, version) {
  const bits = new Bits(data);
  const runLength = version === 1 ? false : Boolean(bits.bit());
  const dist = new AdaptiveHuffman(bits, 8);
  const len = new AdaptiveHuffman(bits, 8);
  const outLen = bits.value(24);
  if (outLen > MAX_OUT) throw new Error('MTX: too big');
  let ranges = 1;
  while (1 + (2 ** (3 * ranges)) - 1 < outLen) ranges += 1;
  const DUP2 = 256 + 8 * ranges;
  const DUP4 = DUP2 + 1;
  const DUP6 = DUP4 + 1;
  const sym = new AdaptiveHuffman(bits, DUP6 + 1);

  const buf = new Uint8Array(PRELOAD + outLen);
  let i = 0;
  for (let k = 0; k < 32; k += 1) {
    for (let j = 0; j < 96; j += 1) {
      buf[i++] = k;
      buf[i++] = j;
    }
  }
  for (let j = 0; i < PRELOAD && j < 256; j += 1) {
    buf[i++] = j;
    buf[i++] = j;
    buf[i++] = j;
    buf[i++] = j;
  }

  // The run-length layer, byte by byte as the reference's state machine.
  const out = [];
  let state = 100;
  let escape = 0;
  let count = 0;
  const emit = (value) => {
    if (!runLength) {
      out.push(value);
      return;
    }
    if (state === 0) {
      if (value === escape) state = 1;
      else out.push(value);
    } else if (state === 1) {
      count = value;
      if (count === 0) {
        out.push(escape);
        state = 0;
      } else {
        state = 2;
      }
    } else if (state === 2) {
      for (let k = 0; k < count; k += 1) out.push(value);
      state = 0;
    } else {
      escape = value;
      state = 0;
    }
  };

  let pos = PRELOAD;
  const end = PRELOAD + outLen;
  while (pos < end) {
    const symbol = sym.read();
    if (symbol < 256 || symbol === DUP2 || symbol === DUP4 || symbol === DUP6) {
      let value = symbol;
      if (symbol === DUP2) value = buf[pos - 2];
      else if (symbol === DUP4) value = buf[pos - 4];
      else if (symbol === DUP6) value = buf[pos - 6];
      buf[pos++] = value;
      emit(value);
      continue;
    }
    // A copy: its length (2 bits at a time, a stop bit each) and distance.
    let bitsIn = symbol - 256;
    const distRanges = Math.floor(bitsIn / 8) + 1;
    bitsIn %= 8;
    let length = 0;
    for (;;) {
      length = (length * 4) + (bitsIn & 3);
      if ((bitsIn & 4) === 0) break;
      bitsIn = len.read();
    }
    length += 2;
    let distance = 0;
    for (let k = 0; k < distRanges; k += 1) distance = (distance * 8) + dist.read();
    distance += 1;
    if (distance >= MAX_TWO_BYTE_DIST) length += 1;
    const start = pos - distance - length + 1;
    if (start < 0) throw new Error('MTX: bad copy');
    for (let k = 0; k < length && pos < end; k += 1) {
      const value = buf[start + k];
      buf[pos++] = value;
      emit(value);
    }
  }
  return Uint8Array.from(out);
}

// ── Compact Table Format → TrueType ─────────────────────────────────────────

class Reader {
  constructor(bytes, start = 0, end = bytes.length) {
    this.bytes = bytes;
    this.pos = start;
    this.end = end;
  }

  u8() {
    if (this.pos >= this.end) throw new Error('MTX: glyph data ends early');
    const v = this.bytes[this.pos];
    this.pos += 1;
    return v;
  }

  u16() {
    return (this.u8() << 8) | this.u8();
  }

  i16() {
    const v = this.u16();
    return v >= 0x8000 ? v - 0x10000 : v;
  }

  u255() {
    const code = this.u8();
    if (code === 253) return this.u16();
    if (code === 255) return 253 + this.u8();
    if (code === 254) return 506 + this.u8();
    return code;
  }
}

const withSign = (flag, value) => ((flag & 1) ? value : -value);

// One point's move from the last (WOFF2's table, taken over from MTX).
function triplet(flag, r) {
  if (flag < 10) return [0, withSign(flag, ((flag & 14) << 7) + r.u8())];
  if (flag < 20) return [withSign(flag, (((flag - 10) & 14) << 7) + r.u8()), 0];
  if (flag < 84) {
    const b0 = flag - 20;
    const b1 = r.u8();
    return [withSign(flag, 1 + (b0 & 0x30) + (b1 >> 4)), withSign(flag >> 1, 1 + ((b0 & 0x0c) << 2) + (b1 & 0x0f))];
  }
  if (flag < 120) {
    const b0 = flag - 84;
    return [withSign(flag, 1 + (Math.floor(b0 / 12) << 8) + r.u8()), withSign(flag >> 1, 1 + (((b0 % 12) >> 2) << 8) + r.u8())];
  }
  if (flag < 124) {
    const a = r.u8();
    const b = r.u8();
    const c = r.u8();
    return [withSign(flag, (a << 4) + (b >> 4)), withSign(flag >> 1, ((b & 0x0f) << 8) + c)];
  }
  const a = r.u16();
  const b = r.u16();
  return [withSign(flag, a), withSign(flag >> 1, b)];
}

class Writer {
  constructor() {
    this.parts = [];
    this.length = 0;
  }

  u16(v) {
    this.parts.push((v >> 8) & 0xff, v & 0xff);
    this.length += 2;
  }

  i16(v) {
    this.u16(v < 0 ? v + 0x10000 : v);
  }

  bytes(list) {
    for (const b of list) this.parts.push(b);
    this.length += list.length;
  }

  pad4() {
    while (this.length % 4) {
      this.parts.push(0);
      this.length += 1;
    }
  }
}

const COMPOSITE_MORE = 0x0020;
const COMPOSITE_WORDS = 0x0001;
const COMPOSITE_SCALE = 0x0008;
const COMPOSITE_XY_SCALE = 0x0040;
const COMPOSITE_2X2 = 0x0080;
const COMPOSITE_INSTR = 0x0100;

// The CTF glyph table → TrueType `glyf` bytes and `loca` offsets. Hinting
// counts are read past; every glyph is written with no instructions.
function rebuildGlyphs(bytes, start, end, numGlyphs) {
  const r = new Reader(bytes, start, end);
  const glyf = new Writer();
  const loca = [0];
  for (let g = 0; g < numGlyphs; g += 1) {
    let contours = r.i16();
    if (contours < 0) {
      // A composite: its box, then its parts as TrueType has them.
      const box = [r.i16(), r.i16(), r.i16(), r.i16()];
      glyf.i16(-1);
      for (const v of box) glyf.i16(v);
      let flags;
      do {
        const from = r.pos;
        flags = r.u16();
        r.u16(); // glyph index
        const args = flags & COMPOSITE_WORDS ? 4 : 2;
        let scale = 0;
        if (flags & COMPOSITE_SCALE) scale = 2;
        else if (flags & COMPOSITE_XY_SCALE) scale = 4;
        else if (flags & COMPOSITE_2X2) scale = 8;
        for (let k = 0; k < args + scale; k += 1) r.u8();
        glyf.bytes(bytes.subarray(from, r.pos));
      } while (flags & COMPOSITE_MORE);
      if (flags & COMPOSITE_INSTR) {
        r.u255();
        r.u255();
        glyf.u16(0);
      }
    } else if (contours > 0) {
      let box = null;
      if (contours === 0x7fff) {
        contours = r.i16();
        box = [r.i16(), r.i16(), r.i16(), r.i16()];
      }
      const endPts = [];
      let last = -1;
      for (let c = 0; c < contours; c += 1) {
        last = c === 0 ? r.u255() : last + r.u255();
        endPts.push(last);
      }
      const points = last + 1;
      const flags = new Uint8Array(points);
      for (let p = 0; p < points; p += 1) flags[p] = r.u8();
      const xs = new Int32Array(points);
      const ys = new Int32Array(points);
      let x = 0;
      let y = 0;
      let minX = Infinity;
      let minY = Infinity;
      let maxX = -Infinity;
      let maxY = -Infinity;
      for (let p = 0; p < points; p += 1) {
        const [dx, dy] = triplet(flags[p] & 0x7f, r);
        xs[p] = dx;
        ys[p] = dy;
        x += dx;
        y += dy;
        minX = Math.min(minX, x);
        minY = Math.min(minY, y);
        maxX = Math.max(maxX, x);
        maxY = Math.max(maxY, y);
      }
      r.u255(); // push count (block 2)
      r.u255(); // code size (block 3)
      if (!box) box = points ? [minX, minY, maxX, maxY] : [0, 0, 0, 0];
      glyf.i16(contours);
      for (const v of box) glyf.i16(v);
      for (const e of endPts) glyf.u16(e);
      glyf.u16(0); // no instructions
      for (let p = 0; p < points; p += 1) glyf.bytes([flags[p] & 0x80 ? 0 : 1]);
      for (let p = 0; p < points; p += 1) glyf.i16(xs[p]);
      for (let p = 0; p < points; p += 1) glyf.i16(ys[p]);
    }
    glyf.pad4();
    loca.push(glyf.length);
  }
  return { glyf: Uint8Array.from(glyf.parts), loca, left: r.end - r.pos };
}

const tagOf = (b, at) => String.fromCharCode(b[at], b[at + 1], b[at + 2], b[at + 3]);
const u32 = (b, at) => ((b[at] << 24) >>> 0) + (b[at + 1] << 16) + (b[at + 2] << 8) + b[at + 3];
const DROP = new Set(['loca', 'glyf', 'cvt ', 'fpgm', 'prep', 'hdmx', 'VDMX', 'DSIG']);

function checksum(bytes) {
  let sum = 0;
  for (let i = 0; i < bytes.length; i += 4) {
    sum = (sum + (((bytes[i] << 24) >>> 0) + ((bytes[i + 1] || 0) << 16) + ((bytes[i + 2] || 0) << 8) + (bytes[i + 3] || 0))) >>> 0;
  }
  return sum;
}

// A font file from its tables (sorted by tag, 4-byte aligned, summed).
function writeSfnt(version, tables) {
  const tags = [...tables.keys()].sort();
  const n = tags.length;
  let entrySelector = 0;
  while ((2 ** (entrySelector + 1)) <= n) entrySelector += 1;
  const searchRange = (2 ** entrySelector) * 16;
  let size = 12 + 16 * n;
  const offsets = new Map();
  for (const tag of tags) {
    offsets.set(tag, size);
    size += Math.ceil(tables.get(tag).length / 4) * 4;
  }
  const out = new Uint8Array(size);
  const view = new DataView(out.buffer);
  view.setUint32(0, version);
  view.setUint16(4, n);
  view.setUint16(6, searchRange);
  view.setUint16(8, entrySelector);
  view.setUint16(10, n * 16 - searchRange);
  tags.forEach((tag, i) => {
    const data = tables.get(tag);
    const at = 12 + 16 * i;
    for (let k = 0; k < 4; k += 1) out[at + k] = tag.charCodeAt(k);
    view.setUint32(at + 4, checksum(data));
    view.setUint32(at + 8, offsets.get(tag));
    view.setUint32(at + 12, data.length);
    out.set(data, offsets.get(tag));
  });
  if (offsets.has('head')) {
    const head = offsets.get('head');
    view.setUint32(head + 8, (0xb1b0afba - checksum(out)) >>> 0);
  }
  return out;
}

/** The first block's font (CTF) → a TrueType font, or null. */
export function ctfToTrueType(ctf) {
  const numTables = (ctf[4] << 8) | ctf[5];
  const tables = new Map();
  let glyfAt = null;
  for (let i = 0; i < numTables; i += 1) {
    const at = 12 + 16 * i;
    const tag = tagOf(ctf, at);
    const offset = u32(ctf, at + 8);
    const length = u32(ctf, at + 12);
    if (offset + length > ctf.length) return null;
    if (tag === 'glyf') glyfAt = { offset, length };
    else if (!DROP.has(tag)) tables.set(tag, ctf.slice(offset, offset + length));
  }
  const head = tables.get('head');
  const maxp = tables.get('maxp');
  if (!head || !maxp || !glyfAt) return null;
  const numGlyphs = (maxp[4] << 8) | maxp[5];
  const { glyf, loca, left } = rebuildGlyphs(ctf, glyfAt.offset, glyfAt.offset + glyfAt.length, numGlyphs);
  // Every glyph read must use up the table (but its padding): anything else
  // means the glyphs were misread, and a wrong font is worse than none.
  if (left > 3) return null;
  const locaBytes = new Uint8Array(loca.length * 4);
  const lv = new DataView(locaBytes.buffer);
  loca.forEach((o, i) => lv.setUint32(i * 4, o));
  head[50] = 0;
  head[51] = 1; // long offsets
  head.fill(0, 8, 12); // checkSumAdjustment is summed as 0, then set
  tables.set('glyf', glyf);
  tables.set('loca', locaBytes);
  return writeSfnt(u32(ctf, 0), tables);
}

/** A MicroType Express font → a TrueType font, or null when it can't be read. */
export function decodeMtx(bytes) {
  try {
    if (!bytes || bytes.length < 10) return null;
    const version = bytes[0];
    const off2 = (bytes[4] << 16) | (bytes[5] << 8) | bytes[6];
    if (off2 <= 10 || off2 > bytes.length) return null;
    const ctf = lzcompUnpack(bytes.subarray(10, off2), version);
    if (ctf.length < 12) return null;
    return ctfToTrueType(ctf);
  } catch {
    return null;
  }
}
