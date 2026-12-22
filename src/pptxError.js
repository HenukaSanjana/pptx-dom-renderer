/**
 * Why a file could not be opened. Its `message` is plain English, fit to show
 * to the person who chose the file; its `code` is for the host to act on, or
 * to say in its own words and language.
 */
const MESSAGES = {
  'password-protected': 'This file is locked, with a password or with restricted access. Save a copy without it in PowerPoint, then open that.',
  'old-format': 'This is an old PowerPoint file (.ppt). Save it as .pptx in PowerPoint, then open that.',
  'not-a-presentation': 'This is not a PowerPoint file.',
  damaged: 'This file is damaged or incomplete.',
  'no-slides': 'This presentation has no slides.',
};

export class PptxError extends Error {
  constructor(code, options) {
    super(MESSAGES[code], options);
    this.name = 'PptxError';
    this.code = code;
  }
}

// Before .pptx, Office files were not zips but small file systems of their own
// ("compound files"); a locked .pptx is still put inside one. Each starts with
// these bytes, and names its parts in 128-byte entries: 64 bytes of UTF-16
// name, then the name's length in bytes with its closing zero.
const COMPOUND = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENTRY = 128;

function hasPart(bytes, name) {
  const length = (name.length + 1) * 2;
  const named = (at) => {
    if (bytes[at + 64] !== length || bytes[at + 65] !== 0) return false;
    for (let i = 0; i < name.length; i += 1) {
      if (bytes[at + i * 2] !== name.charCodeAt(i) || bytes[at + i * 2 + 1] !== 0) return false;
    }
    return true;
  };
  for (let at = 512; at + ENTRY <= bytes.length; at += ENTRY) if (named(at)) return true;
  return false;
}

/** The error code for a file that is not a zip, so not a .pptx as it stands. */
export function notZipCode(bytes) {
  if (!bytes.length) return 'damaged'; // nothing in it: a download or copy that never finished
  if (COMPOUND.every((byte, i) => bytes[i] === byte)) {
    if (hasPart(bytes, 'EncryptedPackage')) return 'password-protected';
    if (hasPart(bytes, 'PowerPoint Document')) return 'old-format';
  }
  return 'not-a-presentation';
}
