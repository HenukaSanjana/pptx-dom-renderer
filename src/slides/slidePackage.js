import JSZip from 'jszip';
import { parseXml, readRels, relsPathOf } from '../pptxDeck.js';
import { tableStyleFinder } from './slideTableStyles.js';
import { emuAttr, find, kid, kids, relId, str } from './slideXml.js';

/**
 * A PowerPoint file opened for drawing: its parts read once and kept (`xml`,
 * `rels`; `bytes` and `text` read each time), the slides in the deck's order, the slide size, the default text style, the table styles
 * (`tableStyles(id)` → a style element or null) and the fonts saved inside.
 *
 * The file is someone else's: a part bigger than `MAX_PART_BYTES` is not read
 * (its slide gets the grey "can't be shown" box instead of stalling the page).
 */
export const MAX_PART_BYTES = 40 * 1024 * 1024;
const DEFAULT_SIZE = { width: 720, height: 540 };
const REL_THEME = /\/theme$/;

const isZip = (data) => {
  const bytes = new Uint8Array(data, 0, Math.min(4, data.byteLength));
  return bytes[0] === 0x50 && bytes[1] === 0x4b;
};

// A zip entry's size once unpacked, when JSZip knows it.
const unpackedSize = (file) => file?._data?.uncompressedSize ?? 0;

/**
 * Open a .pptx (an ArrayBuffer). Throws for a file that is not a presentation
 * or has no slides.
 */
export async function openSlidePackage(data) {
  if (!isZip(data)) throw new Error('This is not a PowerPoint file.');
  const zip = await JSZip.loadAsync(data);
  const xmlCache = new Map();
  const relsCache = new Map();

  const entry = (path) => {
    const file = path ? zip.file(path) : null;
    return file && unpackedSize(file) <= MAX_PART_BYTES ? file : null;
  };
  const xml = async (path) => {
    if (!path) return null;
    if (!xmlCache.has(path)) {
      const file = entry(path);
      xmlCache.set(path, file ? file.async('string').then(parseXml, () => null) : Promise.resolve(null));
    }
    return xmlCache.get(path);
  };
  const rels = async (path) => {
    if (!path) return new Map();
    if (!relsCache.has(path)) {
      const file = entry(relsPathOf(path));
      relsCache.set(path, file ? file.async('string').then((text) => readRels(text, path), () => new Map()) : Promise.resolve(new Map()));
    }
    return relsCache.get(path);
  };
  const bytes = async (path) => {
    const file = entry(path);
    return file ? file.async('uint8array').catch(() => null) : null;
  };
  // A part as text, unparsed (an old VML drawing need not be well-formed XML).
  const text = async (path) => {
    const file = entry(path);
    return file ? file.async('string').catch(() => '') : '';
  };

  const PRES = 'ppt/presentation.xml';
  const presDoc = await xml(PRES);
  const presRels = await rels(PRES);
  const pres = presDoc?.documentElement;
  const slidePaths = kids(kid(pres, 'sldIdLst'), 'sldId')
    .map((el) => presRels.get(relId(el))?.target)
    .filter((target) => target && zip.file(target));
  if (!slidePaths.length) throw new Error('The presentation has no slides.');

  const size = kid(pres, 'sldSz');
  const width = emuAttr(size, 'cx', 0) || DEFAULT_SIZE.width;
  const height = emuAttr(size, 'cy', 0) || DEFAULT_SIZE.height;

  // The fonts saved inside: each face's files by style.
  const fonts = kids(kid(pres, 'embeddedFontLst'), 'embeddedFont').map((el) => {
    const face = str(kid(el, 'font'), 'typeface', '');
    const style = (name) => {
      const target = presRels.get(relId(kid(el, name)))?.target;
      return target && zip.file(target) ? target : null;
    };
    return {
      typeface: face,
      files: { regular: style('regular'), bold: style('bold'), italic: style('italic'), boldItalic: style('boldItalic') },
    };
  }).filter((font) => font.typeface && Object.values(font.files).some(Boolean));

  const themePath = [...presRels.values()].find((rel) => REL_THEME.test(rel.type) && !rel.external)?.target || null;
  const tableStylesPath = [...presRels.values()].find((rel) => /\/tableStyles$/.test(rel.type) && !rel.external)?.target
    || 'ppt/tableStyles.xml';
  const tableStyles = tableStyleFinder((await xml(tableStylesPath))?.documentElement || null);

  return {
    zip,
    xml,
    rels,
    bytes,
    text,
    slidePaths,
    width,
    height,
    fonts,
    themePath,
    tableStyles,
    defaultTextStyle: kid(pres, 'defaultTextStyle') || find(pres, 'defaultTextStyle'),
  };
}

/** The first relationship of a type (`/slideLayout`, `/slideMaster`, `/theme`, …), as a part path. */
export function relTarget(rels, typeEnd) {
  for (const rel of rels.values()) if (!rel.external && rel.type.endsWith(typeEnd)) return rel.target;
  return null;
}
