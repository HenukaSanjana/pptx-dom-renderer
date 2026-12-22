import { chartSvg } from './officeChartSvg.js';
import { withFontFallback } from './officeFonts.js';
import { metafileKind } from './metafile.js';
import { cleanSlideMarkup, DOC_BASE_CSS, freeBlobUrls, LINK_ATTR, measureRoot, notesNode, plainTitle, SLIDE_ROOT_CSS } from './pageParts.js';
import { parseXml, readNotes, readSlide } from './pptxDeck.js';
import { drawSlide } from './slides/slideDraw.js';
import { readEmbeddedFont, readRawFont } from './slides/slideFonts.js';
import { imageSize } from './slides/slideImageSize.js';
import { readInk } from './slides/slideInk.js';
import { loadSlideLayers } from './slides/slideLayers.js';
import { readSlideModel } from './slides/slideModel.js';
import { openSlidePackage } from './slides/slidePackage.js';

/**
 * A PowerPoint file (.pptx) drawn as its slides: each slide read into a plain
 * model, then drawn as DOM — never `innerHTML`.
 */

// The styles for the shadow root the slides are shown in.
export const SLIDE_CSS = `${DOC_BASE_CSS}${SLIDE_ROOT_CSS}
.sd-slide { position: relative; overflow: hidden; }
.sd-item, .sd-svg, .sd-pic, .sd-text, .sd-group-inner, .sd-fx, .sd-slide > .sd-pic { position: absolute; box-sizing: border-box; }
.sd-item { transform-origin: 50% 50%; }
.sd-svg { left: 0; top: 0; overflow: visible; transform-origin: 50% 50%; }
.sd-svg.is-clipped { overflow: hidden; }
.sd-fx { left: 0; top: 0; width: 100%; height: 100%; }
.sd-mirror { pointer-events: none; user-select: none; }
.sd-pic { left: 0; top: 0; width: 100%; height: 100%; overflow: hidden; transform-origin: 50% 50%; }
.sd-pic > img { position: absolute; max-width: none; }
.sd-group-inner { left: 0; top: 0; width: 100%; height: 100%; transform-origin: 50% 50%; }
.sd-text { display: flex; flex-direction: column; transform-origin: 50% 50%; color: #000; font-family: Calibri, Carlito, sans-serif;
  font-kerning: normal; -webkit-font-smoothing: antialiased; }
.sd-p { margin: 0; white-space: pre-wrap; overflow-wrap: break-word; word-break: normal; flex: none; }
.sd-p.is-nowrap { white-space: pre; overflow-wrap: normal; width: max-content; }
.sd-bullet { display: inline-block; text-indent: 0; text-decoration: none; font-style: normal; white-space: pre; line-height: 0; unicode-bidi: isolate; }
.sd-bullet > img { display: inline-block; max-width: none; }
.sd-bullet.is-text { display: inline; }
.sd-tab { display: inline-block; }
.sd-cols { width: 100%; height: 100%; column-fill: auto; }
.sd-block { width: fit-content; max-width: 100%; align-self: center; }
.sd-table { position: absolute; left: 0; top: 0; display: grid; }
.sd-cell { position: relative; box-sizing: border-box; min-width: 0; min-height: 0; }
.sd-cell-text { display: flex; flex-direction: column; box-sizing: border-box; color: #000; font-family: Calibri, Carlito, sans-serif;
  font-kerning: normal; -webkit-font-smoothing: antialiased; }
.sd-cell-turned { position: absolute; left: 0; top: 0; width: 100%; height: 100%; transform-origin: 50% 50%; }
.sd-rule { position: relative; z-index: 1; pointer-events: none; }
.sd-rule.is-h { height: 0; }
.sd-rule.is-v { width: 0; }
.sd-text.sd-warp { display: block; }
.sd-glyph { position: absolute; left: 0; top: 0; white-space: pre; transform-origin: 0 0; }
.sd-math { white-space: nowrap; }
.sd-math, .sd-math * { text-indent: 0; }
`;

// Equations drawn by KaTeX (the host's own copy, `options.katex`) and read as
// HTML — never put in with innerHTML. Null without KaTeX; for an equation it
// can't read, the maker answers null. Either way the slide shows its words.
function mathMaker(katex) {
  if (typeof katex?.renderToString !== 'function') return null;
  return (latex, display) => {
    let html = '';
    try {
      html = katex.renderToString(display ? `\\displaystyle ${latex}` : latex, {
        throwOnError: false,
        displayMode: false,
        output: 'html',
        strict: 'ignore',
      });
    } catch {
      return null;
    }
    if (!html || !html.includes('class="katex"')) return null;
    const doc = new DOMParser().parseFromString(html, 'text/html');
    if (doc.querySelector('.katex-error')) return null;
    const root = doc.body.firstElementChild;
    return root ? document.importNode(root, true) : null;
  };
}

// Whether any slide holds an equation (its deck then carries KaTeX's styles).
const hasMaths = (models) => models.some((model) => {
  const walk = (items) => items.some((item) => (item.kind === 'group' ? walk(item.items)
    : [item.text, ...(item.cells || []).map((c) => c.text)].some((t) => t?.paras?.some((p) => p.runs.some((r) => r.kind === 'math')))));
  return model ? walk(model.items) : false;
});

const MEDIA_TYPES = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  jpe: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
};
// Videos and sounds a slide plays. A kind the browser can't play (wmv, avi,
// …) still gets its address: the player's error turns it into the grey box.
const CLIP_TYPES = {
  mp4: 'video/mp4',
  m4v: 'video/mp4',
  mov: 'video/quicktime',
  webm: 'video/webm',
  ogv: 'video/ogg',
  wmv: 'video/x-ms-wmv',
  avi: 'video/x-msvideo',
  mpg: 'video/mpeg',
  mpeg: 'video/mpeg',
  mp3: 'audio/mpeg',
  m4a: 'audio/mp4',
  wav: 'audio/wav',
  wma: 'audio/x-ms-wma',
  ogg: 'audio/ogg',
  oga: 'audio/ogg',
  aac: 'audio/aac',
  mid: 'audio/midi',
  midi: 'audio/midi',
};

// The videos and sounds a slide's items play, by part.
const clipsOf = (items, out = new Set()) => {
  for (const item of items) {
    if (item.kind === 'group') clipsOf(item.items, out);
    if (item.clip?.path) out.add(item.clip.path);
  }
  return out;
};
// Old Windows pictures are drawn at twice their size on the slide.
const METAFILE_SCALE = 2;

let deckCount = 0;

const quote = (name) => `"${String(name).replace(/["\\]/g, '')}"`;

// The fonts saved inside, added to the page under names of their own (never a
// face's own name, so a deck's Inter never takes the place of the page's own).
async function loadFonts(pkg, deckId) {
  const faces = new Map(); // typeface (lower case) → family name
  const added = [];
  if (typeof FontFace === 'undefined' || !document.fonts) return { faces, added };
  await Promise.all(pkg.fonts.map(async (font, i) => {
    const family = `pdr${deckId}-f${i}`;
    let any = false;
    await Promise.all(Object.entries(font.files).map(async ([style, part]) => {
      if (!part) return;
      const bytes = await pkg.bytes(part);
      const read = readEmbeddedFont(bytes) || readRawFont(bytes);
      if (!read?.data) return;
      try {
        const face = new FontFace(family, read.data, {
          weight: /bold/i.test(style) ? '700' : '400',
          style: /italic/i.test(style) ? 'italic' : 'normal',
        });
        await face.load();
        document.fonts.add(face);
        added.push(face);
        any = true;
      } catch {
        // A font the browser can't read: its face falls back to its twin.
      }
    }));
    if (any) faces.set(font.typeface.toLowerCase(), family);
  }));
  return { faces, added };
}

// Text widths for tab stops and bullets, from a canvas (the same faces the
// page draws with, the deck's own fonts included once they are added).
let measureCtx;
const measured = new Map();
function measureText(text, { size, family, bold, italic }) {
  if (measureCtx === undefined) {
    try {
      measureCtx = document.createElement('canvas').getContext('2d') || null;
    } catch {
      measureCtx = null;
    }
  }
  if (!measureCtx) return null;
  const font = `${italic ? 'italic ' : ''}${bold ? '700 ' : ''}${size}px ${family || 'Calibri, sans-serif'}`;
  const key = `${font}|${text}`;
  if (measured.has(key)) return measured.get(key);
  measureCtx.font = font;
  const width = measureCtx.measureText(text).width;
  if (measured.size > 5000) measured.clear();
  measured.set(key, width);
  return width;
}

// A face's ascent and descent at a size (WordArt's bent letters stand on
// their baseline by them) and how far `text`'s own letters reach above and
// below it (a stretched bend fills that), or null when the canvas can't tell.
const metricsCache = new Map();
function fontMetrics({ size, family, bold, italic, text = '' }) {
  if (measureText('', { size, family, bold, italic }) === null) return null;
  const font = `${italic ? 'italic ' : ''}${bold ? '700 ' : ''}${size}px ${family || 'Calibri, sans-serif'}`;
  const key = `${font}|${text}`;
  if (metricsCache.has(key)) return metricsCache.get(key);
  measureCtx.font = font;
  const box = measureCtx.measureText('Hg');
  const ink = measureCtx.measureText(text || 'H');
  const finite = (...v) => v.every(Number.isFinite);
  const out = finite(box.fontBoundingBoxAscent, box.fontBoundingBoxDescent)
    ? {
      ascent: box.fontBoundingBoxAscent,
      descent: box.fontBoundingBoxDescent,
      ...(finite(ink.actualBoundingBoxAscent, ink.actualBoundingBoxDescent)
        ? { inkAscent: ink.actualBoundingBoxAscent, inkDescent: ink.actualBoundingBoxDescent }
        : {}),
    }
    : null;
  if (metricsCache.size > 2000) metricsCache.clear();
  metricsCache.set(key, out);
  return out;
}

// A run's faces as a CSS font list: an East Asian or complex-script piece's
// own face first, as PowerPoint picks a face by the character's script.
function fontStacker(faces) {
  const cache = new Map();
  return (fonts, script) => {
    const key = `${script || ''}|${fonts.latin}|${fonts.cs}|${fonts.ea}`;
    if (cache.has(key)) return cache.get(key);
    let order = [fonts.latin, fonts.cs, fonts.ea];
    if (script === 'cs') order = [fonts.cs, fonts.latin, fonts.ea];
    else if (script === 'ea') order = [fonts.ea, fonts.latin, fonts.cs];
    const names = [];
    for (const face of order) {
      if (!face) continue;
      const own = faces.get(face.toLowerCase());
      if (own && !names.includes(own)) names.push(own);
      if (!names.includes(face)) names.push(face);
    }
    const stack = names.length ? withFontFallback(names.map(quote).join(', ')) : '';
    cache.set(key, stack);
    return stack;
  };
}

// Every box a picture part is drawn in (for an old Windows picture's size):
// shapes' and pictures' fills, table cells' fills, and picture bullets.
function largestBoxes(items, out = new Map()) {
  const add = (media, w, h) => {
    if (!media) return;
    const was = out.get(media) || { w: 0, h: 0 };
    out.set(media, { w: Math.max(was.w, w), h: Math.max(was.h, h) });
  };
  const bullets = (text) => {
    for (const para of text?.paras || []) if (para.bullet?.kind === 'picture') add(para.bullet.media, para.bullet.size, para.bullet.size);
  };
  for (const item of items) {
    if (item.kind === 'group') largestBoxes(item.items, out);
    add(item.fill?.media, item.w, item.h);
    bullets(item.text);
    for (const cell of item.cells || []) {
      const w = item.cols.slice(cell.col, cell.col + cell.colSpan).reduce((a, b) => a + b, 0);
      const h = item.rows.slice(cell.row, cell.row + cell.rowSpan).reduce((a, b) => a + b, 0);
      add(cell.fill?.media, w, h);
      bullets(cell.text);
    }
  }
  return out;
}

// The chart (or ink) parts a slide's items name.
const partsOf = (kind, items, out = new Set()) => {
  for (const item of items) {
    if (item.kind === 'group') partsOf(kind, item.items, out);
    if (item.kind === kind) out.add(item.path);
  }
  return out;
};

// The address lists of closed decks: a slide still drawing as its deck closes
// frees what it makes at once, never keeping it after the deck is gone.
const closedUrls = new WeakSet();

// The file's bytes: a File or Blob, an ArrayBuffer, or a typed array.
async function readBytes(file) {
  if (file instanceof ArrayBuffer) return file;
  if (ArrayBuffer.isView(file)) return file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);
  if (typeof file?.arrayBuffer === 'function') return file.arrayBuffer();
  throw new TypeError('openPptxDocument: expected a File, a Blob, an ArrayBuffer or a typed array');
}

/**
 * Open a .pptx: `openPptxDocument(file, options)` → `{ slides, width, height,
 * css, aspects, notesAspects, urls, fontFaces }`.
 *   slides        — each `{ draw, hidden, title, notes }`: `draw()` → a promise
 *                   of the drawn slide with its notes under it, detached, drawn
 *                   the first time it is asked for and kept; `title` is '' when
 *                   the slide has no title and no words;
 *   width, height — the slide size in points (one px each);
 *   css           — the styles for the shadow root the slides are shown in;
 *   aspects, notesAspects — each page's height over its width, without and
 *                   with its notes showing;
 *   urls, fontFaces — the blob addresses made and the fonts saved inside,
 *                   freed and taken off the page by `closePptxDocument`.
 * `file` is a File, a Blob, an ArrayBuffer or a typed array. Options:
 *   katex         — the KaTeX module, to draw equations as real maths
 *                   (without it an equation shows its words);
 *   katexCss      — KaTeX's stylesheet as text, added to `css` when a slide
 *                   holds an equation (its fonts must also be on the page:
 *                   a font declared inside a shadow root is ignored);
 *   drawMetafile  — `(bytes, { width, height }) → Promise<Blob | null>`: draws
 *                   an old Windows picture (EMF / WMF), which no browser can;
 *                   without it such a picture is the grey "can't be shown" box.
 * Opening reads every slide's model and loads the fonts saved inside;
 * pictures, videos, sounds and charts are read as their slide is drawn. Every
 * drawn slide is cleaned all the same (`cleanSlideMarkup`): no handler, no
 * frame or script, no address that leaves the file. Throws a `PptxError`
 * (pptxError.js) for a file that can't be opened: its `code` says why.
 */
export async function openPptxDocument(file, options = {}) {
  const data = await readBytes(file);
  const mathNode = mathMaker(options.katex);
  const drawMetafile = typeof options.drawMetafile === 'function' ? options.drawMetafile : null;
  const pkg = await openSlidePackage(data);
  const deckId = (deckCount += 1);
  const { width, height, slidePaths } = pkg;
  const count = slidePaths.length;
  const slideIndexOf = (p) => slidePaths.indexOf(p);
  const urls = [];
  const addressOf = (blob) => {
    const url = URL.createObjectURL(blob);
    if (closedUrls.has(urls)) URL.revokeObjectURL(url);
    else urls.push(url);
    return url;
  };
  const fonts = await loadFonts(pkg, deckId);
  const fontStack = fontStacker(fonts.faces);

  // A slide that cannot be read is the grey box, never a deck that won't open.
  const slides = await Promise.all(slidePaths.map(async (slidePath, index) => {
    try {
      const layers = await loadSlideLayers(pkg, slidePath);
      // A slide part that is not readable XML is never drawn as an empty slide.
      let model = null;
      try {
        if (layers.slide.root) model = readSlideModel(layers, { index, count, slideIndexOf, defaultTextStyle: pkg.defaultTextStyle, tableStyles: pkg.tableStyles });
      } catch {
        model = null;
      }
      // Title, hidden and notes, from the slide's own XML.
      const slideText = (await pkg.zip.file(slidePath)?.async('string')) || '';
      const info = readSlide(slideText, layers.slide.rels);
      const notesText = info.notesPath ? (await pkg.zip.file(info.notesPath)?.async('string')) || '' : '';
      return { model, hidden: info.hidden, title: plainTitle(info.title || info.firstWords), notes: notesText ? readNotes(notesText) : [] };
    } catch {
      return { model: null, hidden: false, title: '', notes: [] };
    }
  }));

  // Pictures: each part's address, made the first time a slide needs it.
  const mediaUrls = new Map();
  // Each picture's own size in points (a tiled fill's tile), when its header says.
  const mediaSizes = new Map();
  const prepareMedia = async (model) => {
    const boxes = largestBoxes([...model.items, { fill: model.background, w: width, h: height }]);
    await Promise.all([...boxes.entries()].map(async ([part, size]) => {
      if (mediaUrls.has(part)) return;
      mediaUrls.set(part, null);
      const bytes = await pkg.bytes(part);
      if (!bytes) return;
      const ext = part.split('.').pop().toLowerCase();
      let blob = null;
      if (metafileKind(bytes)) {
        if (drawMetafile) {
          try {
            const drawn = await drawMetafile(bytes, { width: size.w * METAFILE_SCALE, height: size.h * METAFILE_SCALE });
            blob = drawn instanceof Blob ? drawn : null;
          } catch {
            blob = null;
          }
        }
      } else if (MEDIA_TYPES[ext]) {
        blob = new Blob([bytes], { type: MEDIA_TYPES[ext] });
        const own = imageSize(bytes);
        if (own) mediaSizes.set(part, own);
      }
      if (!blob) return;
      mediaUrls.set(part, addressOf(blob));
    }));
    // Videos and sounds: their saved bytes, played from an address of their own.
    await Promise.all([...clipsOf(model.items)].map(async (part) => {
      if (mediaUrls.has(part)) return;
      mediaUrls.set(part, null);
      const bytes = await pkg.bytes(part);
      if (!bytes) return;
      const type = CLIP_TYPES[part.split('.').pop().toLowerCase()] || 'application/octet-stream';
      mediaUrls.set(part, addressOf(new Blob([bytes], { type })));
    }));
  };

  // Chart and ink parts, read once each.
  const chartDocs = new Map();
  const prepareCharts = async (model) => {
    await Promise.all([...partsOf('chart', model.items), ...partsOf('ink', model.items)].map(async (part) => {
      if (chartDocs.has(part)) return;
      chartDocs.set(part, null);
      const text = (await pkg.zip.file(part)?.async('string')) || '';
      chartDocs.set(part, parseXml(text));
    }));
  };
  const chartNode = (part, w, h, item = {}) => {
    const doc = chartDocs.get(part);
    if (!doc) return null;
    // A face the chart names, through its slide's theme: '' and `+mn-…` are
    // the body face, `+mj-…` the heading face.
    const face = (name) => {
      const theme = /^\+(mj|mn)-/.exec(name || '');
      const latin = !name ? item.fonts?.minor : theme ? item.fonts?.[theme[1] === 'mj' ? 'major' : 'minor'] : name;
      return latin ? fontStack({ latin }) : '';
    };
    let markup = null;
    try {
      markup = chartSvg(doc, w, h, { ptPx: 1, scheme: item.scheme, map: item.map, face, measure: measureText });
    } catch {
      markup = null;
    }
    if (!markup) return null;
    // The chart as drawn here (its words escaped), read as SVG — never as HTML.
    const svgDoc = new DOMParser().parseFromString(markup, 'image/svg+xml');
    const root = svgDoc.documentElement;
    if (!root || root.localName !== 'svg' || svgDoc.getElementsByTagName('parsererror').length) return null;
    return document.importNode(root, true);
  };

  const missingSlide = () => {
    const box = document.createElement('div');
    box.className = 'doc-missing';
    box.style.width = `${width}px`;
    box.style.height = `${height}px`;
    return box;
  };

  const drawn = new Map();
  const drawAt = (index) => {
    if (!drawn.has(index)) {
      drawn.set(index, (async () => {
        const slide = slides[index];
        const root = document.createElement('div');
        root.className = `doc-root slide-root${slide.hidden ? ' is-hidden' : ''}`;
        root.style.width = `${width}px`;
        const frame = document.createElement('div');
        frame.className = 'slide-frame';
        frame.style.height = `${height}px`;
        let page = null;
        if (slide.model) {
          try {
            await Promise.all([prepareMedia(slide.model), prepareCharts(slide.model)]);
            page = drawSlide(slide.model, {
              width,
              height,
              mediaUrl: (part) => mediaUrls.get(part) || null,
              mediaSize: (part) => mediaSizes.get(part) || null,
              chartNode,
              inkStrokes: (part) => {
                const doc = chartDocs.get(part);
                return doc ? readInk(doc) : null;
              },
              fontStack,
              mathNode,
              linkAttr: LINK_ATTR,
              idPrefix: `s${index + 1}`,
              measure: measureText,
              metrics: fontMetrics,
            });
          } catch {
            page = null;
          }
        }
        frame.append(page || missingSlide());
        root.append(frame);
        if (slide.notes.length) root.append(notesNode(slide.notes, width));
        cleanSlideMarkup(root);
        return root;
      })());
    }
    return drawn.get(index);
  };

  // The pages' heights with their notes showing, measured once.
  const measure = measureRoot();
  let notesAspects;
  try {
    const style = document.createElement('style');
    style.textContent = SLIDE_CSS;
    measure.root.append(style);
    notesAspects = slides.map((slide) => {
      if (!slide.notes.length) return height / width;
      const root = document.createElement('div');
      root.className = 'doc-root slide-root notes-on';
      root.style.width = `${width}px`;
      const frame = document.createElement('div');
      frame.className = 'slide-frame';
      frame.style.height = `${height}px`;
      root.append(frame, notesNode(slide.notes, width));
      measure.root.append(root);
      const h = root.offsetHeight || height;
      root.remove();
      return Math.max(height, h) / width;
    });
  } finally {
    measure.remove();
  }

  return {
    slides: slides.map((slide, index) => ({
      draw: () => drawAt(index),
      hidden: slide.hidden,
      title: slide.title,
      notes: slide.notes,
    })),
    width,
    height,
    css: options.katexCss && hasMaths(slides.map((s) => s.model)) ? `${SLIDE_CSS}${options.katexCss}` : SLIDE_CSS,
    aspects: slides.map(() => height / width),
    notesAspects,
    urls,
    fontFaces: fonts.added,
  };
}

/** Free a deck's picture addresses and take its fonts off the page. */
export function closePptxDocument(deck) {
  if (deck?.urls) closedUrls.add(deck.urls);
  freeBlobUrls(deck?.urls);
  for (const face of deck?.fontFaces || []) document.fonts?.delete(face);
}
