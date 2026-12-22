// The types of what index.js exports. Written by hand: test/types.test.js and
// `npm run test:types` check that they still match the code.

// ── Showing a deck ──────────────────────────────────────────────────────────

/** A `.pptx`: a `File`, a `Blob`, an `ArrayBuffer` or a typed array. */
export type PptxFile = Blob | ArrayBuffer | ArrayBufferView;

export interface OpenOptions {
  /** Your own copy of [KaTeX](https://katex.org), to draw equations as real maths. Without it an equation shows its words. */
  katex?: { renderToString(latex: string, options?: any): string };
  /** KaTeX's stylesheet as text, added to `deck.css` when a slide holds an equation. It must also be loaded on the page itself, for its fonts. */
  katexCss?: string;
  /** Draws an old Windows picture (EMF or WMF), which no browser can. `width` and `height` are the pixels to draw at. Without it, or for `null`, the picture is a grey box. */
  drawMetafile?: (bytes: Uint8Array, size: { width: number; height: number }) => Blob | null | Promise<Blob | null>;
}

export interface ViewerOptions extends OpenOptions {
  /** Show the speaker notes under each slide. Default `false`. */
  notes?: boolean;
  /** `false` draws every slide before the promise resolves, not each as it comes near the view. Default `true`. */
  lazy?: boolean;
  /** Called when a web or mail address is clicked, in place of opening it in a new tab. Only ever an `http:`, `https:` or `mailto:` address. */
  onLink?: (address: string) => void;
}

export interface PptxViewer {
  /** The open deck. */
  readonly deck: PptxDeck;
  /** Scrolls to a slide, counted from 1. A number the deck doesn't have does nothing. */
  readonly goToSlide: (slideNumber: number) => void;
  /** Takes the slides off the page and frees the deck. */
  readonly close: () => void;
}

/**
 * Show a `.pptx` in an element of the page: slides in a column, scaled to its
 * width, each drawn as it comes near the view. Another file in the same
 * element replaces the first.
 *
 * @throws {PptxError} when the file can't be opened; its `code` says why.
 */
export function showPptx(file: PptxFile, container: Element | ShadowRoot, options?: ViewerOptions): Promise<PptxViewer>;

/**
 * Why a file could not be opened:
 * - `password-protected`: locked, with a password or with restricted access
 * - `old-format`: an old `.ppt`, from before PowerPoint 2007
 * - `not-a-presentation`: a Word file, a picture, any other file
 * - `damaged`: empty, cut short, or its slides are lost
 * - `no-slides`: a presentation with nothing in it
 */
export type PptxErrorCode = 'password-protected' | 'old-format' | 'not-a-presentation' | 'damaged' | 'no-slides';

/** A file that could not be opened. `message` is plain English, fit to show. */
export class PptxError extends Error {
  constructor(code: PptxErrorCode, options?: { cause?: unknown });
  readonly code: PptxErrorCode;
}

// ── Laying the slides out yourself ──────────────────────────────────────────

export interface PptxSlide {
  /** Draws the slide the first time and keeps it: the same element every time, so clone it before putting it on the page. */
  readonly draw: () => Promise<HTMLDivElement>;
  /** Hidden in PowerPoint. */
  readonly hidden: boolean;
  /** Its title, else its first words, else `''`. */
  readonly title: string;
  /** Its speaker notes, one string per paragraph. */
  readonly notes: readonly string[];
}

export interface PptxDeck {
  readonly slides: readonly PptxSlide[];
  /** The slide size in points, drawn one pixel each. */
  readonly width: number;
  readonly height: number;
  /** The styles to put in the shadow root the slides are shown in. */
  readonly css: string;
  /** Each page's height over its width, without its notes. */
  readonly aspects: readonly number[];
  /** Each page's height over its width, with its notes showing. */
  readonly notesAspects: readonly number[];
  /** The `blob:` addresses made so far; `closePptxDocument` frees them. */
  readonly urls: readonly string[];
  /** The fonts saved in the file, added to the page; `closePptxDocument` takes them off. */
  readonly fontFaces: readonly FontFace[];
}

/**
 * Open a `.pptx`, to lay its slides out yourself. Call `closePptxDocument`
 * when they are gone from the page.
 *
 * @throws {PptxError} when the file can't be opened; its `code` says why.
 */
export function openPptxDocument(file: PptxFile, options?: OpenOptions): Promise<PptxDeck>;

/** Free a deck's picture and media addresses, and take its fonts off the page. */
export function closePptxDocument(deck: PptxDeck | null | undefined): void;

/** The slides' own styles: `deck.css` without KaTeX's. */
export const SLIDE_CSS: string;

/** The attribute a link keeps its address in: a web address, or `#slide-3`. */
export const LINK_ATTR: 'data-doc-href';

/** Removes whatever could run, frame or load something from drawn slides, in place. */
export function cleanSlideMarkup(root: Element | DocumentFragment): void;

// ── A chart on its own ──────────────────────────────────────────────────────

export interface FontChoice { size: number; family?: string; bold?: boolean; italic?: boolean }

export interface ChartOptions {
  /** Pixels per point, for the chart's words and lines: 1 by default, as on a slide; `96 / 72` for a page laid out in CSS pixels. */
  ptPx?: number;
  /** The document theme's colours, as `{ dk1: 'rrggbb', accent1: 'rrggbb', … }`. Office's own without it. */
  scheme?: Record<string, string>;
  /** The slide's colour map, as `{ tx1: 'lt1', bg1: 'dk1', … }`. The standard one without it. */
  map?: Record<string, string>;
  /** A typeface named in the chart as a CSS font list; `''` asks for the chart's main face, `'+mj-lt'` and `'+mn-lt'` for the theme's heading and body faces. An empty answer falls back to Calibri or its closest twin. */
  face?: (typeface: string) => string;
  /** A text's width in pixels, for where words wrap and labels fit. Estimated without it. */
  measure?: (text: string, font: FontChoice) => number | null;
}

/**
 * Draw one chart from a `.pptx`, `.docx` or `.xlsx`: its chart part
 * (`ppt/charts/chart1.xml`, `word/charts/chart1.xml`, …) parsed as XML, at
 * `width` × `height` pixels.
 *
 * @returns SVG markup, the file's words escaped; `null` for a kind of chart it
 * can't draw, or one with nothing in it.
 */
export function chartSvg(chart: XMLDocument | null, width: number, height: number, options?: ChartOptions): string | null;

// ── The stages underneath ───────────────────────────────────────────────────
// For a host that draws its own way. The deepest details are left as `any`;
// the files in src/slides/ describe them.

/** A part's links to others, by id. */
export type PartLinks = Map<string, { type: string; target: string; external: boolean }>;

/** An open `.pptx`, its parts read as they are asked for. */
export interface SlidePackage {
  /** The JSZip object. Left as `any`: JSZip's types need Node's, which a browser project may not have. */
  zip: any;
  /** A part as XML; `null` when it is missing or can't be read. */
  xml(path: string): Promise<XMLDocument | null>;
  rels(path: string): Promise<PartLinks>;
  bytes(path: string): Promise<Uint8Array | null>;
  text(path: string): Promise<string>;
  /** The slides' parts, in the deck's order. */
  slidePaths: string[];
  /** The slide size in points. */
  width: number;
  height: number;
  fonts: { typeface: string; files: Record<'regular' | 'bold' | 'italic' | 'boldItalic', string | null> }[];
  themePath: string | null;
  tableStyles: (id: string) => Element | null;
  defaultTextStyle: Element | null;
}

/** @throws {PptxError} when the file can't be opened; its `code` says why. */
export function openSlidePackage(data: ArrayBuffer): Promise<SlidePackage>;

export interface SlidePart {
  path: string;
  doc: XMLDocument | null;
  root: Element | null;
  rels: PartLinks;
}

/** What a slide is drawn from: itself, its layout, master and theme. */
export interface SlideLayers {
  slide: SlidePart;
  layout: SlidePart | null;
  master: SlidePart | null;
  theme: any;
  map: any;
  txStyles: Record<'title' | 'body' | 'other', Element | null>;
  layoutPhs: any[];
  masterPhs: any[];
  parts: Map<string, SlidePart>;
  legacy: Map<string, string>;
}

export function loadSlideLayers(pkg: SlidePackage, slidePath: string): Promise<SlideLayers>;

/** A place on the slide, in points; `rot` in degrees. */
export interface SlideBox {
  x: number;
  y: number;
  w: number;
  h: number;
  rot: number;
  flipH: boolean;
  flipV: boolean;
}

export interface ShapeItem extends SlideBox {
  kind: 'shape';
  geometry: any;
  fill: any;
  line: any;
  text: any;
  effects: any;
}
export interface PictureItem extends SlideBox {
  kind: 'picture';
  geometry: any;
  fill: any;
  line: any;
  effects?: any;
  /** A video or sound, this picture its poster. `path` is `null` when it only links to a file elsewhere. */
  clip?: { kind: 'video' | 'audio'; path: string | null };
  alt?: string;
}
export interface GroupItem extends SlideBox { kind: 'group'; items: SlideItem[]; effects: any }
export interface ChartItem extends SlideBox {
  kind: 'chart';
  path: string;
  scheme: any;
  map: any;
  fonts: { major: string; minor: string };
  alt?: string;
}
export interface InkItem extends SlideBox { kind: 'ink'; path: string }
export interface TableItem extends SlideBox {
  kind: 'table';
  /** The columns' widths and the rows' heights. */
  cols: number[];
  rows: number[];
  background: any;
  cells: { row: number; col: number; rowSpan: number; colSpan: number; fill: any; text: any; tlbr: any; bltr: any }[];
  hLines: { at: number; col: number; line: any }[];
  vLines: { at: number; row: number; line: any }[];
}
/** A part that can't be shown: a grey box. */
export interface MissingItem extends SlideBox { kind: 'missing' }

export type SlideItem = ShapeItem | PictureItem | GroupItem | ChartItem | InkItem | TableItem | MissingItem;

/** A slide as plain data: everything on it, in the order it is drawn. */
export interface SlideModel {
  background: any;
  items: SlideItem[];
  /** The picture parts it uses. */
  media: string[];
}

export function readSlideModel(layers: SlideLayers, options?: {
  /** The slide's place in the deck, from 0, and how many there are: for slide numbers and links. */
  index?: number;
  count?: number;
  slideIndexOf?: (path: string) => number;
  defaultTextStyle?: Element | null;
  tableStyles?: (id: string) => Element | null;
}): SlideModel;

export interface DrawOptions {
  /** The slide size in points. */
  width: number;
  height: number;
  /** A picture or media part's address, or `null` for a grey box. */
  mediaUrl: (path: string) => string | null;
  /** A picture's own size in points, for a tiled fill. */
  mediaSize?: (path: string) => { w: number; h: number } | null;
  chartNode?: (path: string, w: number, h: number, item: ChartItem) => Element | null;
  inkStrokes?: (path: string) => any;
  /** A run's faces as a CSS font list. */
  fontStack: (fonts: { latin?: string; ea?: string; cs?: string }, script?: string) => string;
  mathNode?: ((latex: string, display: boolean) => Element | null) | null;
  /** The attribute links keep their address in (`LINK_ATTR`). Without it, links are plain words. */
  linkAttr?: string;
  /** Goes before every id in the slide's SVG, so two slides can share a page. */
  idPrefix?: string;
  /** A text's width in pixels, for tab stops and bullets. */
  measure?: (text: string, font: FontChoice) => number | null;
  /** A face's ascent and descent, for WordArt. */
  metrics?: (font: FontChoice & { text?: string }) => { ascent: number; descent: number; inkAscent?: number; inkDescent?: number } | null;
}

export function drawSlide(model: SlideModel, options: DrawOptions): HTMLDivElement;
