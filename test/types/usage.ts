// Never run: `npm run test:types` checks that this compiles. It uses the
// package the way an app would, by its name. Under each `@ts-expect-error` is
// a mistake the types must catch; the check fails if one is let through.
import {
  chartSvg, cleanSlideMarkup, closePptxDocument, drawSlide, LINK_ATTR, loadSlideLayers, openPptxDocument, openSlidePackage,
  PptxError, readSlideModel, showPptx, SLIDE_CSS,
  type PptxErrorCode, type PptxViewer, type SlideItem,
} from 'pptx-dom-renderer';

declare const file: File;
declare const element: HTMLElement;

// ── The viewer ──
export async function view(): Promise<PptxViewer> {
  const viewer = await showPptx(file, element, {
    notes: true,
    lazy: false,
    onLink: (address) => console.log(address.toUpperCase()),
    drawMetafile: async (bytes, { width, height }) => (bytes.length ? new Blob([`${width * height}`]) : null),
  });
  viewer.goToSlide(3);
  const titles: string[] = viewer.deck.slides.map((slide) => slide.title);
  console.log(titles);

  await showPptx(new ArrayBuffer(8), element);
  await showPptx(new Uint8Array(8), element.attachShadow({ mode: 'open' }), {});

  // @ts-expect-error: querySelector may find nothing
  await showPptx(file, document.querySelector('#slides'));
  // @ts-expect-error: a path is not a file
  await showPptx('deck.pptx', element);
  // @ts-expect-error: no such option
  await showPptx(file, element, { speakerNotes: true });
  // @ts-expect-error: the deck is only to be read
  viewer.deck.width = 100;
  return viewer;
}

// ── Errors: every code can be told apart ──
export function explain(error: unknown): string {
  if (!(error instanceof PptxError)) throw error;
  const code: PptxErrorCode = error.code;
  // @ts-expect-error: no such code
  if (code === 'password') return '';
  switch (code) {
    case 'password-protected': return 'locked';
    case 'old-format': return 'old';
    case 'not-a-presentation': return 'something else';
    case 'damaged': return `damaged: ${String(error.cause)}`;
    case 'no-slides': return 'empty';
    default: {
      const none: never = code;
      return none;
    }
  }
}

// ── Laying the slides out yourself, with KaTeX (its own types are stricter) ──
declare const katex: { renderToString(tex: string, options?: { displayMode?: boolean; output?: 'html' | 'mathml' }): string };
export async function layOut(): Promise<void> {
  const deck = await openPptxDocument(file, { katex, katexCss: '' });
  for (const slide of deck.slides) {
    const page = (await slide.draw()).cloneNode(true);
    if (!slide.hidden) element.append(page, ...slide.notes);
  }
  const ratio: number = deck.aspects[0]! + deck.height / deck.width;
  console.log(ratio, `[${LINK_ATTR}]`, SLIDE_CSS + deck.css);
  closePptxDocument(deck);
}

// ── A chart on its own ──
export function drawChart(xml: string): void {
  const chart = new DOMParser().parseFromString(xml, 'application/xml');
  const svg: string | null = chartSvg(chart, 480, 270, {
    ptPx: 96 / 72, scheme: { accent1: '4472c4' }, face: (name) => name || 'Arial', measure: (text, { size }) => text.length * size,
  });
  element.innerHTML = svg ?? '';
  chartSvg(chart, 480, 270);
  // @ts-expect-error: the part must be parsed first
  chartSvg(xml, 480, 270);
  // @ts-expect-error: it may be a chart that can't be drawn
  const always: string = chartSvg(chart, 480, 270);
  console.log(always);
}

// ── The stages underneath ──
export async function stages(): Promise<void> {
  const pkg = await openSlidePackage(await file.arrayBuffer());
  const { slidePaths, width, height, defaultTextStyle, tableStyles } = pkg;
  const presentation: string | undefined = await pkg.zip.file('ppt/presentation.xml')?.async('string');
  console.log(presentation);
  for (const [index, path] of slidePaths.entries()) {
    const model = readSlideModel(await loadSlideLayers(pkg, path), {
      index, count: slidePaths.length, slideIndexOf: (p) => slidePaths.indexOf(p), defaultTextStyle, tableStyles,
    });
    const names = (items: SlideItem[]): string[] => items.flatMap((item) => (item.kind === 'group' ? names(item.items) : [item.kind]));
    console.log(names(model.items));
    const drawn = drawSlide(model, { width, height, mediaUrl: () => null, fontStack: (fonts) => fonts.latin ?? '', linkAttr: LINK_ATTR });
    cleanSlideMarkup(drawn);
    // @ts-expect-error: drawing words needs fontStack
    drawSlide(model, { width, height, mediaUrl: () => null });
    // @ts-expect-error: drawing pictures needs mediaUrl
    drawSlide(model, { width, height, fontStack: () => '' });
  }
}
