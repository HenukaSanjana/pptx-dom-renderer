import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { beforeAll, describe, expect, test } from 'vitest';
import { openPptxDocument } from '../src/index.js';
import { drawSlide } from '../src/slides/slideDraw.js';

// Node's blob addresses don't take jsdom's Blobs; the renderer only needs a
// `blob:` string. (Each test file runs on its own, so this stays here.)
let blobs = 0;
URL.createObjectURL = () => `blob:test-${(blobs += 1)}`;
URL.revokeObjectURL = () => {};

// A 1×1 PNG picture.
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

// PowerPoint's "Mark as decorative" tick box, as it saves it.
const DECORATIVE = '<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}">'
  + '<adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/>'
  + '</a:ext></a:extLst>';

// A picture as PowerPoint saves it; `cNvPr` holds its alt text.
const picture = (id, attrs = '', inside = '', blip = '') => `
  <p:pic>
    <p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}" ${attrs}>${inside}</p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
    <p:blipFill><a:blip r:embed="rIdAltTest">${blip}</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:xfrm><a:off x="${id * 1000000}" y="3000000"/><a:ext cx="914400" cy="914400"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  </p:pic>`;

// The sample table deck with pictures added to its slide.
async function deckWithPictures(pictures) {
  const zip = await JSZip.loadAsync(readFileSync('test/fixtures/table.pptx'));
  const slide = await zip.file('ppt/slides/slide1.xml').async('string');
  zip.file('ppt/slides/slide1.xml', slide.replace('</p:spTree>', `${pictures}</p:spTree>`));
  const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels').async('string');
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels.replace('</Relationships>',
    '<Relationship Id="rIdAltTest" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/alt-test.png"/></Relationships>'));
  zip.file('ppt/media/alt-test.png', PNG);
  const deck = await openPptxDocument(await zip.generateAsync({ type: 'uint8array' }));
  return deck.slides[0].draw();
}

describe('alt text of pictures in a .pptx', () => {
  let page;
  beforeAll(async () => {
    page = await deckWithPictures([
      picture(11, 'descr="A red apple on a wooden table"'),
      picture(12, 'title="Company logo"'),
      picture(13, 'descr="A thin line"', DECORATIVE),
      picture(14),
      picture(15, 'descr="A grey photo of a cat"', '', '<a:grayscl/>'),
    ].join(''));
  });

  const pictures = () => [...page.querySelectorAll('img')];

  test("a picture's description becomes its alt text", () => {
    expect(pictures()[0].alt).toBe('A red apple on a wooden table');
  });

  test('the older "title" field is used when there is no description', () => {
    expect(pictures()[1].alt).toBe('Company logo');
  });

  test('a picture marked decorative stays silent, even with a description', () => {
    expect(pictures()[2].getAttribute('alt')).toBe('');
  });

  test('a picture with no description stays silent (never its blob: address)', () => {
    expect(pictures()[3].getAttribute('alt')).toBe('');
  });

  test('a recoloured picture (drawn in SVG) is named too', () => {
    const svg = page.querySelector('svg[role="img"]');
    expect(svg?.getAttribute('aria-label')).toBe('A grey photo of a cat');
    expect(svg?.hasAttribute('aria-hidden')).toBe(false);
  });
});

// The drawing step on its own, for the kinds of item a test deck can't easily hold.
describe('drawing alt text', () => {
  const crop = { l: 0, t: 0, r: 0, b: 0 };
  const pictureFill = { type: 'picture', media: 'ppt/media/a.png', crop, stretch: crop, alpha: 1, recolour: [], tile: null };
  const draw = (item, opts = {}) => drawSlide({ background: null, items: [item] }, {
    width: 960, height: 540, mediaUrl: () => 'blob:test', ...opts,
  });
  const at = { x: 0, y: 0, w: 100, h: 100, rot: 0 };

  test("a picture that can't be shown keeps its description on the grey box", () => {
    const slide = draw({ kind: 'picture', ...at, geometry: null, fill: pictureFill, line: null, alt: 'A map of the city' }, { mediaUrl: () => null });
    const missing = slide.querySelector('.doc-missing');
    expect(missing.getAttribute('role')).toBe('img');
    expect(missing.getAttribute('aria-label')).toBe('A map of the city');
  });

  test("a video's description goes on the player, not on its poster too", () => {
    const slide = draw({ kind: 'picture', ...at, geometry: null, fill: pictureFill, line: null, alt: 'Product demo', clip: { kind: 'video', path: 'ppt/media/v.mp4' } });
    expect(slide.querySelector('video').getAttribute('aria-label')).toBe('Product demo');
    expect(slide.querySelector('img').getAttribute('alt')).toBe('');
  });

  test("a chart's description replaces the name taken from its title", () => {
    const chartNode = () => {
      const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      svg.setAttribute('role', 'img');
      svg.setAttribute('aria-label', 'Sales');
      return svg;
    };
    const slide = draw({ kind: 'chart', ...at, path: 'ppt/charts/chart1.xml', alt: 'Sales doubled from 2024 to 2026' }, { chartNode });
    expect(slide.querySelector('svg').getAttribute('aria-label')).toBe('Sales doubled from 2024 to 2026');
  });
});
