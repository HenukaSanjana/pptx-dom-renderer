import { describe, expect, test } from 'vitest';
import { parseXml, readNotes, readRels, readSlide, relsPathOf, runLink } from '../src/pptxDeck.js';

// The XML namespaces a real .pptx uses, so the test files look like the real thing.
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
  + 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
  + 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

// A shape with words, optionally a placeholder (title, body, …).
const shape = (text, placeholder = '') => `
  <p:sp>
    <p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr/>
      <p:nvPr>${placeholder ? `<p:ph type="${placeholder}"/>` : ''}</p:nvPr></p:nvSpPr>
    <p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody>
  </p:sp>`;
const slideXml = (shapes, attrs = '') => `<p:sld ${NS} ${attrs}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`;

describe('parseXml', () => {
  test('reads good XML', () => {
    expect(parseXml('<a><b/></a>').documentElement.localName).toBe('a');
  });

  test('gives null for broken XML instead of throwing', () => {
    expect(parseXml('<a><b></a>')).toBeNull();
    expect(parseXml('')).toBeNull();
  });
});

describe('relsPathOf', () => {
  test("finds where a part's relationships are saved", () => {
    expect(relsPathOf('ppt/slides/slide1.xml')).toBe('ppt/slides/_rels/slide1.xml.rels');
  });
});

describe('readRels', () => {
  const rels = readRels(`
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="${REL}/image" Target="../media/image1.png"/>
      <Relationship Id="rId2" Type="${REL}/hyperlink" Target="https://example.com/" TargetMode="External"/>
      <Relationship Id="rId3" Type="${REL}/hyperlink" Target="javascript:alert(1)"/>
      <Relationship Id="rId4" Type="${REL}/image" Target="../media/my%20picture.png"/>
    </Relationships>`, 'ppt/slides/slide1.xml');

  test('turns a relative path into a path inside the zip', () => {
    expect(rels.get('rId1')).toEqual({ type: `${REL}/image`, target: 'ppt/media/image1.png', external: false });
  });

  test('marks web addresses as external', () => {
    expect(rels.get('rId2')).toMatchObject({ target: 'https://example.com/', external: true });
  });

  test('never treats an address with a scheme (like javascript:) as a file inside', () => {
    expect(rels.get('rId3').external).toBe(true);
  });

  test('decodes %-escapes in file names', () => {
    expect(rels.get('rId4').target).toBe('ppt/media/my picture.png');
  });
});

describe('readSlide', () => {
  const notesRels = new Map([
    ['rId9', { type: `${REL}/notesSlide`, target: 'ppt/notesSlides/notesSlide1.xml', external: false }],
  ]);

  test("finds the title placeholder's words, with spaces cleaned", () => {
    const info = readSlide(slideXml(shape('Quarterly   results', 'title') + shape('First point', 'body')), new Map());
    expect(info.title).toBe('Quarterly results');
    expect(info.hidden).toBe(false);
  });

  test('a slide with no title still has its first words', () => {
    const info = readSlide(slideXml(shape('Just a text box')), new Map());
    expect(info.title).toBe('');
    expect(info.firstWords).toBe('Just a text box');
  });

  test('knows a hidden slide', () => {
    expect(readSlide(slideXml(shape('x'), 'show="0"'), new Map()).hidden).toBe(true);
  });

  test('finds the speaker notes part', () => {
    expect(readSlide(slideXml(''), notesRels).notesPath).toBe('ppt/notesSlides/notesSlide1.xml');
  });

  test('broken XML gives an empty slide, not an error', () => {
    expect(readSlide('<p:sld', new Map())).toMatchObject({ title: '', firstWords: '', hidden: false });
  });
});

describe('readNotes', () => {
  test('gives one line per paragraph and drops empty ones', () => {
    const notes = `<p:notes ${NS}><p:cSld><p:spTree>
      <p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr/><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr></p:sp>
      <p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:txBody><a:bodyPr/>
          <a:p><a:r><a:t>Say hello</a:t></a:r></a:p>
          <a:p/>
          <a:p><a:r><a:t>Then   the demo</a:t></a:r></a:p>
        </p:txBody></p:sp>
    </p:spTree></p:cSld></p:notes>`;
    expect(readNotes(notes)).toEqual(['Say hello', 'Then the demo']);
  });
});

describe('runLink', () => {
  // A text run's settings holding a click action.
  const runWithClick = (attrs) => parseXml(`<a:rPr ${NS}><a:hlinkClick ${attrs}/></a:rPr>`).documentElement;
  const deck = { index: 1, count: 5, slideIndexOf: (path) => ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml'].indexOf(path) };

  test('"next slide" becomes #slide-N (counting from 1)', () => {
    const rPr = runWithClick('r:id="" action="ppaction://hlinkshowjump?jump=nextslide"');
    expect(runLink(rPr, new Map(), deck)).toBe('#slide-3');
  });

  test('"previous slide" on the first slide goes nowhere', () => {
    const rPr = runWithClick('r:id="" action="ppaction://hlinkshowjump?jump=previousslide"');
    expect(runLink(rPr, new Map(), { ...deck, index: 0 })).toBeNull();
  });

  test('a link to another slide in the file', () => {
    const rels = new Map([['rId5', { type: `${REL}/slide`, target: 'ppt/slides/slide1.xml', external: false }]]);
    expect(runLink(runWithClick('r:id="rId5" action="ppaction://hlinksldjump"'), rels, deck)).toBe('#slide-1');
  });

  test('a web link keeps its address', () => {
    const rels = new Map([['rId6', { type: `${REL}/hyperlink`, target: 'https://example.com/', external: true }]]);
    expect(runLink(runWithClick('r:id="rId6"'), rels, deck)).toBe('https://example.com/');
  });
});
