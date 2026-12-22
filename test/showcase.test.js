import { afterEach, beforeAll, describe, expect, test, vi } from 'vitest';
import { openPptxDocument } from '../src/index.js';
import { sampleDeck } from './sampleDecks.js';

// The showcase deck, saved by PowerPoint: each check is something PowerPoint
// draws that this renderer once drew differently.

// Node's blob addresses don't take jsdom's Blobs.
URL.createObjectURL = () => 'blob:test';

let slides;

beforeAll(async () => {
  const deck = await openPptxDocument(sampleDeck('showcase.pptx'));
  slides = await Promise.all(deck.slides.map((slide) => slide.draw()));
});

const spanOf = (slide, words) => [...slide.querySelectorAll('span')].find((span) => span.textContent === words);

afterEach(() => vi.unstubAllGlobals());

describe('the showcase deck', () => {
  test('draws every slide, with no grey boxes', () => {
    expect(slides).toHaveLength(7);
    for (const slide of slides) expect(slide.querySelectorAll('.doc-missing')).toHaveLength(0);
  });

  test("fades a shadow over PowerPoint's distance", () => {
    // The square's shadow has a 20 pt blur: a standard deviation of 10.
    expect(slides[0].querySelector('.sd-fx').style.filter).toContain('0px 8px 10px');
  });

  test("shows a chart's legend names whole", () => {
    const words = [...slides[1].querySelectorAll('text')].map((text) => text.textContent);
    expect(words.filter((word) => word === 'Tea')).toHaveLength(2);
    expect(words).toContain('Juice');
    expect(words.filter((word) => word.includes('…'))).toEqual([]);
  });

  test("marks an axis's ticks between its categories", () => {
    const ticks = [...slides[1].querySelectorAll('svg line')]
      .filter((line) => line.getAttribute('x1') === line.getAttribute('x2'))
      .map((line) => line.getAttribute('y2') - line.getAttribute('y1'));
    expect(ticks).toHaveLength(7); // six months
    for (const length of ticks) expect(length).toBeCloseTo(3.5, 1);
  });

  test('leaves no space under the last paragraph, so SmartArt words sit in the middle', () => {
    expect(spanOf(slides[2], 'Measure').closest('.sd-p').style.marginBottom).toBe('');
    // Between paragraphs it stays.
    expect(spanOf(slides[6], 'Read the code on GitHub').closest('.sd-p').style.marginBottom).toBe('12px');
  });

  test('copies a shape for its reflection only where the browser has none', async () => {
    const drawn = async (supported) => {
      vi.stubGlobal('CSS', { supports: () => supported });
      const deck = await openPptxDocument(sampleDeck('showcase.pptx'));
      return [...(await deck.slides[4].draw()).querySelectorAll('.sd-mirror')];
    };
    expect(await drawn(true)).toHaveLength(0);
    const mirrors = await drawn(false); // as in Firefox
    expect(mirrors).toHaveLength(1);
    const [mirror] = mirrors;
    expect(mirror.querySelectorAll('svg')).toHaveLength(1);
    expect(mirror.style.transform).toBe('scaleY(-1)');
    expect(mirror.style.top).toBe(mirror.parentElement.style.height);
    // Only for show: nothing in it is read, focused or named twice.
    expect(mirror.getAttribute('aria-hidden')).toBe('true');
    expect(mirror.hasAttribute('inert')).toBe(true);
    expect(mirror.querySelectorAll('[id]')).toHaveLength(0);
  });

  test('writes an equation on one line when there is no KaTeX', () => {
    const words = slides[5].textContent;
    expect(words).toContain('x=(−b±√(b^2−4ac))/(2a)');
    expect(words).toContain('∫_(−∞)^∞ e^(−x^2)dx=√π');
    expect(words).toContain('∑_(n=1)^∞ 1/(n^2)=(π^2)/6');
  });

  test("keeps a link in its text's colour when the slide asks for it", () => {
    const colour = (words) => spanOf(slides[6], words).style.color;
    expect(colour('Read the code on GitHub')).toBe(colour('Links work, by mouse or keyboard:'));
  });
});
