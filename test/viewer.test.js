import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { LINK_ATTR, showPptx } from '../src/index.js';
import { deckWithLinks, sampleDeck } from './sampleDecks.js';

// What only a real browser can show (sizes, drawing on scroll, a video that
// won't play) is tested in test/visual/viewer.spec.js.

// Node's blob addresses don't take jsdom's Blobs, and jsdom doesn't scroll.
URL.createObjectURL = () => 'blob:test';
URL.revokeObjectURL = () => {};
const scrolledTo = [];
Element.prototype.scrollIntoView = function scrollIntoView() {
  scrolledTo.push(this);
};

const TEXT = sampleDeck('text-and-bullets.pptx'); // three slides, notes on the first
const TABLE = sampleDeck('table.pptx'); // one slide

let container;
beforeEach(() => {
  container = document.createElement('div');
  document.body.append(container);
  scrolledTo.length = 0;
});
afterEach(() => {
  container.remove();
  vi.restoreAllMocks();
});

const hosts = () => [...container.querySelectorAll('.pptx-slide')];
const words = (host) => host.shadowRoot.querySelector('.sd-slide')?.textContent || '';

describe('showPptx', () => {
  test('puts every slide in the container, each named for screen readers', async () => {
    const viewer = await showPptx(TEXT, container, { lazy: false });
    expect(hosts()).toHaveLength(3);
    expect(viewer.deck.slides).toHaveLength(3);
    hosts().forEach((host, i) => {
      expect(words(host)).not.toBe('');
      expect(host.getAttribute('aria-label')).toBe(`${i + 1}. ${viewer.deck.slides[i].title}`);
    });
  });

  test('leaves what else is in the container alone', async () => {
    container.innerHTML = '<h1>My deck</h1>';
    const viewer = await showPptx(TABLE, container);
    viewer.close();
    expect(container.innerHTML).toBe('<h1>My deck</h1>');
  });

  test('shows speaker notes only when asked', async () => {
    const page = () => hosts()[0].shadowRoot.querySelector('.slide-root');
    await showPptx(TEXT, container, { lazy: false });
    expect(page().classList.contains('notes-on')).toBe(false);
    await showPptx(TEXT, container, { lazy: false, notes: true });
    expect(page().classList.contains('notes-on')).toBe(true);
  });

  test('says so when the container is missing, before reading the file', async () => {
    await expect(showPptx(TABLE, document.querySelector('#nowhere'))).rejects.toThrow(/expected an element/);
  });

  test("passes openPptxDocument's own options on", async () => {
    const drawMetafile = vi.fn(() => null);
    await showPptx(await deckWithLinks([], { emf: true }), container, { lazy: false, drawMetafile });
    expect(drawMetafile).toHaveBeenCalledTimes(1);
  });
});

describe('showing another file in the same container', () => {
  test('replaces the first', async () => {
    await showPptx(TEXT, container);
    await showPptx(TABLE, container);
    expect(container.querySelectorAll('.pptx-viewer')).toHaveLength(1);
    expect(hosts()).toHaveLength(1);
  });

  test('the last one asked for wins, whichever opens first', async () => {
    // The first file's bytes arrive only after the second is shown.
    let arrive;
    const slow = { arrayBuffer: () => new Promise((resolve) => { arrive = () => resolve(TEXT.slice().buffer); }) };
    const first = showPptx(slow, container);
    await showPptx(TABLE, container);
    arrive();
    const late = await first;
    expect(hosts()).toHaveLength(1);
    late.goToSlide(1); // closed: does nothing
    late.close();
    expect(scrolledTo).toEqual([]);
    expect(hosts()).toHaveLength(1);
  });

  test('a file that cannot be opened leaves the shown deck as it was', async () => {
    await showPptx(TEXT, container);
    await expect(showPptx(new Uint8Array([1, 2, 3, 4]), container)).rejects.toMatchObject({ code: 'not-a-presentation' });
    expect(hosts()).toHaveLength(3);
  });
});

describe('goToSlide and close', () => {
  test('counts slides from 1, and ignores a number the deck does not have', async () => {
    const viewer = await showPptx(TEXT, container);
    for (const n of [2, 0, 4, undefined]) viewer.goToSlide(n);
    expect(scrolledTo).toEqual([hosts()[1]]);
  });

  test('close takes the slides away, and can be called twice', async () => {
    const viewer = await showPptx(TEXT, container);
    viewer.close();
    viewer.close();
    expect(container.childNodes).toHaveLength(0);
  });
});

describe('links', () => {
  const show = async (links, options) => {
    await showPptx(await deckWithLinks(links), container, { lazy: false, ...options });
    const shadow = hosts()[0].shadowRoot;
    return (text) => [...shadow.querySelectorAll('span')].find((span) => span.textContent === text);
  };
  const click = (el) => el.dispatchEvent(new MouseEvent('click', { bubbles: true }));
  const press = (el, key) => el.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true }));

  test('a web address opens in a new tab that cannot reach the page', async () => {
    const open = vi.spyOn(window, 'open').mockReturnValue(null);
    const link = await show([{ text: 'Our site', to: 'https://example.com/a' }]);
    click(link('Our site'));
    expect(open.mock.calls).toEqual([['https://example.com/a', '_blank', 'noopener,noreferrer']]);
  });

  test('onLink is called instead, when given', async () => {
    const open = vi.spyOn(window, 'open').mockReturnValue(null);
    const onLink = vi.fn();
    const link = await show([{ text: 'Write to us', to: 'mailto:hello@example.com' }], { onLink });
    click(link('Write to us'));
    expect(onLink.mock.calls).toEqual([['mailto:hello@example.com']]);
    expect(open).not.toHaveBeenCalled();
  });

  test('a link to a slide goes there and takes the focus along', async () => {
    const onLink = vi.fn();
    const link = await show([{ text: 'See the end', to: 3 }], { onLink });
    click(link('See the end'));
    expect(scrolledTo).toEqual([hosts()[2]]);
    expect(document.activeElement).toBe(hosts()[2]);
    expect(onLink).not.toHaveBeenCalled();
  });

  test('works from the keyboard, and is a link to a screen reader', async () => {
    const onLink = vi.fn();
    const link = await show([{ text: 'Our site', to: 'https://example.com/' }], { onLink });
    expect(link('Our site').getAttribute('role')).toBe('link');
    expect(link('Our site').tabIndex).toBe(0);
    expect(link('Our site').title).toBe('https://example.com/');
    press(link('Our site'), 'a');
    expect(onLink).not.toHaveBeenCalled();
    press(link('Our site'), 'Enter');
    expect(onLink).toHaveBeenCalledTimes(1);
  });

  test("a link's reflection is only for show", async () => {
    vi.stubGlobal('CSS', { supports: () => false }); // as in Firefox: the reflection is a copy
    await show([{ text: 'Our site', to: 'https://example.com/', reflected: true }, { text: 'Click me', to: 'javascript:alert(1)', reflected: true }]);
    vi.unstubAllGlobals();
    const spans = [...hosts()[0].shadowRoot.querySelectorAll('.sd-mirror span')].filter((span) => !span.children.length);
    expect(spans.map((span) => span.textContent)).toEqual(['Our site', 'Click me']);
    const [site, unsafe] = spans.map((span) => span.closest(`[${LINK_ATTR}]`));
    expect(site.hasAttribute('role')).toBe(false);
    expect(site.hasAttribute('tabindex')).toBe(false);
    expect(unsafe).toBeNull();
    expect(hosts()[0].shadowRoot.querySelectorAll('[role="link"]')).toHaveLength(1);
  });

  test.each([
    'javascript:alert(1)',
    ' JavaScript:alert(1)',
    'data:text/html,hi',
    'file:///C:/secret.txt',
    'report.docx',
  ])('%s is left as plain words', async (to) => {
    const open = vi.spyOn(window, 'open').mockReturnValue(null);
    const onLink = vi.fn();
    const link = await show([{ text: 'Click me', to }], { onLink });
    expect(link('Click me')).toBeTruthy();
    expect(link('Click me').hasAttribute(LINK_ATTR)).toBe(false);
    expect(link('Click me').hasAttribute('role')).toBe(false);
    click(link('Click me'));
    expect(onLink).not.toHaveBeenCalled();
    expect(open).not.toHaveBeenCalled();
  });
});
