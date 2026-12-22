import { expect, test } from '@playwright/test';
import { deckWithLinks, sampleDeck } from '../sampleDecks.js';

// The parts of showPptx (src/viewer.js) that need a real browser: sizes,
// drawing on scroll, and media the browser can't play. The rest is in
// test/viewer.test.js. The sample deck has three 16:9 slides, notes on the first.

const TEXT = [...sampleDeck('text-and-bullets.pptx')];

let errors;
test.beforeEach(async ({ page }) => {
  // Any script error on the page fails the test.
  errors = [];
  page.on('pageerror', (error) => errors.push(error.message));
  // Slides are 270 high: only the first is within a screen of the view.
  await page.setViewportSize({ width: 800, height: 120 });
  await page.goto('/test/visual/viewer.html');
  await page.waitForFunction(() => typeof window.showDeck === 'function');
});
test.afterEach(() => expect(errors).toEqual([]));

const show = (page, bytes, options) => page.evaluate(([b, o]) => window.showDeck(b, o), [bytes, options]);
const addStyle = (page, content) => page.addStyleTag({ content });
const slide = (page, n) => page.locator('.pptx-slide').nth(n - 1);
const drawn = (page) => page.evaluate(() => [...document.querySelectorAll('.pptx-slide')]
  .map((host) => Boolean(host.shadowRoot.querySelector('.sd-slide'))));
// Which slides are drawn once everything that is going to be has been.
const settled = async (page) => {
  await expect.poll(() => drawn(page)).toContain(true);
  await page.waitForTimeout(300);
  return drawn(page);
};
// A slide's frame and the page drawn in it, as they are on the screen, once it is drawn.
const boxes = async (page, n) => {
  await slide(page, n).locator('.slide-root').waitFor({ state: 'attached' });
  return slide(page, n).evaluate((host) => {
    const size = (el) => {
      const { width, height } = el.getBoundingClientRect();
      return { width: Math.round(width), height: Math.round(height) };
    };
    return { frame: size(host.shadowRoot.querySelector('.viewer-frame')), page: size(host.shadowRoot.querySelector('.slide-root')) };
  });
};

test('slides fill the container and follow its width', async ({ page }) => {
  await show(page, TEXT, { lazy: false });
  const at480 = { width: 480, height: 270 };
  await expect.poll(() => boxes(page, 1)).toEqual({ frame: at480, page: at480 });
  await addStyle(page, '#viewer { width: 240px !important; }');
  const at240 = { width: 240, height: 135 };
  await expect.poll(() => boxes(page, 1)).toEqual({ frame: at240, page: at240 });
});

test('draws a slide only as it comes near the view, without moving the page', async ({ page }) => {
  await show(page, TEXT);
  const height = () => page.evaluate(() => document.documentElement.scrollHeight);
  const before = await height();
  expect(await settled(page)).toEqual([true, true, false]); // the first, and the next one ahead
  await page.evaluate(() => window.viewer.goToSlide(3));
  await expect.poll(() => drawn(page)).toEqual([true, true, true]);
  await expect(slide(page, 3)).toBeInViewport();
  expect(await height()).toBe(before);
});

test('draws ahead inside a scrolling box too', async ({ page }) => {
  await addStyle(page, '#viewer { height: 120px; overflow: auto; }');
  await show(page, TEXT);
  expect(await settled(page)).toEqual([true, true, false]);
  await page.evaluate(() => window.viewer.goToSlide(3));
  await expect.poll(() => drawn(page)).toEqual([true, true, true]);
});

test('speaker notes show in full, even in a wider font of the page', async ({ page }) => {
  // The deck guesses the notes' height in its own font; in this one they take more lines.
  await addStyle(page, '#viewer { --doc-ui-font: monospace; }');
  const bytes = [...await deckWithLinks([], { notes: 'Say this slowly. '.repeat(30) })];
  await show(page, bytes, { notes: true, lazy: false });
  const { frame, page: sheet } = await boxes(page, 1);
  expect(frame.height).toBeGreaterThan(270);
  expect(sheet).toEqual(frame);
  expect((await boxes(page, 2)).frame.height).toBe(270); // this slide has no notes
});

test("the page's own styles win over the viewer's", async ({ page }) => {
  await addStyle(page, `
    * { box-sizing: border-box; }
    .pptx-viewer { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .pptx-slide { margin: 0; padding: 5px; }`);
  await show(page, TEXT, { lazy: false });
  const size = { width: 225, height: 127 }; // (480 - 10) / 2 - 2 × 5
  for (const n of [1, 2, 3]) await expect.poll(() => boxes(page, n)).toEqual({ frame: size, page: size });
  const [first, second] = [await slide(page, 1).boundingBox(), await slide(page, 2).boundingBox()];
  expect(second.y).toBe(first.y);
});

test('slides shrink to fit an app layout of grid and flex columns', async ({ page }) => {
  await addStyle(page, `
    body { display: grid; grid-template-columns: 500px 1fr; }
    #viewer { width: auto; }`);
  await show(page, TEXT);
  const size = { width: 500, height: 281 };
  await expect.poll(() => boxes(page, 1)).toEqual({ frame: size, page: size });
  await addStyle(page, 'body { display: flex; width: 400px; } #viewer { flex: 1; }');
  const narrower = { width: 400, height: 225 };
  await expect.poll(() => boxes(page, 1)).toEqual({ frame: narrower, page: narrower });
});

test('a slide keeps its own size where nothing gives it a width', async ({ page }) => {
  await addStyle(page, '#viewer { width: max-content; }');
  await show(page, TEXT);
  const size = { width: 960, height: 540 };
  await expect.poll(() => boxes(page, 1)).toEqual({ frame: size, page: size });
});

test('a video the browser cannot play becomes the grey box, with its alt text', async ({ page }) => {
  const bytes = [...await deckWithLinks([], { video: true })];
  await show(page, bytes, { lazy: false });
  await expect(slide(page, 1).locator('video')).toHaveCount(0);
  const box = slide(page, 1).getByRole('img', { name: 'Product demo' });
  await expect(box).toHaveClass('doc-missing');
  const { width, height } = await box.boundingBox();
  expect([Math.round(width), Math.round(height)]).toEqual([118, 79]); // 3000000 × 2000000 EMU, at half size
});

test('a link followed from the keyboard goes to its slide', async ({ page }) => {
  const bytes = [...await deckWithLinks([{ text: 'See the end', to: 3 }])];
  await show(page, bytes);
  await expect(page.getByRole('link', { name: 'See the end' })).toBeVisible();
  await page.keyboard.press('Tab');
  await page.keyboard.press('Enter');
  await expect(slide(page, 3)).toBeInViewport();
  await expect(slide(page, 3)).toBeFocused();
});
