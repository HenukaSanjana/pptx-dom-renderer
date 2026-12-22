import { expect, test } from '@playwright/test';

// Each sample deck in test/fixtures/, and how many slides it has.
const DECKS = {
  'showcase.pptx': 7,
  'text-and-bullets.pptx': 3,
  'shapes-and-colours.pptx': 1,
  'table.pptx': 1,
};

for (const [file, slideCount] of Object.entries(DECKS)) {
  test(`${file} looks the same as its saved screenshots`, async ({ page }) => {
    // Any script error on the page fails the test.
    const errors = [];
    page.on('pageerror', (error) => errors.push(error.message));

    await page.goto('/test/visual/index.html');
    await page.waitForFunction(() => typeof window.renderDeck === 'function');
    const count = await page.evaluate((name) => window.renderDeck(name), file);
    expect(count).toBe(slideCount);

    // Compare each slide with its saved picture in slides.spec.js-snapshots/.
    const deck = file.replace(/\.pptx$/, '');
    for (let n = 1; n <= count; n += 1) {
      await expect(page.locator(`#slide-${n}`)).toHaveScreenshot(`${deck}-slide-${n}.png`);
    }
    expect(errors).toEqual([]);
  });
}

// Firefox has no CSS reflections: there the shape is copied and turned over.
// Drawn that way here, the slide must match the very same picture.
test('a reflection looks the same drawn without the CSS for it', async ({ page }) => {
  await page.addInitScript(() => {
    const supports = CSS.supports.bind(CSS);
    CSS.supports = (...args) => args[0] !== '-webkit-box-reflect' && supports(...args);
  });
  await page.goto('/test/visual/index.html');
  await page.waitForFunction(() => typeof window.renderDeck === 'function');
  await page.evaluate(() => window.renderDeck('showcase.pptx'));
  const slide = page.locator('#slide-5');
  expect(await slide.evaluate((host) => host.shadowRoot.querySelectorAll('.sd-mirror').length)).toBe(1);
  await expect(slide).toHaveScreenshot('showcase-slide-5.png');
});
