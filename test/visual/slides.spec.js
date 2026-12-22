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
