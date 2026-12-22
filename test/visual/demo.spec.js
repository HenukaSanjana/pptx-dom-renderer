import { expect, test } from '@playwright/test';
import { sampleDeck } from '../sampleDecks.js';

// The demo page (demo/), as a visitor uses it.

const FILE = 'test/fixtures/text-and-bullets.pptx';
const slides = (page) => page.locator('.pptx-slide');
const message = (page) => page.locator('#message');

test.beforeEach(async ({ page }) => {
  await page.goto('/demo/index.html');
  await expect(message(page)).toHaveText('Showcase: 7 slides');
});

test('starts with a sample, and shows the others', async ({ page }) => {
  await expect(slides(page).first().getByText('Slides, drawn in your browser')).toBeVisible();
  await page.getByLabel('sample').selectOption('Table');
  await expect(message(page)).toHaveText('Table: 1 slide');
  await expect(slides(page).getByText('Banana')).toBeVisible();
});

test("opens a visitor's file, with its notes, and goes to a slide", async ({ page }) => {
  await page.getByLabel('Open').setInputFiles(FILE);
  await expect(message(page)).toHaveText('text-and-bullets.pptx: 3 slides');
  await page.getByLabel('Speaker notes').check();
  await expect(page.getByText('These are speaker notes')).toBeVisible();
  await page.getByLabel('Go to slide').fill('3');
  await page.getByLabel('Go to slide').press('Enter');
  await expect(slides(page).nth(2)).toBeInViewport();
});

test('opens a dropped file', async ({ page }) => {
  const dropped = await page.evaluateHandle((bytes) => {
    const data = new DataTransfer();
    data.items.add(new File([new Uint8Array(bytes)], 'dropped.pptx'));
    return data;
  }, [...sampleDeck('text-and-bullets.pptx')]);
  await page.dispatchEvent('#slides', 'dragover', { dataTransfer: dropped });
  await expect(page.locator('body')).toHaveClass('is-dropping');
  await page.dispatchEvent('#slides', 'drop', { dataTransfer: dropped });
  await expect(message(page)).toHaveText('dropped.pptx: 3 slides');
  await expect(page.locator('body')).not.toHaveClass('is-dropping');
});

test('says why a file cannot be opened, and keeps the slides that are there', async ({ page }) => {
  await page.getByLabel('Open').setInputFiles('package.json');
  await expect(message(page)).toHaveText('Could not open package.json. This is not a PowerPoint file.');
  await expect(slides(page)).toHaveCount(7);
});
