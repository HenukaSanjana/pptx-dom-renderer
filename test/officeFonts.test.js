import { describe, expect, test } from 'vitest';
import { fontNames, withFontFallback } from '../src/officeFonts.js';

describe('fontNames', () => {
  test("splits a CSS font list, and LibreOffice's 'A;B' names", () => {
    expect(fontNames("'A B', C;D, \"E\"")).toEqual(['A B', 'C', 'D', 'E']);
  });
});

describe('withFontFallback', () => {
  test('adds the look-alike Windows font and a generic family', () => {
    expect(withFontFallback('Liberation Sans')).toBe('"Liberation Sans", "Arial", sans-serif');
    expect(withFontFallback('Courier')).toBe('"Courier", "Courier New", monospace');
  });

  test('guesses serif for a serif font with no look-alike', () => {
    expect(withFontFallback('Garamond')).toBe('"Garamond", serif');
  });

  test('keeps a generic family already given, and does not repeat names', () => {
    expect(withFontFallback("'Georgia', serif")).toBe('"Georgia", serif');
    expect(withFontFallback('Carlito, Calibri')).toBe('"Carlito", "Calibri", sans-serif');
  });

  test('leaves a CSS variable alone', () => {
    expect(withFontFallback('var(--body-font)')).toBe('var(--body-font)');
  });
});
