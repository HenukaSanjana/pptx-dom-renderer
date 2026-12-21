import { describe, expect, test } from 'vitest';
import { listCounter, NUMBERING_STYLES, numberLabel } from '../src/slides/slideNumbering.js';

describe('numberLabel', () => {
  test('knows all 41 numbering styles the README promises', () => {
    expect(NUMBERING_STYLES).toHaveLength(41);
  });

  test.each([
    ['arabicPeriod', 3, '3.'],
    ['arabicParenBoth', 7, '(7)'],
    ['alphaLcPeriod', 1, 'a.'],
    ['alphaLcParenBoth', 28, '(bb)'], // after z, PowerPoint doubles the letter
    ['alphaUcParenR', 2, 'B)'],
    ['romanUcPeriod', 14, 'XIV.'],
    ['romanLcPeriod', 1999, 'mcmxcix.'],
    ['ea1ChsPlain', 21, '二十一'],
    ['circleNumDbPlain', 3, '③'],
  ])('%s, number %i → %s', (style, n, expected) => {
    expect(numberLabel(style, n)).toBe(expected);
  });

  test('an unknown style falls back to "1."', () => {
    expect(numberLabel('noSuchStyle', 3)).toBe('3.');
  });
});

describe('listCounter', () => {
  const numbered = { type: 'arabicPeriod', startAt: 1 };

  test('counts up, and a deeper level does not break the count above it', () => {
    const counter = listCounter();
    expect(counter.next(0, numbered)).toBe(1);
    expect(counter.next(0, numbered)).toBe(2);
    expect(counter.next(1, numbered)).toBe(1); // a sub-point
    expect(counter.next(0, numbered)).toBe(3); // back up: carries on from 2
  });

  test('a line with no number starts the count again', () => {
    const counter = listCounter();
    counter.next(0, numbered);
    counter.next(0, numbered);
    expect(counter.next(0, null)).toBeNull();
    expect(counter.next(0, numbered)).toBe(1);
  });

  test('respects a list that starts at another number', () => {
    const counter = listCounter();
    expect(counter.next(0, { type: 'arabicPeriod', startAt: 5 })).toBe(5);
  });
});
