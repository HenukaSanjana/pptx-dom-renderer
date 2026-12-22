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
    ['circleNumDbPlain', 25, '25'], // past the circled numbers there are
    ['circleNumWdBlackPlain', 12, '⓬'],
    ['arabicDbPeriod', 7, '７．'],
    ['ea1JpnKorPeriod', 10, '十．'],
    ['thaiNumPeriod', 5, '๕.'],
    ['hindiNumParenR', 2, '२)'],
    ['hebrew2Minus', 2, 'ב-'],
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

describe('counting as PowerPoint does', () => {
  const num = { type: 'arabicPeriod', startAt: 1 };
  const alpha = { type: 'alphaLcPeriod', startAt: 1 };

  test('on past deeper levels, and again from 1 after a line with no number', () => {
    const c = listCounter();
    const seen = [
      c.next(0, num), c.next(0, num),
      c.next(1, alpha), c.next(1, alpha),
      c.next(1, null),
      c.next(1, alpha), c.next(1, alpha),
      c.next(0, num), c.next(0, num),
    ];
    expect(seen).toEqual([1, 2, 1, 2, null, 1, 2, 3, 4]);
  });

  test('again for a new start number, and a shallower line ends the deeper count', () => {
    const c = listCounter();
    const from5 = { type: 'arabicPeriod', startAt: 5 };
    expect([c.next(0, num), c.next(0, from5), c.next(0, from5)]).toEqual([1, 5, 6]);
    expect([c.next(1, alpha), c.next(0, num), c.next(1, alpha)]).toEqual([1, 1, 1]);
  });
});
