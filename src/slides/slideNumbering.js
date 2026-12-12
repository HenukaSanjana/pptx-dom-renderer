/**
 * PowerPoint's numbered lists: the 41
 * numbering styles a file can name (`a:buAutoNum type`), and how a text box
 * counts — a deeper level never breaks the count above it, a line at the same
 * level without a number starts it again, and an empty line is skipped.
 */

const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];

function roman(n) {
  if (n < 1 || n > 3999) return String(n);
  let out = '';
  let left = n;
  for (const [value, letters] of ROMAN) {
    while (left >= value) {
      out += letters;
      left -= value;
    }
  }
  return out;
}

// a … z, then aa … zz, then aaa … — PowerPoint repeats the letter.
const latinLetters = (n) => {
  if (n < 1) return String(n);
  const letter = String.fromCharCode(97 + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
};

// A numbering from a fixed list of letters, repeated past its end.
const fromList = (list) => (n) => {
  if (n < 1) return String(n);
  return list[(n - 1) % list.length].repeat(Math.floor((n - 1) / list.length) + 1);
};

// 0-9 in another script.
const digits = (zero) => (n) => String(n).replace(/\d/g, (d) => String.fromCodePoint(zero + Number(d)));

const CJK_DIGITS = ['', '一', '二', '三', '四', '五', '六', '七', '八', '九'];

// Chinese / Japanese / Korean numerals, 1 … 9999 (十一, 二十, 一百 …).
function cjk(n) {
  if (n < 1 || n > 9999) return String(n);
  const units = [[1000, '千'], [100, '百'], [10, '十']];
  let out = '';
  let left = n;
  for (const [value, mark] of units) {
    const d = Math.floor(left / value);
    if (d) out += (d === 1 && value === 10 && !out ? '' : CJK_DIGITS[d]) + mark;
    left %= value;
  }
  return out + CJK_DIGITS[left];
}

// ①…⑳ for 1–20; past that, the plain number.
const circled = (first, firstEleven = null) => (n) => {
  if (n >= 1 && n <= 10) return String.fromCodePoint(first + n - 1);
  if (n >= 11 && n <= 20 && firstEleven) return String.fromCodePoint(firstEleven + n - 11);
  return String(n);
};

const THAI_LETTERS = 'กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ'.split('');
const HINDI_VOWELS = ['अ', 'आ', 'इ', 'ई', 'उ', 'ऊ', 'ऋ', 'ए', 'ऐ', 'ओ', 'औ', 'अं', 'अः'];
const HINDI_CONSONANTS = 'कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह'.split('');
const HEBREW_LETTERS = 'אבגדהוזחטיכלמנסעפצקרשת'.split('');
const ARABIC_ALPHA = 'أبتثجحخدذرزسشصضطظعغفقكلمنهوي'.split('');
const ARABIC_ABJAD = 'أبجدهوزحطيكلمنسعفصقرشتثخذضظغ'.split('');

const STYLES = {
  // [how the number is written, what goes before, what goes after]
  arabicPlain: [String, '', ''],
  arabicPeriod: [String, '', '.'],
  arabicParenR: [String, '', ')'],
  arabicParenBoth: [String, '(', ')'],
  alphaLcPeriod: [latinLetters, '', '.'],
  alphaUcPeriod: [(n) => latinLetters(n).toUpperCase(), '', '.'],
  alphaLcParenR: [latinLetters, '', ')'],
  alphaUcParenR: [(n) => latinLetters(n).toUpperCase(), '', ')'],
  alphaLcParenBoth: [latinLetters, '(', ')'],
  alphaUcParenBoth: [(n) => latinLetters(n).toUpperCase(), '(', ')'],
  romanLcPeriod: [roman, '', '.'],
  romanUcPeriod: [(n) => roman(n).toUpperCase(), '', '.'],
  romanLcParenR: [roman, '', ')'],
  romanUcParenR: [(n) => roman(n).toUpperCase(), '', ')'],
  romanLcParenBoth: [roman, '(', ')'],
  romanUcParenBoth: [(n) => roman(n).toUpperCase(), '(', ')'],
  circleNumDbPlain: [circled(0x2460, 0x246a), '', ''],
  circleNumWdWhitePlain: [circled(0x2460, 0x246a), '', ''],
  circleNumWdBlackPlain: [circled(0x2776, 0x24eb), '', ''],
  arabicDbPlain: [digits(0xff10), '', ''],
  arabicDbPeriod: [digits(0xff10), '', '．'],
  ea1ChsPlain: [cjk, '', ''],
  ea1ChsPeriod: [cjk, '', '．'],
  ea1ChtPlain: [cjk, '', ''],
  ea1ChtPeriod: [cjk, '', '．'],
  ea1JpnChsDbPeriod: [cjk, '', '．'],
  ea1JpnKorPlain: [cjk, '', ''],
  ea1JpnKorPeriod: [cjk, '', '．'],
  arabic1Minus: [fromList(ARABIC_ALPHA), '', '-'],
  arabic2Minus: [fromList(ARABIC_ABJAD), '', '-'],
  hebrew2Minus: [fromList(HEBREW_LETTERS), '', '-'],
  thaiAlphaPeriod: [fromList(THAI_LETTERS), '', '.'],
  thaiAlphaParenR: [fromList(THAI_LETTERS), '', ')'],
  thaiAlphaParenBoth: [fromList(THAI_LETTERS), '(', ')'],
  thaiNumPeriod: [digits(0x0e50), '', '.'],
  thaiNumParenR: [digits(0x0e50), '', ')'],
  thaiNumParenBoth: [digits(0x0e50), '(', ')'],
  hindiAlphaPeriod: [fromList(HINDI_VOWELS), '', '.'],
  hindiAlpha1Period: [fromList(HINDI_CONSONANTS), '', '.'],
  hindiNumPeriod: [digits(0x0966), '', '.'],
  hindiNumParenR: [digits(0x0966), '', ')'],
};

/** Every numbering style a file can name. */
export const NUMBERING_STYLES = Object.keys(STYLES);

/** The number `n` written in a numbering style (an unknown one: "1."). */
export function numberLabel(type, n) {
  const [write, before, after] = STYLES[type] || STYLES.arabicPeriod;
  return `${before}${write(n)}${after}`;
}

/**
 * A text box's counter. `next(level, auto)` for each line with words, in
 * order — `auto` the line's `{ type, startAt }`, or null for a line with no
 * number — gives the line's number (or null).
 */
export function listCounter() {
  const counts = new Map(); // level → { type, startAt, n }
  return {
    next(level, auto) {
      for (const deeper of [...counts.keys()]) if (deeper > level) counts.delete(deeper);
      if (!auto) {
        counts.delete(level);
        return null;
      }
      const last = counts.get(level);
      const n = last && last.type === auto.type && last.startAt === auto.startAt ? last.n + 1 : auto.startAt;
      counts.set(level, { type: auto.type, startAt: auto.startAt, n });
      return n;
    },
  };
}
