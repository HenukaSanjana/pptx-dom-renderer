// A run split by script: each piece Latin, East Asian or complex script, as
// PowerPoint picks a face — spaces, digits and joiners staying with the word
// they sit in.

import { describe, expect, test } from 'vitest';
import { splitScripts } from '../src/slides/slideScripts.js';

const ZWJ = String.fromCharCode(0x200d);

describe('splitScripts', () => {
  test('keeps a Latin run whole', () => {
    expect(splitScripts('Hello, world 2026!')).toEqual([{ text: 'Hello, world 2026!', kind: 'latin', script: null }]);
    expect(splitScripts('  42 ')).toEqual([{ text: '  42 ', kind: 'latin', script: null }]);
  });

  test('splits where the script changes, spaces and joiners staying with their word', () => {
    const sinhala = `ශ්${ZWJ}රී ලංකාව`;
    expect(splitScripts(`Sri Lanka ${sinhala} and தமிழ்`)).toEqual([
      { text: 'Sri Lanka ', kind: 'latin', script: null },
      { text: `${sinhala} `, kind: 'cs', script: 'Sinh' },
      { text: 'and ', kind: 'latin', script: null },
      { text: 'தமிழ்', kind: 'cs', script: 'Taml' },
    ]);
    expect(splitScripts('(مرحبا)')).toEqual([{ text: '(مرحبا)', kind: 'cs', script: 'Arab' }]);
  });

  test('tells Japanese, Korean and Chinese apart by kana, Hangul or the language', () => {
    expect(splitScripts('ゾルゲと尾崎')).toEqual([{ text: 'ゾルゲと尾崎', kind: 'ea', script: 'Jpan' }]);
    expect(splitScripts('한국어')).toEqual([{ text: '한국어', kind: 'ea', script: 'Hang' }]);
    expect(splitScripts('中文', ['zh-TW'])[0].script).toBe('Hant');
    expect(splitScripts('中文', ['en-US', 'ja-JP'])[0].script).toBe('Jpan');
    expect(splitScripts('中文')[0].script).toBe('Hans');
  });
});
