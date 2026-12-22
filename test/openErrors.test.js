import JSZip from 'jszip';
import { describe, expect, test } from 'vitest';
import { openPptxDocument, PptxError } from '../src/index.js';
import { oldOfficeFile, sampleDeck } from './sampleDecks.js';

// A file that can't be opened says why: in words, and as a code.
const errorOf = (bytes) => openPptxDocument(bytes).then(() => null, (error) => error);
const codeOf = async (bytes) => (await errorOf(bytes))?.code;

const DECK = sampleDeck('table.pptx');
const changed = async (change) => {
  const zip = await JSZip.loadAsync(DECK);
  await change(zip);
  return zip.generateAsync({ type: 'uint8array' });
};
const PRES = 'ppt/presentation.xml';

describe('a file that cannot be opened', () => {
  test('gives an error with a code, and words to show', async () => {
    const error = await errorOf(oldOfficeFile(['PowerPoint Document']));
    expect(error).toBeInstanceOf(PptxError);
    expect(error).toBeInstanceOf(Error);
    expect(error.name).toBe('PptxError');
    expect(error.code).toBe('old-format');
    expect(error.message).toMatch(/old PowerPoint file \(\.ppt\)/);
  });

  test('locked with a password', async () => {
    expect(await codeOf(oldOfficeFile(['EncryptionInfo', 'EncryptedPackage']))).toBe('password-protected');
  });

  test('an old .ppt, with a password of its own or not', async () => {
    expect(await codeOf(oldOfficeFile(['Current User', 'PowerPoint Document']))).toBe('old-format');
    expect(await codeOf(oldOfficeFile(['EncryptedSummary', 'PowerPoint Document']))).toBe('old-format');
  });

  test('another kind of file', async () => {
    const word = new JSZip().file('word/document.xml', '<w:document/>');
    expect(await codeOf(await word.generateAsync({ type: 'uint8array' }))).toBe('not-a-presentation');
    expect(await codeOf(oldOfficeFile(['WordDocument']))).toBe('not-a-presentation');
    expect(await codeOf(new TextEncoder().encode('Just some text'))).toBe('not-a-presentation');
    // The same part names, in a file that doesn't start as an Office file does.
    const lookalike = oldOfficeFile(['EncryptedPackage', 'PowerPoint Document']);
    lookalike[0] = 0;
    expect(await codeOf(lookalike)).toBe('not-a-presentation');
    // Words in a file's text are not its parts.
    expect(await codeOf(new TextEncoder().encode('EncryptedPackage '.repeat(100)))).toBe('not-a-presentation');
  });

  test('a file cut short, or empty', async () => {
    const error = await errorOf(DECK.slice(0, DECK.length / 2));
    expect(error.code).toBe('damaged');
    expect(error.cause).toBeInstanceOf(Error); // what JSZip said, for a bug report
    expect(await codeOf(new Uint8Array(0))).toBe('damaged');
  });

  test('a deck whose list of slides, or every slide, is lost', async () => {
    expect(await codeOf(await changed((zip) => zip.file(PRES, '<p:presentation')))).toBe('damaged');
    expect(await codeOf(await changed((zip) => zip.remove('ppt/slides/slide1.xml')))).toBe('damaged');
  });

  test('a deck with no slides', async () => {
    const empty = await changed(async (zip) => {
      const text = await zip.file(PRES).async('string');
      zip.file(PRES, text.replace(/<p:sldId .*?\/>/g, ''));
    });
    expect(await codeOf(empty)).toBe('no-slides');
  });

  test('something that is not a file at all is a mistake in the code, not a PptxError', async () => {
    const error = await errorOf('deck.pptx');
    expect(error).toBeInstanceOf(TypeError);
    expect(error).not.toBeInstanceOf(PptxError);
  });
});
