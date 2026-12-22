import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, test } from 'vitest';
import * as library from '../src/index.js';
import { deckWithLinks, sampleDeck } from './sampleDecks.js';

// src/index.d.ts is written by hand. These tests fail when the code gains,
// loses or renames something and the types are not told. (That the types work
// for an app is checked by `npm run test:types`.)
const TYPES = readFileSync('src/index.d.ts', 'utf8');

const { PptxError, loadSlideLayers, openPptxDocument, openSlidePackage, readSlideModel, showPptx } = library;

// The fields an interface lists, its parent's too: `{ all, optional }`.
function fieldsOf(name) {
  const [, parent, body] = new RegExp(`^export interface ${name}(?: extends (\\w+))? \\{\\n([\\s\\S]*?)^\\}$`, 'm').exec(TYPES);
  const own = [...body.matchAll(/^ {2}(?:readonly )?(\w+)(\??)[:(]/gm)];
  const above = parent ? fieldsOf(parent) : { all: [], optional: [] };
  return {
    all: [...above.all, ...own.map((m) => m[1])].sort(),
    optional: [...above.optional, ...own.filter((m) => m[2]).map((m) => m[1])],
  };
}

function expectToMatch(value, name) {
  const { all, optional } = fieldsOf(name);
  const has = Object.keys(value);
  expect(has.filter((key) => !all.includes(key)), `${name}: not in the types`).toEqual([]);
  expect(all.filter((key) => !has.includes(key) && !optional.includes(key)), `${name}: only in the types`).toEqual([]);
}

URL.createObjectURL = () => 'blob:test';
URL.revokeObjectURL = () => {};

test('the types list exactly what the library exports', () => {
  const typed = [...TYPES.matchAll(/^export (?:function|const|class) (\w+)/gm)].map((m) => m[1]);
  expect(typed.sort()).toEqual(Object.keys(library).sort());
});

test('every error code in the types has words of its own', () => {
  const codes = [...(/export type PptxErrorCode = (.*);/.exec(TYPES)[1]).matchAll(/'([\w-]+)'/g)].map((m) => m[1]);
  const words = codes.map((code) => new PptxError(code).message);
  expect(new Set(words).size).toBe(codes.length);
  expect(words).not.toContain('');
  // …and the code throws no other.
  const thrown = ['src/pptxError.js', 'src/slides/slidePackage.js'].map((path) => readFileSync(path, 'utf8')).join('');
  const table = [...thrown.matchAll(/^ {2}'?([\w-]+)'?: '/gm)].map((m) => m[1]);
  expect(table.sort()).toEqual(codes.sort());
});

test('a deck, a slide and a viewer have the fields the types say', async () => {
  const deck = await openPptxDocument(sampleDeck('table.pptx'));
  expectToMatch(deck, 'PptxDeck');
  expectToMatch(deck.slides[0], 'PptxSlide');
  expectToMatch(await showPptx(sampleDeck('table.pptx'), document.createElement('div')), 'PptxViewer');
});

describe('the stages underneath', () => {
  const models = [];
  let pkg;
  let layers;
  beforeAll(async () => {
    for (const bytes of [sampleDeck('shapes-and-colours.pptx'), sampleDeck('table.pptx'), await deckWithLinks([], { video: true, emf: true })]) {
      pkg = await openSlidePackage(bytes.slice().buffer);
      layers = await loadSlideLayers(pkg, pkg.slidePaths[0]);
      models.push(readSlideModel(layers));
    }
  });

  test('a package, its layers and a model', () => {
    const { layerCache, ...open } = pkg; // the layers' own notes, not for hosts
    expectToMatch(open, 'SlidePackage');
    expectToMatch(layers, 'SlideLayers');
    expectToMatch(layers.slide, 'SlidePart');
    expectToMatch(models[0], 'SlideModel');
  });

  test('the items on a slide', () => {
    const items = models.flatMap((model) => model.items);
    const NAMES = { shape: 'ShapeItem', picture: 'PictureItem', table: 'TableItem' };
    expect(new Set(items.map((item) => item.kind))).toEqual(new Set(Object.keys(NAMES)));
    for (const item of items) expectToMatch(item, NAMES[item.kind]);
  });
});
