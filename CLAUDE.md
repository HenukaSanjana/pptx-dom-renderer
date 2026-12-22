# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

A browser library, published to npm, that draws `.pptx` slides as HTML and SVG. Plain ES modules with one runtime dependency (`jszip`). There is no build step or linter: `src/` is published as it is.

## Commands

```sh
npm test                                          # unit tests (Vitest, jsdom)
npx vitest run test/chartLayout.test.js           # one file
npx vitest run test/chartLayout.test.js -t "stand upright"   # one test, by name
npm run test:types                                # type-checks test/types/usage.ts against src/index.d.ts
npm run test:visual                               # Playwright: screenshots, viewer and demo, in Chromium
npx playwright test slides -g showcase            # one sample deck's screenshots
npx playwright test slides -g showcase --update-snapshots    # re-save them after an intended change
npm run demo                                      # demo page on port 5180
npm run demo:build                                # demo to demo/dist
```

- `npx playwright install chromium` is needed once before the browser tests.
- Saved screenshots are Windows only (`*-chromium-win32.png`), because text looks different elsewhere. CI runs the browser tests on Windows for the same reason.
- On `main`, CI publishes the demo to GitHub Pages once every test passes, so a push there goes live.

## Architecture

A file goes through four stages, wired together in `src/presentation.js` (`openPptxDocument`). `src/index.js` exports each stage too.

1. **`slides/slidePackage.js`** opens the zip and caches its parts as parsed XML and relationships.
2. **`slides/slideLayers.js`** finds a slide's layout, master, theme and colour map.
3. **`slides/slideModel.js`** resolves all of that into a plain data model: `{ background, items, media }`. The item kinds are listed at the top of the file. Placeholder inheritance, theme colours and style references are settled here, by its helpers `slideText`, `slideFill`, `slideEffects`, `slideTables`, `slideColour` and `slideGeometry`.
4. **`slides/slideDraw.js`** turns the model into DOM. It never reads the file's XML. Whatever it needs from outside comes through `opts` (`mediaUrl`, `chartNode`, `inkStrokes`, `fontStack`, `mathNode`, `measure`, …), which `presentation.js` supplies.

Every model is read when the deck opens. Pictures, media and charts are read only when their slide is first drawn, and the drawn page is then kept.

`src/viewer.js` (`showPptx`) sits on top: one shadow root per slide, scaling, lazy drawing, links and media fallbacks.

Other parts:

- **Charts:** `src/officeChartSvg.js` is separate from the slide model, and `chartSvg` is public: apps call it with charts from Word and Excel files too, so its options stay optional and its markup stays escaped. It takes a parsed chart part and a size, and returns an SVG string, or `null` for a kind it can't draw. Its `kid` / `kids` helpers look in the chart namespace unless given another, so pass `A` for DrawingML elements such as `bodyPr`. Elsewhere, use the helpers in `slides/slideXml.js`.
- **Preset shapes and WordArt bends:** definitions in `src/data/officePresetGeometry.js`, evaluated by `src/presetEval.js`. The data file is generated: never edit it by hand.

### Rules that span files

- **Units:** the model and the drawing are in points, drawn at 1 px per point. The host scales the page.
- **Untrusted input:** the file is someone else's. Build elements with `createElement` and `textContent`, never `innerHTML`. A link is only ever a `data-doc-href` attribute (`LINK_ATTR`), never an `href`. Nothing is fetched from the network. `cleanSlideMarkup` in `pageParts.js` is a second guard over every drawn slide, not the first.
- **Failures:** only opening a file may throw, and then a `PptxError` with a `code`. A slide, chart or picture that can't be read or drawn becomes the grey `.doc-missing` box instead.
- **Types:** `src/index.d.ts` is written by hand. `test/types.test.js` fails when exports, fields or error codes differ from it, so change both together.

## Matching PowerPoint

What PowerPoint draws is the specification. Many numbers in the code were measured from its output (the layout constants at the top of `officeChartSvg.js`, pattern dots, shadow blur), so don't tune them by eye. The expected positions in `test/chartLayout.test.js` are PowerPoint's own, not this renderer's: if one fails, suspect the code before the test.

Before re-saving a screenshot, compare the new picture with the same slide in PowerPoint.

`test/fixtures/` holds the sample decks. The visual tests list each one with its slide count in `test/visual/slides.spec.js`. `test/sampleDecks.js` adds links, video or an EMF picture to a deck for tests that need them.

Browsers differ in one place so far: Firefox has no `-webkit-box-reflect`, so `slideDraw.js` draws a reflection as a flipped copy (`.sd-mirror`). jsdom takes the same path unless a test stubs `CSS.supports`.
