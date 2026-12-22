# pptx-dom-renderer

Draws PowerPoint (`.pptx`) slides in the browser as real HTML and SVG, read
straight from the file: no server, no conversion to pictures. Words stay text
you can select, shapes stay sharp at any zoom, and nothing in the file can run
as code.

**[Try it live](https://henukasanjana.github.io/pptx-dom-renderer/)** with a file
of your own: it never leaves your browser.

## What it draws

- **The slide's layers:** theme colours and fonts, the master's and layout's
  backgrounds and graphics, colour-map overrides, placeholders that inherit
  their place and look.
- **Shapes:** all 187 Office preset shapes with their adjust handles, custom
  outlines, rotation and flips; solid, gradient, picture and all 54 pattern
  fills; lines with dashes, compound lines and arrowheads; shadows, glow, soft
  edges and reflections.
- **Text:** theme fonts, bullets and all 41 numbering styles, tab stops, line
  and letter spacing, columns, vertical and right-to-left text, East Asian and
  complex scripts (each with its own font), and PowerPoint's saved
  shrink-to-fit.
- **Fonts saved inside the file**, including the compressed (MicroType
  Express) fonts Google Slides saves.
- **Pictures** (cropped, recoloured, clipped to their shape, SVG too),
  **tables** with their table styles, **groups**, **connectors**, **pen ink**.
- **Alt text** for screen readers: a picture's, video's or chart's
  description from PowerPoint. Pictures marked decorative, or with no
  description, are skipped.
- **Charts**, drawn from their own numbers: column, bar, line, area, pie,
  doughnut, scatter, bubble, radar and stock charts.
- **SmartArt** (from the drawing PowerPoint saves beside it), **WordArt**
  with all 40 text bends, **equations** (with KaTeX), **video** and **sound**.
- **Speaker notes** and **hidden slides**.

Not drawn: animations and transitions. 3-D bevels and turns are drawn flat.
The newest chart kinds (waterfall, treemap, sunburst, …) and video or sound
that only links to a file elsewhere show a grey "can't be shown" box. Old
Windows pictures (EMF / WMF) need a drawer you supply (see
[Options](#options)).

## Install

```sh
npm install pptx-dom-renderer
```

An early first version. It runs in the browser (DOM, canvas, `FontFace`), in a
page built with a bundler such as Vite. Tests can run it under a DOM such as
jsdom.

## Quick start

```html
<input type="file" accept=".pptx">
<div id="slides"></div>
```

```js
import { showPptx } from 'pptx-dom-renderer';

const input = document.querySelector('input[type=file]');
input.addEventListener('change', async () => {
  try {
    await showPptx(input.files[0], document.querySelector('#slides'));
  } catch (error) {
    console.error('This file could not be opened:', error);
  }
});
```

That gives a column of slides that fills the element's width and follows it
when it changes. Slides are drawn as they come near the view, links work (with
the keyboard too), and choosing another file replaces the first.

## The viewer

```js
const viewer = await showPptx(file, container, { notes: true });
viewer.goToSlide(3);
viewer.close();
```

`file` is a `File`, a `Blob`, an `ArrayBuffer` or a typed array. The options,
besides [`openPptxDocument`'s own](#options):

| Option | What it does |
| --- | --- |
| `notes` | `true` shows the speaker notes under each slide. |
| `lazy` | `false` draws every slide before the promise resolves, so the browser's find-in-page reaches them all. Slower for a long deck. |
| `onLink` | `(address) => {…}`, called when a web or mail address is clicked, in place of opening it in a new tab. |

What you get back:

| Field | What it is |
| --- | --- |
| `goToSlide(n)` | Scrolls to a slide, counted from 1. A number the deck doesn't have does nothing. |
| `close()` | Takes the slides off the page and frees the deck. Call it when your page or component goes away. |
| `deck` | [The deck](#the-deck) itself, for its slides' titles and notes. |

If you ask for a second file while the first is still opening, the second one
wins: the first is never shown, and its viewer comes back already closed.

Style it from your own page's CSS. Each slide is a `.pptx-slide` inside one
`.pptx-viewer`:

```css
.pptx-slide { margin: 0 0 24px; box-shadow: 0 1px 4px rgb(0 0 0 / 0.3); }

/* or two to a row */
.pptx-viewer { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
.pptx-slide { margin: 0; }
```

## TypeScript

The types come with the package: nothing more to install.
They give your editor the options, the deck's fields and the error codes, in
JavaScript too.

```ts
import { showPptx, type PptxErrorCode, type PptxViewer } from 'pptx-dom-renderer';
```

## When a file can't be opened

`showPptx` and `openPptxDocument` throw a `PptxError`. Its `message` is plain
English you can show as it is; its `code` is for your own words, or another
language:

```js
import { PptxError, showPptx } from 'pptx-dom-renderer';

try {
  await showPptx(file, container);
} catch (error) {
  if (!(error instanceof PptxError)) throw error;
  if (error.code === 'password-protected') askForAnUnlockedCopy(); // yours to write
  else showMessage(error.message);
}
```

| `code` | The file |
| --- | --- |
| `password-protected` | Is locked, with a password or with restricted access. (Which kind of Office file is inside can't be seen.) |
| `old-format` | Is an old `.ppt`, from before PowerPoint 2007. |
| `not-a-presentation` | Is something else: a Word file, a picture, any other zip. |
| `damaged` | Is empty, cut short, or has lost its slides. |
| `no-slides` | Is a presentation with nothing in it. |

One slide that can't be read is not an error: it becomes a grey box, and the
rest of the deck opens.

## Laying the slides out yourself

`showPptx` is built on `openPptxDocument`, which only draws: where the slides
go is up to you.

```js
import { openPptxDocument, closePptxDocument } from 'pptx-dom-renderer';

const input = document.querySelector('input[type=file]');
input.addEventListener('change', async () => {
  const deck = await openPptxDocument(input.files[0]);
  await showSlides(deck, document.querySelector('#slides'), 720);
});

// Each slide in a shadow root of its own, scaled to `width` pixels.
async function showSlides(deck, container, width) {
  const scale = width / deck.width;
  for (const slide of deck.slides) {
    const host = document.createElement('div');
    host.style.width = `${width}px`;
    host.style.height = `${deck.height * scale}px`;
    host.style.overflow = 'hidden';
    container.append(host);

    const shadow = host.attachShadow({ mode: 'open' });
    const style = document.createElement('style');
    style.textContent = deck.css;
    const page = (await slide.draw()).cloneNode(true);
    page.style.transform = `scale(${scale})`;
    shadow.append(style, page);
  }
}

// When the slides are gone from the page:
// closePptxDocument(deck);
```

A few things to know:

- **Slides are drawn when you ask.** `slide.draw()` draws the slide the first
  time and keeps it, so later calls are instant. For a long deck, draw slides
  as they come near the view (an `IntersectionObserver`), not all at once.
- **Clone what you show.** `draw()` gives the same element every time; clone it
  before putting it on the page.
- **Use a shadow root.** The slide's styles (`deck.css`) stay inside it, and
  your page's styles can't reach the slide.
- **Close the deck** with `closePptxDocument(deck)` when you're done. It frees
  the deck's picture and media addresses and removes its fonts from the page.

## The deck

`openPptxDocument(file, options)` takes a `File`, a `Blob`, an `ArrayBuffer` or
a typed array. It throws for [a file it can't open](#when-a-file-cant-be-opened).
It returns:

| Field | What it is |
| --- | --- |
| `slides` | One `{ draw, hidden, title, notes }` per slide. `draw()` → a promise of the drawn page (the slide, with its notes under it, hidden). `title` is the slide's title, or its first words, or `''`. `notes` is the speaker notes as lines of text. |
| `width`, `height` | The slide size in points, drawn one pixel each (960 × 540 for a 16:9 deck). |
| `css` | The styles to put in the shadow root. |
| `aspects`, `notesAspects` | Each page's height over its width, without and with its notes showing. |
| `urls`, `fontFaces` | What `closePptxDocument` frees. |

A slide that can't be read or drawn becomes a grey box; the rest of the deck
still opens.

## Options

```js
const deck = await openPptxDocument(file, { katex, katexCss, drawMetafile });
```

### `katex`, `katexCss`: equations

Pass your own [KaTeX](https://katex.org) to draw equations as real maths.
Without it, an equation shows as words on one line: `x=(−b±√(b^2−4ac))/(2a)`.

```js
import katex from 'katex';
import 'katex/contrib/mhchem';             // optional: chemistry (\ce{…})
import 'katex/dist/katex.min.css';         // KaTeX's fonts must be on the page itself
import katexCss from 'katex/dist/katex.min.css?inline'; // the same styles as text (Vite)

const deck = await openPptxDocument(file, { katex, katexCss });
```

`katexCss` is added to `deck.css` when a slide holds an equation. KaTeX's
stylesheet must also be loaded on the page itself, because a font declared
inside a shadow root is ignored. How you get the stylesheet as text depends on
your bundler (Vite: `?inline`).

### `drawMetafile`: old Windows pictures

Office files keep some charts and drawings as EMF or WMF pictures, which no
browser can draw. Give a function that turns their bytes into a picture, for
example by sending them to your own server for conversion:

```js
const deck = await openPptxDocument(file, {
  drawMetafile: async (bytes, { width, height }) => {
    const answer = await fetch(`/convert-emf?w=${width}&h=${height}`, { method: 'POST', body: bytes });
    return answer.ok ? answer.blob() : null; // a PNG Blob, or null
  },
});
```

`width` and `height` are the pixel size to draw at. Return `null` (or throw),
and the picture shows the grey box.

## Showing more

The viewer does the first three of these for you. They are for a page that lays
the slides out itself.

### Speaker notes

Every drawn page carries its notes under the slide, hidden. Add the class
`notes-on` to the page to show them; the page is then
`deck.notesAspects[i] * deck.width` high before scaling.

### Links

A link never gets an `href`, so a click can't take your page somewhere. Its
address is kept in the `data-doc-href` attribute (exported as `LINK_ATTR`): a
web address, or `#slide-3` for a link to another slide. What a click does is
up to you:

```js
import { LINK_ATTR } from 'pptx-dom-renderer';

shadow.addEventListener('click', (event) => {
  const link = event.target.closest(`[${LINK_ATTR}]`);
  if (!link) return;
  const href = link.getAttribute(LINK_ATTR);
  if (/^https?:/i.test(href)) window.open(href, '_blank', 'noopener');
  else if (/^#slide-\d+$/.test(href)) showSlideAt(Number(href.slice(7)) - 1); // yours to write
});
```

### Video the browser can't play

A video or sound plays in its slide with the browser's own controls. For a
format the browser can't play (WMV, AVI, …), swap the player for the grey
box:

```js
shadow.addEventListener('error', (event) => {
  const media = event.target;
  if (!(media instanceof HTMLMediaElement)) return;
  const box = document.createElement('div');
  box.className = 'doc-missing';
  box.style.cssText = `position:absolute;left:${media.style.left};top:${media.style.top};`
    + `width:${media.offsetWidth}px;height:${media.offsetHeight}px`;
  media.replaceWith(box);
}, true);
```

### The grey box and the notes' font

Two CSS custom properties, set on the shadow root's host element:

```css
.slide-host {
  --doc-missing-text: "This part can't be shown"; /* words on the grey box (none by default) */
  --doc-ui-font: "Inter", sans-serif;              /* those words and the speaker notes */
}
```

Hidden slides are drawn faded; their page has the class `is-hidden`.

## Charts on their own

`chartSvg` draws a single chart, without the slide around it. Office keeps
charts the same way in every program, so it draws one from a Word or an Excel
file too. Give it the chart's own part of the file, read as XML, and a size:

```js
import JSZip from 'jszip';
import { chartSvg } from 'pptx-dom-renderer';

const zip = await JSZip.loadAsync(file); // a .docx here
const xml = await zip.file('word/charts/chart1.xml').async('string');
const chart = new DOMParser().parseFromString(xml, 'application/xml');

const svg = chartSvg(chart, 480, 270, { ptPx: 96 / 72 });
if (svg) document.querySelector('#chart').innerHTML = svg;
```

(PowerPoint keeps its charts in `ppt/charts/`, Excel in `xl/charts/`.)

It gives back SVG markup, with the file's words escaped, or `null` for a kind
of chart it can't draw: surface charts, and the kinds added in 2016 (waterfall,
treemap, sunburst, …). The options:

| Option | What it is |
| --- | --- |
| `ptPx` | Pixels per point, for the chart's words and lines. `1` by default, as on a slide; use `96 / 72` where sizes are CSS pixels, as above. |
| `scheme` | The document theme's colours, `{ dk1: '000000', accent1: '4472c4', … }`. Office's own by default. |
| `map` | The slide's colour map, `{ tx1: 'lt1', bg1: 'dk1', … }`. |
| `face` | `(typeface) => string`: a CSS font list for a typeface the chart names. `''` asks for its main face. |
| `measure` | `(text, { size, family, bold, italic }) => number`: a text's width in pixels, so words wrap and labels fit exactly. Estimated by default. |

## The stages underneath

For a host that wants to draw its own way, the steps are exported too:

```js
import { openSlidePackage, loadSlideLayers, readSlideModel, drawSlide } from 'pptx-dom-renderer';
```

`openSlidePackage` opens the zip; `loadSlideLayers` finds a slide's layout,
master and theme; `readSlideModel` turns them into a plain data model of the
slide (described at the top of `src/slides/slideModel.js`); `drawSlide` draws
that model as DOM. `src/presentation.js` shows how they fit together.

## Safety

A `.pptx` is someone else's file, so the renderer treats it with care:

- Every element is built with `createElement` and `textContent`, never
  `innerHTML`, so nothing in the file can become markup or script.
- Links are kept only as a data attribute, never `href` (see [Links](#links)).
  The viewer opens only `http:`, `https:` and `mailto:` addresses.
- Pictures, fonts, video and sound come only from inside the file, as `blob:`
  addresses. Nothing is fetched from the network; a picture the file only
  links to shows the grey box.
- Every drawn slide also passes through `cleanSlideMarkup`, a second guard
  that removes any script, frame, form, event handler or outside address.
- Saved fonts are loaded from their bytes under names of their own, so a deck
  can't replace your page's fonts.
- A part of the file bigger than 40 MB is not read; its slide shows the grey
  box.

With a Content Security Policy, allow `blob:` for `img-src` and `media-src`.
Fonts loaded from bytes need no `font-src` entry.

Found a security problem? Please report it privately, as described in
[SECURITY.md](SECURITY.md), not as a public issue.

## Questions and bug reports

Found a slide that draws wrong, or have a question?
[Open an issue](https://github.com/HenukaSanjana/pptx-dom-renderer/issues).

For a drawing problem, please attach a small `.pptx` that shows it, and a
screenshot of the same slide in PowerPoint if you can. Issues are public, so
only attach files you made yourself or are free to share.

## License

[MIT](LICENSE). The Office shape and text-bend definitions come from the
ECMA-376 standard, by way of Apache POI and LibreOffice; see
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
