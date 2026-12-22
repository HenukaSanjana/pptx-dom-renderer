import { LINK_ATTR } from './pageParts.js';
import { closePptxDocument, openPptxDocument } from './presentation.js';

/**
 * The ready-made viewer: a deck's slides in a column, scaled to the width they
 * are given, each drawn as it comes near the view, with working links. Built
 * only on the public calls, so a host that wants more can do the same itself.
 */

// Each slide sits in a shadow root of its own. What the page may want to
// change is set on `:host`, where the page's own styles win. An empty SVG the
// size of the slide gives the frame its shape from the start, so nothing moves
// as slides are drawn; the slide lies over it. (Sized by it, a frame acts like
// a picture: it shrinks to fit any column, and has the slide's own width where
// nothing else gives it one.)
const viewerCss = (deck) => `${deck.css}
:host { display: block; }
:host(:not(:first-child)) { margin-top: 16px; }
.viewer-frame { position: relative; overflow: hidden; background: #fff; }
.viewer-size { display: block; width: 100%; height: auto; }
.viewer-frame > .slide-root { position: absolute; left: 0; top: 0; transform: scale(var(--pptx-scale, 1)); }
`;

// The empty SVG a frame takes its shape from.
function sizeSvg(width, height) {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  svg.setAttribute('class', 'viewer-size');
  svg.setAttribute('aria-hidden', 'true');
  setSize(svg, width, height);
  return svg;
}
function setSize(svg, width, height) {
  svg.setAttribute('width', width);
  svg.setAttribute('height', height);
  svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
}

// Slides are drawn from one screen away. In a scrolling box this margin does
// nothing, so the slide after each one drawn is drawn with it.
const NEAR = { rootMargin: '100% 0px' };

// The addresses a click may open. The file wrote them, so anything else
// (`javascript:`, `file:`, …) goes nowhere, and never reaches `onLink`.
const OPENS = new Set(['http:', 'https:', 'mailto:']);

function safeAddress(address) {
  try {
    const url = new URL(address);
    return OPENS.has(url.protocol) ? url.href : '';
  } catch {
    return '';
  }
}

const openInNewTab = (address) => {
  window.open(address, '_blank', 'noopener,noreferrer');
};

// A drawn link is a plain span; this makes it one for the keyboard and for
// screen readers too. A web address shows as its tooltip, to be seen before
// it is opened. One that opens nothing is left as words.
function readyLinks(page) {
  for (const link of page.querySelectorAll(`[${LINK_ATTR}]`)) {
    const address = link.getAttribute(LINK_ATTR);
    const web = safeAddress(address);
    if (!web && !address.startsWith('#slide-')) {
      link.removeAttribute(LINK_ATTR);
      continue;
    }
    if (link.closest('[inert]')) continue; // in a reflection: only for show
    link.setAttribute('role', 'link');
    link.tabIndex = 0;
    if (web) link.title = web;
  }
}

// A video or sound the browser can't play becomes the grey box, in its place
// and with its alt text.
function mediaFailed(event) {
  const player = event.target;
  if (!/^(?:video|audio)$/.test(player?.localName || '')) return;
  const box = document.createElement('div');
  box.className = 'doc-missing';
  const { left, top, width, height } = player.style;
  Object.assign(box.style, { position: 'absolute', left, top, width, height });
  const alt = player.getAttribute('aria-label');
  if (alt) {
    box.setAttribute('role', 'img');
    box.setAttribute('aria-label', alt);
  }
  player.replaceWith(box);
}

// What each container shows, and how many times it was asked to show a deck.
const places = new WeakMap();

/**
 * Show a .pptx in the page: `showPptx(file, container, options)` → a promise
 * of `{ deck, goToSlide, close }`.
 *   deck          — the open deck, as `openPptxDocument` gives it;
 *   goToSlide(n)  — scrolls to a slide, counted from 1; a number the deck
 *                   doesn't have does nothing;
 *   close()       — takes the slides off the page and frees the deck.
 * `container` is the element the slides are added to; they fill its width and
 * follow it when it changes. Showing another file in the same container
 * replaces the first once the new one is open. If a newer file was asked for
 * while this one was opening, this one is never shown and its viewer comes
 * back closed. Options, besides `openPptxDocument`'s own:
 *   notes         — true to show the speaker notes under each slide;
 *   lazy          — false to draw every slide before the promise resolves,
 *                   instead of each as it comes near the view;
 *   onLink        — `(address) => void`: called for a click on a web or mail
 *                   address, in place of opening it in a new tab. Links to
 *                   other slides always go there.
 * Throws what `openPptxDocument` throws; the container is then as it was.
 */
export async function showPptx(file, container, options = {}) {
  if (typeof container?.append !== 'function') {
    throw new TypeError('showPptx: expected an element to show the slides in');
  }
  const { notes = false, lazy = true, onLink = openInNewTab, ...deckOptions } = options;
  if (!places.has(container)) places.set(container, { asked: 0, viewer: null });
  const place = places.get(container);
  const turn = (place.asked += 1);

  const deck = await openPptxDocument(file, deckOptions);
  let closed = false;

  const root = document.createElement('div');
  root.className = 'pptx-viewer';
  const css = viewerCss(deck);
  const views = deck.slides.map((slide, i) => {
    const host = document.createElement('div');
    host.className = 'pptx-slide';
    host.setAttribute('role', 'group');
    host.setAttribute('aria-label', slide.title ? `${i + 1}. ${slide.title}` : `${i + 1}`);
    const shadow = host.attachShadow({ mode: 'open' });
    const style = document.createElement('style');
    style.textContent = css;
    const frame = document.createElement('div');
    frame.className = 'viewer-frame';
    const size = sizeSvg(deck.width, deck.width * (notes ? deck.notesAspects : deck.aspects)[i]);
    frame.append(size);
    shadow.append(style, frame);
    shadow.addEventListener('click', followLink);
    shadow.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') followLink(event);
    });
    shadow.addEventListener('error', mediaFailed, true); // media errors don't bubble
    root.append(host);
    return { slide, host, frame, size, asked: false };
  });

  const goToSlide = (n) => {
    if (!closed) views[n - 1]?.host.scrollIntoView();
  };

  function followLink(event) {
    const link = event.target.closest?.(`[${LINK_ATTR}]`);
    if (!link) return;
    const address = link.getAttribute(LINK_ATTR);
    const n = Number(/^#slide-(\d+)$/.exec(address)?.[1]);
    if (n) {
      goToSlide(n);
      // The keyboard and the screen reader go along to the new slide.
      const host = views[n - 1]?.host;
      if (host) {
        host.tabIndex = -1;
        host.focus({ preventScroll: true });
      }
      return;
    }
    const web = safeAddress(address);
    if (web) onLink(web);
  }

  async function show(view) {
    if (!view || view.asked) return;
    view.asked = true;
    // A copy: `draw()` keeps its own, for a host that draws the slide elsewhere too.
    const page = (await view.slide.draw()).cloneNode(true);
    if (closed) return;
    page.classList.toggle('notes-on', notes);
    readyLinks(page);
    view.frame.append(page);
    // The notes' true height: the page may give them another font.
    if (notes && page.offsetHeight) setSize(view.size, deck.width, page.offsetHeight);
  }

  const placeOf = new Map(views.map(({ frame }, i) => [frame, i]));
  const sizes = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver((entries) => {
    for (const { target, contentRect } of entries) {
      target.style.setProperty('--pptx-scale', String(contentRect.width / deck.width));
    }
  });
  const near = !lazy || typeof IntersectionObserver === 'undefined' ? null : new IntersectionObserver((entries) => {
    for (const { target, isIntersecting } of entries) {
      if (!isIntersecting) continue;
      near.unobserve(target);
      const i = placeOf.get(target);
      show(views[i]);
      show(views[i + 1]);
    }
  }, NEAR);

  const viewer = {
    deck,
    goToSlide,
    close() {
      if (closed) return;
      closed = true;
      sizes?.disconnect();
      near?.disconnect();
      root.remove();
      closePptxDocument(deck);
      if (place.viewer === viewer) place.viewer = null;
    },
  };

  if (turn !== place.asked) {
    viewer.close();
    return viewer;
  }
  place.viewer?.close();
  place.viewer = viewer;
  container.append(root);
  for (const { frame } of views) {
    sizes?.observe(frame);
    near?.observe(frame);
  }
  if (!near) await Promise.all(views.map(show));
  return viewer;
}
