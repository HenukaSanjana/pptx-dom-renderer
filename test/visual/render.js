import katex from 'katex';
import 'katex/dist/katex.min.css';
import katexCss from 'katex/dist/katex.min.css?inline';
import { openPptxDocument } from '../../src/index.js';

/**
 * Draws every slide of a sample deck from test/fixtures/, each in its own
 * shadow root at its real size (`#slide-1`, `#slide-2`, …), the way the
 * README's quick start shows. Resolves to the number of slides once every
 * font and picture is ready, so a screenshot never catches a half-drawn slide.
 */
window.renderDeck = async (name) => {
  const response = await fetch(`/test/fixtures/${name}`);
  if (!response.ok) throw new Error(`No sample deck called ${name}`);
  const deck = await openPptxDocument(await response.arrayBuffer(), { katex, katexCss });

  const container = document.querySelector('#slides');
  container.replaceChildren();
  for (const [i, slide] of deck.slides.entries()) {
    const host = document.createElement('div');
    host.className = 'slide-host';
    host.id = `slide-${i + 1}`;
    host.style.width = `${deck.width}px`;
    host.style.height = `${deck.height}px`;
    const shadow = host.attachShadow({ mode: 'open' });
    const style = document.createElement('style');
    style.textContent = deck.css;
    shadow.append(style, (await slide.draw()).cloneNode(true));
    container.append(host);
  }

  await document.fonts.ready;
  const pictures = [...container.children].flatMap((host) => [...host.shadowRoot.querySelectorAll('img')]);
  await Promise.all(pictures.map((img) => img.decode().catch(() => {})));
  return deck.slides.length;
};
