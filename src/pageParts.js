/**
 * What every drawn slide page shares: the page's styles, the safety pass over
 * a drawn slide (a second guard behind the drawer, which builds its DOM
 * itself), the speaker-notes box under it, the trimmed title, and the
 * off-screen root pages are measured in.
 */

/**
 * A link keeps its address only in this attribute — never `href`, which would
 * take the page's window there. What a click does is the host's to decide: the
 * value is a web address, or a place in the deck (`#slide-3`).
 */
export const LINK_ATTR = 'data-doc-href';

// The base of every slide page's shadow root. Inside, `.doc-root` starts from
// nothing (`all: initial`), so the host page's styles never reach the slide,
// and its words can be selected. Two custom properties, set by the host on the
// shadow root's host element: `--doc-missing-text` — the words on the grey box
// a part that can't be drawn shows (a CSS string; none by default) — and
// `--doc-ui-font`, the face of those words and of the speaker notes.
export const DOC_BASE_CSS = `
.doc-root { all: initial; display: block; position: relative; box-sizing: border-box;
  color: #000; cursor: auto; user-select: text; -webkit-user-select: text; }
.doc-root img, .doc-root svg { -webkit-user-drag: none; }
:where([${LINK_ATTR}]) { cursor: pointer; }
.doc-missing { box-sizing: border-box; width: 100%; height: 100%; display: flex; align-items: center;
  justify-content: center; padding: 6px; overflow: hidden; background: #f1f3f4; border: 1px dashed #c4c7c5;
  text-align: center; white-space: normal; }
/* The words' look lives on the words, where no rule of the slide's can reach them. */
.doc-missing::after { content: var(--doc-missing-text, ""); color: #5f6368;
  font: 400 12px/1.35 var(--doc-ui-font, system-ui, sans-serif); font-style: normal; text-decoration: none; }
`;

// The slide pages inside their shadow roots, in the slide's own units; the
// host scales each to its width. (DOC_BASE_CSS goes before these.)
export const SLIDE_ROOT_CSS = `
.slide-root { background: #fff; transform-origin: 0 0; }
.slide-frame { position: relative; overflow: hidden; }
.slide-root.is-hidden .slide-frame { opacity: 0.45; }
.slide-notes { display: none; box-sizing: border-box; border-top: 1px solid #dadce0; color: #202124;
  font-family: var(--doc-ui-font, system-ui), sans-serif; font-weight: 400; line-height: 1.5; white-space: pre-wrap; }
.slide-root.notes-on .slide-notes { display: block; }
.slide-notes p { margin: 0; }
.slide-notes p + p { margin-top: 0.6em; }
.slide-root [${LINK_ATTR}] { text-decoration: underline; }
.slide-root video, .slide-root audio { pointer-events: auto; }
`;

// Notes: their type size and margin, as a share of the slide's width, so they
// scale with the slide (a 960-wide slide: 20 and 27).
const NOTES_TYPE_SHARE = 1 / 48;
const NOTES_PAD_SHARE = 1 / 36;

const SAFE_URL = /^(?:data:(?:image|video|audio)\/|blob:|#)/i;
const DROP_TAGS = new Set([
  'script', 'iframe', 'frame', 'frameset', 'object', 'embed', 'link', 'meta', 'base', 'style', 'form', 'input',
  'button', 'textarea', 'select', 'foreignobject', 'animate', 'set', 'animatemotion', 'animatetransform',
]);

/**
 * Make drawn slides safe to show: no element that runs, frames or styles
 * anything; no `on…` handler; and no address — `src`, `href`, a CSS `url()` —
 * that is not the file's own (`data:`, `blob:`) or a place in the slide
 * (`#…`). A picture the file only links to (a web address) is left without
 * one, so it shows as the grey box rather than reaching out.
 */
export function cleanSlideMarkup(root) {
  for (const el of [...root.querySelectorAll('*')]) {
    if (DROP_TAGS.has(el.localName.toLowerCase())) {
      el.remove();
      continue;
    }
    for (const attr of [...el.attributes]) {
      const name = attr.name.toLowerCase();
      const value = attr.value.trim();
      if (name.startsWith('on')) el.removeAttribute(attr.name);
      else if ((name === 'src' || name === 'href' || name === 'xlink:href' || name === 'poster') && !SAFE_URL.test(value)) {
        el.removeAttribute(attr.name);
      } else if (name === 'style' && /url\(/i.test(value)) {
        const safe = [...value.matchAll(/url\(\s*(['"]?)([^'")]*)\1\s*\)/gi)].every(([, , url]) => SAFE_URL.test(url.trim()));
        if (!safe) el.removeAttribute(attr.name);
      }
    }
  }
}

/** A slide's speaker notes, one paragraph per line, sized to the slide's width. */
export function notesNode(lines, width) {
  const notes = document.createElement('div');
  notes.className = 'slide-notes';
  notes.style.fontSize = `${width * NOTES_TYPE_SHARE}px`;
  notes.style.padding = `${width * NOTES_PAD_SHARE}px`;
  for (const line of lines) {
    const p = document.createElement('p');
    p.textContent = line;
    notes.append(p);
  }
  return notes;
}

/** A slide's title for a list of slides: one line, at most 90 characters. */
export const plainTitle = (text) => {
  const clean = String(text ?? '').replace(/\s+/g, ' ').trim();
  return clean.length > 90 ? `${clean.slice(0, 89).trimEnd()}…` : clean;
};

/**
 * An off-screen shadow root to lay pages out in: in the document (so they
 * have sizes) but never seen or reached. `remove()` takes it away.
 */
export function measureRoot() {
  const host = document.createElement('div');
  host.setAttribute('aria-hidden', 'true');
  host.style.cssText = 'position:fixed;left:-100000px;top:0;width:0;height:0;overflow:visible;visibility:hidden;pointer-events:none;';
  document.body.append(host);
  const root = host.attachShadow({ mode: 'open' });
  return { root, remove: () => host.remove() };
}

/** Free blob addresses (each once; one already gone is fine). */
export function freeBlobUrls(urls) {
  for (const url of new Set(urls || [])) {
    try {
      URL.revokeObjectURL(url);
    } catch {
      /* already gone */
    }
  }
}
