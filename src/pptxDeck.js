/**
 * A PowerPoint file's small reads, from its own XML: a part's relationships,
 * which slides are hidden, each slide's title and its speaker notes, and what
 * a run's click does. The drawer (./slides/) reads the rest itself. Pure: XML
 * text in, plain data out.
 */

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL_NOTES = /\/notesSlide$/;
const REL_SLIDE = /\/slide$/;
const TITLE_PLACEHOLDERS = new Set(['title', 'ctrTitle']);

const all = (root, name) => (root ? [...root.getElementsByTagNameNS('*', name)] : []);
const first = (root, name) => all(root, name)[0] || null;
const kids = (el, name) => [...(el?.children || [])].filter((c) => c.localName === name);
const kid = (el, name) => kids(el, name)[0] || null;
const relId = (el, name = 'id') => el?.getAttributeNS(NS_R, name) || el?.getAttribute(`r:${name}`) || '';
const cleanText = (text) => String(text ?? '').replace(/\s+/g, ' ').trim();

/** An address outside the file: any scheme (`https:`, `data:`, `javascript:`) or `//host`. */
const isExternalRef = (ref) => /^[a-z][a-z0-9+.-]*:/i.test(String(ref ?? '').trim()) || /^\/\//.test(String(ref ?? '').trim());

const dirOf = (path) => {
  const at = String(path ?? '').lastIndexOf('/');
  return at < 0 ? '' : path.slice(0, at + 1);
};

/**
 * A reference inside the file, as a path in its zip: resolved against the
 * part it is written in (`../media/a.png` from `ppt/slides/slide1.xml` →
 * `ppt/media/a.png`), its `#place` and `?query` left off, %-escapes decoded.
 * '' for an address outside the file or no path at all.
 */
function resolvePartPath(basePath, ref) {
  const raw = String(ref ?? '').trim();
  if (!raw || isExternalRef(raw)) return '';
  const bare = raw.split('#')[0].split('?')[0];
  if (!bare) return '';
  let decoded = bare;
  try {
    decoded = decodeURIComponent(bare);
  } catch {
    /* a stray % — keep it as written */
  }
  const parts = (decoded.startsWith('/') ? decoded.slice(1) : dirOf(basePath) + decoded).split('/');
  const out = [];
  for (const part of parts) {
    if (part === '..') out.pop();
    else if (part && part !== '.') out.push(part);
  }
  return out.join('/');
}

/** XML text → a document, or null for one that does not parse. */
export function parseXml(text) {
  if (!text) return null;
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  return doc.getElementsByTagName('parsererror').length ? null : doc;
}

/** Where a part's relationships live: `ppt/slides/slide1.xml` → `ppt/slides/_rels/slide1.xml.rels`. */
export function relsPathOf(partPath) {
  const at = partPath.lastIndexOf('/');
  return `${partPath.slice(0, at + 1)}_rels/${partPath.slice(at + 1)}.rels`;
}

/**
 * A part's relationships: `Map(id → { type, target, external })` — `target`
 * a path in the file, or the address as written for an external one.
 */
export function readRels(relsXml, partPath) {
  const rels = new Map();
  for (const rel of all(parseXml(relsXml), 'Relationship')) {
    const id = rel.getAttribute('Id');
    const raw = rel.getAttribute('Target') || '';
    if (!id || !raw) continue;
    const external = rel.getAttribute('TargetMode') === 'External' || isExternalRef(raw);
    rels.set(id, { type: rel.getAttribute('Type') || '', target: external ? raw.trim() : resolvePartPath(partPath, raw), external });
  }
  return rels;
}

// What a run's click does: a web address as written, `#slide-N` (1-based) for
// another slide of this file, or null.
export function runLink(rPr, rels, { index, count, slideIndexOf }) {
  const click = kid(rPr, 'hlinkClick');
  if (!click) return null;
  const action = click.getAttribute('action') || '';
  const jump = /^ppaction:\/\/hlinkshowjump\?jump=(\w+)/i.exec(action)?.[1]?.toLowerCase();
  if (jump) {
    const to = { nextslide: index + 1, previousslide: index - 1, firstslide: 0, lastslide: count - 1 }[jump];
    return to >= 0 && to < count ? `#slide-${to + 1}` : null;
  }
  const rel = rels.get(relId(click));
  if (!rel) return null;
  if (/^ppaction:\/\/hlinksldjump/i.test(action) || REL_SLIDE.test(rel.type)) {
    const to = slideIndexOf(rel.target);
    return to >= 0 ? `#slide-${to + 1}` : null;
  }
  return rel.external ? rel.target : null;
}

// A paragraph list's first run or field with words, or ''.
function firstWordsOf(txBody) {
  for (const p of kids(txBody, 'p')) {
    for (const run of [...p.children].filter((c) => c.localName === 'r' || c.localName === 'fld')) {
      const text = kid(run, 't')?.textContent || '';
      if (text) return text;
    }
  }
  return '';
}

const paragraphText = (txBody) => kids(txBody, 'p')
  .map((p) => [...p.children]
    .map((c) => (c.localName === 'br' ? '\n' : (c.localName === 'r' || c.localName === 'fld') ? kid(c, 't')?.textContent || '' : ''))
    .join(''));

const placeholderType = (el) => {
  const nv = [...(el?.children || [])].find((c) => /^nv\w*Pr$/.test(c.localName));
  const ph = kid(kid(nv, 'nvPr'), 'ph');
  return ph ? ph.getAttribute('type') || 'body' : '';
};

// Walk a shape tree in order for the title and the first words shown (of a
// shape or a table's cell).
function walkShapes(tree, found) {
  for (const el of [...(tree?.children || [])]) {
    const name = el.localName;
    if (name === 'AlternateContent') {
      // The version a reader without the newer parts uses.
      walkShapes(kid(el, 'Fallback') || kid(el, 'Choice'), found);
    } else if (name === 'grpSp') {
      walkShapes(el, found);
    } else if (name === 'sp') {
      const txBody = kid(el, 'txBody');
      if (!found.firstWords) found.firstWords = firstWordsOf(txBody);
      if (TITLE_PLACEHOLDERS.has(placeholderType(el)) && !found.title) found.title = cleanText(paragraphText(txBody).join(' '));
    } else if (name === 'graphicFrame' && !found.firstWords) {
      for (const cell of all(el, 'tc')) {
        found.firstWords = firstWordsOf(kid(cell, 'txBody'));
        if (found.firstWords) break;
      }
    }
  }
}

/**
 * One slide: `{ hidden, title, firstWords, notesPath }` — `title` its title
 * placeholder's words, '' when it has none; `firstWords` the first words it
 * shows (a name for an untitled slide), ''.
 */
export function readSlide(slideXml, rels) {
  const doc = parseXml(slideXml);
  const found = { title: '', firstWords: '' };
  const root = doc?.documentElement;
  if (root) walkShapes(first(first(root, 'cSld'), 'spTree'), found);
  const notes = [...rels.values()].find((rel) => REL_NOTES.test(rel.type) && !rel.external);
  return {
    hidden: root?.getAttribute('show') === '0',
    ...found,
    notesPath: notes?.target || null,
  };
}

/** A notes page → its words, one string per paragraph, empty ones dropped. */
export function readNotes(notesXml) {
  const doc = parseXml(notesXml);
  const body = all(doc, 'sp').find((sp) => placeholderType(sp) === 'body');
  return paragraphText(kid(body, 'txBody'))
    .map((line) => line.replace(/[ \t]+/g, ' ').trim())
    .filter(Boolean);
}
