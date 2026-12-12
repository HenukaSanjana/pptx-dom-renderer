import { readColourMap } from './slideColour.js';
import { relTarget } from './slidePackage.js';
import { readTheme } from './slideTheme.js';
import { kid, num, path, str } from './slideXml.js';

/**
 * The layers under a slide: its layout, the
 * layout's master, the master's theme, the colour map that is in force, and
 * the placeholders a slide's own shapes take their place, size, look and text
 * style from.
 *
 * A placeholder (`p:ph`) finds its layout twin by number (`idx`), else by
 * kind; the master's by kind only — a centred title is a title there, and a
 * subtitle or a content box is the body.
 */

const TITLE_TYPES = new Set(['title', 'ctrTitle']);
const OWN_TYPES = new Set(['dt', 'ftr', 'sldNum', 'hdr']);

/** A shape's placeholder `{ type, idx }`, or null (`type` defaults to 'obj'). */
export function placeholderOf(el) {
  const nv = [...(el?.children || [])].find((c) => /^nv\w*Pr$/.test(c.localName));
  const ph = kid(kid(nv, 'nvPr'), 'ph');
  if (!ph) return null;
  return { type: str(ph, 'type', 'obj'), idx: num(ph, 'idx') };
}

/** Which master text style a placeholder kind reads: 'title', 'body' or 'other'. */
export function textStyleKind(ph) {
  if (!ph) return 'other';
  if (TITLE_TYPES.has(ph.type)) return 'title';
  if (OWN_TYPES.has(ph.type)) return 'other';
  return 'body';
}

// The kind a master's placeholder is filed under.
const masterKind = (type) => (TITLE_TYPES.has(type) ? 'title' : OWN_TYPES.has(type) ? type : 'body');

// Every placeholder in a part's shape tree (groups included).
function placeholders(root) {
  const out = [];
  const walk = (tree) => {
    for (const el of tree?.children || []) {
      if (el.localName === 'grpSp') walk(el);
      const ph = placeholderOf(el);
      if (ph) out.push({ el, ...ph });
    }
  };
  walk(path(root, 'cSld', 'spTree'));
  return out;
}

const sameKind = (a, b) => a === b || (TITLE_TYPES.has(a) && TITLE_TYPES.has(b))
  || (masterKind(a) === 'body' && masterKind(b) === 'body');

/** A layout's placeholder for a slide's (`{ type, idx }`), or null. */
export function findLayoutPlaceholder(list, ph) {
  if (!ph || !list) return null;
  if (ph.idx !== undefined) {
    const byIdx = list.find((p) => p.idx === ph.idx);
    if (byIdx && (sameKind(byIdx.type, ph.type) || ph.type === 'obj' || byIdx.type === 'obj')) return byIdx.el;
  }
  return (list.find((p) => p.type === ph.type) || list.find((p) => sameKind(p.type, ph.type)))?.el || null;
}

/** A master's placeholder for a slide's or a layout's, or null. */
export function findMasterPlaceholder(list, ph) {
  if (!ph || !list) return null;
  const kind = masterKind(ph.type);
  return list.find((p) => masterKind(p.type) === kind)?.el || null;
}

async function loadPart(pkg, partPath) {
  const doc = await pkg.xml(partPath);
  return { path: partPath, doc, root: doc?.documentElement || null, rels: await pkg.rels(partPath) };
}

// Layouts, masters and themes are shared between slides: read each once.
function cached(pkg, key, make) {
  pkg.layerCache ??= new Map();
  if (!pkg.layerCache.has(key)) pkg.layerCache.set(key, make());
  return pkg.layerCache.get(key);
}

const overrideMap = (part) => {
  const override = kid(kid(part?.root, 'clrMapOvr'), 'overrideClrMapping');
  return override ? readColourMap(override) : null;
};

// The parts a slide's SmartArt is drawn from — its saved drawing and its
// words — by path, read with the slide.
const DIAGRAM_PART = /\/(?:diagramDrawing|diagramData)$/;
async function diagramParts(pkg, part) {
  const out = new Map();
  await Promise.all([...part.rels.values()]
    .filter((rel) => !rel.external && DIAGRAM_PART.test(rel.type))
    .map(async (rel) => { out.set(rel.target, await loadPart(pkg, rel.target)); }));
  return out;
}

/**
 * An old VML drawing's pictures (PowerPoint 2007 keeps an embedded object's
 * picture there): shape id → picture part. Read as text — VML need not be
 * well-formed XML — and only for `v:shape`s holding a `v:imagedata`.
 */
export function legacyPictures(text, rels) {
  const out = new Map();
  for (const m of String(text || '').matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
    const relid = /<v:imagedata\b[^>]*\bo:relid="([^"]+)"/.exec(m[2])?.[1];
    const target = relid ? rels.get(relid) : null;
    if (!target || target.external) continue;
    for (const key of [/\bo:spid="([^"]+)"/.exec(m[1])?.[1], /\bid="([^"]+)"/.exec(m[1])?.[1]]) {
      if (key && !out.has(key)) out.set(key, target.target);
    }
  }
  return out;
}

async function legacyDrawing(pkg, part) {
  const rel = [...part.rels.values()].find((r) => !r.external && /\/vmlDrawing$/.test(r.type));
  if (!rel || !pkg.text) return new Map();
  return legacyPictures(await pkg.text(rel.target), await pkg.rels(rel.target));
}

/**
 * Everything under a slide: `{ slide, layout, master, theme, map, txStyles,
 * layoutPhs, masterPhs, parts, legacy }` — each part `{ path, doc, root, rels
 * }` (layout and master may be null in a broken file); `parts`: the slide's
 * SmartArt parts by path; `legacy`: its old VML pictures (`legacyPictures`).
 */
export async function loadSlideLayers(pkg, slidePath) {
  const slide = await loadPart(pkg, slidePath);
  const [parts, legacy] = await Promise.all([diagramParts(pkg, slide), legacyDrawing(pkg, slide)]);
  const layoutPath = relTarget(slide.rels, '/slideLayout');
  const layout = layoutPath ? await cached(pkg, layoutPath, () => loadPart(pkg, layoutPath)) : null;
  const masterPath = layout ? relTarget(layout.rels, '/slideMaster') : null;
  const master = masterPath ? await cached(pkg, masterPath, () => loadPart(pkg, masterPath)) : null;
  const themePath = (master && relTarget(master.rels, '/theme')) || pkg.themePath;
  // The theme's own links: a picture in one of its fills sits beside the
  // theme, not beside the slide that uses it.
  const theme = themePath
    ? await cached(pkg, `theme:${themePath}`, async () => ({ ...readTheme(await pkg.xml(themePath)), rels: await pkg.rels(themePath) }))
    : readTheme(null);

  // The slide's own map wins, then its layout's, then the master's.
  const map = overrideMap(slide) || overrideMap(layout) || readColourMap(kid(master?.root, 'clrMap'));
  const txStyles = kid(master?.root, 'txStyles');
  return {
    slide,
    layout,
    master,
    theme,
    map,
    txStyles: {
      title: kid(txStyles, 'titleStyle'),
      body: kid(txStyles, 'bodyStyle'),
      other: kid(txStyles, 'otherStyle'),
    },
    layoutPhs: layout ? cached(pkg, `ph:${layout.path}`, () => placeholders(layout.root)) : [],
    masterPhs: master ? cached(pkg, `ph:${master.path}`, () => placeholders(master.root)) : [],
    parts,
    legacy,
  };
}
