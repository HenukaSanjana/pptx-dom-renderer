import { equationsIn, ommlLatex } from './ommlLatex.js';
import { readColour, schemeColour } from './slideColour.js';
import { diagramListBody } from './slideDiagrams.js';
import { readEffectList, shapeEffects } from './slideEffects.js';
import { finishLine, readFill, readLine, readPictureFill, styleFill, styleLine } from './slideFill.js';
import { readGeometry } from './slideGeometry.js';
import { inkPartOf } from './slideInk.js';
import { findLayoutPlaceholder, findMasterPlaceholder, placeholderOf, textStyleKind } from './slideLayers.js';
import { readTable, tableOf } from './slideTables.js';
import { readTextBody } from './slideText.js';
import { angleAttr, bool, emuAttr, find, kid, path, relId, str } from './slideXml.js';

/**
 * One slide as plain data: its background
 * and every item to draw, in order — the master's own graphics, the layout's,
 * then the slide's (a slide that hides background graphics skips the first
 * two). Placeholders on the master and layout are never drawn: they lend the
 * slide's placeholders their place, look and text style.
 *
 *   model: { background: fill, items: [item], media: [path] }
 *   item:  { kind: 'shape', x, y, w, h, rot, flipH, flipV, geometry, fill, line, text, effects }
 *        | { kind: 'picture', …same box…, geometry, fill: picture fill, line, effects, clip?, alt? }
 *              (`clip`: a video or sound, `{ kind, path }`, its picture the poster;
 *              `alt`: its alt text, left out when it has none or is decorative)
 *        | { kind: 'group', …same box…, items, effects }  (children in the group's own box)
 *        | { kind: 'chart', …box…, path, scheme, map, fonts, alt? }  (its slide's theme)
 *        | { kind: 'ink', …box…, path }           (pen strokes with no saved picture)
 *        | { kind: 'table', …box…, cols, rows, cells, … } (slideTables.js)
 *        | { kind: 'missing', …box… }               (the grey "can't be shown" box)
 *
 * Boxes in points, `rot` in degrees; `effects` (slideEffects.js) null when none.
 * A SmartArt is the shapes of the drawing PowerPoint saved beside it (a
 * shape's words in their own box, `txXfrm`, when it has one), else its words
 * as a plain list (slideDiagrams.js).
 */

const WHITE = { type: 'solid', colour: { r: 255, g: 255, b: 255, a: 1 } };

// Choices for newer readers the drawer draws; anything else takes the Fallback.
const UNDERSTOOD = new Set([]);

// A chart of a kind made since 2016 (waterfall, treemap, sunburst, …): its
// frame, when a Choice holds one. It is not drawn — its place shows as a part
// that can't be shown, not the Fallback's "chart isn't available" note.
function newKindChart(el) {
  const frame = kid(kid(el, 'Choice'), 'graphicFrame');
  return frame && /\/chartex$/.test(str(path(frame, 'graphic', 'graphicData'), 'uri', '')) ? frame : null;
}

// A picture that is a video or a sound: `{ kind: 'video' | 'audio', path }` —
// the copy saved inside the file (PowerPoint 2010's `p14:media`, else the
// file's own link when it points inside), or `path: null` for one that only
// links to a file elsewhere. Null for a plain picture.
const CLIP_TAGS = { videoFile: 'video', quickTimeFile: 'video', audioFile: 'audio', wavAudioFile: 'audio' };
function readClip(el, ctx) {
  const nvPr = path(el, 'nvPicPr', 'nvPr');
  const file = [...(nvPr?.children || [])].find((c) => CLIP_TAGS[c.localName]);
  if (!file) return null;
  const kind = CLIP_TAGS[file.localName];
  for (const id of [relId(find(nvPr, 'media'), 'embed'), relId(file, 'link'), relId(file, 'embed')]) {
    const rel = id ? ctx.rels.get(id) : null;
    if (rel && !rel.external && rel.target) return { kind, path: rel.target };
  }
  return { kind, path: null };
}

// A Choice holding equations is taken when every one of them can be read
// (else the Fallback: the picture PowerPoint saved of them).
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
function readableMaths(choice) {
  const holders = [...choice.getElementsByTagNameNS(A14, 'm')];
  return holders.length > 0 && holders.every((m) => equationsIn(m).every((eq) => ommlLatex(eq) !== null));
}

function pickAlternate(el) {
  const choice = kid(el, 'Choice');
  const needs = String(choice?.getAttribute('Requires') || '').split(/\s+/).filter(Boolean);
  if (choice && needs.length && needs.every((n) => UNDERSTOOD.has(n) || (n === 'a14' && readableMaths(choice)))) return choice;
  return kid(el, 'Fallback') || choice;
}

function readXfrm(xfrm) {
  const off = kid(xfrm, 'off');
  const ext = kid(xfrm, 'ext');
  if (!off || !ext) return null;
  return {
    x: emuAttr(off, 'x', 0),
    y: emuAttr(off, 'y', 0),
    w: emuAttr(ext, 'cx', 0),
    h: emuAttr(ext, 'cy', 0),
    rot: angleAttr(xfrm, 'rot', 0),
    flipH: bool(xfrm, 'flipH', false),
    flipV: bool(xfrm, 'flipV', false),
  };
}

const propsOf = (el) => kid(el, 'spPr') || kid(el, 'grpSpPr');
// An item's own settings: its name, alt text and whether it is hidden.
const cNvPrOf = (el) => kid([...(el?.children || [])].find((c) => /^nv\w*Pr$/.test(c.localName)), 'cNvPr');
const isHidden = (el) => bool(cNvPrOf(el), 'hidden', false);

/**
 * What an item says to someone who can't see it: its alt text (PowerPoint's
 * description, else the older "title" field), on one line. '' for an item
 * marked decorative, or with none.
 */
function altTextOf(el) {
  const cNvPr = cNvPrOf(el);
  if (!cNvPr || bool(find(cNvPr, 'decorative'), 'val', false)) return '';
  return (str(cNvPr, 'descr', '') || str(cNvPr, 'title', '')).replace(/\s+/g, ' ').trim();
}

// A box through the groups round it: `place` maps a child-space rectangle.
const placed = (box, place) => (box ? { ...box, ...place(box) } : null);

const fontRefOf = (style, ctx) => {
  const ref = kid(style, 'fontRef');
  if (!ref) return null;
  const idx = str(ref, 'idx', 'minor');
  return { face: idx === 'major' ? '+mj-lt' : idx === 'minor' ? '+mn-lt' : undefined, colour: readColour(ref, ctx) || undefined };
};

/**
 * The slide's model. `layers` from `loadSlideLayers`; `slide`: `{ index,
 * count, slideIndexOf }` for links; `defaultTextStyle` the deck's;
 * `tableStyles(id)` its table styles (the package's).
 */
export function readSlideModel(layers, {
  index = 0, count = 1, slideIndexOf = () => -1, defaultTextStyle = null, tableStyles = () => null,
} = {}) {
  const { slide, layout, master, theme, map } = layers;
  const media = new Set();
  const baseCtx = {
    scheme: theme.colours,
    map,
    theme,
    slide: { index, count, slideIndexOf },
    slideNumber: index + 1,
  };
  const partCtx = (part) => ({ ...baseCtx, rels: part?.rels || new Map() });

  // ── Background: the slide's, else its layout's, else its master's ──
  let background = null;
  for (const part of [slide, layout, master]) {
    const bg = path(part?.root, 'cSld', 'bg');
    if (!bg) continue;
    const ctx = partCtx(part);
    const bgPr = kid(bg, 'bgPr');
    background = bgPr ? readFill(bgPr, ctx) : styleFill(kid(bg, 'bgRef'), ctx);
    if (background) break;
  }
  // No background anywhere: the "background 1" colour, through the slide's map
  // (a map that swaps it makes the slide dark).
  if (!background) {
    const bg1 = schemeColour('bg1', baseCtx);
    background = bg1 ? { type: 'solid', colour: bg1 } : WHITE;
  }
  if (background.type === 'picture' && background.media) media.add(background.media);

  const items = [];
  const showMaster = bool(slide.root, 'showMasterSp', true);
  const layoutShowsMaster = bool(layout?.root, 'showMasterSp', true);
  if (showMaster && layoutShowsMaster && master) items.push(...walk(master, 'master'));
  if (showMaster && layout) items.push(...walk(layout, 'layout'));
  items.push(...walk(slide, 'slide'));
  return { background, items, media: [...media] };

  function walk(part, role) {
    const ctx = partCtx(part);
    return walkTree(path(part.root, 'cSld', 'spTree'), (r) => r, null, ctx, role);
  }

  function walkTree(tree, place, groupFill, ctx, role) {
    const out = [];
    for (const el of tree?.children || []) {
      const item = readItem(el, place, groupFill, ctx, role);
      if (Array.isArray(item)) out.push(...item);
      else if (item) out.push(item);
    }
    return out;
  }

  function readItem(el0, place, groupFill, ctx, role) {
    const newChart = el0.localName === 'AlternateContent' ? newKindChart(el0) : null;
    if (newChart) {
      const box = placed(readXfrm(kid(newChart, 'xfrm')), place);
      return box ? { kind: 'missing', ...box } : null;
    }
    const el = el0.localName === 'AlternateContent' ? pickAlternate(el0) : el0;
    if (!el) return null;
    if (el !== el0) {
      // A Choice / Fallback holds the shape(s) themselves.
      return walkTree(el, place, groupFill, ctx, role);
    }
    if (isHidden(el)) return null;
    switch (el.localName) {
      case 'sp': case 'cxnSp': return readShape(el, place, groupFill, ctx, role);
      case 'pic': return readPicture(el, place, ctx, role);
      case 'grpSp': return readGroup(el, place, groupFill, ctx, role);
      case 'graphicFrame': return readFrame(el, place, ctx);
      case 'contentPart': {
        const box = placed(readXfrm(kid(el, 'xfrm')), place);
        const part = inkPartOf(el, ctx.rels);
        return box && part ? { kind: 'ink', ...box, path: part } : null;
      }
      default: return null;
    }
  }

  // The placeholder chain for a slide shape: [master's, layout's] (either may be null).
  function placeholderChain(el, role) {
    const ph = placeholderOf(el);
    if (!ph) return { ph: null, chain: [] };
    if (role !== 'slide') return { ph, chain: null }; // not drawn
    const layoutEl = findLayoutPlaceholder(layers.layoutPhs, ph);
    const layoutPh = placeholderOf(layoutEl) || ph;
    const masterEl = findMasterPlaceholder(layers.masterPhs, layoutPh);
    return { ph, chain: [masterEl, layoutEl] };
  }

  function boxOf(el, chain, place) {
    for (const source of [el, ...[...chain].reverse()]) {
      const box = readXfrm(kid(propsOf(source), 'xfrm'));
      if (box) return placed(box, place);
    }
    return null;
  }

  function readShape(el, place, groupFill, ctx, role) {
    const { ph, chain } = placeholderChain(el, role);
    if (!chain) return null;
    const box = boxOf(el, chain, place);
    if (!box) return null;
    const sources = [el, ...[...chain].reverse()].filter(Boolean); // highest first
    const spPr = propsOf(el);
    const style = kid(el, 'style') || sources.map((s) => kid(s, 'style')).find(Boolean);

    let geometry = null;
    for (const s of sources) {
      const props = propsOf(s);
      if (kid(props, 'prstGeom') || kid(props, 'custGeom')) {
        geometry = readGeometry(props);
        break;
      }
    }

    let fill = null;
    if (bool(el, 'useBgFill', false)) fill = background?.type === 'solid' ? background : WHITE;
    for (const s of sources) {
      if (fill) break;
      fill = readFill(propsOf(s), ctx);
    }
    if (!fill && style) fill = styleFill(kid(style, 'fillRef'), ctx);
    if (fill?.type === 'group') fill = groupFill;
    if (fill?.type === 'picture' && fill.media) media.add(fill.media);

    const lines = [...sources].reverse().map((s) => readLine(kid(propsOf(s), 'ln'), ctx));
    const line = finishLine(style ? styleLine(kid(style, 'lnRef'), ctx) : {}, ...lines);

    const kind = textStyleKind(ph);
    const styles = ph
      ? [layers.txStyles[kind], ...chain.map((c) => kid(kid(c, 'txBody'), 'lstStyle'))]
      : [layers.txStyles.other, defaultTextStyle];
    const text = readTextBody(kid(el, 'txBody'), {
      styles,
      bodyPrs: chain.map((c) => kid(kid(c, 'txBody'), 'bodyPr')),
      fontRef: style ? fontRefOf(style, ctx) : null,
      ctx,
    });
    for (const m of text?.media || []) media.add(m);
    if (!spPr && !text && !fill) return null;
    const effects = shapeEffects(sources.map(propsOf), style, ctx);
    const shape = { kind: 'shape', ...box, geometry, fill: fill || { type: 'none' }, line, text, effects };
    // A SmartArt drawing's shape may keep its words in a box of their own.
    const textBox = text ? placed(readXfrm(kid(el, 'txXfrm')), place) : null;
    if (textBox) {
      return [
        { ...shape, text: null },
        { kind: 'shape', ...textBox, geometry: null, fill: { type: 'none' }, line: null, text, effects: null },
      ];
    }
    return shape;
  }

  function readPicture(el, place, ctx, role) {
    const { chain } = placeholderChain(el, role);
    if (!chain) return null;
    const box = boxOf(el, chain, place);
    if (!box) return null;
    const fill = readPictureFill(kid(el, 'blipFill'), ctx);
    if (fill.media) media.add(fill.media);
    const spPr = propsOf(el);
    const style = kid(el, 'style');
    const line = finishLine(style ? styleLine(kid(style, 'lnRef'), ctx) : {}, readLine(kid(spPr, 'ln'), ctx));
    const clip = readClip(el, ctx);
    const alt = altTextOf(el);
    return {
      kind: 'picture', ...box, geometry: readGeometry(spPr), fill, line, effects: shapeEffects([spPr], style, ctx),
      ...(clip ? { clip } : {}), ...(alt ? { alt } : {}),
    };
  }

  function readGroup(el, place, groupFill, ctx, role) {
    const xfrm = kid(kid(el, 'grpSpPr'), 'xfrm');
    const box = placed(readXfrm(xfrm), place);
    const chOff = kid(xfrm, 'chOff');
    const chExt = kid(xfrm, 'chExt');
    const own = readFill(kid(el, 'grpSpPr'), ctx);
    const fill = own?.type === 'group' ? groupFill : own || groupFill;
    if (!box) return walkTree(el, place, fill, ctx, role);
    const cw = emuAttr(chExt, 'cx', 0);
    const ch = emuAttr(chExt, 'cy', 0);
    // Children are placed in the group's own space, then scaled to its box —
    // the box it is drawn at (a group inside a scaled group is scaled too).
    const kx = cw ? box.w / cw : 1;
    const ky = ch ? box.h / ch : 1;
    const ox = emuAttr(chOff, 'x', 0);
    const oy = emuAttr(chOff, 'y', 0);
    const inner = (r) => ({ x: (r.x - ox) * kx, y: (r.y - oy) * ky, w: r.w * kx, h: r.h * ky });
    const items = walkTree(el, inner, fill, ctx, role);
    const effects = readEffectList(kid(kid(el, 'grpSpPr'), 'effectLst'), ctx);
    return items.length ? { kind: 'group', ...box, items, effects } : null;
  }

  function readFrame(el, place, ctx) {
    const raw = readXfrm(kid(el, 'xfrm'));
    const box = placed(raw, place);
    if (!box) return null;
    const alt = altTextOf(el);
    const named = alt ? { alt } : {};
    const data = find(el, 'graphicData');
    const uri = str(data, 'uri', '');
    if (/\/table$/.test(uri)) {
      const table = readTable(tableOf(data), box, raw, {
        findStyle: tableStyles,
        styles: [layers.txStyles.other, defaultTextStyle],
        ctx,
      });
      if (!table) return { kind: 'missing', ...box };
      for (const cell of table.cells) {
        if (cell.fill?.type === 'picture' && cell.fill.media) media.add(cell.fill.media);
        for (const m of cell.text?.media || []) media.add(m);
      }
      return table;
    }
    if (/\/diagram$/.test(uri)) return readDiagram(data, raw, box, place, ctx);
    if (/\/chart$/.test(uri)) {
      const chartPath = ctx.rels.get(relId(find(data, 'chart')))?.target;
      // The chart reads its colours and faces through the slide's theme.
      return chartPath ? {
        kind: 'chart',
        ...box,
        path: chartPath,
        scheme: ctx.scheme,
        map: ctx.map,
        fonts: { major: ctx.theme?.fonts?.major?.latin || '', minor: ctx.theme?.fonts?.minor?.latin || '' },
        ...named,
      } : { kind: 'missing', ...box };
    }
    if (/\/ole$/.test(uri) || /\/ole/.test(uri)) {
      // An old embedded object shows its saved picture, as PowerPoint does.
      const pic = find(data, 'pic');
      const blipFill = pic ? kid(pic, 'blipFill') : null;
      const fill = blipFill ? readPictureFill(blipFill, ctx) : null;
      if (fill?.media) {
        media.add(fill.media);
        return { kind: 'picture', ...box, geometry: null, fill, line: null, ...named };
      }
      // PowerPoint 2007 kept the picture in the slide's old VML drawing.
      const old = layers.legacy?.get(str(find(data, 'oleObj'), 'spid', ''));
      if (old) {
        media.add(old);
        const whole = { l: 0, t: 0, r: 0, b: 0 };
        return {
          kind: 'picture', ...box, geometry: null, line: null,
          fill: { type: 'picture', media: old, crop: whole, stretch: whole, alpha: 1, recolour: [], tile: null },
          ...named,
        };
      }
      return { kind: 'missing', ...box };
    }
    return { kind: 'missing', ...box };
  }

  // A SmartArt: the drawing PowerPoint saved beside it — its shapes placed
  // from the frame's corner — else its words as a plain list.
  function readDiagram(data, raw, box, place, ctx) {
    const ids = find(data, 'relIds');
    const dataPath = ctx.rels.get(relId(ids, 'dm'))?.target;
    const dataPart = dataPath ? layers.parts?.get(dataPath) : null;
    const drawingPath = ctx.rels.get(str(find(dataPart?.root, 'dataModelExt'), 'relId', ''))?.target;
    const drawing = drawingPath ? layers.parts?.get(drawingPath) : null;
    const tree = find(drawing?.root, 'spTree');
    if (tree) {
      const inner = (r) => place({ ...r, x: raw.x + r.x, y: raw.y + r.y });
      const items = walkTree(tree, inner, null, { ...ctx, rels: drawing.rels }, 'slide');
      if (items.length) return items;
    }
    const body = diagramListBody(dataPart?.root);
    const text = body ? readTextBody(body, {
      styles: [layers.txStyles.other, defaultTextStyle],
      bodyPrs: [],
      fontRef: null,
      ctx: { ...ctx, rels: dataPart.rels },
    }) : null;
    if (!text) return { kind: 'missing', ...box };
    return { kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text, effects: null };
  }
}

