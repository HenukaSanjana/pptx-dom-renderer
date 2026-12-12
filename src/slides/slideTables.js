import { readColour } from './slideColour.js';
import { finishLine, readFill, readLine, styleFill, styleLine } from './slideFill.js';
import { readTextBody } from './slideText.js';
import { bool, emuAttr, find, kid, kids, num, str } from './slideXml.js';

/**
 * A table, read into plain data:
 *
 *   { kind: 'table', x, y, w, h, cols: [w], rows: [h], background: fill|null,
 *     cells: [{ row, col, rowSpan, colSpan, fill, text, tlbr, bltr }],
 *     hLines: [{ at, col, line }],   (the rule above row `at`; `at` = rows.length is the bottom)
 *     vLines: [{ at, row, line }] }  (the rule left of column `at`)
 *
 * A row is at least its saved height and grows with its words, as in
 * PowerPoint. A cell's look comes from the table's style — its parts laid on
 * in PowerPoint's order: the whole table, banded rows, banded columns, the
 * last and first column, the last and first row, the corner cells — then the
 * cell's own settings. Every rule between two cells is drawn once: the wider
 * of the two cells' lines (a merged cell draws none inside itself).
 */

const PARTS = ['wholeTbl', 'band1H', 'band2H', 'band1V', 'band2V', 'lastCol', 'firstCol', 'lastRow', 'firstRow', 'seCell', 'swCell', 'neCell', 'nwCell'];
const EDGE_OWN = { l: 'lnL', r: 'lnR', t: 'lnT', b: 'lnB' };
const EDGE_STYLE = { l: ['left', 'insideV'], r: ['right', 'insideV'], t: ['top', 'insideH'], b: ['bottom', 'insideH'] };

// A style part's border edge (`a:left`, …): a line or a theme line reference.
function partLine(edge, ctx) {
  if (!edge) return undefined;
  const ln = kid(edge, 'ln');
  if (ln) return readLine(ln, ctx);
  const ref = kid(edge, 'lnRef');
  if (ref) return styleLine(ref, ctx);
  return undefined;
}

// A style part's cell fill: `a:fill` holding a fill, or a theme `fillRef`.
function partFill(tcStyle, ctx) {
  const fill = kid(tcStyle, 'fill');
  if (fill) return readFill(fill, ctx) || undefined;
  const ref = kid(tcStyle, 'fillRef');
  return ref ? styleFill(ref, ctx) || undefined : undefined;
}

const onOff = (el, name) => {
  const v = str(el, name);
  if (v === 'on') return true;
  if (v === 'off') return false;
  return undefined;
};

// Which of the style's parts reach the grid slot (r, c), in order, each with
// the edges of its region the slot sits on.
function partsAt(r, c, flags, nRows, nCols) {
  const out = [];
  const whole = { t: r === 0, b: r === nRows - 1, l: c === 0, r: c === nCols - 1 };
  const row = { t: true, b: true, l: c === 0, r: c === nCols - 1 };
  const col = { t: r === 0, b: r === nRows - 1, l: true, r: true };
  const cell = { t: true, b: true, l: true, r: true };
  const firstRow = flags.firstRow && r === 0;
  const lastRow = flags.lastRow && r === nRows - 1;
  const firstCol = flags.firstCol && c === 0;
  const lastCol = flags.lastCol && c === nCols - 1;
  out.push(['wholeTbl', whole]);
  if (flags.bandRow) {
    const k = r - (flags.firstRow ? 1 : 0);
    if (k >= 0 && !lastRow) out.push([k % 2 === 0 ? 'band1H' : 'band2H', row]);
  }
  if (flags.bandCol) {
    const k = c - (flags.firstCol ? 1 : 0);
    if (k >= 0 && !lastCol) out.push([k % 2 === 0 ? 'band1V' : 'band2V', col]);
  }
  if (lastCol) out.push(['lastCol', col]);
  if (firstCol) out.push(['firstCol', col]);
  if (lastRow) out.push(['lastRow', row]);
  if (firstRow) out.push(['firstRow', row]);
  if (lastRow && lastCol) out.push(['seCell', cell]);
  if (lastRow && firstCol) out.push(['swCell', cell]);
  if (firstRow && lastCol) out.push(['neCell', cell]);
  if (firstRow && firstCol) out.push(['nwCell', cell]);
  return out;
}

// The style's look for one grid slot: borders (line settings by edge), fill
// and text settings.
function styleAt(style, r, c, flags, nRows, nCols, ctx) {
  const look = { edges: {}, fill: undefined, text: {} };
  if (!style) return look;
  for (const [name, region] of partsAt(r, c, flags, nRows, nCols)) {
    const part = kid(style, name);
    if (!part) continue;
    const tcStyle = kid(part, 'tcStyle');
    const bdr = kid(tcStyle, 'tcBdr');
    for (const [edge, [outer, inner]] of Object.entries(EDGE_STYLE)) {
      const line = partLine(kid(bdr, region[edge] ? outer : inner), ctx);
      if (line !== undefined) look.edges[edge] = line;
    }
    for (const [edge, tag] of [['tlbr', 'tl2br'], ['bltr', 'tr2bl']]) {
      const line = partLine(kid(bdr, tag), ctx);
      if (line !== undefined) look.edges[edge] = line;
    }
    const fill = partFill(tcStyle, ctx);
    if (fill !== undefined) look.fill = fill;
    const tx = kid(part, 'tcTxStyle');
    if (tx) {
      const b = onOff(tx, 'b');
      const i = onOff(tx, 'i');
      if (b !== undefined) look.text.bold = b;
      if (i !== undefined) look.text.italic = i;
      const fontRef = kid(tx, 'fontRef');
      if (fontRef) {
        const idx = str(fontRef, 'idx', 'minor');
        if (idx === 'major' || idx === 'minor') look.text.face = idx === 'major' ? '+mj-lt' : '+mn-lt';
        const refColour = readColour(fontRef, ctx);
        if (refColour) look.text.colour = refColour;
      }
      const face = str(kid(kid(tx, 'font'), 'latin'), 'typeface');
      if (face) look.text.face = face;
      const colour = readColour(tx, ctx);
      if (colour) look.text.colour = colour;
    }
  }
  return look;
}

// The wider of two lines (null when neither draws).
const wider = (a, b) => {
  if (!a) return b || null;
  if (!b) return a;
  return b.width > a.width ? b : a;
};

/**
 * A graphic frame's table → the table item, or null. `box` is the frame's
 * placed box and `raw` its own (for a group's scaling); `findStyle(id)` the
 * deck's table styles; `styles` the text styles a non-placeholder's words
 * read (lowest first).
 */
export function readTable(tbl, box, raw, { findStyle = () => null, styles = [], ctx }) {
  if (!tbl || !box) return null;
  const kx = raw?.w ? box.w / raw.w : 1;
  const ky = raw?.h ? box.h / raw.h : 1;
  const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => emuAttr(g, 'w', 0) * kx);
  const trs = kids(tbl, 'tr');
  if (!cols.length || !trs.length) return null;
  const rows = trs.map((tr) => emuAttr(tr, 'h', 0) * ky);
  const nRows = rows.length;
  const nCols = cols.length;

  const tblPr = kid(tbl, 'tblPr');
  const flags = Object.fromEntries(['firstRow', 'firstCol', 'lastRow', 'lastCol', 'bandRow', 'bandCol']
    .map((name) => [name, bool(tblPr, name, false)]));
  const style = findStyle(kid(tblPr, 'tableStyleId')?.textContent);
  let background = readFill(tblPr, ctx);
  if (!background) {
    const bg = kid(style, 'tblBg');
    background = bg ? (readFill(bg, ctx) || styleFill(kid(bg, 'fillRef'), ctx)) : null;
  }

  // Every grid slot's cell element (merged-over slots included) and its look.
  const slots = trs.map((tr) => {
    const tcs = kids(tr, 'tc');
    return cols.map((_, c) => tcs[c] || null);
  });
  const lookOf = new Map();
  const look = (r, c) => {
    const key = r * nCols + c;
    if (!lookOf.has(key)) lookOf.set(key, styleAt(style, r, c, flags, nRows, nCols, ctx));
    return lookOf.get(key);
  };
  // A slot's line on one edge: the style's, then the cell's own on top.
  const edgeLine = (r, c, edge) => {
    const tcPr = kid(slots[r][c], 'tcPr');
    const own = kid(tcPr, EDGE_OWN[edge] || (edge === 'tlbr' ? 'lnTlToBr' : 'lnBlToTr'));
    const fromStyle = look(r, c).edges[edge];
    if (!own && fromStyle === undefined) return null;
    return finishLine(fromStyle || {}, own ? readLine(own, ctx) : {});
  };

  // Which cell covers each slot (its origin), for merges.
  const owner = slots.map((row) => row.map(() => null));
  const cells = [];
  for (let r = 0; r < nRows; r += 1) {
    for (let c = 0; c < nCols; c += 1) {
      const tc = slots[r][c];
      if (!tc || owner[r][c] || bool(tc, 'hMerge', false) || bool(tc, 'vMerge', false)) continue;
      // A span reaches only as far as the merged-over cells after it, as in
      // PowerPoint: a span with none of them is a cell of its own.
      let colSpan = 1;
      while (colSpan < num(tc, 'gridSpan', 1) && c + colSpan < nCols && bool(slots[r][c + colSpan], 'hMerge', false)) colSpan += 1;
      let rowSpan = 1;
      while (rowSpan < num(tc, 'rowSpan', 1) && r + rowSpan < nRows && bool(slots[r + rowSpan][c], 'vMerge', false)) rowSpan += 1;
      const id = cells.length;
      for (let rr = r; rr < r + rowSpan; rr += 1) for (let cc = c; cc < c + colSpan; cc += 1) owner[rr][cc] = { id };
      const tcPr = kid(tc, 'tcPr');
      const cellLook = look(r, c);
      const fill = readFill(tcPr, ctx) || cellLook.fill || null;
      const t = cellLook.text;
      const fontRef = { face: t.face || '+mn-lt', colour: t.colour, bold: t.bold, italic: t.italic };
      const text = readTextBody(kid(tc, 'txBody'), { styles, fontRef, ctx });
      if (text) {
        text.insets = {
          l: emuAttr(tcPr, 'marL', 7.2),
          r: emuAttr(tcPr, 'marR', 7.2),
          t: emuAttr(tcPr, 'marT', 3.6),
          b: emuAttr(tcPr, 'marB', 3.6),
        };
        text.anchor = str(tcPr, 'anchor', 't');
        text.anchorCtr = bool(tcPr, 'anchorCtr', false);
        text.vert = str(tcPr, 'vert', 'horz');
        text.autofit = { kind: 'none', scale: 1, lineReduce: 0 };
        text.wrap = true;
        text.columns = { count: 1, gap: 0 };
      }
      cells.push({
        row: r, col: c, rowSpan, colSpan,
        fill: fill && fill.type !== 'none' ? fill : null,
        text,
        tlbr: edgeLine(r, c, 'tlbr'),
        bltr: edgeLine(r, c, 'bltr'),
      });
    }
  }
  // Fill any slot no cell covers (a short row) so its rules still meet.
  const ownerAt = (r, c) => owner[r]?.[c]?.id ?? `${r},${c}`;

  const hLines = [];
  for (let at = 0; at <= nRows; at += 1) {
    for (let c = 0; c < nCols; c += 1) {
      const above = at > 0 ? at - 1 : null;
      const below = at < nRows ? at : null;
      if (above !== null && below !== null && ownerAt(above, c) === ownerAt(below, c)) continue; // inside a merge
      const line = wider(
        above !== null && slots[above][c] ? edgeLine(above, c, 'b') : null,
        below !== null && slots[below][c] ? edgeLine(below, c, 't') : null,
      );
      if (line) hLines.push({ at, col: c, line });
    }
  }
  const vLines = [];
  for (let at = 0; at <= nCols; at += 1) {
    for (let r = 0; r < nRows; r += 1) {
      const left = at > 0 ? at - 1 : null;
      const right = at < nCols ? at : null;
      if (left !== null && right !== null && ownerAt(r, left) === ownerAt(r, right)) continue;
      const line = wider(
        left !== null && slots[r][left] ? edgeLine(r, left, 'r') : null,
        right !== null && slots[r][right] ? edgeLine(r, right, 'l') : null,
      );
      if (line) vLines.push({ at, row: r, line });
    }
  }

  return {
    kind: 'table',
    ...box,
    cols,
    rows,
    background: background && background.type !== 'none' ? background : null,
    cells,
    hLines,
    vLines,
  };
}

/** A graphic frame's table element, or null. */
export const tableOf = (graphicData) => find(graphicData, 'tbl');
