import { kid, kids, num, str } from './slideXml.js';

/**
 * SmartArt with no saved drawing.
 * A SmartArt is drawn from the drawing PowerPoint saves beside it (read in
 * slideModel.js like any shapes); a file with none — LibreOffice's, some
 * older ones — shows its words as a plain list: every
 * point that holds words, in the diagram's own order, indented by how deep it
 * sits, bulleted — a point's later lines under its bullet, with none of their
 * own. The list is one ordinary text body (`a:txBody`) so it reads,
 * styles and draws like any shape's words; the file's runs are copied in as
 * they are.
 */
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WORD_POINTS = new Set(['node', 'asst']);
const LEVEL_STEP = 342900; // ⅜ inch, in EMUs
const MAX_LEVEL = 8;

// The points in the diagram's order: each point's children (its `parOf`
// links, by `srcOrd`), depth first from the document point.
function orderedPoints(dataRoot) {
  const pts = kids(kid(dataRoot, 'ptLst'), 'pt');
  const byId = new Map(pts.map((pt) => [str(pt, 'modelId', ''), pt]));
  const children = new Map();
  for (const cxn of kids(kid(dataRoot, 'cxnLst'), 'cxn')) {
    if (str(cxn, 'type', 'parOf') !== 'parOf') continue;
    const src = str(cxn, 'srcId', '');
    if (!children.has(src)) children.set(src, []);
    children.get(src).push({ id: str(cxn, 'destId', ''), ord: num(cxn, 'srcOrd', 0) });
  }
  const out = [];
  const seen = new Set();
  const visit = (id, depth) => {
    if (seen.has(id)) return;
    seen.add(id);
    const pt = byId.get(id);
    if (pt && WORD_POINTS.has(str(pt, 'type', 'node'))) out.push({ pt, depth });
    const next = (children.get(id) || []).slice().sort((a, b) => a.ord - b.ord);
    const childDepth = pt && WORD_POINTS.has(str(pt, 'type', 'node')) ? depth + 1 : depth;
    for (const child of next) visit(child.id, childDepth);
  };
  const doc = pts.find((pt) => str(pt, 'type') === 'doc');
  if (doc) visit(str(doc, 'modelId', ''), 0);
  // Points no link reaches still show, at the top level.
  for (const pt of pts) visit(str(pt, 'modelId', ''), 0);
  return out;
}

const hasWords = (p) => kids(p, 'r').some((r) => (kid(r, 't')?.textContent || '').trim())
  || kids(p, 'fld').some((f) => (kid(f, 't')?.textContent || '').trim());

/**
 * A SmartArt data part's words as one bulleted text body, or null when it has
 * none. The body's elements are new (made in the data part's document); the
 * part itself is left as it is.
 */
export function diagramListBody(dataRoot) {
  if (!dataRoot) return null;
  const doc = dataRoot.ownerDocument;
  const el = (name, attrs = {}) => {
    const node = doc.createElementNS(A, `a:${name}`);
    for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, String(v));
    return node;
  };
  const body = el('txBody');
  body.append(el('bodyPr', { wrap: 'square', anchor: 'ctr' }), el('lstStyle'));
  let any = false;
  for (const { pt, depth } of orderedPoints(dataRoot)) {
    let first = true;
    for (const para of kids(kid(pt, 't'), 'p')) {
      if (!hasWords(para)) continue;
      const level = Math.min(depth, MAX_LEVEL);
      const p = el('p');
      // A point's later lines go on under its bullet, with none of their own.
      const pPr = first
        ? el('pPr', { lvl: level, marL: LEVEL_STEP * (level + 1), indent: -LEVEL_STEP, algn: 'l' })
        : el('pPr', { lvl: level, marL: LEVEL_STEP * (level + 1), indent: 0, algn: 'l' });
      pPr.append(...(first ? [el('buFont', { typeface: 'Arial' }), el('buChar', { char: '•' })] : [el('buNone')]));
      first = false;
      p.append(pPr);
      for (const child of para.children) if (child.localName !== 'pPr') p.append(child.cloneNode(true));
      body.append(p);
      any = true;
    }
  }
  return any ? body : null;
}
