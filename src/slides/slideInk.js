import { kids } from './slideXml.js';

/**
 * Pen ink. PowerPoint saves ink as an InkML part with a picture of it beside
 * it for older readers; the picture is what is drawn (`mc:AlternateContent` takes the Fallback). Only an
 * ink part with no picture is drawn from its strokes, read here:
 *
 *   readInk(doc) → { strokes: [{ points: [[x, y]], colour, width }], bounds: { x, y, w, h } } | null
 *
 * Points and widths are in the ink's own units (`width` from the brush, in
 * the same units as the points); the drawer fits `bounds` to the item's box.
 */

const MAX_POINTS = 200000;

/**
 * One InkML trace → its points' first two channels (X and Y). Handles the
 * format's shorthand: a `'` before a value means "a difference from the last",
 * a `"` "a difference of differences", `!` an ordinary value again — each mode
 * staying on for its channel until changed — and numbers with no space
 * between them when a sign or point starts the next ("3-4" is 3 and −4).
 */
export function parseTrace(text) {
  const points = [];
  const value = [0, 0];
  const velocity = [0, 0];
  const mode = ['!', '!'];
  for (const chunk of String(text || '').split(',')) {
    if (points.length >= MAX_POINTS) break;
    const tokens = chunk.match(/[!'"]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g);
    if (!tokens) continue;
    let channel = 0;
    let pending = null;
    for (const token of tokens) {
      if (token === '!' || token === "'" || token === '"') {
        pending = token;
        continue;
      }
      if (channel < 2) {
        if (pending) mode[channel] = pending;
        const n = Number(token);
        if (mode[channel] === '!') {
          velocity[channel] = n - value[channel];
          value[channel] = n;
        } else if (mode[channel] === "'") {
          velocity[channel] = n;
          value[channel] += n;
        } else {
          velocity[channel] += n;
          value[channel] += velocity[channel];
        }
      }
      pending = null;
      channel += 1;
    }
    if (channel >= 2 && Number.isFinite(value[0]) && Number.isFinite(value[1])) points.push([value[0], value[1]]);
  }
  return points;
}

const brushOf = (brush) => {
  const props = Object.fromEntries(kids(brush, 'brushProperty').map((p) => [p.getAttribute('name'), p.getAttribute('value')]));
  const colour = /^#[0-9a-f]{6}$/i.test(props.color || '') ? props.color.slice(1).toLowerCase() : '000000';
  const width = Number(props.width);
  const transparency = Number(props.transparency);
  return {
    colour,
    alpha: Number.isFinite(transparency) ? Math.max(0, Math.min(1, 1 - transparency / 255)) : 1,
    width: Number.isFinite(width) && width > 0 ? width : null,
  };
};

/** An InkML document → its strokes, or null when it has none. */
export function readInk(doc) {
  const root = doc?.documentElement;
  if (!root || root.localName !== 'ink') return null;
  const brushes = new Map();
  for (const brush of root.getElementsByTagNameNS('*', 'brush')) {
    const id = brush.getAttributeNS('http://www.w3.org/XML/1998/namespace', 'id') || brush.getAttribute('xml:id');
    if (id) brushes.set(`#${id}`, brushOf(brush));
  }
  // The ink's units: its X channel's resolution (units per centimetre, say),
  // which the brush's width (in centimetres) is multiplied up by.
  let perUnit = 1;
  for (const prop of root.getElementsByTagNameNS('*', 'channelProperty')) {
    if (prop.getAttribute('channel') === 'X' && prop.getAttribute('name') === 'resolution') {
      const n = Number(prop.getAttribute('value'));
      if (Number.isFinite(n) && n > 0) perUnit = n;
    }
  }
  const strokes = [];
  let total = 0;
  for (const trace of root.getElementsByTagNameNS('*', 'trace')) {
    if (total >= MAX_POINTS) break;
    const points = parseTrace(trace.textContent);
    if (!points.length) continue;
    total += points.length;
    const brush = brushes.get(trace.getAttribute('brushRef')) || { colour: '000000', alpha: 1, width: null };
    strokes.push({ points, colour: brush.colour, alpha: brush.alpha, width: brush.width ? brush.width * perUnit : null });
  }
  if (!strokes.length) return null;
  let x0 = Infinity;
  let y0 = Infinity;
  let x1 = -Infinity;
  let y1 = -Infinity;
  for (const { points } of strokes) {
    for (const [x, y] of points) {
      x0 = Math.min(x0, x);
      y0 = Math.min(y0, y);
      x1 = Math.max(x1, x);
      y1 = Math.max(y1, y);
    }
  }
  return { strokes, bounds: { x: x0, y: y0, w: x1 - x0, h: y1 - y0 } };
}

/** The ink part a `p14:contentPart` names (through the slide's links), or null. */
export function inkPartOf(contentPart, rels) {
  const id = contentPart?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')
    || contentPart?.getAttribute('r:id');
  const rel = id ? rels?.get(id) : null;
  return rel && !rel.external ? rel.target : null;
}
