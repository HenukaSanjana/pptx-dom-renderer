// Evaluates an Office (ECMA-376 DrawingML) preset shape definition at a size.
// Pure and data-free: the definitions are generated into
// `./data/officePresetGeometry.js`, and the generator runs this same code
// under plain Node to check every one of them, so the drawer and the
// generator can never read a definition differently.
//
// A definition is { av, gd, p, t? }:
//   av / gd  — [name, formula] guides, evaluated in order. Formulas are the
//              standard's 17 operators over numbers and earlier names; angles
//              are in 60000ths of a degree.
//   p        — paths: { w?, h?, nf?, ns?, fm?, c: [[op, ...args]] }. `w`/`h`
//              give a path its own coordinate space; `nf` = no fill (a line
//              on top), `ns` = no stroke (an area only), `fm` its shading
//              (darken, darkenLess, lighten, lightenLess), drawn over its fill
//              colour. Ops: M, L, Q, C, A (arcTo: wR, hR, stAng, swAng from
//              the current point), Z.
//   t        — the text box [l, t, r, b], names or numbers.
//
// Corners and tips are sized from the box's SHORT side, as in Office, so a
// shape stretched wide keeps its points instead of smearing them — which is why
// this evaluates at the real width and height rather than scaling a picture.

const DEG = Math.PI / 180 / 60000;
const ARC_STEP = Math.PI / 12; // sampling: 15° of arc
const CURVE_STEPS = 12;

const makeEnv = (w, h) => {
  const env = Object.create(null);
  const ss = Math.min(w, h);
  Object.assign(env, {
    w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss, ls: Math.max(w, h),
    cd2: 10800000, cd4: 5400000, cd8: 2700000,
    '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000,
  });
  [2, 3, 4, 5, 6, 8, 10, 12, 32].forEach((n) => { env[`wd${n}`] = w / n; env[`hd${n}`] = h / n; });
  [2, 4, 6, 8, 16, 32].forEach((n) => { env[`ssd${n}`] = ss / n; });
  return env;
};

const valueOf = (env, token) => {
  if (typeof token === 'number') return token;
  if (token in env) return env[token];
  const n = Number(token);
  if (token === '' || Number.isNaN(n)) throw new Error(`unknown name ${token}`);
  return n;
};

const formula = (env, text) => {
  const p = String(text).trim().split(/\s+/);
  const a = (i) => valueOf(env, p[i]);
  switch (p[0]) {
    case 'val': return a(1);
    case '*/': return (a(1) * a(2)) / a(3);
    case '+-': return a(1) + a(2) - a(3);
    case '+/': return (a(1) + a(2)) / a(3);
    case '?:': return a(1) > 0 ? a(2) : a(3);
    case 'abs': return Math.abs(a(1));
    case 'at2': return Math.atan2(a(2), a(1)) / DEG;
    case 'cat2': return a(1) * Math.cos(Math.atan2(a(3), a(2)));
    case 'sat2': return a(1) * Math.sin(Math.atan2(a(3), a(2)));
    case 'cos': return a(1) * Math.cos(a(2) * DEG);
    case 'sin': return a(1) * Math.sin(a(2) * DEG);
    case 'tan': return a(1) * Math.tan(a(2) * DEG);
    case 'max': return Math.max(a(1), a(2));
    case 'min': return Math.min(a(1), a(2));
    case 'mod': return Math.sqrt(a(1) * a(1) + a(2) * a(2) + a(3) * a(3));
    case 'pin': return a(2) < a(1) ? a(1) : (a(2) > a(3) ? a(3) : a(2));
    case 'sqrt': return Math.sqrt(a(1));
    default: throw new Error(`unknown operator ${p[0]}`);
  }
};

const bezierPoint = (pts, t) => {
  let q = pts;
  while (q.length > 1) {
    const next = [];
    for (let i = 0; i < q.length - 1; i += 1) {
      next.push([q[i][0] + (q[i + 1][0] - q[i][0]) * t, q[i][1] + (q[i + 1][1] - q[i][1]) * t]);
    }
    q = next;
  }
  return q[0];
};

/**
 * The definition evaluated at w × h: every path as absolute commands plus its
 * sampled parts (one polyline per subpath), and the bounds of all of it.
 *   cmds: ['M', x, y] | ['L', x, y] | ['Q', x1, y1, x, y]
 *       | ['C', x1, y1, x2, y2, x, y] | ['A', rx, ry, sweep, x, y] | ['Z']
 * An arc is split into pieces of at most a quarter turn, so each one is a
 * plain SVG arc with no large-arc ambiguity.
 *
 * Options: `adjust` — a file's own handle values by name (`{ adj: 25000 }`),
 * in place of the defaults; `min` — the smallest side evaluated (default 1;
 * a slide's flat line is 0 high, so the drawer passes 0.01);
 * `fine` — sample arcs every degree and curves in 64 steps (WordArt's letters
 * turn along the samples, so 15° steps would show); `plainAngles` — an arc's
 * angles are the ellipse's own (its parameter), as PowerPoint reads them in
 * WordArt's bends, not where a point sits.
 * With a `t`, the result also has `text`: { l, t, r, b }.
 */
export const evaluatePreset = (def, width, height, { adjust = null, min = 1, fine = false, plainAngles = false } = {}) => {
  const arcStep = fine ? Math.PI / 180 : ARC_STEP;
  const curveSteps = fine ? 64 : CURVE_STEPS;
  const w = Math.max(width, min);
  const h = Math.max(height, min);
  const env = makeEnv(w, h);
  (def.av || []).forEach(([name, text]) => {
    env[name] = adjust && Number.isFinite(adjust[name]) ? adjust[name] : formula(env, text);
  });
  (def.gd || []).forEach(([name, text]) => { env[name] = formula(env, text); });

  const bounds = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity };
  const grow = ([x, y]) => {
    if (x < bounds.x0) bounds.x0 = x;
    if (x > bounds.x1) bounds.x1 = x;
    if (y < bounds.y0) bounds.y0 = y;
    if (y > bounds.y1) bounds.y1 = y;
  };

  const paths = (def.p || []).map((path) => {
    const sx = path.w ? w / path.w : 1;
    const sy = path.h ? h / path.h : 1;
    const X = (token) => valueOf(env, token) * sx;
    const Y = (token) => valueOf(env, token) * sy;
    const cmds = [];
    const parts = [];
    let part = null;
    let cur = [0, 0];
    let start = [0, 0];
    const add = (pt) => {
      if (!part) { part = { points: [cur], closed: false }; parts.push(part); }
      part.points.push(pt);
      grow(pt);
    };
    path.c.forEach(([op, ...args]) => {
      if (op === 'M') {
        cur = [X(args[0]), Y(args[1])];
        start = cur;
        part = { points: [cur], closed: false };
        parts.push(part);
        grow(cur);
        cmds.push(['M', ...cur]);
      } else if (op === 'L') {
        const pt = [X(args[0]), Y(args[1])];
        add(pt);
        cmds.push(['L', ...pt]);
        cur = pt;
      } else if (op === 'Q' || op === 'C') {
        const pts = [];
        for (let i = 0; i < args.length; i += 2) pts.push([X(args[i]), Y(args[i + 1])]);
        const all = [cur, ...pts];
        for (let k = 1; k <= curveSteps; k += 1) add(bezierPoint(all, k / curveSteps));
        cmds.push([op, ...pts.flat()]);
        cur = pts[pts.length - 1];
      } else if (op === 'A') {
        const rx = Math.abs(X(args[0]));
        const ry = Math.abs(Y(args[1]));
        const st = valueOf(env, args[2]) * DEG;
        const sw = valueOf(env, args[3]) * DEG;
        // The standard's angles are where a point SITS on the ellipse, not the
        // parameter, so each is taken through the ellipse's own proportions —
        // in the path's own space, before it is stretched to the box.
        const wR = Math.abs(valueOf(env, args[0]));
        const hR = Math.abs(valueOf(env, args[1]));
        const sits = (angle) => Math.atan2(wR * Math.sin(angle), hR * Math.cos(angle));
        const param = plainAngles ? (angle) => angle : sits;
        // The pen stands where the definition put it — at the point that
        // sits at the start angle — which fixes the ellipse's middle; with
        // plain angles the arc then starts from the middle, not the pen.
        const t0 = sits(st);
        const cx = cur[0] - rx * Math.cos(t0);
        const cy = cur[1] - ry * Math.sin(t0);
        const at = (angle) => {
          const t = param(angle);
          return [cx + rx * Math.cos(t), cy + ry * Math.sin(t)];
        };
        if (plainAngles && part && part.points.length === 1) {
          cur = at(st);
          part.points[0] = cur;
          grow(cur);
        }
        const pieces = Math.max(1, Math.ceil(Math.abs(sw) / (Math.PI / 2) - 1e-9));
        for (let s = 1; s <= pieces; s += 1) {
          const from = st + (sw * (s - 1)) / pieces;
          const to = st + (sw * s) / pieces;
          const steps = Math.max(2, Math.ceil(Math.abs(to - from) / arcStep));
          for (let k = 1; k <= steps; k += 1) add(at(from + ((to - from) * k) / steps));
          const end = at(to);
          if (rx < 1e-6 || ry < 1e-6) cmds.push(['L', ...end]);
          else cmds.push(['A', rx, ry, sw > 0 ? 1 : 0, ...end]);
          cur = end;
        }
      } else if (op === 'Z') {
        if (part) part.closed = true;
        part = null;
        cmds.push(['Z']);
        cur = start;
      }
    });
    return { stroked: !path.ns, filled: !path.nf, cmds, parts, ...(path.fm ? { shade: path.fm } : {}) };
  });

  if (!Number.isFinite(bounds.x0)) Object.assign(bounds, { x0: 0, y0: 0, x1: w, y1: h });
  if (!def.t) return { paths, bounds };
  const [l, t, r, b] = def.t.map((token) => valueOf(env, token));
  return { paths, bounds, text: { l, t, r, b } };
};
