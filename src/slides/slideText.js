import { runLink } from '../pptxDeck.js';
import { readColour, schemeColour } from './slideColour.js';
import { readEffectList } from './slideEffects.js';
import { blipMedia, finishLine, readFill, readLine } from './slideFill.js';
import { listCounter, numberLabel } from './slideNumbering.js';
import { equationsIn, ommlLatex, ommlText } from './ommlLatex.js';
import { readTextWarp } from './textWarp.js';
import { splitScripts } from './slideScripts.js';
import { themeFace } from './slideTheme.js';
import { bool, emuAttr, kid, kids, num, shareAttr, str } from './slideXml.js';

/**
 * A shape's words, every setting resolved
 * through the layers a slide's text inherits from — lowest first:
 *
 *   the master's text style (title / body / other) or the deck's default
 *   → the master placeholder's list style → the layout placeholder's
 *   → the shape style's font (`fontRef`) → the shape's own list style
 *   → the paragraph → the run.
 *
 *   body: { insets: { l, t, r, b }, anchor: 't'|'ctr'|'b', anchorCtr, wrap,
 *           vert, rot, upright, columns: { count, gap },
 *           autofit: { kind: 'norm'|'shape'|'none', scale, lineReduce },
 *           warp: null | { prst, adjust } (WordArt's bend, textWarp.js),
 *           paras: [para], media: [path] }
 *   para: { level, align, marL, indent, rtl, lineSpacing, before, after,
 *           endSize, bullet, tabs: [{ pos, align }], defTab, runs: [run] }
 *         spacing: { pct } (1 = single) or { pts }
 *         bullet: null | { kind: 'char', text } | { kind: 'number', text }
 *               | { kind: 'picture', media } — each with `size` (points),
 *                 `fonts` and `colour`
 *   run:  { kind: 'text', text, size, bold, italic, underline, strike,
 *           colour, fill, outline, highlight, shadow, spacing, kern, baseline, caps,
 *           fonts, script, lang, link }
 *       | { kind: 'br', size }
 *       | { kind: 'math', latex, display, text, …the text run's look… }
 *         (an equation, ommlLatex.js; `text` its plain words)
 *         underline: false | 'sng'|'dbl'|'heavy'|'dotted'|… (the file's
 *         word), with `underlineColour`; strike: false | 'sngStrike' |
 *         'dblStrike'; fill: a gradient's fill (else null — `colour` is the
 *         solid one); outline: a line or null; spacing: letter spacing in
 *         points; baseline: a share of the size (0.3 = superscript); caps:
 *         'none'|'all'|'small'; script: 'ea' | 'cs' for a piece in an
 *         East Asian or complex script (absent: Latin) — a run is split
 *         where its script changes, each piece with its own face filled in
 *         from the theme's per-script faces; lang: the file's language tag.
 *
 * Sizes in points; `fonts` = { latin, ea, cs } face names (theme references
 * resolved). Null for a shape with no words.
 */

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
// Office 2010's drawing additions: `a14:m` holds an equation.
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
const DEFAULT_SIZE = 18;
const LEVELS = 9;
const DEFAULT_TAB = 72; // 1 inch
const ALIGN = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify', justLow: 'justify', thaiDist: 'justify' };
const TAB_ALIGN = { l: 'left', ctr: 'center', r: 'right', dec: 'decimal' };

// Highest-priority first: the first source that says something wins.
const firstOf = (sources, read) => {
  for (const source of sources) {
    if (!source) continue;
    const value = read(source);
    if (value !== undefined) return value;
  }
  return undefined;
};

const spacing = (el) => {
  if (!el) return undefined;
  const pct = kid(el, 'spcPct');
  if (pct) return { pct: num(pct, 'val', 100000) / 100000 };
  const pts = kid(el, 'spcPts');
  if (pts) return { pts: num(pts, 'val', 0) / 100 };
  return undefined;
};

// A level's paragraph settings from each list style, highest first.
function levelSources(styles, level) {
  const out = [];
  for (let i = styles.length - 1; i >= 0; i -= 1) {
    const style = styles[i];
    if (!style) continue;
    out.push(kid(style, `lvl${level + 1}pPr`));
    out.push(kid(style, 'defPPr'));
  }
  return out.filter(Boolean);
}

function readRunProps(sources, ctx) {
  // sources: highest first; each an `rPr`-like element or { fontRef }.
  const el = (s) => (s.fontRef ? null : s);
  const attr = (read) => firstOf(sources, (s) => (el(s) ? read(s) : undefined));
  const fillOf = (s) => {
    if (s.fontRef) return s.fontRef.colour ? { type: 'solid', colour: s.fontRef.colour } : undefined;
    return readFill(s, ctx) || undefined;
  };
  const face = (tag) => firstOf(sources, (s) => {
    if (s.fontRef) return tag === 'latin' ? s.fontRef.face : undefined;
    const value = str(kid(s, tag), 'typeface');
    return value ? value : undefined;
  });
  const latinRef = face('latin') ?? '+mn-lt';
  const eaRef = face('ea');
  const csRef = face('cs');
  const size = attr((s) => num(s, 'sz'));
  const fill = firstOf(sources, fillOf) ?? null;
  let colour = null;
  if (fill?.type === 'solid') colour = fill.colour;
  else if (fill?.type === 'gradient') colour = fill.stops[0]?.colour ?? null;
  const ln = attr((s) => kid(s, 'ln') || undefined);
  const highlight = attr((s) => {
    const h = kid(s, 'highlight');
    return h ? readColour(h, ctx) : undefined;
  });
  const underline = attr((s) => str(s, 'u')) ?? 'none';
  // The underline's own colour: `uFill`, or the text's (`uFillTx`).
  const underlineColour = attr((s) => {
    if (kid(s, 'uFillTx')) return null;
    const uFill = kid(s, 'uFill');
    if (!uFill) return undefined;
    const f = readFill(uFill, ctx);
    return f?.type === 'solid' ? f.colour : null;
  }) ?? null;
  const strike = attr((s) => str(s, 'strike')) ?? 'noStrike';
  const spc = attr((s) => num(s, 'spc'));
  const kern = attr((s) => num(s, 'kern'));
  const baseline = attr((s) => num(s, 'baseline'));
  return {
    size: size !== undefined ? size / 100 : DEFAULT_SIZE,
    // A table style's text can be bold or italic too (`fontRef.bold`).
    bold: firstOf(sources, (s) => (s.fontRef ? s.fontRef.bold : bool(s, 'b'))) ?? false,
    italic: firstOf(sources, (s) => (s.fontRef ? s.fontRef.italic : bool(s, 'i'))) ?? false,
    underline: underline === 'none' ? false : underline,
    underlineColour,
    strike: strike === 'noStrike' ? false : strike,
    colour,
    fill: fill?.type === 'gradient' ? fill : null,
    noFill: fill?.type === 'none',
    outline: ln ? finishLine(readLine(ln, ctx)) : null,
    highlight: highlight ?? null,
    // The words' own shadow (an effect list on the run's settings).
    shadow: attr((s) => {
      const list = kid(s, 'effectLst');
      return list ? (readEffectList(list, ctx)?.outer ?? null) : undefined;
    }) ?? null,
    spacing: spc !== undefined ? spc / 100 : 0,
    // Kerning from this size up (omitted: every size).
    kern: kern !== undefined ? kern / 100 : 0,
    baseline: baseline !== undefined ? baseline / 100000 : 0,
    caps: attr((s) => str(s, 'cap')) ?? 'none',
    fonts: {
      latin: themeFace(latinRef, ctx.theme.fonts),
      ea: themeFace(eaRef ?? '', ctx.theme.fonts),
      cs: themeFace(csRef ?? '', ctx.theme.fonts),
    },
    langs: [attr((s) => str(s, 'lang')), attr((s) => str(s, 'altLang'))].filter(Boolean),
    // The theme's per-script faces for an empty East Asian / complex face:
    // the heading set's when the run's face names it, else the body's.
    scriptFaces: { ea: scriptFacesOf(eaRef, latinRef, ctx), cs: scriptFacesOf(csRef, latinRef, ctx) },
  };
}

const themeSetOf = (ref) => /^\+(mj|mn)-/.exec(String(ref || ''))?.[1] ?? null;
function scriptFacesOf(ref, latinRef, ctx) {
  if (ref && !themeSetOf(ref)) return {}; // a face of its own
  const set = themeSetOf(ref) ?? themeSetOf(latinRef) ?? 'mn';
  return (set === 'mj' ? ctx.theme.fonts.major : ctx.theme.fonts.minor)?.scripts || {};
}

// A run → its pieces by script, each with its own faces.
function scriptPieces(text, props) {
  const { langs, scriptFaces, ...rest } = props;
  const lang = langs[0] ? { lang: langs[0] } : {};
  return splitScripts(text, langs).map((piece) => {
    if (piece.kind === 'latin') return { kind: 'text', text: piece.text, ...rest, ...lang };
    const own = rest.fonts[piece.kind];
    const fonts = own ? rest.fonts : { ...rest.fonts, [piece.kind]: scriptFaces[piece.kind][piece.script] || '' };
    return { kind: 'text', text: piece.text, ...rest, fonts, script: piece.kind, ...lang };
  });
}

const BULLET_KINDS = ['buNone', 'buChar', 'buAutoNum', 'buBlip'];

// The paragraph's bullet as the file says it — before it is numbered or sized.
function readBulletSource(pSources, ctx) {
  const pick = (read) => firstOf(pSources, read);
  const type = pick((s) => BULLET_KINDS.map((k) => kid(s, k)).find(Boolean) || undefined);
  if (!type || type.localName === 'buNone') return null;
  const font = pick((s) => {
    if (kid(s, 'buFontTx')) return null;
    const face = str(kid(s, 'buFont'), 'typeface');
    return face || undefined;
  }) ?? null;
  const colour = pick((s) => {
    if (kid(s, 'buClrTx')) return null;
    const c = kid(s, 'buClr');
    return c ? readColour(c, ctx) : undefined;
  }) ?? null;
  const size = pick((s) => {
    if (kid(s, 'buSzTx')) return { pct: 1 };
    const pct = kid(s, 'buSzPct');
    if (pct) return { pct: shareAttr(pct, 'val', 1) };
    const pts = kid(s, 'buSzPts');
    if (pts) return { pts: num(pts, 'val', 0) / 100 };
    return undefined;
  }) ?? { pct: 1 };
  const base = { font, colour, size };
  switch (type.localName) {
    case 'buChar': return { ...base, kind: 'char', text: str(type, 'char', '•') };
    case 'buAutoNum': return { ...base, kind: 'number', type: str(type, 'type', 'arabicPeriod'), startAt: num(type, 'startAt', 1) };
    default: return { ...base, kind: 'picture', media: blipMedia(kid(type, 'blip'), ctx.rels) };
  }
}

/**
 * The body settings, from the `bodyPr`s (lowest first) — an inset or anchor
 * the slide leaves out comes from its layout, then its master.
 */
export function readBodyProps(bodyPrs) {
  const sources = bodyPrs.filter(Boolean).reverse();
  const pick = (read) => firstOf(sources, read);
  const autofitEl = pick((b) => kid(b, 'normAutofit') || kid(b, 'spAutoFit') || kid(b, 'noAutofit') || undefined);
  const autofit = { kind: 'none', scale: 1, lineReduce: 0 };
  if (autofitEl?.localName === 'normAutofit') {
    Object.assign(autofit, {
      kind: 'norm',
      scale: (num(autofitEl, 'fontScale', 100000)) / 100000,
      lineReduce: (num(autofitEl, 'lnSpcReduction', 0)) / 100000,
    });
  } else if (autofitEl?.localName === 'spAutoFit') {
    autofit.kind = 'shape';
  }
  return {
    insets: {
      l: pick((b) => emuAttr(b, 'lIns')) ?? 7.2,
      t: pick((b) => emuAttr(b, 'tIns')) ?? 3.6,
      r: pick((b) => emuAttr(b, 'rIns')) ?? 7.2,
      b: pick((b) => emuAttr(b, 'bIns')) ?? 3.6,
    },
    anchor: pick((b) => str(b, 'anchor')) ?? 't',
    anchorCtr: pick((b) => bool(b, 'anchorCtr')) ?? false,
    wrap: (pick((b) => str(b, 'wrap')) ?? 'square') !== 'none',
    vert: pick((b) => str(b, 'vert')) ?? 'horz',
    rot: (pick((b) => num(b, 'rot')) ?? 0) / 60000,
    upright: pick((b) => bool(b, 'upright')) ?? false,
    columns: { count: pick((b) => num(b, 'numCol')) ?? 1, gap: pick((b) => emuAttr(b, 'spcCol')) ?? 0 },
    autofit,
    // WordArt's bend (textWarp.js); a slide's "none" stands over its layout's.
    warp: pick((b) => {
      const el = kid(b, 'prstTxWarp');
      return el ? readTextWarp(el) : undefined;
    }) ?? null,
  };
}

const runText = (run) => kid(run, 't')?.textContent ?? '';

// A bullet made ready to draw: its text (a number counted), size and look.
function finishBullet(source, number, first) {
  if (!source) return null;
  const size = source.size.pts !== undefined ? source.size.pts : first.size * source.size.pct;
  const fonts = source.font ? { latin: source.font, ea: '', cs: '' } : first.fonts;
  const base = { size, fonts, colour: source.colour || first.colour, bold: source.font ? false : first.bold, italic: false };
  if (source.kind === 'number') return { ...base, kind: 'number', text: number.label };
  if (source.kind === 'char') return { ...base, kind: 'char', text: source.text };
  return source.media ? { ...base, kind: 'picture', media: source.media } : null;
}

// Whether a link keeps its run's own colour (PowerPoint's "use the text's
// colour"), not the theme's link colour.
const HLINK_COLOUR = 'http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor';
const keepsColour = (rPr) => [...rPr.getElementsByTagNameNS(HLINK_COLOUR, 'hlinkClr')].some((el) => el.getAttribute('val') === 'tx');

/**
 * A `txBody` → its body, or null when it has no words. `opts`: `{ styles:
 * [lstStyle…] lowest first, bodyPrs: [bodyPr…] lowest first, fontRef: { face,
 * colour } | null, ctx }` — `ctx` the colour context plus `theme`, `rels`,
 * `slide: { index, count, slideIndexOf }` and `slideNumber`.
 */
export function readTextBody(txBody, { styles = [], bodyPrs = [], fontRef = null, ctx }) {
  const paras = kids(txBody, 'p');
  if (!paras.length) return null;
  const own = kid(txBody, 'lstStyle');
  const lists = [...styles, own];
  const hlink = schemeColour('hlink', ctx);
  const counter = listCounter();
  const media = [];
  let words = false;

  const out = paras.map((p) => {
    const pPr = kid(p, 'pPr');
    const level = Math.min(LEVELS - 1, Math.max(0, num(pPr, 'lvl', 0)));
    const pSources = [pPr, ...levelSources(lists, level)].filter(Boolean);
    // The shape style's font sits under the shape's own list style.
    const defRPr = (s) => kid(s, 'defRPr');
    const base = (fontRef
      ? [defRPr(pPr), ...levelSources([own], level).map(defRPr), { fontRef }, ...levelSources(styles, level).map(defRPr)]
      : pSources.map(defRPr)
    ).filter(Boolean);
    const pick = (read) => firstOf(pSources, read);

    const runs = [];
    for (const child of p.children) {
      const name = child.localName;
      if (name === 'br') {
        runs.push({ kind: 'br', size: readRunProps([kid(child, 'rPr'), ...base].filter(Boolean), ctx).size });
      } else if (name === 'r' || name === 'fld') {
        const rPr = kid(child, 'rPr');
        let text = runText(child);
        if (name === 'fld' && str(child, 'type') === 'slidenum' && ctx.slideNumber) text = String(ctx.slideNumber);
        if (!text) continue;
        const props = readRunProps([rPr, ...base].filter(Boolean), ctx);
        const link = rPr && ctx.slide ? runLink(rPr, ctx.rels, ctx.slide) : null;
        const linkLook = link && {
          link, underline: props.underline || 'sng', ...(hlink && !keepsColour(rPr) ? { colour: hlink, fill: null } : null),
        };
        for (const piece of scriptPieces(text, props)) runs.push(link ? { ...piece, ...linkLook } : piece);
      } else if (name === 'm' && child.namespaceURI === A14) {
        // An equation: drawn as maths, its look from its first run — or its
        // words when it can't be read.
        for (const eq of equationsIn(child)) {
          const props = readRunProps([eq.getElementsByTagNameNS(A_NS, 'rPr')[0], ...base].filter(Boolean), ctx);
          const words = ommlText(eq);
          const latex = ommlLatex(eq);
          if (latex) runs.push({ ...props, kind: 'math', latex, display: eq.localName === 'oMathPara', text: words });
          else if (words) runs.push(...scriptPieces(words, props));
        }
      }
    }
    const end = readRunProps([kid(p, 'endParaRPr'), ...base].filter(Boolean), ctx);
    const hasWords = runs.some((r) => (r.kind === 'text' || r.kind === 'math') && r.text.trim());
    if (hasWords) words = true;

    // A bullet only on a line with words; numbers count line by line.
    let bullet = null;
    if (runs.some((r) => r.kind === 'text' || r.kind === 'math')) {
      const source = readBulletSource(pSources, ctx);
      const n = counter.next(level, source?.kind === 'number' ? source : null);
      const first = runs.find((r) => r.kind === 'text' || r.kind === 'math');
      bullet = finishBullet(source, n !== null ? { label: numberLabel(source.type, n) } : null, first);
      if (bullet?.kind === 'picture') media.push(bullet.media);
    }

    const tabList = pick((s) => kid(s, 'tabLst') || undefined);
    return {
      level,
      align: ALIGN[pick((s) => str(s, 'algn'))] || 'left',
      marL: pick((s) => emuAttr(s, 'marL')) ?? 0,
      indent: pick((s) => emuAttr(s, 'indent')) ?? 0,
      rtl: pick((s) => bool(s, 'rtl')) ?? false,
      lineSpacing: pick((s) => spacing(kid(s, 'lnSpc'))) ?? { pct: 1 },
      before: pick((s) => spacing(kid(s, 'spcBef'))) ?? { pts: 0 },
      after: pick((s) => spacing(kid(s, 'spcAft'))) ?? { pts: 0 },
      endSize: end.size,
      bullet,
      tabs: tabList ? kids(tabList, 'tab').map((t) => ({ pos: emuAttr(t, 'pos', 0), align: TAB_ALIGN[str(t, 'algn', 'l')] || 'left' }))
        .sort((a, b) => a.pos - b.pos) : [],
      defTab: pick((s) => emuAttr(s, 'defTabSz')) || DEFAULT_TAB,
      runs,
    };
  });
  if (!words) return null;
  return { ...readBodyProps([...bodyPrs, kid(txBody, 'bodyPr')]), paras: out, media };
}
