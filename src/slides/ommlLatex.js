/**
 * Office maths (OMML, `m:oMath`) → LaTeX for KaTeX: an equation made with
 * Insert → Equation is drawn as real maths. Pure.
 *
 * Read: runs (with plain, bold, script, double-struck and fraktur letters),
 * fractions (stacked, slanted, inline, no bar), super- and subscripts (before
 * the base too), roots, big operators (sums, integrals, products, unions, …
 * with their limits above and below or beside), brackets of every kind with
 * their separators, functions (sin, log, lim, …), limits under and over,
 * accents, bars, braces, boxes, equation arrays and matrices.
 *
 * Anything else makes the whole equation unreadable (null): the slide then
 * shows the picture PowerPoint saved beside it, or failing that its words
 * (`ommlText`).
 */

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

// Office's maths letters (𝑎, 𝜋, …) are styled forms of plain ones.
const GREEK = {
  α: 'alpha', β: 'beta', γ: 'gamma', δ: 'delta', ε: 'varepsilon', ϵ: 'epsilon', ζ: 'zeta', η: 'eta', θ: 'theta',
  ϑ: 'vartheta', ι: 'iota', κ: 'kappa', λ: 'lambda', μ: 'mu', ν: 'nu', ξ: 'xi', π: 'pi', ϖ: 'varpi', ρ: 'rho',
  ϱ: 'varrho', σ: 'sigma', ς: 'varsigma', τ: 'tau', υ: 'upsilon', φ: 'varphi', ϕ: 'phi', χ: 'chi', ψ: 'psi', ω: 'omega',
  Γ: 'Gamma', Δ: 'Delta', Θ: 'Theta', Λ: 'Lambda', Ξ: 'Xi', Π: 'Pi', Σ: 'Sigma', Υ: 'Upsilon', Φ: 'Phi', Ψ: 'Psi', Ω: 'Omega',
};
const SYMBOLS = {
  '×': '\\times', '÷': '\\div', '·': '\\cdot', '⋅': '\\cdot', '∙': '\\cdot', '±': '\\pm', '∓': '\\mp', '−': '-',
  '≤': '\\le', '≥': '\\ge', '≠': '\\ne', '≈': '\\approx', '≡': '\\equiv', '∼': '\\sim', '≅': '\\cong', '∝': '\\propto',
  '≪': '\\ll', '≫': '\\gg', '∞': '\\infty', '∂': '\\partial', '∇': '\\nabla', '∀': '\\forall', '∃': '\\exists',
  '∄': '\\nexists', '∈': '\\in', '∉': '\\notin', '∋': '\\ni', '⊂': '\\subset', '⊃': '\\supset', '⊆': '\\subseteq',
  '⊇': '\\supseteq', '∪': '\\cup', '∩': '\\cap', '∅': '\\emptyset', '∧': '\\wedge', '∨': '\\vee', '¬': '\\neg',
  '→': '\\to', '←': '\\leftarrow', '↔': '\\leftrightarrow', '⇒': '\\Rightarrow', '⇐': '\\Leftarrow',
  '⇔': '\\Leftrightarrow', '↦': '\\mapsto', '↑': '\\uparrow', '↓': '\\downarrow', '…': '\\ldots', '⋯': '\\cdots',
  '⋮': '\\vdots', '⋱': '\\ddots', '°': '^{\\circ}', '∘': '\\circ', '∠': '\\angle', '△': '\\triangle', '⊥': '\\perp',
  '∥': '\\parallel', '∣': '\\mid', '√': '\\surd', 'ℏ': '\\hbar', 'ℓ': '\\ell', '℘': '\\wp', 'ℜ': '\\Re', 'ℑ': '\\Im',
  'ℵ': '\\aleph', '⊕': '\\oplus', '⊗': '\\otimes', '⊙': '\\odot', '∗': '\\ast', '⋆': '\\star', '†': '\\dagger',
  '′': "'", '″': "''", '‴': "'''", '⟨': '\\langle', '⟩': '\\rangle', '∴': '\\therefore', '∵': '\\because',
  '{': '\\{', '}': '\\}', '#': '\\#', $: '\\$', '%': '\\%', '&': '\\&', _: '\\_', '~': '\\sim', '\\': '\\backslash',
  '^': '\\hat{}', '\u2061': '', '\u2062': '', '\u2063': '', '\u2064': '', '\u200b': '',
};
const NARY = {
  '∑': '\\sum', '∏': '\\prod', '∐': '\\coprod', '∫': '\\int', '∬': '\\iint', '∭': '\\iiint', '∮': '\\oint',
  '∯': '\\oiint', '∰': '\\oiiint', '⋃': '\\bigcup', '⋂': '\\bigcap', '⋁': '\\bigvee', '⋀': '\\bigwedge',
  '⨁': '\\bigoplus', '⨂': '\\bigotimes', '⨀': '\\bigodot', '⨄': '\\biguplus', '⨆': '\\bigsqcup',
};
const INTEGRALS = new Set(['∫', '∬', '∭', '∮', '∯', '∰']);
const FENCES = {
  '(': '(', ')': ')', '[': '[', ']': ']', '{': '\\{', '}': '\\}', '|': '|', '‖': '\\|', '⟨': '\\langle', '⟩': '\\rangle',
  '〈': '\\langle', '〉': '\\rangle', '⌊': '\\lfloor', '⌋': '\\rfloor', '⌈': '\\lceil', '⌉': '\\rceil', '/': '/',
  '⟦': '[\\![', '⟧': ']\\!]',
};
const ACCENTS = {
  '\u0302': ['\\hat', '\\widehat'], '\u0303': ['\\tilde', '\\widetilde'], '\u0304': ['\\bar', '\\overline'],
  '\u0305': ['\\overline', '\\overline'], '\u0307': ['\\dot', '\\dot'], '\u0308': ['\\ddot', '\\ddot'],
  '\u20d7': ['\\vec', '\\overrightarrow'], '\u20d6': ['\\overleftarrow', '\\overleftarrow'],
  '\u20e1': ['\\overleftrightarrow', '\\overleftrightarrow'], '\u0306': ['\\breve', '\\breve'],
  '\u030c': ['\\check', '\\check'], '\u0301': ['\\acute', '\\acute'], '\u0300': ['\\grave', '\\grave'],
  '\u20db': ['\\dddot', '\\dddot'], '\u030a': ['\\mathring', '\\mathring'],
};
const FUNCTIONS = new Set(['sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'sinh', 'cosh', 'tanh', 'coth', 'arcsin', 'arccos',
  'arctan', 'log', 'ln', 'lg', 'exp', 'lim', 'max', 'min', 'sup', 'inf', 'det', 'gcd', 'deg', 'dim', 'ker', 'arg', 'Pr', 'hom']);
// Ignored wherever they sit: every element's own properties.
const PROPERTY = /Pr$/;

const kids = (el) => [...(el?.children || [])].filter((c) => c.namespaceURI === M && !PROPERTY.test(c.localName));
const kidM = (el, name) => [...(el?.children || [])].find((c) => c.namespaceURI === M && c.localName === name) || null;
const prop = (el, name) => {
  const pr = [...(el?.children || [])].find((c) => c.namespaceURI === M && PROPERTY.test(c.localName));
  const node = kidM(pr, name);
  return node ? (node.getAttributeNS(M, 'val') ?? node.getAttribute('m:val') ?? node.getAttribute('val')) : null;
};
const onOff = (el, name) => {
  const v = prop(el, name);
  return v !== null && v !== '0' && v !== 'off' && v !== 'false';
};

class Unreadable extends Error {}

// Letters in a maths alphabet: the plain letter and the alphabet's command.
const DOUBLE = { ℂ: 'C', ℍ: 'H', ℕ: 'N', ℙ: 'P', ℚ: 'Q', ℝ: 'R', ℤ: 'Z' };
const SCRIPT = { ℬ: 'B', ℰ: 'E', ℱ: 'F', ℋ: 'H', ℐ: 'I', ℒ: 'L', ℳ: 'M', ℛ: 'R', ℯ: 'e', ℊ: 'g', ℴ: 'o' };
const FRAKTUR = { ℭ: 'C', ℌ: 'H', ℑ: 'I', ℜ: 'R', ℨ: 'Z' };
function alphabet(ch) {
  if (DOUBLE[ch]) return ['\\mathbb', DOUBLE[ch]];
  if (SCRIPT[ch]) return ['\\mathcal', SCRIPT[ch]];
  if (FRAKTUR[ch] && ch !== 'ℑ' && ch !== 'ℜ') return ['\\mathfrak', FRAKTUR[ch]];
  const cp = ch.codePointAt(0);
  if (cp < 0x1d400 || cp > 0x1d7ff) return null;
  const plain = ch.normalize('NFKC');
  if (cp >= 0x1d538 && cp <= 0x1d56b) return ['\\mathbb', plain];
  if (cp >= 0x1d49c && cp <= 0x1d4cf) return ['\\mathcal', plain];
  if (cp >= 0x1d4d0 && cp <= 0x1d503) return ['\\mathcal', plain];
  if ((cp >= 0x1d504 && cp <= 0x1d537) || (cp >= 0x1d56c && cp <= 0x1d59f)) return ['\\mathfrak', plain];
  if ((cp >= 0x1d400 && cp <= 0x1d433) || (cp >= 0x1d6a8 && cp <= 0x1d6e1) || (cp >= 0x1d7ce && cp <= 0x1d7d7)) return ['\\mathbf', plain];
  if (cp >= 0x1d670 && cp <= 0x1d6a3) return ['\\mathtt', plain];
  if (cp >= 0x1d5a0 && cp <= 0x1d66f) return ['\\mathsf', plain];
  return ['', plain];
}

// One character in maths: its command, or itself.
function mathChar(ch) {
  const styled = alphabet(ch);
  if (styled) {
    const [cmd, plain] = styled;
    const inner = GREEK[plain] ? `\\${GREEK[plain]} ` : plain;
    return cmd ? `${cmd}{${inner}}` : inner;
  }
  if (GREEK[ch]) return `\\${GREEK[ch]} `;
  if (SYMBOLS[ch] !== undefined) return /^\\[a-zA-Z]+$/.test(SYMBOLS[ch]) ? `${SYMBOLS[ch]} ` : SYMBOLS[ch];
  if (ch === ' ' || ch === '\u00a0') return '\\ ';
  return ch;
}

// Words in a `\text{…}`: only its own specials escaped.
const textEscape = (s) => s.replace(/[\\{}#$%&_^~]/g, (c) => ({
  '\\': '\\textbackslash{}', '^': '\\textasciicircum{}', '~': '\\textasciitilde{}',
})[c] || `\\${c}`);

function runLatex(r) {
  const text = [...r.children].filter((c) => c.localName === 't').map((t) => t.textContent).join('');
  if (!text) return '';
  const rPr = kidM(r, 'rPr');
  const normal = Boolean(kidM(rPr, 'nor'));
  const sty = kidM(rPr, 'sty')?.getAttributeNS(M, 'val') ?? kidM(rPr, 'sty')?.getAttribute('m:val') ?? null;
  const scr = kidM(rPr, 'scr')?.getAttributeNS(M, 'val') ?? kidM(rPr, 'scr')?.getAttribute('m:val') ?? null;
  if (normal) return `\\text{${textEscape(text.normalize('NFKC'))}}`;
  const plain = text.normalize('NFKC');
  if (sty === 'p' && /^[A-Za-z]+$/.test(plain)) return FUNCTIONS.has(plain) ? `\\${plain} ` : `\\mathrm{${plain}}`;
  let out = [...text].map(mathChar).join('');
  const font = { 'double-struck': '\\mathbb', script: '\\mathcal', fraktur: '\\mathfrak', 'sans-serif': '\\mathsf', monospace: '\\mathtt' }[scr];
  if (font && /^[A-Za-z]+$/.test(plain)) out = `${font}{${plain}}`;
  else if (sty === 'b' || sty === 'bi') out = `\\boldsymbol{${out}}`;
  return out;
}

const group = (el) => `{${list(el)}}`;
const list = (el) => kids(el).map(node).join('');
const arg = (el, name) => group(kidM(el, name));

function fence(ch, side) {
  if (ch === null || ch === undefined) return side === 'l' ? '\\left(' : '\\right)';
  if (ch === '') return side === 'l' ? '\\left.' : '\\right.';
  const f = FENCES[ch];
  return f ? `${side === 'l' ? '\\left' : '\\right'}${f}` : `${side === 'l' ? '\\left.' : '\\right.'}${ch}`;
}

function node(el) {
  switch (el.localName) {
    case 'r': return runLatex(el);
    case 'e': case 'num': case 'den': case 'sub': case 'sup': case 'deg': case 'lim': case 'fName': return list(el);
    case 'oMath': return list(el);
    case 'f': {
      const type = prop(el, 'type') || 'bar';
      const num = arg(el, 'num');
      const den = arg(el, 'den');
      if (type === 'lin' || type === 'skw') return `${num}/${den}`;
      if (type === 'noBar') return `\\genfrac{}{}{0pt}{}${num}${den}`;
      return `\\frac${num}${den}`;
    }
    case 'sSup': return `{${list(kidM(el, 'e'))}}^${arg(el, 'sup')}`;
    case 'sSub': return `{${list(kidM(el, 'e'))}}_${arg(el, 'sub')}`;
    case 'sSubSup': return `{${list(kidM(el, 'e'))}}_${arg(el, 'sub')}^${arg(el, 'sup')}`;
    case 'sPre': return `{}_${arg(el, 'sub')}^${arg(el, 'sup')}{${list(kidM(el, 'e'))}}`;
    case 'rad': {
      const deg = list(kidM(el, 'deg'));
      return onOff(el, 'degHide') || !deg ? `\\sqrt${arg(el, 'e')}` : `\\sqrt[${deg}]${arg(el, 'e')}`;
    }
    case 'nary': {
      const chr = prop(el, 'chr') || '∫';
      const op = NARY[chr] || `\\mathop{${mathChar(chr)}}`;
      // Limits above and below a sum in a maths paragraph, beside it in a
      // line of words — KaTeX's own way, and PowerPoint's; only the opposite
      // (an integral's above and below, a sum's always beside) is asked for.
      const integral = INTEGRALS.has(chr);
      const loc = prop(el, 'limLoc') || (integral ? 'subSup' : 'undOvr');
      const sub = onOff(el, 'subHide') ? '' : list(kidM(el, 'sub'));
      const sup = onOff(el, 'supHide') ? '' : list(kidM(el, 'sup'));
      const limits = loc === 'undOvr' && integral ? '\\limits' : loc === 'subSup' && !integral ? '\\nolimits' : '';
      return `${op}${limits}${sub ? `_{${sub}}` : ''}${sup ? `^{${sup}}` : ''}${group(kidM(el, 'e'))}`;
    }
    case 'd': {
      const beg = prop(el, 'begChr');
      const end = prop(el, 'endChr');
      const sep = prop(el, 'sepChr') ?? '|';
      const parts = [...el.children].filter((c) => c.namespaceURI === M && c.localName === 'e').map(list);
      const between = sep === '|' ? '\\mid ' : `\\middle${FENCES[sep] || sep}`;
      return `${fence(beg, 'l')}${parts.join(between)}${fence(end, 'r')}`;
    }
    case 'func': {
      const name = list(kidM(el, 'fName'));
      return `${name}{${list(kidM(el, 'e'))}}`;
    }
    case 'limLow': {
      const base = list(kidM(el, 'e'));
      const lim = list(kidM(el, 'lim'));
      return /^\\(lim|max|min|sup|inf|det|gcd|Pr) ?$/.test(base) ? `${base.trim()}_{${lim}}` : `\\underset{${lim}}{${base}}`;
    }
    case 'limUpp': return `\\overset${arg(el, 'lim')}${arg(el, 'e')}`;
    case 'acc': {
      const chr = prop(el, 'chr') ?? '\u0302';
      const base = list(kidM(el, 'e'));
      const pick = ACCENTS[chr];
      if (!pick) return `\\overset{${mathChar(chr)}}{${base}}`;
      const wide = base.replace(/\\[a-zA-Z]+ ?|[{}]/g, 'x').length > 1;
      return `${pick[wide ? 1 : 0]}{${base}}`;
    }
    case 'bar': return prop(el, 'pos') === 'top' ? `\\overline${arg(el, 'e')}` : `\\underline${arg(el, 'e')}`;
    case 'groupChr': {
      const chr = prop(el, 'chr') ?? '\u23df';
      const top = prop(el, 'pos') === 'top';
      if (chr === '\u23df') return `\\underbrace${arg(el, 'e')}`;
      if (chr === '\u23de') return `\\overbrace${arg(el, 'e')}`;
      return `${top ? '\\overset' : '\\underset'}{${mathChar(chr)}}${arg(el, 'e')}`;
    }
    case 'borderBox': return `\\boxed${arg(el, 'e')}`;
    case 'box': return group(kidM(el, 'e'));
    case 'phant': return onOff(el, 'show') ? group(kidM(el, 'e')) : `\\phantom${arg(el, 'e')}`;
    case 'eqArr': {
      const rows = [...el.children].filter((c) => c.namespaceURI === M && c.localName === 'e').map(list);
      return `\\begin{gathered}${rows.join('\\\\')}\\end{gathered}`;
    }
    case 'm': {
      const rows = [...el.children].filter((c) => c.namespaceURI === M && c.localName === 'mr')
        .map((mr) => [...mr.children].filter((c) => c.namespaceURI === M && c.localName === 'e').map(list).join('&'));
      return `\\begin{matrix}${rows.join('\\\\')}\\end{matrix}`;
    }
    default: throw new Unreadable(el.localName);
  }
}

/**
 * An equation (`m:oMath`, or `m:oMathPara` holding one or more) as LaTeX, or
 * null when it holds something this reader does not know. A paragraph of
 * maths (`oMathPara`) is set as display maths — big operators with their
 * limits above and below — its equations one per line.
 */
export function ommlLatex(el) {
  if (!el) return null;
  try {
    if (el.localName === 'oMathPara') {
      const lines = [...el.children].filter((c) => c.namespaceURI === M && c.localName === 'oMath').map(list).filter(Boolean);
      if (!lines.length) return null;
      return lines.length === 1 ? lines[0] : `\\begin{gathered}${lines.join('\\\\')}\\end{gathered}`;
    }
    if (el.localName === 'oMath') return list(el) || null;
    return null;
  } catch (err) {
    if (err instanceof Unreadable) return null;
    throw err;
  }
}

// An equation on one line, as it is typed in Office's own linear form:
// `x=(−b±√(b^2−4ac))/(2a)`. An element this doesn't know gives what is in it.
const lineOf = (el) => kids(el).map(lineNode).join('');
const lineArg = (el, name) => lineOf(kidM(el, name));
const linesIn = (el, name = 'e') => kids(el).filter((c) => c.localName === name).map(lineOf);
// In brackets, unless it is one letter, sign or number.
const held = (words) => (/^(\p{N}+([.,]\p{N}+)?|.)?$/u.test(words) ? words : `(${words})`);
const under = (words) => (words ? `_${held(words)}` : '');
const over = (words) => (words ? `^${held(words)}` : '');

function lineNode(el) {
  switch (el.localName) {
    case 'r': return kids(el).filter((c) => c.localName === 't').map((t) => t.textContent).join('').normalize('NFKC');
    case 'f': return prop(el, 'type') === 'noBar'
      ? `(${lineArg(el, 'num')}¦${lineArg(el, 'den')})`
      : `${held(lineArg(el, 'num'))}/${held(lineArg(el, 'den'))}`;
    case 'sSup': case 'sSub': case 'sSubSup':
      return `${held(lineArg(el, 'e'))}${under(lineArg(el, 'sub'))}${over(lineArg(el, 'sup'))}`;
    case 'sPre': return `${under(lineArg(el, 'sub'))}${over(lineArg(el, 'sup'))}${held(lineArg(el, 'e'))}`;
    case 'rad': {
      const deg = onOff(el, 'degHide') ? '' : lineArg(el, 'deg');
      return `√${deg ? `(${deg}&${lineArg(el, 'e')})` : held(lineArg(el, 'e'))}`;
    }
    case 'nary': {
      const sub = onOff(el, 'subHide') ? '' : under(lineArg(el, 'sub'));
      const sup = onOff(el, 'supHide') ? '' : over(lineArg(el, 'sup'));
      return `${prop(el, 'chr') || '∫'}${sub}${sup}${sub || sup ? ' ' : ''}${lineArg(el, 'e')}`;
    }
    case 'd': return `${prop(el, 'begChr') ?? '('}${linesIn(el).join(prop(el, 'sepChr') ?? '|')}${prop(el, 'endChr') ?? ')'}`;
    case 'func': return `${lineArg(el, 'fName')} ${lineArg(el, 'e')}`;
    case 'limLow': return `${lineArg(el, 'e')}${under(lineArg(el, 'lim'))}`;
    case 'limUpp': return `${lineArg(el, 'e')}${over(lineArg(el, 'lim'))}`;
    case 'acc': return `${held(lineArg(el, 'e'))}${prop(el, 'chr') ?? '\u0302'}`;
    case 'phant': return onOff(el, 'show') ? lineArg(el, 'e') : '';
    case 'eqArr': return linesIn(el).join('; ');
    case 'm': return `[${kids(el).filter((c) => c.localName === 'mr').map((mr) => linesIn(mr).join(', ')).join('; ')}]`;
    case 'oMathPara': return linesIn(el, 'oMath').join('; ');
    default: return lineOf(el);
  }
}

/** An equation as words on one line (the last way to show it). */
export function ommlText(el) {
  return el ? lineNode(el) : '';
}

/** Every equation inside `el` (an `a14:m` or a shape): its `oMathPara`s and loose `oMath`s. */
export function equationsIn(el) {
  const out = [];
  const walk = (node) => {
    for (const child of node?.children || []) {
      if (child.namespaceURI === M && (child.localName === 'oMathPara' || child.localName === 'oMath')) out.push(child);
      else walk(child);
    }
  };
  walk(el);
  return out;
}
