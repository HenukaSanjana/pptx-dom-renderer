// Office maths → LaTeX: the parts Insert → Equation makes, Office's maths
// letters turned back into plain ones, and null for something unknown (the
// slide then shows the saved picture).

import { describe, expect, test } from 'vitest';
import { equationsIn, ommlLatex, ommlText } from '../src/slides/ommlLatex.js';

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const parse = (xml) => new DOMParser().parseFromString(`<m:oMath ${NS}>${xml}</m:oMath>`, 'application/xml').documentElement;
const r = (t, rPr = '') => `<m:r>${rPr ? `<m:rPr>${rPr}</m:rPr>` : ''}<m:t>${t}</m:t></m:r>`;
const latex = (xml) => ommlLatex(parse(xml)).replace(/\s+/g, ' ').trim();

describe('ommlLatex', () => {
  test('reads runs, with Office’s italic maths letters as plain ones and Greek as commands', () => {
    // 𝑎² + 𝑏² = 𝑐², 𝐴 = 𝜋𝑟²
    expect(latex(`<m:sSup><m:e>${r('𝑎')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>${r('+')}<m:sSup><m:e>${r('𝑏')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`))
      .toBe('{a}^{2}+{b}^{2}');
    expect(latex(`${r('𝐴')}${r('=')}${r('𝜋')}<m:sSup><m:e>${r('𝑟')}</m:e><m:sup>${r('2')}</m:sup></m:sSup>`)).toBe('A=\\pi {r}^{2}');
    expect(latex(r('ℝ'))).toBe('\\mathbb{R}');
    expect(latex(r('x ≤ y'))).toBe('x\\ \\le \\ y');
    expect(latex(r('if', '<m:nor/>'))).toBe('\\text{if}');
  });

  test('reads fractions, roots, sums with limits, brackets and functions', () => {
    expect(latex(`<m:f><m:num>${r('1')}</m:num><m:den>${r('𝑛')}</m:den></m:f>`)).toBe('\\frac{1}{n}');
    expect(latex(`<m:f><m:fPr><m:type m:val="lin"/></m:fPr><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`)).toBe('{a}/{b}');
    expect(latex(`<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${r('𝑥')}</m:e></m:rad>`)).toBe('\\sqrt{x}');
    expect(latex(`<m:rad><m:deg>${r('3')}</m:deg><m:e>${r('𝑥')}</m:e></m:rad>`)).toBe('\\sqrt[3]{x}');
    expect(latex(`<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>${r('𝑘=0')}</m:sub><m:sup>${r('𝑛')}</m:sup><m:e>${r('𝑘')}</m:e></m:nary>`))
      .toBe('\\sum_{k=0}^{n}{k}');
    // ∫ is the default; only the less usual place is asked for.
    expect(latex(`<m:nary><m:sub>${r('0')}</m:sub><m:sup>${r('1')}</m:sup><m:e>${r('𝑥')}</m:e></m:nary>`)).toBe('\\int_{0}^{1}{x}');
    expect(latex(`<m:nary><m:naryPr><m:limLoc m:val="undOvr"/></m:naryPr><m:sub>${r('0')}</m:sub><m:e>${r('𝑥')}</m:e></m:nary>`)).toBe('\\int\\limits_{0}{x}');
    expect(latex(`<m:d><m:e>${r('𝑥+𝑎')}</m:e></m:d>`)).toBe('\\left(x+a\\right)');
    expect(latex(`<m:d><m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr><m:e>${r('1')}</m:e><m:e>${r('2')}</m:e></m:d>`))
      .toBe('\\left\\{1\\mid 2\\right.');
    expect(latex(`<m:func><m:fName>${r('sin', '<m:sty m:val="p"/>')}</m:fName><m:e>${r('𝜃')}</m:e></m:func>`)).toBe('\\sin {\\theta }');
    expect(latex(`<m:func><m:fName><m:limLow><m:e>${r('lim', '<m:sty m:val="p"/>')}</m:e><m:lim>${r('𝑛→∞')}</m:lim></m:limLow></m:fName><m:e>${r('𝑥')}</m:e></m:func>`))
      .toBe('\\lim_{n\\to \\infty }{x}');
  });

  test('reads accents, bars, braces, matrices and equation arrays', () => {
    expect(latex(`<m:acc><m:accPr><m:chr m:val="\u0304"/></m:accPr><m:e>${r('𝑥')}</m:e></m:acc>`)).toBe('\\bar{x}');
    expect(latex(`<m:acc><m:accPr><m:chr m:val="\u20d7"/></m:accPr><m:e>${r('𝑣')}</m:e></m:acc>`)).toBe('\\vec{v}');
    expect(latex(`<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>${r('𝐴𝐵')}</m:e></m:bar>`)).toBe('\\overline{AB}');
    expect(latex(`<m:groupChr><m:e>${r('𝑎+𝑏')}</m:e></m:groupChr>`)).toBe('\\underbrace{a+b}');
    expect(latex(`<m:m><m:mr><m:e>${r('1')}</m:e><m:e>${r('0')}</m:e></m:mr><m:mr><m:e>${r('0')}</m:e><m:e>${r('1')}</m:e></m:mr></m:m>`))
      .toBe('\\begin{matrix}1&0\\\\0&1\\end{matrix}');
    expect(latex(`<m:eqArr><m:e>${r('𝑥=1')}</m:e><m:e>${r('𝑦=2')}</m:e></m:eqArr>`)).toBe('\\begin{gathered}x=1\\\\y=2\\end{gathered}');
  });

  test('writes an equation as words on one line, its fractions, powers and roots kept', () => {
    const sup = (e, up) => `<m:sSup><m:e>${r(e)}</m:e><m:sup>${r(up)}</m:sup></m:sSup>`;
    const root = `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${sup('𝑏', '2')}${r('−4𝑎𝑐')}</m:e></m:rad>`;
    expect(ommlText(parse(`${r('𝑥=')}<m:f><m:num>${r('−𝑏±')}${root}</m:num><m:den>${r('2𝑎')}</m:den></m:f>`))).toBe('x=(−b±√(b^2−4ac))/(2a)');
    expect(ommlText(parse(`<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>${r('𝑛=1')}</m:sub><m:sup>${r('∞')}</m:sup><m:e><m:f><m:num>${r('1')}</m:num><m:den>${sup('𝑛', '2')}</m:den></m:f></m:e></m:nary>`)))
      .toBe('∑_(n=1)^∞ 1/(n^2)');
    expect(ommlText(null)).toBe('');
  });

  test('gives up on a part it does not know, and gives the words and every equation in a holder', () => {
    expect(ommlLatex(parse(`${r('𝑥')}<m:sparkle/>`))).toBeNull();
    expect(ommlText(parse(`${r('𝑥')}${r('=')}${r('𝜋')}`))).toBe('x=π');
    const holder = new DOMParser().parseFromString(`<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" ${NS}>
      <m:oMathPara><m:oMath>${r('1')}</m:oMath><m:oMath>${r('2')}</m:oMath></m:oMathPara></a14:m>`, 'application/xml').documentElement;
    const eqs = equationsIn(holder);
    expect(eqs.map((e) => e.localName)).toEqual(['oMathPara']);
    expect(ommlLatex(eqs[0])).toBe('\\begin{gathered}1\\\\2\\end{gathered}');
  });
});
