// A shape's words read in full: bullets (characters, numbers, pictures,
// their face, colour and size, from the paragraph or a list style), tab
// stops, and every run setting — letter spacing, kerning, super / subscript,
// caps, highlight, underline and strike styles, outlined and gradient-filled
// words.

import { describe, expect, test } from 'vitest';
import { hexOf } from '../src/slides/slideColour.js';
import { readTextBody } from '../src/slides/slideText.js';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const parse = (xml) => new DOMParser().parseFromString(xml.replace(/^<(\w+:\w+)/, `<$1 ${NS}`), 'application/xml').documentElement;
const body = (paras, lstStyle = '') => parse(`<p:txBody><a:bodyPr/><a:lstStyle>${lstStyle}</a:lstStyle>${paras}</p:txBody>`);
const ctx = {
  scheme: { dk1: '000000', lt1: 'FFFFFF', accent1: '4472C4', accent2: 'ED7D31', hlink: '0563C1' },
  map: {},
  theme: { fonts: { major: { latin: 'Heading Face', ea: '', cs: '' }, minor: { latin: 'Body Face', ea: '', cs: '' } } },
  rels: new Map([['rId7', { target: 'ppt/media/dot.png', external: false }]]),
};
const read = (paras, lstStyle) => readTextBody(body(paras, lstStyle), { ctx });

describe('readTextBody — bullets', () => {
  test('takes a bullet from the list style, with its own face, colour and size', () => {
    const style = `<a:lvl1pPr marL="342900" indent="-342900"><a:buClr><a:schemeClr val="accent2"/></a:buClr><a:buSzPct val="80000"/>
<a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="2000"/></a:lvl1pPr>`;
    const [para] = read('<a:p><a:r><a:t>Point</a:t></a:r></a:p>', style).paras;
    expect(para.bullet).toMatchObject({ kind: 'char', text: '•', size: 16, fonts: { latin: 'Arial' } });
    expect(hexOf(para.bullet.colour)).toBe('ed7d31');
    expect(para).toMatchObject({ marL: 27, indent: -27 });
  });

  test('follows the text’s face and colour when the bullet says so, and none on an empty line', () => {
    const style = '<a:lvl1pPr><a:buClrTx/><a:buSzTx/><a:buFontTx/><a:buChar char="–"/></a:lvl1pPr>';
    const { paras } = read(`<a:p><a:r><a:rPr sz="3000" b="1"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="Own"/></a:rPr><a:t>Hi</a:t></a:r></a:p>
<a:p><a:endParaRPr sz="1000"/></a:p>`, style);
    expect(paras[0].bullet).toMatchObject({ text: '–', size: 30, bold: true, fonts: { latin: 'Own' } });
    expect(hexOf(paras[0].bullet.colour)).toBe('4472c4');
    expect(paras[1].bullet).toBeNull();
  });

  test('numbers a list the way PowerPoint counts it, and a paragraph can turn its bullet off', () => {
    const style = '<a:lvl1pPr><a:buAutoNum type="arabicPeriod"/></a:lvl1pPr><a:lvl2pPr><a:buAutoNum type="alphaLcParenR"/></a:lvl2pPr>';
    const line = (text, lvl = 0, pPr = '') => `<a:p><a:pPr lvl="${lvl}">${pPr}</a:pPr><a:r><a:t>${text}</a:t></a:r></a:p>`;
    const { paras } = read([
      line('one'), line('two'), line('a', 1), line('b', 1), line('three'),
      line('plain', 0, '<a:buNone/>'), line('again'), line('from five', 0, '<a:buAutoNum type="romanUcPeriod" startAt="5"/>'),
    ].join(''), style);
    expect(paras.map((p) => p.bullet?.text ?? null)).toEqual(['1.', '2.', 'a)', 'b)', '3.', null, '1.', 'V.']);
  });

  test('keeps a picture bullet’s part, and lists it for the slide to load', () => {
    const text = read('<a:p><a:pPr><a:buSzPct val="50000"/><a:buBlip><a:blip r:embed="rId7"/></a:buBlip></a:pPr><a:r><a:rPr sz="2000"/><a:t>Pic</a:t></a:r></a:p>');
    expect(text.paras[0].bullet).toMatchObject({ kind: 'picture', media: 'ppt/media/dot.png', size: 10 });
    expect(text.media).toEqual(['ppt/media/dot.png']);
  });
});

describe('readTextBody — scripts', () => {
  const scriptCtx = {
    ...ctx,
    theme: { fonts: {
      major: { latin: 'Heading Face', ea: '', cs: '', scripts: { Sinh: 'Heading Sinhala' } },
      minor: { latin: 'Body Face', ea: '', cs: '', scripts: { Sinh: 'Iskoola Pota', Jpan: 'Yu Gothic' } },
    } },
  };
  const runsOf = (paras) => readTextBody(body(paras), { ctx: scriptCtx }).paras[0].runs;

  test('splits a run by script, filling an empty face from the theme’s face for that script', () => {
    const runs = runsOf('<a:p><a:r><a:rPr lang="si-LK"/><a:t>Hi ලංකාව</a:t></a:r></a:p>');
    expect(runs.map((r) => [r.text, r.script, r.fonts.cs, r.lang])).toEqual([
      ['Hi ', undefined, '', 'si-LK'],
      ['ලංකාව', 'cs', 'Iskoola Pota', 'si-LK'],
    ]);
    const [jp] = runsOf('<a:p><a:r><a:rPr><a:latin typeface="+mj-lt"/></a:rPr><a:t>ゾルゲ</a:t></a:r></a:p>');
    expect(jp).toMatchObject({ script: 'ea', fonts: { latin: 'Heading Face', ea: '' } });
    expect(runsOf('<a:p><a:r><a:rPr><a:cs typeface="+mj-cs"/></a:rPr><a:t>ලංකාව</a:t></a:r></a:p>')[0].fonts.cs).toBe('Heading Sinhala');
  });

  test('keeps a face the file names for a script', () => {
    const [run] = runsOf('<a:p><a:r><a:rPr><a:cs typeface="Nirmala UI"/></a:rPr><a:t>ලංකාව</a:t></a:r></a:p>');
    expect(run.fonts.cs).toBe('Nirmala UI');
  });
});

describe('readTextBody — runs and tabs', () => {
  test('reads every run setting', () => {
    const [para] = read(`<a:p><a:r><a:rPr sz="2000" spc="-150" kern="2400" baseline="30000" cap="small" u="dbl" strike="dblStrike">
<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>
<a:highlight><a:srgbClr val="FFFF00"/></a:highlight><a:uFill><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:uFill></a:rPr><a:t>All</a:t></a:r></a:p>`).paras;
    const [run] = para.runs;
    expect(run).toMatchObject({ size: 20, spacing: -1.5, kern: 24, baseline: 0.3, caps: 'small', underline: 'dbl', strike: 'dblStrike' });
    expect(run.outline).toMatchObject({ width: 1 });
    expect(hexOf(run.outline.fill.colour)).toBe('ff0000');
    expect(run.fill.type).toBe('gradient');
    expect(hexOf(run.colour)).toBe('000000');
    expect(hexOf(run.highlight)).toBe('ffff00');
    expect(hexOf(run.underlineColour)).toBe('00ff00');
  });

  test('reads plain runs as plain, and an outline with no fill as none', () => {
    const [run] = read('<a:p><a:r><a:rPr><a:ln><a:noFill/></a:ln><a:noFill/></a:rPr><a:t>x</a:t></a:r></a:p>').paras[0].runs;
    expect(run).toMatchObject({ underline: false, strike: false, spacing: 0, baseline: 0, caps: 'none', outline: null, highlight: null, noFill: true });
  });

  test('reads a paragraph’s tab stops in order and its default tab size', () => {
    const [para] = read(`<a:p><a:pPr defTabSz="457200"><a:tabLst><a:tab pos="2743200" algn="r"/><a:tab pos="914400"/><a:tab pos="1828800" algn="dec"/></a:tabLst></a:pPr>
<a:r><a:t>a\tb</a:t></a:r></a:p>`).paras;
    expect(para.tabs).toEqual([{ pos: 72, align: 'left' }, { pos: 144, align: 'decimal' }, { pos: 216, align: 'right' }]);
    expect(para.defTab).toBe(36);
    expect(read('<a:p><a:r><a:t>x</a:t></a:r></a:p>').paras[0].defTab).toBe(72);
  });
});
