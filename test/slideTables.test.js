// Tables: the grid, merged cells, a style's parts laid on in PowerPoint's
// order (a built-in one when the file doesn't carry it), the cell's own
// settings on top, and each rule drawn once.

import { describe, expect, test } from 'vitest';
import { hexOf } from '../src/slides/slideColour.js';
import { tableStyleFinder } from '../src/slides/slideTableStyles.js';
import { readTable } from '../src/slides/slideTables.js';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const parse = (xml) => new DOMParser().parseFromString(xml.replace(/^<a:tbl>/, `<a:tbl ${NS}>`), 'application/xml').documentElement;
const ctx = {
  scheme: { dk1: '000000', lt1: 'FFFFFF', accent1: '4472C4', accent2: 'ED7D31' },
  map: {},
  theme: { fonts: { major: { latin: 'Heading Face', ea: '', cs: '' }, minor: { latin: 'Body Face', ea: '', cs: '' } }, lines: [] },
  rels: new Map(),
};
const cell = (text, attrs = '', tcPr = '') => `<a:tc${attrs}><a:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr${tcPr ? `>${tcPr}</a:tcPr>` : '/>'}</a:tc>`;
const table = (tblPr, rows, cols = 2) => parse(`<a:tbl>${tblPr}<a:tblGrid>${'<a:gridCol w="1270000"/>'.repeat(cols)}</a:tblGrid>${rows
  .map((r) => `<a:tr h="381000">${r}</a:tr>`).join('')}</a:tbl>`);
const box = { x: 0, y: 0, w: 200, h: 60, rot: 0, flipH: false, flipV: false };
const read = (tbl, findStyle = tableStyleFinder(null)) => readTable(tbl, box, box, { findStyle, styles: [], ctx });

describe('readTable', () => {
  test('lays on PowerPoint’s default style (Medium Style 2 – Accent 1) when the file doesn’t carry it', () => {
    const tbl = table(
      '<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>',
      [cell('Head') + cell('Er'), cell('one') + cell('1'), cell('two') + cell('2')],
    );
    const t = read(tbl);
    expect(t.cols).toEqual([100, 100]);
    expect(t.rows).toEqual([30, 30, 30]);
    const [head, , band1, , band2] = t.cells;
    expect(hexOf(head.fill.colour)).toBe('4472c4');
    expect(head.text.paras[0].runs[0]).toMatchObject({ bold: true, fonts: { latin: 'Body Face' } });
    expect(hexOf(head.text.paras[0].runs[0].colour)).toBe('ffffff');
    // Band 1 is the darker tint, band 2 the whole table's.
    expect(hexOf(band1.fill.colour)).not.toBe(hexOf(band2.fill.colour));
    expect(band1.text.paras[0].runs[0].bold).toBe(false);
    // The heavy white rule under the heading row, the thin ones elsewhere.
    const under = t.hLines.filter((l) => l.at === 1);
    expect(under.map((l) => l.line.width)).toEqual([3, 3]);
    expect(t.hLines.filter((l) => l.at === 2).map((l) => l.line.width)).toEqual([1, 1]);
    expect(t.vLines).toHaveLength(9);
  });

  test('draws a table with no style from its cells alone', () => {
    const t = read(table('<a:tblPr/>', [cell('a', '', '<a:lnB w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnB>') + cell('b')]));
    expect(t.cells.map((c) => c.fill)).toEqual([null, null]);
    expect(t.hLines).toEqual([expect.objectContaining({ at: 1, col: 0 })]);
    expect(t.vLines).toEqual([]);
  });

  test('merges cells across and down, with no rule inside a merged cell', () => {
    const grid = '<a:lnL w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnL><a:lnR w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnR>'
      + '<a:lnT w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnT><a:lnB w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnB>';
    const t = read(table('<a:tblPr/>', [
      cell('wide', ' gridSpan="2"', grid) + cell('', ' hMerge="1"', grid) + cell('x', '', grid),
      cell('tall', ' rowSpan="2"', grid) + cell('y', '', grid) + cell('z', '', grid),
      cell('', ' vMerge="1"', grid) + cell('p', '', grid) + cell('q', '', grid),
    ], 3));
    expect(t.cells.map((c) => [c.row, c.col, c.rowSpan, c.colSpan])).toEqual([
      [0, 0, 1, 2], [0, 2, 1, 1], [1, 0, 2, 1], [1, 1, 1, 1], [1, 2, 1, 1], [2, 1, 1, 1], [2, 2, 1, 1],
    ]);
    expect(t.vLines.some((l) => l.at === 1 && l.row === 0)).toBe(false);
    expect(t.hLines.some((l) => l.at === 2 && l.col === 0)).toBe(false);
    expect(t.hLines.some((l) => l.at === 2 && l.col === 1)).toBe(true);
  });

  test('spans only as far as the merged-over cells after it, as PowerPoint does', () => {
    const t = read(table('<a:tblPr/>', [cell('a') + cell('wide?', ' gridSpan="3"'), cell('b') + cell('c') + cell('d')], 3));
    expect(t.cells.map((c) => [c.row, c.col, c.colSpan])).toEqual([[0, 0, 1], [0, 1, 1], [1, 0, 1], [1, 1, 1], [1, 2, 1]]);
  });

  test('takes a cell’s own margins, anchor, sideways text and diagonal, and the wider of two shared rules', () => {
    const t = read(table('<a:tblPr/>', [
      cell('Up', '', '<a:lnR w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnR><a:lnTlToBr w="12700"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:lnTlToBr>')
        .replace('<a:tcPr>', '<a:tcPr marL="0" marT="91440" anchor="ctr" vert="vert270">')
      + cell('b', '', '<a:lnL w="50800" cmpd="dbl"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:lnL>'),
    ]));
    const [a] = t.cells;
    expect(a.text).toMatchObject({ insets: { l: 0, t: 7.2, r: 7.2, b: 3.6 }, anchor: 'ctr', vert: 'vert270' });
    expect(hexOf(a.tlbr.fill.colour)).toBe('00ff00');
    const shared = t.vLines.find((l) => l.at === 1);
    expect(shared.line).toMatchObject({ width: 4, compound: 'dbl' });
  });
});
