import { describe, expect, test } from 'vitest';
import { chartSvg } from '../src/officeChartSvg.js';

// Where a chart's parts go when the file leaves it to PowerPoint. Every
// expected place is read from PowerPoint's own drawing of the same chart, in
// points from the chart's top left corner.

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const words = (size) => `<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="${size * 100}" b="0"/></a:pPr></a:p></c:txPr>`;
const labels = (shown, size, pos) => `<c:dLbls>${words(size)}${pos ? `<c:dLblPos val="${pos}"/>` : ''}<c:showVal val="0"/><c:showCatName val="${shown.includes('name') ? 1 : 0}"/><c:showSerName val="0"/><c:showPercent val="${shown.includes('share') ? 1 : 0}"/></c:dLbls>`;
const points = (list) => list.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('');
const series = (names, values, extra = '') => `<c:ser><c:idx val="0"/><c:order val="0"/>${extra}<c:cat><c:strLit>${points(names)}</c:strLit></c:cat><c:val><c:numLit>${points(values)}</c:numLit></c:val></c:ser>`;
const axis = (tag, id, size, more = '') => `<c:${tag}><c:axId val="${id}"/>${more}<c:delete val="0"/><c:majorTickMark val="none"/>${words(size)}</c:${tag}>`;
const axes = (size, valSize = size) => axis('catAx', 1, size)
  + axis('valAx', 2, valSize, '<c:scaling><c:max val="80"/><c:min val="0"/></c:scaling><c:majorUnit val="20"/>');
const IDS = '<c:axId val="1"/><c:axId val="2"/>';
const FILL = '<c:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></c:spPr>';

// Arial's widths, near enough.
const wide = (ch) => (/[0-9]/.test(ch) ? 0.556 : /[A-Z]/.test(ch) ? 0.667 : ch === '%' ? 0.889 : /[fijl]/.test(ch) ? 0.25 : 0.54);
// (The legends were in Calibri.)
const CALIBRI = { Tea: 1.433, Coffee: 2.622, Juice: 2.05 };
const measure = (text, { size, family }) => (/Calibri/.test(family.split(',')[0]) && CALIBRI[text] || [...text].reduce((sum, ch) => sum + wide(ch), 0)) * size;

function draw(w, h, plot, more = '', before = '<c:autoTitleDeleted val="1"/>', layout = '<c:layout/>') {
  const xml = `<c:chartSpace ${NS}><c:chart>${before}<c:plotArea>${layout}${plot}${FILL}</c:plotArea>${more}</c:chart></c:chartSpace>`;
  const svg = new DOMParser().parseFromString(chartSvg(new DOMParser().parseFromString(xml, 'application/xml'), w, h, { measure }), 'image/svg+xml');
  const num = (el, name) => Number(el.getAttribute(name));
  const back = [...svg.querySelectorAll('rect')].find((r) => /00ff00/i.test(r.getAttribute('fill')));
  return {
    plot: [num(back, 'x'), num(back, 'y'), num(back, 'x') + num(back, 'width'), num(back, 'y') + num(back, 'height')],
    // Each word's anchor, and its baseline.
    at: Object.fromEntries([...svg.querySelectorAll('text')].map((t) => [t.textContent, [num(t, 'x'), num(t, 'y')]])),
  };
}

const near = (got, want, by = 1.5) => got.forEach((v, i) => expect(Math.abs(v - want[i]), `${got} should be near ${want}`).toBeLessThanOrEqual(by));

const SHARES = [['Tea', 'Coffee', 'Juice'], [48, 34, 18]];
const pie = (extra = '') => `<c:pieChart><c:varyColors val="1"/>${series(...SHARES, extra)}</c:pieChart>`;
const doughnut = (extra = '') => `<c:doughnutChart><c:varyColors val="1"/>${series(...SHARES, extra)}<c:holeSize val="50"/></c:doughnutChart>`;
const slices = (n, extra) => `<c:pieChart><c:varyColors val="1"/>${series(Array.from({ length: n }, (_, i) => String.fromCharCode(65 + i).repeat(2)), Array(n).fill(10), extra)}</c:pieChart>`;

describe('the size of a chart', () => {
  test('a doughnut fills its room, and is smaller when it has labels, whatever their size', () => {
    near(draw(176, 166, doughnut()).plot, [16.3, 10.6, 160.3, 154.6]);
    for (const size of [6, 14, 32]) near(draw(176, 166, doughnut(labels(['share'], size))).plot, [26.7, 21.4, 149.7, 144.4]);
  });

  test('a pie keeps its size when its labels are outside', () => {
    for (const pos of ['ctr', 'outEnd', 'bestFit']) near(draw(176, 166, pie(labels(['share'], 12, pos))).plot, [16.4, 11, 160.4, 155]);
  });

  test('the title and the legend take their rows from the plot', () => {
    const title = '<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr sz="1400" b="0"/><a:t>Title</a:t></a:r></a:p></c:rich></c:tx></c:title>';
    const legend = `<c:legend><c:legendPos val="b"/>${words(12)}</c:legend>`;
    const { plot } = draw(302, 245, pie(), legend, title);
    // 36 points at the top and 38 at the bottom.
    near([plot[1], 245 - plot[3]], [36, 38], 2);
  });

  test("columns leave room for their axes' labels", () => {
    const columns = (a, b) => `<c:barChart><c:barDir val="col"/>${series(['Jan', 'Feb', 'Mar'], [42, 38, 64])}${IDS}</c:barChart>${axes(a, b)}`;
    const small = draw(176, 166, columns(12));
    near(small.plot, [30.2, 11.5, 165.2, 138.3]);
    near([small.at.Jan[1], small.at['0'][1]], [156.7, 142.3]);
    near(draw(176, 166, columns(18)).plot, [41.8, 15.3, 165.6, 127.8]);
  });

  test('a plot the file places itself stays where it is', () => {
    const layout = '<c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.1"/><c:y val="0.2"/><c:w val="0.5"/><c:h val="0.5"/></c:manualLayout></c:layout>';
    near(draw(200, 200, doughnut(labels(['share'], 12)), '', undefined, layout).plot, [20, 40, 120, 140], 0.01);
    const columns = `<c:barChart><c:barDir val="col"/>${series(['Jan', 'Feb', 'Mar'], [42, 38, 64])}${IDS}</c:barChart>${axes(12)}`;
    near(draw(200, 200, columns, '', undefined, layout).plot, [20, 40, 120, 140], 0.01);
  });

  test('a radar chart fits its names beside it', () => {
    const { plot, at } = draw(223, 252, `<c:radarChart><c:radarStyle val="marker"/>${series(['Jan', 'Feb', 'Mar', 'Apr', 'May'], [42, 38, 64, 50, 30])}${IDS}</c:radarChart>${axes(12)}`);
    near(plot, [34.4, 48.5, 188.8, 203.7], 2);
    near(at.Jan, [111.7, 41.8], 2);
  });
});

describe("a pie's labels", () => {
  test('past the end stand clear of the pie, inside the chart', () => {
    const { at } = draw(223, 252, slices(12, labels(['name'], 12, 'outEnd')));
    near(at.AA, [148.2, 20.9]);
    near(at.BB, [197.9, 48.1]);
    near(at.CC, [211.9, 101.2]); // held back by the chart's edge
    near(at.FF, [147.7, 240.2]);
    near(at.HH, [25.2, 213.1]);
  });

  test('inside the end meet the rim', () => {
    const { at } = draw(223, 252, slices(12, labels(['name'], 12, 'inEnd')));
    near(at.AA, [134.7, 45.6]);
    near(at.DD, [193.8, 152.8]);
    near(at.EE, [172, 191]);
  });

  test('go outside a slice too thin to hold them', () => {
    const thin = (pos) => draw(300, 300, `<c:pieChart>${series(['Big', 'Thin'], [97, 3], labels(['name'], 12, pos))}</c:pieChart>`).at;
    expect(thin('bestFit').Thin).toEqual(thin('outEnd').Thin);
    expect(thin('bestFit').Big).not.toEqual(thin('outEnd').Big);
  });

  test('put a share on a line of its own', () => {
    const { at } = draw(223, 252, slices(5, labels(['name', 'share'], 12, 'outEnd')));
    near(at.AA, [189.7, 23.6]);
    near([at['20%'][0], at['20%'][1] - at.EE[1]], [at.EE[0], 13.8], 0.1); // the last slice's
  });
});

describe('a legend under the chart', () => {
  const legend = (size) => `<c:legend><c:legendPos val="b"/>${words(size)}</c:legend>`;

  test('goes onto two rows in even columns when it is too wide for one', () => {
    const four = draw(223, 252, slices(4), legend(28)).at;
    expect(four.AA[0]).toBe(four.CC[0]);
    expect(four.BB[0]).toBe(four.DD[0]);
    expect(four.AA[1]).toBe(four.BB[1]);
    near([four.AA[0], four.BB[0], four.CC[1] - four.AA[1]], [77.9, 143.2, 39.9], 5);
    const five = draw(223, 252, slices(5), legend(24)).at;
    expect(five.CC[1]).toBe(five.AA[1]);
    expect(five.DD[1]).toBeGreaterThan(five.AA[1]);
  });

  test('draws its entries closer before it takes a second row', () => {
    const { at } = draw(209, 209, pie(), legend(18));
    expect(new Set([at.Tea[1], at.Coffee[1], at.Juice[1]]).size).toBe(1);
  });
});
