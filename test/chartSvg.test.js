import { describe, expect, test } from 'vitest';
import { chartSvg } from '../src/index.js';
import { CHART_PALETTE, formatNumber } from '../src/officeChartSvg.js';

const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const parse = (xml) => new DOMParser().parseFromString(xml, 'application/xml');
const cache = (tag, values) =>
  `<c:${tag}><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:${tag}>`;
const series = (name, cats, vals, extra = '') =>
  `<c:ser><c:idx val="0"/><c:tx><c:strRef>${cache('strCache', [name])}</c:strRef></c:tx>${extra}`
  + `<c:cat><c:strRef>${cache('strCache', cats)}</c:strRef></c:cat><c:val><c:numRef>${cache('numCache', vals)}</c:numRef></c:val></c:ser>`;
const chart = (plot, { title = '', legend = '<c:legend><c:legendPos val="r"/></c:legend>' } = {}) =>
  parse(`<c:chartSpace ${NS}><c:chart>${title}<c:plotArea>${plot}</c:plotArea>${legend}</c:chart></c:chartSpace>`);

const count = (svg, tag) => (svg.match(new RegExp(`<${tag}\\b`, 'g')) || []).length;

describe('chartSvg', () => {
  test('draws a clustered column chart: a bar per value, each series in its colour, with a legend', () => {
    const svg = chartSvg(chart(
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${series('Sales', ['Q1', 'Q2', 'Q3'], [4, 2.5, 3.5],
        '<c:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c:spPr>')}${series('Costs', ['Q1', 'Q2', 'Q3'], [2, 4, 1])}</c:barChart>`,
    ), 400, 240);
    expect(svg).toMatch(/^<svg [^>]*viewBox="0 0 400 240"/);
    // Six bars and two legend keys.
    expect(count(svg, 'rect')).toBe(8);
    expect(svg).toContain('fill="#112233"');
    expect(svg).toContain(`fill="${CHART_PALETTE[1]}"`);
    expect(svg).toContain('>Q2</text>');
    expect(svg).toContain('>Costs</text>');
  });

  test('stacks a stacked chart into one bar per category', () => {
    const svg = chartSvg(chart(
      `<c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>${series('A', ['x', 'y'], [1, 2])}${series('B', ['x', 'y'], [3, 4])}</c:barChart>`,
      { legend: '' },
    ), 300, 200);
    expect(count(svg, 'rect')).toBe(4);
    // The axis reaches the tallest stack (6).
    expect(svg).toMatch(/>6<\/text>/);
  });

  test('draws a line chart as a line with markers, and a pie as slices with its categories as the legend', () => {
    // No marker of its own: Office's first automatic one, a diamond.
    const line = chartSvg(chart(`<c:lineChart><c:grouping val="standard"/>${series('Temp', ['a', 'b', 'c'], [1, 3, 2])}<c:marker val="1"/></c:lineChart>`), 300, 200);
    expect(line.match(/<path d="M[^"]*" fill="none"/g)).toHaveLength(1);
    expect(count(line, 'polygon')).toBe(3);
    const circles = chartSvg(chart(`<c:lineChart>${series('Temp', ['a', 'b', 'c'], [1, 3, 2], '<c:marker><c:symbol val="circle"/></c:marker>')}<c:marker val="1"/></c:lineChart>`), 300, 200);
    expect(count(circles, 'circle')).toBe(3);

    const pie = chartSvg(chart(`<c:pieChart>${series('Share', ['Red', 'Blue', 'Green'], [50, 30, 20])}</c:pieChart>`), 300, 200);
    expect(count(pie, 'path')).toBe(3);
    expect(pie).toContain('>Green</text>');
  });

  test('cuts a hole in a doughnut', () => {
    const svg = chartSvg(chart(`<c:doughnutChart>${series('S', ['a', 'b'], [1, 1])}<c:holeSize val="50"/></c:doughnutChart>`), 200, 200);
    expect(svg.match(/<path d="M[^"]* A[^"]* L[^"]* A/g)).toHaveLength(2);
  });

  test('shows the chart’s title, its words escaped, and none when it was deleted', () => {
    const title = '<c:title><c:tx><c:rich><a:p><a:r><a:t>Profit &amp; loss &lt;2026&gt;</a:t></a:r></a:p></c:rich></c:tx></c:title>';
    const plot = `<c:barChart><c:barDir val="col"/>${series('S', ['a'], [1])}</c:barChart>`;
    expect(chartSvg(chart(plot, { title }), 300, 200)).toContain('>Profit &amp; loss &lt;2026&gt;</text>');
    const gone = parse(`<c:chartSpace ${NS}><c:chart><c:autoTitleDeleted val="1"/>${title}<c:plotArea>${plot}</c:plotArea></c:chart></c:chartSpace>`);
    expect(chartSvg(gone, 300, 200)).not.toContain('Profit');
  });

  test('reads colours through the theme it is given, and steps one accent through the series for a one-colour style', () => {
    const scheme = { accent1: '112233', accent2: '993333' };
    const own = chartSvg(chart(`<c:barChart><c:barDir val="col"/>${series('A', ['x'], [1],
      '<c:spPr><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:solidFill></c:spPr>')}</c:barChart>`), 300, 200, { scheme });
    expect(own).toContain('fill="#08111A"');

    // Style 12: accent 2 alone, darker for the first series, lighter for the last.
    const styled = parse(`<c:chartSpace ${NS}><c:style val="12"/><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>
      ${series('A', ['x'], [1])}${series('B', ['x'], [1])}${series('C', ['x'], [1])}</c:barChart></c:plotArea></c:chart></c:chartSpace>`);
    const fills = [...chartSvg(styled, 300, 200, { scheme }).matchAll(/<rect [^>]*fill="(#[0-9A-F]{6})"/g)].map((m) => m[1]);
    const light = (hex) => parseInt(hex.slice(1, 3), 16) + parseInt(hex.slice(3, 5), 16) + parseInt(hex.slice(5, 7), 16);
    expect(fills).toContain('#993333');
    expect(light(fills[0])).toBeLessThan(light('#993333'));
    expect(light(fills[2])).toBeGreaterThan(light('#993333'));
  });

  test('starts the value axis at zero, with room past the largest value, and keeps to the file’s own limits', () => {
    const svg = chartSvg(chart(`<c:barChart><c:barDir val="bar"/>${series('S', ['a', 'b'], [1, 8.2])}</c:barChart>`, { legend: '' }), 400, 300);
    expect(svg).toContain('>0</text>');
    expect(svg).toContain('>9</text>');
    expect(svg).not.toMatch(/>-\d/);
    const own = parse(`<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>${series('S', ['a'], [5])}<c:axId val="1"/><c:axId val="2"/></c:barChart>
      <c:catAx><c:axId val="1"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:max val="40"/><c:min val="0"/></c:scaling><c:majorUnit val="20"/><c:numFmt formatCode="0.0" sourceLinked="0"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`);
    const ticks = [...chartSvg(own, 300, 200).matchAll(/text-anchor="end"[^>]*>([^<]*)</g)].map((m) => m[1]);
    expect(ticks).toEqual(['0.0', '20.0', '40.0']);
  });

  test('writes the data labels a series asks for, in their number format', () => {
    const svg = chartSvg(chart(`<c:barChart><c:barDir val="col"/><c:grouping val="percentStacked"/>
      ${series('A', ['x', 'y'], [26, 13], '<c:dLbls><c:showVal val="1"/></c:dLbls>')}${series('B', ['x', 'y'], [74, 87])}</c:barChart>`), 300, 200);
    expect(svg).toContain('>26</text>');
    expect(svg).toContain('>13</text>');
    expect(svg).not.toContain('>74</text>');
    // A 100% stacked axis counts in percent.
    expect(svg).toContain('>100%</text>');
    const pie = chartSvg(chart(`<c:pieChart>${series('S', ['a', 'b'], [1, 3],
      '<c:dLbls><c:showPercent val="1"/><c:showCatName val="1"/></c:dLbls>')}</c:pieChart>`), 300, 200);
    // A pie's share goes on a line of its own, under the name.
    for (const words of ['a', '25%', 'b', '75%']) expect(pie).toContain(`>${words}</text>`);
  });

  test('takes its text sizes and faces from the file, in points', () => {
    const doc = () => parse(`<c:chartSpace ${NS}><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>${series('S', ['Q1'], [1])}</c:barChart></c:plotArea></c:chart>
      <c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1800"><a:latin typeface="Georgia"/></a:defRPr></a:pPr></a:p></c:txPr></c:chartSpace>`);
    expect(chartSvg(doc(), 400, 300)).toMatch(/font-size="18"[^>]*>Q1</);
    expect(chartSvg(doc(), 400, 300, { ptPx: 2 })).toMatch(/font-size="36"[^>]*>Q1</);
    expect(chartSvg(doc(), 400, 300, { face: (name) => `'${name || 'Body'}'` })).toMatch(/font-family="&#39;Georgia&#39;"[^>]*>Q1</);
  });

  test('draws radar, bubble and stock charts', () => {
    const radar = chartSvg(chart(`<c:radarChart><c:radarStyle val="marker"/>${series('S', ['a', 'b', 'c', 'd'], [1, 2, 3, 2])}</c:radarChart>`), 300, 300);
    expect(radar).toMatch(/<path d="M[^"]*Z" fill="none"/);
    const bubble = chartSvg(chart(`<c:bubbleChart><c:ser><c:idx val="0"/><c:xVal><c:numRef>${cache('numCache', [1, 2])}</c:numRef></c:xVal>
      <c:yVal><c:numRef>${cache('numCache', [3, 4])}</c:numRef></c:yVal><c:bubbleSize><c:numRef>${cache('numCache', [1, 4])}</c:numRef></c:bubbleSize></c:ser></c:bubbleChart>`), 300, 300);
    const radii = [...bubble.matchAll(/<circle [^>]*r="([\d.]+)"/g)].map((m) => Number(m[1]));
    expect(radii).toHaveLength(2);
    expect(radii[1] / radii[0]).toBeCloseTo(2, 1);
    const stock = chartSvg(chart(`<c:stockChart>${series('Hi', ['d1', 'd2'], [5, 6])}${series('Lo', ['d1', 'd2'], [1, 2])}<c:hiLowLines/></c:stockChart>`, { legend: '' }), 300, 200);
    expect(stock.match(/<line [^>]*stroke="#000000"/g)).toHaveLength(2);
  });

  test('formats numbers the way Office does', () => {
    expect(formatNumber(0.256, '0%')).toBe('26%');
    expect(formatNumber(1234.5, '#,##0.00')).toBe('1,234.50');
    expect(formatNumber(1234.5, '"$"#,##0')).toBe('$1,235');
    expect(formatNumber(-3, '0;(0)')).toBe('(3)');
    expect(formatNumber(2.5, '0.0 "kg"')).toBe('2.5 kg');
    expect(formatNumber(0.1 + 0.2, 'General')).toBe('0.3');
    expect(formatNumber(1500000, '#,##0,,"M"')).toBe('2M');
  });

  test('never lets the file write markup, whichever of its words or values spells some', () => {
    const bad = '&quot;&gt;&lt;script&gt;alert(1)&lt;/script&gt;&lt;a href=&quot;x&quot; onclick=&quot;x';
    const colour = `<c:spPr><a:solidFill><a:srgbClr val="${bad}"/></a:solidFill><a:ln w="${bad}"><a:solidFill><a:schemeClr val="${bad}"/></a:solidFill><a:prstDash val="${bad}"/></a:ln></c:spPr>`;
    const labels = `<c:dLbls><c:numFmt formatCode="${bad}" sourceLinked="0"/><c:showVal val="1"/><c:showCatName val="1"/><c:showSerName val="1"/><c:separator>${bad}</c:separator></c:dLbls>`;
    const words = `<c:txPr><a:bodyPr rot="${bad}"/><a:p><a:pPr><a:defRPr sz="${bad}"><a:latin typeface="${bad}"/></a:defRPr></a:pPr></a:p></c:txPr>`;
    const title = `<c:title><c:tx><c:rich><a:p><a:r><a:rPr sz="${bad}"><a:latin typeface="${bad}"/></a:rPr><a:t>${bad}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
    const axes = `<c:catAx><c:axId val="1"/>${title}${words}${colour}</c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:max val="${bad}"/></c:scaling>${title}<c:numFmt formatCode="${bad}" sourceLinked="0"/>${words}${colour}</c:valAx>`;
    for (const kind of ['bar', 'line', 'area', 'pie', 'doughnut', 'radar']) {
      const doc = parse(`<c:chartSpace ${NS}><c:chart>${title}<c:plotArea><c:${kind}Chart>${series(bad, [bad, 'b'], [1, 2], colour + labels)}<c:axId val="1"/><c:axId val="2"/></c:${kind}Chart>${axes}${colour}</c:plotArea><c:legend><c:legendPos val="${bad}"/>${words}</c:legend></c:chart>${words}${colour}</c:chartSpace>`);
      const svg = chartSvg(doc, 400, 300);
      const page = new DOMParser().parseFromString(svg, 'text/html');
      expect(page.body.textContent, kind).toContain('<script>');
      const drawn = [...page.body.querySelectorAll('*')];
      expect(new Set(drawn.map((el) => el.localName)).isSubsetOf(new Set(['svg', 'title', 'g', 'rect', 'path', 'line', 'polygon', 'polyline', 'circle', 'text', 'tspan', 'defs', 'clippath'])), kind).toBe(true);
      expect(drawn.flatMap((el) => el.getAttributeNames()).filter((name) => /^on|href/i.test(name)), kind).toEqual([]);
    }
  });

  test('has nothing for a kind it does not draw, an empty chart, or no room', () => {
    expect(chartSvg(chart(`<c:surfaceChart>${series('S', ['a'], [1])}</c:surfaceChart>`), 300, 200)).toBeNull();
    expect(chartSvg(chart('<c:barChart><c:barDir val="col"/></c:barChart>'), 300, 200)).toBeNull();
    expect(chartSvg(chart(`<c:pieChart>${series('S', ['a'], [1])}</c:pieChart>`), 10, 10)).toBeNull();
    expect(chartSvg(null, 300, 200)).toBeNull();
  });
});
