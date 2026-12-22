// A slide model drawn as DOM: words stay words (a tag in a run is text,
// never markup), a link is only a data attribute, a picture is the file's
// own bytes cropped as it says, lines get their arrowheads, and what can't
// be drawn is the grey box.

import { afterEach, describe, expect, test, vi } from 'vitest';
import { OFFICE_PRESET_GEOMETRY } from '../src/data/officePresetGeometry.js';
import { hexColour } from '../src/slides/slideColour.js';
import { drawSlide } from '../src/slides/slideDraw.js';

const solid = (hex) => ({ type: 'solid', colour: hexColour(hex) });
const run = (text, extra = {}) => ({
  kind: 'text', text, size: 20, bold: false, italic: false, underline: false, strike: false,
  colour: hexColour('112233'), fonts: { latin: 'Body Face', ea: '', cs: '' }, ...extra,
});
const body = (runs, extra = {}) => ({
  insets: { l: 7.2, t: 3.6, r: 7.2, b: 3.6 }, anchor: 'ctr', anchorCtr: false, wrap: true, vert: 'horz', rot: 0, upright: false,
  columns: { count: 1, gap: 0 }, autofit: { kind: 'none', scale: 1, lineReduce: 0 },
  paras: [{ level: 0, align: 'center', marL: 0, indent: 0, rtl: false, lineSpacing: { pct: 1 }, before: { pts: 0 }, after: { pts: 0 }, endSize: 20, runs }],
  ...extra,
});
const box = { x: 10, y: 20, w: 100, h: 50, rot: 0, flipH: false, flipV: false };
const opts = (extra = {}) => ({
  width: 720, height: 540, mediaUrl: () => null, chartNode: () => null,
  fontStack: (fonts) => `"${fonts.latin}", sans-serif`, linkAttr: 'data-doc-href', idPrefix: 's1', ...extra,
});

describe('drawSlide', () => {
  test('draws the background, a filled shape and its words as text, never markup', () => {
    const slide = drawSlide({
      background: solid('abcdef'),
      items: [{ kind: 'shape', ...box, geometry: null, fill: solid('ff0000'), line: null, text: body([run('<img src=x onerror=alert(1)>'), run('Go', { link: 'https://example.org/' })]) }],
    }, opts());
    expect(slide.style.width).toBe('720px');
    expect(slide.querySelector('.sd-bg rect').getAttribute('fill')).toBe('#abcdef');
    const item = slide.querySelector('.sd-item');
    expect(item.style.left).toBe('10px');
    expect(item.querySelector('path').getAttribute('fill')).toBe('#ff0000');
    expect(slide.querySelector('img')).toBeNull();
    const spans = [...slide.querySelectorAll('.sd-p span')];
    expect(spans[0].textContent).toBe('<img src=x onerror=alert(1)>');
    expect(spans[0].style.fontFamily).toContain('Body Face');
    expect(spans[1].getAttribute('data-doc-href')).toBe('https://example.org/');
    expect(slide.querySelector('[href]')).toBeNull();
    expect(slide.querySelector('.sd-text').style.justifyContent).toBe('center');
  });

  test('crops a picture as the file says, and shows the grey box for one it can’t read', () => {
    const picture = (media) => ({
      kind: 'picture', ...box, geometry: null, line: null,
      fill: { type: 'picture', media, crop: { l: 0.25, t: 0, r: 0.25, b: 0 }, alpha: 0.5, tile: null },
    });
    const slide = drawSlide({ background: { type: 'none' }, items: [picture('ppt/media/a.png'), picture('ppt/media/gone.png')] }, opts({
      mediaUrl: (p) => (p === 'ppt/media/a.png' ? 'blob:pic' : null),
    }));
    const img = slide.querySelector('img');
    expect(img.getAttribute('src')).toBe('blob:pic');
    expect(img.style.width).toBe('200px');
    expect(img.style.left).toBe('-50px');
    expect(img.style.opacity).toBe('0.5');
    expect(slide.querySelectorAll('.doc-missing')).toHaveLength(1);
  });

  test('draws bent WordArt words one letter at a time, each placed by its matrix', () => {
    const text = { ...body([run('Arc'), { kind: 'br', size: 18 }, run('Up')]), warp: { prst: 'textArchUp', adjust: {} } };
    const shape = { kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text };
    const drawn = drawSlide({ background: { type: 'none' }, items: [shape] }, opts({
      metrics: ({ size }) => ({ ascent: size * 0.75, descent: size * 0.25 }),
    }));
    const layer = drawn.querySelector('.sd-text.sd-warp');
    const letters = [...layer.querySelectorAll('.sd-glyph')];
    expect(letters.map((s) => s.textContent).join('')).toBe('ArcUp');
    expect(layer.querySelectorAll('br')).toHaveLength(1);
    expect(letters.every((s) => /^matrix\(/.test(s.style.transform))).toBe(true);
    expect(letters[0].style.lineHeight).toBe(`${run('A').size}px`);
    // No bend: the words are a paragraph as ever.
    const plain = drawSlide({ background: { type: 'none' }, items: [{ ...shape, text: body([run('Arc')]) }] }, opts());
    expect(plain.querySelector('.sd-glyph')).toBeNull();
  });

  test('draws an equation through `mathNode` at its size, or its words when it can’t be drawn', () => {
    const maths = { ...run('A=πr2'), kind: 'math', latex: 'A=\\pi r^2', display: true };
    const shape = { kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text: body([maths]) };
    const seen = [];
    const drawn = drawSlide({ background: { type: 'none' }, items: [shape] }, opts({
      mathNode: (latex, display) => {
        seen.push([latex, display]);
        const el = document.createElement('span');
        el.className = 'katex';
        return el;
      },
    }));
    expect(seen).toEqual([['A=\\pi r^2', true]]);
    const span = drawn.querySelector('.sd-math');
    expect(span.querySelector('.katex')).not.toBeNull();
    expect(parseFloat(span.style.fontSize)).toBeCloseTo(maths.size / 1.21, 1);
    const plain = drawSlide({ background: { type: 'none' }, items: [shape] }, opts());
    expect(plain.querySelector('.sd-math')).toBeNull();
    expect(plain.querySelector('.sd-p').textContent).toContain('A=πr2');
  });

  test('plays a video over its poster and a sound under its icon; a linked one is the grey box', () => {
    const clip = (kind, clipPath, at = box) => ({
      kind: 'picture', ...at, geometry: null, line: null,
      fill: { type: 'picture', media: 'ppt/media/poster.png', crop: { l: 0, t: 0, r: 0, b: 0 }, alpha: 1, tile: null },
      clip: { kind, path: clipPath },
    });
    const urls = { 'ppt/media/poster.png': 'blob:poster', 'ppt/media/media1.mp4': 'blob:video', 'ppt/media/media2.mp3': 'blob:sound' };
    const slide = drawSlide({
      background: { type: 'none' },
      items: [
        clip('video', 'ppt/media/media1.mp4'),
        clip('audio', 'ppt/media/media2.mp3', { ...box, x: 0, y: 500, w: 40, h: 40 }),
        clip('video', null),
      ],
    }, opts({ mediaUrl: (p) => urls[p] || null }));
    const video = slide.querySelector('video');
    expect(video.getAttribute('src')).toBe('blob:video');
    expect(video.getAttribute('poster')).toBe('blob:poster');
    expect(video.hasAttribute('controls')).toBe(true);
    expect(video.style.width).toBe('100%');
    const audio = slide.querySelector('audio');
    expect(audio.getAttribute('src')).toBe('blob:sound');
    // At the slide's foot the bar goes above the icon, and stays on the slide.
    expect(audio.style.top).toBe('-40px');
    expect(audio.style.left).toBe('0px');
    expect(slide.querySelectorAll('.sd-item')[1].querySelector('img').getAttribute('src')).toBe('blob:poster');
    expect(slide.querySelectorAll('.doc-missing')).toHaveLength(1);
    expect(slide.querySelectorAll('video')).toHaveLength(1);
  });

  test('gives a line its arrowheads, each with an id of its own', () => {
    const line = { width: 2, fill: solid('000000'), dash: [4, 3], cap: 'butt', join: 'round', head: { type: 'oval', w: 'med', len: 'med' }, tail: { type: 'triangle', w: 'lg', len: 'lg' } };
    const slide = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'shape', ...box, h: 0, geometry: { def: OFFICE_PRESET_GEOMETRY.line, adjust: null }, fill: { type: 'none' }, line, text: null }],
    }, opts());
    const path = slide.querySelector('path');
    expect(path.getAttribute('stroke-dasharray')).toBe('8 6');
    const ids = [...slide.querySelectorAll('marker')].map((m) => m.id);
    expect(ids).toEqual(['s1-m1', 's1-m2']);
    expect(slide.querySelector('marker ellipse')).not.toBeNull();
  });

  test('hangs a bullet out by the first-line indent — a box without a measurer, plain text with one', () => {
    const para = (extra) => body([run('Point')], { paras: [{ ...body([]).paras[0], align: 'left', marL: 27, indent: -27, defTab: 72, tabs: [],
      bullet: { kind: 'char', text: '•', size: 20, fonts: { latin: 'Arial', ea: '', cs: '' }, colour: hexColour('ff0000'), bold: false }, runs: [run('Point')], ...extra }] });
    const item = (text) => ({ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text });
    const plain = drawSlide({ background: { type: 'none' }, items: [item(para())] }, opts()).querySelector('.sd-bullet');
    expect(plain.textContent).toBe('•');
    expect(plain.style.minWidth).toBe('27px');
    expect(plain.style.color).toBe('rgb(255, 0, 0)');
    const measured = drawSlide({ background: { type: 'none' }, items: [item(para())] }, opts({ measure: () => 7 })).querySelector('.sd-bullet');
    expect(measured.classList.contains('is-text')).toBe(true);
    expect(measured.style.marginRight).toBe('20px');
    // Wider than the indent: the words move on to the next tab stop (72 px).
    const wide = drawSlide({ background: { type: 'none' }, items: [item(para())] }, opts({ measure: () => 40 })).querySelector('.sd-bullet');
    expect(wide.style.marginRight).toBe('32px');
  });

  test('draws a tab as a gap to its stop when it can measure, else as the browser’s own tab', () => {
    const tabbed = body([run('a\tb\tc')], { paras: [{ ...body([]).paras[0], align: 'left', defTab: 72, bullet: null,
      tabs: [{ pos: 100, align: 'left' }, { pos: 200, align: 'right' }], runs: [run('a\tb\tc')] }] });
    const item = { kind: 'shape', ...box, w: 300, geometry: null, fill: { type: 'none' }, line: null, text: tabbed };
    const measured = drawSlide({ background: { type: 'none' }, items: [item] }, opts({ measure: (text) => text.length * 10 }));
    expect([...measured.querySelectorAll('.sd-tab')].map((t) => t.style.width)).toEqual(['90px', '80px']);
    expect(measured.querySelector('.sd-p').textContent).toBe('abc');
    const plain = drawSlide({ background: { type: 'none' }, items: [item] }, opts());
    expect(plain.querySelector('.sd-tab')).toBeNull();
    expect(plain.querySelector('.sd-p').style.tabSize).toBe('72px');
  });

  test('turns sideways text into place, writes East Asian text downwards, and lays out columns', () => {
    const shape = (extra) => ({ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text: body([run('Up')], extra) });
    const sideways = drawSlide({ background: { type: 'none' }, items: [shape({ vert: 'vert270', insets: { l: 0, t: 0, r: 0, b: 0 } })] }, opts()).querySelector('.sd-text');
    expect(sideways.style.transform).toBe('rotate(-90deg)');
    expect([sideways.style.width, sideways.style.height, sideways.style.left, sideways.style.top]).toEqual(['50px', '100px', '25px', '-25px']);
    const down = drawSlide({ background: { type: 'none' }, items: [shape({ vert: 'eaVert' })] }, opts()).querySelector('.sd-text');
    expect(down.style.writingMode).toBe('vertical-rl');
    const cols = drawSlide({ background: { type: 'none' }, items: [shape({ columns: { count: 2, gap: 12 } })] }, opts()).querySelector('.sd-cols');
    expect(cols.style.columnCount).toBe('2');
    expect(cols.style.columnGap).toBe('12px');
  });

  test('draws every run style', () => {
    const styled = run('Look', {
      spacing: 2, baseline: 0.3, caps: 'all', underline: 'dotted', strike: 'dblStrike', highlight: hexColour('ffff00'),
      outline: { width: 1, fill: solid('0000ff') },
      fill: { type: 'gradient', kind: 'linear', angle: 0, stops: [{ pos: 0, colour: hexColour('000000') }, { pos: 1, colour: hexColour('ffffff') }] },
    });
    const span = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text: body([styled]) }],
    }, opts()).querySelector('.sd-p > span');
    expect(span.style.letterSpacing).toBe('2px');
    expect(span.style.textTransform).toBe('uppercase');
    expect(span.style.textDecorationStyle).toBe('dotted');
    expect(span.style.backgroundColor).toBe('rgb(255, 255, 0)');
    expect(span.style.color).toBe('transparent');
    expect(span.style.backgroundImage).toContain('linear-gradient(90deg');
    expect(span.style.top).toBe('-6px');
    expect(span.style.fontSize).toBe('13.33px');
    const strike = span.querySelector('span');
    expect(strike.textContent).toBe('Look');
    expect(strike.style.textDecorationStyle).toBe('double');
  });

  test('puts a piece’s own script face first and tags its language', () => {
    const piece = run('ලංකාව', { script: 'cs', lang: 'si-LK', fonts: { latin: 'Body Face', ea: '', cs: 'Iskoola Pota' } });
    const span = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text: body([piece]) }],
    }, opts({ fontStack: (fonts, script) => `"${script ? fonts[script] : fonts.latin}"` })).querySelector('.sd-p > span');
    expect(span.style.fontFamily.replaceAll('"', '')).toBe('Iskoola Pota');
    expect(span.lang).toBe('si-LK');
  });

  test('keeps words on the middle of a box smaller than its insets', () => {
    const text = body([run('Hi')], { insets: { l: 0, t: 10, r: 0, b: 10 } });
    const el = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'shape', ...box, h: 4, geometry: null, fill: { type: 'none' }, line: null, text }],
    }, opts()).querySelector('.sd-text');
    expect([el.style.top, el.style.height]).toEqual(['2px', '0px']);
  });

  test('draws a shrink-on-overflow box at the size the file saved, as PowerPoint does', () => {
    const text = body([run('Many words')], { autofit: { kind: 'norm', scale: 0.5, lineReduce: 0.2 } });
    const slide = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text }],
    }, opts());
    expect(slide.querySelector('.sd-p > span').style.fontSize).toBe('10px');
    expect(slide.querySelector('.sd-p').style.lineHeight).toBe('0.96');
  });

  test('draws a table as a grid that grows with its words, each rule once, over the cells', () => {
    const line = { width: 2, fill: solid('000000'), compound: null, dash: null, cap: 'butt', join: 'round', head: null, tail: null };
    const table = {
      kind: 'table', ...box, cols: [60, 40], rows: [20, 30], background: null,
      cells: [
        { row: 0, col: 0, rowSpan: 1, colSpan: 2, fill: solid('ff0000'), text: body([run('Head')], { anchor: 'b' }), tlbr: null, bltr: null },
        { row: 1, col: 0, rowSpan: 1, colSpan: 1, fill: null, text: body([run('Up')], { vert: 'vert270' }), tlbr: line, bltr: null },
        { row: 1, col: 1, rowSpan: 1, colSpan: 1, fill: null, text: null, tlbr: null, bltr: null },
      ],
      hLines: [{ at: 1, col: 0, line }, { at: 2, col: 1, line: { ...line, compound: 'dbl' } }],
      vLines: [{ at: 1, row: 1, line }],
    };
    const grid = drawSlide({ background: { type: 'none' }, items: [table] }, opts()).querySelector('.sd-table');
    expect(grid.style.gridTemplateColumns).toBe('60px 40px');
    expect(grid.style.gridTemplateRows).toBe('minmax(20px, auto) minmax(30px, auto)');
    const [head, up] = grid.querySelectorAll('.sd-cell');
    expect(head.style.gridColumn).toBe('1 / span 2');
    expect(head.style.backgroundColor).toBe('rgb(255, 0, 0)');
    expect(head.style.justifyContent).toBe('flex-end');
    expect(head.textContent).toBe('Head');
    expect(up.querySelector('.sd-cell-turned').style.transform).toBe('rotate(180deg)');
    const rules = [...grid.querySelectorAll('.sd-rule')];
    expect(rules.map((r) => r.querySelectorAll('line').length)).toEqual([1, 1, 2, 1]);
    const bottom = rules.find((r) => r.style.gridRow === '2 / span 1' && r.style.gridColumn === '2 / span 1' && r.classList.contains('is-h'));
    expect(bottom.style.alignSelf).toBe('end');
  });

  test('fills a pattern with PowerPoint’s own dots, its grid laid from the slide’s corner', () => {
    const fill = { type: 'pattern', preset: 'pct50', fg: hexColour('000000'), bg: hexColour('ffffff') };
    const slide = drawSlide({ background: { type: 'none' }, items: [{ kind: 'shape', ...box, geometry: null, fill, line: null, text: null }] }, opts());
    const pattern = slide.querySelector('pattern');
    expect(pattern.getAttribute('width')).toBe('6');
    // The box sits at (10, 20): the grid starts 4 and 2 points before it.
    expect([pattern.getAttribute('x'), pattern.getAttribute('y')]).toEqual(['-4', '-2']);
    expect(pattern.querySelector('path').getAttribute('d')).toContain('M0 0h0.75v0.75');
    expect(slide.querySelector('.sd-item > svg > path').getAttribute('fill')).toBe(`url(#${pattern.id})`);
  });

  test('casts a shadow from the drawing, kept on the slide however the box turns, and from words on a bare shape', () => {
    const shadow = { colour: hexColour('000000', 0.5), blur: 4, dx: 0, dy: 3, sx: 1, sy: 1, rotWithShape: false };
    const effects = { outer: shadow, inner: null, glow: null, softEdge: null, reflection: null };
    const slide = drawSlide({
      background: { type: 'none' },
      items: [
        { kind: 'shape', ...box, rot: 90, geometry: null, fill: solid('ff0000'), line: null, text: body([run('In')]), effects },
        { kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text: body([run('Bare')]), effects },
      ],
    }, opts());
    const [filled, bare] = slide.querySelectorAll('.sd-item');
    const fx = filled.querySelector('.sd-fx');
    // Turned a quarter, the box's own "right" is the slide's "down". The blur
    // is halved: `drop-shadow` takes a standard deviation, PowerPoint's number
    // is how far the edge fades (`text-shadow` halves it itself).
    const cast = fx.style.filter.replace('-0px', '0px');
    expect(cast).toMatch(/^drop-shadow\(.*\)$/);
    expect(cast).toContain('3px 0px 2px');
    expect(cast).toContain('rgba(0, 0, 0, 0.5)');
    expect(fx.querySelector('svg')).not.toBeNull();
    expect(filled.querySelector('.sd-text').style.textShadow).toBe('');
    expect(bare.querySelector('.sd-fx')).toBeNull();
    expect(bare.querySelector('.sd-text').style.textShadow).toContain('0px 3px 4px');
  });

  test('draws glow, an inner shadow and soft edges as one filter over the shape', () => {
    const effects = {
      outer: null, reflection: null, softEdge: 5,
      glow: { colour: hexColour('4472c4', 0.4), radius: 10 },
      inner: { colour: hexColour('000000'), blur: 2, dx: 1, dy: 1, sx: 1, sy: 1, rotWithShape: true },
    };
    const slide = drawSlide({ background: { type: 'none' }, items: [{ kind: 'shape', ...box, geometry: null, fill: solid('ff0000'), line: null, text: null, effects }] }, opts());
    const filter = slide.querySelector('filter');
    expect([...filter.children].map((f) => f.localName)).toEqual([
      'feMorphology', 'feGaussianBlur', 'feFlood', 'feComposite',
      'feMorphology', 'feGaussianBlur', 'feComposite',
      'feGaussianBlur', 'feOffset', 'feComposite', 'feFlood', 'feComposite', 'feMerge',
    ]);
    expect([...filter.querySelectorAll('feMergeNode')].map((n) => n.getAttribute('in'))).toEqual(['glow', 'soft', 'inner']);
    expect(slide.querySelector('g[filter] > path').getAttribute('fill')).toBe('#ff0000');
  });

  test('tiles a picture at its own size, and recolours one through a filter', () => {
    const picture = (fill) => ({ kind: 'picture', ...box, geometry: null, line: null, fill: { type: 'picture', media: 'a.png', crop: { l: 0, t: 0, r: 0, b: 0 }, alpha: 1, recolour: [], tile: null, ...fill } });
    const slide = drawSlide({
      background: { type: 'none' },
      items: [
        picture({ tile: { sx: 0.5, sy: 0.5, tx: 0, ty: 0, flip: 'x', align: 'tl' } }),
        picture({ recolour: [{ kind: 'grayscale' }, { kind: 'lum', bright: 0.1, contrast: 0 }] }),
      ],
    }, opts({ mediaUrl: () => 'blob:pic', mediaSize: () => ({ w: 40, h: 30 }) }));
    const pattern = slide.querySelector('pattern');
    // 20 × 15 tiles, every other one turned over.
    expect([pattern.getAttribute('width'), pattern.getAttribute('height')]).toEqual(['40', '15']);
    expect([...pattern.querySelectorAll('image')].map((i) => i.getAttribute('transform'))).toEqual([null, 'translate(40 0) scale(-1 1)']);
    const filter = slide.querySelector('filter');
    expect([...filter.children].map((f) => f.localName)).toEqual(['feColorMatrix', 'feComponentTransfer']);
    expect(filter.querySelector('feFuncR').getAttribute('intercept')).toBe('0.1');
    expect(slide.querySelector('g[filter] > image').getAttribute('href')).toBe('blob:pic');
  });

  test('draws a rectangle gradient as four wedges out from its focus frame', () => {
    const fill = {
      type: 'gradient', kind: 'rect', angle: 0, scaled: false, focus: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 },
      stops: [{ pos: 0, colour: hexColour('ffffff') }, { pos: 1, colour: hexColour('000000') }],
    };
    const slide = drawSlide({ background: { type: 'none' }, items: [{ kind: 'shape', ...box, geometry: null, fill, line: null, text: null }] }, opts());
    const pattern = slide.querySelector('pattern');
    expect(pattern.querySelectorAll('polygon')).toHaveLength(4);
    // The top wedge runs from the middle (white) up to the top edge (black).
    const top = slide.querySelector(pattern.querySelector('polygon').getAttribute('fill').slice(4, -1));
    expect([top.getAttribute('y1'), top.getAttribute('y2')]).toEqual(['25', '0']);
    expect(slide.querySelector('.sd-item > svg > path').getAttribute('fill')).toBe(`url(#${pattern.id})`);
  });

  test('draws a path gradient from its focus out to the circle round its tile, as PowerPoint does', () => {
    const stops = [{ pos: 0, colour: hexColour('6ad1fa') }, { pos: 0.64, colour: hexColour('1f1f1f') }, { pos: 1, colour: hexColour('1f1f1f') }];
    const radial = (fill, geometry = null) => drawSlide({
      background: { type: 'none' }, items: [{ kind: 'shape', ...box, geometry, fill: { type: 'gradient', stops, angle: 0, scaled: false, ...fill }, line: null, text: null }],
    }, opts()).querySelector('radialGradient, linearGradient');
    const attrs = (el, names) => names.map((n) => Number(el.getAttribute(n)));
    // Google Slides' corner glow: the tile reaches a box past the left and the
    // bottom, so the circle is centred on the bottom-left corner.
    const corner = radial({ kind: 'circle', focus: { l: 0, t: 1, r: 1, b: 0 }, tile: { l: -1, t: 0, r: 0, b: -1 } });
    expect(attrs(corner, ['cx', 'cy', 'r', 'fx', 'fy'])).toEqual([0, 50, 111.8, 0, 50]);
    // With no tile, a corner focus is a bright point on the box's own circle.
    const plain = radial({ kind: 'circle', focus: { l: 0, t: 1, r: 1, b: 0 }, tile: { l: 0, t: 0, r: 0, b: 0 } });
    expect(attrs(plain, ['cx', 'cy', 'r', 'fx', 'fy'])).toEqual([50, 25, 55.9, 0, 50]);
    // A pie's gradient is laid over its drawn slice: here the upper-left quarter.
    const pie = { def: OFFICE_PRESET_GEOMETRY.pie, adjust: { adj1: 10800000, adj2: 16200000 } };
    const slice = radial({ kind: 'circle', focus: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 }, tile: { l: 0, t: 0, r: 0, b: 0 } }, pie);
    expect(attrs(slice, ['cx', 'cy', 'fx', 'fy'])).toEqual([25, 12.5, 25, 12.5]);
    const across = radial({ kind: 'linear' }, pie);
    expect(attrs(across, ['x1', 'x2'])).toEqual([0, 50]);
  });

  test('stretches a picture to the file’s frame, past the box when it says so', () => {
    const slide = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'picture', ...box, geometry: null, line: null, fill: { type: 'picture', media: 'a.png', crop: { l: 0, t: 0, r: 0, b: 0 }, alpha: 1, recolour: [], stretch: { l: -0.18, t: 0, r: -0.18, b: 0 }, tile: null } }],
    }, opts({ mediaUrl: () => 'blob:pic' }));
    const img = slide.querySelector('img');
    expect([img.style.left, img.style.width]).toEqual(['-18px', '136px']);
  });

  test('blends a fill overlay with the shape’s own fill alone', () => {
    const overlay = { fill: solid('000080'), blend: 'mult' };
    const slide = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'shape', ...box, geometry: null, fill: solid('ffff00'), line: null, text: null, effects: { outer: null, inner: null, glow: null, softEdge: null, reflection: null, overlay } }],
    }, opts());
    const group = slide.querySelector('.sd-fx');
    expect(group.style.isolation).toBe('isolate');
    const [own, over] = group.querySelectorAll('svg');
    expect(own.querySelector('path').getAttribute('fill')).toBe('#ffff00');
    expect(over.style.mixBlendMode).toBe('multiply');
    expect(over.querySelector('path').getAttribute('fill')).toBe('#000080');
  });

  test('draws pen strokes fitted to their box', () => {
    const ink = { strokes: [{ points: [[100, 200], [300, 300]], colour: 'e71224', alpha: 1, width: 20 }], bounds: { x: 100, y: 200, w: 200, h: 100 } };
    const slide = drawSlide({ background: { type: 'none' }, items: [{ kind: 'ink', ...box, path: 'ppt/ink/ink1.xml' }] }, opts({
      inkStrokes: (p) => (p === 'ppt/ink/ink1.xml' ? ink : null),
    }));
    const line = slide.querySelector('polyline');
    expect(line.getAttribute('points')).toBe('0,0 100,50');
    expect(line.getAttribute('stroke')).toBe('#e71224');
    expect(line.getAttribute('stroke-width')).toBe('10');
  });

  test('cuts a double line’s middle third out with a mask', () => {
    const line = { width: 6, fill: solid('000000'), compound: 'dbl', dash: null, cap: 'butt', join: 'round', head: null, tail: null };
    const slide = drawSlide({ background: { type: 'none' }, items: [{ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line, text: null }] }, opts());
    const mask = slide.querySelector('mask');
    expect([...mask.querySelectorAll('path')].map((pth) => [pth.getAttribute('stroke'), pth.getAttribute('stroke-width')])).toEqual([['white', '6'], ['black', '2']]);
    expect(slide.querySelector('path[mask]').getAttribute('stroke-width')).toBe('6');
  });

  test('draws a chart it is given, and the grey box for one it is not', () => {
    const chart = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    const slide = drawSlide({
      background: { type: 'none' },
      items: [{ kind: 'chart', ...box, path: 'a' }, { kind: 'chart', ...box, path: 'b' }, { kind: 'missing', ...box }],
    }, opts({ chartNode: (p) => (p === 'a' ? chart : null) }));
    expect(slide.contains(chart)).toBe(true);
    expect(slide.querySelectorAll('.doc-missing')).toHaveLength(2);
  });

  test('leaves out the space above the first paragraph and below the last', () => {
    const para = (text) => ({ ...body([run(text)]).paras[0], before: { pts: 6 }, after: { pts: 12 } });
    const text = body([], { paras: [para('One'), para('Two')] });
    const slide = drawSlide({ background: { type: 'none' }, items: [{ kind: 'shape', ...box, geometry: null, fill: { type: 'none' }, line: null, text }] }, opts());
    expect([...slide.querySelectorAll('.sd-p')].map((p) => [p.style.marginTop, p.style.marginBottom])).toEqual([['', '12px'], ['6px', '']]);
  });
});

describe('a reflection', () => {
  afterEach(() => vi.unstubAllGlobals());
  const reflected = () => drawSlide({
    background: { type: 'none' },
    items: [{
      kind: 'shape', ...box, geometry: null, fill: { type: 'pattern', preset: 'pct50', fg: hexColour('000000'), bg: hexColour('ffffff') }, line: null, text: body([run('Up')]),
      effects: { outer: null, inner: null, glow: null, softEdge: null, reflection: { blur: 0, startAlpha: 0.5, startPos: 0, endAlpha: 0, endPos: 0.35, dist: 4, dir: 90, sx: 1, sy: -1 } },
    }],
  }, opts());

  test('is the browser’s own, with no copy of the shape', () => {
    vi.stubGlobal('CSS', { supports: () => true });
    expect(reflected().querySelector('.sd-mirror')).toBeNull();
  });

  test('is a turned-over copy, only for show, where the browser has none', () => {
    vi.stubGlobal('CSS', { supports: () => false });
    const mirror = reflected().querySelector('.sd-mirror');
    expect(mirror.style.transform).toBe('scaleY(-1)');
    expect(mirror.style.top).toBe('54px');
    expect(mirror.textContent).toBe('Up');
    expect(mirror.getAttribute('aria-hidden')).toBe('true');
    expect(mirror.hasAttribute('inert')).toBe(true);
    expect(mirror.querySelector('[id]')).toBeNull();
  });
});
