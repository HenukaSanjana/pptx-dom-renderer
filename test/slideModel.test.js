// One slide read into plain data, from a small deck built here: placeholders
// take their place and text style from the layout and master, a layout's
// colour map swaps the slide's colours, the background falls back to
// "background 1", master graphics can be hidden, hidden shapes are skipped,
// groups place their children, and links keep to web addresses and slides.

import JSZip from 'jszip';
import { describe, expect, test } from 'vitest';
import { hexOf } from '../src/slides/slideColour.js';
import { loadSlideLayers } from '../src/slides/slideLayers.js';
import { readSlideModel } from '../src/slides/slideModel.js';
import { openSlidePackage } from '../src/slides/slidePackage.js';

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (items) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items
  .map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;

const THEME = `<a:theme ${NS} name="T"><a:themeElements>
<a:clrScheme name="c"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="222222"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>
<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
<a:fontScheme name="f"><a:majorFont><a:latin typeface="Heading Face"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Body Face"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="m"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
</a:themeElements></a:theme>`;

const xfrm = (x, y, w, h, extra = '') => `<a:xfrm${extra}><a:off x="${x * 12700}" y="${y * 12700}"/><a:ext cx="${w * 12700}" cy="${h * 12700}"/></a:xfrm>`;
const ph = (type, idx) => `<p:nvSpPr><p:cNvPr id="9" name="ph"/><p:cNvSpPr/><p:nvPr><p:ph${type ? ` type="${type}"` : ''}${idx !== undefined ? ` idx="${idx}"` : ''}/></p:nvPr></p:nvSpPr>`;
const plainNv = (hidden = false) => `<p:nvSpPr><p:cNvPr id="5" name="s"${hidden ? ' hidden="1"' : ''}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`;
const tree = (shapes) => `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>`;

const MASTER = `<p:sldMaster ${NS}>${tree(`
<p:sp>${ph('title')}<p:spPr>${xfrm(10, 10, 600, 60)}</p:spPr><p:txBody><a:bodyPr anchor="b"/><a:lstStyle/><a:p><a:r><a:t>Master title</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp>${ph('body', 1)}<p:spPr>${xfrm(10, 100, 600, 300)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Master body</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp>${plainNv()}<p:spPr>${xfrm(0, 500, 720, 40)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></p:spPr></p:sp>`)}
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>
<p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:defRPr sz="2800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:bodyStyle>
<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`;

const layout = (swap, showMaster = true) => `<p:sldLayout ${NS}${showMaster ? '' : ' showMasterSp="0"'}>${tree(`
<p:sp>${ph('title')}<p:spPr>${xfrm(50, 20, 500, 80)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>Click to add title</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp>${ph(undefined, 1)}<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Click to add text</a:t></a:r></a:p></p:txBody></p:sp>`)}
<p:clrMapOvr>${swap ? '<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' : '<a:masterClrMapping/>'}</p:clrMapOvr></p:sldLayout>`;

const SLIDE = (shapes, attrs = '') => `<p:sld ${NS}${attrs}>${tree(shapes)}<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

async function deck(slideXml, { swap = false, showMaster = true, slideRels = [], theme = THEME, themeRels = null, files = {} } = {}) {
  const zip = new JSZip();
  for (const [name, content] of Object.entries(files)) zip.file(name, content);
  zip.file('ppt/presentation.xml', `<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/>
<p:defaultTextStyle><a:lvl1pPr><a:defRPr sz="1800"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', rels([['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide1.xml'], ['rId3', 'theme', 'theme/theme1.xml']]));
  zip.file('ppt/theme/theme1.xml', theme);
  if (themeRels) zip.file('ppt/theme/_rels/theme1.xml.rels', rels(themeRels));
  zip.file('ppt/media/bg.png', new Uint8Array([1, 2, 3]));
  zip.file('ppt/slideMasters/slideMaster1.xml', MASTER);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels([['rId1', 'theme', '../theme/theme1.xml']]));
  zip.file('ppt/slideLayouts/slideLayout1.xml', layout(swap, showMaster));
  zip.file('ppt/slideLayouts/_rels/slideLayout1.xml.rels', rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
  zip.file('ppt/slides/slide1.xml', slideXml);
  zip.file('ppt/slides/_rels/slide1.xml.rels', rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ...slideRels]));
  const pkg = await openSlidePackage(await zip.generateAsync({ type: 'arraybuffer' }));
  const layers = await loadSlideLayers(pkg, pkg.slidePaths[0]);
  return { pkg, model: readSlideModel(layers, { index: 0, count: 1, slideIndexOf: () => -1, defaultTextStyle: pkg.defaultTextStyle }) };
}

const firstText = (item) => item.text.paras[0].runs[0];

describe('readSlideModel', () => {
  test('gives a placeholder its layout’s place and its master’s text style, and draws no placeholder of its own', async () => {
    const { pkg, model } = await deck(SLIDE(`
<p:sp>${ph('title')}<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>
<p:sp>${ph(undefined, 1)}<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Point</a:t></a:r></a:p></p:txBody></p:sp>`));
    expect(pkg.width).toBe(720);
    expect(pkg.height).toBe(540);
    // The master's own bar, then the slide's two placeholders.
    expect(model.items.map((i) => i.kind)).toEqual(['shape', 'shape', 'shape']);
    const [bar, title, body] = model.items;
    expect(hexOf(bar.fill.colour)).toBe('ed7d31');
    expect(title).toMatchObject({ x: 50, y: 20, w: 500, h: 80 });
    expect(firstText(title)).toMatchObject({ text: 'Hello', size: 40, fonts: { latin: 'Heading Face' } });
    expect(title.text.paras[0].align).toBe('center');
    // The master's body anchor is not the title's: the title's comes from the master title.
    expect(title.text.anchor).toBe('b');
    // The body has no place on the slide or layout: the master's.
    expect(body).toMatchObject({ x: 10, y: 100, w: 600, h: 300 });
    expect(firstText(body)).toMatchObject({ size: 28, fonts: { latin: 'Body Face' } });
    expect(body.text.paras[0]).toMatchObject({ marL: 18, indent: -18, lineSpacing: { pct: 0.9 } });
    expect(hexOf(model.background.colour)).toBe('ffffff');
  });

  test('swaps the slide’s colours when its layout says so — the background included', async () => {
    const { model } = await deck(SLIDE(`
<p:sp>${plainNv()}<p:spPr>${xfrm(0, 0, 100, 50)}<a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Words</a:t></a:r></a:p></p:txBody></p:sp>`), { swap: true });
    expect(hexOf(model.background.colour)).toBe('000000');
    const shape = model.items.at(-1);
    expect(hexOf(shape.fill.colour)).toBe('000000');
    expect(hexOf(firstText(shape).colour)).toBe('ffffff');
  });

  test('leaves out hidden shapes, and master graphics when the slide or layout hides them', async () => {
    const shapes = `<p:sp>${plainNv(true)}<p:spPr>${xfrm(0, 0, 10, 10)}</p:spPr></p:sp>
<p:sp>${plainNv()}<p:spPr>${xfrm(0, 0, 10, 10)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
    expect((await deck(SLIDE(shapes))).model.items).toHaveLength(2);
    expect((await deck(SLIDE(shapes, ' showMasterSp="0"'))).model.items).toHaveLength(1);
    expect((await deck(SLIDE(shapes), { showMaster: false })).model.items).toHaveLength(1);
  });

  test('places a group’s children in its own box and takes a shape style’s fill, line and font', async () => {
    const { model } = await deck(SLIDE(`
<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="${100 * 12700}" y="${100 * 12700}"/><a:ext cx="${200 * 12700}" cy="${100 * 12700}"/><a:chOff x="0" y="0"/><a:chExt cx="${100 * 12700}" cy="${50 * 12700}"/></a:xfrm></p:grpSpPr>
<p:sp>${plainNv()}<p:spPr>${xfrm(50, 0, 50, 50, ' rot="5400000" flipH="1"')}<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 30000"/></a:avLst></a:prstGeom></p:spPr>
<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>In</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp>`));
    const group = model.items.at(-1);
    expect(group).toMatchObject({ kind: 'group', x: 100, y: 100, w: 200, h: 100 });
    const [child] = group.items;
    expect(child).toMatchObject({ x: 100, y: 0, w: 100, h: 100, rot: 90, flipH: true });
    expect(child.geometry.adjust).toEqual({ adj: 30000 });
    expect(hexOf(child.fill.colour)).toBe('4472c4');
    expect(child.line.width).toBe(2);
    expect(hexOf(child.line.fill.colour)).not.toBe('4472c4');
    expect(firstText(child)).toMatchObject({ fonts: { latin: 'Body Face' } });
    expect(hexOf(firstText(child).colour)).toBe('ffffff');
  });

  test('scales a group inside a scaled group to the box it is drawn at', async () => {
    const group = (id, [x, y, w, h], [cw, ch], inner) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/><a:chOff x="0" y="0"/><a:chExt cx="${cw}" cy="${ch}"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;
    // The outer group doubles its children; the inner one is drawn 20 × 20 pt.
    const { model } = await deck(SLIDE(group(3, [0, 0, 200 * 12700, 200 * 12700], [100 * 12700, 100 * 12700],
      group(4, [0, 0, 10 * 12700, 10 * 12700], [10 * 12700, 10 * 12700],
        `<p:sp>${plainNv()}<p:spPr>${xfrm(5, 0, 5, 10)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp>`))));
    const inner = model.items.at(-1).items[0];
    expect(inner).toMatchObject({ kind: 'group', w: 20, h: 20 });
    expect(inner.items[0]).toMatchObject({ x: 10, y: 0, w: 10, h: 20 });
  });

  test('draws a SmartArt from its saved drawing — its words in their own box — else as a plain list', async () => {
    const DGM = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(100, 50, 300, 200)}
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds ${DGM} r:dm="rId7" r:lo="rId8" r:qs="rId9" r:cs="rId10"/></a:graphicData></a:graphic></p:graphicFrame>`;
    const word = (id, text, type = '') => `<dgm:pt modelId="${id}"${type ? ` type="${type}"` : ''}><dgm:t><a:bodyPr/><a:p>${text ? `<a:r><a:t>${text}</a:t></a:r>` : ''}</a:p></dgm:t></dgm:pt>`;
    const data = (withDrawing) => `<dgm:dataModel ${DGM}><dgm:ptLst>${word(0, '', 'doc')}${word(1, 'Top</a:t></a:r></a:p><a:p><a:r><a:t>Second line')}${word(2, 'Under')}<dgm:pt modelId="3" type="parTrans"/></dgm:ptLst>
<dgm:cxnLst><dgm:cxn modelId="10" srcId="0" destId="1" srcOrd="0"/><dgm:cxn modelId="11" srcId="1" destId="2" srcOrd="0"/></dgm:cxnLst>
${withDrawing ? '<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt relId="rId11"/></a:ext></dgm:extLst>' : ''}</dgm:dataModel>`;
    const drawing = `<dsp:drawing ${DGM}><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>
<dsp:sp modelId="a"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>${xfrm(10, 20, 100, 50)}<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></dsp:spPr>
<dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Top</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm><a:off x="${20 * 12700}" y="${30 * 12700}"/><a:ext cx="${80 * 12700}" cy="${30 * 12700}"/></dsp:txXfrm></dsp:sp>
</dsp:spTree></dsp:drawing>`;
    const slideRels = [['rId7', 'diagramData', '../diagrams/data1.xml'], ['rId11', 'diagramDrawing', '../diagrams/drawing1.xml']];

    const drawn = (await deck(SLIDE(frame), { slideRels, files: { 'ppt/diagrams/data1.xml': data(true), 'ppt/diagrams/drawing1.xml': drawing } })).model.items;
    const [shape, words] = drawn.slice(-2);
    expect(shape).toMatchObject({ kind: 'shape', x: 110, y: 70, w: 100, h: 50, text: null });
    expect(hexOf(shape.fill.colour)).toBe('4472c4');
    expect(words).toMatchObject({ kind: 'shape', x: 120, y: 80, w: 80, h: 30, fill: { type: 'none' } });
    expect(firstText(words).text).toBe('Top');

    const listed = (await deck(SLIDE(frame), { slideRels, files: { 'ppt/diagrams/data1.xml': data(false) } })).model.items.at(-1);
    expect(listed).toMatchObject({ kind: 'shape', x: 100, y: 50, w: 300, h: 200 });
    // A point's second line goes on under its bullet, with none of its own.
    expect(listed.text.paras.map((p) => [p.runs[0].text, p.level, p.bullet?.text])).toEqual([['Top', 0, '•'], ['Second line', 0, undefined], ['Under', 1, '•']]);
    expect(listed.text.paras[1].marL).toBe(listed.text.paras[0].marL);
    expect(listed.text.paras[1].indent).toBe(0);
  });

  test('takes an equation as maths when it can be read, else the picture PowerPoint saved of it', async () => {
    const MATH = 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
    const alt = (inner) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice ${MATH} Requires="a14">
<p:sp>${plainNv()}<p:spPr>${xfrm(10, 10, 300, 60)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Area </a:t></a:r>
<a14:m><m:oMath><m:r><a:rPr sz="2400"/><m:t>𝐴=𝜋</m:t></m:r>${inner}</m:oMath></a14:m></a:p></p:txBody></p:sp></mc:Choice>
<mc:Fallback><p:sp>${plainNv()}<p:spPr>${xfrm(10, 10, 300, 60)}<a:blipFill><a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>`;
    const slideRels = [['rId5', 'image', '../media/eq.png']];
    const read = (await deck(SLIDE(alt('<m:sSup><m:e><m:r><m:t>𝑟</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>')), { slideRels })).model.items.at(-1);
    const [words, maths] = read.text.paras[0].runs;
    expect(words.text).toBe('Area ');
    expect(maths).toMatchObject({ kind: 'math', latex: 'A=\\pi {r}^{2}', display: false, text: 'A=πr^2', size: 24 });
    const unknown = (await deck(SLIDE(alt('<m:sparkle/>')), { slideRels })).model.items.at(-1);
    expect(unknown.fill).toMatchObject({ type: 'picture', media: 'ppt/media/eq.png' });
  });

  test('marks a video or a sound: the copy saved inside, or none for one only linked', async () => {
    const pic = (file) => `<p:pic><p:nvPicPr><p:cNvPr id="2" name="clip"/><p:cNvPicPr/><p:nvPr>${file}
<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId20"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>
<p:blipFill><a:blip r:embed="rId22"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(10, 10, 100, 60)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    // PowerPoint 2010's saved copy first, then the file's own link.
    const saved = await deck(SLIDE(pic('<a:videoFile r:link="rId21"/>')), {
      slideRels: [['rId20', 'media', '../media/media2.mp4'], ['rId21', 'video', '../media/media1.mp4'], ['rId22', 'image', '../media/image1.png']],
    });
    expect(saved.model.items.at(-1).clip).toEqual({ kind: 'video', path: 'ppt/media/media2.mp4' });
    const own = await deck(SLIDE(pic('<a:videoFile r:link="rId21"/>')), {
      slideRels: [['rId21', 'video', '../media/media1.mp4'], ['rId22', 'image', '../media/image1.png']],
    });
    expect(own.model.items.at(-1).clip).toEqual({ kind: 'video', path: 'ppt/media/media1.mp4' });
    const linked = await deck(SLIDE(pic('<a:audioFile r:link="rId21"/>')), {
      slideRels: [['rId21', 'audio', 'file:///C:/sound.mp3', true], ['rId22', 'image', '../media/image1.png']],
    });
    expect(linked.model.items.at(-1).clip).toEqual({ kind: 'audio', path: null });
  });

  test('keeps a picture’s alt text on one line, the older title when it has none, and nothing for a decorative one', async () => {
    const decorative = '<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative" val="1"/></a:ext></a:extLst>';
    const pic = (attrs, inside = '') => `<p:pic><p:nvPicPr><p:cNvPr id="2" name="Picture 2" ${attrs}>${inside}</p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
<p:blipFill><a:blip r:embed="rId22"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(10, 10, 100, 60)}</p:spPr></p:pic>`;
    const { model } = await deck(SLIDE([
      pic('descr="A red apple&#10; on a table" title="Apple"'), pic('title="Company logo"'), pic('descr="A thin line"', decorative), pic(''),
    ].join('')), { slideRels: [['rId22', 'image', '../media/image1.png']] });
    expect(model.items.slice(-4).map((item) => item.alt)).toEqual(['A red apple on a table', 'Company logo', undefined, undefined]);
  });

  test('shows an old embedded object by the picture PowerPoint 2007 kept in its VML drawing', async () => {
    const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(40, 30, 200, 100)}
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj spid="_x0000_s1026" name="Chart" r:id="rId8" imgW="1" imgH="1" progId="MSGraph.Chart.8"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`;
    // VML need not be well-formed: an unclosed <br> is read past.
    const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><br>
<v:shape id="Object_x0020_2" o:spid="_x0000_s1026" type="#_x0000_t75"><v:imagedata o:relid="rId1" o:title=""/></v:shape></xml>`;
    const { model } = await deck(SLIDE(frame), {
      slideRels: [['rId8', 'oleObject', '../embeddings/oleObject1.bin'], ['rId9', 'vmlDrawing', '../drawings/vmlDrawing1.vml']],
      files: { 'ppt/drawings/vmlDrawing1.vml': vml, 'ppt/drawings/_rels/vmlDrawing1.vml.rels': rels([['rId1', 'image', '../media/image1.emf']]) },
    });
    expect(model.items.at(-1)).toMatchObject({ kind: 'picture', x: 40, y: 30, w: 200, h: 100, fill: { type: 'picture', media: 'ppt/media/image1.emf' } });
  });

  test('keeps a link to a web address or a slide, coloured as a link, and numbers the slide', async () => {
    const { model } = await deck(SLIDE(`
<p:sp>${plainNv()}<p:spPr>${xfrm(0, 0, 200, 50)}</p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0"><a:normAutofit fontScale="80000" lnSpcReduction="10000"/></a:bodyPr><a:lstStyle/>
<a:p><a:r><a:rPr><a:hlinkClick r:id="rId9"/></a:rPr><a:t>Site</a:t></a:r><a:r><a:rPr><a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=firstslide"/></a:rPr><a:t>Start</a:t></a:r>
<a:fld id="{1}" type="slidenum"><a:t>‹#›</a:t></a:fld></a:p></p:txBody></p:sp>`), { slideRels: [['rId9', 'hyperlink', 'https://example.org/a', true]] });
    const text = model.items.at(-1).text;
    const [site, start, number] = text.paras[0].runs;
    expect(site).toMatchObject({ link: 'https://example.org/a', underline: 'sng' });
    expect(hexOf(site.colour)).toBe('0563c1');
    expect(start.link).toBe('#slide-1');
    expect(number.text).toBe('1');
    expect(text).toMatchObject({ wrap: false, insets: { l: 0 }, autofit: { kind: 'norm', scale: 0.8, lineReduce: 0.1 } });
  });

  test('keeps a link in its words’ own colour when the slide asks for it', async () => {
    const keep = '<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>';
    const { model } = await deck(SLIDE(`
<p:sp>${plainNv()}<p:spPr>${xfrm(0, 0, 200, 50)}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>
<a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:hlinkClick r:id="rId9">${keep}</a:hlinkClick></a:rPr><a:t>Own</a:t></a:r>
<a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:hlinkClick r:id="rId9"/></a:rPr><a:t>Theme</a:t></a:r></a:p></p:txBody></p:sp>`), { slideRels: [['rId9', 'hyperlink', 'https://example.org/a', true]] });
    const [own, theme] = model.items.at(-1).text.paras[0].runs;
    expect([own.link, own.underline, hexOf(own.colour)]).toEqual(['https://example.org/a', 'sng', 'ff0000']);
    expect(hexOf(theme.colour)).toBe('0563c1');
  });

  test('finds a picture in a theme background beside the theme, not the slide', async () => {
    const theme = THEME.replace(/<a:bgFillStyleLst>[\s\S]*<\/a:bgFillStyleLst>/,'<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></a:bgFillStyleLst>');
    const slide = SLIDE('').replace('<p:cSld>', '<p:cSld><p:bg><p:bgRef idx="1003"><a:schemeClr val="bg1"/></p:bgRef></p:bg>');
    const { model } = await deck(slide, { theme, themeRels: [['rId1', 'image', '../media/bg.png']] });
    expect(model.background).toMatchObject({ type: 'picture', media: 'ppt/media/bg.png' });
    expect(model.media).toContain('ppt/media/bg.png');
  });
});
