import { readFileSync } from 'node:fs';
import JSZip from 'jszip';

/**
 * The sample decks as bytes, for tests: as they are, or with more put on
 * their first slide than the files themselves hold.
 */
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const sampleDeck = (name) => new Uint8Array(readFileSync(`test/fixtures/${name}`));

/**
 * An Office file of the kind before .pptx (or a locked .pptx, which is put
 * inside one): its opening bytes and the names of its parts, nothing more.
 */
export function oldOfficeFile(parts) {
  const bytes = new Uint8Array(512 + 128 * (parts.length + 1));
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  ['Root Entry', ...parts].forEach((name, i) => {
    const at = 512 + 128 * i;
    [...name].forEach((letter, j) => { bytes[at + j * 2] = letter.charCodeAt(0); });
    bytes[at + 64] = (name.length + 1) * 2;
  });
  return bytes;
}

// A text box whose one run is a link, as PowerPoint saves it.
const linkShape = (id, { text, action = '', reflected = false }) => `
  <p:sp>
    <p:nvSpPr><p:cNvPr id="${100 + id}" name="Link ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="100000" y="${id * 500000}"/><a:ext cx="4000000" cy="400000"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${reflected ? '<a:effectLst><a:reflection stA="50000" endPos="50000" dir="5400000" sy="-100000"/></a:effectLst>' : ''}</p:spPr>
    <p:txBody><a:bodyPr/><a:p><a:r>
      <a:rPr lang="en-GB"><a:hlinkClick r:id="rIdLink${id}" action="${action}"/></a:rPr><a:t>${text}</a:t>
    </a:r></a:p></p:txBody>
  </p:sp>`;

// A video, its bytes no video at all: every browser gives up on it.
const VIDEO = `
  <p:pic>
    <p:nvPicPr><p:cNvPr id="200" name="Video" descr="Product demo"/><p:cNvPicPr/>
      <p:nvPr><a:videoFile r:link="rIdVideo"/></p:nvPr></p:nvPicPr>
    <p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
    <p:spPr><a:xfrm><a:off x="6000000" y="3000000"/><a:ext cx="3000000" cy="2000000"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
  </p:pic>`;

// An old Windows picture (EMF): only its header, enough to be known as one.
const PICTURE = VIDEO.replace('<a:videoFile r:link="rIdVideo"/>', '').replace('<a:blip/>', '<a:blip r:embed="rIdEmf"/>').replace('id="200"', 'id="201"');
const emfBytes = () => {
  const bytes = new Uint8Array(108);
  bytes[0] = 1; // the header record
  bytes.set([0x20, 0x45, 0x4d, 0x46], 40); // " EMF"
  return bytes;
};

/**
 * `text-and-bullets.pptx` (three slides) with links on its first slide, each
 * `{ text, to, reflected }` (`to` a web address, or a slide's number), plus a
 * broken video (`video`), an EMF picture (`emf`) or other speaker notes
 * (`notes`) when asked.
 */
export async function deckWithLinks(links, { video = false, emf = false, notes = '' } = {}) {
  const zip = await JSZip.loadAsync(sampleDeck('text-and-bullets.pptx'));
  const shapes = links.map(({ text, to, reflected }, i) => linkShape(i + 1, { text, reflected, action: typeof to === 'number' ? 'ppaction://hlinksldjump' : '' }));
  const rels = links.map(({ to }, i) => (typeof to === 'number'
    ? `<Relationship Id="rIdLink${i + 1}" Type="${REL}/slide" Target="slide${to}.xml"/>`
    : `<Relationship Id="rIdLink${i + 1}" Type="${REL}/hyperlink" Target="${to}" TargetMode="External"/>`));
  if (video) {
    shapes.push(VIDEO);
    rels.push(`<Relationship Id="rIdVideo" Type="${REL}/video" Target="../media/broken.mp4"/>`);
    zip.file('ppt/media/broken.mp4', 'not a video');
  }
  if (emf) {
    shapes.push(PICTURE);
    rels.push(`<Relationship Id="rIdEmf" Type="${REL}/image" Target="../media/old.emf"/>`);
    zip.file('ppt/media/old.emf', emfBytes());
  }
  const edit = async (path, before, added) => {
    const text = await zip.file(path).async('string');
    zip.file(path, text.replace(before, `${added.join('')}${before}`));
  };
  await edit('ppt/slides/slide1.xml', '</p:spTree>', shapes);
  await edit('ppt/slides/_rels/slide1.xml.rels', '</Relationships>', rels);
  if (notes) {
    const path = 'ppt/notesSlides/notesSlide1.xml';
    const text = await zip.file(path).async('string');
    zip.file(path, text.replace('These are speaker notes for the first slide.', notes));
  }
  return zip.generateAsync({ type: 'uint8array' });
}
