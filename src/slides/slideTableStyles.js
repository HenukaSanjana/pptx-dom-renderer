import { parseXml } from '../pptxDeck.js';
import { kids, str } from './slideXml.js';

/**
 * Table styles. PowerPoint writes
 * the definition of every style a deck uses into `ppt/tableStyles.xml`, so the
 * file's own come first. A deck from another program can name one of
 * PowerPoint's built-in styles without its definition; the ones carried here
 * are copied from PowerPoint's own saved copies: the default
 * family, Medium Style 2 (plain and Accent 1–6), and the two "No Style" ones.
 * Any other missing style draws as no style — the cells' own fills and borders.
 */

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const ln = (w, colour) => `<a:ln w="${w}" cmpd="sng"><a:solidFill><a:schemeClr val="${colour}"/></a:solidFill></a:ln>`;
const edges = (line, names) => names.map((n) => `<a:${n}>${line}</a:${n}>`).join('');
const ALL_EDGES = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'];
const font = (colour) => `<a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="${colour}"/>`;
const solid = (colour, tint) => `<a:solidFill><a:schemeClr val="${colour}">${tint ? `<a:tint val="${tint}"/>` : ''}</a:schemeClr></a:solidFill>`;

// Medium Style 2, in one colour (`dk1` for the plain one, else an accent).
function mediumStyle2(id, name, c) {
  const strong = `<a:tcTxStyle b="on">${font('lt1')}</a:tcTxStyle>`;
  const bandFill = `<a:tcStyle><a:tcBdr/><a:fill>${solid(c, 40000)}</a:fill></a:tcStyle>`;
  const plain = '<a:tcStyle><a:tcBdr/></a:tcStyle>';
  const end = (edge) => `${strong}<a:tcStyle><a:tcBdr>${edge ? `<a:${edge}>${ln(38100, 'lt1')}</a:${edge}>` : ''}</a:tcBdr><a:fill>${solid(c)}</a:fill></a:tcStyle>`;
  return `<a:tblStyle ${NS} styleId="${id}" styleName="${name}">`
    + `<a:wholeTbl><a:tcTxStyle>${font('dk1')}</a:tcTxStyle><a:tcStyle><a:tcBdr>${edges(ln(12700, 'lt1'), ALL_EDGES)}</a:tcBdr><a:fill>${solid(c, 20000)}</a:fill></a:tcStyle></a:wholeTbl>`
    + `<a:band1H>${bandFill}</a:band1H><a:band2H>${plain}</a:band2H><a:band1V>${bandFill}</a:band1V><a:band2V>${plain}</a:band2V>`
    + `<a:lastCol>${end(null)}</a:lastCol><a:firstCol>${end(null)}</a:firstCol>`
    + `<a:lastRow>${end('top')}</a:lastRow><a:firstRow>${end('bottom')}</a:firstRow>`
    + '</a:tblStyle>';
}

// The "No Style" pair: plain text in the text colour, with or without a grid.
function noStyle(id, name, grid) {
  const line = grid ? ln(12700, 'tx1') : '<a:ln><a:noFill/></a:ln>';
  return `<a:tblStyle ${NS} styleId="${id}" styleName="${name}"><a:wholeTbl>`
    + '<a:tcTxStyle><a:fontRef idx="minor"><a:scrgbClr r="0" g="0" b="0"/></a:fontRef><a:schemeClr val="tx1"/></a:tcTxStyle>'
    + `<a:tcStyle><a:tcBdr>${edges(line, ALL_EDGES)}</a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle>`
    + '</a:wholeTbl></a:tblStyle>';
}

const BUILT_IN = {
  '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}': () => mediumStyle2('{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}', 'Medium Style 2', 'dk1'),
  '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': () => mediumStyle2('{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}', 'Medium Style 2 - Accent 1', 'accent1'),
  '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}': () => mediumStyle2('{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}', 'Medium Style 2 - Accent 2', 'accent2'),
  '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}': () => mediumStyle2('{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}', 'Medium Style 2 - Accent 3', 'accent3'),
  '{00A15C55-8517-42AA-B614-E9B94910E393}': () => mediumStyle2('{00A15C55-8517-42AA-B614-E9B94910E393}', 'Medium Style 2 - Accent 4', 'accent4'),
  '{7DF18680-E054-41AD-8BC1-D1AEF772440D}': () => mediumStyle2('{7DF18680-E054-41AD-8BC1-D1AEF772440D}', 'Medium Style 2 - Accent 5', 'accent5'),
  '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}': () => mediumStyle2('{93296810-A885-4BE3-A3E7-6D5BEEA58F35}', 'Medium Style 2 - Accent 6', 'accent6'),
  '{2D5ABB26-0587-4C30-8999-92F81FD0307C}': () => noStyle('{2D5ABB26-0587-4C30-8999-92F81FD0307C}', 'No Style, No Grid', false),
  '{5940675A-B579-460E-94D1-54222C63F5DA}': () => noStyle('{5940675A-B579-460E-94D1-54222C63F5DA}', 'No Style, Table Grid', true),
};

const builtIn = new Map();

/**
 * The deck's table styles: `find(id)` → a `tblStyle` element (the file's own,
 * else a built-in one carried here), or null. `root` is `tableStyles.xml`'s
 * root element (or null).
 */
export function tableStyleFinder(root) {
  const own = new Map(kids(root, 'tblStyle').map((el) => [str(el, 'styleId', '').toUpperCase(), el]));
  return (id) => {
    const key = String(id || '').trim().toUpperCase();
    if (!key) return null;
    if (own.has(key)) return own.get(key);
    const make = BUILT_IN[key];
    if (!make) return null;
    if (!builtIn.has(key)) builtIn.set(key, parseXml(make())?.documentElement || null);
    return builtIn.get(key);
  };
}
