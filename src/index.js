// pptx-dom-renderer: PowerPoint (.pptx) slides drawn as DOM in the browser.
//
// The easy way: `showPptx` puts a file's slides on the page, ready to scroll.
export { showPptx } from './viewer.js';

// For a page that lays the slides out itself: `openPptxDocument` reads a file
// and gives its slides, each drawn on demand; `closePptxDocument` frees what a
// deck made.
export { closePptxDocument, openPptxDocument, SLIDE_CSS } from './presentation.js';
export { cleanSlideMarkup, LINK_ATTR } from './pageParts.js';
export { PptxError } from './pptxError.js';

// A chart on its own, from a PowerPoint, Word or Excel file's chart part.
export { chartSvg } from './officeChartSvg.js';

// The stages underneath, for a host that draws its own way: open the package,
// load a slide's layers (layout, master, theme), read them into a plain slide
// model, and draw that model as DOM.
export { openSlidePackage } from './slides/slidePackage.js';
export { loadSlideLayers } from './slides/slideLayers.js';
export { readSlideModel } from './slides/slideModel.js';
export { drawSlide } from './slides/slideDraw.js';
