# Third-party notices

pptx-dom-renderer is released under the MIT License (see [LICENSE](LICENSE)).
One file in it, `src/data/officePresetGeometry.js`, is built from other
people's work, which keeps its own terms. It is listed here with where it came
from and how it was changed.

The two other packages the renderer works with are not included in this
repository: [JSZip](https://github.com/Stuk/jszip) (MIT or GPL-3.0, your
choice) is installed as a dependency, and [KaTeX](https://github.com/KaTeX/KaTeX)
(MIT) is optional and supplied by your own page.

## `src/data/officePresetGeometry.js`

This file holds the definitions of every Office preset shape and every WordArt
text bend. Both sets are part of the Office Open XML standard,
[ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/).
Section 9.4 of the Ecma bylaws makes the standard available to all interested
parties without restriction, and Microsoft and Adobe have granted patent
licenses to it.

**Changes made:** the definitions were converted from XML into JavaScript
data. Each shape's adjust values, guide formulas, paths and text box were kept
as written; its handles and connection points were left out.

### Preset shapes: from Apache POI

- Source: `presetShapeDefinitions.xml`, as shipped by
  [Apache POI](https://github.com/apache/poi) at commit
  `338882ac8898df5c13a7d15f533204c5dd8607d6`, path
  `poi/src/main/resources/org/apache/poi/sl/draw/geom/presetShapeDefinitions.xml`
  (sha256 `4a762444d8d85876881c02a5b1dedf6f73006fcd8acb7b4e393435615b37c780`).
- License: Apache License, Version 2.0. The full text is in
  [licenses/Apache-2.0.txt](licenses/Apache-2.0.txt).
- The part of Apache POI's NOTICE file that applies to this data:

  ```
  Apache POI
  Copyright 2003-2025 The Apache Software Foundation

  This product includes software developed at
  The Apache Software Foundation (https://www.apache.org/).
  ```

- Apache POI's own license file says of these definitions: "The Office Open
  XML schema definitions used by Apache POI are a part of the Office Open XML
  ECMA Specification (ECMA-376). As defined in section 9.4 of the ECMA bylaws,
  this specification is available to all interested parties without
  restriction."

### WordArt text bends: from LibreOffice

- Source: `presetTextWarpDefinitions.xml`, as kept in the
  [LibreOffice core repository](https://github.com/LibreOffice/core) at commit
  `49f62ab95eeffd0ed4d19eca4c9abffa6e2cf84f`, path
  `oox/source/export/presetTextWarpDefinitions.xml`
  (sha256 `3948968d5539d576a5cb4407367fc978168cd6e90e0a822dccacdbbd4543c391`).
- The file carries no license header of its own; it reproduces the ECMA-376
  definitions of the text bends. The LibreOffice repository is licensed under
  the [Mozilla Public License 2.0](https://www.mozilla.org/MPL/2.0/), and the
  source file is available at the commit above.
