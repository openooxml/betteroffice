# @betteroffice/vsdx

## 0.4.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.

### Patch Changes

- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.
- 1926fdb: VSDX diagrams now shape their text with harfrust, the maintained Rust port of HarfBuzz.
- Updated dependencies [d4cd98a]
- Updated dependencies [4ccbf86]
  - @betteroffice/fonts@0.7.0

## 0.3.3

### Patch Changes

- 9f3b177: VSDX diagrams render faster when shapes inherit many ShapeSheet rows.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 5db4f61: VSDX pages render faster, especially those with many connectors.
- Updated dependencies [05000e6]
  - @betteroffice/fonts@0.6.1

## 0.3.2

### Patch Changes

- ea42a71: Resolving masters and validating VSDX files no longer crashes on circular group references or very long group chains.

## 0.3.1

### Patch Changes

- 8b767d1: With collaboration on, undoing a move, resize, rotation, shape data edit or connector reroute now reaches the other collaborators, so every peer shows the same diagram. Removals stay refused for formulas from the file, cells under a lock, and locks protecting a cell.
- f4c3172: Dashed Visio lines now draw as dashes on screen and in browser PNG exports. The dash length follows the line width, as in native PNG exports; it was clamped to three inches, so dashes looked solid.
- 5041e97: VSDX uses engine glyph outlines by default for registered fonts on screen and in PNG exports. Shaped text shares spacing and positions with wrapping and carets. New public Rust glyph-run items are hidden and internal to the diagram raster crate, not a stable interface.
- d219026: Browser and native PNG rendering now use font outlines for single-style right-to-left diagram lines when the registered font covers the text.
- 04913f8: A WOFF2 font face passed to `openDiagram` or `registerFont` now fails with `unsupported font face codec: woff2` instead of a generic font parse error.
- d9d03c9: Includes a browser worker bundle in the package distribution.
- Updated dependencies [7b2aee7]
- Updated dependencies [3a284a9]
- Updated dependencies [a252262]
- Updated dependencies [e3868a7]
- Updated dependencies [ca6d115]
- Updated dependencies [e452fb5]
- Updated dependencies [2fe9952]
- Updated dependencies [71c52b6]
- Updated dependencies [21815d4]
- Updated dependencies [e163044]
- Updated dependencies [662a971]
  - @betteroffice/fonts@0.6.0

## 0.3.0

### Minor Changes

- ad45f86: Adds opt-in `decodeFontFace` for packed fonts. Format package roots return a promise of `font` and optional `payload` ArrayBuffers; native bindings return byte arrays synchronously. Invalid options and decode errors reject or throw without retrying another decoder.
- f2b448d: Breaking: `exportPng(pageIndex, scale)` is now `await renderPng({ page: pageIndex }, { scale })`, painted through the canvas. It rejects with `PngExportError` rather than substitute a font, or when no canvas exists. `paintPage` now draws letter spacing and underline.

### Patch Changes

- fa2717d: Every engine now reads decimal numbers back exactly. Drawing groups whose scaled child coordinates have long decimals stay intact on save.
- 53502c6: Large bundled font faces decode outside the PPTX worker's engine, and registering a font in WebAssembly copies its bytes once, which lowers worker memory for CJK presentations. Rust callers must replace `EditSession::register_measure_font` with `register_owned_measure_font` and pass a `Vec<u8>`.
- 486e205: The WebAssembly engines are built with a single codegen unit, so the optimizer sees each crate whole and the engines download smaller.
- 78fc176: Vsdx placeholders now show their reason label, upright at label size, as the PNG rasterizer drew it. Before, the label was set in page units, far too large and off the box.
- a9ef470: Vsdx placeholders are drawn as a thin dashed outline, in the editor and in exported PNGs, instead of a solid grey block.
- 4468435: Vsdx text no longer collapses on Linux Chromium. The painter sets real-pixel font sizes with unrounded advances, so a registered face keeps its letters apart.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- f2df1e8: Collaboration updates with invalid UTF-8 text or oversized length prefixes are refused with an error instead of being applied. The macOS app now builds the same yrs as every other target.

## 0.2.0

## 0.1.0

### Minor Changes

- 49bbdd4: Add `addConnectedShape` to the VSDX diagram handle: it inserts a shape and a
  connector glued to an existing shape in one transaction and one undo entry, and
  refuses the edit when the glue does not resolve to a connection point.
- 6550b01: List the document's own masters as a Document Stencil. `masters()` returns every master with its name and a rendered preview display list, an inserted master instance carries its master reference through the CRDT, the snapshot and the saved XML, and its width, height and local pin stay inherited from the master.
- 538af44: Render Visio linear fill gradients. The renderer resolves the `FillGradient` section through masters and styles, evaluates `GradientStopColor` with the theme so `THEMEVAL` stops pick up the document theme, and emits a gradient paint carrying `FillGradientAngle`. The display-list contract version moves from 4 to 5 and `Paint` gains an optional `angleDeg`.
- 3dd1830: Add `addFreeConnector` to the VSDX diagram handle: it inserts a connector glued
  at its begin only, leaving the end where the draft puts it, and refuses the edit
  when the glue does not resolve to a connection point.
- 518b018: Show where printer-paper boundaries fall across a page. The display list gains `printWidth` and `printHeight` (contract version 6), taken from the page's `PaperKind`, print orientation and margins at the page's drawing scale, and a page-break toggle on the ribbon draws the boundaries over the page. A page whose file names no printer paper reports its own extent, one sheet.
- 14b1e8b: Render shape shadows. A shape's `ShdwPattern`, offsets and colour resolve through its own cells, its cached values and the theme effect scheme, ride in the display list as a `shadow` field, and paint on the canvas in device pixels. The display-list contract version moves from 6 to 7; a consumer pinning 6 must update.
- 657ad4f: Export a diagram as SVG or PNG. `exportSvg()` returns one vector page per diagram page, sized from the PageSheet, with text kept as `<text>`; `exportPng(pageIndex, scale)` rasterizes one page at `scale` times the 96 dpi display list. Both walk the same ordered display list as the canvas and the PDF exporter, and both paint shape shadows.
- 412ddd9: Validate a diagram against five read-only rules: dangling connectors, isolated shapes, overlapping shapes, crossing connectors and empty required shape-data rows. `validate()` and `validatePage(pageIndex)` return deterministic, ordered issues addressed by session shape id, and `IssuesPanel` renders them.

### Patch Changes

- c5de029: Clamp the canvas backing store to the browser's maximum side length and to a per-canvas area budget, so a large page at high zoom on a high-density display no longer requests a canvas past that limit or allocates several hundred MiB for one page.
- 1bd0d84: Edit a connector's filed route. Core adds `setConnectorRoute`, which rewrites a 1-D connector's `Geometry` rows from scene-space points through the mutation policy, and the page display list now reports per-connector selection chrome with the glue kind of each endpoint. The React editor paints one handle per straight segment and drags a segment perpendicular only, re-plumbing the rest of the route.
- 02d3866: Resolve the `Control` section and draw its yellow diamond handles on the selected shape, positioned through the shape's own transform and its group ancestors. Dragging a handle writes the row's `X` and `Y` through the mutation policy in a single transaction, so the gesture is one undo entry and a guarded axis refuses the whole drag instead of committing half of it. Handles whose `XCon`/`YCon` behaviour is hidden are not drawn, and an axis-locked handle keeps that axis fixed. Core adds `setControlHandle`.
- 452aea5: Cut, copy, paste and duplicate a shape, and carry a group's whole child tree with it. Core adds `addShapeWithText`, `addShapeTree` and `subtreeGlue`; the React package exports `copySelection`, `pasteEntry` and `duplicateEntry` and puts the commands on the Home tab with their Ctrl shortcuts. A copy carries the glue wholly inside its subtree, remapped onto the copy, and names the reason for any unportable content; a paste applies within the document it was copied from, when every shape it references was copied with it.
- 5c63e9d: Keep a group's transform on its display-list node instead of baking it into every child, and derive that transform from the group's own cells rather than the live bounding box of its children. Editing or removing one child no longer moves or resizes its siblings, hit testing and line jumps compose ancestor transforms, and `bounds_affine` drops its child-extent argument.
- 29e488f: Add `probeCellWrites`, which asks the engine's mutation policy what a write to each cell would do without writing it, and have the editor gate its controls on that answer. The editor previously re-implemented the GUARD and SETATREF walk in TypeScript, so its idea of what was writable could drift from what the engine actually enforces; it now reads locks, GUARD interception and SETATREF redirection from the one policy that decides the write.
- 42c4686: Render only shapes on visible layers and add a layers panel with per-layer visibility toggles. Core adds layer-aware rendering with `pageLayers`, `setLayerVisible` and `clearLayerVisibility`. Hiding a layer clears the selection of shapes it hides so no hidden shape keeps handles or commands.
- 89be4ec: Migrate VSDX diagrams stored under the previous CRDT schema. Stories written before in-place text editing held resolved text tokens as JSON under the same schema version as the plain text that replaced them, so reopening such a document showed and saved a JSON blob as every shape's text. The schema version now distinguishes the two and a stored document is carried forward when it is opened.
- f6bf09c: Select several shapes at once and keep a compound gesture on one undo entry. Undo, redo, Delete, Escape and the arrow keys now work while any editor chrome holds focus, Ctrl+A selects every visible shape on the page, and nudges, deletes and ribbon colour, rotate and flip commands apply to the whole selection. Core adds `moveShapes`, `deleteShapes` and `setCellFormulas`, each a single transaction that refuses the whole batch with no partial write when one shape's mutation policy refuses. Rotation now goes through a `Rotate` gesture, so `LockRotate` refuses it and the rotation grip disappears on shapes that cannot rotate.
- 193d6a4: Make the ribbon's line and colour controls behave: the line-weight field validates its text and commits once on Enter or blur, line pattern is a bounded picker, and the fill and line swatches read the rendered colour so a palette or theme fill no longer shows as black. Rewriting a cell with the formula it already holds no longer records an undo entry or sends a collaboration update, a non-positive `LineWeight` uses the default stroke width, and a guarded `Angle` hides the rotation grip and refuses the gesture with a receipt instead of committing on release.
- bbdd080: Add `setShapeData`, a single engine op that writes a batch of shape-data row values for one shape as one undo entry. Every row is decided before anything is written, so a refusal anywhere leaves the document untouched, and the caller gets one receipt per row saying whether it was written and why not. Date, duration and currency rows keep their typed value rather than being rewritten as text, a number row takes a numeric value, and each write carries a non-empty formula.
- 77e16ef: Read the `Property` section as typed Shape Data and add an editor panel that lists the selected shape's visible properties and writes edits through the mutation policy, so a guarded or locked property refuses the edit and reports it.
- dc76ac5: Keep a shape's text upright when the shape is flipped. `FlipX` or `FlipY` mirrored the glyphs with the outline, and a chain that flipped both axes painted them upside down; the text box now reflects about the shape's own box once per flipped axis, so the label stays unmirrored over the geometry the flip moved, inside flipped groups too.

## 0.0.3

## 0.0.2

### Patch Changes

- 6fd0030: Stop the editor erroring on diagrams whose text runs carry no diagnostics: the renderer omits the empty `diagnostics` field, so the type is now optional and the reader guards it.
- d242ac2: Track the pointer while dragging or Shift-drag resizing a shape, painting a live outline of the
  landing position on the editor's overlay canvas instead of moving the shape only on release.

  Add `modelPointToCanvas`, the exact forward of `canvasPointToModel`, and commit a gesture only once
  it passes the same drag threshold the preview uses, so the preview and the committed geometry can
  never disagree.

- 5408e87: Add an engine API for creating glued VSDX connectors in one edit transaction. Preserve glue through collaboration and saving, and omit records whose shapes have been deleted.
- ee33b67: Draw a shape's geometry when a paint channel cannot be resolved: the fill or stroke falls back to the file's default foreground and the display list carries a diagnostic naming what failed.
  The editor reports those diagnostics alongside its text notices.
- 78e3184: Honour Geometry section `NoFill`, `NoLine` and `NoShow` controls when rendering shapes and connectors.
  Render visible geometry with only the paint channels it uses, while retaining diagnostics for unsupported controls.
- 7d549fb: Add a selection frame with resize handles and a rotation grip. Commit handle resizes atomically and evaluate formula LocPins at the new size to keep the preview and opposite edge in place.
- eda21ff: Add in-place shape text editing to the VSDX editor. Text edits run through the mutation policy with a typed receipt, are undoable and authorized on remote updates, and saving patches only the edited shape's `Text` element.
