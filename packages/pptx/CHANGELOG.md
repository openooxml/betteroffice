# @betteroffice/pptx

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- ee8af4a: In the default DOCX, XLSX and PPTX editors, `onError` tells an app when the engine could not be loaded in the worker: the error has the `reason` `engine-load-failed`.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.
- 1481092: **New:** `groupShapes` and `ungroupShapes` (Python `group_shapes` and `ungroup_shapes`) group shapes on a PowerPoint slide and take a group apart again, without moving anything. Edit batches and proposals accept both, in decks that are not shared.
- 431c8be: **New:** `setSlideHidden` and Python `set_slide_hidden` leave a slide out of the slide show or put it back in, outside shared sessions. Batches and proposals accept it; an agent's review says `hidden` or `shown`. The slide show passes over hidden slides.
- 7e97b08: **New:** `addTable` and Python `add_table` insert a table on a PowerPoint slide from a `TableDraft` with rows, columns, position, size and optional cell texts, in the deck's default table style. Edit batches and proposals accept it too. It works outside shared sessions.
- 1f49caa: **New:** `setParagraphBullet` and Python `set_paragraph_bullet` number or bullet paragraphs in a presentation, or remove their marker. A list can start at any number.
- 10172f9: **New:** `setSlideSize` and Python `set_slide_size` change the width and height of every slide, such as 4:3 or A4. Edit batches accept it too, with the new target `deck`. Shapes keep their position and size. It works outside shared sessions.
- ad9feda: **New:** `setSlideTransition` and Python `set_slide_transition` set or remove the cut, fade, push, wipe or split transition of one or more slides, with its duration and advance timing. Edit batches and proposals accept it too. It works outside shared sessions.

### Patch Changes

- 1c01768: Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
- 3bfc577: Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- c958606: Adding text boxes, shapes, lines, pictures and tables, and changing table rows and columns reach the presentation engine in a compact binary form instead of JSON. Arguments are held to their types: a wrong one is named with what it has to be.
- 7cf4a38: Bullets and list numbers no longer overlap the first word when a slide leaves too little room for them. The first line wraps with the marker in place.
- a669330: Edited presentations whose parts begin with a byte order mark are saved with every other byte in place, and presentations that use another prefix than `r` for their relationships open.
- 1ce3fe7: At a line break inside a paragraph, End, Home and a click put the caret on the line it is shown on. Two line breaks in a row, or one in an empty paragraph, show every line they open.
- 6e2b8ce: Tab and Shift+Tab into a table cell select all of its text when a slide number in it is shown with more digits than the file holds.
- 10c7360: Typing in a long presentation is faster while an app listens with `onChange`: the worker sends only the slides that changed.
- 91b033f: In presentations, a click into text right behind an undo or a colleague's change places the caret there, and what is typed next goes in.
- 4df2c1c: When several people edit a presentation, the changes of a colleague arrive faster, most of all in decks with many pictures.
- 18a44c2: A click on a bullet or number in slide text with columns puts the cursor into its own line, no longer into the column beside it.
- b6228a2: A new comment in a presentation shows its own author when the file is opened again, also where the file still lists the authors of deleted comments.
- 109eae9: Comments and replies added to a presentation after it was saved and opened again are all kept, each with its own ID, in a shared presentation too.
- 278e866: The deck a presentation shows, one of its slides and what changed in it since the last edit come from the presentation engine in a compact binary form instead of JSON.
- 14182fe: A new colour for outlined text, a new bullet in place of a picture and the first slide of an empty presentation are saved in the order of the file format.
- 7d7c8d1: Typing and quickly pressing End in a large presentation no longer stops editing when the text has a slide number that shows more digits than the file holds.
- 83facca: Text in front of the caret keeps its language, highlight, outline and shadow in the saved presentation when you press Enter.
- e55a63f: The full PowerPoint engine for the browser is a smaller download.
- 5a22296: Where a pointer hits a slide and which fonts a slide needs now reach the editor from the presentation engine in a compact binary form instead of JSON.
- 51c6d8d: Pasting many lines at the cursor in a slide is fast and no longer ends the editing session. Enter no longer gets slower with the number of slides.
- 278e866: The deck with the keys of its slides' layouts comes from the presentation engine in a compact binary form instead of JSON.
- 0eaa415: Typing in a long presentation is faster.
- 7b522eb: A text size given to a line break inside a paragraph is kept in the saved PowerPoint file, so the line below it stays in its place.
- 416b201: Lines on a slide keep their own indent, line spacing and bullet on screen when a line is added, removed or moved above them. List markers and alignments that were turned off no longer come back on the slide.
- d212010: A saved presentation keeps the links in front of the caret when a line is split with Enter.
- e237806: A bullet on a slide written with several characters draws only the first, as in PowerPoint.
- f185fbd: A bullet or list number takes the characters its own font lacks from a font that has them, in PNG and PDF exports of slides and in the editor.
- 8e438f2: Messages of the presentation engine are read and written by code prepared ahead of time, so none of it is made when a presentation opens.
- 6f9321f: Presentations with very deeply nested groups can be inspected in the browser.
- 8e438f2: Typing into a presentation asks the presentation engine one question fewer for each letter, and the formatting of the texts on the first slide is asked for right behind the opening.
- 278e866: Single stories, comments and checks of table edits come from the presentation engine in a compact binary form instead of JSON, and the places of carets and selections as plain values.
- 8f93d9a: Slides with Arabic, Hebrew, Thai and other text with marks are drawn as in PowerPoint in PDF and PNG exports. In lines that mix writing directions, the editor places words, numbers, brackets and spaces as PowerPoint does.
- 788d2d4: A PowerPoint presentation is recovered in seconds after the editor stopped, also after long typing: its changes are applied in one step.
- f85cb8f: The PowerPoint editor saves a long presentation faster from the second time on.
- c0cd118: Selecting, moving and resizing a shape or picture is faster in long presentations.
- c1a4744: In shared presentations, a selection keeps to the letters that were selected: what someone else types right beside it is neither deleted, replaced nor formatted with it.
- c958606: Moving, resizing, restyling, reordering, grouping and removing shapes reach the presentation engine in a compact binary form instead of JSON. A call with a wrong argument, such as a fraction for a position, names the argument and what it has to be.
- 41d1f4d: A shared presentation in which an undo in an earlier version left a shape without position or size opens again, with the shape where it was. Everybody in it needs this version.
- c958606: Adding, moving and removing slides, changing slide notes, size, visibility, layouts and transitions, and working with comments reach the presentation engine in a compact binary form instead of JSON. A call with a wrong argument names the argument and what it has to be.
- acad3cc: A link to a slide goes to that slide again, not to a copy of it that stands before it.
- 4230c18: In browsers, drawn slides reach the editor from the presentation engine in a compact binary form instead of JSON. A number of such a slide that is not finite is 0.
- 47d771d: The WebAssembly of the PowerPoint editor is smaller.
- 18313ed: PowerPoint tables show the background of their table style behind the cells. **Breaking:** in Rust, `TableStyle` gains the field `table_bg`; struct literals set it.
- cb2008c: Typing, deleting, formatting, bullets, alignment and whole paragraphs reach the presentation engine in a compact binary form instead of JSON. A call with a wrong argument, such as a fraction for a position, names the argument and what it has to be.
- 0c9f8c6: A paste that would give a text on a slide more than 20,000 paragraphs is refused, and the editing session goes on.
- d1f7df7: In shared presentations, what someone else types between a selection and a program's text beside it is neither deleted nor replaced with it. When they write right behind a selection and then delete it, a letter typed into it goes to one place.
- 1117e5c: After an edit the engine reads a slide once, and a slide without changes is handed over again without being read.
- 278e866: Undo, redo and the updates of other people in a presentation answer with the deck in a compact binary form instead of JSON.
- 8f694ba: Undo and redo in PowerPoint are faster in long presentations: they look up the fonts of the slides they changed.
- f5ad084: In the viewer, slides reach the page as the presentation engine wrote them. Serve the page and its worker from the same version of the package.
- ee85d75: An edit placed between the two halves of an emoji takes the whole emoji, as in the Word editor.
- Updated dependencies [d4cd98a]
- Updated dependencies [4ccbf86]
  - @betteroffice/fonts@0.7.0

## 0.8.1

### Patch Changes

- cb113ff: When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
- 46db3d3: When a font file takes longer than five seconds, the large slide now changes to that font once it arrives, also in Chromium. Until now it kept a font of the browser for good, while the thumbnails were right.
- 1d19e9c: Pasting text with Windows line endings into a slide no longer leaves a stray character at the end of each line.
- 5b95838: A placeholder with its own shape style is drawn with that style's fill, outline and effects, even where the slide master sets none. White titles on a colored box no longer disappear.
- 7ace6c3: Editing a title that is too long for its box shrinks it to 90 % at most, as PowerPoint does. Before, it could shrink to 25 % with tighter lines.
- 7b430cd: Undoing a move or resize that somebody else made to the same shape at the same moment no longer stops the editor or cuts everybody in the shared presentation off from each other.
- cb113ff: The editor now waits up to five minutes for its engine to download instead of one, so that files also open on a slow line. If the engine does not come, the message says so and no longer blames the file.
- cb113ff: When the editor's worker script cannot be loaded, the editor now says so and offers to reload the page, instead of saying that the file may be damaged.
- Updated dependencies [90d5fe4]
  - @betteroffice/fonts@0.6.2

## 0.8.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- 05ff174: `addLine` and Python `add_line` can route a bent connector between box sides with `fromSide` and `toSide`, an optional `detour`, and `adjustValues` for its bends. The slide canvas also paints the parts of a shape that lie outside its frame, such as a callout's tail.
- 8a77280: Slide text links now use the theme’s link colour and an underline by default. PowerPoint keeps your chosen colour where the saved link matches the on-screen target. Newly stored collaboration documents require this version or later; saved files open in any version.
- b5e0137: Add `blockMarkers`, on by default, to PowerPoint Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_pptx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `PptxMarkdownOptions` must add `block_markers`.
- 2a35bca: Exports of a PPTX hold equations as LaTeX by default: the structured JSON as runs of the new kind `equation` with `latex`, `text` and `display`, the Markdown between dollar signs. They were `unsupported` runs without their content.
- b5e0137: PowerPoint Markdown exports now count the returned Markdown text toward `maxBytes` (`max_bytes` in Python and Rust). A table that does not fit ends after its last complete row or is left out if fewer than two rows fit.
- 467dc13: `addShape` and Python `add_shape` can create a preset shape with `text` and its style. A vertical `textAnchor` (`'t'`, `'ctr'` or `'b'`) can be set on added shapes and text boxes, and shape snapshots report it.
- 1b57f74: **Breaking:** `PptxEditStep`, `ProposalEdit` and `PptxProposalEdit` gain `setShapeRotation`, which has no `expect`. Handle it in exhaustive switches.
- 1b57f74: `setShapeRotation` and Python `set_shape_rotation` turn a shape, picture or group around its center to an angle in clockwise degrees. Edit batches and proposals accept it too. Tables and charts cannot be rotated.
- 2a35bca: PowerPoint Markdown exports now show text in symbol fonts as the characters a reader sees. Structured text and field runs include `displayText` (`display_text` in Rust) when the displayed characters differ from the stored `text`.

### Patch Changes

- f3611bd: Collaboration now explains in plain words when a document or change is too large to share.
- 2ab98a4: Font preflight reuses the folded family-and-style key from the previous run instead of allocating a new String for every run.
- 439482c: Identifying the fonts used on slides with several tables is faster.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 2929668: Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
- e40d305: xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
  instead of copying every event into an owned one, removing a per-event
  allocation on the parse and sanitize paths.
- 102981d: Reading a package now sizes each part's first buffer from its declared size, capped at the part's compressed bytes, so stored parts are read in one allocation and deflated parts regrow fewer times.
- c4ff0ef: Adjusting an arc, block arc, chord or pie keeps its start and end angles. Before, every angle above 1.67 degrees was cut down to that.
- bf92408: Deleting an animated shape or group now removes its animations from the saved PowerPoint file. The other animations keep playing in the same order, as in PowerPoint.
- c489126: Deleting a shape now detaches its connectors in the saved presentation. The lines stay in place and keep their connections to other shapes.
- b5e0137: PPTX structured and Markdown exports now preserve text around equations by default and flag each unsupported equation without repeating text from PowerPoint's fallback.
- b5e0137: PowerPoint Markdown exports show a list that starts below the first level, or skips a level, as a list instead of code. Without block markers, the bullets of two text boxes stay apart.
- e5eae0f: Equations, ink drawings and tables that a file holds twice now also move and resize in PowerPoint when you move or resize them here, and an outline you put on an equation shows there too.
- e5eae0f: After you insert a picture in a presentation, repeated automatic saves no longer slow down typing.
- e5eae0f: Accepting a proposal that sets the font of Chinese, Japanese or Korean text now also applies it when the text's Latin font already has that name, and the proposal shows the slide as changed.
- e5eae0f: You can keep editing and saving when the PowerPoint editor rejects a shape adjustment or paragraph deletion without changing the slide.
- b9f725a: Presentations reopened from a stored update with the same client ID keep every shape, table cell and comment when they are edited again, and still open afterwards.
- ef3735e: In boxes with one or four rounded corners, text keeps clear of the corners when the file specifies their size and follows the corner size when you change it.
- c389727: Saving a presentation no longer fails after you change the order of shapes on a slide with an equation or an ink drawing, or of the shapes next to one.
- 07a9605: Save every adjustment of a new or adjusted preset shape. PowerPoint refused decks with an added hexagon or star, or with one changed adjustment on an arrow, callout or similar shape. Stars and hexagons from PowerPoint files can now be adjusted.
- fd355bc: SmartArt labels are placed where PowerPoint puts them. In the worker editor, a click on SmartArt selects the graphic as one object, which can be moved, and a click on artwork from the slide layout or master clears the selection.
- f8249bc: Inside a word drawn in a stand-in font, a letter may narrow to half its width before it is left to overlap the next one, and a `1`, dot, comma, colon, bar or quote is usually no longer stretched.
- e5eae0f: Typing in a presentation stays fast after you insert a picture.
- Updated dependencies [05000e6]
  - @betteroffice/fonts@0.6.1

## 0.7.1

### Patch Changes

- ce0323e: PPTX diagrams that contain themselves no longer crash: the repeated diagram, or one nested more than 128 deep, draws as a placeholder.

## 0.7.0

### Minor Changes

- 23b0177: `PptxEditor` accepts `fontSource`, `fontLoading` and `FontDefinition` entries in `fonts`, now optional. Deprecates `defaultFonts`, `loadFontFace` and `fonts` entries with `bytes` or `face`. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.
- ca8b6c1: Adds opt-in `addLine` (and `addLine` proposal edits) for native connector lines, extends `ShapeStroke` with optional `dash`, `headEnd`, and `tailEnd` properties, and renders OOXML preset dash styles and line ends in canvas and PNG output. Existing strokes keep their defaults.
- 2a7580d: Single-path shapes with a light upward, light downward or wide upward diagonal pattern fill in two resolved opaque colours now draw the hatch, through the new `PatternFill` type and `ShapeFill.pattern` field; equal colours draw solid. Other shapes and slide backgrounds keep their previous rendering.
- 1581e2a: **Breaking:** Add `toolbar.layouts` and `editor.placeholders` to complete `LocaleStrings` objects.

  **Breaking:** The `PptxEditor` new-slide command now always creates layout placeholders, so for an empty slide call the handle’s `insertSlide`, which omits placeholders unless you pass `instantiatePlaceholders: true`.

- 6a3e2d8: Adds opt-in `instantiatePlaceholders` to `insertSlide`, exposes `layouts` as `PresentationSlideLayoutSummary` in the worker command open result, and adds `placeholderType` to `TextBoxPrimitive`. In `PptxEditor`, inserting a slide now instantiates layout placeholders by default; untouched ones follow their layout and show its prompt or a localized guide.
- fd324a2: Adds optional `autofit` (`'normal'` | `'none'`) and `textInsets` (EMU margins) to PPTX `ShapeDraft` and `ShapeSnapshot`. Opt-in; defaults are unchanged.

### Patch Changes

- f790982: Charts whose categories are cached as `c:multiLvlStrCache`, as pptxgenjs writes every category axis, now show their category names instead of 1, 2, 3.
- 87ce177: A chart with no title of its own no longer shows its value axis title again as the chart title.
- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- ba183f0: The PowerPoint and Excel editors accept `fontFamilies`, which sets the font menu's families, and `loadFontFace` (with its `FontFaceRequest` type), which supplies a missing face before bundled or remote faces. Both are optional; without them the editors behave as before.
- 926fbd3: `fontPreflight` and `preloadPreflightWasm` are no longer marked experimental.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- 3e1c6c2: `handleAsync()` now supports `setStoryParagraphs`, `insertParagraphBreak`, `addTextBox`, `addShape`, `addLine`, `addPicture`, and `insertText` with optional styling on both editor routes.
- cf24fc3: Adds `isProposalsAvailable`, `anchorCaret`, `resolveCaretAnchor`, `mediaBytes`, `readCommandContent`, `layouts`, and `metafileSvg` to `handleAsync()` in both editor modes by default.

  **Breaking:** Implement `addLine` on `PresentationHandle` and `PptxAsyncEditorAccess`, and add `isProposalsAvailable`, `anchorCaret`, `resolveCaretAnchor`, `mediaBytes`, `readCommandContent`, `layouts`, `metafileSvg`, `replaceExportFace`, `renderPng`, `setStoryParagraphs`, `insertParagraphBreak`, `addTextBox`, `addShape`, `addPicture`, `insertText` and `setSlideLayout` to `PptxAsyncEditorAccess`.

- 6a66e09: `handleAsync()` applies the worker’s proposal overlap, proposal count, and notes length limits in-thread. Both routes accept six-digit hex with or without `#`, legacy replies, and single-axis comment positions, refuse blank font families, and return `false` when rejecting missing proposals.
- 73f741c: Adds `handleAsync().renderPng` to both editor routes by default. Worker PNG exports now render SVG pictures and vector EMF/WMF images, leaving pictures that fail to decode blank.
- a71adea: Both async editor routes now accept optional font settings in `save(options)` and provide `handleAsync().replaceExportFace(family, bytes)` for PNG export.
- 2d75e43: `handleAsync()` now supports `setSlideLayout` with optional placeholder mapping in both editor modes.
- 31db688: The presentation editor loads `fontSource.bundled.baseUrl` packs in the versioned layout on screen, when preloading and in PNG export, and reports a missing pack file once per open through `onError`.
- 3ffe6ad: A font face with missing or non-byte-array `bytes` now throws a `TypeError` naming its family before engine registration, and peer opens report it as a peer error. Byte views from other realms are accepted.
- dc42992: Rotated and flipped PowerPoint groups now draw their contents in the correct positions and orientations. Clicks follow the transformed shapes.
- e163044: The presentation editor loads fallback fonts for scripts like Hebrew, Thai and Devanagari, using the same faces as PNG export. When a font pack is unavailable, it warns once and skips repeated downloads.
- fc72c4a: Text that overflows its text box can now be clicked, hovered and drag-selected where it spills past the box, not only inside it.
- 20d5f79: A font picked for Chinese, Japanese or Korean text in a presentation now writes the DrawingML East Asian typeface (`a:ea`) on save, so PowerPoint keeps the chosen font on reopen. Latin-only edits and non-font changes preserve the authored East Asian typeface.
- d13df4c: Stop allocating a canvas per text line and shape when painting slide thumbnails and exporting PNGs in the async editor.
- 08094a4: PowerPoint editors load Chinese, Japanese, and Korean fonts in slices by default in Chromium and Firefox with worker rendering, and use whole fonts in other browsers. If slices fail, browser fallback keeps text visible.

  **Breaking:** For whole CJK fonts, disable default slicing with `experimentalSlicedFonts={false}`.

- 8996c46: Splitting a paragraph (Enter, or an agent's paragraph break) keeps its level, bullet, alignment, spacing and indents on both halves. Before, the first half became a plain first-level paragraph and lost them on save.
- ca155b5: PPTX tables whose grid disagrees with their frame are laid out at the grid's width, as PowerPoint does, and a resized table is saved with its columns resized.
- c91e3b4: PPTX text preserves transparency from DrawingML fallback colors and `#RRGGBBAA` colors. Lines that fit apart from sub-pixel rounding stay on one line, and fonts up to 64 MB can be registered.
- 2c71ca8: The presentation editor now opens with WOFF2 faces in `fonts`, and accepts WOFF2 bytes returned for a font face request, instead of failing with a font parse error.
- 662a971: Arabic text in Latin fonts uses bundled Noto Naskh Arabic in document, presentation, and spreadsheet editors and in PNG exports, bringing its appearance closer to Office.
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

## 0.6.1

## 0.6.0

### Minor Changes

- a9897ef: DOCX PNG export tells onDiagnostic, once per page, which kinds of effect the engine does not draw (`effects-skipped`). The shared PNG diagnostic type gains that code, so a host with an exhaustive switch on the code gets a new case.
- ad45f86: Adds opt-in `decodeFontFace` for packed fonts. Format package roots return a promise of `font` and optional `payload` ArrayBuffers; native bindings return byte arrays synchronously. Invalid options and decode errors reject or throw without retrying another decoder.
- f52a44a: Browser pages load font packs that are not installed (`@betteroffice/fonts-intl`, `@betteroffice/fonts-cjk`) from jsDelivr; under a strict content policy, allow cdn.jsdelivr.net, install the packs, or call `configureFontCdn({ baseUrl: false })`. A blocked CDN substitutes as before, with one console warning per pack.
- a45ba76: Breaking: `slideToPng` and `SlideToPngOptions` are gone. The handle's `renderPng` replaces them: it resolves to a `Uint8Array`, not a `Blob`, and decodes images itself.

  ```ts
  await slideToPng(handle.layoutSlide(i), { scale: 2, resolveImage }); // before
  await handle.renderPng({ slide: i }, { scale: 2 }); // after
  ```

- e65df1c: Editors given `fonts` now load bundled faces for the other families a deck uses, including light members such as Calibri Light, so their text keeps its metrics. Supplied families keep the app's faces. Pass `defaultFonts={false}` to fetch no default fonts.
- 9f46a22: Text in a PowerPoint text box now reflows while you drag a resize handle, and releasing it commits one undoable resize. `PptxRenderer` gains `previewShapeRectJson`.
- 3e7d0f6: Adds opt-in `setStoryParagraphs` proposals for paragraph rewrites with bullets, alignment, styled runs and `@ref` story targets. Review previews show inserted and deleted text and mark shapes changed by paragraph properties.
- 0f2f9d9: `preparePresentationFontDecoder` accepts `{ defaultFonts, activeSlideIndex }` and starts fetching the opening slide's CJK coverage faces on the prepared worker.
- 98beb7f: Resize handles stay on a PowerPoint text box while you edit its text, so it can be resized without leaving editing. Worker selections report `canResize`, `setShapeRect` accepts a handle and delta, and `SubmitOptions` gains `waitForAfter`.
- dfd1833: Agent presentation exports no longer depend on a prior slide preview: edited autofit text is always shrunk to fit on save. `PresentationHandle.save` accepts `{ fonts, fallbackFonts }` to fit with those faces. Saving edited autofit text no longer scans a slide's shapes quadratically.
- 0979b79: Adds `title`, `description` and `decorative` to pptx read shapes, from shape alternative text at every depth. Sessions seeded before this change read them as absent until reseeded.
- c10ba8c: Adds opt-in `addTextBox`, `addShape`, `addPicture`, and `removeShape` proposals with local shape and story refs, insertion outlines, deletion strikes, and an 8 MB decoded media total limit. Exports `decodeBrowserPresentationImage` for browser image decoding without WASM.
- 3313017: Adds opt-in `setSlideLayout` and `setSlideBackground` proposals with `@ref` slide targets. Review previews show layout artwork and inherited picture backgrounds, with translated labels for both changes.
- c664499: Adds opt-in slide structure proposals with local refs, `proposalSlideStrip`, and `layoutProposalDiffSlideById`. The editor previews inserted, deleted, and moved slides before acceptance, and `office_propose` accepts slide structure edits for PPTX.
- bd6c8b5: Adds `strike` formatting and the `strikethrough` editor command and toolbar button. Single and double strikethrough render by default, preserving inherited formatting and explicit overrides; deck schema moves to 2.4, so older peers refuse documents migrated by this version.
- 34b5676: Adds opt-in `insertTableRow`, `deleteTableRow`, `insertTableColumn`, and `deleteTableColumn` proposals, including Python proposal dictionaries. Review previews show table structure changes with translated labels, and acceptance applies the proposal as one undo step.
- 3e30099: Adds opt-in `reorderShape` proposals for moving shapes to the front, back, forward or backward, including Python dictionaries and agent tools. Review previews show the new stacking order with translated labels, and acceptance applies the proposal as one undo step.
- f1e7906: Adds experimental `fontPreflight` and `preloadPreflightWasm` for the active slide and the opening sheet, without opening the editing engine. DOCX `fontPreflight` answers now follow the engine for notes, the main part, numbering, theme script fonts, style defaults and table columns.

### Patch Changes

- 8875bfa: Chart data labels and value axes linked to their source cells use the cached format of the values, so a `"$"#,##0` series labels $3,750; without a cached format they keep their own code. Linked pie percentages show a plain percentage.
- d17d538: A remote collaboration update or pipe frame is no longer refused as stale when local edits moved the document on while it was in flight, so peers stay in sync and no typed character is lost.
- 9e9309a: Worker sessions build successfully with the default worker format again.
- fa2717d: Every engine now reads decimal numbers back exactly. Drawing groups whose scaled child coordinates have long decimals stay intact on save.
- 5999962: MS Mincho, MS Gothic, their proportional variants, and MS UI Gothic now use Office glyph widths by default, including Japanese names and decomposed voiced kana. CJK substitute outlines keep their original size during canvas painting. Rust `DocAttrs` literals must set `canvas_clusters`.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- 56c2c6c: Native docx page PNGs draw SVG, EMF and WMF pictures. A picture the renderer still cannot draw rejects `renderPng` with the new `picture-unavailable` code instead of leaving it blank.
- f44c229: Non-breaking hyphens draw and measure with the font's hyphen glyph when the font has no dedicated one, instead of a missing-glyph box. They still never break a line. Rust `TextRunPrimitive` and `GlyphRunPrimitive` literals must set `paint_text`.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- b8395eb: `fontPackDiagnostics()` names installed font add-ons that cannot be used (another release, missing files, unreadable manifest). Native packages also warn once per pack with code `BETTEROFFICE_FONT_PACK`. Exports keep substituting those faces.
- 53502c6: Large bundled font faces decode outside the PPTX worker's engine, and registering a font in WebAssembly copies its bytes once, which lowers worker memory for CJK presentations. Rust callers must replace `EditSession::register_measure_font` with `register_owned_measure_font` and pass a `Vec<u8>`.
- 58a8ca6: Bold text in a light family such as `Calibri Light` now draws the bundled bold face instead of the regular weight, where the substitute has a bold face in that style. Such text gets heavier and slightly wider, so lines can wrap differently.
- 78ad2e2: The editor no longer downloads the metafile converter unless the presentation has EMF or WMF pictures.
- 13a0dc0: EMF and WMF pictures that draw the same bitmap several times, or whose EMF+ drawing falls back to the GDI one, no longer exceed the bitmap budget: equal bitmaps are decoded and counted once, and a set-aside pass's bitmaps are released first.
- 681b02e: A Rust panic in a native engine now fails its session as a trap, as on WebAssembly, instead of aborting the process. The engine object that panicked refuses every later call except free.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- bd0a37d: `initWasm()` without an input now works on Node.js: the packaged WASM asset is read from disk instead of fetched as a `file:` URL. When the asset cannot load, the error names it and says to pass bytes to `initWasm`.
- 6378188: Worker sessions now run on Node.js >= 20.16 / 22.3 through `worker_threads`, keeping the process alive until disposed. DOCX worker editing needs `OffscreenCanvas` and fails with a clear error without it (Node.js, Bun, Deno); open, read and save still work.
- 842d624: Substituted Office fonts, including Aptos, Arial Narrow, Cambria and Verdana, measure at the real font's glyph widths and line heights, so text breaks like Word and PowerPoint. Legacy names such as Tms Rmn and Helv also resolve. Set `substitute_scale` in `TextRunPrimitive` literals.
- d56440d: In Safari and WebKit, apps that bundle the editors with ES module workers (Vite `worker.format: 'es'`) could run a worker twice and fail on its first command. Each worker entry now loads its code once.
- 5945e66: Adds selection-cause helpers to `@betteroffice/docx/yrs` (`yrsSelectionCause`, `withYrsSelectionCause`, `subscribeYrsSelection`) and an optional remote `cause` on command results; XLSX and PPTX gain matching internal fields.
- e68fbf4: The worker editor opens in Next.js (Turbopack) apps again. It fetched its engine from the asset's href as given, which Turbopack makes a bare path, so every editor failed with `Invalid URL`.
- 08d1b7d: Inserting or duplicating many slides in a presentation opened with `Presentation::open` no longer replaces an existing slide when a new slide's id matches one from the file; each call adds one slide.
- 3418edd: `renderPng` in the browser lays slides out with the bundled faces the native engine uses, so line breaks and row heights match native. On both engines, a needed face that cannot load now rejects with `PngExportError` (`font-unavailable`) naming the face.
- 2dacc3c: A caret anchor whose slide or shape was deleted now resolves to null, or to its offset again once the deletion is undone. Typing, deleting or formatting in such a story is refused with an error instead of being silently dropped from the saved file.
- cade718: Kanji in Japanese decks now load and paint with Noto Sans JP instead of also fetching Noto Sans SC: Han text takes its CJK face from the run, paragraph mark or style language (Korean, Traditional and Simplified Chinese likewise).
- 53151fd: The PowerPoint editor starts downloading the CJK coverage font the first slide needs while its WebAssembly engine is still loading, instead of after the deck is parsed, so Japanese, Korean and Chinese decks show sooner on slow connections. The first frame is unchanged.
- b6f8ae7: Adds context menus for text, objects, tables, and slide thumbnails in the default worker editor, enabled by default. Adds `cut`, `copy`, `paste`, `deleteObject`, `deleteSlide`, `duplicateSlide`, `tableInsert`, and `tableDelete` commands and worker support for `duplicateSlide`.
- 1398cff: With browser coverage fallback enabled, emoji with emoji presentation stay on the browser font instead of a registered coverage font, and a text presentation selector lets a coverage font draw the character.
- fe7a975: Unconfigured editors now load bundled fonts per family before the first paint. App fonts still take precedence, and uncovered characters retain browser font fallback.
- 2bc7678: Default fonts that load after the first paint's five-second wait now register and re-layout the deck instead of being dropped for the session. Failed loads retry up to three times, after two and eight seconds.
- 24179a4: Bold and italic runs in families whose bundled face has only a regular style, such as Chinese, Japanese and Korean fonts, are now drawn bold and slanted instead of upright regular. Lighter members such as Calibri Light keep their own weight.
- ccbdbf5: The PowerPoint editor no longer sends a second copy of every default font's bytes to the main thread with its updates; only the browser font install receives them, so the page holds each default face once.
- cc67df9: A slide deletion proposal becomes stale when the slide's comments change after it was staged, so an ordinary accept no longer deletes a comment, reply or resolution made in the meantime.
- 84578e1: Disposing a PowerPoint worker editor while an edit, read or thumbnail call is still pending no longer reports an unhandled promise rejection; the call still rejects for any caller that awaits it.
- a5a8ddb: The PowerPoint editor's worker loads a smaller WebAssembly core (`pptx_wasm_lean_bg.wasm`, about 108 KB less gzip) without the one-shot `compileSlideJson` and `renderPptxMarkdownJson`. Self-hosted builds must serve both `.wasm` files. Public APIs keep the full core.
- 0530412: The same font bytes registered under several family names are now held once and no longer count against the 256-face limit. Opening a deck with more than 256 distinct faces now fails with `PptxResourceLimitError` instead of a closed worker connection.
- e664196: The PowerPoint engine is about 3 KB smaller compressed: the slide layout cache compares slide floats with a direct walk instead of a generic serializer. Layout and cache behaviour are unchanged.
- 4edcf4f: Presentations with EMF or WMF pictures no longer download the picture converter again on every edit when it fails to load; retries back off and stop after a few attempts.
- 40f8868: Metafile pictures with labels, bitmaps or complex paint now draw through a lazy SVG replay in editors and native PNG exports, keeping the original media when saving. Adds `metafileSvg` and `metafileImageBytes` for hosts resolving display bytes.
- 7daa244: Adds an optional `data` to chart display-list primitives with categories and each series' values as its data labels format them. Screen reader slide mirrors read a chart as a figure holding its values as a table; charts without data keep their summary. Supply `Primitive::Chart`'s `data`.
- 3072028: Screen reader slide mirrors describe a chart with no cached values as having no data.
- d675bea: Adds paragraph `links` to slide display lists. Screen reader slide mirrors expose safe external links and slide navigation as keyboard accessible links by default. Rust `TextParagraph` literals must set `links`.
- 96a3fb3: Adds paragraph `languages` to slide display lists. Screen readers use authored text languages by default, including mixed-language paragraphs and titles, while paragraphs with one language remain a single text node. Rust `TextParagraph` literals must set `languages`.
- f73c684: Adds an optional `grid` to table display-list primitives with rows, columns, spans and header cells. Screen reader slide mirrors read tables as rows of header and data cells; older engines keep the flat reading. Rust callers constructing `Primitive::Table` must supply `grid`.
- 7f6277c: Native pptx slide PNGs reject with `picture-unavailable` when a picture cannot be drawn, as native docx pages do, instead of leaving it out. A picture frame with no image still renders.
- 4cfcf6e: Lower PowerPoint editor memory when opening large decks: temporary copies of the deck state made while opening are released before the next one is built, so the engine's memory peak stays lower for the whole session.
- fd20aa2: The worker editor starts downloading its engine on the page while the worker starts and streams it to the worker, which still compiles it, so the download no longer waits for worker startup.
- 1676610: Pictures whose fill sits inside alternate content, as Mac PowerPoint saves a PDF picture with a PNG fallback, now draw the branch the renderer supports instead of being left out.
- 01a0e1f: Plugin reads include `headerFooter` with visible slide footer, slide number and date text, plus stored settings in `layout.headerFooter`. These facts are included by default and optional for older engines. Rust `SlideSnapshot` and `SlideLayoutSnapshot` literals must set `header_footer`.
- c45b6ff: Slide shape geometry, rotations, shadows and EMF/WMF pictures are now computed bit for bit the same on WebAssembly and the native engine. WebAssembly results are unchanged.
- 18b3628: New `experimentalSlicedFonts` editor option, off by default: in Chromium and Firefox it loads only the Chinese, Japanese or Korean outlines a slide needs. In `@betteroffice/fonts`, `ensureText` and `prefetch` also load the characters shaping composes text into.
- eb1ac5d: Crash recovery in the PowerPoint editor now works on picture-heavy decks: it reopens the original file and replays the edits instead of loading an open-time state export that could exceed the 64 MiB update limit, and opening no longer spends time exporting that state.
- d4667b6: Lower PowerPoint editor memory on large decks: crash recovery keeps one copy of the opening state and the edits since then, instead of re-encoding and copying the whole presentation at every automatic checkpoint.
- 93a46d6: When a presentation is recovered after a worker failure, edits made just before the failure whose outcome is unknown are reported through onError and in the recovery result instead of being left out silently.
- 8b61ea4: The PowerPoint engine can list the font faces a slide or deck asks for before layout, so hosts can load exactly those fonts before the first paint. Rendering is unchanged.
- 6329841: Arabic and Hebrew lines no longer break into scattered letters in the editor when a word's second letter starts with dots or a vowel point, as with Noto Naskh Arabic, Noto Sans Arabic and Noto Sans Hebrew.
- 906e337: Saving an edited slide keeps the original XML of every shape and element the edit did not change, including attribute order, namespace declarations, comments and processing instructions, instead of rewriting the whole slide.
- 60336bd: Screen readers can now read the current slide in the presentation editor: its text in whole words, alt text for pictures and shapes, and table text. Slide changes and shape selection are announced, and slide thumbnails are named.
- 1398cff: Default fonts now load CJK script coverage for unmapped families and mixed text when the CJK packs are available; other scripts keep the browser font. `requestedFontFacesJson` adds optional `scripts` per face, and presentations with only coverage fonts render successfully.
- 01a0e1f: Slide number fields on a slide render the slide's current number, counted from the presentation's first slide number, instead of the text cached in the file. Rendered and read slide numbers now agree after slides move.
- f3ac970: Saving an edited slide with many identical shapes no longer takes time that grows with the square of their count. The splice that keeps untouched XML now has a work bound and regenerates the slide past it.
- ec768e6: Slide thumbnails in the PowerPoint editor decode pictures at thumbnail size instead of full resolution, lowering memory on picture-heavy decks.
- 7f372fa: Clicking a slide thumbnail in the PowerPoint editor shows the slide one frame sooner. The worker starts painting it when the pointer is pressed, and the click shows that picture if the deck and view are unchanged.
- b523c8f: Text typed with a run's own formatting stays in that run when the run says `strike="noStrike"`, instead of starting a new run without it. Typing after turning strikethrough off still comes out unstruck.
- dc78510: A family with no bundled face now takes PowerPoint's substitute by name, as the agents package already does, in default font sessions. It no longer depends on which face registered first, which could also change saved autofit.
- 4f03ee2: Text drawn with a substitute face stretches each piece up to 1.45 times (was 1.33), closing more gaps in wide letters such as Century Gothic and Arial Rounded headings. Word fitting of other text is unchanged.
- 4310ba5: Text drawn with substitute faces (Aptos, Verdana, Century Gothic) no longer gaps inside words. Canvas and native stretch each laid-out piece to its span. Display-list runs shaped without kerning carry `kerning: false`, and both engines draw them unkerned. Set `kerning` in `PositionedTextRun` literals.
- 66a0623: Moves active slide painting into the editor worker by default. Slides opened before the worker is ready paint on the main thread, and the main painter remains the fallback for unsupported environments and images.
- 76515fc: Reduces PowerPoint editor memory use on picture-heavy decks.
- 47edf38: Slide text stored with CR LF or a lone CR reads as one line break, as in PowerPoint, so an edited paragraph no longer saves a stray carriage return and the text can be written back unchanged.
- 486e205: The WebAssembly engines are built with a single codegen unit, so the optimizer sees each crate whole and the engines download smaller.
- 7cf70f8: Worker entries no longer import the module that constructs their own worker, so Next.js (Turbopack) production builds of apps that use `./worker` finish instead of hanging.
- 55c25ba: Worker files and main-thread entries import no private `#` specifiers, so worker sessions open from a CDN or with an import map, without a bundler. On Node.js, a worker thread that fails to start now fails the session instead of throwing synchronously.
- 5013cfc: PNG exports draw CJK text and other font styles correctly when a supplied font covers only Latin text or a single style.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- 1175683: TIFF pictures whose decoded size their dimensions don't bound, such as JPEG-compressed ones, are no longer decoded, keeping memory use predictable. Adds `tiff_bounded_pixels`. DOCX opens charge a per-document TIFF pixel budget. VSDX rendering skips TIFF pictures.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- 763916f: Number format codes in styles and chart caches are read and written as `ST_Xstring`, as Excel does: its `_x000a_` line break reads as a line break, any format set through the API saves as valid XML, and a literal `_xHHHH_` round-trips.
- f2df1e8: Collaboration updates with invalid UTF-8 text or oversized length prefixes are refused with an error instead of being applied. The macOS app now builds the same yrs as every other target.
- Updated dependencies [f99e53a]
- Updated dependencies [de8f092]
- Updated dependencies [1a82d79]
- Updated dependencies [3609ce4]
- Updated dependencies [5999962]
- Updated dependencies [57f4975]
- Updated dependencies [d60b8e4]
- Updated dependencies [9ab2b61]
- Updated dependencies [39ae19a]
- Updated dependencies [f52a44a]
- Updated dependencies [b8395eb]
- Updated dependencies [53502c6]
- Updated dependencies [58a8ca6]
- Updated dependencies [ec04baa]
- Updated dependencies [d60b8e4]
- Updated dependencies [21a60e5]
- Updated dependencies [6aefa34]
- Updated dependencies [19c20c3]
- Updated dependencies [df33f6a]
- Updated dependencies [37199d9]
- Updated dependencies [842d624]
- Updated dependencies [e65df1c]
- Updated dependencies [18b3628]
- Updated dependencies [dc78510]
- Updated dependencies [54d400a]
- Updated dependencies [ad45f86]
- Updated dependencies [e6d5c52]
- Updated dependencies [9e9309a]
  - @betteroffice/fonts@0.5.0

## 0.5.1

### Patch Changes

- 3d4b60c: Bar and column data labels sit where PowerPoint and Excel put them: past a negative bar's end for outside end, inside the bar for inside end and inside base, centred on horizontal bars, and centred by default on stacked charts.
- baf21df: Pie and doughnut data labels sit where PowerPoint and Excel put them: centred on their slice, just inside the rim for best fit and inside end, just outside for outside end, and in the middle of a doughnut's ring.
- acbd0df: Chart axes honour their tick label position: none hides the labels and gives the plot their room, high moves them to the far side of the plot, and a deleted category axis draws no labels.
- b1fb96b: A zero-valued bar or column's data label sits on the side its value axis gives it, including on a reversed axis, as for other bars.
- 27590d9: Duplicating slides now preserves legacy and modern comment extensions, including reply threading information. Replies added to copied comments remain attached to the copied discussion.
- d9c0a82: Adds opt-in `width: "copy"` to `insert_table_column` and `insertTableColumn` to preserve existing column widths and refit the table frame. Omitting `width` or choosing `"split"` keeps the current behavior.
- 70e3441: Presentations open and show every slide when font downloads fail. Text falls back to available fonts and the editor logs one console warning.
- 375cbc3: Adds effective paragraph lists and slide titles, visibility and layout details to plugin content reads. Available by default with optional fields for compatibility with older engines.
- 4eaba8b: Table cell text without its own size or formatting now takes the slide master's other text style, and the presentation default text style only for levels the master leaves out, so table text matches PowerPoint's size and weight.
- 59deeda: Slide text is drawn word by word at its layout positions, so lines keep PowerPoint's word placement instead of drifting when the browser's font metrics differ. Shaping, combining marks and right-to-left text stay intact.
- 02818de: Shapes styled with a theme effect reference now draw the theme's outer shadow, as PowerPoint does. Sessions stored by earlier versions recover these shadows when their source is attached, without changing the stored format.

## 0.5.0

### Minor Changes

- f18a42d: Adds opt-in `setSlideLayout` and the `pptx_edit` operation `set_slide_layout` to change a slide’s layout with explicit placeholder mappings. Layout inventories include placeholder IDs and names; unmapped shapes keep their data and geometry.
- 5cf8c6d: `AsyncCollaborationReplica` gains optional `encodeStateAsUpdateChunks` and `applyUpdateChunks`. Synchronous access refused by the worker editor reports the code `sync-api-unavailable`, as in docx and xlsx.
- 67c7645: `replyToComment` now supports legacy PowerPoint threads. Duplicated slides include an independent copy of their comments and replies.
- c688743: The engine adds `duplicateSlide`, `setStoryParagraphs`, `fork` and `layouts`, edit batches add `setShapeAdjust` and `setSlideBackground` steps, and `inspectPresentation` can omit media bytes with `includeMedia: false`.
- c688743: Adds experimental `openPresentationSession` in `@betteroffice/pptx/worker`, which keeps the presentation in a worker for async reads, version-checked edits, saving and per-slide `call.frame` display lists.
- fefa072: Adds `insertTableRow`, `deleteTableRow`, `insertTableColumn` and `deleteTableColumn`, plus matching `pptx_edit` operations. Edits keep formatting, refresh refs and undo. They are refused in collaborative sessions, on merged tables and for cells with text fields. New cells take one line.
- 5455c30: Adds the `@betteroffice/pptx/worker` entry point for the worker command session, and `@betteroffice/pptx/collaboration` for `CollaborationProvider` and the presence helpers, matching docx and xlsx. The root entry keeps the presentation handle API; the worker editor and session exports live in `@betteroffice/pptx/worker`.

### Patch Changes

- efa2982: Charts draw a quoted or escaped `%` in a number format (`0.0"%"`, `0.0\%`, `0.0[$%]`) as literal text instead of scaling the value by 100 and adding a second `%`.
- c5f2b75: Saving or opening a very large document no longer ends the editing session after 60 seconds: the document worker reports progress while it works, so the watchdog only fires for a worker that has really stopped responding. Saves also skip a redundant package reparse.
- 2bc343b: Worker editors now join collaboration rooms faster without visibly replaying each retained edit.
- c688743: Text edits keep authored formatting, collaborative decks converge on concurrent shape, slide and text edits, non-PPTX or malformed packages fail to open, and large decks open, render and edit faster with bounded image memory.
- c688743: Renders far more of a deck faithfully: every preset geometry, custom geometry, cropped and filled pictures, SmartArt fallbacks, text columns, autofit, kerning, shadows and legacy embedded object previews.
- 22f572a: Fixes unnecessary inherited autofit overrides during text edits while saving changed fits for overflowing text. `setStoryParagraphs` now accepts line feeds within runs as soft line breaks.
- 1002e7e: Shape and picture shadows in the presentation editor are drawn at their offset again, instead of shifted up and to the left or cut off.
- 136b29c: The default editor shows the agent proposals button again, with the number of pending proposals, and opens the proposals panel from it. The button is hidden in read-only viewers and when proposals are not available.
- 258cbb4: Runs collaboration inside the presentation worker by default for worker editors. Incoming update bursts merge together to keep the interface responsive and reduce repeated paints.
- fa13da2: In the worker editor, Tab and Shift+Tab inside a table cell select the next or previous cell's text, wrapping across rows. Tab in the last cell keeps the selection there; adding a row from it is not supported yet.

## 0.2.0

### Minor Changes

- 80341ac: Expose opt-in operation profiles for XLSX edits and display lists, and PPTX layout, edits, and history operations.
- ad64aa4: **Breaking:** collaboration updates now carry deck schema 2.2, and a 0.1.x update is migrated to 2.2 when it is opened. 0.1.x clients cannot open a document this version saved or migrated, so mixed-version collaboration across this upgrade is not supported: upgrade every client that shares a stored update.
- 7665432: Add version-checked, all-or-nothing PPTX edit batches. `PresentationHandle.version()`, `readContent()` and `findText()` return slides and story text with the session version they were read at; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit text insertion, replacement, deletion and formatting, paragraph alignment, speaker notes, and shape rectangle, fill and outline changes as one transaction and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `ambiguous-target`, `content-mismatch`, `overlapping-steps`, `unsupported`, `invalid-step`, `limit-exceeded`) with the deck untouched. `history: "none"` keeps a batch out of undo history, and `source` records provenance only. `PptxEditorApi` gains the same operations, flushing pending input first, refreshing the editor once after an applied batch, and refusing with `read-only` while the editor is read-only. The Rust `DeckSession` and `Presentation` and the Python `Presentation` expose the same API, and proposal previews and acceptance now share the batch staging. Ids and versions are session-scoped. The Rust `EditStep` and `EditFailureCode` enums are non-exhaustive.
- affeb36: Expose the PPTX editor's commands as `PptxEditorApi.commands`: serializable state with a stated reason for every disabled command, descriptors with platform-aware shortcuts, and `execute` that runs after pending input such as a decoding picture and checks availability again. Hosts compose built-in controls with their own actions through the `toolbar` and `showToolbar` props, `PptxCommandProvider`, `usePptxCommand`/`usePptxCommandState`, `EditorToolbar mode="commands"`, `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect` and `ToolbarOverflow`, inside or outside the editor. The prop-based `EditorToolbar`, `Toolbar` and `useEditorToolbar` keep working and are deprecated. Canvas and panel proposal review, keyboard shortcuts and the default toolbar run through the same commands; a picture lands on the slide it was chosen for. Narrow toolbars move groups into a keyboard-accessible More menu, and `ToolbarDropdown` follows the menu or dialog pattern of its content. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases. `@betteroffice/pptx` adds `anchorCaret` and `resolveCaretAnchor`: plain-data caret positions that follow later edits, undo, redo and remote updates.
- 2eb2c55: Expose host save interception, awaited input flushing, and pointer position queries. Add manual undo capture, explicit boundaries, and undoable comment repositioning. `PptxEditorApi.save()` now throws while input or a pointer gesture is pending (await `flushPendingInput()` first) and after the presentation is replaced, instead of returning bytes that miss accepted input.
- 911a294: Insert a picture onto a slide from the editor. The image mints its own media part, content-type default and relationship on save; `PptxEditor` gains a small "Insert image" icon button next to the text-box tool, and `PresentationHandle` gains `addPicture`. `addPicture` takes PNG, JPEG, GIF, BMP, TIFF, WebP and SVG images up to 8 MiB, checked before the picture reaches the deck, keeping oversized bytes out of collaboration updates.
- 911a294: Reorder a shape's paint order on its slide: bring to front, send to back, and step it forward or backward. `PresentationHandle` gains `bringShapeToFront`, `sendShapeToBack`, `bringShapeForward` and `sendShapeBackward`, and `PptxEditor`'s shape-formatting toolbar gains an "Arrange" menu for them.
- 73d405c: Export PPTX as read-only structured content and Markdown. `PresentationHandle.exportStructured()` and `exportMarkdown()` read the committed deck with the version they were read at and change nothing; `exportPptxStructured(bytes)`, `exportPptxMarkdown(bytes)` and `renderPptxMarkdown(content)` do the same headless as snapshots. Schema version 1 JSON lists slides in deck order with their original index, the current shape tree depth first (a documented reading order, not one inferred from geometry), text stories whose paragraphs carry level, effective alignment, authored `bulletJson`, the list marker resolved through the layout, master and text-style cascade the renderer uses, and runs with formatting marks, links, soft line breaks, cached field results and zero-width placeholders for inline content such as equations; tables keep their grid, spans and merge continuations with each cell's current text; pictures, video, audio, charts, SmartArt, embedded objects and shape-tree elements the deck model does not hold become placeholders with alternative text, the relationships they reference, and the parts and external targets those resolve to. Every record has a deterministic id and an anchor (`slide`, `shape`, `range`, `notes`, `comment`, or `sourcePart`), a `range` anchor being the batch text target in `readContent()` offsets so a host can pass it straight into `applyEdits()`, and records read from the file carry their source part, SHA-256, element path, `sldId` and `cNvPr` id. Hidden slides and shapes (unrepresented elements included), plain-text speaker notes and comments are opt-in, notes-page text outside the notes is diagnosed even when the notes are empty, each slide exports its own shapes (an empty placeholder as empty, layout and master shapes as an `inherited-content-omitted` diagnostic), and every omission is a diagnostic. Slides an older collaboration update does not record the visibility of are exported with `hidden: null` and a `visibility-unknown` diagnostic. `maxBlocks` and `maxBytes` are checked before each slide, shape, story, table row and comment is read, stop the export at a whole record, keep truncated tables renderable, and set `truncated`; unusable limits are refused as `invalid-options` or `limit-exceeded` with `target: null`. Markdown renders slide headings, title placeholders as headings, literal list markers, pipe or entity-escaped HTML tables, object placeholders, notes and comments, with a `<!-- pptx-export:N -->` marker per block mapped to its anchor; text, alt text and metadata are escaped and kept on one line where a line break would open a block; links are kept only when the scheme of the whole target, with character references and percent escapes decoded and whitespace and controls removed, is http, https, mailto, tel, ftp or absent; and `renderPptxMarkdown` refuses content that breaks its contract (anchor kinds and owners, UTF-16 ranges, paragraphs that tile their story unless the export was truncated, unique ids, cells in column order, merge origins, nesting, one formatting mark of each kind per run) as `invalid-content`, bounds the records and metadata it validates, and stops building a block once it cannot fit `maxBytes`. The Rust `DeckSession` and `Presentation`, `betteroffice_pptx::export_pptx_structured`, and the Python `Presentation.export_structured()` and `export_pptx_structured()` expose the same export. The parser now records hidden slides (`p:sld/@show`), and the paragraph cascade and list numbering the renderer uses live in `pptx_edit::paragraph`.
- 8a5e6b8: Render PPTX pictures stored as SVG in both backends. The browser packages decode them with the browser's own SVG support, and the Rust and Python `render_png` paths rasterize them natively: shapes, paths, fills, strokes, gradients, clip paths, `<use>` and class-based stylesheets draw, under a sandbox that budgets the cost of expanding and painting a document before any of it runs. A tiled SVG repeats at its intrinsic size.
- ab3d722: Add a format-owned text search API to presentation handles.

### Patch Changes

- 6c30f4a: Draw charts closer to Office: an overlaid legend sits on the plot and a side legend is laid out from its font, number formats apply their sections, stacked category labels break onto lines, series fills keep their opacity, a value-axis title stands on its side and its ticks start at the minimum, line points sit in the middle of their categories, unstyled markers take Office's size and symbol, a gridline whose `spPr` draws no line is hidden, line and scatter labels go where `dLblPos` says, chart text is centred where the plot geometry centres it, and a lone bar series varies its colours unless `varyColors` is `0`.
- 9639a6b: Charts whose cached data names a very large point index no longer allocate a slot for every index up to it, which let a small chart use hundreds of megabytes and run WebAssembly out of memory. A cache now spans no more than its `c:ptCount`, points past it are ignored, and empty slots between points count against the chart's point limit; missing points still draw as gaps.
- 6963a67: Honour `a:normAutofit` as PowerPoint renders it: the stored `fontScale` (0.1–1.0) scales sizes, rounded to whole points below 1.0, and `lnSpcReduction` (0–0.9) is subtracted from percentage line spacing, including the implicit single-spaced default, so shrink-to-fit bodies keep PowerPoint's font size and line pitch.
- 3fb2bf7: Number `a:buAutoNum` paragraphs as one list when they repeat the same `startAt`: PowerPoint writes a list's start on every one of its paragraphs, so a four-item list marked `startAt="4"` now draws 4, 5, 6, 7 and one marked `startAt="1"` draws a), b), c). A paragraph that declares a different start still opens a new list.
- c02a145: Paint slide background pictures and honour `p:sld/@showMasterSp` on the layout. A `p:bg` declaring a `a:blipFill`, or a `p:bgRef` resolving to one through the theme's `a:bgFillStyleLst`, now paints as a full-slide image instead of a flat grey, and `p:bgRef` resolves the referenced fill style rather than only its colour override. A slide that turns off master shapes also drops the layout's own decoration, which is what PowerPoint draws, since the master reaches the slide through the layout.
- 030505a: pptx: resolve PowerPoint's built-in table styles, and stop dressing a table in
  the one `tableStyles.xml` only nominates. `ppt/tableStyles.xml` carries the
  styles a deck edited, so a table naming a style PowerPoint has never had to
  write out — `{5C22544A…}` "Medium Style 2 - Accent 1" above all, the default
  every new table and every python-pptx table takes — found nothing and rendered
  as bare text on the slide background: no header fill, no banding, no borders,
  no white bold header. 17 of the 59 tables in the 103-deck corpus, across 11
  decks, name a style their own package never defines. Three of those styles are
  now resolved from a built-in catalogue, transcribed from the definitions
  PowerPoint itself serialises when a deck does edit them. Separately, the
  `def` attribute names the style the authoring UI hands a _new_ table, not a
  fallback for one that names none, so a table with an empty `a:tblPr` no longer
  picks it up: `pptarena-010` was painting ten converted forms in `accent1`
  tint 20% where PowerPoint leaves them white.

  On the 103-deck fidelity corpus (101 scored, 1,033 pages) the mean rises
  0.89784 to 0.89900, +0.00116; 9 decks improve, led by `pptarena-061` +0.04292,
  `pptarena-071` +0.03352 and `pptarena-025` +0.02781, with no deck regressing,
  92 of 101 decks byte-identical, and page counts exact in both arms.

- 8e8f97a: Render EMF pictures that wrap a bitmap: `presentationImageBlob` unwraps an enhanced metafile whose only ink is one unscaled `EMR_STRETCHDIBITS` covering its bounds into the BMP it carries, alongside the bitmap-only WMF wrappers already handled. The blit must be an unrotated, uncropped `SRCCOPY` of a `BI_RGB` DIB that fills the metafile frame.
- 030505a: pptx: an empty paragraph now takes the height its own `a:endParaRPr` asks for. Empty paragraphs are how authors write vertical spacers, and PowerPoint sizes each one from the run properties it carries; the renderer read the size the shape's list style would have given a run instead, so on `pptarena-042` a 40pt spacer was drawn at the 211.2pt title default — 5.28 times too tall — and the error accumulated down the body until text left its placeholder and crossed the footer. The property was parsed and never read. It is now resolved through the same slide/layout/master cascade the rest of the paragraph properties already use, so it reaches text that arrives as a collaborative story as well as text read straight from the package, and a paragraph without one keeps the size it inherits today. On the 103-deck fidelity corpus (101 scored, 1,033 pages) the mean rises 0.89198 to 0.89765, +0.00568; 42 decks improve, led by `pptarena-052` +0.1101, `pptarena-055` +0.0736 and `pptarena-042` +0.0625, and one deck moves -0.000042 while its text lands 4px closer to PowerPoint.
- 3e0c311: Measure the `hexagon`, `parallelogram`, `trapezoid` and `octagon` adjust against the shortest side, and pin it at the spec's aspect-scaled maximum, so wide shapes no longer draw their slant or corner at a fraction of the width. The trapezoid defaults to the spec's 25000, and the hexagon honours its `vf` height factor, pinned so the corners stay on the frame.
- 5114756: Drag and resize placeholders that take their geometry from the layout or master, from the frame they are drawn in, and draw them with the rotation and flips they inherit. The snapshot carries that geometry as `inherited`; the first `moveShape`, `resizeShape` or `setShapeRect` makes the whole transform the placeholder's own, so it keeps its size and orientation live and after a save. The Rust crates add `Placeholder::matches`, the placeholder matching that rendering and editing share, and the facade re-exports `InheritedGeometry`.
- 030505a: pptx: a picture stored as an EMF metafile now draws when the file sets a clip. The metafile player treated any unlisted record as fatal and abandoned the whole drawing, so a single `EXTSELECTCLIPRGN` — record 12 of a typical file, and a no-op where every corpus occurrence resets to the default region — silently blanked the picture. Rectangular clips are now tracked on the device context, survive `SAVEDC`/`RESTOREDC`, and narrow the shape they draw into. 18 of 69 corpus metafiles decode where 10 did before, and on the 103-deck fidelity corpus `pptarena-042` moves 0.7229 to 0.8451 with no deck regressing.
- 6963a67: Open `spcBef` and `spcAft` percentages over a single line rather than the bare text size, the base PowerPoint measures them against, so the stock Office master's 20% gap sits where PowerPoint puts it between bulleted paragraphs.
- 58f9bfb: Render arc, cube, leftBrace, rightBrace, wedgeRectCallout, ribbon2, swooshArrow, and circularArrow with their PowerPoint geometry. Preserve separate fills, shaded faces, and open outlines; complete cloud callout details and folded-corner shading, use circular rounded-rectangle corners, and honor stroke joins in browser and native rendering.

  Expose `geometryFallback` diagnostics on shapes, picture fills and masks.

- 60c79dd: Draw eleven more PowerPoint preset shapes. `donut`, `noSmoking`, `corner`, `foldedCorner`, `mathMultiply`, `bentArrow`, `ribbon`, `ellipseRibbon`, `cloudCallout`, `wedgeEllipseCallout` and `wedgeRoundRectCallout` fell back to a plain rectangle; they now follow their ECMA-376 definitions, including the elliptical arcs `arcTo` measures by polar angle rather than by ellipse parameter.
- 7faab61: Free a proposal's cached preview once it is rejected or accepted, so a long review session no longer grows memory with every proposal, and previewing a rejected or accepted proposal fails with "no proposal" again instead of returning its stale preview.
- ad64aa4: A collaboration update saved by 0.1.x and reopened with its source file saves an unedited deck byte-identically again: run caps and colour-mapped `tx1`/`bg1` run colours are restored from the source for the text the 0.1.x seed wrote, in long and edited stories too, and the preset adjustments the 0.1.x seed stored as defaults, where no collaborator has changed them, move to the current defaults instead of drawing default stars as near-polygons. In JavaScript, a matching source that cannot be reattached now throws instead of opening a session that cannot save, and a save refuses rather than drop run baseline or spacing it could not recover.
- 7f158c7: Support `a:rPr/@cap`, so a run that asks for all caps or small caps is drawn that way. `all` uppercases the run for drawing and `small` also draws the lowercase stretches at Word's 0.8× small-cap size; `none` turns off an inherited setting. The value cascades from a slide master's and layout's `a:defRPr` the way the other run properties do, and the uppercasing itself is now shared with DOCX rather than reimplemented. Casing is a display property: the stored run text keeps the author's casing, so the editor's story, the caret offsets it reports and the saved parts are all unchanged. Measured against the PPTArena corpus tail, where `cap="all"` reaches titles in `pptarena-051`, `pptarena-052`, `pptarena-054` and body runs in `pptarena-034`.
- 3830d79: A character a face lacks is drawn from a script fallback face registered with `registerFallbackFont`.
- 6963a67: Measure a single-spaced PowerPoint line as 1.2 em of the line's largest font, the pitch PowerPoint 16.113 uses for every face, so percentage line spacing no longer inherits the substituted face's own ascent, descent and line gap and multi-line bodies stop drifting away from PowerPoint down the shape. Super- and subscript ink still pushes the line box out past that pitch.
- 27bf1fc: Resolve `tx1`/`bg1`/`tx2`/`bg2` scheme colours through the slide's colour map: the master's `p:clrMap` and any `p:clrMapOvr/a:overrideClrMapping` on its layout or the slide itself now decide which `a:clrScheme` slot each name reaches, so dark-master decks paint their backgrounds, shape fills and text the way PowerPoint does. One shared resolver feeds the render, snapshot and save projections, so they cannot disagree about a slot.
- e0d12f3: Render a slide at the page extent PowerPoint exports. A slide's page box is a whole number of points, so `p:sldSz` snaps there before the pixel scale, and the canvas backing store now covers a fractional extent by rounding up, matching what the raster path already does. An A4 deck whose `p:sldSz` is 10691813×7559675 EMU renders 1755×1240 px at 150 DPI, the size of PowerPoint's own PDF page, instead of coming up a pixel short.
- 18e1f32: Draw star presets with the spec's inner radius, per-preset default adjustment, and frame-filling radius factors.
- d76b4db: Resolve pictures stored only as SVG: a blip with no `r:embed` of its own takes its media from the Office SVG extension (`asvg:svgBlip`), for pictures and shape picture fills alike. A blip that carries both keeps its raster image.
- c5f1467: Draw the shape a Wingdings, Wingdings 2, Wingdings 3 or Webdings `a:buChar` addresses. Those faces reach their glyphs by font position, through a private-use cmap at `U+F0xx` or the raw byte, so the character a deck stores for one of them names a slot rather than the character to draw. Slots for circles, squares, hollow boxes, diamonds, and the solid triangles and arrowheads now resolve to the nearest Unicode character the bundled faces cover. The shapes come from the faces' own glyph names and the sizes from matching each glyph's ink width against the candidates', confirmed against PowerPoint's own render of the corpus decks. An `a:buChar` under a text face, or one that is already a real Unicode character, is drawn exactly as authored.
- 6c30f4a: Render slide text closer to PowerPoint: autofit keeps point spacing and rounds sizes to whole points below a scale of 1.0, automatic numbering skips blank paragraphs, text is centred within its line spacing, named families use their own text metrics and heavy weights, text outside placeholders takes the presentation's `defaultTextStyle`, and right-to-left paragraphs are laid out from the right.
- 030505a: pptx: a tab in slide text now advances to a tab stop. Text layout had no notion
  of tabs at all, so a `U+0009` went to the shaper like any other character and
  came back as the fallback face's `.notdef` — a box where that face draws one,
  nothing where it does not, and in both cases an advance that owed nothing to the
  stops the file declares. Tabbed columns collapsed into the run before them, and
  the wrong width moved the wrap point and grew the table row around it.
  `a:pPr/@defTabSz` and `a:pPr/a:tabLst` are now read and inherited through the
  same slide/layout/master cascade the other paragraph properties use, and a tab
  takes the first declared stop past the pen or, failing that, the next multiple
  of the default pitch — one inch when nothing declares one — measured from the
  text area's left edge, painting no glyph and never reaching past the line. A
  hanging indent adds the implicit stop at the paragraph margin that its first tab
  lands on; a marker already owns that space here, so only an unmarked hanging
  indent has any. 20 of the 103 corpus decks carry tab characters, 17 of them on
  slides. On the 103-deck fidelity corpus (101 scored, 1,033 pages) the mean rises
  0.89765 to 0.89784, +0.00019; 16 decks improve, led by `pptarena-033` +0.00695,
  `pptarena-050` +0.00325, `pptarena-043` +0.00282 and `pptarena-010` +0.00181,
  with no deck regressing and page counts exact in both arms.
- af6292e: pptx: a slide whose background fill is fully transparent now renders on white paper instead of leaving the page unpainted. A master declaring `solidFill` at `alpha="0"` produced a paint rather than no paint, so the existing white fallback never fired and the slide came out as a hole onto whatever sat behind the canvas — which a PNG export then flattened to black. PowerPoint paints those slides white.
- 1f84618: Render slides that carry a picture the browser cannot decode: `paintSlide` treats a rejected `resolveImage` as an unresolved picture, so the remaining primitives on that slide, and every later slide, still paint. A resolver that rejects — `createImageBitmap` raises `InvalidStateError: The source image could not be decoded` for EMF, vector WMF and other media no browser decodes — previously rejected the whole `paintSlide` call, blanking the slide. The picture's own outline still strokes, matching an unresolved asset.

## 0.1.1

## 0.1.0

### Minor Changes

- d6ba9da: Add session-local PPTX agent proposals with atomic acceptance, stale-target checks, rendered previews, and one-step Undo. Expose the workflow in Rust, TypeScript, and Python. Show inline text diffs and previous/proposed shape bounds on the React slide canvas, with proposal selection, accept/reject controls, and a review panel for before/after previews.
- d6e6e91: Read, add, reply to, resolve and remove PowerPoint comments in both the legacy and modern formats, saved by patching the existing comment XML in place (deck schema 2.1; older clients reject new updates until upgraded).
- bf84789: Set paragraph alignment from the presentation toolbar.
- 387f239: Add PPTX-to-PNG export for Rust, Python, and browsers, plus an Export PNG button
  in the React editor.

  Rust: enable the `raster` feature; exhaustive `Error` matches must handle the new
  `Raster` variant.

- 21b48f3: Edit per-slide speaker notes that persist through saves and collaboration updates, and present slides fullscreen from the React editor with keyboard navigation.
- ef5cdee: Render DrawingML tables with styled cells, merged regions, borders, and text-driven row heights.

### Patch Changes

- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- bd69e9e: Draw DOCX plus presets as twelve-vertex crosses from the ECMA-376 arm guide instead of rectangular fallback, with default and missing-adjustment shapes sharing the same path.
- d926fb0: Correct tint proportions in shared OOXML color resolution so lighter theme colors blend toward white as authored.
- cae162d: Drop redundant buffer copies around the wasm boundary and per collaboration update.
- 6ae0b92: Read the shapes an `mc:AlternateContent` contributes to a shape tree — the first `mc:Choice` whose `Requires` namespaces are implemented, otherwise the `mc:Fallback` — and keep edits, deletions and no-edit saves aligned with the branch that holds them.
- 010865c: Measure block arrow heads from the shortest side while preserving shaft widths across aspect ratios.
- 2877aba: Render automatic list numbers with bullet formatting, preserve explicit restarts when editing and saving, and migrate collaboration snapshots to deck schema 2.1.
- 1f30ea0: Apply picture duotone, biLevel, grayscale and colour-change effects in Canvas, PNG exports and the native viewer, preserving alpha and migrating older collaboration snapshots.
- abb1e2c: Apply a picture's `a:lum` brightness and contrast in Canvas, PNG exports and the native viewer.
- 899aac5: Round an automatic value axis to whole `{1, 2, 5} x 10^k` steps and widen its unpinned ends to the next step, so a stacked bar no longer ends on the plot edge.
- c4985a8: Respect explicit chart data label settings that disable every field.
- bfc3231: Reserve space for top and bottom chart legends, wrap their entries to fit, and center PowerPoint chart titles.
- 89a2134: Stroke a chart series' line at the width its own `c:ser/c:spPr/a:ln` declares instead of a fixed 2px, and draw no line at all when that outline is `a:noFill`.

  Migrate collaboration snapshots to deck schema 2.1, importing series lines from a reattached source.

- d2aaf9c: Paint a chart's own `c:chartSpace` fill instead of a white ground, and stroke each axis line with its own `a:ln` colour and width, or not at all under `a:noFill`.

  Migrate collaboration snapshots to deck schema 2.1, importing chart-space fills and axis lines from a reattached source.

- c9b72bf: Draw chart titles, axis labels, legends and data labels in the family, slant and character spacing their `c:txPr` declares, instead of the theme minor font upright and untracked. A chart title's own `c:rich` run properties now override the paragraph default they sit under, and a reattached source refreshes the text properties of a stored chart. A DOCX chart paints the tracking its text properties declare instead of only reserving room for it.
- bc34dfc: Parse connector shapes and preserve legacy collaboration updates when editing and saving.
- 0c9b52e: Render numeric custom geometry paths, including elliptical arcs and separate path fills and strokes. Preserve custom geometry in deck schema 2.1 collaboration snapshots.
- 69167fe: Paint justified lines at their caret positions and keep editor gestures consistent.
- 413499c: Preserve weight and slant when substituting missing presentation fonts, and choose
  the nearest fallback style consistently regardless of face registration order.
- 2044df7: Render gradient outlines across browser, raster, and native backends while preserving their paint through theme inheritance, width edits, and legacy snapshot migration.
- 8b48e8d: Render unordered gradient stops correctly in slide display lists and raster output while preserving equal-position stop order and source XML.
- 54fdaa0: Skip hidden slide shapes and hidden groups' descendants when painting and hit-testing.

  Deck schema 2.1 migrates existing 1.0 and 2.0 documents by recovering hidden flags from stored package data. Older clients reject the new schema.

  `ShapeSnapshot.hidden` is optional and omitted when false, preserving unchanged snapshot JSON. Only hidden shapes store a Yrs key; the schema stamp changes for all decks.

- cca2618: Transpose horizontal bar chart axes, preserve category direction, and reserve space for category labels, axis titles, and secondary value ticks.
- 2b639b9: Render triangle, open arrow, stealth, diamond, and oval line ends on the PPTX
  canvas, preserving their independent width and length settings.
- 2c90c17: Apply inherited list styles and render character bullets with their own formatting while preserving caret positions and migrating collaboration snapshots to deck schema 2.1.
- a61781d: Replay EMF GRADIENTFILL records as shaded bands and the BITBLT raster operations that carry no source bitmap, instead of rejecting the whole metafile.
- 25c7ea3: Render supported EMF and WMF vector pictures with crops, masks and fill rules, and preserve OLE fallback pictures through deck schema 2.1 collaboration updates.
- d280c87: Keep hyperlinks, fields, and every other unmodeled run markup when a text edit spans several source runs. Surviving text is written back onto the run it came from, typed text extends the run before it, a field whose text changed becomes a plain run so PowerPoint does not overwrite it, and a run whose text is deleted takes its markup with it.
- 22ce4e9: Parse `a:effectLst/a:outerShdw` and paint the drop shadow of filled and outlined shapes in Canvas and PNG exports.

  Preserve shadow scale and alignment across deck schema 2.1 snapshots. Bound per-slide shadow work in Canvas and PNG exports.

- 3d95068: Apply inherited paragraph line spacing, preserve baselines for expanded point spacing, and migrate collaboration snapshots to deck schema 2.1.
- 088d177: Narrow a paragraph's wrap width by its right margin, inherited from the master text styles, a layout or shape `a:lstStyle`, or the paragraph itself, and recover it from an attached source for collaboration snapshots written before deck schema 2.1.
- 875d556: Open the space a paragraph asks for with `a:spcBef` and `a:spcAft`, inherited from the master text styles, a layout or shape `a:lstStyle`, or the paragraph itself, and recover them from an attached source for collaboration snapshots written before deck schema 2.1.
- 70e7394: Crop pictures to their `srcRect` and clip and outline their preset masks in Canvas, PNG exports, and the native viewer. Preserve JSON for uncropped rectangular pictures.
- acab663: Paint a picture's outer shadow from the silhouette of its alpha in Canvas and PNG exports, and keep a picture-filled shape's shadow through the image rewrite.
- 0824bff: Scale chevron and homePlate adjustments from the shortest side, allow their points to span the full width, and normalize DOCX preset guide values consistently.
- 069e4d6: Render superscript and subscript runs at their shifted baselines and preserve their formatting through edits and saved decks.
- 1e86217: Render gradient-filled text using its lowest valid stop and preserve authored gradients across text edits until their color changes.
- 89f8f7b: Preserve each text run's colour, weight, italic, underline, and size while keeping identically styled adjacent runs grouped.
- f5d9fd9: Render and preserve run character spacing through edits, collaboration snapshots, and saved presentations.
- e5c4521: Collapse the never-released deck schema chain into a single 2.1 step, so a 1.0 or 2.0 snapshot still migrates and reopens exactly as before.
- 5c015e9: Refuse shape adjustment edits on custom geometry instead of silently dropping them on save, and report an exhausted shape id space instead of overflowing it.
- 9274a2b: Render stretched picture fills through shape geometry and retain their source data across collaboration snapshots.

  Migrate collaboration snapshots to deck schema 2.1, preserving source imports and edited text.

- 25d4ee4: Use shape font-reference colours above master text defaults while preserving run, paragraph, and placeholder colours.
- 7fdc0ee: Evaluate slide-number fields on masters and layouts, counting from the presentation's first slide number.

  Collaboration snapshots use deck schema 2.1. Older snapshots migrate to deck
  schema 2.1; missing starting numbers default to one. Readers supporting only
  older schemas reject 2.1 snapshots.

- 60113a3: Parse `a:tbl` into a real table model: the column grid, row heights, cell spans and merge continuations, direct cell fills and borders, and the `a:tblPr` style flags. A cell's `a:tcPr` anchoring, text direction and margins fold into its text body.

  Recover a table's geometry and cell formatting from a reattached source, folded into the unreleased schema 2.1.

- 253d680: Add the `table` display-list primitive, a container whose cells paint clipped to the table rectangle in every backend, and raise the display-list contract version to 2.
- a139ae9: Stop a table's first cell painting as loose slide text on top of the graphic frame that holds it.
- 051830e: Parse `ppt/tableStyles.xml` and resolve a cell through the table style cascade: `wholeTbl`, the row band, `firstCol`/`lastCol`, `firstRow`/`lastRow`, then the cell's own `a:tcPr`, with each part's borders applied against the sides of its own region and an `a:noFill` edge clearing what a lower part set. A reattached source restores the styles a stored package never carried.
- 07d72ce: Keep shape text unmirrored and honor vertical text direction, insets, and caret positions without changing ordinary horizontal rotations.
- 1af946f: Render overflowing text at its intended size and anchor across backends, preserve explicit clipping, and keep transformed text clickable while migrating collaboration snapshots to schema 16.
- a3b2acd: Resolve DrawingML font references to the theme's major or minor script face, using its Latin face when the requested script slot is empty.
- 2710a41: Resolve PPTX theme fill and line references, including background fills and placeholder colour transforms. Preserve explicit shape and placeholder formatting. Preserve font reference colours from the existing text-style resolver.

  Migrate deck snapshots to deck schema 2.1, preserving edits, numbering and source ordinals.

- b1f5c91: Render embedded TIFF pictures in browser presentations by converting them to PNG inside the PPTX WASM boundary. Uncompressed, LZW, PackBits and deflate sources are supported, including grayscale, RGB, palette and CMYK images; other compressions are skipped.
- bbd80c5: Turn `eaVert` and `mongolianVert` text boxes the way `vert` turns, run Mongolian columns left to right, and stack `wordArtVert` and `wordArtVertRtl` one character to a line.
- 7ce54d6: Render bitmap-only WMF images in the slide editor and expose presentationImageBlob for canvas image resolvers. Preserve original media bytes when saving.
- 863b70e: Reject a WMF picture whose MOVETO or LINETO record is too short to hold its point, instead of drawing it without that line.

## 0.0.4

### Patch Changes

- b962e66: Every OOXML chart family now draws with its own renderer instead of falling through to bars: area, scatter, bubble, radar, stock and surface join bar, line and pie. Stacked and percent-stacked grouping, gap width and overlap, marker symbols, data labels composed from `c:dLbls`, chart text from `c:txPr`, log scales, reversed axes, tick marks, gridlines and secondary value axes are all honoured, and `lumMod`, `lumOff` and `satMod` colour modifiers resolve so themed charts no longer draw oversaturated. Fixes horizontal bar charts, which ignored the zero baseline and drew negative values as nothing.
- 1b6a249: Charts in a presentation render for real instead of drawing a grey placeholder. Chart parts are loaded through the slide, layout and master relationship cascade, their colours resolve against the deck theme, and the plot streams into slide primitives with an accessible label. Data labels, axis titles and per-point colours draw, and an `ofPie` group now plots as a pie rather than as columns.
- 6947366: A deck whose chart part cannot be read now opens with that chart missing, instead of the whole file being refused; slides, masters and text come through intact. Chart parts are read against a budget of their own, so a valid deck whose charts carry large cached series opens with every chart, and the part the parser declined is still written back untouched on save. That budget is one pool for the whole deck, so a chart beyond what it covers is declined the same way.
- 34541ae: PPTX decks now save with edits included, across every surface. The engine diffs the live CRDT state against a freshly seeded copy of the source package and writes back only what changed: untouched slides keep their exact source part bytes, edited slides are patched at the XML level so unmodeled markup — transitions, timing, unknown attributes — survives, and inserted or deleted slides rewrite `presentation.xml`, its relationships, and `[Content_Types].xml`. `Presentation::save()` in `betteroffice-pptx` no longer discards edits, `PresentationHandle.save()` returns the bytes on the npm core, `PptxEditor` gains a save toolbar button, Ctrl/Cmd+S, `onSave` and `fileName` props, and `save` on its `onReady` api, and the Python binding's `save`/`save_path` serialize edited decks instead of raising — `UnsupportedWriteError` is gone.

  Inside an edited paragraph, untouched runs keep their exact source markup; an edit contained in a single source run is rebuilt onto that run's properties, so hyperlinks, strikethrough, and spacing survive it. An edit spanning several source runs rewrites the span from the modeled styling — hyperlink and field bindings inside that span do not survive, which is the known write-back limitation.

- 6c7e94a: A deck snapshot persisted by the previous release opens again. Charts made the stored package a version 2 document, and the version check demanded an exact match, so every version 1 snapshot — every presentation a collaborator had already edited and saved — came back as `unsupported deck schema version` and could not be reopened.

  `open_from_update` now migrates instead of refusing. A version 1 document hydrates, its stored package is read back and rewritten in the current shape, and the document is stamped version 2, so the next snapshot the session writes is a version 2 one and the upgrade happens once. Nothing else in the document changes: the slide order, slide, shape and story containers were already identical between the two versions, and the only difference was the chart list the stored package gained. That list is optional when reading, so a package written before charts existed loads with none rather than failing on a missing field. Two clients opening the same old snapshot write the same migration and converge.

  A version this build does not know — a document from a newer release, or one whose version is missing or nonsense — is still rejected, and still reported before the stored package is parsed so the version is the error the caller sees.

## 0.0.3

### Patch Changes

- 5212690: Google Slides-style editor toolbar for the PPTX editor: new-slide split button
  with layout picker, undo/redo, zoom, select and text-box tools, and contextual
  text formatting that also applies to whole shapes on selection. Text formatting
  now spans paragraph boundaries as a single undoable operation, double/triple
  click select word/paragraph, and roundRect corners render circular per the
  OOXML adj value instead of stretching with the shape.
- c134b2f: Collaborative presence: remote collaborators' shape selections render as colored outlines with name flags, with toolbar avatar chips and filmstrip dots showing which slide each peer is viewing.
- b87185f: Shape insertion and styling: a Slides-style shape picker inserts preset
  geometries (rectangles, ellipse, polygons, stars, arrows, chevron) by click
  or drag, and selected shapes get contextual fill, border color, border width,
  and corner-radius controls backed by new undoable, collaboration-native
  addShape/setShapeFill/setShapeStroke/setShapeAdjust engine operations.

## 0.0.2
