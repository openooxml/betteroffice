# @betteroffice/python-pptx

## 0.6.0

### Minor Changes

- 1481092: **New:** `groupShapes` and `ungroupShapes` (Python `group_shapes` and `ungroup_shapes`) group shapes on a PowerPoint slide and take a group apart again, without moving anything. Edit batches and proposals accept both, in decks that are not shared.
- 431c8be: **New:** `setSlideHidden` and Python `set_slide_hidden` leave a slide out of the slide show or put it back in, outside shared sessions. Batches and proposals accept it; an agent's review says `hidden` or `shown`. The slide show passes over hidden slides.
- 7e97b08: **New:** `addTable` and Python `add_table` insert a table on a PowerPoint slide from a `TableDraft` with rows, columns, position, size and optional cell texts, in the deck's default table style. Edit batches and proposals accept it too. It works outside shared sessions.
- 1f49caa: **New:** `setParagraphBullet` and Python `set_paragraph_bullet` number or bullet paragraphs in a presentation, or remove their marker. A list can start at any number.
- 10172f9: **New:** `setSlideSize` and Python `set_slide_size` change the width and height of every slide, such as 4:3 or A4. Edit batches accept it too, with the new target `deck`. Shapes keep their position and size. It works outside shared sessions.
- ad9feda: **New:** `setSlideTransition` and Python `set_slide_transition` set or remove the cut, fade, push, wipe or split transition of one or more slides, with its duration and advance timing. Edit batches and proposals accept it too. It works outside shared sessions.
- 65f7a29: Adds built-in `Presentation.export_pdf()` with slide selection, metadata and a byte limit. It returns a `PdfExport` with bytes and `PdfWarning` entries and skips hidden slides by default.

### Patch Changes

- 1c01768: Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
- 3bfc577: Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.
- 1f39e6f: PDFs of presentations and workbooks and PNGs of sheets include photos of 48 megapixels and more; PNGs and PDFs of documents and PNGs of slides include progressive 48-megapixel photos. Sheet PNGs report pictures left out: `onDiagnostic`, `skipped_images`. **Breaking:** Rust's workbook `RenderedPng` gains a field.
- a555faa: PNGs of documents, slides and sheets show pages with many photos of 12 megapixels, and in documents and slides photos of 108 and 200 megapixels.
- f445bc5: Arabic and Persian text in PDF exports can now be copied and searched in its reading order in Chrome and other viewers.
- 3bd8dfe: PowerPoint PDF exports now draw PNG pictures whose file ends without the closing PNG chunk, as browsers do.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- 7cf4a38: Bullets and list numbers no longer overlap the first word when a slide leaves too little room for them. The first line wraps with the marker in place.
- a669330: Edited presentations whose parts begin with a byte order mark are saved with every other byte in place, and presentations that use another prefix than `r` for their relationships open.
- 1ce3fe7: At a line break inside a paragraph, End, Home and a click put the caret on the line it is shown on. Two line breaks in a row, or one in an empty paragraph, show every line they open.
- 4df2c1c: When several people edit a presentation, the changes of a colleague arrive faster, most of all in decks with many pictures.
- 18a44c2: A click on a bullet or number in slide text with columns puts the cursor into its own line, no longer into the column beside it.
- b6228a2: A new comment in a presentation shows its own author when the file is opened again, also where the file still lists the authors of deleted comments.
- 109eae9: Comments and replies added to a presentation after it was saved and opened again are all kept, each with its own ID, in a shared presentation too.
- 14182fe: A new colour for outlined text, a new bullet in place of a picture and the first slide of an empty presentation are saved in the order of the file format.
- 83facca: Text in front of the caret keeps its language, highlight, outline and shadow in the saved presentation when you press Enter.
- 51c6d8d: Pasting many lines at the cursor in a slide is fast and no longer ends the editing session. Enter no longer gets slower with the number of slides.
- 0eaa415: Typing in a long presentation is faster.
- 7b522eb: A text size given to a line break inside a paragraph is kept in the saved PowerPoint file, so the line below it stays in its place.
- 416b201: Lines on a slide keep their own indent, line spacing and bullet on screen when a line is added, removed or moved above them. List markers and alignments that were turned off no longer come back on the slide.
- d212010: A saved presentation keeps the links in front of the caret when a line is split with Enter.
- e237806: A bullet on a slide written with several characters draws only the first, as in PowerPoint.
- 7a1c3bb: Bold slide text now renders with full weight in PNG and PDF exports when the chosen typeface offers a regular cut only.
- f185fbd: A bullet or list number takes the characters its own font lacks from a font that has them, in PNG and PDF exports of slides and in the editor.
- e17667c: PowerPoint PDF exports now list the slide titles as bookmarks and name the language of the deck by default.
- ff6a261: Slides with photos that cast a shadow are turned into PNG and PDF faster.
- 8f93d9a: Slides with Arabic, Hebrew, Thai and other text with marks are drawn as in PowerPoint in PDF and PNG exports. In lines that mix writing directions, the editor places words, numbers, brackets and spaces as PowerPoint does.
- 41d1f4d: A shared presentation in which an undo in an earlier version left a shape without position or size opens again, with the shape where it was. Everybody in it needs this version.
- acad3cc: A link to a slide goes to that slide again, not to a copy of it that stands before it.
- cbbf805: Slides with soft shadows are turned into PNG and PDF faster.
- 18313ed: PowerPoint tables show the background of their table style behind the cells. **Breaking:** in Rust, `TableStyle` gains the field `table_bg`; struct literals set it.
- ee85d75: An edit placed between the two halves of an emoji takes the whole emoji, as in the Word editor.

## 0.5.1

### Patch Changes

- 5b95838: A placeholder with its own shape style is drawn with that style's fill, outline and effects, even where the slide master sets none. White titles on a colored box no longer disappear.
- 7ace6c3: Editing a title that is too long for its box shrinks it to 90 % at most, as PowerPoint does. Before, it could shrink to 25 % with tighter lines.
- 7b430cd: Undoing a move or resize that somebody else made to the same shape at the same moment no longer stops the editor or cuts everybody in the shared presentation off from each other.

## 0.5.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- 05ff174: `addLine` and Python `add_line` can route a bent connector between box sides with `fromSide` and `toSide`, an optional `detour`, and `adjustValues` for its bends. The slide canvas also paints the parts of a shape that lie outside its frame, such as a callout's tail.
- 8a77280: Slide text links now use the theme’s link colour and an underline by default. PowerPoint keeps your chosen colour where the saved link matches the on-screen target. Newly stored collaboration documents require this version or later; saved files open in any version.
- b5e0137: Add `blockMarkers`, on by default, to PowerPoint Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_pptx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `PptxMarkdownOptions` must add `block_markers`.
- 2a35bca: Exports of a PPTX hold equations as LaTeX by default: the structured JSON as runs of the new kind `equation` with `latex`, `text` and `display`, the Markdown between dollar signs. They were `unsupported` runs without their content.
- b5e0137: PowerPoint Markdown exports now count the returned Markdown text toward `maxBytes` (`max_bytes` in Python and Rust). A table that does not fit ends after its last complete row or is left out if fewer than two rows fit.
- 467dc13: `addShape` and Python `add_shape` can create a preset shape with `text` and its style. A vertical `textAnchor` (`'t'`, `'ctr'` or `'b'`) can be set on added shapes and text boxes, and shape snapshots report it.
- 1b57f74: `setShapeRotation` and Python `set_shape_rotation` turn a shape, picture or group around its center to an angle in clockwise degrees. Edit batches and proposals accept it too. Tables and charts cannot be rotated.
- 2a35bca: PowerPoint Markdown exports now show text in symbol fonts as the characters a reader sees. Structured text and field runs include `displayText` (`display_text` in Rust) when the displayed characters differ from the stored `text`.

### Patch Changes

- 439482c: Identifying the fonts used on slides with several tables is faster.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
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
- a030770: Slides with nested clipped content such as tables and charts render to images faster.
- b9f725a: Presentations reopened from a stored update with the same client ID keep every shape, table cell and comment when they are edited again, and still open afterwards.
- ef3735e: In boxes with one or four rounded corners, text keeps clear of the corners when the file specifies their size and follows the corner size when you change it.
- c389727: Saving a presentation no longer fails after you change the order of shapes on a slide with an equation or an ink drawing, or of the shapes next to one.
- 07a9605: Save every adjustment of a new or adjusted preset shape. PowerPoint refused decks with an added hexagon or star, or with one changed adjustment on an arrow, callout or similar shape. Stars and hexagons from PowerPoint files can now be adjusted.
- fd355bc: SmartArt labels are placed where PowerPoint puts them. In the worker editor, a click on SmartArt selects the graphic as one object, which can be moved, and a click on artwork from the slide layout or master clears the selection.
- f8249bc: Inside a word drawn in a stand-in font, a letter may narrow to half its width before it is left to overlap the next one, and a `1`, dot, comma, colon, bar or quote is usually no longer stretched.

## 0.4.1

### Patch Changes

- ce0323e: PPTX diagrams that contain themselves no longer crash: the repeated diagram, or one nested more than 128 deep, draws as a placeholder.

## 0.4.0

### Minor Changes

- ca8b6c1: Adds opt-in `addLine` (and `addLine` proposal edits) for native connector lines, extends `ShapeStroke` with optional `dash`, `headEnd`, and `tailEnd` properties, and renders OOXML preset dash styles and line ends in canvas and PNG output. Existing strokes keep their defaults.
- 06b54f7: Adds opt-in `placeholders` to Python `Presentation.insert_slide` and `Presentation::insert_slide_with_placeholders` to the Rust facade, creating the layout's title, subtitle and body placeholders as empty text shapes on the new slide. Off by default.

### Patch Changes

- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- 3d6b981: The native package now accepts WOFF2 faces in `registerFont`, `registerFallbackFont`, the `fonts` and `fallbackFonts` open options, and PNG export fonts. The Python package accepts WOFF2 faces in `register_font` and `register_fallback_font`.
- 20d5f79: A font picked for Chinese, Japanese or Korean text in a presentation now writes the DrawingML East Asian typeface (`a:ea`) on save, so PowerPoint keeps the chosen font on reopen. Latin-only edits and non-font changes preserve the authored East Asian typeface.
- c91e3b4: PPTX text preserves transparency from DrawingML fallback colors and `#RRGGBBAA` colors. Lines that fit apart from sub-pixel rounding stay on one line, and fonts up to 64 MB can be registered.
- a42798b: Documents saved on Windows are now byte-identical to the same documents saved on Linux and macOS. Saved content does not change.

## 0.3.0

### Minor Changes

- 34bb0eb: The Python `Presentation` gains the operations the Rust and TypeScript APIs have: text search, caret anchors, notes, layouts, backgrounds, pictures, z-order, table row and column edits, history receipts, every text style field and an opt-in acceptance receipt. Pass `receipt=True` to `accept_proposal`.
- bd6c8b5: Adds `strike` to PPTX text styles and Python text runs and editing methods. Single and double strikethrough render by default, inherit from slide styles, and survive saving; clearing direct strikethrough removes the attribute when no inherited override is needed.
- 34b5676: Adds opt-in `insertTableRow`, `deleteTableRow`, `insertTableColumn`, and `deleteTableColumn` proposals, including Python proposal dictionaries. Review previews show table structure changes with translated labels, and acceptance applies the proposal as one undo step.
- 3e30099: Adds opt-in `reorderShape` proposals for moving shapes to the front, back, forward or backward, including Python dictionaries and agent tools. Review previews show the new stacking order with translated labels, and acceptance applies the proposal as one undo step.
- 750cbbb: `render_png` takes a target: `render_png(slide)` becomes `render_png({"slide": slide})`, still by index or ID, with scale, background and shadow options as keywords.
- 3eb1353: `Presentation.proposal_slide_strip` and `layout_proposal_diff_slide_by_id` match the TypeScript proposal preview API, and `render_proposal` resolves slide IDs and indices in the proposed deck, so inserted slides render. `Proposal.refs` and `ProposalChange.kind`, `before_index` and `after_index` carry the structural proposal fields.
- 54d400a: DOCX no longer defaults to Google Fonts. Unbundled families share one substitution table. XLSX fetches only substitutes' visible-text character-range files from Bunny Fonts via `remoteFonts` or `setRemoteFontProvider` ('bunny', 'google', custom URL, 'off'). Python adds `font_substitute`. In DOCX, `setRemoteFontProvider` and `setGoogleFontsEnabled` have no effect.

### Patch Changes

- 8875bfa: Chart data labels and value axes linked to their source cells use the cached format of the values, so a `"$"#,##0` series labels $3,750; without a cached format they keep their own code. Linked pie percentages show a plain percentage.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- 2dacc3c: A caret anchor whose slide or shape was deleted now resolves to null, or to its offset again once the deletion is undone. Typing, deleting or formatting in such a story is refused with an error instead of being silently dropped from the saved file.
- cade718: Kanji in Japanese decks now load and paint with Noto Sans JP instead of also fetching Noto Sans SC: Han text takes its CJK face from the run, paragraph mark or style language (Korean, Traditional and Simplified Chinese likewise).
- 91c80bf: Adds opt-in `Presentation.open_from_update`, `set_collaborative` and undo capture controls to Rust and Python. Python adds opt-in `on_update` subscriptions with synchronous callbacks after edits and remote updates.
- cc67df9: A slide deletion proposal becomes stale when the slide's comments change after it was staged, so an ordinary accept no longer deletes a comment, reply or resolution made in the meantime.
- ffe5b78: Rust and Python presentations gain the TypeScript names as aliases: `add_undo_boundary`, `list_proposals`, `encode_state_vector`, `encode_state_as_update`, `encode_diff`, and `apply_update` in Rust. Existing names stay.
- d34e388: Rust and Python presentations gain `hit_test`, `register_fallback_font` and `layout_proposal_diff_slide`, matching the TypeScript API. Python adds `inspect_presentation`, which includes media bytes unless `include_media=False`, as in TypeScript.
- 1398cff: Default fonts now load CJK script coverage for unmapped families and mixed text when the CJK packs are available; other scripts keep the browser font. `requestedFontFacesJson` adds optional `scripts` per face, and presentations with only coverage fonts render successfully.
- f3ac970: Saving an edited slide with many identical shapes no longer takes time that grows with the square of their count. The splice that keeps untouched XML now has a work bound and regenerates the slide past it.
- b523c8f: Text typed with a run's own formatting stays in that run when the run says `strike="noStrike"`, instead of starting a new run without it. Typing after turning strikethrough off still comes out unstruck.
- 47edf38: Slide text stored with CR LF or a lone CR reads as one line break, as in PowerPoint, so an edited paragraph no longer saves a stray carriage return and the text can be written back unchanged.
- 2758dfd: The Python packages now install the bundled fonts as `betteroffice-fonts-latin`, `betteroffice-fonts-intl` and `betteroffice-fonts-cjk` and render with them from disk; nothing is downloaded. `register_font` still adds or replaces a family.
- 3724a28: Presentations opened with `open_collaborative`, `open_collaborative_with_limits` or `open_from_update` now refuse table row and column insertions and deletions, as shared TypeScript sessions do. Peers can still edit cell text and merge those changes.
- d1166bc: `Presentation::save` in Rust and `Presentation.save` in Python succeed after slides are deleted and prepare fonts for added slides. DOCX layout limits a section's column count to what Word supports, so a very large count no longer stalls `Document::layout`.
- ad45f86: Adds opt-in `decode_font_face` calls for zstd and woff2t font pack faces. Rust facades expose the shared `betteroffice-fonts` decoder as `fonts`; Python returns font bytes and an optional transformed payload.
- f13ed22: SVG and metafile pictures in native slide PNGs render within a bounded cost per picture and per slide, drawing at a reduced scale when a picture would cost more.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.

## 0.2.2

### Patch Changes

- 3d4b60c: Bar and column data labels sit where PowerPoint and Excel put them: past a negative bar's end for outside end, inside the bar for inside end and inside base, centred on horizontal bars, and centred by default on stacked charts.
- baf21df: Pie and doughnut data labels sit where PowerPoint and Excel put them: centred on their slice, just inside the rim for best fit and inside end, just outside for outside end, and in the middle of a doughnut's ring.
- acbd0df: Chart axes honour their tick label position: none hides the labels and gives the plot their room, high moves them to the far side of the plot, and a deleted category axis draws no labels.
- b1fb96b: A zero-valued bar or column's data label sits on the side its value axis gives it, including on a reversed axis, as for other bars.

## 0.2.1

### Patch Changes

- c688743: Page and slide rendering skips GIF frames larger than the remaining image budget instead of allocating past it.

## 0.2.0

### Minor Changes

- ad64aa4: **Breaking:** collaboration updates now carry deck schema 2.2, and a 0.1.x update is migrated to 2.2 when it is opened. 0.1.x clients cannot open a document this version saved or migrated, so mixed-version collaboration across this upgrade is not supported: upgrade every client that shares a stored update.
- 7665432: Add version-checked, all-or-nothing PPTX edit batches. `PresentationHandle.version()`, `readContent()` and `findText()` return slides and story text with the session version they were read at; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit text insertion, replacement, deletion and formatting, paragraph alignment, speaker notes, and shape rectangle, fill and outline changes as one transaction and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `ambiguous-target`, `content-mismatch`, `overlapping-steps`, `unsupported`, `invalid-step`, `limit-exceeded`) with the deck untouched. `history: "none"` keeps a batch out of undo history, and `source` records provenance only. `PptxEditorApi` gains the same operations, flushing pending input first, refreshing the editor once after an applied batch, and refusing with `read-only` while the editor is read-only. The Rust `DeckSession` and `Presentation` and the Python `Presentation` expose the same API, and proposal previews and acceptance now share the batch staging. Ids and versions are session-scoped. The Rust `EditStep` and `EditFailureCode` enums are non-exhaustive.
- 73d405c: Export PPTX as read-only structured content and Markdown. `PresentationHandle.exportStructured()` and `exportMarkdown()` read the committed deck with the version they were read at and change nothing; `exportPptxStructured(bytes)`, `exportPptxMarkdown(bytes)` and `renderPptxMarkdown(content)` do the same headless as snapshots. Schema version 1 JSON lists slides in deck order with their original index, the current shape tree depth first (a documented reading order, not one inferred from geometry), text stories whose paragraphs carry level, effective alignment, authored `bulletJson`, the list marker resolved through the layout, master and text-style cascade the renderer uses, and runs with formatting marks, links, soft line breaks, cached field results and zero-width placeholders for inline content such as equations; tables keep their grid, spans and merge continuations with each cell's current text; pictures, video, audio, charts, SmartArt, embedded objects and shape-tree elements the deck model does not hold become placeholders with alternative text, the relationships they reference, and the parts and external targets those resolve to. Every record has a deterministic id and an anchor (`slide`, `shape`, `range`, `notes`, `comment`, or `sourcePart`), a `range` anchor being the batch text target in `readContent()` offsets so a host can pass it straight into `applyEdits()`, and records read from the file carry their source part, SHA-256, element path, `sldId` and `cNvPr` id. Hidden slides and shapes (unrepresented elements included), plain-text speaker notes and comments are opt-in, notes-page text outside the notes is diagnosed even when the notes are empty, each slide exports its own shapes (an empty placeholder as empty, layout and master shapes as an `inherited-content-omitted` diagnostic), and every omission is a diagnostic. Slides an older collaboration update does not record the visibility of are exported with `hidden: null` and a `visibility-unknown` diagnostic. `maxBlocks` and `maxBytes` are checked before each slide, shape, story, table row and comment is read, stop the export at a whole record, keep truncated tables renderable, and set `truncated`; unusable limits are refused as `invalid-options` or `limit-exceeded` with `target: null`. Markdown renders slide headings, title placeholders as headings, literal list markers, pipe or entity-escaped HTML tables, object placeholders, notes and comments, with a `<!-- pptx-export:N -->` marker per block mapped to its anchor; text, alt text and metadata are escaped and kept on one line where a line break would open a block; links are kept only when the scheme of the whole target, with character references and percent escapes decoded and whitespace and controls removed, is http, https, mailto, tel, ftp or absent; and `renderPptxMarkdown` refuses content that breaks its contract (anchor kinds and owners, UTF-16 ranges, paragraphs that tile their story unless the export was truncated, unique ids, cells in column order, merge origins, nesting, one formatting mark of each kind per run) as `invalid-content`, bounds the records and metadata it validates, and stops building a block once it cannot fit `maxBytes`. The Rust `DeckSession` and `Presentation`, `betteroffice_pptx::export_pptx_structured`, and the Python `Presentation.export_structured()` and `export_pptx_structured()` expose the same export. The parser now records hidden slides (`p:sld/@show`), and the paragraph cascade and list numbering the renderer uses live in `pptx_edit::paragraph`.
- 8a5e6b8: Render PPTX pictures stored as SVG in both backends. The browser packages decode them with the browser's own SVG support, and the Rust and Python `render_png` paths rasterize them natively: shapes, paths, fills, strokes, gradients, clip paths, `<use>` and class-based stylesheets draw, under a sandbox that budgets the cost of expanding and painting a document before any of it runs. A tiled SVG repeats at its intrinsic size.
- 67e0ae4: Release the accumulated DOCX, PPTX, and XLSX engine improvements in the Python bindings as minor updates.

### Patch Changes

- 6c30f4a: Draw charts closer to Office: an overlaid legend sits on the plot and a side legend is laid out from its font, number formats apply their sections, stacked category labels break onto lines, series fills keep their opacity, a value-axis title stands on its side and its ticks start at the minimum, line points sit in the middle of their categories, unstyled markers take Office's size and symbol, a gridline whose `spPr` draws no line is hidden, line and scatter labels go where `dLblPos` says, chart text is centred where the plot geometry centres it, and a lone bar series varies its colours unless `varyColors` is `0`.
- 9639a6b: Charts whose cached data names a very large point index no longer allocate a slot for every index up to it, which let a small chart use hundreds of megabytes and run WebAssembly out of memory. A cache now spans no more than its `c:ptCount`, points past it are ignored, and empty slots between points count against the chart's point limit; missing points still draw as gaps.
- 6963a67: Honour `a:normAutofit` as PowerPoint renders it: the stored `fontScale` (0.1–1.0) scales sizes, rounded to whole points below 1.0, and `lnSpcReduction` (0–0.9) is subtracted from percentage line spacing, including the implicit single-spaced default, so shrink-to-fit bodies keep PowerPoint's font size and line pitch.
- 3fb2bf7: Number `a:buAutoNum` paragraphs as one list when they repeat the same `startAt`: PowerPoint writes a list's start on every one of its paragraphs, so a four-item list marked `startAt="4"` now draws 4, 5, 6, 7 and one marked `startAt="1"` draws a), b), c). A paragraph that declares a different start still opens a new list.
- 5114756: Drag and resize placeholders that take their geometry from the layout or master, from the frame they are drawn in, and draw them with the rotation and flips they inherit. The snapshot carries that geometry as `inherited`; the first `moveShape`, `resizeShape` or `setShapeRect` makes the whole transform the placeholder's own, so it keeps its size and orientation live and after a save. The Rust crates add `Placeholder::matches`, the placeholder matching that rendering and editing share, and the facade re-exports `InheritedGeometry`.
- 6963a67: Open `spcBef` and `spcAft` percentages over a single line rather than the bare text size, the base PowerPoint measures them against, so the stock Office master's 20% gap sits where PowerPoint puts it between bulleted paragraphs.
- 58f9bfb: Render arc, cube, leftBrace, rightBrace, wedgeRectCallout, ribbon2, swooshArrow, and circularArrow with their PowerPoint geometry. Preserve separate fills, shaded faces, and open outlines; complete cloud callout details and folded-corner shading, use circular rounded-rectangle corners, and honor stroke joins in browser and native rendering.

  Expose `geometryFallback` diagnostics on shapes, picture fills and masks.

- 7faab61: Free a proposal's cached preview once it is rejected or accepted, so a long review session no longer grows memory with every proposal, and previewing a rejected or accepted proposal fails with "no proposal" again instead of returning its stale preview.
- 7f158c7: Support `a:rPr/@cap`, so a run that asks for all caps or small caps is drawn that way. `all` uppercases the run for drawing and `small` also draws the lowercase stretches at Word's 0.8× small-cap size; `none` turns off an inherited setting. The value cascades from a slide master's and layout's `a:defRPr` the way the other run properties do, and the uppercasing itself is now shared with DOCX rather than reimplemented. Casing is a display property: the stored run text keeps the author's casing, so the editor's story, the caret offsets it reports and the saved parts are all unchanged. Measured against the PPTArena corpus tail, where `cap="all"` reaches titles in `pptarena-051`, `pptarena-052`, `pptarena-054` and body runs in `pptarena-034`.
- 6963a67: Measure a single-spaced PowerPoint line as 1.2 em of the line's largest font, the pitch PowerPoint 16.113 uses for every face, so percentage line spacing no longer inherits the substituted face's own ascent, descent and line gap and multi-line bodies stop drifting away from PowerPoint down the shape. Super- and subscript ink still pushes the line box out past that pitch.
- 27bf1fc: Resolve `tx1`/`bg1`/`tx2`/`bg2` scheme colours through the slide's colour map: the master's `p:clrMap` and any `p:clrMapOvr/a:overrideClrMapping` on its layout or the slide itself now decide which `a:clrScheme` slot each name reaches, so dark-master decks paint their backgrounds, shape fills and text the way PowerPoint does. One shared resolver feeds the render, snapshot and save projections, so they cannot disagree about a slot.
- d76b4db: Resolve pictures stored only as SVG: a blip with no `r:embed` of its own takes its media from the Office SVG extension (`asvg:svgBlip`), for pictures and shape picture fills alike. A blip that carries both keeps its raster image.
- c5f1467: Draw the shape a Wingdings, Wingdings 2, Wingdings 3 or Webdings `a:buChar` addresses. Those faces reach their glyphs by font position, through a private-use cmap at `U+F0xx` or the raw byte, so the character a deck stores for one of them names a slot rather than the character to draw. Slots for circles, squares, hollow boxes, diamonds, and the solid triangles and arrowheads now resolve to the nearest Unicode character the bundled faces cover. The shapes come from the faces' own glyph names and the sizes from matching each glyph's ink width against the candidates', confirmed against PowerPoint's own render of the corpus decks. An `a:buChar` under a text face, or one that is already a real Unicode character, is drawn exactly as authored.
- 6c30f4a: Render slide text closer to PowerPoint: autofit keeps point spacing and rounds sizes to whole points below a scale of 1.0, automatic numbering skips blank paragraphs, text is centred within its line spacing, named families use their own text metrics and heavy weights, text outside placeholders takes the presentation's `defaultTextStyle`, and right-to-left paragraphs are laid out from the right.

## 0.1.0

### Minor Changes

- d6ba9da: Add session-local PPTX agent proposals with atomic acceptance, stale-target checks, rendered previews, and one-step Undo. Expose the workflow in Rust, TypeScript, and Python. Show inline text diffs and previous/proposed shape bounds on the React slide canvas, with proposal selection, accept/reject controls, and a review panel for before/after previews.
- 387f239: Add PPTX-to-PNG export for Rust, Python, and browsers, plus an Export PNG button
  in the React editor.

  Rust: enable the `raster` feature; exhaustive `Error` matches must handle the new
  `Raster` variant.

### Patch Changes

- 4bcc61f: Release the GIL during python-pptx open, render, save, font registration and update application, without copying the input bytes to do it.

## 0.0.2

### Patch Changes

- 34541ae: PPTX decks now save with edits included, across every surface. The engine diffs the live CRDT state against a freshly seeded copy of the source package and writes back only what changed: untouched slides keep their exact source part bytes, edited slides are patched at the XML level so unmodeled markup — transitions, timing, unknown attributes — survives, and inserted or deleted slides rewrite `presentation.xml`, its relationships, and `[Content_Types].xml`. `Presentation::save()` in `betteroffice-pptx` no longer discards edits, `PresentationHandle.save()` returns the bytes on the npm core, `PptxEditor` gains a save toolbar button, Ctrl/Cmd+S, `onSave` and `fileName` props, and `save` on its `onReady` api, and the Python binding's `save`/`save_path` serialize edited decks instead of raising — `UnsupportedWriteError` is gone.

  Inside an edited paragraph, untouched runs keep their exact source markup; an edit contained in a single source run is rebuilt onto that run's properties, so hyperlinks, strikethrough, and spacing survive it. An edit spanning several source runs rewrites the span from the modeled styling — hyperlink and field bindings inside that span do not survive, which is the known write-back limitation.

- 12d83a9: `betteroffice-pptx` publishes to PyPI. The distribution joins the release train's publish matrix, and a `workflow_dispatch` workflow can publish one binding on its own — to create a PyPI project from a pending Trusted Publisher, or to fill in a wheel a release run dropped. Publishing is Trusted Publishing only; the workflow refuses to run while a repository-scoped `PYPI_API_TOKEN` exists.
- 98b9225: Both distributions point their PyPI `Documentation` link at
  https://docs.betteroffice.dev/docs/python, a page that names the package, gives
  the install line and a first example. The link used to land on the documentation
  root, which never mentioned Python at all.
- a52867e: `betteroffice-pptx` is a new PyPI package that puts the PPTX engine behind a typed Python API, next to `betteroffice-xlsx`. `Presentation.open` parses a deck into the same resident CRDT model the browser editor uses, and `snapshot`, `slide`, `story` and `media` read it back as plain Python objects — shapes with resolved fill and outline colours, geometry in EMU, text grouped into stories, paragraphs and runs, and embedded images as bytes you can write straight to disk. `insert_slide`, `move_slide`, `delete_slide`, `add_text_box`, `add_shape`, `move_shape`, `resize_shape`, `set_shape_fill`, `set_shape_stroke`, `set_shape_adjust`, `remove_shape`, `insert_text`, `delete_text`, `format_text` and `insert_paragraph_break` each return a receipt naming what changed, including the rect before and after a transform and the adjustment values after the engine clamped them. `register_font` and `render_slide` produce the renderer's display list as JSON, so a server can lay a slide out with the same contract the canvas paints. `open_collaborative`, `state_vector`, `state_as_update`, `diff` and `apply_update` are the same Yrs primitives the xlsx binding exposes, under the same names, so a project using both packages sees one contract.

  `save` and `save_path` serialize the deck with every accepted edit applied: untouched slides keep their exact source part bytes, edited slides are patched at the XML level, and the read-only `is_edited` reports whether the engine has accepted an edit since the deck was opened — only an edit the engine accepted sets it; an edit that raised leaves the flag untouched. An unsupported preset geometry, an unknown adjustment guide, an out-of-range client ID or an unknown parse limit raises `ValueError` rather than being ignored, `delete_text` raises `RangeError` on a range that crosses a paragraph boundary rather than swallowing the break — `format_text` styles across paragraphs instead, as one undoable edit — and an oversized collaboration payload is refused before it is copied. Rendering refuses when no font has been registered, because nothing is embedded in this wheel.

  Only a deck from `open_collaborative` is a replica. A deck from `open` or `open_path` has no client ID of its own, so two of them would author under the same identity and never converge; `state_vector`, `state_as_update`, `diff` and `apply_update` therefore raise `NotCollaborativeError` on one, and `is_collaborative` reports which kind a caller holds. `betteroffice-xlsx` refuses the same four calls, but it refuses them in the engine, on `WorkbookMode::Standalone`; this guard lives in the Python binding alone, so the Rust `betteroffice-pptx` facade still hands those primitives to a standalone deck. Pushing the check down into the engine is follow-up work.

  A `Presentation` is pinned to the thread that opened it _and must be released there too_: the engine's undo manager is not `Send`, so unlike `betteroffice-xlsx` this binding is `unsendable`. Touching a deck from another thread raises `pyo3_runtime.PanicException`, which is a `BaseException` rather than an `Exception` and so escapes `except Exception`. Dropping one on another thread raises nothing at all — pyo3 skips the Rust destructor, writes an unraisable `RuntimeError`, and strands roughly 1.5 MB per deck. That applies to the cyclic garbage collector as well, which frees a cycle wherever it happens to run, so giving each worker its own deck is not on its own enough; the deck has to become garbage on its owning thread. Engine calls hold the GIL for their duration, though the file I/O releases it: `open_path`'s read, and the writes in `save_path`, `Media.write` and `DisplayList.write`.

- bdedb87: Both Python READMEs now describe what the bindings actually do. The
  `betteroffice-xlsx` page said `save` regenerated the package and dropped parts
  the model does not cover; saving has preserved charts, drawings, pivot tables,
  comments, macros and custom XML since part preservation landed, so the Status
  section now states the preservation and the limits that remain — an edited sheet
  is still reserialized from the model, and this binding exposes no structural
  edits at all. The `betteroffice-pptx` page said unregistered families fell back
  to a metrics-only path; `render_slide` raises `RenderError: no font has been
registered for slide text` instead, so the layout section leads with that error
  and then shows registering a face, and says what a family you did not register
  resolves to once one exists.

  Both READMEs name the import next to the install line, because `pip install
betteroffice-xlsx` gives `import betteroffice_xlsx`, and both name the incumbent
  they are compared against in the opening paragraph rather than a hundred lines
  down. The xlsx API table stops presenting the static `Workbook.open_collaborative`
  as an instance method, and gains `value`, `formula`, `proposals`,
  `merged_ranges`, `last_calculation`, `sheet_index`, `can_undo`/`can_redo`, and
  the `now_serial` keyword that supplies the clock `TODAY()` and `NOW()` read.
  `StaleProposalError` now documents its way out, `accept_proposal(id,
force=True)`. The proposals example prints the value it actually produces, and
  the pptx snippets no longer assume the first slide has a shape or that the shape
  bears text.

  Both distributions declare `Operating System :: OS Independent` and per-minor
  `Programming Language :: Python` classifiers for 3.9 through 3.13, so PyPI's
  version filter finds them, swap the `openpyxl-alternative` and
  `python-pptx-alternative` keywords nobody searches for the bare project names,
  and add a `Changelog` project URL.
