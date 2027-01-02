# @betteroffice/pptx-native

## 0.9.0

### Minor Changes

- 1481092: **New:** `groupShapes` and `ungroupShapes` (Python `group_shapes` and `ungroup_shapes`) group shapes on a PowerPoint slide and take a group apart again, without moving anything. Edit batches and proposals accept both, in decks that are not shared.
- 431c8be: **New:** `setSlideHidden` and Python `set_slide_hidden` leave a slide out of the slide show or put it back in, outside shared sessions. Batches and proposals accept it; an agent's review says `hidden` or `shown`. The slide show passes over hidden slides.
- 7e97b08: **New:** `addTable` and Python `add_table` insert a table on a PowerPoint slide from a `TableDraft` with rows, columns, position, size and optional cell texts, in the deck's default table style. Edit batches and proposals accept it too. It works outside shared sessions.
- 65f7a29: Adds built-in PDF export with `exportPdf` on native presentation handles. It returns PDF bytes and warnings, skips hidden slides by default and includes them when you set `includeHidden`.
- 1f49caa: **New:** `setParagraphBullet` and Python `set_paragraph_bullet` number or bullet paragraphs in a presentation, or remove their marker. A list can start at any number.
- 10172f9: **New:** `setSlideSize` and Python `set_slide_size` change the width and height of every slide, such as 4:3 or A4. Edit batches accept it too, with the new target `deck`. Shapes keep their position and size. It works outside shared sessions.
- ad9feda: **New:** `setSlideTransition` and Python `set_slide_transition` set or remove the cut, fade, push, wipe or split transition of one or more slides, with its duration and advance timing. Edit batches and proposals accept it too. It works outside shared sessions.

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
- 10c7360: Typing in a long presentation is faster while an app listens with `onChange`: the worker sends only the slides that changed.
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
- 788d2d4: A PowerPoint presentation is recovered in seconds after the editor stopped, also after long typing: its changes are applied in one step.
- f85cb8f: The PowerPoint editor saves a long presentation faster from the second time on.
- c0cd118: Selecting, moving and resizing a shape or picture is faster in long presentations.
- 41d1f4d: A shared presentation in which an undo in an earlier version left a shape without position or size opens again, with the shape where it was. Everybody in it needs this version.
- acad3cc: A link to a slide goes to that slide again, not to a copy of it that stands before it.
- cbbf805: Slides with soft shadows are turned into PNG and PDF faster.
- 18313ed: PowerPoint tables show the background of their table style behind the cells. **Breaking:** in Rust, `TableStyle` gains the field `table_bg`; struct literals set it.
- 1117e5c: After an edit the engine reads a slide once, and a slide without changes is handed over again without being read.
- ee85d75: An edit placed between the two halves of an emoji takes the whole emoji, as in the Word editor.
- Updated dependencies [d4cd98a]
- Updated dependencies [4ccbf86]
  - @betteroffice/fonts@0.7.0
  - @betteroffice/fonts-cjk@0.7.0
  - @betteroffice/fonts-intl@0.7.0
  - @betteroffice/fonts-latin@0.7.0

## 0.8.1

### Patch Changes

- 5b95838: A placeholder with its own shape style is drawn with that style's fill, outline and effects, even where the slide master sets none. White titles on a colored box no longer disappear.
- 7ace6c3: Editing a title that is too long for its box shrinks it to 90 % at most, as PowerPoint does. Before, it could shrink to 25 % with tighter lines.
- 7b430cd: Undoing a move or resize that somebody else made to the same shape at the same moment no longer stops the editor or cuts everybody in the shared presentation off from each other.
- Updated dependencies [90d5fe4]
  - @betteroffice/fonts@0.6.2
  - @betteroffice/fonts-cjk@0.6.2
  - @betteroffice/fonts-intl@0.6.2
  - @betteroffice/fonts-latin@0.6.2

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

- 2ab98a4: Font preflight reuses the folded family-and-style key from the previous run instead of allocating a new String for every run.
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
- e5eae0f: Typing in a presentation stays fast after you insert a picture.
- Updated dependencies [05000e6]
  - @betteroffice/fonts@0.6.1
  - @betteroffice/fonts-cjk@0.6.1
  - @betteroffice/fonts-intl@0.6.1
  - @betteroffice/fonts-latin@0.6.1

## 0.7.1

### Patch Changes

- ce0323e: PPTX diagrams that contain themselves no longer crash: the repeated diagram, or one nested more than 128 deep, draws as a placeholder.

## 0.7.0

### Minor Changes

- ca8b6c1: Adds opt-in `addLine` (and `addLine` proposal edits) for native connector lines, extends `ShapeStroke` with optional `dash`, `headEnd`, and `tailEnd` properties, and renders OOXML preset dash styles and line ends in canvas and PNG output. Existing strokes keep their defaults.
- 6a3e2d8: Adds opt-in `instantiatePlaceholders` to `insertSlide`, exposes `layouts` as `PresentationSlideLayoutSummary` in the worker command open result, and adds `placeholderType` to `TextBoxPrimitive`. In `PptxEditor`, inserting a slide now instantiates layout placeholders by default; untouched ones follow their layout and show its prompt or a localized guide.
- fd324a2: Adds optional `autofit` (`'normal'` | `'none'`) and `textInsets` (EMU margins) to PPTX `ShapeDraft` and `ShapeSnapshot`. Opt-in; defaults are unchanged.

### Patch Changes

- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- 926fbd3: `fontPreflight` and `preloadPreflightWasm` are no longer marked experimental.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- 8475b31: The Linux GNU binaries load again on glibc 2.17 and newer on both supported architectures.
- 3d6b981: The native package now accepts WOFF2 faces in `registerFont`, `registerFallbackFont`, the `fonts` and `fallbackFonts` open options, and PNG export fonts. The Python package accepts WOFF2 faces in `register_font` and `register_fallback_font`.
- 20d5f79: A font picked for Chinese, Japanese or Korean text in a presentation now writes the DrawingML East Asian typeface (`a:ea`) on save, so PowerPoint keeps the chosen font on reopen. Latin-only edits and non-font changes preserve the authored East Asian typeface.
- c91e3b4: PPTX text preserves transparency from DrawingML fallback colors and `#RRGGBBAA` colors. Lines that fit apart from sub-pixel rounding stay on one line, and fonts up to 64 MB can be registered.
- a42798b: Documents saved on Windows are now byte-identical to the same documents saved on Linux and macOS. Saved content does not change.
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
  - @betteroffice/fonts-cjk@0.6.0
  - @betteroffice/fonts-intl@0.6.0
  - @betteroffice/fonts-latin@0.6.0

## 0.6.1

### Patch Changes

- 365ae9d: The Linux native packages load again on Ubuntu 24.04, Debian 12 and other distributions with glibc 2.35 or newer.

## 0.6.0

### Minor Changes

- b2ea7f5: The docx and pptx native bindings use mimalloc as their memory allocator, through the default-on `mimalloc` cargo feature. DOCX save, edit and layout get faster and PPTX open and export faster, with a higher peak memory on some documents.
- cf72bb4: The native packages now export the full `@betteroffice/docx`, `@betteroffice/xlsx` and `@betteroffice/pptx` APIs as ES modules, and `require()` of them needs Node 20.19 or 22.12: `engines` now says so. `@betteroffice/agents`, which depends on them, requires Node 22.12.
- 9f46a22: Text in a PowerPoint text box now reflows while you drag a resize handle, and releasing it commits one undoable resize. `PptxRenderer` gains `previewShapeRectJson`.
- a45ba76: `renderPng({ slide }, options?)` on the presentation handle renders through the native rasterizer, with the same targets, options and errors as the browser.
- db4ab57: Now exposes exactly the `@betteroffice/pptx` API (same entry points, exports and types) on the native engine for Node.js, Bun and Deno; pick the engine by import. The `browser` condition throws. The `openPresentation(Buffer)`/`Presentation` facade is removed.
- f1e7906: Adds experimental `fontPreflight` and `preloadPreflightWasm` for the active slide and the opening sheet, without opening the editing engine. DOCX `fontPreflight` answers now follow the engine for notes, the main part, numbering, theme script fonts, style defaults and table columns.

### Patch Changes

- fa2717d: Every engine now reads decimal numbers back exactly. Drawing groups whose scaled child coordinates have long decimals stay intact on save.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- ad45f86: Adds opt-in `decodeFontFace` for packed fonts. Format package roots return a promise of `font` and optional `payload` ArrayBuffers; native bindings return byte arrays synchronously. Invalid options and decode errors reject or throw without retrying another decoder.
- b8395eb: `fontPackDiagnostics()` names installed font add-ons that cannot be used (another release, missing files, unreadable manifest). Native packages also warn once per pack with code `BETTEROFFICE_FONT_PACK`. Exports keep substituting those faces.
- 13a0dc0: EMF and WMF pictures that draw the same bitmap several times, or whose EMF+ drawing falls back to the GDI one, no longer exceed the bitmap budget: equal bitmaps are decoded and counted once, and a set-aside pass's bitmaps are released first.
- 92ca93c: EMF and WMF pictures that draw the same bitmap several times now rasterize within the image budget in native PNG exports: a repeated bitmap's decoded pixels are counted once, as the renderer decodes and frees each draw on its own.
- eb5c453: DOCX and PPTX native sessions can release their observers and memory after an engine failure. The DOCX worker reports failures promptly and passes along queued collaboration updates.
- 79ae853: Native rendering now draws JPEG and PNG pictures past the pixel cap at a reduced size, matching the canvas downscale, instead of leaving them out. Pictures whose reduced decode would still exceed the memory budget are refused as before.
- 1af9969: Adds prebuilt binaries for musl Linux on x64 and arm64, such as Alpine, and for Windows on arm64.
- ec04baa: The native packages require Node.js 20.16+ or 22.3+, which they need to read installed font packs from disk.
- 7f439b2: The native packages and each of their platform packages now ship the project's `LICENSE` file in the tarball, as the WebAssembly packages do. They declared Apache-2.0 without carrying the text.
- 681b02e: A Rust panic in a native engine now fails its session as a trap, as on WebAssembly, instead of aborting the process. The engine object that panicked refuses every later call except free.
- 4687b6f: `require()` of the native packages from CommonJS resolves, as it does for the WebAssembly packages: every export gains a `default` condition beside `import`. Before, it failed with `ERR_PACKAGE_PATH_NOT_EXPORTED`. Loading an ES module by `require()` needs Node 20.19+ or 22.12+.
- a121ec6: Native engine classes now have `[Symbol.dispose]`, the same function as `free()`, as on the wasm packages, so `using` declarations release them at scope exit.
- 9e9309a: Each worker loads as one file.
- 6378188: Worker sessions now run on Node.js >= 20.16 / 22.3 through `worker_threads`, keeping the process alive until disposed. DOCX worker editing needs `OffscreenCanvas` and fails with a clear error without it (Node.js, Bun, Deno); open, read and save still work.
- d56440d: In Safari and WebKit, apps that bundle the editors with ES module workers (Vite `worker.format: 'es'`) could run a worker twice and fail on its first command. Each worker entry now loads its code once.
- 3418edd: `renderPng` in the browser lays slides out with the bundled faces the native engine uses, so line breaks and row heights match native. On both engines, a needed face that cannot load now rejects with `PngExportError` (`font-unavailable`) naming the face.
- 2dacc3c: A caret anchor whose slide or shape was deleted now resolves to null, or to its offset again once the deletion is undone. Typing, deleting or formatting in such a story is refused with an error instead of being silently dropped from the saved file.
- cade718: Kanji in Japanese decks now load and paint with Noto Sans JP instead of also fetching Noto Sans SC: Han text takes its CJK face from the run, paragraph mark or style language (Korean, Traditional and Simplified Chinese likewise).
- 0530412: The same font bytes registered under several family names are now held once and no longer count against the 256-face limit. Opening a deck with more than 256 distinct faces now fails with `PptxResourceLimitError` instead of a closed worker connection.
- e664196: The PowerPoint engine is about 3 KB smaller compressed: the slide layout cache compares slide floats with a direct walk instead of a generic serializer. Layout and cache behaviour are unchanged.
- 7daa244: Adds an optional `data` to chart display-list primitives with categories and each series' values as its data labels format them. Screen reader slide mirrors read a chart as a figure holding its values as a table; charts without data keep their summary. Supply `Primitive::Chart`'s `data`.
- 3072028: Screen reader slide mirrors describe a chart with no cached values as having no data.
- d675bea: Adds paragraph `links` to slide display lists. Screen reader slide mirrors expose safe external links and slide navigation as keyboard accessible links by default. Rust `TextParagraph` literals must set `links`.
- f73c684: Adds an optional `grid` to table display-list primitives with rows, columns, spans and header cells. Screen reader slide mirrors read tables as rows of header and data cells; older engines keep the flat reading. Rust callers constructing `Primitive::Table` must supply `grid`.
- 8d0046d: Slides with a CMYK TIFF picture that has an alpha channel now export on the native engine instead of failing with `picture-unavailable`, using the same decoder the canvas engine uses.
- 7f42859: `renderPng` works with no fonts passed: it uses the deck's embedded faces and the installed font packs, and honours `options.fonts`. `layoutSlide` results are unchanged by an export.
- ec04baa: `@betteroffice/pptx-native` now installs `@betteroffice/fonts-latin`, `@betteroffice/fonts-intl` and `@betteroffice/fonts-cjk` and reads their faces from disk on demand, so Latin, international and CJK text renders with real faces without any fetch. On by default.
- 7f6277c: Native pptx slide PNGs reject with `picture-unavailable` when a picture cannot be drawn, as native docx pages do, instead of leaving it out. A picture frame with no image still renders.
- 1676610: Pictures whose fill sits inside alternate content, as Mac PowerPoint saves a PDF picture with a PNG fallback, now draw the branch the renderer supports instead of being left out.
- 8b61ea4: The PowerPoint engine can list the font faces a slide or deck asks for before layout, so hosts can load exactly those fonts before the first paint. Rendering is unchanged.
- 1398cff: Default fonts now load CJK script coverage for unmapped families and mixed text when the CJK packs are available; other scripts keep the browser font. `requestedFontFacesJson` adds optional `scripts` per face, and presentations with only coverage fonts render successfully.
- b523c8f: Text typed with a run's own formatting stays in that run when the run says `strike="noStrike"`, instead of starting a new run without it. Typing after turning strikethrough off still comes out unstruck.
- dc78510: A family with no bundled face now takes PowerPoint's substitute by name, as the agents package already does, in default font sessions. It no longer depends on which face registered first, which could also change saved autofit.
- 4f03ee2: Text drawn with a substitute face stretches each piece up to 1.45 times (was 1.33), closing more gaps in wide letters such as Century Gothic and Arial Rounded headings. Word fitting of other text is unchanged.
- 4310ba5: Text drawn with substitute faces (Aptos, Verdana, Century Gothic) no longer gaps inside words. Canvas and native stretch each laid-out piece to its span. Display-list runs shaped without kerning carry `kerning: false`, and both engines draw them unkerned. Set `kerning` in `PositionedTextRun` literals.
- 47edf38: Slide text stored with CR LF or a lone CR reads as one line break, as in PowerPoint, so an edited paragraph no longer saves a stray carriage return and the text can be written back unchanged.
- 76bb148: Native slide and page PNGs draw a PNG picture that ends without its closing chunk, as browsers do, instead of skipping it.
- 7cf70f8: Worker entries no longer import the module that constructs their own worker, so Next.js (Turbopack) production builds of apps that use `./worker` finish instead of hanging.
- 55c25ba: Worker files and main-thread entries import no private `#` specifiers, so worker sessions open from a CDN or with an import map, without a bundler. On Node.js, a worker thread that fails to start now fails the session instead of throwing synchronously.
- f13ed22: SVG and metafile pictures in native slide PNGs render within a bounded cost per picture and per slide, drawing at a reduced scale when a picture would cost more.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- 1175683: TIFF pictures whose decoded size their dimensions don't bound, such as JPEG-compressed ones, are no longer decoded, keeping memory use predictable. Adds `tiff_bounded_pixels`. DOCX opens charge a per-document TIFF pixel budget. VSDX rendering skips TIFF pictures.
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
- Updated dependencies [d60b8e4]
- Updated dependencies [53502c6]
- Updated dependencies [58a8ca6]
- Updated dependencies [ec04baa]
- Updated dependencies [d60b8e4]
- Updated dependencies [21a60e5]
- Updated dependencies [6aefa34]
- Updated dependencies [19c20c3]
- Updated dependencies [df33f6a]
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
  - @betteroffice/fonts-cjk@0.5.0
  - @betteroffice/fonts-intl@0.5.0
  - @betteroffice/fonts-latin@0.5.0

## 0.5.1

## 0.5.0

### Patch Changes

- c688743: Adds prebuilt Rust engines for Node.js, Bun and Deno that open, edit, render PNGs and save documents. Image decoding stays within the render budget.
