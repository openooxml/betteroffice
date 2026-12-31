# @betteroffice/python-docx

## 0.5.1

### Patch Changes

- d2a0bfd: Text formatted as capitals in DOCX documents is drawn in the same font as the rest of the page. On computers without the document's font, such as Calibri, its letters no longer run into each other. Text set to no outline no longer gets one.
- 67bc0a0: A field whose code runs over several paragraphs, such as an IF field, keeps that code when another edit makes the save write the whole document text again.
- 451a8d0: Typing in a paragraph, above all one with tracked changes, no longer drops settings the editor does not know, such as hanging punctuation, East Asian line breaking and the height of letters in a line. The second half after Enter still goes without them.
- 2e3a28b: Deleting the end of a line ahead of a suggested or struck page or column break leaves the line as it is, as ahead of any other break. It no longer stops the editor.
- c7d8208: Text typed at the start of a paragraph behind a table, a page or column break or a content control takes the formatting of that paragraph.
- 0bb29d8: In shared documents, accepting or rejecting a suggestion while somebody still writes in it no longer turns the rest of the document into part of that suggestion. What was written meanwhile, and the piece behind it, can stay suggested until somebody decides it.
- 67bc0a0: Text typed behind a table or content control that ends the document is saved there, no longer inside its last cell or inside the control.
- c4e48f7: A suggested deletion of table rows keeps the mark of a person who suggested deleting one of them earlier. Before, the later suggestion replaced it.

## 0.5.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- 87bfdb9: DOCX list markers now render the Chinese counting, legal and ideograph number formats as Word does.
- 2466ae0: When a Transitional DOCX `w:styles` part omits `w:pPrDefault`, paragraphs can now inherit Word's defaults of 8 pt after each paragraph and approximately 1.16 line spacing. An empty `w:pPrDefault` still leaves spacing unchanged.
- 9c88e71: Contents page numbers can be updated through `DocxEditorRef.refreshPageNumbers()` and the right-click menu, as one undoable edit. A linked contents line holds its number as one unit. Edited contents lines keep their page references when saved, and comments ending behind a one-line contents save correctly.
- 2a35bca: Add `blockMarkers`, on by default, to Word Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_docx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `MarkdownOptions` or `PageMarkdownOptions` must add `block_markers`.
- a262733: Exports of a DOCX hold equations as LaTeX by default: the structured JSON as items of the new kind `equation` with `latex`, `text` and `display`, the Markdown between dollar signs. They were `unsupported` items with their letters run together.
- 87f0d7c: `Document.read_pages` in Python and `Document::read_pages` in Rust read the text, tables, pictures and chart values that stand on each page of a DOCX, without drawing it. Text inserted with tracked changes now shows inside a text box.
- 91c173f: A `setCheckbox` edit step ticks or clears a checkbox content control, and the content-control inventory reports a checkbox's value as `{ kind: "checkbox", checked }` instead of its glyph as text.
- af001f3: DOCX exports read text set in Symbol, Wingdings and Webdings fonts as the characters a reader sees. Markdown writes those characters. The structured export adds them as `displayText` where they differ from the stored text.
- 3642030: Italic text in DOCX files now appears slanted even when the fallback font has only an upright style. Character spacing stays the same.
- af001f3: Direct DOCX Markdown export now includes text from text boxes and shapes as block quotes by default. Empty headings now produce only their marker comment.

### Patch Changes

- 774d1af: The DOCX editor shows the caret on the empty line after a line break that ends a paragraph. A click there puts the caret on that line instead of at the start of the paragraph, and Arrow Down leaves the line.
- 05c8c57: DOCX tables now match Word's contextual spacing at cell edges across previews, editing and collaboration. Inserted and pasted tables follow the destination document's settings immediately.
- 97c7a3d: The end of a contents line is behind its whole page number again, not on the next line. Saving a long contents is faster. A heading edited after a page number update saves natively, and a new link address keeps the number a field.
- caa5c52: DOCX page margins, page size, columns and line-number distance written as a decimal number of twips are now read the way Word reads them instead of falling back to the default.
- 280a33c: Justified Chinese and Japanese body text now keeps the same character spacing when the document specifies a different font size for complex scripts.
- 69acf3f: Justified Chinese and Japanese body text without spaces can now reach the right margin with evenly spaced characters. Rust and Python exports keep the previous spacing after edits.
- f0db1eb: DOCX frame delta encoding assembles the header, records, string table and data section into one buffer instead of prepending and copying the data twice.
- 4b0397f: Primitive ids in the docx frame delta are hashed from borrowed pieces instead of formatting and cloning a fresh key string for every primitive.
- 31dd46e: Empty paragraphs with extra line spacing can now stay at the bottom of the page in single-column DOCX sections when the document has no footnotes or endnotes.
- 27a5024: After you type into an empty paragraph, its language, complex script formatting and hyperlinks now match what appears when you reopen the saved file.
- c301cf8: A DOCX line that carries an invisible note reference (for example one with number format none) now keeps the same height each time the document opens, when one of the fonts it can fall back to is available.
- 793c55e: A bar in a DOCX equation that states no position is now drawn below its term, as Word draws it. It was drawn above.
- 4f2b54b: DOCX files remain readable after edits that bring two closing brackets and a greater-than sign together in text.
- 21d8e81: Exports of long Word files stop loading the document at `maxBlocks`, so an export that ends there takes less time and memory. A file that failed only because of content after the limit now usually exports its start.
- 935f099: Saving the first footnote or endnote of a document also writes what Word needs to show it: the link to the notes, the separator lines and the note styles.
- 50924a8: Floating pictures anchored in a paragraph that spans columns now appear only once per page.
- e8e56db: Typed, pasted and replacement text in DOCX loses characters XML cannot hold, such as form feeds; they may stay if replaced text has some. A vertical tab still splits a paste or is refused. DOCX agent edits and CLI `replace` refuse U+FFFE and U+FFFF.
- af001f3: Markdown exported from DOCX now shows checkbox states and selected drop-down entries by default when form fields or checkbox controls have no text. Rendering an already exported structure still leaves them empty.
- 1466455: DOCX headers and footers now use their own line spacing without snapping to the section’s line grid.
- 2f0d7b3: DOCX headers and footers now retain standalone positional tabs that align text and page numbers when you edit and save them.
- f5cb90a: Fixed-layout tables without a column grid now take their column widths from their cells' widths when every row agrees exactly.
- af3bfce: Text in new table rows, columns and tables in an opened DOCX file now has the document's text size and paragraph spacing from the start, and it stays the same after saving and reopening.
- ae71966: Justified Chinese and Japanese body text keeps its even spacing on pages the editor reuses after large edits.
- f40f837: Justified Latin text in documents saved for Word 2010 or earlier compatibility no longer squeezes word spacing when a line contains a currency symbol such as €, so those lines break where Word breaks them.
- 6c3c9ec: Removing a paragraph break you suggested now preserves tracked insertions and deletions on the next paragraph break.
- 2a15f64: The docx line resolver no longer re-encodes a whole run to UTF-16 per clipped line when a line cuts through a surrogate pair; it decodes only the clipped window from the run's index.
- 3652e85: In DOCX sections with a line grid, line heights and page breaks for plain body text with “At least” or automatic line spacing now more closely match Word.
- b91fc31: In a Markdown export of a DOCX, `maxBytes` now counts the Markdown text returned instead of the larger structured JSON behind it, which only has to stay within 64 MiB.
- 601deed: Markdown exported from DOCX leaves out text hidden in Word and says so in a note. An open document prints it again once changed. The structured export still marks it as hidden, and rendering an exported structure still prints it.
- 2a35bca: Word Markdown exports show a list that starts below the first level, or skips a level, as a list instead of code. Lists in text boxes stay as they are.
- 03e51ab: Merging table cells adds no blank lines for empty ones, splitting restores the original column widths, and a row deleted after a merge stays deleted in the saved file. Borders can no longer be dragged from inside a merged cell.
- 31dd46e: DOCX files without a styles part now use Word's default spacing of 8 pt after each paragraph and 1.16 line spacing.
- f68e7f0: Word opens the saved DOCX file again after you edit a paragraph that text was moved out of with tracked changes. Editing such a paragraph also repairs it in a file that was already saved that way.
- f8030cb: Tracked changes with negative `w:id` values now keep their ids when a document is opened and saved, so each change can still be accepted or rejected on its own.
- 0766599: A long DOCX whose text changes its formatting often opens faster, also when it is exported straight from the file. The stored document stays byte for byte the same.
- edf9028: A click in the empty space where two separate tables, or two parts of one table, overlap now goes to the one on top.
- 1eab35f: DOCX paragraphs containing only a page break, with more content after them, no longer add a blank page when a single line fits but extra automatic line spacing or space before the break does not.
- 0766599: An editor given a parsed DOCX now lays out text boxes with the document's paragraph and character styles: font, size, color, alignment and spacing. Before, only formatting set directly on the text counted there. People connected while a document opens get these styles too.
- 2f0d7b3: Adding a picture to a document whose content types name the image extension in capitals no longer writes a second entry for the same extension.
- 225e00b: Saving no longer fails when a non-ASCII character immediately follows `rId` in a relationship ID stored in UTF-8.
- 9957b3c: Saved DOCX files keep run properties first in runs that start after a rendered page break, so Word reads their formatting.
- 3c41901: Tables now use the cell margins set for individual rows. A cell's own margins still come first, and the largest top margin in a row still applies to the whole row. Rust code constructing `TableRowFormatting` by literal must now set `cell_margins` (or use `..Default::default()`).
- 4deee75: DOCX files keep both changes when a table row is a tracked insertion and a tracked deletion at once; the new `TableRow.structuralDeletion` holds the deletion (Rust `TableRow` literals must set `structural_deletion`). The React editor's `onSave` also receives `structureDropped` for saves in the document worker.
- aee6ff3: Saving typed text or formatting in a DOCX run with very large properties takes far less memory.
- 49bcc34: When you edit text next to content such as a positional tab in the last paragraph of a section, the saved file now keeps the section’s revision history, paper code, and other details.
- b430dd5: In single-column documents whose text has no footnotes or endnotes, a table row that may split can now start on the next page when the space left is below its minimum height and the whole row fits there.
- d0eaebf: Word pictures stored as an SVG with a PNG copy keep the SVG when they are saved.
- 36b23bd: Clicks in the empty space of a table cell now stay in that cell, even when the next column or row has a closer text cursor.
- b91fc31: When a DOCX export reaches `maxBlocks` or `maxBytes` inside a top-level table, it now returns the complete rows that fit instead of leaving the whole table out. `truncated` is set as before.
- e135df2: Inserting rows, deleting columns and splitting cells now keep table cells aligned when rows skip columns at either end.
- f0e4371: An empty table cell that hides its end-of-cell mark no longer reserves a line of text, so spacer rows take only their cell margins and row heights, as in Word.
- 03336c7: Word files with very many `&` or `{` characters now open in a time that grows with their length. When saving, a chart inside another drawing keeps its own placement.
- 1ccb994: Typing into an empty paragraph whose style sets bold or italic no longer writes a complex-script bold or italic off.
- e135df2: Typing in a paragraph that holds only a page break now keeps the break in many more documents. A break directly before a table can still get lost.
- c7bd513: Saving DOCX edits keeps the comment marks of paragraphs nobody edited, even when the comment is missing or its ID has leading zeros. Such a paragraph no longer blocks saving an edit elsewhere.
- ebdc24a: `SaveReport.structure_dropped` now names the structure and text effects lost when a DOCX save writes the whole document from the model, including those in paragraphs you did not edit. Before, it was `None` there.
- cb1b5f0: Justified, distributed, centered and right-aligned DOCX text now ignores a single trailing space when aligning left-to-right lines that wrap or end at a manual break. The space stays selectable without extending text decorations.
- 98f8688: Justified lines count spaces from the borrowed text instead of cloning every text segment first.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
- 05000e6: Without Aptos Narrow installed, its text is drawn with a narrow font in Word documents, most pictures of sheets and the WOPI app; the sheet editor needs `remoteFonts: 'off'`. In those documents and pictures, signs the narrow font lacks still come from Liberation Sans.
- 2929668: Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
- e40d305: xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
  instead of copying every event into an owned one, removing a per-event
  allocation on the parse and sanitize paths.
- 102981d: Reading a package now sizes each part's first buffer from its declared size, capped at the part's compressed bytes, so stored parts are read in one allocation and deflated parts regrow fewer times.
- 3bb9cd0: Laying out DOCX text does less work per character. Output is unchanged.
- 03336c7: `replace_paragraph_text` on an empty table cell now changes only that paragraph in the saved file when its text inherits formatting from a style or the document defaults.

## 0.4.1

### Patch Changes

- 24e6d1e: DOCX files with missing headers or footers now render. By default, affected sections inherit the matching header or footer from earlier sections when available.
- 4628104: An empty paragraph without borders or a page break before it that only ends a single-column, next-page section no longer adds pages before a single-column section that starts on an odd page.
- b41759c: DOCX files with many repeated header or footer references in consecutive sections open faster.
- 27f70e2: An empty single-spaced Vijaya paragraph in a section without a document grid is now as tall as a line of Vijaya text, as in Word.

## 0.4.0

### Minor Changes

- c03b83e: Renders Office Math (OMML) equations in DOCX documents with stacked fractions, scripts, radicals, stretched delimiters, large operators, and matrices instead of flattening them to plain text. Enabled by default.
- 941e239: Document.export_pdf in the Python DOCX binding: PDF bytes plus typed warnings, with page selection, title, author and a byte limit.

### Patch Changes

- 948999f: Book Antiqua text now takes its own line height, so documents set in it break pages closer to Word.
- 0af4409: Opens, lays out, and saves DOCX files with up to 64 combined levels of tables, block content controls, and text boxes. Deeper documents report `nestingDepth` without disabling the editing session.
- f73a825: DOCX lines set in a font that is not available now take that font's exact line height from its substitute, so document grid rows match Word more closely.
- 1656bef: A field whose code spans several paragraphs now keeps its code, code paragraphs and result when another part of the document is edited and saved, also in documents without paragraph ids.
- 68d522e: DOCX lines that only slightly exceed a document grid row now take two rows, matching Word more closely.
- 4a44ebb: DOCX text in the HG Pop fonts now takes Yu Gothic's line height, which Word uses when those fonts are missing.
- 58aca69: In DOCX, a visible text list marker with greater ascent than the line content can lower the first baseline with automatic line spacing, and table cell heights now reflect the contextual paragraph spacing used for placement in more cases.
- c4b3709: The native package now accepts WOFF2 faces in `register_measure_font`, `renderPng` fonts, and `exportDocxStructuredWithPages` layout fonts. The Python package accepts WOFF2 faces in `Document.register_font`.
- ea9805e: Displays cached values from nested DOCX fields in document text.
- 39905f3: In the opt-in Word look, tracked insertions and deletions use the author's listed color for words, rules, and tab leaders on screen and in PNG exports. The default look is unchanged.
- 1c277dc: A field whose result spans several paragraphs now keeps its end where it was when it closes in a table cell, or sits in a header, footer, footnote or endnote, after the document is saved.
- 5f07dd7: Keeps tables of contents and other fields that span paragraphs intact when their entries are edited, inserted or deleted before saving a DOCX file, so page numbers stay updatable in Word.
- 3e83846: Document tables whose cells claim far more columns than the table declares no longer take seconds to lay out.
- b02cf6c: Improves Word compatibility for row heights and vertical text alignment in DOCX tables whose cells have different top or bottom margins.
- d998c3d: Vijaya now lays out at Word's single-line pitch, about one em, instead of about a seventh taller.
- 684303d: DOCX text in Yu Gothic Light under its Japanese font name now uses that font's line height, as Word does.
- 26ff0b5: Yu Mincho, in every weight, now lays out at Word's line pitch, the same as Yu Gothic's, instead of about a sixth taller.
- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- 305d381: A font picked for Chinese, Japanese or Korean text in a document now stays after saving and reopening in Word, and Latin text keeps its East Asian font. Spreadsheet cells given a font no longer follow the theme font in Excel.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- b74719a: Uses the document's `w:defaultTabStop` value as the implicit tab grid interval instead of hardcoding 720 twips, falling back to 720 twips when absent or out of range.
- 59a9c66: Fullwidth punctuation (`！`, `（`, `）`, `，`, `：`, etc.) no longer receives extra East Asian auto-spacing beside Latin letters or digits; fullwidth letters and digits keep auto-spacing.
- 133a83b: DOCX text can now wrap after a hyphen between a non-space character and an ASCII digit, as in `1998-09-26`.
- a42798b: Documents saved on Windows are now byte-identical to the same documents saved on Linux and macOS. Saved content does not change.

## 0.3.0

### Minor Changes

- 62aa2c9: Adds `Document.replace_text_at(index, text)` and its alias `replace_paragraph_text_at`, which edit a body paragraph by its position in `paragraphs()`, including paragraphs without a `w14:paraId`. Untouched content keeps its bytes, and the edit writes no paragraph ID. The `Edit` receipt gains `index`.
- b0ffbe6: DOCX `render_png` no longer refuses a page over an effect it cannot draw: it draws text shadows, small caps and shape shadows and glows as the browser does, leaves other effects out, and reports them by kind in `skipped_effects`.
- 55f5df5: `TextRun` gains `highlight`, and `TableCell` gains `grid_span` and `v_merge`: a run's highlight colour as written, the grid columns a cell spans, and `"restart"` or `"continue"` for a vertically merged cell. Each is `None` when the document does not set it.
- e1fed99: Adds `Document.replace_paragraph_text(para_id, text)` as an alias of `replace_text`, returning the same `Edit` receipt. Opt-in; `replace_text` is unchanged.
- 750cbbb: Changes `render_png` to accept `{"page": 0}` with keyword-only `scale=1.0`. Migrate display-list callers to `render_display_list_png(display_list, page)`; page indexes remain zero-based.
- d95750e: `Document.save_report()` takes the same keywords as `save()` and returns a `SaveReport`: the bytes `save()` writes, the paragraphs kept as source bytes in `kept_unchanged`, and the structure a part written whole dropped in `structure_dropped`.
- 54d400a: DOCX no longer defaults to Google Fonts. Unbundled families share one substitution table. XLSX fetches only substitutes' visible-text character-range files from Bunny Fonts via `remoteFonts` or `setRemoteFontProvider` ('bunny', 'google', custom URL, 'off'). Python adds `font_substitute`. In DOCX, `setRemoteFontProvider` and `setGoogleFontsEnabled` have no effect.

### Patch Changes

- 8875bfa: Chart data labels and value axes linked to their source cells use the cached format of the values, so a `"$"#,##0` series labels $3,750; without a cached format they keep their own code. Linked pie percentages show a plain percentage.
- 232fe11: Text set in Simplified Arabic or Traditional Arabic now uses the line height Word uses for those fonts, so Arabic documents break pages closer to where Word breaks them.
- 27130ef: An autofit table whose explicit width is wider than the text area now keeps that width instead of being narrowed to the text area, matching Word. Percentage and automatic widths are unchanged.
- c3d6f21: Autofit tables with no table width keep their cells' stated widths when those widths and the column grid both exceed the text width, as Word does, instead of squeezing the columns and wrapping text that fits.
- c2b9ac7: Tables inserted or pasted in the editor lay out with the cell margins of the document's table styles, as Word shows them once saved, so text wraps on screen where Word wraps it. Opened tables are unchanged.
- 455254f: Native DOCX rendering no longer fails on pages with charts or comma-separated font names. Chart text naming a theme font now uses the document theme's font in every engine.
- fb5e111: Editing a paragraph in a Word document whose tables have vertically merged cells no longer rewrites the whole document body when saved through the Rust crate or the Python package; the bytes outside the edit are kept.
- fd7736d: An edited save from the Rust crate or the Python package no longer seeds the source document a second time when its save plan can be prepared within the product's limits. Output bytes are unchanged.
- 2ee08d7: The `betteroffice-docx` crate measures a substitute face with the requested family's advance widths and line metrics, as the editor and the wasm build do, so its page counts for documents naming families without a bundled face match theirs more often.
- 46c17cb: Documents whose styles declare empty document defaults lay out their unstyled paragraphs and table cells without paragraph spacing, as Word does, instead of with Word's 8 pt after and 1.08 line spacing.
- c13d981: A document whose last paragraph holds only a page break now starts its endnotes under the last line of text, as Word does, instead of on a new page.
- 33fcb87: Endnotes now follow the last body text, as in Word, and continue onto new pages under a continuation separator. Before, long endnotes pushed body text onto extra pages and were painted over it. Set new fields in `NoteAreaContract`, `NoteRegion`, `ReservedBlock` and `NoteLayoutItemContract` literals.
- 6a5dded: Word text watermarks now draw on the pages whose header carries them and no longer on a page whose header has none. Rust literals must set `HeaderFooter.watermark_box`, `HeaderFooterVariant.watermark` and `header_watermarks` on `HeaderFooterPayload` and `DocumentRegions`.
- afcb67e: A DOCX list level override that sets no start value now keeps the start of the level it overrides, so its first label reads "A." or "3." instead of nothing or "0.".
- 10fbc38: DOCX numbered list levels without a start value now count from zero, as Word does, and a zero counter prints "0." instead of nothing.
- fa27c3c: DOCX lines measured with authoritative shaping now carry the glyphs measurement shaped them with, as `glyphRuns`, packed into one string per line. Rust `TypesetRow` literals must set `glyph_runs`.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- 452e0a9: Native DOCX PNG export paints rectangular and path gradient fills as a radial gradient, as the browser renderer does, instead of failing the page.
- 56c2c6c: Native docx page PNGs draw SVG, EMF and WMF pictures. A picture the renderer still cannot draw rejects `renderPng` with the new `picture-unavailable` code instead of leaving it blank.
- ed0a3ce: DOCX Arabic, Syriac and Devanagari now paint the glyphs measurement shaped, so words join on screen, including words split across runs that differ only outside the complex-script font.
- 934104f: A table pasted from another document lays out with this document's Word compatibility mode, as Word shows it once saved, instead of the source document's, so it no longer shifts left by its cell margin.
- 6d54917: Native page PNGs clip elliptical pictures and their borders to the ellipse, as the editor does, instead of drawing a rectangle.
- a2d41a8: Native page PNGs draw picture-filled shapes, stretched or tiled, with their outlines, as the editor does, instead of leaving the shape out.
- aa54bb8: Native page PNGs accept VML color names, and a list marker in the paragraph's default font no longer refuses the page with a missing font chain.
- 22b5073: DOCX `render_png` renders documents with footnotes or endnotes again. The layout request now writes integral numbers as integers, so note ids, the note numbering start and footnote columns reach layout in the form it reads.
- d6d958e: `SaveReport` gains `whole_model_write`, true when a save had no session plan and wrote the stories from the model. Structure the model does not carry may then be gone, and `structure_dropped` is not computed, so its `None` no longer reads as nothing dropped.
- 3789492: Shapes, SmartArt and shape text now use the document theme's colours instead of the Office 2013 palette. Shape outlines and SmartArt text without their own colour use their style's line and font colours.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- 4c5d946: Layout requests accept a whole-number float such as `1.0` where an integer is expected, as a parsed document forwarded from Python or Rust writes it, so documents with footnotes or endnotes lay out. Fractional values are rejected, naming the field.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- cba9236: Rendering orders font fallbacks as the product does: a family's own face, the Word last-resort face, the glyph fallback, then script faces. Latin text without a bundled face no longer gets a CJK face and too-tall lines.
- a7bb16b: `Document.render_png` on an unedited document now lays out the requested page from the open document instead of saving and reopening it first. The PNG is unchanged.
- 6bf6f7a: Saving an opened document keeps the bytes of every part and paragraph it did not change. An unedited save returns the opened file unchanged; an edited save uses the product's save plan, so tracked table grid changes and other unmodelled content survive.
- f2d8528: `Layout.display_list` returns the same `DisplayList` on every access instead of a fresh copy, and a display list builds its JSON text only when `json`, `to_dict` or `write` asks for it, so a large layout holds far less memory.
- 2758dfd: The Python packages now install the bundled fonts as `betteroffice-fonts-latin`, `betteroffice-fonts-intl` and `betteroffice-fonts-cjk` and render with them from disk; nothing is downloaded. `register_font` still adds or replaces a family.
- d1166bc: `Presentation::save` in Rust and `Presentation.save` in Python succeed after slides are deleted and prepare fonts for added slides. DOCX layout limits a section's column count to what Word supports, so a very large count no longer stalls `Document::layout`.
- ad45f86: Adds opt-in `decode_font_face` calls for zstd and woff2t font pack faces. Rust facades expose the shared `betteroffice-fonts` decoder as `fonts`; Python returns font bytes and an optional transformed payload.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.

## 0.2.2

### Patch Changes

- 3d4b60c: Bar and column data labels sit where PowerPoint and Excel put them: past a negative bar's end for outside end, inside the bar for inside end and inside base, centred on horizontal bars, and centred by default on stacked charts.
- baf21df: Pie and doughnut data labels sit where PowerPoint and Excel put them: centred on their slice, just inside the rim for best fit and inside end, just outside for outside end, and in the middle of a doughnut's ring.
- acbd0df: Chart axes honour their tick label position: none hides the labels and gives the plot their room, high moves them to the far side of the plot, and a deleted category axis draws no labels.
- b1fb96b: A zero-valued bar or column's data label sits on the side its value axis gives it, including on a reversed axis, as for other bars.
- d211451: Chart data labels in Word documents use the number format the chart's values were saved with when the labels name none, so a percentage chart's labels read 20.8% instead of 0.2, as in Word.

## 0.2.1

### Patch Changes

- c688743: Page and slide rendering skips GIF frames larger than the remaining image budget instead of allocating past it.

## 0.2.0

### Minor Changes

- 9eb8d47: List DOCX content controls and fill text controls in version-checked edit batches. `YrsSession.listContentControls()` and `findContentControls(query)` return a session's controls in document order (body, headers, footers, footnotes, endnotes, comments; each control before the controls inside it) with the version they were read at: the structured export's control metadata (`controlId`, `ooxmlId`, `controlType`, `tag`, `alias`, `lock`, `showingPlaceholder`, `dataBound`) plus `placement`, `anchor`, `parentControlId`, the control's current text as `value` (or `unavailable` with a reason), `multiLine` and an `effectiveLock` that folds in the locks of the controls containing it. Tags, aliases and `ooxmlId`s match exactly, every match is returned, and `maxControls` and `maxBytes` refuse with `limit-exceeded` instead of returning part of the list; `complete: false` comes with diagnostics naming what could not be covered. `listDocxContentControls(bytes)` and `findDocxContentControls` read bytes without a session, `DocxEditorRef.listContentControls()` and `findContentControls()` flush pending input first, and the Rust `EditingDoc`, the `betteroffice-docx` `Document` (its current model) and the Python `Document` list the same controls.

  A `setContentControlText` batch step fills a plain- or rich-text control, addressed by `controlId` (the locator for the version it was read at), by a tag (the template author's name) or by `ooxmlId` (the authored `w:id`, which survives save and reopen), with plain text; a tag or `ooxmlId` must be carried by exactly one control of the document. The step replaces the inline control's content or the block control's paragraphs, clears the placeholder state in the typed flag, the captured `w:sdtPr` and the parsed properties, and keeps tags, aliases, ids, bindings and every other property as captured. LF is a line break, a plain-text control accepts it only with `w:multiLine` and keeps its lines in one paragraph, and a rich-text block control takes a paragraph per line; the text takes the first text run's formatting, or the control's own run properties while it shows its placeholder. Steps commit together as one undo step or not at all; refusals carry the batch code and a `reason` (`missing-tag`, `ambiguous-tag`, `missing-ooxml-id`, `ambiguous-ooxml-id`, `content-locked`, `bound-control`, `unsupported-children`, `nested-controls`, `multiline-not-allowed` and others). A header or footer part two relationships share is listed once and a fill writes both copies. Filling needs a session opened from DOCX bytes.

  Text controls now hold their text only as content. `setContentControlValue` with a string fills a text control through the same step, and every fill drops an authored value the control carried, outside undo history; embed and raw writes never give a text control an authored value, and retyping a valued control drops it. Collaboration updates still integrate whatever they carry: saving ignores a text control's value as before, and discovery reads the control's content and flags the value with `legacy-control-value`. An inline control is typed by its parsed properties before its flat attributes, as saving reads it. Checkbox, dropdown and date controls keep their typed setters. Parsing reads `w:text/@w:multiLine` instead of `w:val`, writes `w:multiLine` when it synthesizes plain-text properties, and keeps an inline control's `w:sdtEndPr`, which saving used to drop.

- 25eca5d: Export DOCX as read-only structured content and Markdown. `exportDocxStructured(bytes, options)` returns schema version 1 JSON: ordered stories of paragraphs, headings with their outline-level source, list items with the rendered marker, tables on the source grid with spans, skipped grid columns and vertical-merge continuations, content controls, section breaks, and inlines for text, tabs, line, page and column breaks at their source positions, note and comment references, fields with their cached result read from the field's own runs, images (alt text and the owning part's relationship) and inline controls. Every block and inline carries an anchor (paragraph id, a batch-offset range in the view it names, table index, control id, a `sourcePart` location with the part's SHA-256 for retained XML, or `unlocated` with the reason content has no location of its own), and ids are deterministic. `revisionView` (`accepted`, `original` or `markup`) is required, and the markup view attributes insertions, deletions and moves; unreconstructed history becomes an anchored placeholder. Only the body is exported unless `stories` selects headers, footers, footnotes, endnotes or comments, and everything omitted or not represented is listed in `diagnostics`. `maxBlocks` and `maxBytes` stop the export at a whole block and set `truncated`. `exportDocxMarkdown` and `renderDocxMarkdown(content)` render Markdown, with entity-escaped HTML tables for complex tables and a `<!-- docx-export:N -->` marker per block mapped to its anchor. `YrsSession.exportStructured()` and `exportMarkdown()` read a live session and return the version the anchors belong to, changing nothing, and `YrsSession.headings(story)` lists a story's headings classified the same way. The Rust `EditingDoc`, the `betteroffice-docx` `Document` and the Python `Document` expose the same export; refusals are `invalid-options`, `limit-exceeded` or `unsupported` with `target: null`. JavaScript, React and the native editing session can attach page fragments from a configured layout.

  List numbering in sessions opened from DOCX now counts per list the way Word does: levels begin at their `w:start`, a numbering instance with a start override begins a list of its own, and deeper levels restart as `w:lvlRestart` says. Tracked insertions and deletions of images, shapes and charts stay on them in the editing session. The DOCX editor's outline reads headings from the engine, so document-default outline levels count and explicit body levels do not. `collectHeadings` is deprecated in favour of `YrsSession.headings()`.

- 67e0ae4: Release the accumulated DOCX, PPTX, and XLSX engine improvements in the Python bindings as minor updates.

### Patch Changes

- 6c30f4a: Draw charts closer to Office: an overlaid legend sits on the plot and a side legend is laid out from its font, number formats apply their sections, stacked category labels break onto lines, series fills keep their opacity, a value-axis title stands on its side and its ticks start at the minimum, line points sit in the middle of their categories, unstyled markers take Office's size and symbol, a gridline whose `spPr` draws no line is hidden, line and scatter labels go where `dLblPos` says, chart text is centred where the plot geometry centres it, and a lone bar series varies its colours unless `varyColors` is `0`.
- 9639a6b: Charts whose cached data names a very large point index no longer allocate a slot for every index up to it, which let a small chart use hundreds of megabytes and run WebAssembly out of memory. A cache now spans no more than its `c:ptCount`, points past it are ignored, and empty slots between points count against the chart's point limit; missing points still draw as gaps.
- 59d71c4: Insert Word's East Asian auto-space (`w:autoSpaceDE`, `w:autoSpaceDN`, both default on) where East Asian text meets Latin letters or digits. The gap is a quarter em of the East Asian side, measured off Word's own PDF exports: an East Asian character standing before a Latin one advances 1.250 em against 1.000 em before another East Asian character, and a document that switches the feature off measures 1.000 em on both. Nothing is inserted next to a space, the two settings gate their own boundary, and both are parsed, honoured and written back.
- 6c30f4a: Lay out DOCX pages closer to Word: exact-height table rows stay whole across pages, a table's leading edge follows the document's `compatibilityMode`, inline images keep their declared extent, a paragraph that anchors a shape stays on one page, full-width wrap bands and floats in table cells or around floating tables reserve their space, text wraps on both sides of an interior float, and space-before is kept after an inline or paragraph page break. Lines in East Asian, substituted Latin and substituted Korean faces are measured as Word measures them, a Latin line takes its face's `hhea` span, and a tab past the stop the pen rests on moves to the next stop.
- ba7ca00: Keep DOCX paragraph identities across saves. Session keys and Word paragraph IDs (`w14:paraId`) are now separate: a session key is never saved, source IDs are kept as authored, and paragraphs authored in a session, edit batches included, get fresh, valid IDs that avoid every ID the package already uses. `saveYrsDocx()` returns the saved bytes plus a part-qualified persisted anchor for each saved paragraph, which `YrsSession.resolveParagraphAnchor()` resolves after reopening; session anchors resolve on every replica of one collaborative session, and each seeding open (`openDocx()`, `seedFromDocx()`, `documentToYrs()`) starts a new session so a stale anchor never resolves after reopening; a fixed `generation` option keeps shared seeds deterministic. Paragraphs whose ID the live session reassigned while a save ran are reported as `conflicts`. The React editor's Save writes and records the same IDs. `persistParagraphIds()` gives source paragraphs without an ID one on request across every story part, comments and note separators included, and refuses rather than guess at an ambiguous comment reference; a save whose stories are otherwise unchanged patches the IDs into the source bytes. `paragraphIdentities()` lists every paragraph's session, persisted and source anchors. Duplicate identities from concurrent edits or copies are repaired identically on every replica, source and saved IDs keeping theirs, and duplicate or malformed source IDs are no longer rewritten on parse; they save as authored until persisted. The Rust anchor-resolution, diagnostic and refusal enums are `#[non_exhaustive]`.
- 3c45811: Paragraphs whose `w14:paraId` repeats an earlier paragraph's are addressable again through the native `Document` and the Python binding: each reads with a fresh ID that no part of the package uses, which `replace_text` and `replace_paragraph_text` edit and a save writes once that paragraph is edited or the model is changed through `model_mut`, while unedited paragraphs save with their authored IDs. A paragraph ID that still matches several paragraphs is refused with `Error::AmbiguousParagraph` (`KeyError` in Python) instead of editing the first. Paragraph IDs and comment companion references written with character references (`&#x44;`) are now read as the parser reads them, so IDs allocated by `persistParagraphIds()` and the native facade never collide with them and companion references follow a renamed comment paragraph.
- d655296: Keep block content controls inside table cells when a document is saved. Writing the table again (an editor save, `repackDocx`, `saveYrsDocx` after an edit or a fill, the native or Python `Document.save()`) dropped such a control together with its text; it now keeps the control, its properties and its content, also in nested tables and around tables.

## 0.1.0

### Minor Changes

- fb916eb: Release the DOCX and XLSX Python bindings as 0.1.0. They wrap the 0.2.0 engines and now share a version line with the PPTX binding.

### Patch Changes

- 15f0353: Ship the current DOCX engine in the Python binding: byte-stable round-trip saves that keep charts, opaque drawings and foreign markup, plus the pagination, table, list and font fidelity work since 0.0.2.
