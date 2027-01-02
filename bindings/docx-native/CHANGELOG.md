# @betteroffice/docx-native

## 0.9.0

### Minor Changes

- a2fe4a4: `compareDocx` and `compare_docx` now list the fonts of both files in the redline by default.
- d9fd3e1: `compareDocx` and `compare_docx` now track whole body paragraphs by default. Paragraph moves and replacements appear as deletions and insertions in `changes`.
- c96829b: **New:** The `insertEquation` command puts an Office Math (OMML) equation at the caret or in place of the selection, inline or as a display equation. OMML that is not valid is refused. **Breaking:** `LocaleStrings` gains the required key `commands.insertEquation`.
- dd85edc: **Breaking:** Writes into the locked contents of a content control are refused with `locked-target` (`EditError` in Python, `PROTECTED_CONTENT` for agents). Formatting a larger selection changes its open text and counts the locked paragraphs in `keptUnchanged`.
- 0d28c39: **Breaking:** Calls that change a table in a content control with locked contents return an error, and Tab in its last cell adds no row.
- 1ccd113: Alignment, style, lists, indents and line spacing reach table cells and content controls in a selection.
- fedcf35: PDFs of Word documents have working cross-references and contents entries, and headings as bookmarks. PDFs made in Node name the document's language.
- e181b5d: PDFs of Word documents carry their structure: headings, paragraphs, tables, pictures with their descriptions and links, in reading order. `tagged: false` (`tagged=False` in Python) leaves this out. The warning `alt_text_missing` names the page of each picture without alternative text.
- 20fff4e: **New:** The `insertShape` command puts a shape, line or text box in a Word document. `setShape` changes the size, position, wrapping, fill and outline of an existing one, and `readShape` on the editor ref reads them. New shapes work in shared documents too.
- ccd7915: While tracking changes, the DOCX editor can now delete a table as a suggestion that marks every row as deleted.
- b3d669e: "Auto-fit to contents" in the table menu now fits the columns of the current table to what its cells hold, within the text width, and saves automatic table and cell widths.
- 278199b: **New:** `setTableHeaderRows` and the `toggleHeaderRow` table action repeat a table's first rows at the top of every page it runs onto. Both editors enable the menu item that was greyed out before. Table commands of the worker-based editor respect content controls that lock their contents.
- 79d50c5: Table rows take an exact, minimum or automatic height and can stay on one page, and columns take a width in Table Properties. Rows and columns can also be made equal. `tableAction` adds `rowCantSplit`, `columnWidth` and `distributeRows`. **Breaking:** `LocaleStrings` gains seven required keys.
- d1be6dc: The table menu sorts rows by the current column, and a dialog by up to three columns as text, numbers or dates (`tableAction` types `sortTable` and `openTableSort`). **Breaking:** `LocaleStrings` gains required keys for the menu, the dialog and refused sorts.
- 7928d55: **Breaking:** A deletion over a content control that is locked against deletion is refused whole with `locked-target`, as in Word, at every depth and for table rows, columns and tables. The text around it is kept.

### Patch Changes

- 1c01768: Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
- 3bfc577: Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
- 6089395: A page number, reference or link that holds a tracked change keeps it in its field when somebody types in the same line.
- 5a77a37: Text that a colleague types right behind a word you have selected stays when you delete, replace or format the selection.
- c39dade: EndNote citations keep their data when a table of contents begins in their line.
- f03ce76: EndNote citations in DOCX paragraphs you do not edit now keep their data when you save, also after you accept or reject a change. The save report names `w:fldData` too.
- b1409bd: EndNote citations keep their data in lines you edit, split, join or accept changes in, also beside citations that read the same.
- 829de23: EndNote citations keep their data in lines you edit in a shared document, also when somebody who joined it saves.
- 3425875: Multi-column DOCX sections now fill columns in order on the last page. A continuous section break still balances the columns above it when the section fits on one page.
- afecfac: A comment, a bookmark or a picture in a content control that holds text alone, such as the title of a cover page, is saved around the control, and so is a link on all of its text.
- 1533958: A comment that starts or ends between two paragraphs keeps its place when a table is edited: a cell shaded, merged or split, a row or column resized, added or deleted, or a table in or behind the comment deleted.
- d4cd98a: When a font is missing, DOCX layout and rendering use the alternate names in the document's font table, then Calibri or Cambria for condensed faces. Supplied faces and metric-compatible stand-ins stay, and Aptos Narrow uses a supplied Calibri.
- e94e939: A table of contents stays one list in the saved file when somebody adds a line above its first entry or a table inside it, so Word updates it in place.
- d3b39bd: A cross-reference, caption number or page number inserted with Track Changes stays a field when the insertion is accepted, and in most cases when words beside it or letters of it are deleted.
- 907e120: Accepting or rejecting a suggestion in a DOCX line with a field, and typing in a line with a comment, no longer rewrites the rest of the text: other lines keep hidden data such as smart tags.
- aad29c6: The DOCX editing engine for browsers is smaller.
- f1b3255: The DOCX engine files for browsers, for editing and for reading, are smaller.
- 495d718: The browser engine of the Word editor and the module that reads documents are each 0.9 MB smaller to unpack and at least 0.2 MB smaller as a compressed download.
- 81fea7f: In a Word document that everybody may edit, joining a line with the last line of a section keeps the section's page size, margins, headers and page numbers. When you work alone, Enter in that line of text keeps one section break, at its end.
- d16a1c3: Different odd and even pages are saved in the document's settings, where Word reads them, instead of inside a section.
- a2aa83b: DOCX exports to PNG and PDF now show Word text watermarks on the pages where their headers apply.
- 7779ceb: The card of a tracked field shows exactly what the field shows, also with hidden text, content controls and thousands of fields inside it.
- 65f6560: When you type in a line of a shared document, the saved file keeps more of the links and fields inside its tracked changes.
- b5724b9: A passage that only some people may edit keeps the words typed inside its line when a column is added to a table, and an untouched one stays when a table is edited beside a comment that ends between two paragraphs.
- d1e3220: A first-line or hanging indent you set is saved in a line that has an open formatting suggestion or a list turned off.
- efe24c2: In Word tables, turned text no longer widens an automatic column by its length, also after "Auto-fit to contents". A table inside a turned cell is fitted along the height of its row.
- ca470d6: Opening a large DOCX document usually needs less memory for a moment: the header is put in front of the finished page data in the same buffer where there is room.
- e786f9c: Scrolling a long Word document is faster in the browser.
- 96c7619: Adding an item to a repeating section with a group of shapes gives the copied group a drawing number of its own when the document is saved, so both groups keep their texts when the file is changed again.
- 9e44c3f: A group of shapes keeps its texts when one of its text boxes holds only a content control, only a table or nothing, and a change such as a new table column writes the text of the document anew.
- a2aa83b: Only the visible watermarks of DOCX headers are painted: hidden ones stay hidden, and WordArt in a letterhead is not taken for a watermark.
- 2bdbce0: Equations, fields and words in tracked changes stay beside the words of a line joined to another one. A table of contents put in with Track Changes on stays one when somebody else's word in its first or last entry is accepted.
- 0ce845f: Saving a Word document keeps a plain text box that was not edited as the file had it, with the copy for older apps, also beside comments, footnotes, suggestions or nested tables. A repeated text box gets its own drawing number.
- 2bda57c: A pasted table with tracked cells is drawn with its marks. **Breaking:** In `betteroffice-docx-layout`, revision marks, `modern_effects`, `inline_sdt_widget` and `leader_glyphs` are structs, the marks, widgets and leaders refuse malformed input, and `SdtGroup::properties` is gone.
- 54f9a22: When you delete a line with an EndNote citation, the save checks whose data belongs to a citation in the line beside it that reads the same.
- 94cf25c: The end of a line right before a suggested table or content control stays in place when you type, paste or press Delete over it from within the line, and text typed over a suggested table goes to the line behind it.
- eef3b27: Adding a line break or a picture to a contents entry, or formatting a line with a page number, leaves the other lines of the file as they were. Typing into text just formatted keeps smart tags and bookmarks in its line.
- 421d182: What a style gives a paragraph stays with the style when the file is saved: spacing, alignment, borders, shading and more, everything but its indents, also in lists, table cells and content controls. Change the style, and the paragraph follows.
- 84f1c7a: In left-to-right DOCX paragraphs, list numbers that follow Hebrew or Arabic letters now appear to their right, as in Word.
- cf9636f: In a protected document, the words beside a passage that everyone may edit stay locked when you type, delete, format or break a line there and save it, and the passage keeps all of its own words.
- 801db99: Tracked rows of a table that stands alone in a content control now appear in the list of changes with every other change of the document. Accept all takes them with the text in their cells, and the worker-based editor goes to the row.
- 41f1a6a: What a tracked change holds beside its text stays in the file of a shared document however many lines are typed or pasted into it.
- c7fb6d4: A comment that ends in a table cell under a merged one keeps its place and its length when its first line is edited.
- e64615e: `compareDocx` runs on the calling thread in the native engine, so the engine's memory limit covers it.
- cea5a3e: Repeated saves of Word documents take less work.
- f7afca3: A table column now makes room for a fixed-width table inside one of its cells, and an inner table wider than its cell narrows to fit.
- 511cd1b: A new web link on suggested text or in the result of a field in a DOCX file keeps its address when the document is saved.
- eb406ec: The number of a footnote or endnote keeps its style and other formatting in the file when its line or the whole text is written anew, as after a picture is put in.
- ab205d5: The DOCX browser engine is smaller, and the error text for an unreadable layout value now reads like the one for the same mistake in JSON.
- 7cd9dac: The browser engine of the Word editor is 190 KB smaller to unpack and 45 KB smaller as a compressed download.
- 43fcb87: Accepting or rejecting a change with a linked or nested field keeps the smart tags of the other lines in more documents, also where the last line holds a page break.
- 2f7a0a6: A footnote or endnote with a mark of its own, such as a star, has no number beside it in the file when its line or the whole text is written anew.
- eee9272: Diagonal lines in DOCX table cells are now painted, and saving keeps them when the borders or shading of the cell change. **Breaking:** `CellBorders` in `betteroffice-docx-layout` gains two public fields.
- 92c21ed: Paragraphs that set contextual spacing or leave out line numbers are written with their settings in the order of the Word file format.
- 5246b05: In a protected document, a passage that everyone may edit keeps its first and last word when a line is split in two with Enter.
- f371e0f: In a protected document, a passage that everyone may edit stays in its place when its line also holds an emoji, ruby text or a control in a link, or an emoji or ruby text in a tracked change.
- ddc5c8c: In a protected document, a passage that everyone may edit keeps its place beside an equation in a tracked change also in a table cell, header or footnote where lines were added.
- 534ff6d: Passages that only some people may edit now stay in a table with merged cells when a row of a table inside it is deleted.
- 629a13b: In protected documents, the passages that may be edited keep their place when lines are joined.
- 8b3289d: In a protected document, the words beside a passage that everyone may edit stay locked when you edit a line that also holds an equation, a field or a link in a tracked change.
- 585431c: Word PDF exports now embed only the glyphs they use from supported CID-keyed CFF fonts by default. This reduces file sizes for documents with Chinese, Japanese or Korean text.
- 1bb3ff5: After a picture is put or text is pasted into selected table cells, Backspace and Delete act at the caret, as after typed text.
- 5ecb013: A picture watermark stays in the saved file, as Word drew it, when you edit its line of the header.
- a8809b2: Typing beside pictures in a Word document does less work after every letter.
- 0bb3194: `applyRawOps` keeps an emoji whole: a place between its two halves moves behind it, and a range takes all of it.
- 338ef1f: In a document that several people edit at once, a table, a page break or a content control always stands in front of the text of its line.
- ad0003d: The page number or date of a last line you rejected stays out of the saved file when you press Enter in that line afterwards.
- b84fbf6: When you reject a suggested last line in a shared document, or accept its deletion, the saved file leaves out the page number or date in it as well.
- 21a2ebd: When a DOCX line with a page number, a date or a cross-reference is removed, by a decision or by deleting it, more saves take out just that line and leave the section ends, bookmarks and comments of the others as they are.
- 1c5da93: "Replace All" in the DOCX editor replaces up to 10,000 matches at once, as one undo step, and goes through tracked changes as Word does. The dialog counts the matches in locked text, which stay as they are. **Breaking:** `LocaleStrings` gains one required key.
- 81dfced: A reply to a comment keeps its place in the text of the saved Word file when its line was edited before the same save.
- 225a12c: Inside DOCX fields, page numbers and dates now keep their digits in reading order. Numbers also appear on the correct side of Hebrew and Arabic text within the same field.
- ca482ce: Native saves now accept a plain text change in one paragraph before the comments or in the paragraph that ends a section, whose break stays, and a comparison of documents with comments where nothing is lost.
- 11f6386: A document that ends with a table can be saved after somebody typed in the empty line behind the table, or pressed Enter there, and took it back.
- b29bc73: Saving a document with edits in thousands of table cells takes seconds, also with passages that only some people may edit.
- 421d182: Paragraph settings you change are in the saved file: keep with next and keep lines together turned on or off, borders, shading, outline level, line numbers and hyphenation, also beside an open formatting suggestion.
- 658777c: Small capitals in DOCX documents are drawn in the font of the page and at their own size, on screen, in PDFs and in page images. Apps that paint glyph runs themselves take `smallCapsScale` percent of `size` where it is set.
- ee8dbf7: When a table row continues on the next page, the text of an exported PDF no longer holds the line at the page break on both pages.
- 80c9cc6: Tables show their left and right lines also when a file names them "start" and "end", as Strict Open XML files do, and a save keeps these lines when a cell's look changes.
- a5eb6fa: Files that Word saved as "Strict Open XML Document" show their headers, footers and charts, and a chart in such a file is no longer replaced by an empty picture when the file is saved.
- aab1c70: Files that Word saved as "Strict Open XML Document" show the line spacing, indents, tabs and column widths the file gives. These measures carry a unit there, such as 12.95pt, and a save after any edit no longer shrinks them to a twentieth.
- 69cd4b3: Text boxes in files that Word saved as "Strict Open XML Document" keep their text when the file is saved.
- 1d05ae1: An equation inside somebody's tracked change stays with the words around it when the change is decided and the line is then suggested for deletion: rejecting that brings it back, accepting takes it away.
- f78bf73: A suggested Enter leaves the change another person suggested on the end of the paragraph where it is, also when the Enter is accepted or rejected.
- 5645dee: An equation you suggest deleting stays in the saved file as a suggested deletion, as in Word. Whoever opens the file can accept or reject it.
- 7760c66: DOCX text after a right, center or decimal tab stop at or past the edge of the text stays on its line and ends at that edge, as in Word. Page numbers after a tab in headers and footers keep their place on every page.
- 1d08c9d: In the worker-based DOCX editor, the table menu now sets the vertical alignment and no-wrap of all selected cells, and Table Properties sets each of their margins; `setTableProperties` takes them as `cells`. Turning no-wrap off also overrides the table style, and saved files keep it.
- b51253f: In the worker-based DOCX editor, Table Properties now sets a table's indent from the left margin and its title and description for screen readers. `setTableProperties` takes them as `indent`, `caption` and `description`. **Breaking:** `LocaleStrings` gains four required keys.
- 06f7235: Cells merged over whole table rows stay merged after saving and opening the document again.
- 28946a2: Inserting or deleting a column in a DOCX table with a fixed total width now changes that total with it, as Word does, so the other columns keep their width. A column width set in a merged cell applies to each of its columns.
- 6c4d5d7: Text boxes in suggestions, moves and links of Word documents are shown. A numbered line with a text box in it counts once, so the numbers after it are right.
- e7f8515: A content control that holds text alone, such as plain text, a date, a choice or a check box, is saved as one paragraph, with a line break where a new line starts.
- 4d5527e: `structureDropped` covers the marks of passages that only some people may edit.
- 6ba9d30: The card of a tracked change, and the list of revisions, show the words of a link, a cross-reference or a page number in it.
- 9b1d667: A table of contents that Word put in with Track Changes on stays one in the saved file when somebody types in one of its entries.
- e0c8b11: Page numbers, references, dates, caption numbers and links that Word put in with Track Changes on stay fields in the saved file when somebody edits their line or types in what they show.
- 60e88d5: In table cells with turned text, a click puts the caret at the letter under the pointer. The caret and the selection follow the turned lines, and the up and down keys move between them.
- 6e16d04: Saving a DOCX after typing beside a field, in a paragraph with a simple field, or a character that repeats its neighbour now rewrites only that text. The rest of the paragraph keeps its source, including field data and formatting the editor does not know.
- 84f1c7a: Hebrew and Arabic text in chart titles, watermarks, equations and list labels now reads from right to left in PNG and PDF output.
- 75111af: After an Undo in a shared document with a comment that starts or ends at an emoji, everybody and the stored document keep every letter in its place. Undo after joined lines gives the lines their settings back for everybody.
- 3a1cfa4: In shared Word documents, a comment stays on its words for everybody when their deletion is undone.
- 8ed0e8a: In shared Word documents, undoing joined lines keeps their settings for everybody even when Redo was pressed in between with nothing to redo.
- 94daab8: In Word documents, undoing after Delete was held over several line ends gives each line back with its heading, alignment and spacing for everybody in the document. Each Undo brings back one line.
- dccf890: In shared Word documents, Redo after two people have worked on the same line keeps one document for everybody.
- 58660e2: In a document without editing restrictions, an equation in a link stays in the file when its line is edited, and for one person alone also an equation or deletion inside another tracked change, until the changes beside it are decided.
- 63ed97e: Edits keep emoji, ruby text and content controls in links, and equations, links, controls and bookmarks in simple fields, also in another line that has a comment.
- 72d92f0: A Word header is saved with its text watermark once, as the file draws it, after you type in the header and with `repackDocx` and `createDocx`. Changing or removing a watermark made with Word's Watermark command replaces or removes that drawing.
- 2253c20: Typing in one line of a Word document with EndNote citations leaves the other lines as Word wrote them.
- 1afd085: A tracked equation from Word is in the list of changes, and accepting or rejecting it decides it.
- fc0ce4e: PDFs of documents show the photos of a page with many or very large ones, as PDFs of presentations do. A JPEG of 48 megapixels takes a third of the space it took.
- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.
- 1f39e6f: PDFs of presentations and workbooks and PNGs of sheets include photos of 48 megapixels and more; PNGs and PDFs of documents and PNGs of slides include progressive 48-megapixel photos. Sheet PNGs report pictures left out: `onDiagnostic`, `skipped_images`. **Breaking:** Rust's workbook `RenderedPng` gains a field.
- 418f9ec: A new picture, link, comment or note in a document gets a number that nothing else in it names, so each link leads to its own part. A picture is never written with a link to anything but a picture.
- a555faa: PNGs of documents, slides and sheets show pages with many photos of 12 megapixels, and in documents and slides photos of 108 and 200 megapixels.
- 06f7235: In tables with cells merged downwards, a new column width, row height or cell color no longer makes the saved file replace the lower cells' own borders and settings with the upper cell's. A bottom line under a merged cell stays, for example.
- df13414: A new table takes the document's Table Grid style where it has a plain one, as new blank documents now do, so its cells get the margins and single line spacing of that style instead of tall rows with text against the border.
- 1926fdb: In DOCX files, Hebrew vowel points now sit under their letters and stacked accents above them, as in Word.
- f445bc5: Arabic and Persian text in PDF exports can now be copied and searched in its reading order in Chrome and other viewers.
- 84f1c7a: Hebrew text in PDF exports can now be copied and searched in its reading order in Chrome and other viewers.
- 65591a5: Word documents whose default language is a number code, such as 0409, and documents with a link over several lines now export as PDF.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- 418f9ec: Documents save new pictures in content controls and new pictures that are links, in the text, tables, headers and notes, also where the main part has another name. A picture with only a web address is left out and named in the save's report.
- 418f9ec: Documents save with a picture however its `data:` address is written: in capitals, with parameters or percent signs, or without base64 padding. One without readable bytes is left out and named in the save's report.
- 90af3d1: Saving after a column, merge, split, width, table property, row order or table deletion change now rewrites only that table. Editable ranges, custom XML and revision ids elsewhere in the part keep their source bytes.
- 231ef26: A DOCX save keeps XML comments, processing instructions and elements of other namespaces, also in an edited paragraph, and reports the ones it can't keep. Unedited paragraphs beside them stay byte for byte. The text of a CDATA section is read as text.
- e9d55b3: Word documents whose styles, lists, theme, settings, notes or comments are stored under other part names open with all of them. An edited document is saved with the names Word uses.
- Updated dependencies [d4cd98a]
- Updated dependencies [4ccbf86]
  - @betteroffice/fonts@0.7.0
  - @betteroffice/fonts-cjk@0.7.0
  - @betteroffice/fonts-intl@0.7.0
  - @betteroffice/fonts-latin@0.7.0

## 0.8.1

### Patch Changes

- d2a0bfd: Text formatted as capitals in DOCX documents is drawn in the same font as the rest of the page. On computers without the document's font, such as Calibri, its letters no longer run into each other. Text set to no outline no longer gets one.
- 67bc0a0: A field whose code runs over several paragraphs, such as an IF field, keeps that code when another edit makes the save write the whole document text again.
- 451a8d0: Typing in a paragraph, above all one with tracked changes, no longer drops settings the editor does not know, such as hanging punctuation, East Asian line breaking and the height of letters in a line. The second half after Enter still goes without them.
- 2e3a28b: Deleting the end of a line ahead of a suggested or struck page or column break leaves the line as it is, as ahead of any other break. It no longer stops the editor.
- c7d8208: Text typed at the start of a paragraph behind a table, a page or column break or a content control takes the formatting of that paragraph.
- 0bb29d8: In shared documents, accepting or rejecting a suggestion while somebody still writes in it no longer turns the rest of the document into part of that suggestion. What was written meanwhile, and the piece behind it, can stay suggested until somebody decides it.
- 67bc0a0: Text typed behind a table or content control that ends the document is saved there, no longer inside its last cell or inside the control.
- cb6652d: Typing before a shape, text box or chart in a DOCX document no longer draws all pages again when a program asks for all of them. After typing in a hidden paragraph, a click on an earlier page lands in the right place.
- 7116b2a: In a shared DOCX document, undo and redo work while a comment has arrived before its text.
- c4e48f7: A suggested deletion of table rows keeps the mark of a person who suggested deleting one of them earlier. Before, the later suggestion replaced it.
- Updated dependencies [90d5fe4]
  - @betteroffice/fonts@0.6.2
  - @betteroffice/fonts-cjk@0.6.2
  - @betteroffice/fonts-intl@0.6.2
  - @betteroffice/fonts-latin@0.6.2

## 0.8.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- 87bfdb9: DOCX list markers now render the Chinese counting, legal and ideograph number formats as Word does.
- 45d6567: `compareDocx` and `compare_docx` accept differences in zoom, some web-page settings and properties like title and author when no field, bound control or imported content in either file could display one. Word counts and last-save details usually do not block comparison.
- e135df2: `compareDocx` and `compare_docx` now track supported run formatting changes on shared body text by default. The `changes` list contains only text edits and can be empty, with formatting changes reported in `formatting-change` diagnostics.
- 2466ae0: When a Transitional DOCX `w:styles` part omits `w:pPrDefault`, paragraphs can now inherit Word's defaults of 8 pt after each paragraph and approximately 1.16 line spacing. An empty `w:pPrDefault` still leaves spacing unchanged.
- 9c88e71: Contents page numbers can be updated through `DocxEditorRef.refreshPageNumbers()` and the right-click menu, as one undoable edit. A linked contents line holds its number as one unit. Edited contents lines keep their page references when saved, and comments ending behind a one-line contents save correctly.
- 2a35bca: Add `blockMarkers`, on by default, to Word Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_docx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `MarkdownOptions` or `PageMarkdownOptions` must add `block_markers`.
- a262733: Exports of a DOCX hold equations as LaTeX by default: the structured JSON as items of the new kind `equation` with `latex`, `text` and `display`, the Markdown between dollar signs. They were `unsupported` items with their letters run together.
- fe9f7d6: **Breaking:** `DocxEditStep` and `DocxEditOperation` gain `setCheckbox`, which has no `expect` or `suggest`, and `DocxContentControlValue` gains `{ kind: 'checkbox'; checked: boolean }`. Handle both in exhaustive switches, and check `value.kind === 'text'` before reading `value.text`.
- af001f3: DOCX exports read text set in Symbol, Wingdings and Webdings fonts as the characters a reader sees. Markdown writes those characters. The structured export adds them as `displayText` where they differ from the stored text.
- 3642030: Italic text in DOCX files now appears slanted even when the fallback font has only an upright style. Character spacing stays the same.
- af001f3: Direct DOCX Markdown export now includes text from text boxes and shapes as block quotes by default. Empty headings now produce only their marker comment.

### Patch Changes

- 774d1af: The DOCX editor shows the caret on the empty line after a line break that ends a paragraph. A click there puts the caret on that line instead of at the start of the paragraph, and Arrow Down leaves the line.
- 05c8c57: DOCX tables now match Word's contextual spacing at cell edges across previews, editing and collaboration. Inserted and pasted tables follow the destination document's settings immediately.
- 383413b: Replacing a table cell's only paragraph with simply formatted text keeps untouched content like text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, equations, content controls, merged cells, nested tables. Rust: `SplicedPart`, `S13SplicedPart` gain `replaced`.
- 97c7a3d: The end of a contents line is behind its whole page number again, not on the next line. Saving a long contents is faster. A heading edited after a page number update saves natively, and a new link address keeps the number a field.
- caa5c52: DOCX page margins, page size, columns and line-number distance written as a decimal number of twips are now read the way Word reads them instead of falling back to the default.
- 280a33c: Justified Chinese and Japanese body text now keeps the same character spacing when the document specifies a different font size for complex scripts.
- 69acf3f: Justified Chinese and Japanese body text without spaces can now reach the right margin with evenly spaced characters. Rust and Python exports keep the previous spacing after edits.
- f0db1eb: DOCX frame delta encoding assembles the header, records, string table and data section into one buffer instead of prepending and copying the data twice.
- 4b0397f: Primitive ids in the docx frame delta are hashed from borrowed pieces instead of formatting and cloning a fresh key string for every primitive.
- 31dd46e: Empty paragraphs with extra line spacing can now stay at the bottom of the page in single-column DOCX sections when the document has no footnotes or endnotes.
- c301cf8: A DOCX line that carries an invisible note reference (for example one with number format none) now keeps the same height each time the document opens, when one of the fonts it can fall back to is available.
- 793c55e: A bar in a DOCX equation that states no position is now drawn below its term, as Word draws it. It was drawn above.
- 4f2b54b: DOCX files remain readable after edits that bring two closing brackets and a greater-than sign together in text.
- b209a7b: Turning off inherited bold or italic before typing in an empty paragraph now also affects complex scripts when the paragraph mark carries that formatting or names a character style that does.
- 7f84e0b: Turning off inherited bold or italic before typing in an empty paragraph now also turns it off for complex scripts when saved.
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
- 0becbc6: Long DOCX documents with many footnotes or endnotes update their layout faster after an edit.
- 0766599: A long DOCX whose text changes its formatting often opens faster, also when it is exported straight from the file. The stored document stays byte for byte the same.
- edf9028: A click in the empty space where two separate tables, or two parts of one table, overlap now goes to the one on top.
- 1eab35f: DOCX paragraphs containing only a page break, with more content after them, no longer add a blank page when a single line fits but extra automatic line spacing or space before the break does not.
- 87f0d7c: `Document.read_pages` in Python and `Document::read_pages` in Rust read the text, tables, pictures and chart values that stand on each page of a DOCX, without drawing it. Text inserted with tracked changes now shows inside a text box.
- 0766599: An editor given a parsed DOCX now lays out text boxes with the document's paragraph and character styles: font, size, color, alignment and spacing. Before, only formatting set directly on the text counted there. People connected while a document opens get these styles too.
- 2f0d7b3: Adding a picture to a document whose content types name the image extension in capitals no longer writes a second entry for the same extension.
- d742167: Deleting a plain paragraph between a simple table and another plain paragraph keeps untouched content such as text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, vertically merged cells, nested tables or content controls.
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
- 4acebfb: In the default DOCX editor, paragraph formatting and lists apply to all selected table cells, except in content-locked controls and tables where a row starts after the first column. List items keep their level when a list changes kind, where the new list allows it.
- 03336c7: Word files with very many `&` or `{` characters now open in a time that grows with their length. When saving, a chart inside another drawing keeps its own placement.
- 1ccb994: Typing into an empty paragraph whose style sets bold or italic no longer writes a complex-script bold or italic off.
- e135df2: Typing in a paragraph that holds only a page break now keeps the break in many more documents. A break directly before a table can still get lost.
- cb1b5f0: Justified, distributed, centered and right-aligned DOCX text now ignores a single trailing space when aligning left-to-right lines that wrap or end at a manual break. The space stays selectable without extending text decorations.
- 2ab98a4: Font preflight reuses the folded family-and-style key from the previous run instead of allocating a new String for every run.
- 98f8688: Justified lines count spaces from the borrowed text instead of cloning every text segment first.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
- 05000e6: Without Aptos Narrow installed, its text is drawn with a narrow font in Word documents, most pictures of sheets and the WOPI app; the sheet editor needs `remoteFonts: 'off'`. In those documents and pictures, signs the narrow font lacks still come from Liberation Sans.
- 2929668: Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
- e40d305: xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
  instead of copying every event into an owned one, removing a per-event
  allocation on the parse and sanitize paths.
- 102981d: Reading a package now sizes each part's first buffer from its declared size, capped at the part's compressed bytes, so stored parts are read in one allocation and deflated parts regrow fewer times.
- 3bb9cd0: Laying out DOCX text does less work per character. Output is unchanged.
- Updated dependencies [05000e6]
  - @betteroffice/fonts@0.6.1
  - @betteroffice/fonts-cjk@0.6.1
  - @betteroffice/fonts-intl@0.6.1
  - @betteroffice/fonts-latin@0.6.1

## 0.7.1

### Patch Changes

- 24e6d1e: DOCX files with missing headers or footers now render. By default, affected sections inherit the matching header or footer from earlier sections when available.
- ae52b12: `@betteroffice/docx-native` requires the font pack versions it was released with.
- 4628104: An empty paragraph without borders or a page break before it that only ends a single-column, next-page section no longer adds pages before a single-column section that starts on an odd page.
- 61c25f4: Saving an edited DOCX paragraph keeps ruby runs and Office compatibility (`AlternateContent`) content that sit directly in the paragraph. Native session save returns its existing error for such paragraphs instead of dropping that content.
- b41759c: DOCX files with many repeated header or footer references in consecutive sections open faster.
- 27f70e2: An empty single-spaced Vijaya paragraph in a section without a document grid is now as tall as a line of Vijaya text, as in Word.

## 0.7.0

### Minor Changes

- c03b83e: Renders Office Math (OMML) equations in DOCX documents with stacked fractions, scripts, radicals, stretched delimiters, large operators, and matrices instead of flattening them to plain text. Enabled by default.

### Patch Changes

- f711c55: `insert_paragraphs` in `docx_edit` now supports opt-in `runs` with `bold`, `italic`, or `underline`, including when copying anchor formatting or continuing a list.
- 948999f: Book Antiqua text now takes its own line height, so documents set in it break pages closer to Word.
- bee9d4d: Typing in a table cell of a document with one section no longer lays out the whole document again on most keystrokes. Documents with section breaks keep the full layout for cell edits.
- 3a1ad43: Backspace, deleting selected text and IME composition inside a table cell no longer rebuild the cell location cache on every keystroke. The cache now changes only when tables, cells, embeds or paragraph marks may have changed.
- 138dfdc: Keep the closing section properties of a document, empty or with elements the editor does not model, when an edit writes the whole body.
- 811b6e3: Picking a font for selected Arabic or other complex-script text now changes the font that text draws and saves in, not only the toolbar.
- d046643: Typing in a long document with pictures in continuous sections is faster: a keystroke reuses the frames its pictures settled in, once an unframed check confirms them, instead of searching for those frames again.
- 0af4409: Opens, lays out, and saves DOCX files with up to 64 combined levels of tables, block content controls, and text boxes. Deeper documents report `nestingDepth` without disabling the editing session.
- 6b66a7b: The text of a hyperlink without fields inside a tracked deletion is shown as deleted text and kept when its paragraph is edited and saved.
- 149c353: The worker editor's typing echo now also draws Hangul and lines that mix fonts, in the body and in table cells, before the worker frame arrives, wherever it can match the engine's pixels. On by default.
- f73a825: DOCX lines set in a font that is not available now take that font's exact line height from its substitute, so document grid rows match Word more closely.
- 1656bef: A field whose code spans several paragraphs now keeps its code, code paragraphs and result when another part of the document is edited and saved, also in documents without paragraph ids.
- c9a261c: Editing next to text-wrapped floating objects in DOCX lays out faster, because layout after the edit stops once the following text is unchanged. Section grid changes beside such objects are respected.
- 94e792d: Reduces repeated work when updating selections, page objects, headers and footers while typing in long DOCX documents.
- 68d522e: DOCX lines that only slightly exceed a document grid row now take two rows, matching Word more closely.
- 4a44ebb: DOCX text in the HG Pop fonts now takes Yu Gothic's line height, which Word uses when those fonts are missing.
- 46434b2: Text composed with an input method is now typed into the document as it is composed, in the document's font, instead of drawn in an overlay. `insertText` takes an optional `replaceBefore`, the text to replace right before a collapsed caret.
- 1e67cb2: Adds `insertPageBreakAfter` to `validateEdits` and `applyEdits`, reusing the target paragraph when it has no inline content. The native Rust package refuses the step because it cannot save an inserted page break.
- 58aca69: In DOCX, a visible text list marker with greater ascent than the line content can lower the first baseline with automatic line spacing, and table cell heights now reflect the contextual paragraph spacing used for placement in more cases.
- 2423021: A tracked deletion over a locked content control no longer reports a revision id that the document does not contain.
- 99a3e9b: Saving after an edit now keeps cell and table margins written as `w:start` and `w:end`, so cells keep their padding, including in right-to-left tables.
- 5e930ba: Adds `exportPdf` to the native DOCX session, exporting selected laid-out pages as a PDF with warnings and embedded pictures.
- c4b3709: The native package now accepts WOFF2 faces in `register_measure_font`, `renderPng` fonts, and `exportDocxStructuredWithPages` layout fonts. The Python package accepts WOFF2 faces in `Document.register_font`.
- ea9805e: Displays cached values from nested DOCX fields in document text.
- 370925b: Typing in a document with many footnotes is faster: pages whose footnotes only follow their references along no longer redraw their footnote area, and keep their link back to each reference up to date.
- 5da49cf: Typing in a document with many footnotes or endnotes is faster: a key no longer measures every note again, only the notes whose text, number or width it changes.
- 1ccddd8: Typing in a document with footnotes is faster: the passes that make room for the notes on each page now continue from the previous keystroke's passes instead of laying out the whole document again each time.
- 44ff013: Accepting proposed edits through the agents tools reads only the paragraph each edit changes, which makes accepting edits in long DOCX documents several times faster.
- c14ee76: Keystrokes in long documents rebuild fewer page indexes for selection and paragraph geometry: pages whose text did not change, or only moved after the edit, keep their range index and caret stops between frames.
- 39905f3: In the opt-in Word look, tracked insertions and deletions use the author's listed color for words, rules, and tab leaders on screen and in PNG exports. The default look is unchanged.
- 1c277dc: A field whose result spans several paragraphs now keeps its end where it was when it closes in a table cell, or sits in a header, footer, footnote or endnote, after the document is saved.
- 5f07dd7: Keeps tables of contents and other fields that span paragraphs intact when their entries are edited, inserted or deleted before saving a DOCX file, so page numbers stay updatable in Word.
- 375547c: DOCX bold requests thicken glyph outlines when no bold face is available, without changing text layout. The editor keeps the same weight while typing.
- b3b8b9a: Pages with tall table cells split across pages draw faster: clipped cell content is now dropped in one pass instead of one item at a time. Output is unchanged.
- 3e83846: Document tables whose cells claim far more columns than the table declares no longer take seconds to lay out.
- b02cf6c: Improves Word compatibility for row heights and vertical text alignment in DOCX tables whose cells have different top or bottom margins.
- 1cfb642: Typing quickly in a document with pictures or page breaks is faster: once the screen catches up, each keystroke updates only the paragraph being typed in instead of the whole body.
- 15366f8: Typing in a table followed by a table that breaks over pages redraws less: pages the long table carries over keep their drawing when the keystroke left them as they were.
- d998c3d: Vijaya now lays out at Word's single-line pitch, about one em, instead of about a seventh taller.
- 1576799: Typing in a document with many tables relays it out faster: tables the keystroke did not change keep their measured copy instead of being copied again on every key.
- 684303d: DOCX text in Yu Gothic Light under its Japanese font name now uses that font's line height, as Word does.
- 26ff0b5: Yu Mincho, in every weight, now lays out at Word's line pitch, the same as Yu Gothic's, instead of about a sixth taller.
- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- 305d381: A font picked for Chinese, Japanese or Korean text in a document now stays after saving and reopening in Word, and Latin text keeps its East Asian font. Spreadsheet cells given a font no longer follow the theme font in Excel.
- 926fbd3: `fontPreflight` and `preloadPreflightWasm` are no longer marked experimental.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- 8475b31: The Linux GNU binaries load again on glibc 2.17 and newer on both supported architectures.
- b74719a: Uses the document's `w:defaultTabStop` value as the implicit tab grid interval instead of hardcoding 720 twips, falling back to 720 twips when absent or out of range.
- 59a9c66: Fullwidth punctuation (`！`, `（`, `）`, `，`, `：`, etc.) no longer receives extra East Asian auto-spacing beside Latin letters or digits; fullwidth letters and digits keep auto-spacing.
- 133a83b: DOCX text can now wrap after a hyphen between a non-space character and an ASCII digit, as in `1998-09-26`.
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

- 7db6627: Created-list saves no longer fail or write wrong packages for differently spelled relationships or numbering parts, keep ids clear of the document's, and write only definitions in use. The list ensure keeps levels and joins no neighbour's style list. New: `list_definition_keys_in_use`, `list_definition_keys_in_use_json`, `listDefinitionKeysInUse`.
- ccb79e9: Text inside `w:dir` and `w:bdo` is shown, found and kept on save and edit. TypeScript: runs and `ComplexField` carry optional `directionScopes`. Rust: `Run` and `ComplexField` gain public `direction_scopes` (struct literals and exhaustive patterns must add it); `DirectionScope` and `DirectionKind` are exported.
- 78f28c5: `applyEdits` text steps and new paragraphs accept `runs` with bold, italic, underline, strike, colour, highlight, size, font and superscript/subscript marks instead of plain `text`. Rust `EditOperation` and `ParagraphInput` gain a `runs` field.
- 2a1d763: Adds the `formatText` edit step (`set`, `clear` back to the styles, `onUnsupported`). The agents `format_text` tool gains strike, superscript/subscript, colour, highlight, size and font. `EditReceipt` literals must set `skipped`.
- ccb79e9: Unmodelled `w:` inline elements are kept on save. Parse warnings gain `DOCX_UNMODELED_INLINE` for kept ones holding text, such as tracked changes inside a hyperlink, which an edit of their paragraph still drops. Rust: `RawOp` gains `RawOp::SetRawMark`, so exhaustive matches must handle it.
- 09b46fc: Bullets and Numbering create a list of their kind or join the one directly above or below, put a selection on one list, and lay it out as saved. The engine gains `ensure_list_definition_after` and `paragraph_style_numbers`; `ensure_list_definition` also returns `listLevelIndents`; an engine without `ensureListDefinition` refuses `toggleList`.
- 57fa9d7: Screen reader page mirrors read a visible list bullet as a localised word, never its stored character. `DocAttrs` gains `listMarkerBullet` and `MirrorLabels` gains `bullet`; without either, a bullet stays hidden. Rust `DocAttrs` literals must set `list_marker_bullet`.
- b1a4b01: Screen reader page mirrors read list numbers and labels such as "3.2" or "Appendix 1", which were hidden. Bullets stay hidden. Rust `DocAttrs` literals must set `list_marker_numbered`.
- c9a8850: The native `EditSession` now also lays out, builds display frames, measures fonts, takes resident input, hit tests and reports update callbacks, and every WebAssembly engine function is exported with the same name and results.
- 590615b: The native DOCX engine can report its editing heap per thread. Counting is off by default; `startHeapCounting()` from `@betteroffice/docx/yrs` turns it on. Pressure events on native need a host memory budget.
- 905ef77: The raw `EditSession.renderPngTarget(displayListJson, targetJson, optionsJson)` rasterizes one laid-out page to PNG in the native engine, from the same display list the canvas paints, with the session's fonts. Oversized pages and missing fonts are refused with stable messages.
- e9fbbe6: `@betteroffice/docx-native` replaces its facade with `@betteroffice/docx`'s API and entry points, using native execution by default. Node.js, Bun and Deno imports need no WebAssembly initialization or assets. Replace `openDocument`, `Document` and `DocxDocument` with `parseDocx` and drop `DocumentStructure`, `EditReceipt`, `FontFace`, `ImageResource`, `LayoutResult`, `OpenDocumentOptions`, `RenderedPage` and `SaveDocumentOptions` imports.
- 129e1eb: A complex field held in one run keeps its cached result and instruction spacing when its paragraph is rewritten, also after seeding resolves its theme fonts. New: the parser's public `docx_parse::field_run_digest` and the engine's `field_run_digest`.
- c0e297a: The engine reads the text a laid-out page shows, built or not: `page_texts_json` returns each page's paragraphs, cut where the page cuts them, with heading levels, and the table rows the page places.
- a9897ef: DOCX PNG export tells onDiagnostic, once per page, which kinds of effect the engine does not draw (`effects-skipped`). The shared PNG diagnostic type gains that code, so a host with an exhaustive switch on the code gets a new case.
- 62605af: DOCX PNG export draws a placeholder for a picture it cannot draw instead of rejecting the page or leaving it blank; `onDiagnostic` reports each one and why. `strictPictures: true` keeps rejecting. Agent previews warn.
- e20cdb3: `YrsSession.renderPng({ page }, options?)` draws a page as PNG bytes with the editor's layout and painter, or natively with `@betteroffice/docx-native`. It rejects with `PngExportError` rather than paint a substitute font.
- 657aaea: A field spanning paragraphs no longer repeats the later paragraphs inside itself: its structured code and result carry `blockCount` (0: not tracked). Read those paragraphs from the story, not `blocks`. Rust code building `StructuredFieldContent` must add the new `block_count` member.
- ae6e7e1: Fixes collaborative documents that stopped laying out after an undo removed a table cell another collaborator's table still showed. That cell now reads as empty and refuses edits until the undo is redone or its row is deleted. Handle `EditError::CellHasNoStory` and `OpError::CellHasNoStory` in exhaustive matches.
- 6d8fb19: A table that crossing undos left unlayoutable is now skipped instead of breaking layout; table commands and saves refuse with a coded error until redo restores it or it is deleted. Both engines add `unavailable_tables_from`. Exhaustive matches must handle `OpError::TableUnavailable`.
- b2ea7f5: The docx and pptx native bindings use mimalloc as their memory allocator, through the default-on `mimalloc` cargo feature. DOCX save, edit and layout get faster and PPTX open and export faster, with a higher peak memory on some documents.
- cf72bb4: The native packages now export the full `@betteroffice/docx`, `@betteroffice/xlsx` and `@betteroffice/pptx` APIs as ES modules, and `require()` of them needs Node 20.19 or 22.12: `engines` now says so. `@betteroffice/agents`, which depends on them, requires Node 22.12.
- f78484e: Adds `prime_last_slice_cost` to the wasm and native DOCX edit sessions: what the last `prime_save_seed_states_slice` call charged against its byte budget, overshoot included, or 0 (committed-scan slices charge nothing). The docx worker sizes the next slice from it, growing at most twofold.

### Patch Changes

- 1282f77: Adds opt-in `set_language` edits for DOCX paragraphs, grep matches, styles and document defaults. Latin, East Asian and complex-script proofing language slots can be set or cleared independently while preserving other formatting. Rust `InlineFormatDelta` literals must set `language`.
- 9590d1e: Paragraph-relative shapes now move with an anchor paragraph whose first line overflows to the next page, instead of staying behind on the previous page.
- 232fe11: Text set in Simplified Arabic or Traditional Arabic now uses the line height Word uses for those fonts, so Arabic documents break pages closer to where Word breaks them.
- 27130ef: An autofit table whose explicit width is wider than the text area now keeps that width instead of being narrowed to the text area, matching Word. Percentage and automatic widths are unchanged.
- c3d6f21: Autofit tables with no table width keep their cells' stated widths when those widths and the column grid both exceed the text width, as Word does, instead of squeezing the columns and wrapping text that fits.
- c0ae1af: Formatting a paragraph mark inside a block content control, such as a form field, no longer rewrites the rest of the document on save: tracked changes, proofing marks, drawings and fields elsewhere are kept as they were.
- f9c8379: Typing in a body paragraph that directly follows a table or column break is faster: each keystroke now updates only that paragraph instead of the whole body.
- e1a414e: Documents whose XML parts start with a byte order mark and have bookmarks between paragraphs now save. Before, saving them failed with a malformed XML error.
- c2b9ac7: Tables inserted or pasted in the editor lay out with the cell margins of the document's table styles, as Word shows them once saved, so text wraps on screen where Word wraps it. Opened tables are unchanged.
- 675b859: Most typing in a table cell of a long document now lays out only that table instead of the whole body, and tables after the edit keep their measurements instead of being remeasured.
- 455254f: Native DOCX rendering no longer fails on pages with charts or comma-separated font names. Chart text naming a theme font now uses the document theme's font in every engine.
- fedbb82: Clear Formatting in the DOCX editor returns text to what its paragraph and table styles give, so headings stay bold. `formatText` clear `'all'` no longer changes a run's text direction. Paragraph patches gain an optional `inheritance` field. Rust `ParagraphPatchV1` literals must set `inheritance`.
- 3c1c056: Native DOCX page rendering is up to ten times faster on pages with clipped content. Pixel output is unchanged.
- 8ee77cd: A comment whose range sits inside a tracked change, a hyperlink or a content control no longer loses that range when another paragraph is edited and the save keeps the source paragraph. Deleting such a comment removes its markers.
- 54a0219: The DOCX engine holds list definitions the editor creates and writes them on save. Documents without one are unchanged. New in the edit crate: `ListKind`, `ListIdentity`, `CreatedListDefinition`, `resolve_list_identity`, `ensure_list_definition` and `created_list_definitions`.
- cd6e71d: Deleting a comment in the editor and saving no longer forces a rewrite of every part. Where the writer can patch the body, a comment inside one paragraph leaves the other paragraphs' source bytes unchanged. Comment and bookmark ids differing only by leading zeros match.
- 46c17cb: Documents whose styles declare empty document defaults lay out their unstyled paragraphs and table cells without paragraph spacing, as Word does, instead of with Word's 8 pt after and 1.08 line spacing.
- c13d981: A document whose last paragraph holds only a page break now starts its endnotes under the last line of text, as Word does, instead of on a new page.
- 33fcb87: Endnotes now follow the last body text, as in Word, and continue onto new pages under a continuation separator. Before, long endnotes pushed body text onto extra pages and were painted over it. Set new fields in `NoteAreaContract`, `NoteRegion`, `ReservedBlock` and `NoteLayoutItemContract` literals.
- f6946f9: Pictures in equal-width columns of a continuous section that keeps its side margins are placed as in earlier releases again, and an edit in the section before no longer moves them.
- a9b74ab: Preserves bookmarks inside complex field results when saving, including fields that span paragraphs in the document body or table cells.
- 363ceb2: One run holding two or more whole fields keeps its fields and the text between them on save while the field is unedited: `ComplexField` gains optional `sourceRunXml` and `sourceRunDigest` (`source_run_xml`, `source_run_digest` in the Rust struct; struct literals must add both).
- 0a4285c: Adds opt-in `fontPreflight`, returning DOCX font faces, script keys, and scan completeness without the editing engine. Its standalone module loads only when called or explicitly loaded with `preloadPreflightWasm`.
- c3c5294: Picture watermarks that Word also places in a footer are kept when the document is saved.
- c2281b5: Formatting selections spanning tables (select-all then bold) formats cell text. Paragraphs that would lose content on save stay unchanged. Edits and saves report which and why. Have `YrsSession` hosts and mocks return `YrsFormatReceipt` from `toggleMark`, `formatRange` and `clearFormatting`, and initialize new `S13ParagraphIds` and `S13SplicedPart` fields.
- fa2717d: Every engine now reads decimal numbers back exactly. Drawing groups whose scaled child coordinates have long decimals stay intact on save.
- 6a5dded: Word text watermarks now draw on the pages whose header carries them and no longer on a page whose header has none. Rust literals must set `HeaderFooter.watermark_box`, `HeaderFooterVariant.watermark` and `header_watermarks` on `HeaderFooterPayload` and `DocumentRegions`.
- 8e4260c: A DOCX table row marked hidden keeps its height when any paragraph mark in it is visible, as Word does, even if the paragraphs are empty. Only rows whose paragraph marks and runs are all hidden are left out.
- fc50a58: Unless hidden text is shown, DOCX rows marked `w:trPr/w:hidden` with entirely hidden content occupy no height and paint neither borders nor shading. Marked rows with visible content render. Fully hidden tables take no space. Cells retain document row numbers. Initialize new `TableRow` and `TableRowFormatting` fields.
- 869c704: An inline SmartArt stays in its paragraph's flow, between the text around it, instead of being laid out above the paragraph. Saving an edit after a page or column break that follows the diagram keeps the break after it.
- b756b5f: Runs whose character scale is 0, which Word draws at full width, now draw at full width instead of disappearing on canvas and failing the page natively. Other values outside 1 to 600 are ignored or held to 600.
- 773c633: Keeps bookmarks in table cells, content controls, headers, footers, notes, comments and text boxes on save, including after blocks are deleted, merged or moved. Obtain `XmlElement` from `parse_xml` and read retained bookmark markup from `bookmark_replay_xml`.
- 8efeef9: Keeps bookmarks inside field codes, such as the one Word writes for each legacy form field, and fields nested inside another field's code, on save.
- 51a1bbf: Keeps drawing groups and canvases on save in headers, footers and rewritten paragraphs. A group that matches its source apart from its frame and text-box text is written back from the source with those changes; any other edit writes it from the model as before.
- 30134ef: Keeps bookmarks that sit between table rows or between cells on save, including after rows or columns are inserted or deleted in an editing session. Rust literals must set `trailing_bookmarks` on `Table`, `leading_bookmarks` on `TableCell`, and both on `TableRow`.
- bf8880c: Keeps bookmarks inside the paragraphs of text boxes on save, including the copies Word stores for older versions.
- f777004: Keeps a text box on its own run on save when bookmarks, comment ranges or other markers come before it in the paragraph; such a text box was dropped or moved to another run.
- f31b62e: Keeps text boxes inside tracked insertions, deletions, hyperlinks and simple fields on save, with their text and revision marks.
- 002ac93: An open session now repaginates like a freshly opened one after edits next to a page break or to a continuous section's margins. `PageFlowGeometry` can no longer be built with a struct literal outside docx-layout.
- 3789492: A list marker larger than its hanging indent now starts at the hanging indent, as in Word, instead of further left.
- afcb67e: A DOCX list level override that sets no start value now keeps the start of the level it overrides, so its first label reads "A." or "3." instead of nothing or "0.".
- 10fbc38: DOCX numbered list levels without a start value now count from zero, as Word does, and a zero counter prints "0." instead of nothing.
- fa27c3c: DOCX lines measured with authoritative shaping now carry the glyphs measurement shaped them with, as `glyphRuns`, packed into one string per line. Rust `TypesetRow` literals must set `glyph_runs`.
- 464d5c6: Screen reader page mirrors read a chart as a figure holding its values as a table, series as column headers and categories as row headers, formatted like its data labels. A chart without cached values says it has no data. `ChartA11yAttrs` literals must set `data`.
- 59d467a: The accessible page text reads a line break inside a paragraph as a new line and a tab as a tab, so the words on either side no longer run together for screen readers. Rust `DocAttrs` literals must set `separator_before` and `separator_after`.
- 140c8fa: Screen reader page mirrors read the first column of a table with "Repeat as header row" rows and first-column formatting as row headers, and data cells name their row header. Column headers are unchanged. Rust literals must set `TableCellRef.is_row_header`, `TableCell.merge_continuation` and `TableBlock.first_column`.
- 29dc450: Text with Word's classic shadow draws it instead of an empty Word 2010 shadow, a Word 2010 shadow no longer adds a classic one and keeps its own settings, and a content control's data binding is no longer replaced by its Word 2013 copy.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- 452e0a9: Native DOCX PNG export paints rectangular and path gradient fills as a radial gradient, as the browser renderer does, instead of failing the page.
- 533fb57: The native DOCX engine now enforces the worker heap limit: a call past it fails with the same out-of-memory error as wasm, and its object refuses later calls. A limit turns heap counting on; without a limit or `startHeapCounting()`, counting costs nothing.
- dbcc3fd: Undo grouping reads JavaScript `Date.now`, as the wasm engine does, so edits group the same way on both engines, including under a mocked clock.
- 2dbba20: `@betteroffice/docx-native` installs the Latin, international and CJK font packs and reads each default face from disk on first use, so international and CJK text gets its bundled face with nothing fetched.
- 4520944: `install_panic_hook` now works and the package installs it on load: on macOS and Linux a Rust panic writes one `[docx-native] panic:` line to stderr, then Rust's default report. The thrown error is unchanged; calling it again does nothing.
- 56c2c6c: Native docx page PNGs draw SVG, EMF and WMF pictures. A picture the renderer still cannot draw rejects `renderPng` with the new `picture-unavailable` code instead of leaving it blank.
- ce686a8: Footnote and endnote reference marks in the document view now print the note's number, in its format and from its starting value, as the note area shows it, instead of its internal id, also while the per-revision accept/reject preview hides or shows a reference.
- fa08d5d: Ligatures such as fi require document opt-in, matching Word. Contextual alternates follow the document too. The caret and selection land between a ligature's letters, and selecting a field result covers all of it. Set new fields in `TextFormatting`, `RunFormatting`, `DocAttrs` and `DisplayTextContractMetadata` literals.
- 3a0020d: Typing in an empty paragraph that is followed by a column break and a page break no longer adds an extra page.
- ed0a3ce: DOCX Arabic, Syriac and Devanagari now paint the glyphs measurement shaped, so words join on screen, including words split across runs that differ only outside the complex-script font.
- 934104f: A table pasted from another document lays out with this document's Word compatibility mode, as Word shows it once saved, instead of the source document's, so it no longer shifts left by its cell margin.
- 22fc562: Clearing or changing character spacing, scaling, kerning or raised text, and clearing a theme font, no longer rebuilds the paragraph on save, so its hyperlinks, smart tags and drawings are kept as they were.
- 7796969: Typing next to a field whose begin, code, result and end all sit in one paragraph no longer rebuilds that paragraph on save, so its other content is kept as it was.
- 101fbe9: Documents with a picture beside text in equal-width columns of a continuous section lay out again instead of failing.
- 914dabc: DOCX PNG export names a picture whose part is missing by its relationship id, in `onDiagnostic` and in the `strictPictures` rejection, instead of leaving it unnamed. Display-list pictures carry it as `relationshipId`. Rust `ImageRun`, `ImageBlock` and `ImagePrimitive` literals must set `relationship_id`.
- 6d54917: Native page PNGs clip elliptical pictures and their borders to the ellipse, as the editor does, instead of drawing a rectangle.
- a2d41a8: Native page PNGs draw picture-filled shapes, stretched or tiled, with their outlines, as the editor does, instead of leaving the shape out.
- aa54bb8: Native page PNGs accept VML color names, and a list marker in the paragraph's default font no longer refuses the page with a missing font chain.
- 857b6ea: README corrections: headless editing is `createYrsSession` from the package's `yrs` entry and `session.openDocx`, not the unexported `EditSession`. In the docx README, `@betteroffice/fonts` comes with the package and only the CJK and international packs are optional.
- 94093ba: `parse_docx_s4` no longer fails on an unreadable relationships part other than the document's own. It reports a warning and leaves that part's references unresolved. Rust `S4Projection` literals must set `warnings`.
- 524652d: A page or column break that an edit moves to the start of the next paragraph is now saved there instead of being dropped, in paragraphs that start with a plain run.
- 55ef1d4: Saving an edited paragraph keeps a page break before, a text direction and a snap to grid setting that are explicitly switched off.
- 1a76823: Saving keeps the paragraphs beside a comment that ends at the start of a paragraph unchanged.
- cfdeb9e: Saving a document after an edit that changes many paragraphs, such as clearing formatting over the whole body, is much faster on large documents. Saved files are unchanged.
- 365b54f: The DOCX paragraph save plan now lists `touchedParts` sorted by part path, with each part's paragraph ordinals ascending, so the same edits give the same plan in every session. Saved files are unchanged.
- cda31aa: Saving a document records paragraph ids in linear time instead of comparing every saved id with every live paragraph. At 5 MiB this step drops from about 2.7 s to 63 ms on native and 4.9 s to 0.2 s on wasm; output is unchanged.
- a711586: When a DOCX is first loaded for editing, equal attribute keys and values share one allocation. Memory retained after open drops by 1 to 6% on large real documents (10% on a text-heavy synthetic 5 MiB file). Peak memory and saved bytes are unchanged.
- 84b271b: Opening a DOCX keeps equal embed keys and values in one shared allocation: retained memory after open falls 7.8 to 12.0% on the two largest public test documents and 29.2 to 30.5% on a 5 MiB synthetic document, native and wasm. Saved bytes are unchanged.
- 6f65928: Fixes comment and tracked-change ID reuse when reopening with the same `clientId` from a checkpoint containing the client's earlier comments and tracked changes.
- 3789492: Shapes, SmartArt and shape text now use the document theme's colours instead of the Office 2013 palette. Shape outlines and SmartArt text without their own colour use their style's line and font colours.
- 946f6f5: Picture fills in SmartArt now resolve against the diagram drawing's own relationships, so they draw instead of failing the page natively and falling back to a solid fill on canvas. Pass a media map or `None` before the context in `parse_smart_art_from_drawing`.
- 3789492: Each shape of a SmartArt diagram shows its own text, and shapes without text stay empty, instead of every shape repeating the last shape's text.
- 3789492: SmartArt text now sits in its own text box with Word's rotation, bullets, spacing and colour-scheme text colours. Shape fills, lines and shadows keep their transparency and size, line arrowheads draw, and more preset shapes render.
- 35a4fc2: Editing the first or last paragraph of a field that spans paragraphs, such as a table of contents, no longer saves the field without its end or with one end too many.
- 514e876: Story checksums use constant memory, so long documents no longer exhaust the WebAssembly engine's memory and stop the editor. Checksum values are unchanged.
- bbac3e7: Fixes collaborative table editing where splitting a cell again after a collaborator removed the previous split cell made the new cell invisible, and where redoing a shared table deletion left nested cells visible.
- 3056f24: Table row borders can be dragged to set a row's height in both docx editors. The height saves as an at-least `w:trHeight`, and a drag is one undo step. Adds `set_row_height` to the engine.
- c74b2b8: The docx editing engine is smaller to download.
- c2e450c: Text boxes take the document's default East Asian language, so Japanese and Korean text boxes draw with their own CJK face. A font used by several CJK scripts puts the document's own script first.
- c87ef90: Text boxes apply all package paragraph and character styles by default, including inherited fonts, colors, languages and spacing. Shared state preserves these styles across peers and payload edits without changing saved payloads. `font_preflight` includes styled text-box faces and inherited language scripts.
- 0bee43d: Text runs drawn without shaping carry the script faces their paragraph needs (`scripts`), so the native renderer requests the Japanese, Korean or Traditional Chinese face the browser path already chooses. Rust `TextRunPrimitive` literals must set `scripts`.
- 6f381d7: A line break or a comment anchor inside a tracked change was lost from the saved file when its paragraph was edited.
- d55af86: A footnote or endnote reference lost its revision when its paragraph was edited: a deleted reference came back as live. It now keeps its revision, formatting beside it is usually saved, and one suggested for deletion inside a field result stays in the file.
- 0f9f39e: In DOCX, the mark after a tracked inserted or deleted paragraph is drawn from the document's own default-family face when the document uses it and that face is loaded whole, and by the browser otherwise.
- 675b859: After each keystroke in a long document, tracked changes are read again only for the parts of the document the edit changed, and content controls and page headings are rebuilt only when something they depend on changed.
- 16316e4: Typing in a document body no longer briefly shows a line with its characters shifted.
- c0fc51b: Text of grouped shapes inside table cells with vertical text is visible again instead of being clipped away.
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
- 8a17027: PNG export on the native engine can reduce memory retained by the exporting session.
- 4687b6f: `require()` of the native packages from CommonJS resolves, as it does for the WebAssembly packages: every export gains a `default` condition beside `import`. Before, it failed with `ERR_PACKAGE_PATH_NOT_EXPORTED`. Loading an ES module by `require()` needs Node 20.19+ or 22.12+.
- a121ec6: Native engine classes now have `[Symbol.dispose]`, the same function as `free()`, as on the wasm packages, so `using` declarations release them at scope exit.
- 9e9309a: Each worker loads as one file.
- 6378188: Worker sessions now run on Node.js >= 20.16 / 22.3 through `worker_threads`, keeping the process alive until disposed. DOCX worker editing needs `OffscreenCanvas` and fails with a clear error without it (Node.js, Bun, Deno); open, read and save still work.
- d56440d: In Safari and WebKit, apps that bundle the editors with ES module workers (Vite `worker.format: 'es'`) could run a worker twice and fail on its first command. Each worker entry now loads its code once.
- f1e7906: Adds experimental `fontPreflight` and `preloadPreflightWasm` for the active slide and the opening sheet, without opening the editing engine. DOCX `fontPreflight` answers now follow the engine for notes, the main part, numbering, theme script fonts, style defaults and table columns.
- 76bb148: Native slide and page PNGs draw a PNG picture that ends without its closing chunk, as browsers do, instead of skipping it.
- d1166bc: `Presentation::save` in Rust and `Presentation.save` in Python succeed after slides are deleted and prepare fonts for added slides. DOCX layout limits a section's column count to what Word supports, so a very large count no longer stalls `Document::layout`.
- 7cf70f8: Worker entries no longer import the module that constructs their own worker, so Next.js (Turbopack) production builds of apps that use `./worker` finish instead of hanging.
- 55c25ba: Worker files and main-thread entries import no private `#` specifiers, so worker sessions open from a CDN or with an import map, without a bundler. On Node.js, a worker thread that fails to start now fails the session instead of throwing synchronously.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- 1175683: TIFF pictures whose decoded size their dimensions don't bound, such as JPEG-compressed ones, are no longer decoded, keeping memory use predictable. Adds `tiff_bounded_pixels`. DOCX opens charge a per-document TIFF pixel budget. VSDX rendering skips TIFF pictures.
- f2df1e8: Collaboration updates with invalid UTF-8 text or oversized length prefixes are refused with an error instead of being applied. The macOS app now builds the same yrs as every other target.
- 6d79fc5: Undo tracking no longer slows with the number of stories, so large deletions and clears in documents with many table cells stay fast. Published Rust crates get this once yrs ships it.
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
