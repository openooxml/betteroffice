# @betteroffice/docx

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- 1d08c9d: `setCellTextFormat` (`set_cell_text_format` in `betteroffice-docx-edit`) now merges the sides of `margins` into each cell's own margins instead of replacing them. Send `null` for a side to remove it.
- 66642d1: **New:** The `cellTextDirection` table action and `textDirection` in the cells of the `setTableProperties` command turn the text of the selected table cells to read upwards or downwards, or back to horizontal.
- 2d80a0c: `YrsSession.clearCellSelection()` drops the table selection, as `ResidentEngineSession` offers it.
- a2fe4a4: `compareDocx` and `compare_docx` now list the fonts of both files in the redline by default.
- d9fd3e1: `compareDocx` and `compare_docx` now track whole body paragraphs by default. Paragraph moves and replacements appear as deletions and insertions in `changes`.
- 408bbec: The type `FieldInlineContent` also names `TrackedRunChange`: the result of a field can hold suggested edits.
- c2f058e: **New:** The `insertFootnote` and `deleteFootnote` commands of the worker-based DOCX editor add a footnote at the caret and delete one. A footnote whose number is deleted from the text is left out when saving.
- d3a0a60: `openPart`, `ensurePart` and `removePart` name a header or footer by section and variant, without a page. When one person edits, adding a first-page one also sets that page apart. For even pages they answer `inactive-variant` while the document does not set them apart.
- c96829b: **New:** The `insertEquation` command puts an Office Math (OMML) equation at the caret or in place of the selection, inline or as a display equation. OMML that is not valid is refused. **Breaking:** `LocaleStrings` gains the required key `commands.insertEquation`.
- dd85edc: **Breaking:** Writes into the locked contents of a content control are refused with `locked-target` (`EditError` in Python, `PROTECTED_CONTENT` for agents). Formatting a larger selection changes its open text and counts the locked paragraphs in `keptUnchanged`.
- 0d28c39: **Breaking:** Calls that change a table in a content control with locked contents return an error, and Tab in its last cell adds no row.
- 1ccd113: Alignment, style, lists, indents and line spacing reach table cells and content controls in a selection.
- e181b5d: PDFs of Word documents carry their structure: headings, paragraphs, tables, pictures with their descriptions and links, in reading order. `tagged: false` (`tagged=False` in Python) leaves this out. The warning `alt_text_missing` names the page of each picture without alternative text.
- 1c5da93: "Replace All" in the DOCX editor replaces up to 10,000 matches at once, as one undo step, and goes through tracked changes as Word does. The dialog counts the matches in locked text, which stay as they are. **Breaking:** `LocaleStrings` gains one required key.
- 20fff4e: **New:** The `insertShape` command puts a shape, line or text box in a Word document. `setShape` changes the size, position, wrapping, fill and outline of an existing one, and `readShape` on the editor ref reads them. New shapes work in shared documents too.
- 658777c: Small capitals in DOCX documents are drawn in the font of the page and at their own size, on screen, in PDFs and in page images. Apps that paint glyph runs themselves take `smallCapsScale` percent of `size` where it is set.
- ccd7915: While tracking changes, the DOCX editor can now delete a table as a suggestion that marks every row as deleted.
- b3d669e: "Auto-fit to contents" in the table menu now fits the columns of the current table to what its cells hold, within the text width, and saves automatic table and cell widths.
- 1d08c9d: In the worker-based DOCX editor, the table menu now sets the vertical alignment and no-wrap of all selected cells, and Table Properties sets each of their margins; `setTableProperties` takes them as `cells`. Turning no-wrap off also overrides the table style, and saved files keep it.
- eee9272: The table border menu of the worker-based DOCX editor now draws and removes diagonal lines in cells, and `setCellBorders` takes `tl2br` and `tr2bl`. **Breaking:** `LocaleStrings` gains two required keys under `table.borders`.
- 278199b: **New:** `setTableHeaderRows` and the `toggleHeaderRow` table action repeat a table's first rows at the top of every page it runs onto. Both editors enable the menu item that was greyed out before. Table commands of the worker-based editor respect content controls that lock their contents.
- b51253f: In the worker-based DOCX editor, Table Properties now sets a table's indent from the left margin and its title and description for screen readers. `setTableProperties` takes them as `indent`, `caption` and `description`. **Breaking:** `LocaleStrings` gains four required keys.
- 3e92853: In the DOCX editor, clicking beside a table row or on its top border now selects the row or column; dragging selects several. The table menu selects them too, and `selectTableCells` takes an optional `cells` range. **Breaking:** `LocaleStrings` gains two required keys under `table`.
- 79d50c5: Table rows take an exact, minimum or automatic height and can stay on one page, and columns take a width in Table Properties. Rows and columns can also be made equal. `tableAction` adds `rowCantSplit`, `columnWidth` and `distributeRows`. **Breaking:** `LocaleStrings` gains seven required keys.
- d1be6dc: The table menu sorts rows by the current column, and a dialog by up to three columns as text, numbers or dates (`tableAction` types `sortTable` and `openTableSort`). **Breaking:** `LocaleStrings` gains required keys for the menu, the dialog and refused sorts.
- 7928d55: **Breaking:** A deletion over a content control that is locked against deletion is refused whole with `locked-target`, as in Word, at every depth and for table rows, columns and tables. The text around it is kept.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.

### Patch Changes

- 1c01768: Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
- 3bfc577: Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
- 8a0e5ca: A page break beside words stays in the saved file when you accept the suggestion that inserted it, or reject the one that deleted it.
- 5bb1fa6: Moving the caret up and down with the keyboard is faster on pages with much content, such as many tracked changes. The page is no longer handed to the engine twice for every key.
- c4ba5de: A page or column break keeps its place when you edit beside it, also in a line that holds a line break, a tab, a field or a special hyphen.
- fe917a3: In the editor and when saved with `saveYrsDocx`, a page or column break inside a line of the main text stays between the same words when you edit, split or join that line, and a deleted one stays deleted, also in shared documents.
- 93032a0: Accepting a deletion or rejecting an insertion in a document you work on alone now also takes the page break or column break inside it.
- 0778e57: A page break beside words or comment marks in a suggested insertion or deletion is no longer lost, or moved out of its change, when you edit the document and save it.
- 6089395: A page number, reference or link that holds a tracked change keeps it in its field when somebody types in the same line.
- 93032a0: Words that somebody suggested to insert or delete inside a link are shown and kept when you work on a document alone in the editor.
- 5a77a37: Text that a colleague types right behind a word you have selected stays when you delete, replace or format the selection.
- c39dade: EndNote citations keep their data when a table of contents begins in their line.
- f03ce76: EndNote citations in DOCX paragraphs you do not edit now keep their data when you save, also after you accept or reject a change. The save report names `w:fldData` too.
- b1409bd: EndNote citations keep their data in lines you edit, split, join or accept changes in, also beside citations that read the same.
- 829de23: EndNote citations keep their data in lines you edit in a shared document, also when somebody who joined it saves.
- 3425875: Multi-column DOCX sections now fill columns in order on the last page. A continuous section break still balances the columns above it when the section fits on one page.
- afecfac: A comment, a bookmark or a picture in a content control that holds text alone, such as the title of a cover page, is saved around the control, and so is a link on all of its text.
- 1533958: A comment that starts or ends between two paragraphs keeps its place when a table is edited: a cell shaded, merged or split, a row or column resized, added or deleted, or a table in or behind the comment deleted.
- d8a1238: Word documents with many comments save faster.
- d4cd98a: When a font is missing, DOCX layout and rendering use the alternate names in the document's font table, then Calibri or Cambria for condensed faces. Supplied faces and metric-compatible stand-ins stay, and Aptos Narrow uses a supplied Calibri.
- e94e939: A table of contents stays one list in the saved file when somebody adds a line above its first entry or a table inside it, so Word updates it in place.
- e622b3b: In the DOCX editor and with `saveYrsDocx`, page and column breaks of a content control are saved like those of the text: a deleted one is gone from the file, the others stay between their words when lines beside them are edited, joined or split.
- 546e582: Ctrl+X right behind another key cuts the chosen words, and what is typed or clicked behind it stays in order. Undo takes the cut back as one step.
- d3b39bd: A cross-reference, caption number or page number inserted with Track Changes stays a field when the insertion is accepted, and in most cases when words beside it or letters of it are deleted.
- 907e120: Accepting or rejecting a suggestion in a DOCX line with a field, and typing in a line with a comment, no longer rewrites the rest of the text: other lines keep hidden data such as smart tags.
- a26b5f1: Screen readers announce a DOCX checkbox as read-only only when its content is locked, not when its content control is merely protected against deletion.
- ef44bc3: When somebody deletes a comment and changes the margins or the page size, the mark of the deleted comment no longer comes back in a later save.
- 5c8cc04: Ctrl+Home and Ctrl+End go from a table cell or a content control to the start and the end of the document, and in a header, footer or note to its own edges.
- cea5a3e: Word documents save with less work, and the engine that edits them is smaller to download.
- 64cdc97: The Word editor keeps each drawn page in memory once instead of twice. Clicks, arrow keys and typing among many tracked changes take less work.
- aad29c6: The DOCX editing engine for browsers is smaller.
- f1b3255: The DOCX engine files for browsers, for editing and for reading, are smaller.
- 5651bc9: The browser engine of the Word editor is 155 KB smaller to unpack.
- ab784db: The DOCX engine files for browsers are smaller.
- 495d718: The browser engine of the Word editor and the module that reads documents are each 0.9 MB smaller to unpack and at least 0.2 MB smaller as a compressed download.
- 81fea7f: In a Word document that everybody may edit, joining a line with the last line of a section keeps the section's page size, margins, headers and page numbers. When you work alone, Enter in that line of text keeps one section break, at its end.
- d16a1c3: Different odd and even pages are saved in the document's settings, where Word reads them, instead of inside a section.
- 7779ceb: The card of a tracked field shows exactly what the field shows, also with hidden text, content controls and thousands of fields inside it.
- 65f6560: When you type in a line of a shared document, the saved file keeps more of the links and fields inside its tracked changes.
- b5724b9: A passage that only some people may edit keeps the words typed inside its line when a column is added to a table, and an untouched one stays when a table is edited beside a comment that ends between two paragraphs.
- 9e02129: Closing Find can now select the words it shows even when something you typed right before has moved them.
- d1e3220: A first-line or hanging indent you set is saved in a line that has an open formatting suggestion or a list turned off.
- efe24c2: In Word tables, turned text no longer widens an automatic column by its length, also after "Auto-fit to contents". A table inside a turned cell is fitted along the height of its row.
- ca470d6: Opening a large DOCX document usually needs less memory for a moment: the header is put in front of the finished page data in the same buffer where there is room.
- e786f9c: Scrolling a long Word document is faster in the browser.
- 96c7619: Adding an item to a repeating section with a group of shapes gives the copied group a drawing number of its own when the document is saved, so both groups keep their texts when the file is changed again.
- 9e44c3f: A group of shapes keeps its texts when one of its text boxes holds only a content control, only a table or nothing, and a change such as a new table column writes the text of the document anew.
- d3a0a60: In documents that keep their section breaks and whose text goes on after the last one, files that a server saves with `saveYrsDocx` have the headers and footers people added to any section, without those they removed. Agents comment after a removal too.
- d3a0a60: In documents that keep their section breaks and whose text goes on after the last one, the first header or footer added to an earlier section is saved, also after its margins changed. Removing one takes its part, relationship and references out.
- ae499eb: Parts of a line that a document does not show, such as a change inside a tracked link, stay in the file when Enter follows in that line and the last line of the document holds a page or column break.
- a2aa83b: Only the visible watermarks of DOCX headers are painted: hidden ones stay hidden, and WordArt in a letterhead is not taken for a watermark.
- be783c3: The toolbar of the worker-based DOCX editor shows the document's font and size while the caret is in a table inserted there, and the paragraph's font while it is after a field.
- 2bdbce0: Equations, fields and words in tracked changes stay beside the words of a line joined to another one. A table of contents put in with Track Changes on stays one when somebody else's word in its first or last entry is accepted.
- 0ce845f: Saving a Word document keeps a plain text box that was not edited as the file had it, with the copy for older apps, also beside comments, footnotes, suggestions or nested tables. A repeated text box gets its own drawing number.
- 9289fbe: Keys, clicks and pastes right after a picture was dropped on locked words do what they do without the drop, and the picture stays.
- 2bda57c: A pasted table with tracked cells is drawn with its marks. **Breaking:** In `betteroffice-docx-layout`, revision marks, `modern_effects`, `inline_sdt_widget` and `leader_glyphs` are structs, the marks, widgets and leaders refuse malformed input, and `SdtGroup::properties` is gone.
- 54f9a22: When you delete a line with an EndNote citation, the save checks whose data belongs to a citation in the line beside it that reads the same.
- 94cf25c: The end of a line right before a suggested table or content control stays in place when you type, paste or press Delete over it from within the line, and text typed over a suggested table goes to the line behind it.
- 2280b7d: A suggested change of a whole line, such as its style, alignment, indent, list or spacing, or an inserted or deleted line break, has a card beside the line. The card names the change, and it can be accepted or rejected there.
- eef3b27: Adding a line break or a picture to a contents entry, or formatting a line with a page number, leaves the other lines of the file as they were. Typing into text just formatted keeps smart tags and bookmarks in its line.
- 421d182: What a style gives a paragraph stays with the style when the file is saved: spacing, alignment, borders, shading and more, everything but its indents, also in lists, table cells and content controls. Change the style, and the paragraph follows.
- 84f1c7a: In left-to-right DOCX paragraphs, list numbers that follow Hebrew or Arabic letters now appear to their right, as in Word.
- 741ce58: The accessible page sets `aria-readonly` for a locked content control only on roles that allow it.
- cf9636f: In a protected document, the words beside a passage that everyone may edit stay locked when you type, delete, format or break a line there and save it, and the passage keeps all of its own words.
- 801db99: Tracked rows of a table that stands alone in a content control now appear in the list of changes with every other change of the document. Accept all takes them with the text in their cells, and the worker-based editor goes to the row.
- f9a93f9: Bullets, numbering and indents over thousands of lines are applied in one piece, in the time of one change.
- 7e91421: Bold, color and other formatting of header text beside a picture watermark is saved with the document, and the picture keeps its place in the line.
- 41f1a6a: What a tracked change holds beside its text stays in the file of a shared document however many lines are typed or pasted into it.
- fb95a17: When the document worker is lost, the editor also brings back a footnote or table put in behind a link with a suggested change, together with everything done after it.
- c7fb6d4: A comment that ends in a table cell under a merged one keeps its place and its length when its first line is edited.
- f7afca3: A table column now makes room for a fixed-width table inside one of its cells, and an inner table wider than its cell narrows to fit.
- 511cd1b: A new web link on suggested text or in the result of a field in a DOCX file keeps its address when the document is saved.
- eb406ec: The number of a footnote or endnote keeps its style and other formatting in the file when its line or the whole text is written anew, as after a picture is put in.
- ab205d5: The DOCX browser engine is smaller, and the error text for an unreadable layout value now reads like the one for the same mistake in JSON.
- 7cd9dac: The browser engine of the Word editor is 190 KB smaller to unpack and 45 KB smaller as a compressed download.
- 43fcb87: Accepting or rejecting a change with a linked or nested field keeps the smart tags of the other lines in more documents, also where the last line holds a page break.
- 2f7a0a6: A footnote or endnote with a mark of its own, such as a star, has no number beside it in the file when its line or the whole text is written anew.
- 6b8943f: When a program sets page sizes or adds section breaks in earlier sections with `applyEdits`, the editor's own pages and `exportStructuredWithPages` show them. In a document with a text watermark, the blank page before an even or odd section stays blank.
- eee9272: Diagonal lines in DOCX table cells are now painted, and saving keeps them when the borders or shading of the cell change. **Breaking:** `CellBorders` in `betteroffice-docx-layout` gains two public fields.
- 92c21ed: Paragraphs that set contextual spacing or leave out line numbers are written with their settings in the order of the Word file format.
- 79c13f3: Add headers and footers, footnotes and watermarks after a program or another person's app changed the page setup.
- 5246b05: In a protected document, a passage that everyone may edit keeps its first and last word when a line is split in two with Enter.
- f371e0f: In a protected document, a passage that everyone may edit stays in its place when its line also holds an emoji, ruby text or a control in a link, or an emoji or ruby text in a tracked change.
- ddc5c8c: In a protected document, a passage that everyone may edit keeps its place beside an equation in a tracked change also in a table cell, header or footnote where lines were added.
- 534ff6d: Passages that only some people may edit now stay in a table with merged cells when a row of a table inside it is deleted.
- 629a13b: In protected documents, the passages that may be edited keep their place when lines are joined.
- 8b3289d: In a protected document, the words beside a passage that everyone may edit stay locked when you edit a line that also holds an equation, a field or a link in a tracked change.
- 1bb3ff5: After a picture is put or text is pasted into selected table cells, Backspace and Delete act at the caret, as after typed text.
- 5ecb013: A picture watermark stays in the saved file, as Word drew it, when you edit its line of the header.
- a8809b2: Typing beside pictures in a Word document does less work after every letter.
- 18aa759: The small engine that answers clicks and the caret in Word documents is less than half its size: 0.4 MB smaller to unpack and 0.1 MB smaller as a compressed download.
- 99abe8b: The documentation of `deleteRange`, `replaceRange` and `formatRange` says how offsets count a table or block content control right before a paragraph.
- 0bb3194: `applyRawOps` keeps an emoji whole: a place between its two halves moves behind it, and a range takes all of it.
- 338ef1f: In a document that several people edit at once, a table, a page break or a content control always stands in front of the text of its line.
- ad0003d: The page number or date of a last line you rejected stays out of the saved file when you press Enter in that line afterwards.
- b84fbf6: When you reject a suggested last line in a shared document, or accept its deletion, the saved file leaves out the page number or date in it as well.
- 21a2ebd: When a DOCX line with a page number, a date or a cross-reference is removed, by a decision or by deleting it, more saves take out just that line and leave the section ends, bookmarks and comments of the others as they are.
- 81dfced: A reply to a comment keeps its place in the text of the saved Word file when its line was edited before the same save.
- 90fe522: Accept and reject in the toolbar decide the selected tracked change, and only that one. In the worker-based editor they then go on to the next, as Word does. Next and previous stop at every change.
- dee9ac0: In shared documents, accepting or rejecting a tracked change, and going to the next or previous one, works while others type. A change somebody has just typed into is refused with a notice until the new words show; apps get `target-changed`.
- 225a12c: Inside DOCX fields, page numbers and dates now keep their digits in reading order. Numbers also appear on the correct side of Hebrew and Arabic text within the same field.
- 11f6386: A document that ends with a table can be saved after somebody typed in the empty line behind the table, or pressed Enter there, and took it back.
- b29bc73: Saving a document with edits in thousands of table cells takes seconds, also with passages that only some people may edit.
- fd1dda6: After a header, footer or note was added or the page setup changed, saves now start from the opened file too, as they do after typing.
- 17b885b: In a document with text boxes, Enter or pasted lines in front of a picture, a field, an equation or a content control in the last line of a section show a notice and leave the line as it is.
- b135777: In a document with text boxes, a page break in front of a picture, a field, an equation or a content control in the last line of a section shows a notice and leaves the line as it is.
- b48497d: After a change of margins or page size in the editor, sections that take over the header or footer of the section before keep doing so in the saved file.
- 0ef9a11: `attemptSelectiveSave` now returns `null`, so that the document is written in full, when the file does not declare a name the edited paragraph needs, for example for a picture. Before, the saved file could be invalid. `compareDocx` returns `ok: false` with a `serialization-failed` diagnostic there.
- 421d182: Paragraph settings you change are in the saved file: keep with next and keep lines together turned on or off, borders, shading, outline level, line numbers and hyphenation, also beside an open formatting suggestion.
- ee8dbf7: When a table row continues on the next page, the text of an exported PDF no longer holds the line at the page break on both pages.
- 80c9cc6: Tables show their left and right lines also when a file names them "start" and "end", as Strict Open XML files do, and a save keeps these lines when a cell's look changes.
- a5eb6fa: Files that Word saved as "Strict Open XML Document" show their headers, footers and charts, and a chart in such a file is no longer replaced by an empty picture when the file is saved.
- aab1c70: Files that Word saved as "Strict Open XML Document" show the line spacing, indents, tabs and column widths the file gives. These measures carry a unit there, such as 12.95pt, and a save after any edit no longer shrinks them to a twentieth.
- 69cd4b3: Text boxes in files that Word saved as "Strict Open XML Document" keep their text when the file is saved.
- 1d05ae1: An equation inside somebody's tracked change stays with the words around it when the change is decided and the line is then suggested for deletion: rejecting that brings it back, accepting takes it away.
- f78bf73: A suggested Enter leaves the change another person suggested on the end of the paragraph where it is, also when the Enter is accepted or rejected.
- 5645dee: An equation you suggest deleting stays in the saved file as a suggested deletion, as in Word. Whoever opens the file can accept or reject it.
- 9ef6d6e: When somebody changes the margins or the page setup and saves again, a footnote or endnote that was added as a suggestion keeps its number in the saved file.
- 7760c66: DOCX text after a right, center or decimal tab stop at or past the edge of the text stays on its line and ends at that edge, as in Word. Page numbers after a tab in headers and footers keep their place on every page.
- b84fb92: The borders of a table that ends its content control can be dragged like those of any other table.
- 06f7235: Cells merged over whole table rows stay merged after saving and opening the document again.
- 75edc50: Table rows sort as in Word: empty cells come first when ascending, accented letters after the plain one. With "Automatic", a column of mostly dates that holds something else is refused with a reason, unless its dates begin with the year.
- 28946a2: Inserting or deleting a column in a DOCX table with a fixed total width now changes that total with it, as Word does, so the other columns keep their width. A column width set in a merged cell applies to each of its columns.
- 6c4d5d7: Text boxes in suggestions, moves and links of Word documents are shown. A numbered line with a text box in it counts once, so the numbers after it are right.
- e7f8515: A content control that holds text alone, such as plain text, a date, a choice or a check box, is saved as one paragraph, with a line break where a new line starts.
- 4d5527e: `structureDropped` covers the marks of passages that only some people may edit.
- 6ba9d30: The card of a tracked change, and the list of revisions, show the words of a link, a cross-reference or a page number in it.
- 93032a0: A link, page number or other field inside a tracked insertion, deletion or move is shown and kept when you work on a document alone in the editor, also when the change is accepted or rejected.
- 9b1d667: A table of contents that Word put in with Track Changes on stays one in the saved file when somebody types in one of its entries.
- e0c8b11: Page numbers, references, dates, caption numbers and links that Word put in with Track Changes on stay fields in the saved file when somebody edits their line or types in what they show.
- 60e88d5: In table cells with turned text, a click puts the caret at the letter under the pointer. The caret and the selection follow the turned lines, and the up and down keys move between them.
- 25eb5eb: The text of a plain-text content control inside a line is typed in a field that a click on it opens.
- 9336b69: What is clicked and typed right after a key, a format or a paste that a content control's lock refuses stays in the document.
- 6e16d04: Saving a DOCX after typing beside a field, in a paragraph with a simple field, or a character that repeats its neighbour now rewrites only that text. The rest of the paragraph keeps its source, including field data and formatting the editor does not know.
- 75111af: After an Undo in a shared document with a comment that starts or ends at an emoji, everybody and the stored document keep every letter in its place. Undo after joined lines gives the lines their settings back for everybody.
- 3a1cfa4: In shared Word documents, a comment stays on its words for everybody when their deletion is undone.
- 8ed0e8a: In shared Word documents, undoing joined lines keeps their settings for everybody even when Redo was pressed in between with nothing to redo.
- 94daab8: In Word documents, undoing after Delete was held over several line ends gives each line back with its heading, alignment and spacing for everybody in the document. Each Undo brings back one line.
- dccf890: In shared Word documents, Redo after two people have worked on the same line keeps one document for everybody.
- 58660e2: In a document without editing restrictions, an equation in a link stays in the file when its line is edited, and for one person alone also an equation or deletion inside another tracked change, until the changes beside it are decided.
- 63ed97e: Edits keep emoji, ruby text and content controls in links, and equations, links, controls and bookmarks in simple fields, also in another line that has a comment.
- fd1dda6: After page setup, saving takes headers, footers, footnotes and endnotes from the file, with their watermarks and page numbers. Created lists keep their numbers from one save to the next.
- fd1dda6: After a header, footer, watermark or columns came in, saving now takes unedited lines of the text from the file, as it does after typing. Tracked moves keep both their marks.
- fd1dda6: Adding a text watermark puts one line for the mark into a header and takes the header itself from the file.
- 72d92f0: A Word header is saved with its text watermark once, as the file draws it, after you type in the header and with `repackDocx` and `createDocx`. Changing or removing a watermark made with Word's Watermark command replaces or removes that drawing.
- b7ab263: Equations, fields and words that stand in tracked changes stay in the body, headers and notes when you add a footer, a section or other margins and save, also when you save again.
- b0b19ef: Equations, fields and words that stand in tracked changes also stay in documents from programs that give their paragraphs no IDs, when a save writes the whole file.
- 2253c20: Typing in one line of a Word document with EndNote citations leaves the other lines as Word wrote them.
- 1afd085: A tracked equation from Word is in the list of changes, and accepting or rejecting it decides it.
- f28957c: Words typed at the end of a line that closes with a page break stay in front of that break in the saved file.
- 418f9ec: A new picture, link, comment or note in a document gets a number that nothing else in it names, so each link leads to its own part. A picture is never written with a link to anything but a picture.
- 833a9fd: Equations written with italic mathematical letters, as Word and Excel store them, now show those letters where no installed font has them.
- 06f7235: In tables with cells merged downwards, a new column width, row height or cell color no longer makes the saved file replace the lower cells' own borders and settings with the upper cell's. A bottom line under a merged cell stays, for example.
- df13414: A new table takes the document's Table Grid style where it has a plain one, as new blank documents now do, so its cells get the margins and single line spacing of that style instead of tall rows with text against the border.
- 1926fdb: In DOCX files, Hebrew vowel points now sit under their letters and stacked accents above them, as in Word.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- 418f9ec: Documents save new pictures in content controls and new pictures that are links, in the text, tables, headers and notes, also where the main part has another name. A picture with only a web address is left out and named in the save's report.
- 418f9ec: Documents save with a picture however its `data:` address is written: in capitals, with parameters or percent signs, or without base64 padding. One without readable bytes is left out and named in the save's report.
- 90af3d1: Saving after a column, merge, split, width, table property, row order or table deletion change now rewrites only that table. Editable ranges, custom XML and revision ids elsewhere in the part keep their source bytes.
- 231ef26: A DOCX save keeps XML comments, processing instructions and elements of other namespaces, also in an edited paragraph, and reports the ones it can't keep. Unedited paragraphs beside them stay byte for byte. The text of a CDATA section is read as text.
- e9d55b3: Word documents whose styles, lists, theme, settings, notes or comments are stored under other part names open with all of them. An edited document is saved with the names Word uses.
- Updated dependencies [d4cd98a]
- Updated dependencies [4ccbf86]
  - @betteroffice/fonts@0.7.0

## 0.8.1

### Patch Changes

- d2a0bfd: Text formatted as capitals in DOCX documents is drawn in the same font as the rest of the page. On computers without the document's font, such as Calibri, its letters no longer run into each other. Text set to no outline no longer gets one.
- 67bc0a0: A field whose code runs over several paragraphs, such as an IF field, keeps that code when another edit makes the save write the whole document text again.
- 098ceb6: The first bold or italic text in a DOCX file no longer throws the line out of place while its font loads. Text typed with bold or italic already on now loads that font too.
- 37a375e: Suggested edits in the first line of a table of contents or another field over several paragraphs, and inside a citation or cross-reference that is a link, are no longer lost on saving.
- 451a8d0: Typing in a paragraph, above all one with tracked changes, no longer drops settings the editor does not know, such as hanging punctuation, East Asian line breaking and the height of letters in a line. The second half after Enter still goes without them.
- 2e3a28b: Deleting the end of a line ahead of a suggested or struck page or column break leaves the line as it is, as ahead of any other break. It no longer stops the editor.
- c7d8208: Text typed at the start of a paragraph behind a table, a page or column break or a content control takes the formatting of that paragraph.
- aa71ffd: When somebody changes margins or page size in the editor, a new picture is now in every later save too, not only in the first. This covers pictures in the text, table cells, headers, footers and notes, in the editor as it runs by default.
- 0d9e677: A save no longer fails when an edit stands between emoji, for example after the first of two emoji with different formatting was deleted, or after typing in a paragraph with an emoji beside a page break.
- 33ab437: `saveYrsDocx` keeps a header or footer that somebody added to the last section of a shared document; its text was lost.
- 0bb29d8: In shared documents, accepting or rejecting a suggestion while somebody still writes in it no longer turns the rest of the document into part of that suggestion. What was written meanwhile, and the piece behind it, can stay suggested until somebody decides it.
- 33ab437: A picture put into a table cell is in every file `saveYrsDocx` writes in a session, not only in the first.
- d1cea51: Selection highlights, row resize handles and the insert row button now line up with the rows of a table whose top borders differ in width. One cell with a thicker top border used to move them all up by a row.
- 67bc0a0: Text typed behind a table or content control that ends the document is saved there, no longer inside its last cell or inside the control.
- cb6652d: Typing before a shape, text box or chart in a DOCX document no longer draws all pages again when a program asks for all of them. After typing in a hidden paragraph, a click on an earlier page lands in the right place.
- 7116b2a: In a shared DOCX document, undo and redo work while a comment has arrived before its text.
- c4e48f7: A suggested deletion of table rows keeps the mark of a person who suggested deleting one of them earlier. Before, the later suggestion replaced it.
- cb113ff: When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
- a019540: On a line behind a table, selecting words by mouse or keys no longer takes the table along unseen. Backspace at the start of a line behind a block content control, such as a table of contents, no longer deletes the control.
- cb113ff: The editor now waits up to five minutes for its engine to download instead of one, so that files also open on a slow line. If the engine does not come, the message says so and no longer blames the file.
- Updated dependencies [90d5fe4]
  - @betteroffice/fonts@0.6.2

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
- 4deee75: DOCX files keep both changes when a table row is a tracked insertion and a tracked deletion at once; the new `TableRow.structuralDeletion` holds the deletion (Rust `TableRow` literals must set `structural_deletion`). The React editor's `onSave` also receives `structureDropped` for saves in the document worker.
- fe9f7d6: **Breaking:** `DocxEditStep` and `DocxEditOperation` gain `setCheckbox`, which has no `expect` or `suggest`, and `DocxContentControlValue` gains `{ kind: 'checkbox'; checked: boolean }`. Handle both in exhaustive switches, and check `value.kind === 'text'` before reading `value.text`.
- 91c173f: A `setCheckbox` edit step ticks or clears a checkbox content control, and the content-control inventory reports a checkbox's value as `{ kind: "checkbox", checked }` instead of its glyph as text.
- af001f3: DOCX exports read text set in Symbol, Wingdings and Webdings fonts as the characters a reader sees. Markdown writes those characters. The structured export adds them as `displayText` where they differ from the stored text.
- 3642030: Italic text in DOCX files now appears slanted even when the fallback font has only an upright style. Character spacing stays the same.
- af001f3: Direct DOCX Markdown export now includes text from text boxes and shapes as block quotes by default. Empty headings now produce only their marker comment.

### Patch Changes

- f3611bd: Collaboration now explains in plain words when a document or change is too large to share.
- 774d1af: The DOCX editor shows the caret on the empty line after a line break that ends a paragraph. A click there puts the caret on that line instead of at the start of the paragraph, and Arrow Down leaves the line.
- 05c8c57: DOCX tables now match Word's contextual spacing at cell edges across previews, editing and collaboration. Inserted and pasted tables follow the destination document's settings immediately.
- 383413b: Replacing a table cell's only paragraph with simply formatted text keeps untouched content like text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, equations, content controls, merged cells, nested tables. Rust: `SplicedPart`, `S13SplicedPart` gain `replaced`.
- 97c7a3d: The end of a contents line is behind its whole page number again, not on the next line. Saving a long contents is faster. A heading edited after a page number update saves natively, and a new link address keeps the number a field.
- caa5c52: DOCX page margins, page size, columns and line-number distance written as a decimal number of twips are now read the way Word reads them instead of falling back to the default.
- 280a33c: Justified Chinese and Japanese body text now keeps the same character spacing when the document specifies a different font size for complex scripts.
- 69acf3f: Justified Chinese and Japanese body text without spaces can now reach the right margin with evenly spaced characters. Rust and Python exports keep the previous spacing after edits.
- 93bd52f: The DOCX editing engine stays below 25 MiB, the largest static file that Cloudflare Workers and Pages accept.
- f0db1eb: DOCX frame delta encoding assembles the header, records, string table and data section into one buffer instead of prepending and copying the data twice.
- 4b0397f: Primitive ids in the docx frame delta are hashed from borrowed pieces instead of formatting and cloning a fresh key string for every primitive.
- 31dd46e: Empty paragraphs with extra line spacing can now stay at the bottom of the page in single-column DOCX sections when the document has no footnotes or endnotes.
- c301cf8: A DOCX line that carries an invisible note reference (for example one with number format none) now keeps the same height each time the document opens, when one of the fonts it can fall back to is available.
- 793c55e: A bar in a DOCX equation that states no position is now drawn below its term, as Word draws it. It was drawn above.
- 4f2b54b: DOCX files remain readable after edits that bring two closing brackets and a greater-than sign together in text.
- b209a7b: Turning off inherited bold or italic before typing in an empty paragraph now also affects complex scripts when the paragraph mark carries that formatting or names a character style that does.
- 7f84e0b: Turning off inherited bold or italic before typing in an empty paragraph now also turns it off for complex scripts when saved.
- 21d8e81: Exports of long Word files stop loading the document at `maxBlocks`, so an export that ends there takes less time and memory. A file that failed only because of content after the limit now usually exports its start.
- 2ccfa45: Filling an inline plain text control with a single line of ordinary text can now keep the rest of its paragraph as it was; paragraphs with more complex content are still rewritten. Rust code constructing `ParagraphPatchV1` by literal must now set `control_text`.
- e135df2: In the main-thread DOCX editor, Replace and Replace All no longer change the wrong letters or delete a field, picture or line break that stands before the match. A match that runs across such an item is found but not replaced.
- 935f099: Saving the first footnote or endnote of a document also writes what Word needs to show it: the link to the notes, the separator lines and the note styles.
- 50924a8: Floating pictures anchored in a paragraph that spans columns now appear only once per page.
- e8e56db: Typed, pasted and replacement text in DOCX loses characters XML cannot hold, such as form feeds; they may stay if replaced text has some. A vertical tab still splits a paste or is refused. DOCX agent edits and CLI `replace` refuse U+FFFE and U+FFFF.
- af001f3: Markdown exported from DOCX now shows checkbox states and selected drop-down entries by default when form fields or checkbox controls have no text. Rendering an already exported structure still leaves them empty.
- 732c1f9: With the WebAssembly engine, saving a DOCX with a lot of text is faster. The saved file stays byte for byte the same.
- 1466455: DOCX headers and footers now use their own line spacing without snapping to the section’s line grid.
- 2f0d7b3: DOCX headers and footers now retain standalone positional tabs that align text and page numbers when you edit and save them.
- f5cb90a: Fixed-layout tables without a column grid now take their column widths from their cells' widths when every row agrees exactly.
- af3bfce: Text in new table rows, columns and tables in an opened DOCX file now has the document's text size and paragraph spacing from the start, and it stays the same after saving and reopening.
- ae71966: Justified Chinese and Japanese body text keeps its even spacing on pages the editor reuses after large edits.
- f40f837: Justified Latin text in documents saved for Word 2010 or earlier compatibility no longer squeezes word spacing when a line contains a currency symbol such as €, so those lines break where Word breaks them.
- 6c3c9ec: Removing a paragraph break you suggested now preserves tracked insertions and deletions on the next paragraph break.
- 774d1af: In DOCX table rows that start after skipped grid columns, undo no longer stops the editor from taking further edits, and shading, borders, and row and column commands now act on the cell with the caret instead of the cell to its left.
- 2a15f64: The docx line resolver no longer re-encodes a whole run to UTF-16 per clipped line when a line cuts through a surrogate pair; it decodes only the clipped window from the run's index.
- 3652e85: In DOCX sections with a line grid, line heights and page breaks for plain body text with “At least” or automatic line spacing now more closely match Word.
- 739b952: A header or footer added to an earlier section stays on the page when section margins change on the ruler or a section break is inserted further down, and adding one after a margin change is refused instead of stopping the editor.
- b91fc31: In a Markdown export of a DOCX, `maxBytes` now counts the Markdown text returned instead of the larger structured JSON behind it, which only has to stay within 64 MiB.
- 601deed: Markdown exported from DOCX leaves out text hidden in Word and says so in a note. An open document prints it again once changed. The structured export still marks it as hidden, and rendering an exported structure still prints it.
- 2a35bca: Word Markdown exports show a list that starts below the first level, or skips a level, as a list instead of code. Lists in text boxes stay as they are.
- 03e51ab: Merging table cells adds no blank lines for empty ones, splitting restores the original column widths, and a row deleted after a merge stays deleted in the saved file. Borders can no longer be dragged from inside a merged cell.
- 31dd46e: DOCX files without a styles part now use Word's default spacing of 8 pt after each paragraph and 1.16 line spacing.
- f68e7f0: Word opens the saved DOCX file again after you edit a paragraph that text was moved out of with tracked changes. Editing such a paragraph also repairs it in a file that was already saved that way.
- 3b1494c: Delete and Backspace now clear every highlighted cell of a table in the document body in one undo step, leaving the table and its cells in place. Shift+Delete over highlighted cells copies them.
- 2f0d7b3: `repackDocxWithWarnings` now names the permission ranges of a protected document that the save drops, per part: `DOCX_PERMISSION_RANGES_DROPPED [{"part":"word/document.xml","ids":["7"]}]`.
- f8030cb: Tracked changes with negative `w:id` values now keep their ids when a document is opened and saved, so each change can still be accepted or rejected on its own.
- 739b952: A DOCX file saved after a new header or footer was removed no longer refers to it, also when a colleague changed the page setup at the same moment.
- 0becbc6: Long DOCX documents with many footnotes or endnotes update their layout faster after an edit.
- 0766599: A long DOCX whose text changes its formatting often opens faster, also when it is exported straight from the file. The stored document stays byte for byte the same.
- 0766599: The document outline now hides tracked deletions except those in host proposals and omits headings with no text left. `readOutlineHeadings` takes the revision ids of host proposals as an optional third argument.
- edf9028: A click in the empty space where two separate tables, or two parts of one table, overlap now goes to the one on top.
- 1eab35f: DOCX paragraphs containing only a page break, with more content after them, no longer add a blank page when a single line fits but extra automatic line spacing or space before the break does not.
- 87f0d7c: `Document.read_pages` in Python and `Document::read_pages` in Rust read the text, tables, pictures and chart values that stand on each page of a DOCX, without drawing it. Text inserted with tracked changes now shows inside a text box.
- 774d1af: Page Setup and the Layout controls now read and write the section holding the caret, even in a table or content control, instead of the section on the page in view.
- 0766599: An editor given a parsed DOCX now lays out text boxes with the document's paragraph and character styles: font, size, color, alignment and spacing. Before, only formatting set directly on the text counted there. People connected while a document opens get these styles too.
- 774d1af: Selecting several table cells in a header, footer, footnote or endnote now highlights them, as it already did in the document body.
- 2f0d7b3: Adding a picture to a document whose content types name the image extension in capitals no longer writes a second entry for the same extension.
- d742167: Deleting a plain paragraph between a simple table and another plain paragraph keeps untouched content such as text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, vertically merged cells, nested tables or content controls.
- f39f162: Selecting or typing right after a click in a footnote or endnote now keeps its place. Before, the click could finish late and undo the selection or move the caret.
- 225e00b: Saving no longer fails when a non-ASCII character immediately follows `rId` in a relationship ID stored in UTF-8.
- 774d1af: Closing a Word document gives back the memory of its crash recovery copy at once.
- 9957b3c: Saved DOCX files keep run properties first in runs that start after a rendered page break, so Word reads their formatting.
- 3c41901: Tables now use the cell margins set for individual rows. A cell's own margins still come first, and the largest top margin in a row still applies to the whole row. Rust code constructing `TableRowFormatting` by literal must now set `cell_margins` (or use `..Default::default()`).
- aee6ff3: Saving typed text or formatting in a DOCX run with very large properties takes far less memory.
- 96a3701: An empty paragraph that ends a section and holds a page break of its own now keeps its page when it follows another page break, as in Word.
- 49bcc34: When you edit text next to content such as a positional tab in the last paragraph of a section, the saved file now keeps the section’s revision history, paper code, and other details.
- b430dd5: In single-column documents whose text has no footnotes or endnotes, a table row that may split can now start on the next page when the space left is below its minimum height and the whole row fits there.
- e135df2: A document saves again after you suggest an alignment, a style or a list for a paragraph that holds an insertion you suggested before you last opened the file.
- d0eaebf: Word pictures stored as an SVG with a PNG copy keep the SVG when they are saved.
- 61a5f4d: Tab stops added, moved or removed with the ruler are now saved in paragraphs that have a style or other formatting. Before, the saved file kept the old stops. With several paragraphs selected, each keeps its other stops.
- 36b23bd: Clicks in the empty space of a table cell now stay in that cell, even when the next column or row has a closer text cursor.
- b91fc31: When a DOCX export reaches `maxBlocks` or `maxBytes` inside a top-level table, it now returns the complete rows that fit instead of leaving the whole table out. `truncated` is set as before.
- e135df2: Inserting rows, deleting columns and splitting cells now keep table cells aligned when rows skip columns at either end.
- f0e4371: An empty table cell that hides its end-of-cell mark no longer reserves a line of text, so spacer rows take only their cell margins and row heights, as in Word.
- 4acebfb: In the default DOCX editor, paragraph formatting and lists apply to all selected table cells, except in content-locked controls and tables where a row starts after the first column. List items keep their level when a list changes kind, where the new list allows it.
- 03336c7: Word files with very many `&` or `{` characters now open in a time that grows with their length. When saving, a chart inside another drawing keeps its own placement.
- f39f162: The menu of `<ToolbarCommand id="paste" />` now offers Merge Formatting in the worker-based editor: pasted text takes the font, size and colour of the text at the caret and keeps its links.
- 1ccb994: Typing into an empty paragraph whose style sets bold or italic no longer writes a complex-script bold or italic off.
- e135df2: Typing in a paragraph that holds only a page break now keeps the break in many more documents. A break directly before a table can still get lost.
- cb1b5f0: Justified, distributed, centered and right-aligned DOCX text now ignores a single trailing space when aligning left-to-right lines that wrap or end at a manual break. The space stays selectable without extending text decorations.
- 2ab98a4: Font preflight reuses the folded family-and-style key from the previous run instead of allocating a new String for every run.
- 98f8688: Justified lines count spaces from the borrowed text instead of cloning every text segment first.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
- 05000e6: Without Aptos Narrow installed, its text is drawn with a narrow font in Word documents, most pictures of sheets and the WOPI app; the sheet editor needs `remoteFonts: 'off'`. In those documents and pictures, signs the narrow font lacks still come from Liberation Sans.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 2929668: Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
- e40d305: xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
  instead of copying every event into an owned one, removing a per-event
  allocation on the parse and sanitize paths.
- 102981d: Reading a package now sizes each part's first buffer from its declared size, capped at the part's compressed bytes, so stored parts are read in one allocation and deflated parts regrow fewer times.
- 3bb9cd0: Laying out DOCX text does less work per character. Output is unchanged.
- Updated dependencies [05000e6]
  - @betteroffice/fonts@0.6.1

## 0.7.1

### Patch Changes

- cdb2836: Reduces the download size of the DOCX editor for the web.
- 24e6d1e: DOCX files with missing headers or footers now render. By default, affected sections inherit the matching header or footer from earlier sections when available.
- 4628104: An empty paragraph without borders or a page break before it that only ends a single-column, next-page section no longer adds pages before a single-column section that starts on an odd page.
- 61c25f4: Saving an edited DOCX paragraph keeps ruby runs and Office compatibility (`AlternateContent`) content that sit directly in the paragraph. Native session save returns its existing error for such paragraphs instead of dropping that content.
- b41759c: DOCX files with many repeated header or footer references in consecutive sections open faster.
- 27f70e2: An empty single-spaced Vijaya paragraph in a section without a document grid is now as tall as a line of Vijaya text, as in Word.
- b7352a5: Reduces the download size of the code that checks which fonts a DOCX document needs.

## 0.7.0

### Minor Changes

- e5b0c81: `DocxEditor` accepts `fontSource`, `fontLoading` and `fonts` on the worker route. Deprecates `measurementFontProvider`, `preloadFontScripts`, `configureDefaultFonts` and string `fonts` weights. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.
- 46434b2: Text composed with an input method is now typed into the document as it is composed, in the document's font, instead of drawn in an overlay. `insertText` takes an optional `replaceBefore`, the text to replace right before a collapsed caret.
- 1581e2a: **Breaking:** `DocxEditStep` gains `insertPageBreakAfter`, which has no `expect` or `suggest`, so handle the new `op` in exhaustive switches and check `'expect' in step` before reading `expect` and `'suggest' in step` before reading `suggest`.
- 1e67cb2: Adds `insertPageBreakAfter` to `validateEdits` and `applyEdits`, reusing the target paragraph when it has no inline content. The native Rust package refuses the step because it cannot save an inserted page break.
- c03b83e: Renders Office Math (OMML) equations in DOCX documents with stacked fractions, scripts, radicals, stretched delimiters, large operators, and matrices instead of flattening them to plain text. Enabled by default.
- 2a7580d: Single-path shapes with a light upward, light downward or wide upward diagonal pattern fill in two resolved opaque colours now draw the hatch, through the new `PatternFill` type and `ShapeFill.pattern` field; equal colours draw solid. Other shapes and slide backgrounds keep their previous rendering.

### Patch Changes

- f711c55: `insert_paragraphs` in `docx_edit` now supports opt-in `runs` with `bold`, `italic`, or `underline`, including when copying anchor formatting or continuing a list.
- ac216da: DOCX edit batches can insert body paragraphs of plain text with an explicit numbered paragraph style, numbered as the style defines. Agent batches and other numbered inserts still refuse as before.
- f790982: Charts whose categories are cached as `c:multiLvlStrCache`, as pptxgenjs writes every category axis, now show their category names instead of 1, 2, 3.
- 87ce177: A chart with no title of its own no longer shows its value axis title again as the chart title.
- 0069752: Accepting a proposed replacement now keeps the formatting and runs of the words the change did not touch, in the tracked markup and in the saved document.
- acf0ba5: The in-thread editor calls `onReady` after the full document first paints and supports toggling table gridlines. Saves no longer carry over an earlier save’s report.
- 82bd620: The worker-backed editor can preflight single-character Backspace and Delete inside paragraph text without reading paragraph spans for the whole story.
- 948999f: Book Antiqua text now takes its own line height, so documents set in it break pages closer to Word.
- 45e96dc: Bullets inserted without an explicit marker now render the symbol from their numbering definition, or a visible default bullet when no definition is available.
- bee9d4d: Typing in a table cell of a document with one section no longer lays out the whole document again on most keystrokes. Documents with section breaks keep the full layout for cell edits.
- 3a1ad43: Backspace, deleting selected text and IME composition inside a table cell no longer rebuild the cell location cache on every keystroke. The cache now changes only when tables, cells, embeds or paragraph marks may have changed.
- 721a04b: Toolbar character formatting (size, font, bold, italic, underline, strikethrough, superscript, subscript, color, highlight, clear) now applies to every cell of a multi-cell table selection. Mixed sizes take the chosen size, and each action undoes in one step.
- 212e046: Floating text boxes that do not wrap text now sit at their own position inside table cells that fit on one page, as in Word, instead of over the start of the cell's text.
- 138dfdc: Keep the closing section properties of a document, empty or with elements the editor does not model, when an edit writes the whole body.
- ed8d50f: A comment with several ranges stays listed while any of its ranges survives; `onCommentDelete` fires only after the last range is gone.
- 811b6e3: Picking a font for selected Arabic or other complex-script text now changes the font that text draws and saves in, not only the toolbar.
- 509604d: Saving after an edit no longer writes the paragraph style's spacing and alignment as direct formatting on paragraphs inside block content controls, so they keep following their style.
- d046643: Typing in a long document with pictures in continuous sections is faster: a keystroke reuses the frames its pictures settled in, once an unframed check confirms them, instead of searching for those frames again.
- 8118d9a: Deleting or typing over text now keeps a content control that is locked against deletion, as Word does.
- 0af4409: Opens, lays out, and saves DOCX files with up to 64 combined levels of tables, block content controls, and text boxes. Deeper documents report `nestingDepth` without disabling the editing session.
- 6b66a7b: The text of a hyperlink without fields inside a tracked deletion is shown as deleted text and kept when its paragraph is edited and saved.
- 149c353: The worker editor's typing echo now also draws Hangul and lines that mix fonts, in the body and in table cells, before the worker frame arrives, wherever it can match the engine's pixels. On by default.
- 555c648: Adds `readDocument()` to return the full DOCX model and its edit version on both editor routes.
- 850c4be: Adds `scrollToRange` to select and reveal text using offsets from the requested revision view.
- f73a825: DOCX lines set in a font that is not available now take that font's exact line height from its substitute, so document grid rows match Word more closely.
- 1656bef: A field whose code spans several paragraphs now keeps its code, code paragraphs and result when another part of the document is edited and saved, also in documents without paragraph ids.
- c9a261c: Editing next to text-wrapped floating objects in DOCX lays out faster, because layout after the edit stops once the following text is unchanged. Section grid changes beside such objects are respected.
- 94e792d: Reduces repeated work when updating selections, page objects, headers and footers while typing in long DOCX documents.
- 68d522e: DOCX lines that only slightly exceed a document grid row now take two rows, matching Word more closely.
- 4a44ebb: DOCX text in the HG Pop fonts now takes Yu Gothic's line height, which Word uses when those fonts are missing.
- a86f55f: New links take the document's existing Hyperlink character style. A link inserted at a bare caret uses the URL as its text, with the caret after it. A link whose underline is turned off keeps that when saved.
- 5562507: A cancelled input-method composition over a selection can no longer come back through redo after undoing an earlier edit.
- 7155bfd: DOCX sections without a title page no longer display or reserve space for first-page headers and footers inherited from earlier sections.
- e54268e: Saving after an edit no longer writes a paragraph style's left and right indent as direct formatting on paragraphs the save rewrites, so they keep following their style; an indent edited to zero is now kept.
- ed1cf7f: A table inserted with a table style, such as by `insert_table`, now renders that style's borders and cell shading right away, as it does after saving and reopening.
- a4afeff: Applies DOCX legal numbering (`w:isLgl`) to all referenced levels in a list marker so upper non-decimal levels render as Arabic numerals.
- 58aca69: In DOCX, a visible text list marker with greater ascent than the line content can lower the first baseline with automatic line spacing, and table cell heights now reflect the contextual paragraph spacing used for placement in more cases.
- 3099ee3: A table inserted live with a table style now shows the style's text formatting, such as a bold header row, colors and alignment, right away, as it appears after saving and reopening. Saved documents are unchanged.
- 2423021: A tracked deletion over a locked content control no longer reports a revision id that the document does not contain.
- 99a3e9b: Saving after an edit now keeps cell and table margins written as `w:start` and `w:end`, so cells keep their padding, including in right-to-left tables.
- 9cd8351: `repackDocx` and Rust `Document::save` return the original package for an unchanged model when the save leaves its core properties, content types and relationships as they were. `repackDocxWithWarnings` names the parts rewritten after a model edit.
- ea9805e: Displays cached values from nested DOCX fields in document text.
- 370925b: Typing in a document with many footnotes is faster: pages whose footnotes only follow their references along no longer redraw their footnote area, and keep their link back to each reference up to date.
- 5da49cf: Typing in a document with many footnotes or endnotes is faster: a key no longer measures every note again, only the notes whose text, number or width it changes.
- 1ccddd8: Typing in a document with footnotes is faster: the passes that make room for the notes on each page now continue from the previous keystroke's passes instead of laying out the whole document again each time.
- 2647383: A paragraph that names its paragraph style and turns numbering off with its own `numId` of zero no longer takes the left or first-line indent that style defines, matching Word's layout.
- 1581e2a: **Breaking:** `setRemoteFontProvider` now sets the default for spreadsheet editors and viewers too, so pass `remoteFonts` explicitly to keep their previous provider.
- e452fb5: `setRemoteFontProvider` (before: changed only `getRemoteFontProvider`) now sets the page-wide default of spreadsheet editors and viewers: `'off'` or the deprecated `setGoogleFontsEnabled(false)` stops their new remote font loads; pass `remoteFonts` to keep them. Invalid values are ignored. DOCX fetches no remote open fonts.
- 44ff013: Accepting proposed edits through the agents tools reads only the paragraph each edit changes, which makes accepting edits in long DOCX documents several times faster.
- c14ee76: Keystrokes in long documents rebuild fewer page indexes for selection and paragraph geometry: pages whose text did not change, or only moved after the edit, keep their range index and caret stops between frames.
- 398666d: Adds `readReview()` to read tracked changes and comments with live anchors at one document version.
- 6f36d31: Reconciles twip and character-unit paragraph indents across DOCX style layers so overriding one unit clears or zeroes the inherited twin.
- 6b1affd: Changing the style of a paragraph with numbering explicitly turned off now keeps its left, first-line and hanging indents consistent with Word and with the reopened document.
- 39905f3: In the opt-in Word look, tracked insertions and deletions use the author's listed color for words, rules, and tab leaders on screen and in PNG exports. The default look is unchanged.
- e919d47: Sharper DOCX page text below 100 percent zoom: glyph baselines snap to device pixels when the zoom and pixel ratio give a non-integer scale.
- a52db54: With automatic line spacing, larger plain spaces stop adding height when their run contains only spaces on that line. Table cells, whitespace-only lines, and lines with tabs, fields, nonbreaking spaces, inline images, or other whitespace taller than the visible text retain their height.
- 1c277dc: A field whose result spans several paragraphs now keeps its end where it was when it closes in a table cell, or sits in a header, footer, footnote or endnote, after the document is saved.
- 5f07dd7: Keeps tables of contents and other fields that span paragraphs intact when their entries are edited, inserted or deleted before saving a DOCX file, so page numbers stay updatable in Word.
- 375547c: DOCX bold requests thicken glyph outlines when no bold face is available, without changing text layout. The editor keeps the same weight while typing.
- b3b8b9a: Pages with tall table cells split across pages draw faster: clipped cell content is now dropped in one pass instead of one item at a time. Output is unchanged.
- 3e83846: Document tables whose cells claim far more columns than the table declares no longer take seconds to lay out.
- b02cf6c: Improves Word compatibility for row heights and vertical text alignment in DOCX tables whose cells have different top or bottom margins.
- d38f47b: DOCX text boxes suppress `beforeAuto` spacing on the first paragraph and inset text by half the width of any painted outline.
- f613d62: Table of contents page numbers stay on the same line when a right-aligned or decimal tab stop sits just past the margin and the page number fits.
- 1617925: Opt in to Word’s All Markup view by setting `trackedChanges.appearance` to `'word'` for author colors, underlined insertions, struck deletions, and margin change bars. Defaults to `'default'`.
- 85fd7fc: A tracked move stays a move when the document is saved after an edit, instead of turning into a deletion and an insertion. Move range starts keep their author and date.

  **Breaking:** In `betteroffice-docx-parse`, add `author` and `date` to `RangeStart` literals, using `None` when unknown.

- 1cfb642: Typing quickly in a document with pictures or page breaks is faster: once the screen catches up, each keystroke updates only the paragraph being typed in instead of the whole body.
- 15366f8: Typing in a table followed by a table that breaks over pages redraws less: pages the long table carries over keep their drawing when the keystroke left them as they were.
- 3a284a9: `fontSource.bundled.baseUrl` loads versioned document font packs and reports missing files through `onError`. Worker requests for slices from that root reject redirects.
- d998c3d: Vijaya now lays out at Word's single-line pitch, about one em, instead of about a seventh taller.
- 1576799: Typing in a document with many tables relays it out faster: tables the keystroke did not change keep their measured copy instead of being copied again on every key.
- 7b2c8b1: The default worker editor passes the save report to `onSave` as its second argument, as the in-thread editor does.
- d58bdf6: Worker DOCX editors hide comment threads when their anchors disappear and restore them when the anchors return. Saved files retain those comments throughout.
- 684303d: DOCX text in Yu Gothic Light under its Japanese font name now uses that font's line height, as Word does.
- 26ff0b5: Yu Mincho, in every weight, now lays out at Word's line pitch, the same as Yu Gothic's, instead of about a sixth taller.
- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- 305d381: A font picked for Chinese, Japanese or Korean text in a document now stays after saving and reopening in Word, and Latin text keeps its East Asian font. Spreadsheet cells given a font no longer follow the theme font in Excel.
- 926fbd3: `fontPreflight` and `preloadPreflightWasm` are no longer marked experimental.
- 2fe9952: Adds `preloadFontScripts` to the worker editor: the bundled sliced fallback face for the named scripts loads whole in the background, so newly typed text in those scripts does not wait for its outlines. Off by default.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- 2336a61: Add `readRevisions()` to the editor ref, listing pending tracked changes by revision id with kind, author, date, preview and per-site ranges. `scrollToChange` now also accepts a string revision id.

  **Breaking:** `DocxEditorRef` implementers must support string `scrollToChange` IDs and add `readDocument`, `readRevisions`, `readReview`, `blur` and `scrollToRange`.

- 662a971: Arabic text in Latin fonts uses bundled Noto Naskh Arabic in document, presentation, and spreadsheet editors and in PNG exports, bringing its appearance closer to Office.
- b74719a: Uses the document's `w:defaultTabStop` value as the implicit tab grid interval instead of hardcoding 720 twips, falling back to 720 twips when absent or out of range.
- 59a9c66: Fullwidth punctuation (`！`, `（`, `）`, `，`, `：`, etc.) no longer receives extra East Asian auto-spacing beside Latin letters or digits; fullwidth letters and digits keep auto-spacing.
- 133a83b: DOCX text can now wrap after a hyphen between a non-space character and an ASCII digit, as in `1998-09-26`.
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

- 1d8ac98: Attached DOCX previews and async decisions honor editor ownership and expire touched references. Adds opt-in `expectPreviewVersion` guards and default `revision`, `stateVersion`, `decisionState` and `withdrawn` metadata for engine decision history.
- 3773773: Attached agent proposals use the shared engine; standalone behavior is unchanged. Adds opt-in DOCX `editPeer`, `proposeAsync`, `rejectAsync`, `discardAsync`, `keepRevisions`, `replaceText.at`, typed `TrackedRevisionConflictError`, `AcceptDateUnsupportedError` and `ProposalDecidedInEditorError`, and XLSX `getProposalStatus`, `onProposalChange` and `isProposalStale`.
- fb7f6da: Suggesting mode now tracks character formatting and hyperlink edits through optional `suggesting` authors on `toggleMark`, `formatRange`, `clearFormatting` and `setHyperlink`. Character formatting over fields or inline content controls is refused with `SuggestedFormattingOverContainerError`; commands return `unsupported-suggesting`. Rust matches must handle `OpError::SuggestedFormattingOverContainer`, and `RunFormatting` literals must set `format_change`.
- fedbb82: Clear Formatting in the DOCX editor returns text to what its paragraph and table styles give, so headings stay bold. `formatText` clear `'all'` no longer changes a run's text direction. Paragraph patches gain an optional `inheritance` field. Rust `ParagraphPatchV1` literals must set `inheritance`.
- 54a0219: The DOCX engine holds list definitions the editor creates and writes them on save. Documents without one are unchanged. New in the edit crate: `ListKind`, `ListIdentity`, `CreatedListDefinition`, `resolve_list_identity`, `ensure_list_definition` and `created_list_definitions`.
- 7db6627: Created-list saves no longer fail or write wrong packages for differently spelled relationships or numbering parts, keep ids clear of the document's, and write only definitions in use. The list ensure keeps levels and joins no neighbour's style list. New: `list_definition_keys_in_use`, `list_definition_keys_in_use_json`, `listDefinitionKeysInUse`.
- 6887ab6: A cut (Ctrl+X or Shift+Delete) whose selection holds objects the clipboard cannot carry, such as notes, shapes, charts, equations, content controls or page and column breaks, is now refused with a notice and a recoverable `onError` report instead of deleting them. `DocxClipboardSlice` gains `leftOut`.
- ccb79e9: Text inside `w:dir` and `w:bdo` is shown, found and kept on save and edit. TypeScript: runs and `ComplexField` carry optional `directionScopes`. Rust: `Run` and `ComplexField` gain public `direction_scopes` (struct literals and exhaustive patterns must add it); `DirectionScope` and `DirectionKind` are exported.
- 16b9fe4: Drag selection does less work per step: the worker keeps parsed pages between steps and answers a step with one message. `createDisplayListQueries` takes an optional `storePages` cap on parsed pages.
- cc2dc6c: Drawing atoms and structured image/unsupported inlines expose `drawing` (`wp:docPr` properties, placement and type) by default. Plugins request drawing frame rects via the `drawing` target. Previously seeded sessions lack `drawing` until reseeded. Set new `TextAtom`, image/unsupported `InlineKind` and `DocxExportInline`, `RunContent::Drawing`, `RunContent::Shape`, `RunContent::Chart`, `RunContent::OpaqueDrawing` and `ChartA11yAttrs` fields.
- 78f28c5: `applyEdits` text steps and new paragraphs accept `runs` with bold, italic, underline, strike, colour, highlight, size, font and superscript/subscript marks instead of plain `text`. Rust `EditOperation` and `ParagraphInput` gain a `runs` field.
- db2e1a9: `TextMeasureFontRegistry` accepts `standInTail`, so explicit stand-ins always append the last-resort face. With no font setup, the editor draws fonts it lacks, such as Aptos, with a bundled stand-in, so lines no longer break mid-word. The console warns once per font until the fonts are reconfigured.
- 363ceb2: One run holding two or more whole fields keeps its fields and the text between them on save while the field is unedited: `ComplexField` gains optional `sourceRunXml` and `sourceRunDigest` (`source_run_xml`, `source_run_digest` in the Rust struct; struct literals must add both).
- 02bd5be: DOCX uses installed font packs by default for characters they cover. Uncovered scripts and unavailable CJK families retain browser and Google Fonts fallbacks unless disabled; configured fonts and document embeds still take precedence.
- c2281b5: Formatting selections spanning tables (select-all then bold) formats cell text. Paragraphs that would lose content on save stay unchanged. Edits and saves report which and why. Have `YrsSession` hosts and mocks return `YrsFormatReceipt` from `toggleMark`, `formatRange` and `clearFormatting`, and initialize new `S13ParagraphIds` and `S13SplicedPart` fields.
- 2a1d763: Adds the `formatText` edit step (`set`, `clear` back to the styles, `onUnsupported`). The agents `format_text` tool gains strike, superscript/subscript, colour, highlight, size and font. `EditReceipt` literals must set `skipped`.
- 6a5dded: Word text watermarks now draw on the pages whose header carries them and no longer on a page whose header has none. Rust literals must set `HeaderFooter.watermark_box`, `HeaderFooterVariant.watermark` and `header_watermarks` on `HeaderFooterPayload` and `DocumentRegions`.
- cf6e362: Saving a document now keeps a form field's settings, such as its name, default text or dropdown entries, when the paragraph holding it is rewritten. It also keeps a field's mark to refresh it when the document opens. Set `raw_form_data_xml` on `ComplexField` and `RunContent::FieldChar`.
- ccb79e9: Unmodelled `w:` inline elements are kept on save. Parse warnings gain `DOCX_UNMODELED_INLINE` for kept ones holding text, such as tracked changes inside a hyperlink, which an edit of their paragraph still drops. Rust: `RawOp` gains `RawOp::SetRawMark`, so exhaustive matches must handle it.
- 09b46fc: Bullets and Numbering create a list of their kind or join the one directly above or below, put a selection on one list, and lay it out as saved. The engine gains `ensure_list_definition_after` and `paragraph_style_numbers`; `ensure_list_definition` also returns `listLevelIndents`; an engine without `ensureListDefinition` refuses `toggleList`.
- 57fa9d7: Screen reader page mirrors read a visible list bullet as a localised word, never its stored character. `DocAttrs` gains `listMarkerBullet` and `MirrorLabels` gains `bullet`; without either, a bullet stays hidden. Rust `DocAttrs` literals must set `list_marker_bullet`.
- b1a4b01: Screen reader page mirrors read list numbers and labels such as "3.2" or "Appendix 1", which were hidden. Bullets stay hidden. Rust `DocAttrs` literals must set `list_marker_numbered`.
- 590615b: The native DOCX engine can report its editing heap per thread. Counting is off by default; `startHeapCounting()` from `@betteroffice/docx/yrs` turns it on. Pressure events on native need a host memory budget.
- 129e1eb: A complex field held in one run keeps its cached result and instruction spacing when its paragraph is rewritten, also after seeding resolves its theme fonts. New: the parser's public `docx_parse::field_run_digest` and the engine's `field_run_digest`.
- c0e297a: The engine reads the text a laid-out page shows, built or not: `page_texts_json` returns each page's paragraphs, cut where the page cuts them, with heading levels, and the table rows the page places.
- 4cb2369: Text pasted from Word or a browser keeps its formatting in the worker editor: bold, italic, underline, strikethrough, font, size, colour, highlight and links. Paste Options then offer keeping that formatting, merging it with the surrounding text, or keeping text only.
- 5edcbc3: Paste Options: after pasting formatted content copied in the editor, or a table, a small menu offers keeping the source formatting, merging it with the surrounding text, or keeping text only. Set `pasteOptions={false}` to turn it off.
- a9897ef: DOCX PNG export tells onDiagnostic, once per page, which kinds of effect the engine does not draw (`effects-skipped`). The shared PNG diagnostic type gains that code, so a host with an exhaustive switch on the code gets a new case.
- 62605af: DOCX PNG export draws a placeholder for a picture it cannot draw instead of rejecting the page or leaving it blank; `onDiagnostic` reports each one and why. `strictPictures: true` keeps rejecting. Agent previews warn.
- 914dabc: DOCX PNG export names a picture whose part is missing by its relationship id, in `onDiagnostic` and in the `strictPictures` rejection, instead of leaving it unnamed. Display-list pictures carry it as `relationshipId`. Rust `ImageRun`, `ImageBlock` and `ImagePrimitive` literals must set `relationship_id`.
- f78484e: Background save seed priming runs the committed scan in resumable slices. Each slice's byte budget follows the rate at which the last slice charged cost, growing at most twofold per slice; slices that charge nothing keep it. Saved bytes are unchanged.
- d60b8e4: The worker editor opens bundled CJK faces from their skeleton and core and fetches outline chunks for the glyphs each page draws before painting it, so a first CJK frame downloads a fraction of the face; print waits for pending outlines.
- e20cdb3: `YrsSession.renderPng({ page }, options?)` draws a page as PNG bytes with the editor's layout and painter, or natively with `@betteroffice/docx-native`. It rejects with `PngExportError` rather than paint a substitute font.
- ebd5027: The `sectionProperties` read takes an optional `paragraphs` list that limits the tab stops it returns to those paragraphs. The ruler uses it, so typing in long documents no longer waits for every paragraph to be re-read after each keystroke.
- 657aaea: A field spanning paragraphs no longer repeats the later paragraphs inside itself: its structured code and result carry `blockCount` (0: not tracked). Read those paragraphs from the story, not `blocks`. Rust code building `StructuredFieldContent` must add the new `block_count` member.
- ae6e7e1: Fixes collaborative documents that stopped laying out after an undo removed a table cell another collaborator's table still showed. That cell now reads as empty and refuses edits until the undo is redone or its row is deleted. Handle `EditError::CellHasNoStory` and `OpError::CellHasNoStory` in exhaustive matches.
- 6d8fb19: A table that crossing undos left unlayoutable is now skipped instead of breaking layout; table commands and saves refuse with a coded error until redo restores it or it is deleted. Both engines add `unavailable_tables_from`. Exhaustive matches must handle `OpError::TableUnavailable`.
- c1509ed: Focus or a selection handed from a not yet built page now lands on the same paragraph in the page's full accessibility mirror once the page is built, and a page mirror rebuilt after an edit keeps focus and a selection that were inside it.
- 904e7f0: The clipboardSlice document read gains an optional cells range; omitting it keeps the old behaviour. In the worker editor, copy now completes with the selection it was pressed on, even when the selection changes right after.
- ad45f86: Adds opt-in `decodeFontFace` for packed fonts. Format package roots return a promise of `font` and optional `payload` ArrayBuffers; native bindings return byte arrays synchronously. Invalid options and decode errors reject or throw without retrying another decoder.
- f52a44a: Browser pages load font packs that are not installed (`@betteroffice/fonts-intl`, `@betteroffice/fonts-cjk`) from jsDelivr; under a strict content policy, allow cdn.jsdelivr.net, install the packs, or call `configureFontCdn({ baseUrl: false })`. A blocked CDN substitutes as before, with one console warning per pack.
- 5945e66: Adds selection-cause helpers to `@betteroffice/docx/yrs` (`yrsSelectionCause`, `withYrsSelectionCause`, `subscribeYrsSelection`) and an optional remote `cause` on command results; XLSX and PPTX gain matching internal fields.
- 98beb7f: Resize handles stay on a PowerPoint text box while you edit its text, so it can be resized without leaving editing. Worker selections report `canResize`, `setShapeRect` accepts a handle and delta, and `SubmitOptions` gains `waitForAfter`.
- 54d400a: DOCX no longer defaults to Google Fonts. Unbundled families share one substitution table. XLSX fetches only substitutes' visible-text character-range files from Bunny Fonts via `remoteFonts` or `setRemoteFontProvider` ('bunny', 'google', custom URL, 'off'). Python adds `font_substitute`. In DOCX, `setRemoteFontProvider` and `setGoogleFontsEnabled` have no effect.

### Patch Changes

- 21d4394: `docx_edit` can now replace every occurrence of literal text inside an existing Word comment with `replace_comment_text`, keeping its author, anchor, formatting and thread state.
- 5421e9e: `docx_edit` adds `delete_comment`, which removes a comment or a root comment's whole thread, including its range markers, reference and companion entries. Rust `S13ParagraphIds` literals must set `removed_comment_ids`.
- 5ec048d: Rendering a DOCX page to PNG in Node now builds only that page, using far less memory, so long documents that failed on either engine render.
- 1f2c008: Applying a paragraph style to a numbered paragraph now keeps its direct list numbering and direct formatting, and a paragraph numbered only by its old style stops being numbered, instead of refusing the change.
- 1282f77: Adds opt-in `set_language` edits for DOCX paragraphs, grep matches, styles and document defaults. Latin, East Asian and complex-script proofing language slots can be set or cleared independently while preserving other formatting. Rust `InlineFormatDelta` literals must set `language`.
- 01681e5: Agent document operations now report the original failure when cleaning up after it also fails, instead of the cleanup error.
- f99e53a: DOCX text that no loaded font covers falls back to bundled BetterOffice Base Latin faces, loaded on demand from `@betteroffice/fonts`. Native raster builds embed the faces. Private-use bullet aliases apply only to Symbol and Wingdings families. Rust `FontRequirement` literals must set `characters`.
- 8875bfa: Chart data labels and value axes linked to their source cells use the cached format of the values, so a `"$"#,##0` series labels $3,750; without a cached format they keep their own code. Linked pie percentages show a plain percentage.
- 9e9309a: Worker sessions build successfully with the default worker format again.
- b2ccc11: The docx editing engine downloads about 390 KB less (gzip): its heap accounting no longer inlines into every allocation.
- 9590d1e: Paragraph-relative shapes now move with an anchor paragraph whose first line overflows to the next page, instead of staying behind on the previous page.
- 232fe11: Text set in Simplified Arabic or Traditional Arabic now uses the line height Word uses for those fonts, so Arabic documents break pages closer to where Word breaks them.
- 27130ef: An autofit table whose explicit width is wider than the text area now keeps that width instead of being narrowed to the text area, matching Word. Percentage and automatic widths are unchanged.
- c3d6f21: Autofit tables with no table width keep their cells' stated widths when those widths and the column grid both exceed the text width, as Word does, instead of squeezing the columns and wrapping text that fits.
- 42fd2b6: New blank documents carry Word's Normal Table style, so tables inserted in them get Word's 0.19 cm left and right cell margins in the editor, Word and LibreOffice alike.
- c0ae1af: Formatting a paragraph mark inside a block content control, such as a form field, no longer rewrites the rest of the document on save: tracked changes, proofing marks, drawings and fields elsewhere are kept as they were.
- f831537: Body margins now ignore header and footer distances when no reference applies to the page.
- f9c8379: Typing in a body paragraph that directly follows a table or column break is faster: each keystroke now updates only that paragraph instead of the whole body.
- e1a414e: Documents whose XML parts start with a byte order mark and have bookmarks between paragraphs now save. Before, saving them failed with a malformed XML error.
- 1a82d79: Without `fontProvider` or configured fonts, PNG export uses the complete bundled fonts on both engines, native included: an installed Latin or international face that cannot load rejects with `font-unavailable`. Aborting while fonts load rejects at once. `fontProvider` keeps the old behaviour. Fonts adds `isMissingFontAddon`.
- 32371d3: Resolving a caret or selection position in a document with many tables finds the story holding it directly instead of scanning every story, which made each keystroke slower as the document grew.
- a67d95a: Typing in a table cell no longer rebuilds the whole document's table layout to find the cell. The editor keeps it until the document's structure changes, which saves work per keystroke in large tables.
- c2b9ac7: Tables inserted or pasted in the editor lay out with the cell margins of the document's table styles, as Word shows them once saved, so text wraps on screen where Word wraps it. Opened tables are unchanged.
- 675b859: Most typing in a table cell of a long document now lays out only that table instead of the whole body, and tables after the edit keep their measurements instead of being remeasured.
- 062502a: DOCX character spacing now applies after every character, including the last character of a word or run, as Word does. Spaced text measures, wraps and paints with the same advances, and carets, selections and hit tests follow the painted glyphs.
- 455254f: Native DOCX rendering no longer fails on pages with charts or comma-separated font names. Chart text naming a theme font now uses the document theme's font in every engine.
- a13d67a: Han text loads the CJK face its East Asian language names, so a Japanese document no longer fetches the Simplified Chinese face too.
- 4592a3a: Accepted DOCX text replacements now coalesce adjacent changed runs with identical written properties by default. Untouched run splits, markers, fields and tracked revisions are preserved.
- 4a2cab2: Saving a document no longer hangs when a new comment's id would have to follow a source comment id too large to extend; the save fails with an error saying so. Every other document saves its comment ids as before.
- 69824f2: A comment that ends in a different table cell, content control or text box keeps its range on save when the saved file holds it whole: one start, one end, then its reference. Otherwise it is saved as before, cut at its first paragraph's end.
- 8ee77cd: A comment whose range sits inside a tracked change, a hyperlink or a content control no longer loses that range when another paragraph is edited and the save keeps the source paragraph. Deleting such a comment removes its markers.
- 802a67c: A continuous section that changes its left or right margins now uses them from the page where it starts, as Word does, so its text, tables and floating objects no longer overflow or sit at the old position. Initialize the new `ParagraphFragment` and `TableMeasurementFrame` fields.
- 0372f1d: Reads now include `drawings` on inline content-control atoms by default, including text boxes and revision views. Drawing geometry targets accept an optional `index` to address a drawing inside a control, including footer controls. Rust `TextAtom` literals must set `drawings`.
- dc75d14: Copying, cutting and pasting text inside the docx editor keeps its character formatting and links, also into table cells and between documents, where formatting pastes as direct formatting. Rich text targets get the formatting too.
- 05e884f: Typing feedback no longer rebuilds the body text on every key: the caret's paragraph is read on its own, which makes typing in large documents faster.
- cd6e71d: Deleting a comment in the editor and saving no longer forces a rewrite of every part. Where the writer can patch the body, a comment inside one paragraph leaves the other paragraphs' source bytes unchanged. Comment and bookmark ids differing only by leading zeros match.
- 46c17cb: Documents whose styles declare empty document defaults lay out their unstyled paragraphs and table cells without paragraph spacing, as Word does, instead of with Word's 8 pt after and 1.08 line spacing.
- c13d981: A document whose last paragraph holds only a page break now starts its endnotes under the last line of text, as Word does, instead of on a new page.
- 33fcb87: Endnotes now follow the last body text, as in Word, and continue onto new pages under a continuation separator. Before, long endnotes pushed body text onto extra pages and were painted over it. Set new fields in `NoteAreaContract`, `NoteRegion`, `ReservedBlock` and `NoteLayoutItemContract` literals.
- f6946f9: Pictures in equal-width columns of a continuous section that keeps its side margins are placed as in earlier releases again, and an edit in the section before no longer moves them.
- 0226ab8: A PNG export from an in-thread document editor's session, after its paint met a blocked font CDN, now draws as for a font pack that is not installed instead of rejecting with `font-unavailable`.
- a9b74ab: Preserves bookmarks inside complex field results when saving, including fields that span paragraphs in the document body or table cells.
- cc7f362: Opening a Word document no longer downloads the save engine up front. The editor prepares saving as soon as you edit or reach for Save, so the first save stays fast and read-only opens download less.
- 3609ce4: Opening a document no longer copies a whole bundled font just to check which characters it covers, which lowers peak memory while opening CJK documents.
- 0a4285c: Adds opt-in `fontPreflight`, returning DOCX font faces, script keys, and scan completeness without the editing engine. Its standalone module loads only when called or explicitly loaded with `preloadPreflightWasm`.
- c3c5294: Picture watermarks that Word also places in a footer are kept when the document is saved.
- fa2717d: Every engine now reads decimal numbers back exactly. Drawing groups whose scaled child coordinates have long decimals stay intact on save.
- 53fa897: Saving an edited text box inside a grouped drawing that holds a bookmark no longer fails; the group, its shapes and the bookmark are kept.
- 8e4260c: A DOCX table row marked hidden keeps its height when any paragraph mark in it is visible, as Word does, even if the paragraphs are empty. Only rows whose paragraph marks and runs are all hidden are left out.
- fc50a58: Unless hidden text is shown, DOCX rows marked `w:trPr/w:hidden` with entirely hidden content occupy no height and paint neither borders nor shading. Marked rows with visible content render. Fully hidden tables take no space. Cells retain document row numbers. Initialize new `TableRow` and `TableRowFormatting` fields.
- 80fbccd: Automatic paragraph spacing now uses 14 pt like Word instead of 14 px, is not added above the first paragraph of the document, and is dropped between items of the same list. Rust `ParagraphSpacing` literals must set `before_auto` and `after_auto`.
- 51390c5: Inline charts and text boxes now sit side by side on a line like inline pictures, as in Word, instead of each taking a block of its own, so landscape pages with two charts no longer spill onto a second page.
- 869c704: An inline SmartArt stays in its paragraph's flow, between the text around it, instead of being laid out above the paragraph. Saving an edit after a page or column break that follows the diagram keeps the break after it.
- b756b5f: Runs whose character scale is 0, which Word draws at full width, now draw at full width instead of disappearing on canvas and failing the page natively. Other values outside 1 to 600 are ignored or held to 600.
- e3b2ddb: Justified paragraphs in documents saved in Word 2010 or earlier compatibility modes no longer squeeze extra words onto a line, so line and page breaks match Word. Rust `ParagraphAttrs` literals must set `justification_mode`.
- b17eab1: Justified paragraphs break more like Word. A word that fits only by compressing the spaces now stays on the line only when its overflow is at most half the stretch the line needs without it. Otherwise it moves to the next line.
- 773c633: Keeps bookmarks in table cells, content controls, headers, footers, notes, comments and text boxes on save, including after blocks are deleted, merged or moved. Obtain `XmlElement` from `parse_xml` and read retained bookmark markup from `bookmark_replay_xml`.
- 8efeef9: Keeps bookmarks inside field codes, such as the one Word writes for each legacy form field, and fields nested inside another field's code, on save.
- 51a1bbf: Keeps drawing groups and canvases on save in headers, footers and rewritten paragraphs. A group that matches its source apart from its frame and text-box text is written back from the source with those changes; any other edit writes it from the model as before.
- 30134ef: Keeps bookmarks that sit between table rows or between cells on save, including after rows or columns are inserted or deleted in an editing session. Rust literals must set `trailing_bookmarks` on `Table`, `leading_bookmarks` on `TableCell`, and both on `TableRow`.
- bf8880c: Keeps bookmarks inside the paragraphs of text boxes on save, including the copies Word stores for older versions.
- f777004: Keeps a text box on its own run on save when bookmarks, comment ranges or other markers come before it in the paragraph; such a text box was dropped or moved to another run.
- f31b62e: Keeps text boxes inside tracked insertions, deletions, hyperlinks and simple fields on save, with their text and revision marks.
- f88d5cd: A multi-line paragraph kept with the next one now splits across pages like Word when it does not also keep its lines together, instead of moving whole and leaving a gap at the page bottom.
- 002ac93: An open session now repaginates like a freshly opened one after edits next to a page break or to a continuous section's margins. `PageFlowGeometry` can no longer be built with a struct literal outside docx-layout.
- 5ea8ee1: DOCX list markers paint from the same font as native rendering when fonts are loaded, instead of a system font on canvas, and stay hidden from screen readers.
- 3789492: A list marker larger than its hanging indent now starts at the hanging indent, as in Word, instead of further left.
- afcb67e: A DOCX list level override that sets no start value now keeps the start of the level it overrides, so its first label reads "A." or "3." instead of nothing or "0.".
- 10fbc38: DOCX numbered list levels without a start value now count from zero, as Word does, and a zero counter prints "0." instead of nothing.
- fa27c3c: DOCX lines measured with authoritative shaping now carry the glyphs measurement shaped them with, as `glyphRuns`, packed into one string per line. Rust `TypesetRow` literals must set `glyph_runs`.
- 45aceb4: A document with the same picture stored in more than one part now reports the same media part for it on every open, so collaborating replicas agree on its source.
- 464d5c6: Screen reader page mirrors read a chart as a figure holding its values as a table, series as column headers and categories as row headers, formatted like its data labels. A chart without cached values says it has no data. `ChartA11yAttrs` literals must set `data`.
- 2aa581d: Screen reader page mirrors read a table header cell with nothing to read as a plain cell, not an unnamed column header.
- 59d467a: The accessible page text reads a line break inside a paragraph as a new line and a tab as a tab, so the words on either side no longer run together for screen readers. Rust `DocAttrs` literals must set `separator_before` and `separator_after`.
- b0072d1: Screen readers hear each DOCX text run in its script's language: Latin text uses the run's Latin language, not its East Asian one, so English in documents with a Chinese or Japanese East Asian default is no longer announced as Chinese or Japanese.
- 140c8fa: Screen reader page mirrors read the first column of a table with "Repeat as header row" rows and first-column formatting as row headers, and data cells name their row header. Column headers are unchanged. Rust literals must set `TableCellRef.is_row_header`, `TableCell.merge_continuation` and `TableBlock.first_column`.
- 736fcba: Screen reader page mirrors read a picture without alternative text as "Picture", and no longer expose a shape without a name as an unnamed image. A shape's text still reads.
- a09a352: Screen readers now read words in the canvas editors' page text instead of spelling them letter by letter: each line's shaped clusters, links included, form one run in the accessibility mirror.
- 8c6a8a7: Odd and even page sections round explicit page numbering restarts up to the requested parity, avoiding extra blank pages when the authored restart has the opposite parity. Enabled by default.
- 5999962: MS Mincho, MS Gothic, their proportional variants, and MS UI Gothic now use Office glyph widths by default, including Japanese names and decomposed voiced kana. CJK substitute outlines keep their original size during canvas painting. Rust `DocAttrs` literals must set `canvas_clusters`.
- 29dc450: Text with Word's classic shadow draws it instead of an empty Word 2010 shadow, a Word 2010 shadow no longer adds a classic one and keeps its own settings, and a content control's data binding is no longer replaced by its Word 2013 copy.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- 533fb57: The native DOCX engine now enforces the worker heap limit: a call past it fails with the same out-of-memory error as wasm, and its object refuses later calls. A limit turns heap counting on; without a limit or `startHeapCounting()`, counting costs nothing.
- 56c2c6c: Native docx page PNGs draw SVG, EMF and WMF pictures. A picture the renderer still cannot draw rejects `renderPng` with the new `picture-unavailable` code instead of leaving it blank.
- f44c229: Non-breaking hyphens draw and measure with the font's hyphen glyph when the font has no dedicated one, instead of a missing-glyph box. They still never break a line. Rust `TextRunPrimitive` and `GlyphRunPrimitive` literals must set `paint_text`.
- ce686a8: Footnote and endnote reference marks in the document view now print the note's number, in its format and from its starting value, as the note area shows it, instead of its internal id, also while the per-revision accept/reject preview hides or shows a reference.
- b312d8c: Widens autofit table cells with `noWrap` when room permits and wraps text at the resolved cell width when constrained. Rows retain paragraph spacing, line height, and cell margins by default.
- 58f213a: Paragraph offset docs now count leading block embeds: in a paragraph that follows one table, offset 0 is before the table and the text starts at offset 1; each further leading table or block content control adds one.
- 3936cdb: The DOCX editor loads one engine wasm module instead of also fetching the layout module on the main thread and in its worker. Standalone font measurement now works beside an open editing session instead of throwing.
- fa08d5d: Ligatures such as fi require document opt-in, matching Word. Contextual alternates follow the document too. The caret and selection land between a ligature's letters, and selecting a field result covers all of it. Set new fields in `TextFormatting`, `RunFormatting`, `DocAttrs` and `DisplayTextContractMetadata` literals.
- 3a0020d: Typing in an empty paragraph that is followed by a column break and a page break no longer adds an extra page.
- 4dc30ef: A page break that follows only a floating picture or shape now starts the next page with the text after it, as in Word, instead of leaving that text behind on an extra page.
- 01ce3ff: A page or column break between runs of a paragraph that also holds a field, hyperlink, content control, tracked change or equation now stays in its paragraph on save when its place is certain; otherwise it moves to the next paragraph, as before.
- 61f3ae2: In documents saved by Word 2013 or later, a paragraph that starts its own page (Page break before, or a page break at its start) no longer keeps its space before at the top of the new page, matching Word.
- 5a6445d: A line that fits on the page in Word stays on the page instead of moving to the next one because of the spacing below it.
- 45954df: Worker-editor pages now sit on whole device pixels and match their canvas size exactly, so page text is shown 1:1 instead of slightly resampled at 100% zoom on every display scale.
- ed0a3ce: DOCX Arabic, Syriac and Devanagari now paint the glyphs measurement shaped, so words join on screen, including words split across runs that differ only outside the complex-script font.
- 0cc6839: Fixes painted text and list marker positions for paragraphs with negative inherited indents.
- f0c1835: Saving a comment that holds many bookmarks no longer slows down quadratically with the number of bookmarks.
- a159be8: The docx parser and writer are compiled for size instead of speed, which makes the docx engines smaller to download; edit, layout and text shaping stay compiled for speed.
- f32900e: Opening documents with deeply nested alternate content around many elements no longer slows down quadratically.
- fc2d6cf: Pasting text with more than 300 formatted runs no longer stalls the editor: such a paste inserts its text without run formatting, as earlier releases did, and offers no Paste Options.
- 934104f: A table pasted from another document lays out with this document's Word compatibility mode, as Word shows it once saved, instead of the source document's, so it no longer shifts left by its cell margin.
- 22fc562: Clearing or changing character spacing, scaling, kerning or raised text, and clearing a theme font, no longer rebuilds the paragraph on save, so its hyperlinks, smart tags and drawings are kept as they were.
- 7796969: Typing next to a field whose begin, code, result and end all sit in one paragraph no longer rebuilds that paragraph on save, so its other content is kept as it was.
- 101fbe9: Documents with a picture beside text in equal-width columns of a continuous section lay out again instead of failing.
- 4761a87: Shape geometry, rotations, image transforms and drawing arcs in documents are now computed bit for bit the same on WebAssembly and on native targets, ready for the native engine. WebAssembly results are unchanged.
- c2f553d: The caret now moves with prepainted text while you type, at its real height, and settles when layout arrives. Moving or blinking the caret no longer causes a page layout.
- 48c6d3c: Opening a Word document downloads about 4 MB less by using a smaller module for caret and selection queries.
- 27cfa5d: Formatting changes now save correctly in Word documents that contain a literal `>` in an attribute value.
- 857b6ea: README corrections: headless editing is `createYrsSession` from the package's `yrs` entry and `session.openDocx`, not the unexported `EditSession`. In the docx README, `@betteroffice/fonts` comes with the package and only the CJK and international packs are optional.
- 6b80d49: Reads no longer refuse documents with tracked paragraph splits and merges. They show pending paragraph-mark revisions as accepted in the accepted view or as rejected in the original view, keeping the following paragraph's id when paragraphs join.
- c98f495: `renderPng` with no `fontProvider` gives fonts the bundled set doesn't carry the last-resort face in the browser, as the native engine does, instead of estimated metrics.
- 7ad595e: `renderPng` with no `fontProvider` keeps measured metrics for symbols no face covers, so such a paragraph no longer wraps on estimated widths.
- 17c7d6e: PNG export from a session bootstrapped from another, such as an agent preview, draws EMF and WMF pictures as the seeded session does, instead of dropping their text and bitmaps on the native engine.
- 4b0842b: Restyling a paragraph now updates inherited field result formatting immediately while preserving explicit field result formatting.
- f30d46e: `set_paragraph_style` keeps borders, spacing and other properties inherited from the new style when saving an unnumbered paragraph, so later style changes continue to apply.
- bb1207f: Right aligned tab stops written as `right` in the document now keep the text after them on the same line, so table of contents page numbers no longer wrap onto a second line.
- 875e0d6: A table row now stays with the next row only when its first cell is set to keep with next, as in Word, so tables fill the page instead of moving whole to the next one.
- 5e26101: Text without its own font size now uses its style's size instead of the paragraph mark's, and table of contents entries no longer grow taller from their tab, page number or link style size, matching Word's line heights.
- 94093ba: `parse_docx_s4` no longer fails on an unreadable relationships part other than the document's own. It reports a warning and leaves that part's references unresolved. Rust `S4Projection` literals must set `warnings`.
- 9ab2b61: Fonts named "Sans Serif", such as Microsoft Sans Serif, now fall back to a sans face (Arial widths in Word documents) instead of Times New Roman, so text using them measures and wraps like Word.
- 524652d: A page or column break that an edit moves to the start of the next paragraph is now saved there instead of being dropped, in paragraphs that start with a plain run.
- 5b6aed8: Saving a document with many comments no longer slows down with document size for each comment.
- 55ef1d4: Saving an edited paragraph keeps a page break before, a text direction and a snap to grid setting that are explicitly switched off.
- 1a76823: Saving keeps the paragraphs beside a comment that ends at the start of a paragraph unchanged.
- cfdeb9e: Saving a document after an edit that changes many paragraphs, such as clearing formatting over the whole body, is much faster on large documents. Saved files are unchanged.
- 7599ffb: Speeds up repeated DOCX saves.
- 365b54f: The DOCX paragraph save plan now lists `touchedParts` sorted by part path, with each part's paragraph ordinals ascending, so the same edits give the same plan in every session. Saved files are unchanged.
- 60aeefa: Speeds up the first save after editing a large document.
- fc50302: Speeds up DOCX saving without changing saved document bytes.
- c3a8e27: The idle save preparation after a document opens runs in short slices that yield to typing and page requests, instead of one long step right after the first page appears.
- 734d754: Editing a document that ends with a page break no longer rewrites the whole body on save, so untouched paragraphs keep their tracked changes, proofing marks and other formatting.
- cda31aa: Saving a document records paragraph ids in linear time instead of comparing every saved id with every live paragraph. At 5 MiB this step drops from about 2.7 s to 63 ms on native and 4.9 s to 0.2 s on wasm; output is unchanged.
- c8e95a2: Tab and Shift+Tab move between table cells from inside a block content control, table commands work there, and Tab into a cell that starts with a control lands in it, instead of inserting a tab or losing focus.
- 0499bb2: Documents with a table cell whose only content is a block content control now open in the worker editor instead of failing with a load error.
- bb08976: Fixes section page sizes, margins and columns for section breaks inside block content controls. Rust literals must set `LayoutOptions.physical_section_page_margins` and both `footnote_widths` and `endnote_widths` on `NoteSeparatorHeights`.
- 8c6a8a7: Odd page and even page section breaks into a section that restarts its page numbering now decide parity from the restarted number, as Word does, so no extra blank page is added when the restarted number already has the right parity.
- a711586: When a DOCX is first loaded for editing, equal attribute keys and values share one allocation. Memory retained after open drops by 1 to 6% on large real documents (10% on a text-heavy synthetic 5 MiB file). Peak memory and saved bytes are unchanged.
- 84b271b: Opening a DOCX keeps equal embed keys and values in one shared allocation: retained memory after open falls 7.8 to 12.0% on the two largest public test documents and 29.2 to 30.5% on a 5 MiB synthetic document, native and wasm. Saved bytes are unchanged.
- 8b8cee7: The docx session's story segment digests are now the same in the browser build as in the native build.
- 2a45e05: Comments, links or embedded content whose text looks like a very large session id no longer stop a session from adding comments, splitting paragraphs or inserting tables.
- 6f65928: Fixes comment and tracked-change ID reuse when reopening with the same `clientId` from a checkpoint containing the client's earlier comments and tracked changes.
- c08727c: A comment or other text that looks like a very large editing id no longer makes the editor reuse the id of an existing comment or paragraph.
- 3789492: Shapes, SmartArt and shape text now use the document theme's colours instead of the Office 2013 palette. Shape outlines and SmartArt text without their own colour use their style's line and font colours.
- 670abd0: Smaller DOCX engine download: rarely used sorts share one implementation, cutting about 42 KB (brotli) from the editing engine module.
- 946f6f5: Picture fills in SmartArt now resolve against the diagram drawing's own relationships, so they draw instead of failing the page natively and falling back to a solid fill on canvas. Pass a media map or `None` before the context in `parse_smart_art_from_drawing`.
- 308f7b3: Preserves SmartArt during agent and editor saves, including resized diagrams and large source payloads. `Shape.drawingXml` or `Shape.drawingRunXml` stores the source once; `Shape.drawingModel` tracks frame edits. Enabled by default. Rust `Shape` literals must set `drawing_xml`, `drawing_run_xml` and `drawing_model`.
- 3789492: Each shape of a SmartArt diagram shows its own text, and shapes without text stay empty, instead of every shape repeating the last shape's text.
- 3789492: SmartArt text now sits in its own text box with Word's rotation, bullets, spacing and colour-scheme text colours. Shape fills, lines and shadows keep their transparency and size, line arrowheads draw, and more preset shapes render.
- 35a4fc2: Editing the first or last paragraph of a field that spans paragraphs, such as a table of contents, no longer saves the field without its end or with one end too many.
- ec58a7d: Typing in documents with very many table cells is faster: a story change check no longer rescans every story when nothing has changed.
- 514e876: Story checksums use constant memory, so long documents no longer exhaust the WebAssembly engine's memory and stop the editor. Checksum values are unchanged.
- 67388a5: Paragraph styles whose `numPr` has no nonzero `numId`, such as Word's Subtitle, now apply without being mistaken for numbered styles. Truly numbered styles remain unsupported by the edit batch.
- bbac3e7: Fixes collaborative table editing where splitting a cell again after a collaborator removed the previous split cell made the new cell invisible, and where redoing a shared table deletion left nested cells visible.
- ceb5208: Table rows that start or end with skipped grid columns now place their cells in the right columns, as Word does, instead of shifting them to the left.
- d0fb8c1: Table column borders and the table's right edge can be dragged to resize columns again in the default worker editor. Handles follow the borders at any zoom, and a drag is one undo step.
- e2acb8e: Table rows that turn the repeated header or the no-split setting off explicitly now keep that setting through a save instead of losing it.
- 3056f24: Table row borders can be dragged to set a row's height in both docx editors. The height saves as an at-least `w:trHeight`, and a drag is one undo step. Adds `set_row_height` to the engine.
- 298152c: DOCX tables now show the cell shading and borders of their table style's conditional regions, such as header rows and banded rows. A `tblLook` with named attributes is read from those alone; its hex value applies only without them. Saving keeps these as style formatting.
- c74b2b8: The docx editing engine is smaller to download.
- c2e450c: Text boxes take the document's default East Asian language, so Japanese and Korean text boxes draw with their own CJK face. A font used by several CJK scripts puts the document's own script first.
- c87ef90: Text boxes apply all package paragraph and character styles by default, including inherited fonts, colors, languages and spacing. Shared state preserves these styles across peers and payload edits without changing saved payloads. `font_preflight` includes styled text-box faces and inherited language scripts.
- 0bee43d: Text runs drawn without shaping carry the script faces their paragraph needs (`scripts`), so the native renderer requests the Japanese, Korean or Traditional Chinese face the browser path already chooses. Rust `TextRunPrimitive` literals must set `scripts`.
- 7774f6c: Run fonts that name both a font and a theme font now use the theme font, as Word does, while saving keeps the authored font attributes.
- 59914af: Opening a document whose table of contents uses a sized hyperlink style no longer re-reads and fingerprints the whole document before the first page is laid out.
- 689a679: DOCX toolbar icon buttons no longer inherit the browser's default `2px outset` border or ButtonFace fill in hosts that do not load Tailwind preflight. Explicit `border` and `bg-*` utilities still win.
- dd8824c: Rejecting a tracked formatting change keeps a field's result, and pasted tables get their own revision ids. A suggested hyperlink over a field result throws `SuggestedFormattingOverContainerError`. Direct host replace, delete, `formatText`, `setParagraphStyle` and `setContentControlText` edits over a formatting suggestion are refused as tracked revision conflicts.
- 6f381d7: A line break or a comment anchor inside a tracked change was lost from the saved file when its paragraph was edited.
- d55af86: A footnote or endnote reference lost its revision when its paragraph was edited: a deleted reference came back as live. It now keeps its revision, formatting beside it is usually saved, and one suggested for deletion inside a field result stays in the file.
- 0f9f39e: In DOCX, the mark after a tracked inserted or deleted paragraph is drawn from the document's own default-family face when the document uses it and that face is loaded whole, and by the browser otherwise.
- 6091ab3: The editor now loads the fallback font for Chinese, Japanese, Korean, Arabic or Hebrew text typed or pasted into a document that had none, instead of drawing empty boxes until the document is reopened.
- 675b859: After each keystroke in a long document, tracked changes are read again only for the parts of the document the edit changed, and content controls and page headings are rebuilt only when something they depend on changed.
- 16316e4: Typing in a document body no longer briefly shows a line with its characters shifted.
- 8b78827: The worker-only editor now gives pages it has not built yet a plain text mirror, so screen readers and find in page reach the whole document. New `unbuiltPageMirror` option: `'text'` (default) or `'off'`.
- d1fff89: DOCX saves keep untouched paragraphs unchanged after more agent and editor edits: inserts next to tables, content controls, bookmarks and comment ranges, and cell merges in plain tables. Text edits keep a direct automatic text color and the original runs.
- f8c262a: DOCX saves keep untouched paragraphs in more documents: Word 2007 files, documents with a default namespace on the root, table of contents page fields next to an edited label, text boxes beside edited text, and grouped text boxes.
- dab515e: Collaboration update listeners now run after each engine call returns instead of inside the document transaction, so a listener can read or edit the session, and a listener that throws no longer stops the others from receiving the update.
- f428dee: Reading only the document version no longer builds the whole body text, which speeds up fast typing in table cells of very large documents.
- c0fc51b: Text of grouped shapes inside table cells with vertical text is visible again instead of being clipped away.
- 981a867: Generated keys and nonces on the wasm build use the platform's random generator when the host provides one, and the full 64-bit range either way, as the native build does.
- 5c79fa5: Runs that ask for discretionary ligatures in Word's spelling, such as `standardDiscretional`, now shape with those ligatures and keep the setting when saved.
- 51969ae: In the worker editor, clicking or moving the caret onto a line with a content control no longer sends the caret to the start of the document.
- 0c57a22: Numbers and bullets on list paragraphs without a hanging indent, such as numbered headings, now sit where Word puts them: the marker starts at the paragraph indent and the text starts at the next tab stop, so wide numbers no longer overlap the text.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- b8395eb: `fontPackDiagnostics()` names installed font add-ons that cannot be used (another release, missing files, unreadable manifest). Native packages also warn once per pack with code `BETTEROFFICE_FONT_PACK`. Exports keep substituting those faces.
- 53502c6: Large bundled font faces decode outside the PPTX worker's engine, and registering a font in WebAssembly copies its bytes once, which lowers worker memory for CJK presentations. Rust callers must replace `EditSession::register_measure_font` with `register_owned_measure_font` and pass a `Vec<u8>`.
- 58a8ca6: Bold text in a light family such as `Calibri Light` now draws the bundled bold face instead of the regular weight, where the substitute has a bold face in that style. Such text gets heavier and slightly wider, so lines can wrap differently.
- 21a60e5: The DOCX editor keeps one copy of each bundled font instead of several, which lowers memory while opening and editing documents, most for CJK documents.
- 37199d9: Ships the same Latin and RTL faces in a smaller compressed install by default. Existing providers decode faces on demand, and DOCX reuses each face across fallback registrations.
- 23825ed: Screen-reader links in DOCX only expose safe targets, whatever their source. Following one from the keyboard or a screen reader opens it in a new tab without an opener, and an internal link moves the caret to its bookmark.
- eb5c453: DOCX and PPTX native sessions can release their observers and memory after an engine failure. The DOCX worker reports failures promptly and passes along queued collaboration updates.
- 681b02e: A Rust panic in a native engine now fails its session as a trap, as on WebAssembly, instead of aborting the process. The engine object that panicked refuses every later call except free.
- 6378188: Worker sessions now run on Node.js >= 20.16 / 22.3 through `worker_threads`, keeping the process alive until disposed. DOCX worker editing needs `OffscreenCanvas` and fails with a clear error without it (Node.js, Bun, Deno); open, read and save still work.
- 842d624: Substituted Office fonts, including Aptos, Arial Narrow, Cambria and Verdana, measure at the real font's glyph widths and line heights, so text breaks like Word and PowerPoint. Legacy names such as Tms Rmn and Helv also resolve. Set `substitute_scale` in `TextRunPrimitive` literals.
- d56440d: In Safari and WebKit, apps that bundle the editors with ES module workers (Vite `worker.format: 'es'`) could run a worker twice and fail on its first command. Each worker entry now loads its code once.
- 351f13c: DOCX PNG export rejects with `canvas-unavailable` in runtimes whose canvas has no 2D context, such as Deno, instead of failing while drawing, as XLSX and PPTX export already do.
- f1e7906: Adds experimental `fontPreflight` and `preloadPreflightWasm` for the active slide and the opening sheet, without opening the editing engine. DOCX `fontPreflight` answers now follow the engine for notes, the main part, numbering, theme script fonts, style defaults and table columns.
- c14aa20: README corrections: the docx package lists `@betteroffice/fonts` as a dependency, not an optional peer; the xlsx and pptx locale READMEs show the German result of a German lookup and say that untranslated strings appear in English.
- 486e205: The WebAssembly engines are built with a single codegen unit, so the optimizer sees each crate whole and the engines download smaller.
- d1166bc: `Presentation::save` in Rust and `Presentation.save` in Python succeed after slides are deleted and prepare fonts for added slides. DOCX layout limits a section's column count to what Word supports, so a very large count no longer stalls `Document::layout`.
- 7cf70f8: Worker entries no longer import the module that constructs their own worker, so Next.js (Turbopack) production builds of apps that use `./worker` finish instead of hanging.
- 55c25ba: Worker files and main-thread entries import no private `#` specifiers, so worker sessions open from a CDN or with an import map, without a bundler. On Node.js, a worker thread that fails to start now fails the session instead of throwing synchronously.
- 5013cfc: PNG exports draw CJK text and other font styles correctly when a supplied font covers only Latin text or a single style.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- 974d3ab: The first picture bullet in a document's numbering now takes up its space at the start of the first paragraph, as in Word, including when that paragraph is in a table. Rust literals must set `NumberingDefinitions.first_picture_bullet` and `ParagraphAttrs.leading_inline_box`.
- 1175683: TIFF pictures whose decoded size their dimensions don't bound, such as JPEG-compressed ones, are no longer decoded, keeping memory use predictable. Adds `tiff_bounded_pixels`. DOCX opens charge a per-document TIFF pixel budget. VSDX rendering skips TIFF pictures.
- 6478dec: The first save after editing is faster by warming the save path in the background when the editor is idle.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- 763916f: Number format codes in styles and chart caches are read and written as `ST_Xstring`, as Excel does: its `_x000a_` line break reads as a line break, any format set through the API saves as valid XML, and a literal `_xHHHH_` round-trips.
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
- eb6df55: Removes text-only runs emptied by direct text edits when saving DOCX files. Runs that were already empty or contain other content are preserved.
- 673dea7: Preserves plain line breaks, automatic table cell shading, and parent comment reference formatting when saving edits. Replies use the document's comment reference style or inherit the parent's reference formatting.
- c3eaf80: Text with automatic color now turns white on dark text boxes, shapes, shaded paragraphs and shaded runs, and stays black on mid tone table cells, matching Word.
- d211451: Chart data labels in Word documents use the number format the chart's values were saved with when the labels name none, so a percentage chart's labels read 20.8% instead of 0.2, as in Word.
- f9f560c: Comment cards now match the tracked change cards: the same header with avatar, name and time, icon buttons for resolve and more options, a compact reply field and matching buttons. Resolving, the menu and replies work as before.
- 3fe4c80: Documents lay out every page when font downloads fail or no font provider is configured, with long paragraphs wrapped on fallback metrics. The font fallback warning is logged once per editor.
- cc9f38c: Saving formatting changes in DOCX paragraphs with many short runs is faster.
- 03591d5: Paragraph reads now include resolved outline levels and list markers in accepted and original views. Story reads report header and footer visibility when a complete layout of the current version is available.
- c8c5d64: Preserves authored font slots and language when edits rewrite or split DOCX runs. Inserted paragraphs that copy a neighbour's formatting retain its authored fonts without adding resolved theme fonts or inherited script slots.
- e4cf080: Saving an edited document is faster, most on documents with many pictures: the editor reads the original package once per opened document instead of parsing it again for every save.
- 8c056d3: Documents set in Segoe UI Light, Semilight or Semibold, directly or through the theme fonts, now use the line height Word uses for those fonts, and Light and Semilight text keeps Word's narrower letter widths, so pages break closer to where Word breaks them.
- 5f4a899: Table cell text now ignores the section line grid by default, preventing oversized rows. Documents with `adjustLineHeightInTable` enabled retain cell grid snapping.
- b2fa7b8: Uses Selawik for upright Segoe UI families by default, preserving their weights; italic Segoe UI keeps a real italic fallback face. Adds Office-aware `resolveGlyphFallback` and `resolveGlyphFallbackFace` coverage for characters absent from Selawik in Word and PowerPoint previews.

## 0.5.0

### Minor Changes

- 43f168f: **Breaking:** Code that implements `YrsSession` from `@betteroffice/docx/yrs` must add its new members; `insertText` and `deleteRange` now return `YrsReplaceReceipt`, which extends `YrsRevisionReceipt`.
- 9d18c7b: Adds opt-in `insert_section_break` and `set_section` edits with section listings in `office_outline`. DOCX sessions add `insertSectionBreakAfter`, `setSectionProperties` and `listSections` for section starts, orientation, page size and margins.
- c688743: Collaboration adds experimental replicas whose state lives in a worker (`createAsyncCollaborationReplica`, `AsyncReplicaAdapter`) and opt-in chunked initial sync (`syncChunkBytes`, `maxSyncBytes`). Offline edits converge after reconnecting, and updates over 64 MiB are refused.
- 7a78494: Inline pictures can be dragged to a new text position, including right-to-left text. A drop caret appears when available, the move is one undo step, and Escape cancels. Suggesting mode and collaborative sessions do not move inline pictures.
- c688743: The worker engine adds opt-in `DocxSourceWorkerClient` from `@betteroffice/docx/worker`, WOFF and WOFF2 font environments, `listStories` and `readStories` session reads, and content control and image selection reads.
- 5455c30: Adds the `@betteroffice/docx/worker` entry point for the worker editing session: `createDocxWorkerEditSession`, `createDocxCommandConnection`, `DocxSourceWorkerClient` and the command protocol types.

### Patch Changes

- 632b42e: Adds comment discovery through `office_outline` with `story: 'comments'` and `reply_comment` and `resolve_comment` operations in `docx_edit`. Adds `updateComment` to DOCX sessions for metadata edits.
- efa2982: Charts draw a quoted or escaped `%` in a number format (`0.0"%"`, `0.0\%`, `0.0[$%]`) as literal text instead of scaling the value by 100 and adding a second `%`.
- a83a9ba: A collaborator whose editor reconnects with the same client id shows their caret right away, instead of a frozen or missing caret for up to 45 seconds.
- 6690097: In the worker-only editor, a collaborator's name shows again next to their caret when they move it.
- 814b976: Saving after inserting paragraphs and adding a section break now keeps untouched content exactly as it was, including cell shading, connectors and drawings. If the section boundaries cannot be placed safely, the save is refused instead of rewriting the document body.
- d31f5ae: Bookmarks keep their ranges through typing, deletes, paragraph splits and merges, and accepting or rejecting changes, so saved cross-references and TOC targets point at the right text. Splits no longer duplicate a bookmark, and merges no longer drop one.
- 5c2d4a0: Typing in very long documents is faster: the toolbar's link and tracked-change state is now read from the paragraph at the caret instead of the whole document.
- 1af18ef: Moving the caret and typing in long docx documents resolve the caret position once per document version instead of walking the story again for every selection, sticky-position and frame lookup.
- a3d6f65: Clicking in a long document places the caret right away from the page already on screen, instead of waiting for the editor to finish laying out the selection, and typing straight after a click starts echoing sooner.
- 072bff8: Collaboration joins on the worker editor apply a room's history in a few merges instead of one merge, layout and paint per retained update.
- b63a700: A `CollaborationProvider` on the worker editor's replica runs its sync protocol and presence in the document worker. The main thread forwards transport frames undecoded, one message per burst, and a burst of edits merges as one change. Its API and transport contract are unchanged.
- 8275f83: Continuous multi-column sections now balance at the half-way line when line heights are fractional, so equal lists split evenly across the columns like in Word.
- 08c51da: Typing in long docx documents with many list or contextual-spacing paragraphs no longer re-measures every such paragraph on each key: unchanged paragraphs keep their measurement.
- 608a4b3: Typing in long docx documents no longer re-decodes the measurements of unchanged paragraphs on every page it redraws: frames reuse their converted extents.
- 4431638: Typing right after a click on a long document shows its characters immediately.
- 92cfe52: Typed characters appear immediately in more places: centered headings, the last line of justified paragraphs, and text set in fonts with ligatures such as Calibri.
- dfad2a2: Typed characters appear immediately in more Calibri text: lines with pairs such as "tu" or "it" no longer wait for the layout reply.
- d7027be: Pressing Enter at the end of a heading starts the next paragraph in the heading style's next style (usually Normal), as in Word, so typed text no longer comes out as heading. Enter inside a heading keeps its style.
- c688743: Rendering and layout match Word more closely: preset shapes and colors, grouped, VML and text box pictures, charts, table borders, autofit tables and row splits, notes, columns, and page and section breaks.
- c688743: Opening, typing, deleting and reviewing suggestions in long documents are faster, and destroyed sessions release their memory.
- c688743: Saves keep untouched XML, comments, bookmarks, permission ranges, languages and direct formatting. Opening a non-DOCX or malformed package fails instead of showing an empty document, and concurrent table edits, undo and out-of-order updates no longer break collaborating replicas.
- 91287cd: A paragraph that moves to a new page below a floating caption or picture now starts at the top of that page, so documents with captioned photos lay out with fewer pages.
- f0f4d5c: Floating pictures can be dragged in the default editor with a dashed preview, Escape cancellation, and one-step undo. Drags follow paint order, track scrolling and zoom changes, and cancel when leaving editing mode; pictures in cells or text boxes retain their existing pointer behavior.
- 9b4e48d: Footnote-heavy documents whose reference lines keep moving between pages no longer reserve note space on pages whose notes moved away, so they lay out with fewer, fuller pages.
- 2d6a44f: Saving an edited document keeps untouched pictures exactly as authored, including VML horizontal-rule pictures, when their size or spacing is not a whole number of pixels.
- c5f2b75: Saving or opening a very large document no longer ends the editing session after 60 seconds: the document worker reports progress while it works, so the watchdog only fires for a worker that has really stopped responding. Saves also skip a redundant package reparse.
- 1f6f8cc: Pressing Enter in long single-section docx documents no longer lays out the whole document again.
- dc2ed15: Saving an edited paragraph now rewrites only the runs and properties the edit changed, so its untouched runs keep their original XML.
- 66a06e4: The accessibility page mirror now updates in place after an edit: only the blocks whose content changed are rebuilt, and blocks that only moved get their document positions shifted. On large documents this removes most of the per-keystroke main-thread layout and style work.
- b37ed64: Editing one footnote preserves the original XML of untouched footnotes and separator notes when saving.
- f07de43: Section page borders now render, and list bullets set in Wingdings draw their intended shape, such as checkbox squares, instead of a round bullet.
- f2de9e9: Picking a paragraph style now replaces the old style's text formatting with the new style's, including text typed into an emptied heading. Direct character formatting is kept.
- 92cbda8: Preserves picture aspect ratio locks through editing and exposes `noChangeAspect` on image models and worker image geometry by default.
- 308aae2: Preserves hyperlink history, source row attributes, and attributes on `none` and `nil` borders automatically when saving DOCX edits.
- c7bf7cb: Saving long documents is faster and needs less memory: a save before any edit no longer rereads the whole file, and save planning hashes and matches paragraphs more cheaply. Saved files are byte for byte the same.
- a7718b8: Saving again after editing a table cell or a block content control now keeps the edit, including undo, redo and collaborator changes, when the editor was opened from a parsed document.
- d488ffd: Moving the caret or changing the selection in a long document builds the next frame from the pages and part geometry already sent, instead of re-encoding the whole document.
- 74e227b: Paragraphs that hold only spaces beside their own floating pictures now take the height of their paragraph mark, so the text below them starts where Word places it.
- 206292f: EMF, WMF and SVG pictures now paint in the worker-only editor instead of leaving empty space.
- 4025978: Saving an edited simple table now rewrites only the cells and rows that changed and keeps the rest of the table's source XML. Table captions and descriptions are kept on save.
- a5a589c: Saving a document now keeps table rows that skip leading or trailing grid columns (`w:gridBefore`, `w:gridAfter`) together with their widths, so those rows keep their position and shape in Word.
- 5e3a968: The toolbar lists the document's paragraph styles and fonts when the editor opens a parsed document (the `document` prop or `loadDocument`), as it does for a file opened from bytes.
- c46bf7f: Saved tracked changes get a small Word revision id, one per revision, instead of an id past Word's 32-bit range.
- 9d85535: Typing and deleting text in long docx documents no longer re-reads the whole story for every key: the edit reads the formatting around the caret from the paragraph index instead.
- 7c307be: Paragraphs that hold only a legacy horizontal-rule picture now take the rule's own height, as in Word, so footers led by such a rule stay inside the bottom margin and no longer push body text to the next page.
- 9a62f65: Legacy VML text boxes now show their text, fill and outline in the body and headers, and text after an inline text box no longer repeats the text before it. `OpaqueDrawingContent` gains an optional display-only `textBox` shape.
- 3690563: The document worker file is now `docxWorker.mjs` (was `residentEngineWorker.mjs`) and its thread is named `betteroffice-docx-worker`. Lazy chunks use hash-only names. Bundlers that copy or allowlist the worker file by name need the new name.
- c7a0b66: Copy and cut now keep pictures in the default docx editor and reject unsupported mixed selections before cutting. Pasting into the same or another editor adds an independent picture with its own media, and other apps receive the picture as HTML.
- 92cbda8: Floating picture resizes save position and size together, and locked corners shrink along either axis. Rotated pictures keep selection without resize handles. `insertImage` locks new pictures by default while preserving explicit unlocks.
- 4bffe0d: Fixes Backspace after tables leaving an invalid caret and Backspace between tables deleting table content. Backspace now moves into the previous table's last cell, and forward Delete preserves table boundaries.
- f9d9d72: Workbooks with sized hidden rows or columns checkpoint their recovery state again, and recovery keeps undo history after row inserts above row default styles. A checkpoint that cannot be captured is retried while the session keeps working.

## 0.4.3

### Patch Changes

- d8fe3c0: Documents open faster, especially ones with many comments.

## 0.4.2

### Patch Changes

- 08c4763: Paragraphs lay out closer to Word: words across formatting runs, list numbers wider than their indent, `w:start`/`w:end` indents and bordered hanging indents. Picture outlines now paint.
- 9c21cb8: Accepting, rejecting or undoing a proposal no longer stalls for up to 1.5 s on large documents, and tracked replacements apply faster.
- 4e6a9e4: The first page shows sooner on long documents.
- 195380d: While a long document lays out, pages that are not final yet show as placeholders instead of partial content.
- 4f10593: Repeated saves after adding a reply comment produce the same markup.
- ba93cf9: With `experimentalWorkerOpen`, read-only editors serve proposals, overlays, navigation and `search()` from the worker. New ref methods `getParagraphIdentities` and `resolveParagraphAnchors`; synchronous members that need the document throw `DocxReplicaNotReadyError` until it loads.
- 380dfac: Saving keeps what you didn't edit as it was, including inherited formatting, link targets and rich comments.
- dcbc90b: Documents open faster.
- 4b5f430: `preloadDocxEngine()` and `experimentalPrewarm` compile the engine once and share it with the preloaded worker, which retries an interrupted download.
- ac0a55f: Tables lay out closer to Word: autofit column widths, floating tables across pages, partial cell margins, bordered table height and vertical text in merged cells.
- 4797db4: Tracked changes and content controls nested in each other keep their text.
- 1037096: Long documents finish layout sooner.
- 5ff39d2: With `experimentalWorkerOpen`, "Page X of N" shows the saved page count until layout finishes.
- ed29b59: Typing responds faster in long documents.
- a0ea217: With `experimentalWorkerOpen`, the `previewFirstPage` preview runs in the worker and shows only final pages; `onFirstPagePainted` waits for one.
- bbfdeb2: With `experimentalWorkerOpen`, host proposals appear and decisions apply faster.

## 0.4.1

### Patch Changes

- 66d0d66: A comment with ID 0 can now be re-anchored with `setCommentRanges` and keeps its range when saved after an edit elsewhere. Comment ranges, bookmarks and notes without a `w:id` are now ignored instead of being read as ID 0.
- ff24d4d: Overlapping comments and comment ranges that span several paragraphs now keep their full extent when the document is saved after an edit elsewhere.
- 9d8c52e: Accepting or rejecting a paragraph mark and the rows of a table after it now gives the same result in any order, also when the rows carry different tracked changes.
- 2624099: Opening a document that declares thousands of embedded fonts no longer freezes the page. At most 256 embedded font faces per document are registered.
- 37a8ff8: A header or footer field whose code runs over paragraph marks now shows its paragraphs as one line, as Word does, so it no longer makes the header taller and shortens every page.
- 36ab3fe: Text now wraps beside a floating table wider than half the column that is anchored to the margin or names no horizontal anchor, as in Word, instead of running full width under it.
- 55d0103: Body text now keeps clear of floating images, shapes, text boxes and tables in headers and footers that wrap top and bottom or span the text column, as in Word.
- 4f2fcca: An inline picture alone on its line now gets the extra room of 1.5 or double line spacing below it, as in Word, so pages with such pictures break where Word breaks them.
- d83c2fd: A paragraph set to keep with the next one inside a table cell now stays with it when the row breaks across pages, as in Word.
- 81f0e0a: A table row set to keep with the next row now stays on its page when the first lines of the next row fit below it, as in Word, instead of moving with the whole next row.
- 74322c9: A keep-with-next heading above a table now stays on its page when the first lines of the table's first row fit below it, as in Word, instead of moving to the next page with the whole row.
- dd21fb2: A table row whose minimum height is taller than its content now moves whole to the next page when it does not fit, as in Word, instead of splitting across the page break.
- c58aebc: The module-level measurement font helpers now throw an error instead of crashing the wasm module when called while an editor session is open.
- ece75fd: Jumping to a proposal or paragraph no longer freezes long documents while the target is resolved. New `YrsSession.paragraphIdCount` counts the paragraphs of a story that carry an id.
- c3ebdd0: Comments anchored inside a table cell or a block content control now keep their ranges when the document is saved after an edit elsewhere, and can be re-anchored with `setCommentRanges`.
- fd3f7d4: A keep-with-next paragraph followed by a paragraph that starts a new page now stays on its page, as in Word, instead of moving to a page of its own.
- 2e160a2: Screen readers can read the text of every page again, including pages outside the visible window. Adds `reduceMirrorToText` and `buildMirrorPageText`.
- 90033fe: Saving no longer adds zero wrap distances or a zero effect extent to a picture that had none, so inline pictures keep their position in LibreOffice after a save.
- e8fb199: Internal groundwork for applying host proposals in the background worker; nothing changes for editors yet.
- a4c31e1: Saving from the editor keeps every part of the document you did not edit exactly as it was, so content the editor does not model survives the save.
- 980b07b: The README's parse example now points at `document.package.document.content` for the body's paragraphs and tables.
- a135ac1: Closing the last editor now frees the memory used to cache paragraph measurements.
- 540af05: Large documents opened with `experimentalWorkerOpen` become ready sooner, with a shorter main-thread pause while the editor catches up with the worker.
- eeffc30: Saving from the editor no longer adds an empty paragraph after a document that ends in a table or content control.
- 7ab1ed4: Opening a large document spends less time committing its initial content, so it loads sooner.
- 28eaa43: Opening a large document spends less time preparing its source positions, so it finishes loading sooner.
- ff04916: The sidebar no longer re-reads a long document's unchanged paragraphs after each proposal or edit. `createYrsSidebarProjection` takes an optional `YrsStorySegmentSource` to read story segments through.
- 2988780: Opening a document no longer waits for the East Asian or complex-script fonts its text names but never uses, so the first page no longer waits on a large CJK font for Latin-only text.
- c407a61: A paragraph under widow control whose last line would carry over alone now takes one more line to the next page, as Word does, so page breaks match Word.
- 570f8bf: `withdrawProposals` now refuses with `tracked-revision-conflict` when a proposal's tracked change also holds edits made outside the proposals, instead of removing those edits.
- ae7ffb2: Internal groundwork for keeping host proposals in the background worker while a read-only document opened there has no main-thread copy; nothing changes for editors yet.
- 7eeada9: A WMF picture without a placeable header that sets a window extent but no window origin is now drawn instead of shown as a placeholder.

## 0.4.0

### Minor Changes

- e49077d: The DOCX editor now draws EMF, EMF+ and WMF pictures; one it cannot draw shows a placeholder and a `document.warnings` entry. The new `betteroffice-metafile` crate does the replay, enabled in `betteroffice-docx-parse` and `betteroffice-docx-edit` by an opt-in `metafile` feature.
- 3f1feb8: A superseded display-list query facade now answers from the live layout only within its own document line, never after the editor releases that document, and never across documents when no `line` is given. New `endDisplayListQueriesLine(line)` export from `@betteroffice/docx/layout/render`.
- 9ef6699: Add host proposals: `YrsSession.proposeChanges()` records a tracked-change batch outside undo history, and `setProposalStates()` previews accept/reject/restore via the new `revisionPreview` entry without changing the document. `getProposals()` and `YrsSession.onProposalChange()` read them; `DocxEditorRef`'s matching methods reach read-only viewers via the new `allowHostProposals` prop, off by default.
- 76026a5: Adds `withdrawProposals`, which settles finished host proposals as their decisions show, and `search: ''` proposals that fill an empty paragraph. Typing into an empty paragraph in the editor now takes the paragraph mark's formatting, as Word does.
- 0e8ca7e: Add `YrsRenderEnv.revisionPreview`, an opt-in map that lays out accepted or rejected tracked changes without changing the document. Plugin geometry follows a previewed decision once it is painted, and a paged export of a previewed layout is refused.
- 751515b: **BREAKING (direct wasm consumers only):** `apply_delete`/`apply_delete_profiled` take a third `count` argument; pass `1` for the previous behaviour. `YrsSession.applyDelete` is unchanged.
- ae13248: Adds opt-in `experimentalWorkerOpen` for faster DOCX opening. Off by default.

### Patch Changes

- f88ca8b: Accepting or rejecting a tracked change next to a table no longer breaks the document.
- 66f7145: Pages stay painted, and scroll-to calls land on target, when a host scales the editor with CSS `zoom` on an ancestor. New `effectiveZoom(element)` export from `@betteroffice/docx/layout/render`.
- 726c5b4: Bundled fonts configured via `configureDefaultFonts` load from the bundle instead of Google Fonts, matched by Word name or bundled name (e.g. `Gelasio`); a font with no bundled CSS match still gets its own bundled faces (e.g. Comic Sans MS).
- 81a2b31: Built display pages take much less memory, so very long documents lay out in the background worker instead of running out of memory. Rendering is unchanged.
- c64ae45: A page whose positions all shift by one delta now ships as a single run instead of one per primitive, cutting sync payloads from megabytes to kilobytes.
- 5f5d4f0: Honors Word compatibility settings for fixed paragraph auto spacing, leading spacing after hard page breaks, and contextual spacing in table cells. Documents without these settings keep their existing spacing behavior.
- b58c0b5: Fixes a memory leak that could retain an unmounted or replaced `DocxEditor` and its rendered pages.
- 110414c: Long documents show their first pages sooner after opening, since the first display build prepares only the pages it draws.
- 3d64f98: `proposeChanges` no longer rebuilds the document's text projection for every proposal in a batch.
- e4fd867: Highlights, remote cursors, table and image handles, link popups and comment cards now line up with the pages under a host's ancestor CSS `zoom`, and comment cards also at editor zoom other than 100%. `detectDisplayListTableInsertHover` takes an optional `buttonZoom`.
- a5b9424: Adds `preloadDocxEngine` and the `experimentalPrewarm` editor prop to prepare the editing engine ahead of opening a document. Both are opt-in.
- a72d500: By default, editors sharing a page keep fonts apart: `onFontsLoaded` and `onError` ignore other editors' font loads, and same-named embedded fonts no longer override each other and are released on unmount. Direct callers opt in via `createFontLoadScope`, `registerDocumentFaces` and `loadEmbeddedFontFamilies`.
- 384a90c: Show the full page number when a header or footer puts its PAGE or NUMPAGES field in a table, where every digit past the first used to be clipped. Superscript and subscript page numbers in headers and footers now stay aligned too.
- add4cdb: Adds opt-in `set_windowed_incremental_builds` to limit incremental rebuilds to the display window and caret pages. The editor enables this for edits and proposal decisions, rebuilds other affected pages in the background, and waits for exact visible proposal geometry.
- 2763a8e: Headers and footers now paint beneath the body, with watermarks beneath both, as in Word. Overlapping body content and controls receive clicks above header and footer content, while empty header and footer areas remain available for editing.
- a6ac04e: Resolving paragraph anchors and reading paragraph identities reuse one read of the document until it changes, so proposing many edits to a long document no longer rereads it for every anchor.
- ab5b7a8: Documents with footnotes or floating tables now relayout incrementally: an edit rebuilds only the affected pages and the float segments touching a changed block.
- 86fcf80: An edit or proposal round early in a long document no longer builds the display of every later page at once; pages away from the viewport stay unbuilt until they are needed.
- 0aa1c45: A heading kept with the next paragraph no longer moves to the next page when it fits there in Word: its spacing counts once and adjacent spacing collapses.
- 751515b: The legacy module-level font helpers (`clear_measure_fonts`, `register_measure_font`, `measure_paragraph_json`, `outline_glyph_json`, `loadGlyphOutlineProvider`) must not be called while an editor session is open; use the session's methods.
- 8a481c6: Embedded images stay compressed in the opened file until a page shows them. `createCanvasImageResolver` accepts a `media` source, and the new `mediaTokens` option (`DocxEditor`, `YrsOpeningOptions`), off by default, keeps images out of the shared document state.
- 42ce38a: Fix inflated table row heights and excess pages when cells have overlapping vertical merge ranges, including repeated table headers.
- adb33ac: Selection and story queries on large documents no longer trigger whole-document rework; the first read of every story after an edit was quadratic in story count.
- bf4471b: Pages scrolled past quickly while the editor was busy no longer stay blank when you scroll back to them.
- 00f5a64: With opt-in windowed builds, full rebuilds build only visible pages and the caret's page. `set_display_retain_built_pages` keeps every built page, and the editor sets it while a page widget has focus.
- b204133: Pages that stay unchanged across updates no longer keep whole earlier layout replies in memory, which lowers main-thread memory on long documents.
- b7f564a: Page canvas lookups (pointer routing, caret, selection, highlight overlays, table handles, viewport anchoring) now read a registry instead of scanning the whole pages subtree.
- b6c407c: Large documents now keep each page's accessible text in the DOM only near the viewport, on by default. Tab, links, content controls and `RenderedDomContext.findElementsForRange()` still reach every page.
- 6ac2d8c: Edits and accepted or rejected suggestions repaint sooner, since each changed page is prepared for display in a single pass.
- 7ca1b0f: Changes far apart in one layout pass, such as a round of host proposals, now lay out again only the pages around each change. `layout_document_incremental_ranges` reports the page ranges placed afresh.
- 7205060: Each page now reserves room only for the header and footer it shows. Even pages follow the displayed page number, and a missing even band stays blank.
- 057dbf0: Plugin overlays, anchor geometry, sidebar cards and `RenderedDomContext` rectangles now line up with the pages when a host scales the editor with CSS `zoom` on an ancestor.
- c4dbef0: Speeds up proposal preview changes on long documents by reusing the font requirements computed for the unchanged document.
- 89c5d8e: Rebuild the editor's position projection incrementally: an edit now re-reads only changed paragraphs, via new `storiesChangedSince`, `storySegmentUnitDigests` and `storySegmentUnits` session queries.
- 751515b: Host proposals should use an author distinct from interactive edits. In suggesting mode, typing next to a proposal by the same author joins its revision, and `withdrawProposals` removes both.
- 7852788: Loading display-list query pages one at a time no longer rewrites every page, so querying each page of a long document stays fast as the page count grows.
- 77c07ec: Body range and caret queries now read only the pages they touch, via cached per-page position spans, instead of walking every primitive.
- 6795634: Typing and deleting in table cells now goes through the resident engine worker in one request, like body paragraphs, instead of laying out the document first.
- f41899b: The resident worker now finishes a document's first layout in short steps, so requests that arrive meanwhile run between them, with identical results. `YrsSession.beginRegionLayout` and `resumeRegionLayout` expose the stepped region layout.
- 92cd82c: Fix a crash when an edit relays out a document whose later sections have multiple columns, and balance those columns as a full layout does.
- c15d0ec: Reads a document's revisions and sidebar projection once per document version, so scrolling or building pages of a document with tracked changes no longer relists them.
- 4ad3ade: Number SEQ fields, such as figure and table captions, in document order as Word does; chapter-numbered sequences and number formats BetterOffice doesn't compute keep their saved result. Hidden text in text boxes and shapes stays hidden unless hidden text is shown.
- 6a71241: Opening a second document with embedded fonts no longer changes the glyphs shown in another editor on the same page.
- d9472e7: Show fields in text boxes and shapes, such as a page number in a footer text box, which used to be left out of the text.
- 85eac34: The tracked-change sidebar reads each story once per document version, so changes and proposals appear sooner in long documents.
- cd2a6d7: The editor no longer loads, or reports errors for, East Asian or complex-script fonts a document names without having text in that script. `YrsDocxHost` gains `unusedScriptFonts`, which lists them.
- 9b6cab0: Page and column breaks are now numbered among a story's breaks instead of by position, so early edits no longer repaginate the whole document.
- 0b8b954: Display-list queries kept from an earlier layout, such as plugin geometry a host holds on to, now answer from the current layout instead of re-reading the whole document on every call.
- 4b39070: Suggested replacements now show the struck-out text before the new text, as Word does. `replaceRange` receipts carry the new text's `range`.
- cf221d8: Table resize handles are now built only for pages around the viewport, instead of every table on every page, via the new `deriveDisplayListTableFragmentsOnPages` query.
- dd9f00d: A new `tablePayload` session query reads just the current table's structure instead of the whole story, cutting per-keystroke cost in the toolbar and dialogs.
- dfa6b47: A row of an inline table now splits across pages only where Word allows it: widow and orphan control and `w:keepLines` keep a cell paragraph's lines together, as in body text, unless the row cannot fit on a whole page.
- 4538842: The viewport's scroll anchor now comes from the lines of on-screen pages instead of the whole document, via a new `visualLinesOnPage` query.
- 5c6e00c: Add `getMemoryStats()` and opt-in `onMemoryPressure` and `memoryBudget` for the editor's wasm memory. A worker that runs out of memory, or past the opt-in `memoryBudget.workerLimitBytes`, is replaced once, then reported as `ResidentWorkerOutOfMemoryError` without a main-thread fallback; other failures fall back as before.
- 2311375: Text now wraps beside floating tables that are wider than half the column instead of running under them.
- 91d414c: `ResidentEngineWorkerClient` can open a DOCX in the resident worker (`open`, `fontRequirements`, `encodeState` and the `opened` bootstrap option), and `@betteroffice/docx/yrs` exports `preparedDocxDigest` and `decodeDocxHostJson`. Existing opens are unchanged.
- 92900b6: Long documents respond faster to edits and suggestion decisions, since the layout worker no longer serializes or parses a layout it does not send.
- 6809b31: Keep editing on the resident engine worker when a large document takes over five seconds to reply, instead of falling back to the main thread; only a worker silent for a minute is replaced. Queued keystrokes and worker-failure recovery now apply in order.

## 0.3.0

### Minor Changes

- 6c30f4a: TypeScript changes to check when upgrading from 0.2: parsed chart `ChartSeries.values`, `xValues` and `bubbleSizes` are `(number | null)[]`, with `null` for a point a sparse cache leaves empty; `YrsTableReceipt.changedStoryIds` is a required field, so receipt literals and mocks need it; `YrsResidentWorkerSnapshot.fonts` holds `YrsResidentFontRegistration` entries instead of raw bytes. In suggesting mode the editor now refuses edits it cannot record as tracked changes (inserting tables, page and section breaks, image layout and properties, page setup, watermarks, and table actions other than inserting and deleting rows), where 0.2 inserted tables as tracked rows and applied the rest untracked. Cmd/Ctrl+S now runs the editor's Save, including in read-only mode, and downloads the file unless `downloadOnSave` is `false`; hosts that handle the shortcut themselves take it over with `onSaveRequest` or by calling `preventDefault()` in a capture-phase listener.
- 432edfa: Add `YrsSession.setCommentRanges()` to reanchor existing comments without losing metadata, and include comment changes in local undo/redo history.

  Keep comment offsets intact when undo/redo restores fully replaced text.

- e62af65: Compare two DOCX files into tracked changes. `compareDocx(original, revised, { author, date })` compares the text of body paragraphs whose structure is unchanged and returns the original with each difference as a tracked insertion, deletion or replacement attributed to `author` at `date` (RFC 3339 with an explicit offset, recorded in UTC), plus `changes` with deterministic ids and the spans they replace in both inputs. Differences are reported by Unicode word or, with `granularity: "char"`, by grapheme cluster; deleted text keeps its formatting and inserted text takes the revised formatting. Only the changed paragraphs' content is rewritten, every other byte and part is the original's, identical inputs return the original bytes, and the result is reopened and checked against both inputs before it is returned. Other differences return typed diagnostics such as `paragraph-insertion`, `paragraph-move`, `table-change`, `formatting-change`, `unsupported-content`, `existing-revisions` and `out-of-scope-change`, never a partial redline; `unsupported: "report"` collects every diagnostic, and `limits` tightens the documented bounds.

  Tracked tabs, soft hyphens and non-breaking hyphens now save as such instead of being dropped or written as characters, tabs keep their run formatting, consecutive tracked runs of one revision save in one `w:ins` or `w:del`, and a run that leaves its complex-script size or font unset no longer saves them copied from the Latin ones. The Rust package writer can patch body paragraphs by source location while keeping every other part and byte. The new `betteroffice-ooxml-diff` crate holds the bounded token LCS that PPTX proposal previews now share.

- 9eb8d47: List DOCX content controls and fill text controls in version-checked edit batches. `YrsSession.listContentControls()` and `findContentControls(query)` return a session's controls in document order (body, headers, footers, footnotes, endnotes, comments; each control before the controls inside it) with the version they were read at: the structured export's control metadata (`controlId`, `ooxmlId`, `controlType`, `tag`, `alias`, `lock`, `showingPlaceholder`, `dataBound`) plus `placement`, `anchor`, `parentControlId`, the control's current text as `value` (or `unavailable` with a reason), `multiLine` and an `effectiveLock` that folds in the locks of the controls containing it. Tags, aliases and `ooxmlId`s match exactly, every match is returned, and `maxControls` and `maxBytes` refuse with `limit-exceeded` instead of returning part of the list; `complete: false` comes with diagnostics naming what could not be covered. `listDocxContentControls(bytes)` and `findDocxContentControls` read bytes without a session, `DocxEditorRef.listContentControls()` and `findContentControls()` flush pending input first, and the Rust `EditingDoc`, the `betteroffice-docx` `Document` (its current model) and the Python `Document` list the same controls.

  A `setContentControlText` batch step fills a plain- or rich-text control, addressed by `controlId` (the locator for the version it was read at), by a tag (the template author's name) or by `ooxmlId` (the authored `w:id`, which survives save and reopen), with plain text; a tag or `ooxmlId` must be carried by exactly one control of the document. The step replaces the inline control's content or the block control's paragraphs, clears the placeholder state in the typed flag, the captured `w:sdtPr` and the parsed properties, and keeps tags, aliases, ids, bindings and every other property as captured. LF is a line break, a plain-text control accepts it only with `w:multiLine` and keeps its lines in one paragraph, and a rich-text block control takes a paragraph per line; the text takes the first text run's formatting, or the control's own run properties while it shows its placeholder. Steps commit together as one undo step or not at all; refusals carry the batch code and a `reason` (`missing-tag`, `ambiguous-tag`, `missing-ooxml-id`, `ambiguous-ooxml-id`, `content-locked`, `bound-control`, `unsupported-children`, `nested-controls`, `multiline-not-allowed` and others). A header or footer part two relationships share is listed once and a fill writes both copies. Filling needs a session opened from DOCX bytes.

  Text controls now hold their text only as content. `setContentControlValue` with a string fills a text control through the same step, and every fill drops an authored value the control carried, outside undo history; embed and raw writes never give a text control an authored value, and retyping a valued control drops it. Collaboration updates still integrate whatever they carry: saving ignores a text control's value as before, and discovery reads the control's content and flags the value with `legacy-control-value`. An inline control is typed by its parsed properties before its flat attributes, as saving reads it. Checkbox, dropdown and date controls keep their typed setters. Parsing reads `w:text/@w:multiLine` instead of `w:val`, writes `w:multiLine` when it synthesizes plain-text properties, and keeps an inline control's `w:sdtEndPr`, which saving used to drop.

- 628cc9c: Add version-checked, all-or-nothing DOCX edit batches. `YrsSession.version()`, `readParagraphs()` and `findText()` return text with the session version it was read at, one U+FFFC per inline atom; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit text insertion, replacement and deletion plus paragraph insertion, deletion and style changes as one transaction and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `ambiguous-target`, `content-mismatch`, `overlapping-steps`, `locked-target`, `tracked-revision-conflict`, `unsupported`, `invalid-step`, `limit-exceeded`) with the document untouched. `history: "none"` keeps a batch out of undo history, and text steps can be recorded as tracked changes. `DocxEditorRef` gains the same four operations, flushing pending input first and refusing with `read-only` while the editor is read-only. Undo and redo now refresh every story they change before the next save. `proposeChange`, `addComment` and `applyFormatting` now resolve their targets in Rust, so text after a hard break, image, content control or note reference is addressed correctly. The Rust `EditingDoc` exposes the same API; its operation, target, failure-code and atom enums are `#[non_exhaustive]`.
- c28b2d4: Expose the DOCX editor's commands as `DocxEditorRef.commands`: serializable state with a stated reason for every disabled command, descriptors with shortcuts, and `execute` that runs after accepted input and checks availability again. Hosts compose built-in controls with their own actions through the `toolbar` prop, `DocxCommandProvider`, `useDocxCommand`/`useDocxCommandState`, `EditorToolbar` (now including `EditorToolbar.Review`), `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect`, `ToolbarButton`, `ToolbarGroup`, `ToolbarSeparator` and `ToolbarOverflow`, inside or outside the editor. Dialogs and pickers a command opens apply to the document and selection they opened with (failing with `document-replaced` or `target-changed` otherwise), replacements and print wait for accepted input, and engine refusals fail the command. Narrow toolbars move groups into a keyboard-accessible More menu that keeps every choice of the built-in controls, and the keyboard help lists the command bindings. The selection context reports superscript, subscript and highlight, and `toggleMark` accepts superscript and subscript. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases.
- 7b6173f: Attach page fragments to DOCX structured exports. `exportDocxStructuredWithPages(bytes, options, { fonts, fontChains?, defaultChain, measurementDefaults?, renderEnvironment?, compatibility? })` takes plain JSON options with base64 font data, lays the bytes out in a private session with exactly those fonts in a measurement font store of its own, and returns the structured content with a deterministic snapshot page map; `YrsSession.exportStructuredWithPages(options)` reads the region layout a session retains and `DocxEditorRef.exportStructuredWithPages(options)` flushes input and exports the editor's layout of that version, computed from its current fonts, measurement defaults, render environment and pagination options. Page references describe that authoritative layout at the returned version. The map lists every physical page (blank parity pages included) with its section and displayed PAGE label, an occurrence for the body, each header or footer part and each note on every page that shows it, and fragments naming the exported block or inline, its paragraph-local text range or whole atom (marked `partial` when only part is on the page), table row windows with continuation and repeated-header flags, and optional geometry in unzoomed CSS pixels from the page's top-left corner. Ordinary exports never lay anything out. Paged exports refuse `stale-document`, `stale-layout` (section, settings or note metadata, fonts, options or `expectLayoutVersion`), `layout-unavailable` (including a font requirement with no registered font), `layout-not-converged`, `unsupported` and, while any laid-out story holds pending revisions, `unsupported-revision-layout` for the accepted and original views; `maxFragments` and `maxLayoutBytes` bound the map and mark it `truncated`. `renderDocxMarkdownWithPages` adds optional `<!-- docx-pages: -->` markers after each block marker and refuses a map from other content. The map carries its own `schemaVersion: 1`; additive fields keep it and a change existing readers would misread bumps it. In Rust, `EngineSession::export_structured_with_pages`, `export_structured_with_pages_for` and `export_snapshot_with_private_fonts` expose the same map.

  Page numbers of a section without `w:pgNumType w:start` now continue from the previous section instead of restarting at one, and PAGE fields show the continued number.

- ebacc4e: Expose `YrsSession.setUndoCaptureMode()` with automatic and manual grouping, plus `addUndoBoundary()` for explicit undo boundaries. Mode changes retain history, and manual grouping supports pauses and edits across stories.
- ba7ca00: Keep DOCX paragraph identities across saves. Session keys and Word paragraph IDs (`w14:paraId`) are now separate: a session key is never saved, source IDs are kept as authored, and paragraphs authored in a session, edit batches included, get fresh, valid IDs that avoid every ID the package already uses. `saveYrsDocx()` returns the saved bytes plus a part-qualified persisted anchor for each saved paragraph, which `YrsSession.resolveParagraphAnchor()` resolves after reopening; session anchors resolve on every replica of one collaborative session, and each seeding open (`openDocx()`, `seedFromDocx()`, `documentToYrs()`) starts a new session so a stale anchor never resolves after reopening; a fixed `generation` option keeps shared seeds deterministic. Paragraphs whose ID the live session reassigned while a save ran are reported as `conflicts`. The React editor's Save writes and records the same IDs. `persistParagraphIds()` gives source paragraphs without an ID one on request across every story part, comments and note separators included, and refuses rather than guess at an ambiguous comment reference; a save whose stories are otherwise unchanged patches the IDs into the source bytes. `paragraphIdentities()` lists every paragraph's session, persisted and source anchors. Duplicate identities from concurrent edits or copies are repaired identically on every replica, source and saved IDs keeping theirs, and duplicate or malformed source IDs are no longer rewritten on parse; they save as authored until persisted. The Rust anchor-resolution, diagnostic and refusal enums are `#[non_exhaustive]`.
- b153acd: Expose `RenderedDomContext.getPositionAtPoint()` for querying a client point without changing selection or focus, including page and story-region identity. The member is optional, so custom `RenderedDomContext` implementations written for earlier versions keep compiling; plugin and editor point queries answer `null` through a context that omits it.

  Add `DocxEditorRef.getPositionAtPoint()` and `DocxPluginGeometry.getPositionAtPoint()`, which return the hit with the document `version` its layout shows and a collapsed accepted-view `target` for edit batch steps, and `null` while input is pending or the painted layout is behind the document.

  Accept the hit result in `PagedEditorRef.displayPositionToYrsLoc()` to map body, header, footer, and note positions into their editing locations.

- 25eca5d: Export DOCX as read-only structured content and Markdown. `exportDocxStructured(bytes, options)` returns schema version 1 JSON: ordered stories of paragraphs, headings with their outline-level source, list items with the rendered marker, tables on the source grid with spans, skipped grid columns and vertical-merge continuations, content controls, section breaks, and inlines for text, tabs, line, page and column breaks at their source positions, note and comment references, fields with their cached result read from the field's own runs, images (alt text and the owning part's relationship) and inline controls. Every block and inline carries an anchor (paragraph id, a batch-offset range in the view it names, table index, control id, a `sourcePart` location with the part's SHA-256 for retained XML, or `unlocated` with the reason content has no location of its own), and ids are deterministic. `revisionView` (`accepted`, `original` or `markup`) is required, and the markup view attributes insertions, deletions and moves; unreconstructed history becomes an anchored placeholder. Only the body is exported unless `stories` selects headers, footers, footnotes, endnotes or comments, and everything omitted or not represented is listed in `diagnostics`. `maxBlocks` and `maxBytes` stop the export at a whole block and set `truncated`. `exportDocxMarkdown` and `renderDocxMarkdown(content)` render Markdown, with entity-escaped HTML tables for complex tables and a `<!-- docx-export:N -->` marker per block mapped to its anchor. `YrsSession.exportStructured()` and `exportMarkdown()` read a live session and return the version the anchors belong to, changing nothing, and `YrsSession.headings(story)` lists a story's headings classified the same way. The Rust `EditingDoc`, the `betteroffice-docx` `Document` and the Python `Document` expose the same export; refusals are `invalid-options`, `limit-exceeded` or `unsupported` with `target: null`. JavaScript, React and the native editing session can attach page fragments from a configured layout.

  List numbering in sessions opened from DOCX now counts per list the way Word does: levels begin at their `w:start`, a numbering instance with a start override begins a list of its own, and deeper levels restart as `w:lvlRestart` says. Tracked insertions and deletions of images, shapes and charts stay on them in the editing session. The DOCX editor's outline reads headings from the engine, so document-default outline levels count and explicit body levels do not. `collectHeadings` is deprecated in favour of `YrsSession.headings()`.

- b46ad04: Add a format-owned text search API to Yrs document sessions.

### Patch Changes

- 6c30f4a: Draw charts closer to Office: an overlaid legend sits on the plot and a side legend is laid out from its font, number formats apply their sections, stacked category labels break onto lines, series fills keep their opacity, a value-axis title stands on its side and its ticks start at the minimum, line points sit in the middle of their categories, unstyled markers take Office's size and symbol, a gridline whose `spPr` draws no line is hidden, line and scatter labels go where `dLblPos` says, chart text is centred where the plot geometry centres it, and a lone bar series varies its colours unless `varyColors` is `0`.
- 9639a6b: Charts whose cached data names a very large point index no longer allocate a slot for every index up to it, which let a small chart use hundreds of megabytes and run WebAssembly out of memory. A cache now spans no more than its `c:ptCount`, points past it are ignored, and empty slots between points count against the chart's point limit; missing points still draw as gaps.
- 8eddb2e: Snap-to-grid rounds an auto-spaced line's content height up to whole grid rows before applying its spacing multiple. Paragraph and run `w:snapToGrid` opt-outs are honoured.
- ca68499: Hang paragraph-anchored wrap bands off their own anchor paragraphs. Suppress a bare section-break paragraph's line when earlier content occupies its section; a section consisting only of that mark retains one line.
- 6c30f4a: Keep authored page breaks (`w:br w:type="page"`) when a document is saved and the runs around them are unchanged; they were dropped from the saved file, and a selective save of a paragraph holding one failed with "selective document patch is unsafe".
- 6db9411: Hang the baseline of an `auto`-ruled line off the top of its box, as Word does. The painter centred the leading a line-spacing multiple adds, so every line of a 1.15- or double-spaced paragraph sat half that leading below Word's baseline; the box height and the pagination it drives are unchanged.
- 69b7cca: Test a paragraph's first line against full-width wrap bands from the paragraph top rather than the line top, so `w:spacing w:before` is covered by the test and spent again below whatever the line clears. Word probed at twip resolution: a `topAndBottom` band reaching into `[0, before + lineHeight)` moves the line to the band's wrap bottom and re-applies space-before there, at every band height from 0.5pt to 200pt, while a band starting exactly at the line's bottom leaves it alone. `w:distT` participates in the trigger and `w:distB` extends the landing. Lines after the first are tested at their own box and land on the wrap bottom with no extra space. Table cells now use the same paragraph-top origin as the body flow instead of a re-measure loop.
- 54e45fb: Save a comment moved with `setCommentRanges()` or a raw `setComment`, also into another story or by two collaborators at once, with one range and one reference at its new place, through undo, redo and collaborating replicas, instead of keeping the old reference beside a new one. A save writes one reference in each paragraph it rewrites that ends a comment's range, whatever order collaborators' changes arrived in, and drops that comment's references from the other paragraphs it rewrites while one remains; content kept as source bytes stays as it was.
- 3830d79: `saveYrsDocx` and the editor's Save write comment ranges that start or end inside a hyperlink, including one that holds a field or an equation, or inside a tracked change, or that follow a field, content control, equation, table or page break in their paragraph, as a paired start and end with a reference over the same text, and reopen them over that text. The editor's Save now also writes the ranges of comments added in the editor, in table cells and content controls too.
- c087612: Size a table's unpriced columns from their content. When a table states no width of its own, Word treats `w:gridCol` as a hint and re-measures every column no `w:tcW` prices, so a stored grid goes stale as soon as the content changes. Those columns now widen to their widest unwrapped cell content, spending only the room left inside the table's budget and sharing it in proportion to the demands when it cannot cover them all. Columns never shrink, so a cell can only wrap onto fewer lines; tables that state a width, and columns a cell prices, keep the declared grid exactly as before.
- 59d71c4: Insert Word's East Asian auto-space (`w:autoSpaceDE`, `w:autoSpaceDN`, both default on) where East Asian text meets Latin letters or digits. The gap is a quarter em of the East Asian side, measured off Word's own PDF exports: an East Asian character standing before a Latin one advances 1.250 em against 1.000 em before another East Asian character, and a document that switches the feature off measures 1.000 em on both. Nothing is inserted next to a space, the two settings gate their own boundary, and both are parsed, honoured and written back.
- 0e9ca88: Restart flow content below a page-anchored floating table instead of painting the table over it. A full-width `w:tblpPr` table with `w:vertAnchor="page"` and an explicit `w:tblpY` claims a band on its page; Word moves the first flow fragment reaching into that band, and everything after it, down to the band's bottom. Measured against Word 16.112.4, which restarts the flow at exactly the band bottom. The band keeps its existing handling when the shift would push content past the bottom margin.
- 9b2fe7b: Size a line that carries only an anchored float from the paragraph mark rather than a synthetic 0.8/0.2 em box. Word measures such a line exactly as it measures an empty paragraph, so the old fallback made every float-only paragraph about a point short and let one paragraph too many onto the page.
- 9b2fe7b: Measure a line carrying only an inline image at exactly the image's height. Word gives such a line no descent under the image, so the extra buffer pushed tall images onto a fresh page and left the page they came from nearly empty.
- 72aed1b: Weigh a `w:keepNext` group against the shortest slice of its follower that may legally start a page, not always the follower's first line. Placement already refuses to strand fewer than two lines of a paragraph across a page break, so a heading bound to a three-line paragraph could satisfy the keep test against one line, then watch widow/orphan control move all three to the next page and leave the heading behind. Both now read one predicate, so the keep witness is the whole follower when it cannot split, two lines when widow control governs it, and one line when the follower turns widow control off.
- b1d9284: Stop applying OpenType pair kerning to runs that carry no `w:kern`. Word kerns only above a nonzero half-point threshold, but an absent threshold reached rustybuzz as "no feature overrides", which enables GPOS kerning by default and measured every line slightly narrow — enough to pull an extra word onto a line and shift the rest of a page. The measurement gate and the painted glyph pen now read the same rule, so both projections agree, and a run that sets `w:kern` at or below its font size still kerns. Shaping also restores visual glyph order for kerning-off RTL runs, which rustybuzz leaves in logical order when it routes them through the legacy `kern` table.
- 6c30f4a: Lay out DOCX pages closer to Word: exact-height table rows stay whole across pages, a table's leading edge follows the document's `compatibilityMode`, inline images keep their declared extent, a paragraph that anchors a shape stays on one page, full-width wrap bands and floats in table cells or around floating tables reserve their space, text wraps on both sides of an interior float, and space-before is kept after an inline or paragraph page break. Lines in East Asian, substituted Latin and substituted Korean faces are measured as Word measures them, a Latin line takes its face's `hhea` span, and a tab past the stop the pen rests on moves to the next stop.
- 80432f3: Keep the text of merged table cells when a document is saved or projected again after a merge; an earlier save, `getDocument()` or `onChange` projection no longer makes later saves drop the merged-in cells' content or later edits to a table the merge moved into the surviving cell. Table receipts gain `changedStoryIds`, the existing stories an operation rewrote.
- e27dca8: Writing persisted paragraph IDs into a saved document's XML is linear again. On documents with many paragraphs that lacked IDs, such as LibreOffice or generator output, the patch step grew quadratically since paragraph IDs started being preserved across saves.
- 4cf2e55: Host editor plugins in `DocxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `defineDocxPlugin` can contribute a docked panel (left, right or bottom), an overlay positioned with `geometry.toOverlayRect`, which returns null once its layout is no longer rendered, sidebar cards anchored to versioned paragraphs, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`DocxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `useDocxCommand` and `useDocxCommandState` accept those ids. Each activation receives `load`, `document-change`, `selection-change`, `mode-change`, `layout-change` and `grants-change` events, a restricted read, command, edit and navigation client, version-guarded state and `onCleanup` disposers that run on removal, document replacement, revision change, unmount or failure. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with the editor mode and document policy immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context, and a failing plugin is stopped and reported without affecting the editor or other plugins. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons. The snapshot-based `EditorPluginCore`, `PluginPanelProps`, `PanelConfig` and `SidebarItemContext` types in `@betteroffice/docx/plugin-api` are deprecated in favour of this API; `pluginOverlays`, `pluginSidebarItems` and `pluginRenderedDomContext` remain as deprecated unmanaged inputs.
- 3c45811: Paragraphs whose `w14:paraId` repeats an earlier paragraph's are addressable again through the native `Document` and the Python binding: each reads with a fresh ID that no part of the package uses, which `replace_text` and `replace_paragraph_text` edit and a save writes once that paragraph is edited or the model is changed through `model_mut`, while unedited paragraphs save with their authored IDs. A paragraph ID that still matches several paragraphs is refused with `Error::AmbiguousParagraph` (`KeyError` in Python) instead of editing the first. Paragraph IDs and comment companion references written with character references (`&#x44;`) are now read as the parser reads them, so IDs allocated by `persistParagraphIds()` and the native facade never collide with them and companion references follow a renamed comment paragraph.
- 023fad0: Give a section that holds nothing but its own break mark the line Word gives it. A `w:p` whose `w:pPr` carries a `w:sectPr` and holds no runs is the section break itself and still prints no line, but when that mark is all its section contains — the whole section is the break — Word lays the section out one line tall and every later line sits below it. `oxi-en-correspondence-03` opens with such a section; its body now starts where Word's PDF export starts it, 25px lower at 150dpi, and its penalized SSIM rises from 0.6464 to 0.7977.
- e4cb228: Measure and paint a substituted face at the requested family's advance pitch: a substitute registered for a family with a measured advance ratio now widens every advance, offset and glyph outline by it, from the one font-store entry both pagination and the display list read. Lucida Bright is the first family measured — 1.113x the Liberation Sans that stands in for it, read off the font program Word embeds in its own export — and a document set in it now paginates onto Word's page count instead of a page short. Every other family keeps its substitute's own advances.
- 8273450: Wrap a `start` tab together with the word it cannot fit. A tab landing on a stop that leaves the following word no room used to stay on the line while that word wrapped to the paragraph indent, which cost a line against Word on every such paragraph. The tab now moves to the next line with its word, as Word lays it out. `end`, `center` and `bar` stops already reserve the following content and are unaffected, and the tab keeps its line for anything it could not strand: an own-line image, a floating image, or content wider than a whole line.
- d655296: Keep block content controls inside table cells when a document is saved. Writing the table again (an editor save, `repackDocx`, `saveYrsDocx` after an edit or a fill, the native or Python `Document.save()`) dropped such a control together with its text; it now keeps the control, its properties and its content, also in nested tables and around tables.
- 6c30f4a: Render TIFF pictures, which reserved their box but never painted, and open documents whatever their TIFF encoding instead of failing to parse them.
- 4eb1d90: Place absolutely positioned VML drawings at their authored offsets. A `w:pict`/`w:object` picture recorded its `margin-left`/`margin-top` in a field no renderer read, so every such drawing collapsed onto its anchor band's origin — a header picture landed at the top-left of the page instead of its offset, and the header it belongs to measured short, lifting the body text with it. Group-child `left`/`top` coordinates stay out of the anchor, since they position a shape inside its group rather than on the page.
- 9b2fe7b: Keep a text-wrapping anchored image on its page. An anchor offset that pushed the image past the bottom edge used to place it off the sheet, where it rendered nowhere and the picture was simply lost; Word clamps such a float so its bottom sits on the page edge.
- e151d79: Preserve first-line indentation when direct formatting or a derived style overrides a hanging indent, keeping paragraph wrapping and pagination consistent with Word.
- 2168e58: `resolveLastResortFace` and the provider's `resolveLastResort` take an optional `office`: `'powerpoint'`, the default, substitutes Calibri for an unknown sans family and `'word'` substitutes Arial. DOCX layout follows Word.
- e5ad702: Hide the cached result of a block-spanning suppressed field in documents that carry no `w14:paraId`. The result blocks were matched by paragraph id, which is optional in OOXML, so a field whose result spanned blocks kept rendering them while its inline display text was already blanked. Seeding now binds the field to the story blocks its cached result duplicates — tables and block content controls as well as paragraphs — so editing the story cannot shift the suppressed range.
- 2958935: Render textless inline shapes as native shape atoms with hit, caret and range support, preserving image occlusion and group parent-only selection.
- 41f508b: Honor explicit bold, italic and color settings on numbering levels when rendering list markers, including settings that turn inherited formatting off.
- 1247270: Measure nineteen more Word faces at the span Word measures them with, read off the font programs Word embeds in its own exports. Jeju Gothic, the BIZ UD and Ryumin families, the HG Gothic family, UD Digi Kyokasho, Century, Century Gothic, Century Schoolbook, Arial Narrow, Agency FB, Cambria Math, Calibri Light, Roboto, Lucida Bright, Lucida Sans, Lucida Calligraphy and Wingdings 3 all measured at the last-resort face's span before, so every line below one sat high by the difference — up to ten points a line on a Korean title page. Yu Mincho no longer measures at Yu Gothic's span either: it is a sixth taller.

## 0.2.1

## 0.2.0

### Minor Changes

- 295f42f: Keep one local undo history across document stories, group rapid keystrokes in WebAssembly, and preserve native undo in other inputs. Replace story-scoped history helpers with session-wide tracking and changed-story reporting.

  Migrate each removed API as follows: `historyStory()` returns the changed stories via `historyStories()` (sorted, empty before the first local edit instead of `null`); `undoDepth()` and `redoDepth()` are gone, query `canUndo()` and `canRedo()` instead; `markUndoGroup(startDepth)` is gone, rapid keystrokes now coalesce in WebAssembly with no host bookkeeping; `applyLocalUpdate(update, story)` drops its story argument and becomes `applyLocalUpdate(update)`; `beginUndoCapture(story, includeTableStories?)` drops its arguments and becomes `beginUndoCapture()`; `computeLayout()` no longer returns `blocks` and `measures`, read them lazily from `getLayoutKernelInputs(computation.layout)` as `measured` and `options`.

- 1d0f41d: Round-trip DOCX packages as a byte-stable fixed point that keeps the authored section properties, simple fields, drawing names, foreign markup, unknown attributes and custom root bindings (new public model fields and enum variants).

### Patch Changes

- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- b351bbe: Keep vertically aligned table-cell text intact at page breaks by using its painted position when selecting row split points. Apply the same default vertical cell padding during measurement and rendering.
- 2061849: Keep anchored shapes with unknown presets as positioned overlays with their authored size, using a rectangular fallback path instead of dropping to an inline placeholder.
- 4511b9a: Preserve image drawing ranks and paint behind-document images and shapes in their authored stacking order while keeping each shape's contents together.
- 4bf205b: Charts now survive a save. The drawing that places a chart, and any drawing the parser does not model, is kept as its original markup and written back verbatim, so the chart part and its relationship stay referenced; the editor save path projects chart runs back from the session instead of dropping them.
- 0664bd3: Keep continued table-cell content below repeated table headers.
- 5c04bc4: Start continuous sections below the deepest preceding column and restore the remaining page space after column balancing.
- 2c56acd: Preserve inherited spacing after empty paragraphs during pagination and count it once in keep groups and column balancing.
- d4f4b85: Round page canvas dimensions up so fractional pixel edges remain visible at different zoom and display scales.
- a958376: Honor custom tab stops inside hanging indents so labels stay aligned and body text does not wrap prematurely.
- cb2c6fe: Collapse same-style contextual spacing between header and footer paragraphs, matching body rules, so consecutive header lines no longer keep an extra after-spacing gap and body margins use the collapsed height.
- 356f67a: Vanished content is now hidden by default: hidden runs, drawings, and fully hidden paragraphs stay out of the document layout while preserving source content and edit positions. Pass the `showHiddenText` render option (including the new `showHiddenText` prop on `DocxEditor`) to reveal it with normal wrapping.
- d4f4b85: Center and right-align the first line within its indented width, including hanging indents.
- 2c658b6: Improve DOCX pagination, list formatting, justified text, header and footer spacing, anchored shapes, content-control text, and table geometry to better match Word. Use Carlito as the related fallback for Calibri Light.
- 297f43d: Align standalone inline images to the text baseline without adding space above them.
- 43fad65: Reduce large-document interaction cost with per-line selection bands, lazy Unicode caret stops, compact retained-page shift replay, revision-bound lazy measured inputs, and stable page rendering identities.
- 6393137: Honor line-relative paragraph spacing and section grid pitch when laying out DOCX documents.
- 4cc8dc0: Keep literal line endings inside imported text inline so paragraphs retain normal wrapping and pagination.
- 1efec27: Improve DOCX fidelity with Word's 10 pt fallback for undeclared font sizes, short-paragraph widow control, and corrected table padding, minimum row heights, repeated headers, and rotated image sizing. Align automatic and wrapped tabs to the page grid, keep wrapped text metrics on their own lines, and hide list markers on page-break-only paragraphs. Preserve authored formatting and document state.
- 9281f7e: Honor signed page margins for header/footer overlap. Negative top/bottom now resolve to absolute body distances and suppress header/footer expansion on that side only.
- 6779738: Honor absolute text-relative vertical offsets of nested floating tables and wrap following cell text around their horizontal position or alignment.
- c1f9684: Apply authored horizontal offsets to floating tables nested inside table cells.
- 4d27f1e: Paint PAGE fields with the section page label (restart value and number format) instead of the global page number, so restarted or roman-numbered folios match Word and the reserved header/footer width matches the ink.
- b2ca63b: Preserve picture preset geometry and clip elliptical pictures when rendering.
- bd69e9e: Draw DOCX plus presets as twelve-vertex crosses from the ECMA-376 arm guide instead of rectangular fallback, with default and missing-adjustment shapes sharing the same path.
- 20e913c: Continue full-width text-anchored tables onto later pages when their rows exceed the remaining page space.

  Move full-width page-positioned tables to the next page when they collide with an inline table that cannot fit below them.

- 1d830df: Add a CDN-only font provider, settle Japanese font preflight without retry loops, and preserve floating header shapes without inflating body margins. Load and save alternate main-document filenames through their package relationships, and forward layout failures through the editor error callback.
- 6ce2439: Reuse lowered run content while seeding DOCX documents to reduce import work.
- e42ff8d: Reserve superscript and subscript line height using the original run size so repeated script markers do not push content onto extra pages.
- 036f83e: Parse physical units in DOCX section dimensions, margins, column spacing, and line-number distances.
- a117530: Preserve the document-wide facing-page setting and honor page-number restart parity at next-page and promoted section breaks. Mark automatically inserted parity fillers and suppress their header/footer bands while keeping the physical sheet.
- 9e4656f: Reduce document opening time by avoiding redundant media and story copies during seeding.
- 1dc0e41: Recognize TOC styles by their names while preserving explicit hyperlink formatting through edits and save/reopen.
- 56c3ca4: Apply DrawingML luminance, saturation, tint, and shade modifiers when painting DOCX shapes, preserving the resolved colors cached in Word text formatting.
- 6f0e36d: Hide suppressed list-number placeholders while preserving literal labels.
- 284f0c4: Suppress automatic paragraph spacing at table-cell boundaries while preserving explicit spacing and gaps between paragraphs.
- d4f4b85: Keep table heading rows with their following rows when the group fits on a page, and prevent shorter fonts from adding extra leading below taller fonts on the same line.
- 8adcd04: Apply table-style paragraph spacing before paragraph styles and direct formatting, including nested tables and content controls.
- d4f4b85: Respect narrow text boundaries and preserve empty paragraphs after header and footer tables so wrapping and footer placement match Word.
- b1f5c91: Render embedded TIFF pictures in browser documents by converting them to PNG inside the DOCX parse WASM boundary. Uncompressed, LZW, PackBits and deflate sources are supported, including grayscale, RGB, palette and CMYK images; other compressions are skipped.
- 2ee434c: Parse runs, paragraphs, tables, rows and cells that Word wraps in `w:customXml`, `w:smartTag` or a row/cell `w:sdt`; their text was dropped on open and therefore on save.
- 1a5ef23: Render legacy VML horizontal rules and preserve them when saving DOCX documents.
- 846b5d6: Fall back to the main-thread engine when the resident worker crashes, times out, or answers corruptly mid-input so typing survives worker failures. Replay the pending keystroke on the main-thread engine and keep genuine engine-level input rejections surfacing as errors.
- 0019657: Recover from resident worker crashes, WebAssembly traps, and unanswered requests so the editor can fall back to the main-thread engine. Reset retained worker frames and queries when switching engines so fresh main-thread frames render immediately.
- 73cea54: Avoid repainting unchanged worker pages when scrolling or updating the caret, and preserve unpresented page damage for retries.
- d926fb0: Correct tint proportions in shared OOXML color resolution so lighter theme colors blend toward white as authored.
- c9b72bf: Draw chart titles, axis labels, legends and data labels in the family, slant and character spacing their `c:txPr` declares, instead of the theme minor font upright and untracked. A chart title's own `c:rich` run properties now override the paragraph default they sit under, and a reattached source refreshes the text properties of a stored chart. A DOCX chart paints the tracking its text properties declare instead of only reserving room for it.
- 1e46a6f: Ignore trailing ideographic spaces for line-wrap fit, matching ASCII spaces, while keeping their advance and excluding them from justification compression.

## 0.1.0

### Minor Changes

- 9540e23: Clicking a footnote or an endnote now opens it for editing. The caret lands under the pointer, typing goes into that note, and what is typed reaches the saved file. Escape leaves the note; clicking back in the body leaves it and places the body caret under the pointer.

  Undo follows the part being edited: the first edit in a newly opened part replaces the undo scope and discards the previous part's history.

  A note area is document text, not chrome, so a single click opens it — where a header or footer band, which repeats on every page and sits in the margin, still needs a double-click. The click that opens the note also places its caret: the position it resolved belongs to a story the editor is not on yet, so it waits for that story to become active and is discarded if the host never opens the note.

  The editor could previously be in a header/footer band, and now also in a note, so the two are one value rather than a flag each: `partEdit` names the single non-body part that is open, and opening a note closes whatever was open before. That removes the state where a band and a note could both claim the caret, and folds the band's first-page variant and originating page into the same value. `PagedEditor` takes `partEdit` in place of `hfEditMode` / `hfEditRId` and reports the open part's selection through `onYrsPartSelectionChange`.

  Everything the body offers behind an open band was already off, and stays off behind an open note for the same reason plus one of its own: the display list indexes images, tables and hyperlinks by band, so a note area has no scope to look one up in and answering `body` would hand back something from behind the note. Selecting a picture, dragging a table edge, the row/column insert affordance and opening a link are therefore inert inside a note; caret movement, word and paragraph selection, drag-selection and Home/End are not. Arrows navigate a note the way they navigate a band — paragraph by paragraph, since the display-list vertical-move query answers body positions only — and the caret never leaves the note it is in.

  Selection geometry comes from the note's own story: `noteCaretRects` is the note twin of `hfCaretRects`, resolving the leading edge of the caret's position and falling back to the trailing edge of the previous one at end of line. A note paints on exactly one page, so unlike a band there is never a second candidate page to choose between. One overlay now paints the caret and highlight for whichever part is open, band or note, and it asks the queries directly — `computeHfCaretRectsFromDisplayList` and `computeHfSelectionRectsFromDisplayList`, which had that overlay as their only caller, are gone from `@betteroffice/docx/layout`.

- 9540e23: Header/footer editing state becomes one value instead of a flag per kind. `partEdit` names the single non-body part the editor has open, folding the band's first-page variant and the page it was opened from into it — three `useState`s in `DocxEditor` become one.

  `PagedEditor` takes `partEdit` in place of `hfEditMode` / `hfEditRId`, and reports the open part's selection through `onYrsPartSelectionChange` in place of `onYrsHfSelectionChange`. `CanvasHfSelectionOverlay` becomes `CanvasPartSelectionOverlay` and queries the display list directly, so `computeHfCaretRectsFromDisplayList` and `computeHfSelectionRectsFromDisplayList` are gone from `@betteroffice/docx/layout`.

  Behaviour is unchanged, with one exception: Escape moves from the header/footer chrome component to the paged area, so it now also closes a band whose chrome never mounted.

- 6be0c18: Bundled metric-compatible fonts ship as `@betteroffice/fonts`, plus `@betteroffice/fonts-cjk` for Chinese, Japanese or Korean, and DOCX uses them only when you hand the module over: `configureDefaultFonts({ fonts })`, or `configureDefaultFonts({ load: () => import('@betteroffice/fonts') })` to keep it in its own chunk. Installing the packages alone does nothing — without that call the engine reaches for no font package, measurement falls back to the browser, and pagination will not match Word. Because `@betteroffice/docx` no longer names `@betteroffice/fonts` anywhere in its published bundle, an esbuild consumer without the optional peer builds again.

### Patch Changes

- b962e66: Every OOXML chart family now draws with its own renderer instead of falling through to bars: area, scatter, bubble, radar, stock and surface join bar, line and pie. Stacked and percent-stacked grouping, gap width and overlap, marker symbols, data labels composed from `c:dLbls`, chart text from `c:txPr`, log scales, reversed axes, tick marks, gridlines and secondary value axes are all honoured, and `lumMod`, `lumOff` and `satMod` colour modifiers resolve so themed charts no longer draw oversaturated. Fixes horizontal bar charts, which ignored the zero baseline and drew negative values as nothing.
- 53c583d: Character-unit paragraph indents (`w:leftChars`, `w:rightChars`, `w:firstLineChars`, `w:hangingChars`) now survive a save in the direction they were authored, and an explicit `w:firstLine="0"` is no longer discarded. Documents that indent by characters, as Chinese typography does, previously kept only the twip approximation, a first-line indent could come back as a hanging one, and paragraphs that cancelled an inherited first-line indent silently regained it.
- f6af707: A document whose chart part cannot be read, or is absent from the package, now opens with that chart missing instead of the whole file being refused, and the drawing that referenced it is carried as opaque content — a full save drops it, as it already drops every chart, rather than writing it back as a picture pointing at whatever `rId1` happens to be. Chart parts read against one shared event allowance, so a document cannot spend more on charts than one part was allowed before, and the part the parser declined is still written back untouched on save.
- 8aa8b37: Edits made in an endnote now reach the saved file. Endnote stories were seeded into the collaborative document but never projected back on save, so every endnote edit was silently replaced by the imported text; footnotes and endnotes now project through one path, and typing in a note or header — including a table cell inside one — marks its root story for the changed-stories-only save.
- 5ff0142: Paragraphs with `lineRule="exact"` or `lineRule="atLeast"` now use Word's measured baseline model
- c2e9e69: A hard line break now starts a new line even when no measurement font resolves, so a title split by `<w:br/>` no longer collapses onto one baseline. Those fallback lines also carry the paragraph's `w:spacing` line rule instead of a fixed single-spaced box.
- a2d08a8: The DOCX editor's mouse cursor now reflects what is under it. Hovering typeable text shows the caret cursor and everything else shows the arrow, where the canvas renderer previously painted one arrow over the whole document.

  A position alone could not drive this: the display hit test resolves a caret everywhere on a page that carries any text, margins included, so it cannot say whether a click there would type. `hit_test_regions` now also reports what the point landed on, as `target` on its result — `"text"`, `"image"` or `"none"`. It is the same answer a click acts on and follows the same order: a selectable picture first, since the pointer path picks one before it ever asks for a position, then a run's own box, then the page's typeable area. That area is the authored content box, so the gutter between columns counts like the columns it separates, minus the page's note areas, which this path cannot edit — a click in a footnote lands in the body above it, and the pointer no longer invites one. An area with no positionable text reads as no target for the same reason: a click there jumps the caret to the end of the document.

  A picture is a select target rather than text whatever its wrap mode, because both inline and anchored images carry a document position. One that carries none cannot be selected — a picture watermark — so text painted over it stays readable through it.

  `target` is additive and optional on `DisplayListRegionHit`, so a display-list query answered by an older wasm build still typechecks and reads as "not text". All three query paths — the stateless JSON exports, the session handle, and the resident editing engine — answer from the same resolver, so none can disagree.

  Header and footer bands read as text over their own runs and arrow elsewhere: a double-click there opens the band for editing at that word. While one is open only that band types; a read-only document types nowhere.

- 17f2ead: Inserting a DOCX table now produces one with borders. `insert_table` gave each new cell only its spans, so a table dropped into a document whose styles carry no bordered table style rendered as bare text with no rules at all — and saved that way too, since the writer lifts `w:tblBorders` out of the cells it finds.

  Every cell of a new table now carries Word's Table Grid rules: a single 0.5pt (`w:sz="4"`) black line on each of its four edges, so the grid reads the same as the one Word draws for its own inserted table. Resolved table borders have always lived on the cells in this engine — seeding pushes `w:tblBorders` down per position, the display list paints only what `tcPr.borders` names, and the toolbar reads its border state from there — so authoring them at the cell is what makes the table visible, survive a save, and come back bordered when the file is reopened.

  Referencing a style instead would not have worked: nothing synthesises a `TableGrid` definition into `styles.xml`, so a blank document has none to inherit from. Rows and columns added later still inherit the borders, since both copy their template cell's `tcPr`, and a suggested insertion carries them exactly like a direct one.

- 7799555: Existing documents with `nextColumn` section breaks now open, lay out, and save correctly across columns and page geometry changes.
- ba687e8: Footnote and endnote text is now reachable by the display hit test. A point that lands in a note area resolves against that note instead of the body line above it, and the pointer shows the caret cursor over a note's glyphs where it used to show the arrow.

  A note is a document of its own, so the region vocabulary had to grow to name one. `hit_test_regions` answers `"footnote"` / `"endnote"` alongside `"body"`, `"header"` and `"footer"`, carrying `noteId` the way a band carries its `rId`: the position then addresses the `fn:{id}` / `en:{id}` story, never the body. A note area stacks several such stories, so the point resolves against the note nearest it rather than the area as a whole — a click can never borrow a position from another note. Nearest counts both axes, because a note area lays its notes out in columns it starts at the same vertical position: telling a pointer in one column from the next takes more than its `y`. An area that paints nothing still owns the click, like an empty header band does, and names no story to route it to.

  That made the display list's own positions load-bearing. A note's primitives kept the note story's range, but anything without one inherited the body range of the reference mark anchoring the note — and under a note region that body number reads as a note-story position, a different document entirely. The reference label leading every note is exactly such a primitive, so this was no edge case: hovering a footnote's number answered with a body position. Those primitives stay unpositioned, and the body anchor rides on the region's `notes` entry, where the accessibility mirror already reads it.

  The label being presentation rather than story content has a visible consequence: it reads as no target, so the cursor is an arrow over a note's number and a caret over its text. A band behaves the same way over its own non-text, and the rule the cursor follows is to under-claim rather than promise typing where a click will not.

  Selection geometry follows the same scoping. `range_rects_in_region` takes the region and the part that owns it as one argument, so a header/footer is named by an `rId` and a note by an id that is never optional — two notes are two unrelated documents whose positions must not mix. `noteRangeRects` is its query-facade twin, and a selection over a note that runs to a bordered paragraph or a table keeps every line it covers rather than stopping at the border.

  The test that pinned note areas as holes in the typeable area is replaced by tests of the new behavior, and the area subtraction it described is gone: a point inside a note is answered by the note before the body is ever asked.

  `region` may now be `"footnote"` or `"endnote"` and `noteId` is optional on `DisplayListRegionHit`, so a display-list query answered by an older wasm build still typechecks. Clicking a note still does nothing — routing a selection into a note story is the editing mode's job, not the layout API's.

- 43ab7ba: Edited footnotes and endnotes keep their `w:footnoteRef` / `w:endnoteRef` mark on save, so Word still shows the note number in front of the note text. A footnote or endnote reference now counts as one position everywhere, so bookmarks and comments around a reference whose id has more than one digit no longer shift or disappear.
- 335bb21: DOCX layouts dense with tracked changes no longer collapse when measurement fonts are unavailable; overflowing fallback text is truncated instead of overprinting following runs.
- 3533411: The table border toolbar's buttons now do what their names say. `set_cell_borders` replaced a cell's whole `tcPr.borders` object with whatever it was handed, so pressing Top Border on a cell of a bordered table silently deleted that cell's other three rules, and Outside Borders gave every selected cell all four edges — a full grid rather than an outline. It now merges the sides it is given: an omitted side is left alone, `style: "none"` authors an explicit no-border, and a JSON `null` drops the authored side, the same patch convention `set_cell_text_format` already uses.

  Inside Borders wrote `insideH`/`insideV` straight onto each cell. Those keys describe a table's interior edges and have no meaning on a single cell, so nothing rendered them and the grid vanished on screen, while the writer still lifted a complete `w:tblBorders` into the file and the rules reappeared on reopen. `insideH`/`insideV` now resolve per cell to the physical edges interior to the selection, reusing the mapping seeding already applies when it pushes `w:tblBorders` down to cell positions — so an Inside Borders command paints the interior rules of whatever is selected and leaves the outline untouched, and a single-side button applies to the selection's own edge rather than to every cell in it.

  Saving no longer invents table borders no cell carries: the `w:tblBorders` lifted back out of a table is now read from the cells that own each boundary, with `insideH`/`insideV` taken from an interior edge, instead of filling every missing side from the first border found anywhere in the table.

- 53c583d: Text boxes now keep their text when a document is saved, in the editor as well as the crate — the editor's save projection rebuilt every shape as an empty rectangle. Shape text bodies read from `wps:txbx` were dropped on the way out — including the `mc:AlternateContent` form Word writes for figure callouts, a table nested in a box, and a vertical (`vert="eaVert"`) writing direction — so every text box came back empty.
- d2e9577: `preloadOpcWasm`, `preloadParseWasm`, `preloadEditWasm` and `preloadLayoutWasm` now read a `file:` wasm asset from disk instead of handing its URL to `fetch`, matching what the synchronous path already did. This affects only hosts where the packaged asset resolves to a `file:` URL and the global `fetch` rejects that scheme: plain Node, and any Node or Bun process that has installed a DOM shim, since happy-dom replaces `fetch` with one that rejects `file:`. Browser and bundler consumers are unaffected — there the asset URL is http(s), so it still streams through `fetch` exactly as before, as does any other non-`file:` URL and any module or URL passed explicitly. Resolving the asset path also no longer passes a `URL` object to `fileURLToPath`, so a shim supplying its own non-native `URL` cannot defeat the disk read.
- cd305a5: DOCX layout now honors authored widow and orphan control, including disabled `w:widowControl` values inherited through styles.

## 0.0.4

### Patch Changes

- 5c9a482: ArrowUp/ArrowDown move the caret by visual line with persistent goal-X (including across paragraphs, pages, columns, and into tables), and content below tables is clickable and editable again.
- 5c9a482: Collaborative presence: remote collaborator carets and selections render as colored overlays with name flags, anchored by yrs sticky indices so they rebase exactly under concurrent edits; carets follow remote typing instantly by inferring position from document updates.
- 5c9a482: Opening a document now seeds the collaborative session directly in the Rust engine instead of materializing the full TypeScript document model and projecting it; the TS model is built lazily only where the public API still exposes it, and the internal DrawingML host package is dissolved.
- 5c9a482: Remote collaborators' edits no longer move the local viewport: relayouts triggered by remote updates anchor to the topmost visible line via yrs sticky positions and compensate the scroll offset, while caret scrolling fires only for local actions. Anchoring holds across page boundaries too, so text overflowing onto a new page (or pulling back off one) no longer jumps the viewport for either the author or a viewer.

## 0.0.3

### Patch Changes

- b34bb01: Docx typing hot path is 7x faster (resident region fast path, memoized font parsing, direct frame-delta encoding, incremental worker sync); pages no longer remount and flash on remote or structural edits; page bitmaps are windowed to the viewport on long documents; the caret is painted by the renderer in the same frame as the glyphs while typing and blinks in the DOM at idle.

## 0.0.2
