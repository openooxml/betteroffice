# @betteroffice/docx-react

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- 66642d1: **New:** The `cellTextDirection` table action and `textDirection` in the cells of the `setTableProperties` command turn the text of the selected table cells to read upwards or downwards, or back to horizontal.
- c2f058e: **New:** The `insertFootnote` and `deleteFootnote` commands of the worker-based DOCX editor add a footnote at the caret and delete one. A footnote whose number is deleted from the text is left out when saving.
- c96829b: **New:** The `insertEquation` command puts an Office Math (OMML) equation at the caret or in place of the selection, inline or as a display equation. OMML that is not valid is refused. **Breaking:** `LocaleStrings` gains the required key `commands.insertEquation`.
- dd85edc: **Breaking:** Writes into the locked contents of a content control are refused with `locked-target` (`EditError` in Python, `PROTECTED_CONTENT` for agents). Formatting a larger selection changes its open text and counts the locked paragraphs in `keptUnchanged`.
- 0d28c39: **Breaking:** Calls that change a table in a content control with locked contents return an error, and Tab in its last cell adds no row.
- e29b233: When the Word editor restarts its worker and a change cannot be restored, it says so in a notice. **Breaking:** `LocaleStrings` gains the required key `errors.changesNotRestored`.
- 1ccd113: Alignment, style, lists, indents and line spacing reach table cells and content controls in a selection.
- 1c5da93: "Replace All" in the DOCX editor replaces up to 10,000 matches at once, as one undo step, and goes through tracked changes as Word does. The dialog counts the matches in locked text, which stay as they are. **Breaking:** `LocaleStrings` gains one required key.
- 20fff4e: **Breaking:** `ParagraphPatchV1` in `betteroffice-docx-parse` gains the field `atom_edits`; set it to an empty list to keep the previous result. `DocxEditorRef` implementers must add `readShape`. `LocaleStrings` gains two required keys under `commands`.
- 20fff4e: **New:** The `insertShape` command puts a shape, line or text box in a Word document. `setShape` changes the size, position, wrapping, fill and outline of an existing one, and `readShape` on the editor ref reads them. New shapes work in shared documents too.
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
- ee8af4a: In the default DOCX, XLSX and PPTX editors, `onError` tells an app when the engine could not be loaded in the worker: the error has the `reason` `engine-load-failed`.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.
- 2d80a0c: All three React editors take a `File`, `Blob`, `ArrayBuffer`, `Uint8Array` or `null` as `file`, and `onError` says in `info.recoverable` whether the editor keeps working. In Word, `documentBuffer` and `documentName` are deprecated: use `file` and `fileName`.
- 2d80a0c: The three React editors share more of one API: `ref` and `onReady` with a cleanup function, `collaboration.presence`, `flushPendingInput()`, `version()`, `clearSelection()`, `readPositionAtPoint()`, `proposeChanges()` and `readProposals()` work the same way in Word, Excel and PowerPoint. `PptxEditor` also gets `renderPng()`, `mediaBytes()` and the types `PptxProposalRequest` and `PptxProposalResult`.

### Patch Changes

- 27aee01: The button 'Accept all' no longer stops partway when one change takes another one along, such as the rows of a deleted table.
- 741ce58: The font size button and Accept all include the text they show in their accessible names. The header and footer regions of each page are named with its page number.
- 308b6f9: The keyboard stays with the text when you click the card of a comment or tracked change, so you can go on typing. After you accept, reject or resolve on a card, you can type or undo at once.
- 9df30d8: In a shared document, deleting or resolving a comment stops when somebody changes its words or answers it at the same moment, and the page shows the new version.
- 5a77a37: Text that a colleague types right behind a word you have selected stays when you delete, replace or format the selection.
- b94b2a3: Clicks in the Word editor are answered sooner, most of all in empty paragraphs and in long documents.
- aef88ca: Right after you accept or reject a change you can format or use the arrow keys at once: each works where the caret stands, and what you type next follows.
- 546e582: Ctrl+X right behind another key cuts the chosen words, and what is typed or clicked behind it stays in order. Undo takes the cut back as one step.
- 5c8cc04: Ctrl+Home and Ctrl+End go from a table cell or a content control to the start and the end of the document, and in a header, footer or note to its own edges.
- 81fea7f: In a Word document that everybody may edit, joining a line with the last line of a section keeps the section's page size, margins, headers and page numbers. When you work alone, Enter in that line of text keeps one section break, at its end.
- 9e02129: Closing Find can now select the words it shows even when something you typed right before has moved them.
- efe24c2: In Word tables, turned text no longer widens an automatic column by its length, also after "Auto-fit to contents". A table inside a turned cell is fitted along the height of its row.
- 06de2a3: A reply that only the app's own list of comments holds gets a number of its own, also when several people reply at the same moment.
- 44a70e6: In the in-page DOCX editor, adding a row or column with the "+" beside a table, and its table properties, now go through the same checks as the other table commands. The "+" stays with its cell while the text above changes.
- be783c3: The toolbar of the worker-based DOCX editor shows the document's font and size while the caret is in a table inserted there, and the paragraph's font while it is after a field.
- 0ce845f: Saving a Word document keeps a plain text box that was not edited as the file had it, with the copy for older apps, also beside comments, footnotes, suggestions or nested tables. A repeated text box gets its own drawing number.
- 9289fbe: Keys, clicks and pastes right after a picture was dropped on locked words do what they do without the drop, and the picture stays.
- 94cf25c: The end of a line right before a suggested table or content control stays in place when you type, paste or press Delete over it from within the line, and text typed over a suggested table goes to the line behind it.
- 2280b7d: A suggested change of a whole line, such as its style, alignment, indent, list or spacing, or an inserted or deleted line break, has a card beside the line. The card names the change, and it can be accepted or rejected there.
- 801db99: Tracked rows of a table that stands alone in a content control now appear in the list of changes with every other change of the document. Accept all takes them with the text in their cells, and the worker-based editor goes to the row.
- f9a93f9: Bullets, numbering and indents over thousands of lines are applied in one piece, in the time of one change.
- e29b233: When the Word editor has to restart its worker, edits since the last checkpoint come back in their place: typed words, formatting, links, comments, decided changes, headers, pictures, check boxes and what programs changed.
- 511cd1b: A new web link on suggested text or in the result of a field in a DOCX file keeps its address when the document is saved.
- 3a8f05a: A new install shows each notice of the Word editor, such as "Link copied", only in the editor it belongs to.
- 8194850: The open card of a tracked change stays open when a change before it is accepted or rejected, also by somebody else.
- 90fe522: Accept and reject in the toolbar decide the selected tracked change, and only that one. In the worker-based editor they then go on to the next, as Word does. Next and previous stop at every change.
- dee9ac0: In shared documents, accepting or rejecting a tracked change, and going to the next or previous one, works while others type. A change somebody has just typed into is refused with a notice until the new words show; apps get `target-changed`.
- 146fe1a: The ruler shows the hanging indent of an opened document as a hanging indent, the same way as one that you set.
- 17b885b: In a document with text boxes, Enter or pasted lines in front of a picture, a field, an equation or a content control in the last line of a section show a notice and leave the line as it is.
- b135777: In a document with text boxes, a page break in front of a picture, a field, an equation or a content control in the last line of a section shows a notice and leaves the line as it is.
- cd6878d: In the default editor, Shift+Tab in a plain paragraph no longer moves the keyboard out of the document, where the next letters were lost. Escape, then Tab or Shift+Tab, leaves it, and screen readers now say so when the document gets the focus.
- c4facc8: The toolbar buttons no longer move when the caret goes into text with a longer font name. The font box keeps one width, cuts a long name off with dots and shows the full name as a tooltip.
- b84fb92: The borders of a table that ends its content control can be dragged like those of any other table.
- b61b4e3: Table Properties in the DOCX editor takes a table width typed with a decimal and rounds it to a whole number, as it does with the indent.
- 60e88d5: In table cells with turned text, a click puts the caret at the letter under the pointer. The caret and the selection follow the turned lines, and the up and down keys move between them.
- 25eb5eb: The text of a plain-text content control inside a line is typed in a field that a click on it opens.
- 9336b69: What is clicked and typed right after a key, a format or a paste that a content control's lock refuses stays in the document.
- d0ad147: Text typed right after accepting or rejecting a tracked change is no longer lost while the change is being decided.
- 1afd085: A tracked equation from Word is in the list of changes, and accepting or rejecting it decides it.
- 418f9ec: A new picture, link, comment or note in a document gets a number that nothing else in it names, so each link leads to its own part. A picture is never written with a link to anything but a picture.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- 418f9ec: Documents save new pictures in content controls and new pictures that are links, in the text, tables, headers and notes, also where the main part has another name. A picture with only a web address is left out and named in the save's report.
- 2ef153a: `DocxEditor`, `XlsxEditor` and `PptxEditor` keep the open document, with everything typed into it, while a React `Suspense` boundary around them shows its fallback. Autosave goes on meanwhile.
- 418f9ec: Documents save with a picture however its `data:` address is written: in capitals, with parameters or percent signs, or without base64 padding. One without readable bytes is left out and named in the save's report.
- 01dc2ea: The vertical ruler shows beside every page in view, with the margins of that page's section, instead of only beside the first page.
- Updated dependencies [1c01768]
- Updated dependencies [3bfc577]
- Updated dependencies [c296ebc]
- Updated dependencies [8a0e5ca]
- Updated dependencies [5bb1fa6]
- Updated dependencies [c4ba5de]
- Updated dependencies [fe917a3]
- Updated dependencies [93032a0]
- Updated dependencies [0778e57]
- Updated dependencies [1d08c9d]
- Updated dependencies [66642d1]
- Updated dependencies [6089395]
- Updated dependencies [93032a0]
- Updated dependencies [5a77a37]
- Updated dependencies [c39dade]
- Updated dependencies [f03ce76]
- Updated dependencies [b1409bd]
- Updated dependencies [829de23]
- Updated dependencies [2d80a0c]
- Updated dependencies [3425875]
- Updated dependencies [afecfac]
- Updated dependencies [1533958]
- Updated dependencies [d8a1238]
- Updated dependencies [a2fe4a4]
- Updated dependencies [d9fd3e1]
- Updated dependencies [d4cd98a]
- Updated dependencies [e94e939]
- Updated dependencies [e622b3b]
- Updated dependencies [546e582]
- Updated dependencies [d3b39bd]
- Updated dependencies [907e120]
- Updated dependencies [a26b5f1]
- Updated dependencies [ef44bc3]
- Updated dependencies [5c8cc04]
- Updated dependencies [cea5a3e]
- Updated dependencies [64cdc97]
- Updated dependencies [aad29c6]
- Updated dependencies [f1b3255]
- Updated dependencies [5651bc9]
- Updated dependencies [ab784db]
- Updated dependencies [495d718]
- Updated dependencies [81fea7f]
- Updated dependencies [d16a1c3]
- Updated dependencies [7779ceb]
- Updated dependencies [408bbec]
- Updated dependencies [65f6560]
- Updated dependencies [b5724b9]
- Updated dependencies [9e02129]
- Updated dependencies [d1e3220]
- Updated dependencies [efe24c2]
- Updated dependencies [c2f058e]
- Updated dependencies [ca470d6]
- Updated dependencies [e786f9c]
- Updated dependencies [96c7619]
- Updated dependencies [9e44c3f]
- Updated dependencies [d3a0a60]
- Updated dependencies [d3a0a60]
- Updated dependencies [d3a0a60]
- Updated dependencies [ae499eb]
- Updated dependencies [a2aa83b]
- Updated dependencies [c96829b]
- Updated dependencies [be783c3]
- Updated dependencies [2bdbce0]
- Updated dependencies [0ce845f]
- Updated dependencies [9289fbe]
- Updated dependencies [2bda57c]
- Updated dependencies [54f9a22]
- Updated dependencies [94cf25c]
- Updated dependencies [2280b7d]
- Updated dependencies [eef3b27]
- Updated dependencies [421d182]
- Updated dependencies [84f1c7a]
- Updated dependencies [dd85edc]
- Updated dependencies [741ce58]
- Updated dependencies [0d28c39]
- Updated dependencies [cf9636f]
- Updated dependencies [801db99]
- Updated dependencies [f9a93f9]
- Updated dependencies [7e91421]
- Updated dependencies [e29b233]
- Updated dependencies [41f1a6a]
- Updated dependencies [fb95a17]
- Updated dependencies [c7fb6d4]
- Updated dependencies [f7afca3]
- Updated dependencies [511cd1b]
- Updated dependencies [eb406ec]
- Updated dependencies [ab205d5]
- Updated dependencies [7cd9dac]
- Updated dependencies [43fcb87]
- Updated dependencies [2f7a0a6]
- Updated dependencies [6b8943f]
- Updated dependencies [eee9272]
- Updated dependencies [1ccd113]
- Updated dependencies [92c21ed]
- Updated dependencies [79c13f3]
- Updated dependencies [5246b05]
- Updated dependencies [f371e0f]
- Updated dependencies [ddc5c8c]
- Updated dependencies [534ff6d]
- Updated dependencies [629a13b]
- Updated dependencies [8b3289d]
- Updated dependencies [e181b5d]
- Updated dependencies [1bb3ff5]
- Updated dependencies [5ecb013]
- Updated dependencies [a8809b2]
- Updated dependencies [18aa759]
- Updated dependencies [99abe8b]
- Updated dependencies [0bb3194]
- Updated dependencies [338ef1f]
- Updated dependencies [ad0003d]
- Updated dependencies [b84fbf6]
- Updated dependencies [21a2ebd]
- Updated dependencies [1c5da93]
- Updated dependencies [81dfced]
- Updated dependencies [90fe522]
- Updated dependencies [dee9ac0]
- Updated dependencies [225a12c]
- Updated dependencies [11f6386]
- Updated dependencies [b29bc73]
- Updated dependencies [fd1dda6]
- Updated dependencies [17b885b]
- Updated dependencies [b135777]
- Updated dependencies [b48497d]
- Updated dependencies [0ef9a11]
- Updated dependencies [421d182]
- Updated dependencies [20fff4e]
- Updated dependencies [20fff4e]
- Updated dependencies [cd6878d]
- Updated dependencies [658777c]
- Updated dependencies [ee8dbf7]
- Updated dependencies [80c9cc6]
- Updated dependencies [a5eb6fa]
- Updated dependencies [aab1c70]
- Updated dependencies [69cd4b3]
- Updated dependencies [1d05ae1]
- Updated dependencies [f78bf73]
- Updated dependencies [5645dee]
- Updated dependencies [9ef6d6e]
- Updated dependencies [ccd7915]
- Updated dependencies [7760c66]
- Updated dependencies [b3d669e]
- Updated dependencies [1d08c9d]
- Updated dependencies [eee9272]
- Updated dependencies [b84fb92]
- Updated dependencies [278199b]
- Updated dependencies [b51253f]
- Updated dependencies [06f7235]
- Updated dependencies [3e92853]
- Updated dependencies [79d50c5]
- Updated dependencies [75edc50]
- Updated dependencies [d1be6dc]
- Updated dependencies [28946a2]
- Updated dependencies [6c4d5d7]
- Updated dependencies [e7f8515]
- Updated dependencies [4d5527e]
- Updated dependencies [6ba9d30]
- Updated dependencies [93032a0]
- Updated dependencies [9b1d667]
- Updated dependencies [e0c8b11]
- Updated dependencies [60e88d5]
- Updated dependencies [25eb5eb]
- Updated dependencies [9336b69]
- Updated dependencies [6e16d04]
- Updated dependencies [7928d55]
- Updated dependencies [75111af]
- Updated dependencies [3a1cfa4]
- Updated dependencies [8ed0e8a]
- Updated dependencies [94daab8]
- Updated dependencies [dccf890]
- Updated dependencies [58660e2]
- Updated dependencies [63ed97e]
- Updated dependencies [fd1dda6]
- Updated dependencies [fd1dda6]
- Updated dependencies [fd1dda6]
- Updated dependencies [72d92f0]
- Updated dependencies [b7ab263]
- Updated dependencies [b0b19ef]
- Updated dependencies [2253c20]
- Updated dependencies [1afd085]
- Updated dependencies [f28957c]
- Updated dependencies [30a55ea]
- Updated dependencies [418f9ec]
- Updated dependencies [6f0cdf3]
- Updated dependencies [833a9fd]
- Updated dependencies [06f7235]
- Updated dependencies [df13414]
- Updated dependencies [1926fdb]
- Updated dependencies [2c104d2]
- Updated dependencies [418f9ec]
- Updated dependencies [418f9ec]
- Updated dependencies [4ccbf86]
- Updated dependencies [90af3d1]
- Updated dependencies [231ef26]
- Updated dependencies [e9d55b3]
  - @betteroffice/docx@0.9.0
  - @betteroffice/docx-i18n@0.9.0
  - @betteroffice/fonts@0.7.0

## 0.8.1

### Patch Changes

- c08eef2: In a shared document, resolving, deleting and answering a comment now work while somebody else is typing. An answer keeps its text until it was added, and the editor says so when a comment action could not be done.
- 098ceb6: The first bold or italic text in a DOCX file no longer throws the line out of place while its font loads. Text typed with bold or italic already on now loads that font too.
- c88ab3e: A picture copied from a web page keeps its alternative text when it is pasted into a DOCX document.
- 39d9dfc: A reply that is refused after you left its document no longer shows its notice over the next one.
- cb113ff: When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
- 1dd03ba: When saving by key, button or command fails, the page now says that the file could not be saved and your changes are still here. A complete translation of your own may leave the new text out; it then shows in English.
- 1dd03ba: Inside a shadow root, for example in a web component, the menus of the Word and Excel editors take the mouse, and the Word editor's shortcuts work. A field of your own in Word's toolbar keeps its own undo, also in a web component.
- a019540: On a line behind a table, selecting words by mouse or keys no longer takes the table along unseen. Backspace at the start of a line behind a block content control, such as a table of contents, no longer deletes the control.
- Updated dependencies [d2a0bfd]
- Updated dependencies [67bc0a0]
- Updated dependencies [098ceb6]
- Updated dependencies [37a375e]
- Updated dependencies [451a8d0]
- Updated dependencies [2e3a28b]
- Updated dependencies [c7d8208]
- Updated dependencies [aa71ffd]
- Updated dependencies [0d9e677]
- Updated dependencies [33ab437]
- Updated dependencies [0bb29d8]
- Updated dependencies [33ab437]
- Updated dependencies [d1cea51]
- Updated dependencies [67bc0a0]
- Updated dependencies [cb6652d]
- Updated dependencies [7116b2a]
- Updated dependencies [c4e48f7]
- Updated dependencies [cb113ff]
- Updated dependencies [1dd03ba]
- Updated dependencies [90d5fe4]
- Updated dependencies [a019540]
- Updated dependencies [cb113ff]
  - @betteroffice/docx@0.8.1
  - @betteroffice/docx-i18n@0.8.1
  - @betteroffice/fonts@0.6.2

## 0.8.0

### Minor Changes

- e126c1d: The default DOCX toolbar now starts with the Paste split button; a host that wants a toolbar without it passes its own arrangement in `toolbar`. In narrower windows superscript, subscript and clear formatting move into More first.
- 9c88e71: Contents page numbers can be updated through `DocxEditorRef.refreshPageNumbers()` and the right-click menu, as one undoable edit. A linked contents line holds its number as one unit. Edited contents lines keep their page references when saved, and comments ending behind a one-line contents save correctly.
- 34aa8c0: In the default Word editor, page canvases now sit beside the page boxes, no longer inside them. Code or tests that look for `.canvas-page canvas` should use `canvas[data-page-index]`; clicks land on `.canvas-page`.
- f3611bd: The DOCX editor now accepts a single PNG or JPEG from the clipboard or an image-only HTML fragment with an embedded data URL.
- 4aef0f8: Plugins can opt into start, center or nearest alignment with `block` and reserve a top inset in CSS pixels with `offset` on `navigation.scrollToParagraph`.
- fe9f7d6: **Breaking:** `DocxEditStep` and `DocxEditOperation` gain `setCheckbox`, which has no `expect` or `suggest`, and `DocxContentControlValue` gains `{ kind: 'checkbox'; checked: boolean }`. Handle both in exhaustive switches, and check `value.kind === 'text'` before reading `value.text`.
- 3642030: Italic text in DOCX files now appears slanted even when the fallback font has only an upright style. Character spacing stays the same.
- 6f9d814: `<ToolbarCommand id="paste" />` now renders a split button with Paste and Paste text only. Its `className` now lands on the wrapper around both buttons, so CSS aimed at the button must target the inner button. **Breaking:** `LocaleStrings` gains four required keys under `pasteOptions`.

### Patch Changes

- 383413b: Replacing a table cell's only paragraph with simply formatted text keeps untouched content like text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, equations, content controls, merged cells, nested tables. Rust: `SplicedPart`, `S13SplicedPart` gain `replaced`.
- 97c7a3d: The end of a contents line is behind its whole page number again, not on the next line. Saving a long contents is faster. A heading edited after a page number update saves natively, and a new link address keeps the number a field.
- e135df2: In the main-thread DOCX editor, Replace and Replace All no longer change the wrong letters or delete a field, picture or line break that stands before the match. A match that runs across such an item is found but not replaced.
- e8e56db: Typed, pasted and replacement text in DOCX loses characters XML cannot hold, such as form feeds; they may stay if replaced text has some. A vertical tab still splits a paste or is refused. DOCX agent edits and CLI `replace` refuse U+FFFE and U+FFFF.
- 732c1f9: With the WebAssembly engine, saving a DOCX with a lot of text is faster. The saved file stays byte for byte the same.
- 36b23bd: After double-clicking to edit a header or footer, clicking again in the same table cell places the cursor without selecting the whole paragraph. A quick drag of a table border that ends before the first move is reported now resizes the table too.
- 774d1af: In DOCX table rows that start after skipped grid columns, undo no longer stops the editor from taking further edits, and shading, borders, and row and column commands now act on the cell with the caret instead of the cell to its left.
- f39f162: Merge Formatting now follows Word: bold, italic, underline and strikethrough stay only where they mark a part of the pasted text; text that carries them throughout takes the formatting at the caret. A paste with a table keeps them all.
- 03e51ab: Merging table cells adds no blank lines for empty ones, splitting restores the original column widths, and a row deleted after a merge stays deleted in the saved file. Borders can no longer be dragged from inside a merged cell.
- 3b1494c: Delete and Backspace now clear every highlighted cell of a table in the document body in one undo step, leaving the table and its cells in place. Shift+Delete over highlighted cells copies them.
- f8030cb: Tracked changes with negative `w:id` values now keep their ids when a document is opened and saved, so each change can still be accepted or rejected on its own.
- 0766599: The document outline now hides tracked deletions except those in host proposals and omits headings with no text left. `readOutlineHeadings` takes the revision ids of host proposals as an optional third argument.
- 774d1af: Page Setup and the Layout controls now read and write the section holding the caret, even in a table or content control, instead of the section on the page in view.
- f39f162: Pasting a picture that a DOCX document cannot use now shows a message, with Ctrl+V and, in the worker-based editor, from the right-click menu. Plain text beside the picture is pasted instead, as before.
- 7f93d58: Plugin overlays keep reading anchor geometry after a zoom change with `legacySyncApi` or when the editor runs without the worker.
- d742167: Deleting a plain paragraph between a simple table and another plain paragraph keeps untouched content such as text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, vertically merged cells, nested tables or content controls.
- f39f162: Selecting or typing right after a click in a footnote or endnote now keeps its place. Before, the click could finish late and undo the selection or move the caret.
- 388a1e5: Withdrawing a host proposal no longer opens the comments sidebar.
- 774d1af: The DOCX editor shows the caret in headers, footers, footnotes and endnotes. Typing there already went to the right place, but no caret was visible.
- a243a4c: Typing in a document with thousands of tracked changes no longer waits while the position of every change card is measured again and again.
- 4deee75: DOCX files keep both changes when a table row is a tracked insertion and a tracked deletion at once; the new `TableRow.structuralDeletion` holds the deletion (Rust `TableRow` literals must set `structural_deletion`). The React editor's `onSave` also receives `structureDropped` for saves in the document worker.
- f39f162: Shared Word documents now reject inserted or pasted pictures that are too large to sync and show a message without changing the document.
- e135df2: A document saves again after you suggest an alignment, a style or a list for a paragraph that holds an insertion you suggested before you last opened the file.
- 03336c7: Word files with very many `&` or `{` characters now open in a time that grows with their length. When saving, a chart inside another drawing keeps its own placement.
- f39f162: The menu of `<ToolbarCommand id="paste" />` now offers Merge Formatting in the worker-based editor: pasted text takes the font, size and colour of the text at the caret and keeps its links.
- 76a8ead: When the document or the selection changes while the toolbar's Paste button reads the clipboard, a message now says that nothing was pasted.
- e126c1d: Tooltips no longer run past the left edge of the window.
- e135df2: Typing in a paragraph that holds only a page break now keeps the break in many more documents. A break directly before a table can still get lost.
- b68bf67: Word pages stay sharp at zoom levels below 100%. Page canvases are no longer drawn through the zoomed pages host, which Safari and Chrome resampled and blurred.
- 4aef0f8: The editor now draws the pages in view when it sits inside a container scaled with a CSS transform.
- 4aef0f8: Plugin paragraph navigation in the worker editor now lands on the target paragraph even when its page has not been drawn yet.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 0bd0e0d: When the toolbar has an overflow menu, the first menu you open no longer waits for its code after a busy start.
- Updated dependencies [6c06b4f]
- Updated dependencies [f3611bd]
- Updated dependencies [774d1af]
- Updated dependencies [05c8c57]
- Updated dependencies [383413b]
- Updated dependencies [87bfdb9]
- Updated dependencies [45d6567]
- Updated dependencies [e135df2]
- Updated dependencies [97c7a3d]
- Updated dependencies [caa5c52]
- Updated dependencies [2466ae0]
- Updated dependencies [280a33c]
- Updated dependencies [69acf3f]
- Updated dependencies [93bd52f]
- Updated dependencies [f0db1eb]
- Updated dependencies [4b0397f]
- Updated dependencies [31dd46e]
- Updated dependencies [c301cf8]
- Updated dependencies [793c55e]
- Updated dependencies [4f2b54b]
- Updated dependencies [b209a7b]
- Updated dependencies [7f84e0b]
- Updated dependencies [21d8e81]
- Updated dependencies [2ccfa45]
- Updated dependencies [e135df2]
- Updated dependencies [935f099]
- Updated dependencies [50924a8]
- Updated dependencies [e8e56db]
- Updated dependencies [af001f3]
- Updated dependencies [732c1f9]
- Updated dependencies [1466455]
- Updated dependencies [2f0d7b3]
- Updated dependencies [f5cb90a]
- Updated dependencies [af3bfce]
- Updated dependencies [ae71966]
- Updated dependencies [f40f837]
- Updated dependencies [6c3c9ec]
- Updated dependencies [774d1af]
- Updated dependencies [2a15f64]
- Updated dependencies [3652e85]
- Updated dependencies [9c88e71]
- Updated dependencies [739b952]
- Updated dependencies [2a35bca]
- Updated dependencies [b91fc31]
- Updated dependencies [a262733]
- Updated dependencies [601deed]
- Updated dependencies [2a35bca]
- Updated dependencies [03e51ab]
- Updated dependencies [31dd46e]
- Updated dependencies [f68e7f0]
- Updated dependencies [3b1494c]
- Updated dependencies [2f0d7b3]
- Updated dependencies [f8030cb]
- Updated dependencies [739b952]
- Updated dependencies [0becbc6]
- Updated dependencies [0766599]
- Updated dependencies [0766599]
- Updated dependencies [edf9028]
- Updated dependencies [1eab35f]
- Updated dependencies [87f0d7c]
- Updated dependencies [774d1af]
- Updated dependencies [0766599]
- Updated dependencies [774d1af]
- Updated dependencies [2f0d7b3]
- Updated dependencies [d742167]
- Updated dependencies [f39f162]
- Updated dependencies [225e00b]
- Updated dependencies [774d1af]
- Updated dependencies [9957b3c]
- Updated dependencies [3c41901]
- Updated dependencies [4deee75]
- Updated dependencies [aee6ff3]
- Updated dependencies [96a3701]
- Updated dependencies [49bcc34]
- Updated dependencies [fe9f7d6]
- Updated dependencies [91c173f]
- Updated dependencies [b430dd5]
- Updated dependencies [e135df2]
- Updated dependencies [d0eaebf]
- Updated dependencies [af001f3]
- Updated dependencies [3642030]
- Updated dependencies [61a5f4d]
- Updated dependencies [36b23bd]
- Updated dependencies [b91fc31]
- Updated dependencies [e135df2]
- Updated dependencies [f0e4371]
- Updated dependencies [4acebfb]
- Updated dependencies [af001f3]
- Updated dependencies [03336c7]
- Updated dependencies [f39f162]
- Updated dependencies [6f9d814]
- Updated dependencies [1ccb994]
- Updated dependencies [e135df2]
- Updated dependencies [cb1b5f0]
- Updated dependencies [2ab98a4]
- Updated dependencies [98f8688]
- Updated dependencies [a18e167]
- Updated dependencies [05000e6]
- Updated dependencies [ad80b88]
- Updated dependencies [2929668]
- Updated dependencies [e40d305]
- Updated dependencies [102981d]
- Updated dependencies [3bb9cd0]
  - @betteroffice/docx@0.8.0
  - @betteroffice/docx-i18n@0.8.0
  - @betteroffice/fonts@0.6.1

## 0.7.1

### Patch Changes

- 55c1965: Paste and Paste as plain text in the worker editor's context menu now apply at the current selection, in order with typing. A paste that cannot be applied shows the paste-failed notice and reaches `onError`.
- Updated dependencies [cdb2836]
- Updated dependencies [24e6d1e]
- Updated dependencies [4628104]
- Updated dependencies [61c25f4]
- Updated dependencies [b41759c]
- Updated dependencies [27f70e2]
- Updated dependencies [b7352a5]
  - @betteroffice/docx@0.7.1
  - @betteroffice/docx-i18n@0.7.1

## 0.7.0

### Minor Changes

- e5b0c81: `DocxEditor` accepts `fontSource`, `fontLoading` and `fonts` on the worker route. Deprecates `measurementFontProvider`, `preloadFontScripts`, `configureDefaultFonts` and string `fonts` weights. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.
- 23623af: Adds opt-in `EditorToolbar.InsertMenu` and its `InsertMenuProps` type for custom formatting rails, with Insert actions available in More when space is tight. Table and Break choices stay reachable near viewport edges in the rail and menu bar.
- 398666d: Adds `readReview()` to read tracked changes and comments with live anchors at one document version.
- efa0fdb: The DOCX editor ref's `readRevisions` now also returns the `version` the tracked changes were read at, so a host can pass it as `expectVersion` to `applyEdits`.
- 1617925: Opt in to Word’s All Markup view by setting `trackedChanges.appearance` to `'word'` for author colors, underlined insertions, struck deletions, and margin change bars. Defaults to `'default'`.
- 053aec2: Adds `autosave`, which saves through the editor's own save path after a quiet period, plus `onSaveState` for host chrome and errors, and exports the `AutosaveState`, `AutosaveInfo` and `AutosavePolicy` types. Off by default; `autosave={false}` pauses.
- 2fe9952: Adds `preloadFontScripts` to the worker editor: the bundled sliced fallback face for the named scripts loads whole in the background, so newly typed text in those scripts does not wait for its outlines. Off by default.
- 2336a61: Add `readRevisions()` to the editor ref, listing pending tracked changes by revision id with kind, author, date, preview and per-site ranges. `scrollToChange` now also accepts a string revision id.

  **Breaking:** `DocxEditorRef` implementers must support string `scrollToChange` IDs and add `readDocument`, `readRevisions`, `readReview`, `blur` and `scrollToRange`.

### Patch Changes

- 9954840: Docs and sheets autosave report `saved` only after `onSave` received the bytes. If `onSave` is absent when a save finishes, the state stays `dirty` and autosave saves again once `onSave` is passed.
- e16a8d9: Accept All in the editor now resolves a document's tracked changes in a few steps instead of one step per change, so it stays fast on long documents, and it undoes as a single step.
- acf0ba5: The in-thread editor calls `onReady` after the full document first paints and supports toggling table gridlines. Saves no longer carry over an earlier save’s report.
- 721a04b: Toolbar character formatting (size, font, bold, italic, underline, strikethrough, superscript, subscript, color, highlight, clear) now applies to every cell of a multi-cell table selection. Mixed sizes take the chosen size, and each action undoes in one step.
- ed8d50f: A comment with several ranges stays listed while any of its ranges survives; `onCommentDelete` fires only after the last range is gone.
- 149c353: The worker editor's typing echo now also draws Hangul and lines that mix fonts, in the body and in table cells, before the worker frame arrives, wherever it can match the engine's pixels. On by default.
- 7d0ed33: Adds `DocxEditorRef.blur()` to remove keyboard focus and commit any text being composed.
- 555c648: Adds `readDocument()` to return the full DOCX model and its edit version on both editor routes.
- 850c4be: Adds `scrollToRange` to select and reveal text using offsets from the requested revision view.
- 38adebc: With fontLoading 'preload', a WOFF2 face passed in the editor's fonts prop (as data or src) is now decoded before measurement, so text measures with its own glyphs; an undecodable one reports a FontOptionsError.
- 7b2aee7: With default fonts, the DOCX editor loads its font module while the file is being read instead of afterwards. The font files requested stay the same. The fonts README shows how a page can preload faces.
- a86f55f: New links take the document's existing Hyperlink character style. A link inserted at a bare caret uses the URL as its text, with the caret after it. A link whose underline is turned off keeps that when saved.
- 581d663: `createT`, `deepMerge` and `TFunction` are now exported from `@betteroffice/docx-i18n/runtime` as well as the package root. The editor uses the new entry, which loads no locale data.

  **Breaking:** `@betteroffice/docx-react` now imports `@betteroffice/docx-i18n/runtime` and `@betteroffice/docx-i18n/en`, so add both entries to your import map.

- 46434b2: Text composed with an input method is now typed into the document as it is composed, in the document's font, instead of drawn in an overlay. `insertText` takes an optional `replaceBefore`, the text to replace right before a collapsed caret.
- e5f10da: Word pages stay sharp at fractional device pixel ratios, such as 125 % and 150 % display scaling, instead of being smoothed by the browser.
- 177a64b: On a phone the DOCX editor opens fitted to the screen width when no initial zoom is given, and a two-finger pinch zooms the page. Desktop layouts where the page fits are unchanged.
- ff84562: A plugin overlay over a reservation now stays mounted through a relayout that changes no document content, such as a font finishing loading. It still drops at once when its reservation is removed, changed or moves to another page.
- 4d943f1: Accepting or rejecting a tracked change by an ID from `readRevisions()` works while the review panel is still loading.
- 375547c: DOCX bold requests thicken glyph outlines when no bold face is available, without changing text layout. The editor keeps the same weight while typing.
- b557f15: A reply typed on a tracked text change in the default `DocxEditor` is now kept, as a comment on the changed text, instead of being lost. Replies to other kinds of tracked change report an error.
- 81e5bb8: The worker DOCX editor announces unbuilt page ranges to screen readers while their text is still loading, and loads that text within a bounded time on a busy main thread instead of waiting for idle time without limit.
- 3a284a9: `fontSource.bundled.baseUrl` loads versioned document font packs and reports missing files through `onError`. Worker requests for slices from that root reject redirects.
- 7b2c8b1: The default worker editor passes the save report to `onSave` as its second argument, as the in-thread editor does.
- 1581e2a: **Breaking:** In worker editors with uncontrolled comments, `onCommentDelete` now fires for the thread root when its anchor disappears, so confirm permanent deletion with `readReview()` before deleting stored comments because undo can restore the thread.
- d58bdf6: Worker DOCX editors hide comment threads when their anchors disappear and restore them when the anchors return. Saved files retain those comments throughout.
- 9f04605: On the worker route, `scrollToParagraph` also finds paragraphs in table cells and block content controls.
- 0bdbb27: Worker route: `scrollToParagraph` honours the highlight flash options; save and open return the documented command statuses, and find/replace pre-fill plain selected text.
- 5686608: Clarifies that the deprecated `legacySyncApi` and `experimentalWorkerOpen` props stay available through 0.x and are planned for removal in 1.0.0. The same timeline applies to deprecated XLSX and DOCX font options, including string `weight` values in DOCX `fonts`.
- af30d36: Fixes memory retention when toolbar groups or submenu triggers are removed.
- Updated dependencies [f711c55]
- Updated dependencies [ac216da]
- Updated dependencies [f790982]
- Updated dependencies [87ce177]
- Updated dependencies [0069752]
- Updated dependencies [acf0ba5]
- Updated dependencies [82bd620]
- Updated dependencies [948999f]
- Updated dependencies [45e96dc]
- Updated dependencies [bee9d4d]
- Updated dependencies [3a1ad43]
- Updated dependencies [721a04b]
- Updated dependencies [212e046]
- Updated dependencies [138dfdc]
- Updated dependencies [ed8d50f]
- Updated dependencies [811b6e3]
- Updated dependencies [509604d]
- Updated dependencies [d046643]
- Updated dependencies [8118d9a]
- Updated dependencies [0af4409]
- Updated dependencies [6b66a7b]
- Updated dependencies [149c353]
- Updated dependencies [555c648]
- Updated dependencies [850c4be]
- Updated dependencies [f73a825]
- Updated dependencies [1656bef]
- Updated dependencies [c9a261c]
- Updated dependencies [7b2aee7]
- Updated dependencies [e5b0c81]
- Updated dependencies [94e792d]
- Updated dependencies [68d522e]
- Updated dependencies [4a44ebb]
- Updated dependencies [a86f55f]
- Updated dependencies [581d663]
- Updated dependencies [5562507]
- Updated dependencies [46434b2]
- Updated dependencies [7155bfd]
- Updated dependencies [e54268e]
- Updated dependencies [1581e2a]
- Updated dependencies [1e67cb2]
- Updated dependencies [ed1cf7f]
- Updated dependencies [a4afeff]
- Updated dependencies [58aca69]
- Updated dependencies [3099ee3]
- Updated dependencies [2423021]
- Updated dependencies [99a3e9b]
- Updated dependencies [9cd8351]
- Updated dependencies [ea9805e]
- Updated dependencies [370925b]
- Updated dependencies [5da49cf]
- Updated dependencies [1ccddd8]
- Updated dependencies [2647383]
- Updated dependencies [c03b83e]
- Updated dependencies [1581e2a]
- Updated dependencies [e452fb5]
- Updated dependencies [44ff013]
- Updated dependencies [c14ee76]
- Updated dependencies [398666d]
- Updated dependencies [6f36d31]
- Updated dependencies [6b1affd]
- Updated dependencies [39905f3]
- Updated dependencies [e919d47]
- Updated dependencies [a52db54]
- Updated dependencies [1c277dc]
- Updated dependencies [5f07dd7]
- Updated dependencies [375547c]
- Updated dependencies [b3b8b9a]
- Updated dependencies [3e83846]
- Updated dependencies [b02cf6c]
- Updated dependencies [d38f47b]
- Updated dependencies [f613d62]
- Updated dependencies [1617925]
- Updated dependencies [85fd7fc]
- Updated dependencies [1cfb642]
- Updated dependencies [15366f8]
- Updated dependencies [3a284a9]
- Updated dependencies [d998c3d]
- Updated dependencies [1576799]
- Updated dependencies [7b2c8b1]
- Updated dependencies [d58bdf6]
- Updated dependencies [684303d]
- Updated dependencies [26ff0b5]
- Updated dependencies [504f163]
- Updated dependencies [305d381]
- Updated dependencies [926fbd3]
- Updated dependencies [a252262]
- Updated dependencies [e3868a7]
- Updated dependencies [ca6d115]
- Updated dependencies [e452fb5]
- Updated dependencies [2fe9952]
- Updated dependencies [71c52b6]
- Updated dependencies [21815d4]
- Updated dependencies [bfaa2b6]
- Updated dependencies [1581e2a]
- Updated dependencies [9a9dc4b]
- Updated dependencies [e163044]
- Updated dependencies [2a7580d]
- Updated dependencies [2336a61]
- Updated dependencies [662a971]
- Updated dependencies [b74719a]
- Updated dependencies [59a9c66]
- Updated dependencies [133a83b]
  - @betteroffice/docx@0.7.0
  - @betteroffice/fonts@0.6.0
  - @betteroffice/docx-i18n@0.7.0

## 0.6.1

### Patch Changes

- @betteroffice/docx@0.6.1
- @betteroffice/docx-i18n@0.6.1

## 0.6.0

### Minor Changes

- 3773773: Attached agent proposals use the shared engine; standalone behavior is unchanged. Adds opt-in DOCX `editPeer`, `proposeAsync`, `rejectAsync`, `discardAsync`, `keepRevisions`, `replaceText.at`, typed `TrackedRevisionConflictError`, `AcceptDateUnsupportedError` and `ProposalDecidedInEditorError`, and XLSX `getProposalStatus`, `onProposalChange` and `isProposalStale`.
- cc2dc6c: Drawing atoms and structured image/unsupported inlines expose `drawing` (`wp:docPr` properties, placement and type) by default. Plugins request drawing frame rects via the `drawing` target. Previously seeded sessions lack `drawing` until reseeded. Set new `TextAtom`, image/unsupported `InlineKind` and `DocxExportInline`, `RunContent::Drawing`, `RunContent::Shape`, `RunContent::Chart`, `RunContent::OpaqueDrawing` and `ChartA11yAttrs` fields.
- 02bd5be: DOCX uses installed font packs by default for characters they cover. Uncovered scripts and unavailable CJK families retain browser and Google Fonts fallbacks unless disabled; configured fonts and document embeds still take precedence.
- ba48e63: `DocxEditor` gains `shortcuts` and `onShortcutIssue`: hosts can remap or disable keyboard shortcuts in worker and non-worker modes, and menus, tooltips and the shortcuts dialog show the result.
- e639401: `docxMiniToolbar()` from the new `@betteroffice/docx-react/mini-toolbar` subpath is an opt-in plugin: a floating toolbar above selected text with bold, italic, underline, strikethrough, clear formatting and paste as plain text, or the items a host lists.
- 4cb2369: Text pasted from Word or a browser keeps its formatting in the worker editor: bold, italic, underline, strikethrough, font, size, colour, highlight and links. Paste Options then offer keeping that formatting, merging it with the surrounding text, or keeping text only.
- 5edcbc3: Paste Options: after pasting formatted content copied in the editor, or a table, a small menu offers keeping the source formatting, merging it with the surrounding text, or keeping text only. Set `pasteOptions={false}` to turn it off.
- fdb3aa8: Plugins can read `snapshot.inputFocused` and return focus to the document with `context.focusDocument()`, which keeps the selection. Both members are required, so hand-built snapshots and contexts (e.g. test doubles), including snapshots passed to the selection placement helpers, must add them.
- 3f67d2e: Adds `placeFloating`, which places a box above or below an anchor inside the viewport, and `useDocxSelectionPlacement` / `createDocxSelectionPlacement`, which place a plugin's box by the current selection and keep it through a relayout of the same selection.
- 87f79c9: `DocxEditor` gains `onReady(api)`: on the worker editor it is called once per document after its first page has painted, on a later turn, with the api the ref exposes, and never after the editor has unmounted or the file has changed.
- 8b78827: The worker-only editor now gives pages it has not built yet a plain text mirror, so screen readers and find in page reach the whole document. New `unbuiltPageMirror` option: `'text'` (default) or `'off'`.
- 269d242: Adds `snapshot.focused`, `snapshot.locale`, `focus-change`, and `locale-change` for installed plugins by default. DOCX and PPTX also expose `geometry.viewport` and `viewport-change`; the experimental event unions gain variants affecting exhaustive switches.
- 86b9ec4: Granted mutating built-ins now run from a trusted gesture in the plugin's own UI until that event's dispatch and queued microtasks finish; other plugins and later calls refuse with `unsupported-policy`. Plugin panels, overlays and sidebar cards sit in a `display: contents` wrapper.
- 5945e66: Plugins gain experimental `selection-settle` events, `snapshot.selectionSettled` and `{ kind: 'selection' }` anchor geometry. DOCX plugins receive header and footer caret moves. Remote edits removing the caret's story clear selection. Supply `selectionSettled` in DOCX and XLSX snapshot providers and implement XLSX's new `readAnchorGeometries` in geometry providers.
- e4b365a: `resolveDocxShortcuts`, `resolveXlsxShortcuts` and `resolvePptxShortcuts` load from each package's `./shortcuts` subpath, keeping them out of the editor bundle. They were never released from the package root, so nothing breaks.

### Patch Changes

- 79b93d3: The caret takes the colour of the text under it and stays visible on dark shading or highlights. The DOCX worker caret and the XLSX cell editor no longer pick up the host page's text colour.
- fb7f6da: Suggesting mode now tracks character formatting and hyperlink edits through optional `suggesting` authors on `toggleMark`, `formatRange`, `clearFormatting` and `setHyperlink`. Character formatting over fields or inline content controls is refused with `SuggestedFormattingOverContainerError`; commands return `unsupported-suggesting`. Rust matches must handle `OpError::SuggestedFormattingOverContainer`, and `RunFormatting` literals must set `format_change`.
- b7fa550: Adds Clear formatting shortcuts by default: Ctrl+Space on Windows and Linux, and ⌘\ on macOS, with translated shortcut help in every locale. Shortcut bindings can now be restricted to a platform through the optional `platform` field.
- 14495c1: Keeps comment cards visible and steady while typing as their anchor positions update.
- 359b7f2: The text context menu closes when you click anywhere outside it, including inside the page in worker mode.
- 7a43677: The text and image context menus and the link popup close on a click outside them even when it comes right after they open.
- 0372f1d: Reads now include `drawings` on inline content-control atoms by default, including text boxes and revision views. Drawing geometry targets accept an optional `index` to address a drawing inside a control, including footer controls. Rust `TextAtom` literals must set `drawings`.
- dc75d14: Copying, cutting and pasting text inside the docx editor keeps its character formatting and links, also into table cells and between documents, where formatting pastes as direct formatting. Rich text targets get the formatting too.
- 6887ab6: A cut (Ctrl+X or Shift+Delete) whose selection holds objects the clipboard cannot carry, such as notes, shapes, charts, equations, content controls or page and column breaks, is now refused with a notice and a recoverable `onError` report instead of deleting them. `DocxClipboardSlice` gains `leftOut`.
- 16b9fe4: Drag selection does less work per step: the worker keeps parsed pages between steps and answers a step with one message. `createDisplayListQueries` takes an optional `storePages` cap on parsed pages.
- 19ea3e2: Under React Strict Mode, the worker editor's search, commands, layout-complete waits and change listeners stopped working after the development remount; they now keep working.
- 8685244: The Find and Replace dialog takes the focus as it opens and selects the text it starts with, and the Replace field takes the focus as its row appears. Text typed right after opening goes into the dialog.
- 1608bd7: The in-thread editor no longer jumps back to the top of the document when you start scrolling while it is still opening.
- cc7f362: Opening a Word document no longer downloads the save engine up front. The editor prepares saving as soon as you edit or reach for Save, so the first save stays fast and read-only opens download less.
- fc50a58: Unless hidden text is shown, DOCX rows marked `w:trPr/w:hidden` with entirely hidden content occupy no height and paint neither borders nor shading. Marked rows with visible content render. Fully hidden tables take no space. Cells retain document row numbers. Initialize new `TableRow` and `TableRowFormatting` fields.
- 25ed84c: Word documents stay more responsive during typing and scrolling. Hit-test preparation waits for scrolling to pause and, while the editor is focused, for two seconds without document changes; larger pages wait for more idle time.
- b64dd94: A scroll position the host restores while a document opens is kept: the editor's default caret at the start of the document no longer scrolls the view back to the top.
- 0ca9421: Text being composed with an input method (Korean, Japanese, Chinese) now shows at the caret, or at the start of the selected text it replaces, in the worker editor while it is composed, instead of appearing only after the composition commits.
- 09241d2: The Layout menu's Size list no longer repeats the inch dimensions of Japanese paper size names next to the sizes in the ruler unit.
- afffd29: Adds a Layout menu by default with margin presets, orientation, paper sizes, and indentation controls in both DOCX editors. Preset dimensions follow `rulerUnit`, and labels are translated in every locale.
- 743afd6: Editing a link from its popup no longer pulls the caret back to the text field a frame after the form opens, which could put a typed address into the link's text.
- 791e12f: DOCX link popups now use the whole hyperlink text when it spans multiple painted runs, rather than just the clicked fragment.
- 09b46fc: Bullets and Numbering create a list of their kind or join the one directly above or below, put a selection on one list, and lay it out as saved. The engine gains `ensure_list_definition_after` and `paragraph_style_numbers`; `ensure_list_definition` also returns `listLevelIndents`; an engine without `ensureListDefinition` refuses `toggleList`.
- 57fa9d7: Screen reader page mirrors read a visible list bullet as a localised word, never its stored character. `DocAttrs` gains `listMarkerBullet` and `MirrorLabels` gains `bullet`; without either, a bullet stays hidden. Rust `DocAttrs` literals must set `list_marker_bullet`.
- 736fcba: Screen reader page mirrors read a picture without alternative text as "Picture", and no longer expose a shape without a name as an unnamed image. A shape's text still reads.
- 533fb57: The native DOCX engine now enforces the worker heap limit: a call past it fails with the same out-of-memory error as wasm, and its object refuses later calls. A limit turns heap counting on; without a limit or `startHeapCounting()`, counting costs nothing.
- 590615b: The native DOCX engine can report its editing heap per thread. Counting is off by default; `startHeapCounting()` from `@betteroffice/docx/yrs` turns it on. Pressure events on native need a host memory budget.
- 8e6d70f: Navigating to a paragraph (from a plugin or the API) after an edit now stays at the paragraph, instead of jumping back to the caret when the editor paints the next frames.
- 6b60afa: The caret in the canvas editor takes the colour of the text under it, so it stays visible on dark cell shading, dark highlights and in dark mode.
- 60f7a7d: The Column width, Resize image and Move image dialogs show styled, spaced Cancel and Apply buttons and bordered fields, matching the editor's other dialogs.
- 2a2f92b: The error page for a document that cannot open now says whether the file looks damaged or uses something the editor can't read yet, when the engine's message tells them apart.
- 9e291d0: Worker-editor pages outside the viewport now skip rendering work while scrolling, so large documents scroll with fewer dropped frames; layout, accessibility and find are unchanged.
- 4b9ca33: Fixes the page indicator flashing when resizing the editor or rotating a phone.
- 45954df: Worker-editor pages now sit on whole device pixels and match their canvas size exactly, so page text is shown 1:1 instead of slightly resampled at 100% zoom on every display scale.
- 8d05835: The Page Setup dialog shows and accepts margins in centimeters when `rulerUnit` is `'cm'`, in both editors.
- 6708632: Adds the `paragraphSpacing` command and paragraph spacing controls in the line spacing menu for both editors. The menu and spacing dialog are available by default with translated labels.
- e5533dd: Paste and paste as plain text pressed right after typing now paste: the command waits for the typed text to land instead of refusing because the document changed under it.
- fc2d6cf: Pasting text with more than 300 formatted runs no longer stalls the editor: such a paste inserts its text without run formatting, as earlier releases did, and offers no Paste Options.
- 5c56e62: Preserves paste formatting choices and later edits when the DOCX editor recovers. If recovery fails, the editor explains that the file itself is undamaged.
- 7187534: A Paste Options choice made right after a paste, or right after another choice, is now applied. Before, the editor could drop the choice and hide the control while it was still loading a font for the pasted text.
- 847685b: Pasting preformatted text with a very large number of lines from another application stops reading lines at the paste's paragraph limit instead of splitting the whole text first.
- 2bfee58: Escape pressed right after clicking a picture now leaves the picture, instead of being lost while the selection was still landing.
- 9f6d4cc: In the in-thread editor, a plugin's selection display range no longer drops to null when the layout is replaced under an unchanged selection; it keeps its previous range until the new layout maps it, then one `selection-change` follows.
- c2f553d: The caret now moves with prepainted text while you type, at its real height, and settles when layout arrives. Moving or blinking the caret no longer causes a page layout.
- d60b8e4: The worker editor opens bundled CJK faces from their skeleton and core and fetches outline chunks for the glyphs each page draws before painting it, so a first CJK frame downloads a fraction of the face; print waits for pending outlines.
- 48c6d3c: Opening a Word document downloads about 4 MB less by using a smaller module for caret and selection queries.
- 9588b74: The text context menu takes keyboard focus: arrow keys, Home/End and typeahead move between items, and Escape or choosing an item returns focus to the document.
- 85df306: The editor no longer writes a debug message to the browser console each time it scrolls the caret into view.
- ea3a8a7: Shift+Delete pressed right after typing, before the typed text has settled, now deletes the next character when nothing is selected, as it did before, instead of doing nothing.
- 5db0183: When the worker editor refuses a formatted paste, it now shows a notice instead of dropping the paste without a word.
- c48265f: A plugin asking for a reservation it no longer has now gets `missing-target` right away, instead of `layout-unavailable` until the editor relays out.
- 4182d03: Keeps a plugin's reserved boxes available while another plugin's reservations change or that plugin is removed, instead of every plugin's anchors disappearing until the editor relays out.
- 7a9c8de: A tracked-change balloon in dots review now appears where it belongs, instead of first showing one frame offset by the previous balloon's width.
- c8db6a8: Review cards in the sidebar no longer re-render while a document with tracked changes or comments scrolls, unless the card's own data or position changed.
- 13c71f9: Scrolling to a comment or tracked change in worker mode no longer reports failure when a font or render update lands in the same frame and leaves the selection where navigation put it.
- 11ce6ac: Ruler margin and indent markers show a tooltip with their name and value in `rulerUnit` while hovered, focused or dragged, and tab stop titles follow `rulerUnit`.
- ebd5027: The `sectionProperties` read takes an optional `paragraphs` list that limits the tab stops it returns to those paragraphs. The ruler uses it, so typing in long documents no longer waits for every paragraph to be re-read after each keystroke.
- 4bfed8a: Scrolling a document no longer repositions the hidden text input on every scroll step; the input now moves with the page content, which lowers main-thread layout work while scrolling.
- b3aac16: Scrolling a document no longer re-renders the toolbar and editor shell for every painted frame, which lowers main-thread work while scrolling. The page indicator also stays visible while frames arrive during a scroll.
- d0fb8c1: Table column borders and the table's right edge can be dragged to resize columns again in the default worker editor. Handles follow the borders at any zoom, and a drag is one undo step.
- 3056f24: Table row borders can be dragged to set a row's height in both docx editors. The height saves as an at-least `w:trHeight`, and a drag is one undo step. Adds `set_row_height` to the engine.
- 6d8fb19: A table that crossing undos left unlayoutable is now skipped instead of breaking layout; table commands and saves refuse with a coded error until redo restores it or it is deleted. Both engines add `unavailable_tables_from`. Exhaustive matches must handle `OpError::TableUnavailable`.
- 689a679: DOCX toolbar icon buttons no longer inherit the browser's default `2px outset` border or ButtonFace fill in hosts that do not load Tailwind preflight. Explicit `border` and `bg-*` utilities still win.
- 0f9f39e: In DOCX, the mark after a tracked inserted or deleted paragraph is drawn from the document's own default-family face when the document uses it and that face is loaded whole, and by the browser otherwise.
- 6091ab3: The editor now loads the fallback font for Chinese, Japanese, Korean, Arabic or Hebrew text typed or pasted into a document that had none, instead of drawing empty boxes until the document is reopened.
- c1509ed: Focus or a selection handed from a not yet built page now lands on the same paragraph in the page's full accessibility mirror once the page is built, and a page mirror rebuilt after an edit keeps focus and a selection that were inside it.
- 904e7f0: The clipboardSlice document read gains an optional cells range; omitting it keeps the old behaviour. In the worker editor, copy now completes with the selection it was pressed on, even when the selection changes right after.
- c993007: Dragging to select text no longer reads the document from the worker on every pointer move.
- 1d5efb7: The editors keep a left-to-right layout on right-to-left host pages, so the spreadsheet grid paints and menus stay on screen in Arabic or Hebrew apps.
- 21a60e5: The DOCX editor keeps one copy of each bundled font instead of several, which lowers memory while opening and editing documents, most for CJK documents.
- 2919067: The deprecation warning for `legacySyncApi` and the `@deprecated` comments that named 0.6.0 as the release removing the synchronous editor API now name 0.7.0. 0.6.0 still ships it.
- 23825ed: Screen-reader links in DOCX only expose safe targets, whatever their source. Following one from the keyboard or a screen reader opens it in a new tab without an opener, and an internal link moves the caret to its bookmark.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- ce6d66a: On XLSX and PPTX, focusing an input inside a plugin overlay now reports `focused` false, as DOCX does. On every engine, replacing the editor surface while it has focus reports `focused` false, and an editor opened in an unfocused window starts unfocused.
- c1d5485: Context menus, table tools, the shortcut dialog, rulers, error screens, presence chips and other labels that were always English now follow the editor locale, and numbers, units and times in them use its formatting.
- ad45f86: Editors decode packed fonts with their engine by default instead of downloading a separate decoder. Standalone font providers can opt into a decoder with `runtime.decoder`.
- 3af54c4: A menu opened while its list is still loading always appears once the list arrives, and keys pressed meanwhile no longer reach the document behind it; Escape and Tab still dismiss it.
- 8c70d22: Toolbar overflow and context menus now load their menu list separately and preload it when the browser is idle, so the editors' initial download is smaller. A menu that cannot load stays closed and retries.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- Updated dependencies [21d4394]
- Updated dependencies [5421e9e]
- Updated dependencies [5ec048d]
- Updated dependencies [1f2c008]
- Updated dependencies [1282f77]
- Updated dependencies [1d8ac98]
- Updated dependencies [3773773]
- Updated dependencies [01681e5]
- Updated dependencies [f99e53a]
- Updated dependencies [8875bfa]
- Updated dependencies [9e9309a]
- Updated dependencies [b2ccc11]
- Updated dependencies [9590d1e]
- Updated dependencies [232fe11]
- Updated dependencies [27130ef]
- Updated dependencies [c3d6f21]
- Updated dependencies [42fd2b6]
- Updated dependencies [c0ae1af]
- Updated dependencies [f831537]
- Updated dependencies [f9c8379]
- Updated dependencies [e1a414e]
- Updated dependencies [1a82d79]
- Updated dependencies [32371d3]
- Updated dependencies [a67d95a]
- Updated dependencies [c2b9ac7]
- Updated dependencies [675b859]
- Updated dependencies [062502a]
- Updated dependencies [fb7f6da]
- Updated dependencies [455254f]
- Updated dependencies [a13d67a]
- Updated dependencies [b7fa550]
- Updated dependencies [fedbb82]
- Updated dependencies [4592a3a]
- Updated dependencies [4a2cab2]
- Updated dependencies [69824f2]
- Updated dependencies [8ee77cd]
- Updated dependencies [802a67c]
- Updated dependencies [0372f1d]
- Updated dependencies [dc75d14]
- Updated dependencies [54a0219]
- Updated dependencies [7db6627]
- Updated dependencies [6887ab6]
- Updated dependencies [ccb79e9]
- Updated dependencies [16b9fe4]
- Updated dependencies [cc2dc6c]
- Updated dependencies [05e884f]
- Updated dependencies [78f28c5]
- Updated dependencies [cd6e71d]
- Updated dependencies [db2e1a9]
- Updated dependencies [46c17cb]
- Updated dependencies [c13d981]
- Updated dependencies [33fcb87]
- Updated dependencies [f6946f9]
- Updated dependencies [0226ab8]
- Updated dependencies [a9b74ab]
- Updated dependencies [363ceb2]
- Updated dependencies [cc7f362]
- Updated dependencies [3609ce4]
- Updated dependencies [0a4285c]
- Updated dependencies [02bd5be]
- Updated dependencies [c3c5294]
- Updated dependencies [c2281b5]
- Updated dependencies [2a1d763]
- Updated dependencies [fa2717d]
- Updated dependencies [53fa897]
- Updated dependencies [6a5dded]
- Updated dependencies [8e4260c]
- Updated dependencies [fc50a58]
- Updated dependencies [ba48e63]
- Updated dependencies [80fbccd]
- Updated dependencies [51390c5]
- Updated dependencies [869c704]
- Updated dependencies [b756b5f]
- Updated dependencies [e3b2ddb]
- Updated dependencies [b17eab1]
- Updated dependencies [773c633]
- Updated dependencies [8efeef9]
- Updated dependencies [cf6e362]
- Updated dependencies [51a1bbf]
- Updated dependencies [30134ef]
- Updated dependencies [bf8880c]
- Updated dependencies [f777004]
- Updated dependencies [f31b62e]
- Updated dependencies [f88d5cd]
- Updated dependencies [ccb79e9]
- Updated dependencies [002ac93]
- Updated dependencies [afffd29]
- Updated dependencies [09b46fc]
- Updated dependencies [5ea8ee1]
- Updated dependencies [3789492]
- Updated dependencies [afcb67e]
- Updated dependencies [10fbc38]
- Updated dependencies [fa27c3c]
- Updated dependencies [45aceb4]
- Updated dependencies [e639401]
- Updated dependencies [57fa9d7]
- Updated dependencies [464d5c6]
- Updated dependencies [2aa581d]
- Updated dependencies [59d467a]
- Updated dependencies [b0072d1]
- Updated dependencies [b1a4b01]
- Updated dependencies [140c8fa]
- Updated dependencies [736fcba]
- Updated dependencies [a09a352]
- Updated dependencies [8c6a8a7]
- Updated dependencies [5999962]
- Updated dependencies [29dc450]
- Updated dependencies [57f4975]
- Updated dependencies [533fb57]
- Updated dependencies [590615b]
- Updated dependencies [56c2c6c]
- Updated dependencies [f44c229]
- Updated dependencies [ce686a8]
- Updated dependencies [b312d8c]
- Updated dependencies [58f213a]
- Updated dependencies [3936cdb]
- Updated dependencies [129e1eb]
- Updated dependencies [2a2f92b]
- Updated dependencies [fa08d5d]
- Updated dependencies [3a0020d]
- Updated dependencies [4dc30ef]
- Updated dependencies [01ce3ff]
- Updated dependencies [61f3ae2]
- Updated dependencies [5a6445d]
- Updated dependencies [45954df]
- Updated dependencies [c0e297a]
- Updated dependencies [ed0a3ce]
- Updated dependencies [0cc6839]
- Updated dependencies [6708632]
- Updated dependencies [f0c1835]
- Updated dependencies [a159be8]
- Updated dependencies [f32900e]
- Updated dependencies [4cb2369]
- Updated dependencies [fc2d6cf]
- Updated dependencies [5c56e62]
- Updated dependencies [5edcbc3]
- Updated dependencies [934104f]
- Updated dependencies [22fc562]
- Updated dependencies [7796969]
- Updated dependencies [101fbe9]
- Updated dependencies [a9897ef]
- Updated dependencies [62605af]
- Updated dependencies [914dabc]
- Updated dependencies [4761a87]
- Updated dependencies [c2f553d]
- Updated dependencies [f78484e]
- Updated dependencies [d60b8e4]
- Updated dependencies [48c6d3c]
- Updated dependencies [27cfa5d]
- Updated dependencies [857b6ea]
- Updated dependencies [6b80d49]
- Updated dependencies [c98f495]
- Updated dependencies [7ad595e]
- Updated dependencies [e20cdb3]
- Updated dependencies [17c7d6e]
- Updated dependencies [4b0842b]
- Updated dependencies [f30d46e]
- Updated dependencies [bb1207f]
- Updated dependencies [875e0d6]
- Updated dependencies [11ce6ac]
- Updated dependencies [ebd5027]
- Updated dependencies [5e26101]
- Updated dependencies [94093ba]
- Updated dependencies [9ab2b61]
- Updated dependencies [524652d]
- Updated dependencies [5b6aed8]
- Updated dependencies [55ef1d4]
- Updated dependencies [1a76823]
- Updated dependencies [cfdeb9e]
- Updated dependencies [7599ffb]
- Updated dependencies [365b54f]
- Updated dependencies [60aeefa]
- Updated dependencies [fc50302]
- Updated dependencies [c3a8e27]
- Updated dependencies [734d754]
- Updated dependencies [cda31aa]
- Updated dependencies [c8e95a2]
- Updated dependencies [0499bb2]
- Updated dependencies [bb08976]
- Updated dependencies [8c6a8a7]
- Updated dependencies [a711586]
- Updated dependencies [84b271b]
- Updated dependencies [8b8cee7]
- Updated dependencies [2a45e05]
- Updated dependencies [6f65928]
- Updated dependencies [c08727c]
- Updated dependencies [3789492]
- Updated dependencies [670abd0]
- Updated dependencies [946f6f5]
- Updated dependencies [308f7b3]
- Updated dependencies [3789492]
- Updated dependencies [3789492]
- Updated dependencies [657aaea]
- Updated dependencies [35a4fc2]
- Updated dependencies [ec58a7d]
- Updated dependencies [514e876]
- Updated dependencies [67388a5]
- Updated dependencies [bbac3e7]
- Updated dependencies [ceb5208]
- Updated dependencies [ae6e7e1]
- Updated dependencies [d0fb8c1]
- Updated dependencies [e2acb8e]
- Updated dependencies [3056f24]
- Updated dependencies [298152c]
- Updated dependencies [6d8fb19]
- Updated dependencies [c74b2b8]
- Updated dependencies [c2e450c]
- Updated dependencies [c87ef90]
- Updated dependencies [0bee43d]
- Updated dependencies [7774f6c]
- Updated dependencies [59914af]
- Updated dependencies [689a679]
- Updated dependencies [dd8824c]
- Updated dependencies [6f381d7]
- Updated dependencies [d55af86]
- Updated dependencies [0f9f39e]
- Updated dependencies [6091ab3]
- Updated dependencies [675b859]
- Updated dependencies [16316e4]
- Updated dependencies [c1509ed]
- Updated dependencies [8b78827]
- Updated dependencies [d1fff89]
- Updated dependencies [f8c262a]
- Updated dependencies [dab515e]
- Updated dependencies [f428dee]
- Updated dependencies [c0fc51b]
- Updated dependencies [981a867]
- Updated dependencies [5c79fa5]
- Updated dependencies [51969ae]
- Updated dependencies [904e7f0]
- Updated dependencies [0c57a22]
- Updated dependencies [fe023f2]
- Updated dependencies [ad45f86]
- Updated dependencies [b8395eb]
- Updated dependencies [f52a44a]
- Updated dependencies [53502c6]
- Updated dependencies [58a8ca6]
- Updated dependencies [21a60e5]
- Updated dependencies [4fb3025]
- Updated dependencies [7b30d80]
- Updated dependencies [37199d9]
- Updated dependencies [23825ed]
- Updated dependencies [eb5c453]
- Updated dependencies [681b02e]
- Updated dependencies [6378188]
- Updated dependencies [842d624]
- Updated dependencies [d56440d]
- Updated dependencies [86b9ec4]
- Updated dependencies [5945e66]
- Updated dependencies [351f13c]
- Updated dependencies [98beb7f]
- Updated dependencies [f1e7906]
- Updated dependencies [c14aa20]
- Updated dependencies [486e205]
- Updated dependencies [54d400a]
- Updated dependencies [d1166bc]
- Updated dependencies [7cf70f8]
- Updated dependencies [55c25ba]
- Updated dependencies [5013cfc]
- Updated dependencies [fd25d97]
- Updated dependencies [974d3ab]
- Updated dependencies [1175683]
- Updated dependencies [6478dec]
- Updated dependencies [e6d5c52]
- Updated dependencies [763916f]
- Updated dependencies [f2df1e8]
- Updated dependencies [6d79fc5]
  - @betteroffice/docx@0.6.0
  - @betteroffice/docx-i18n@0.6.0

## 0.5.1

### Patch Changes

- f9f560c: Comment cards now match the tracked change cards: the same header with avatar, name and time, icon buttons for resolve and more options, a compact reply field and matching buttons. Resolving, the menu and replies work as before.
- 6f2d16b: In the default editor, a drag selection keeps up with the pointer on large documents, and the add-comment button stays put while selecting instead of flickering.
- 03591d5: Paragraph reads now include resolved outline levels and list markers in accepted and original views. Story reads report header and footer visibility when a complete layout of the current version is available.
- a7a89c8: Scrolling a document with many tracked changes is smooth again: review cards, dots and the summary no longer re-render on every scroll frame, only when their change, position or selection changes.
- 03e77d1: Scrolling documents with many tracked changes is smoother, and page details appear sooner after scrolling stops.
- 2669fa5: Documents with many EMF, WMF or SVG pictures show their first page sooner: the default editor rasterizes those pictures one at a time between other work and hands each finished picture to the page right away.
- Updated dependencies [3d4b60c]
- Updated dependencies [baf21df]
- Updated dependencies [acbd0df]
- Updated dependencies [b1fb96b]
- Updated dependencies [eb6df55]
- Updated dependencies [673dea7]
- Updated dependencies [c3eaf80]
- Updated dependencies [d211451]
- Updated dependencies [f9f560c]
- Updated dependencies [3fe4c80]
- Updated dependencies [cc9f38c]
- Updated dependencies [03591d5]
- Updated dependencies [c8c5d64]
- Updated dependencies [e4cf080]
- Updated dependencies [8c056d3]
- Updated dependencies [5f4a899]
- Updated dependencies [b2fa7b8]
  - @betteroffice/docx@0.5.1
  - @betteroffice/docx-i18n@0.5.1

## 0.5.0

### Minor Changes

- c688743: **Breaking:** Worker-only editing is now the default, and the editor ref's document reads and edits are async. Until 0.6.0, the deprecated `legacySyncApi` keeps the synchronous ref on the hybrid engine, and the deprecated `experimentalWorkerOpen={false}` keeps the 0.4 in-thread engine. See https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** On the default editor, passing `onChange(Document)` reports an error through `onError` and renders that error instead of the editor. Use `onDocumentChange({ version })` with async reads such as `readParagraphs`, and the ref's `save()`.
- c688743: **Breaking:** On the default editor, every synchronous ref member the worker-only editor does not implement, such as `getDocument`, `getSelectionInfo`, `addComment` and `applyFormatting`, throws `DocxSyncApiError` (`getDocument`, `getPageContent` and `findInDocument` throw `DocxAsyncOnlyError` in read-only and viewing sessions). Replacements: https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** `collaboration.onReplica` receives a replica whose synchronous `encodeStateVector`, `encodeStateAsUpdate` and `encodeStateAsUpdateChunks` throw; call them through `replica.async`. A pinned `clientId` whose clocks would be reused opens with a fresh id and a warning.
- c688743: **Breaking:** For plugin authors: hand-written geometry objects must implement `readAnchorGeometries`, `readPositionAtPoint`, `getPageRect` and `isPageBuilt`, read clients `listStories` and `readStories`, and anchor failures add the `pending` and `read-failed` codes. Update test fakes and exhaustive switches over failure codes.
- c688743: **Breaking:** In read-only and viewing sessions, `getEditorRef`, `getSelectionInfo` and `getPositionAtPoint` return `null`, formatting and comment edits are refused, and `onContentChange` never fires. Use `readSelectionInfo`, `readPositionAtPoint` and `onDocumentChange` instead.
- 43f168f: **Breaking:** `DocxEditorProps`, `XlsxEditorProps` and `PptxEditorProps` are unions, so interfaces can no longer extend them and `Omit` or `Pick` keep only shared props. Extend `DocxAsyncEditorProps`, `XlsxAsyncEditorProps` or `PptxAsyncEditorProps` instead. See https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** Collaboration refuses client ids of `Number.MAX_SAFE_INTEGER - 1` and above. Pin lower ids.
- a6d0f23: `DocxEditor` accepts `file` and `fileName` as aliases of `documentBuffer` and `documentName`; the older names win when both are set. `DocxCommandAdmissionError` and `DocxCommandAdmissionCode` are exported from the package root.
- 7a78494: Inline pictures can be dragged to a new text position, including right-to-left text. A drop caret appears when available, the move is one undo step, and Escape cancels. Suggesting mode and collaborative sessions do not move inline pictures.
- c688743: The default editor covers the full editing surface: formatting, lists, tables, images, headers and footers, notes, comments, tracked changes, content controls, page setup, watermarks, the ruler and hyperlinks.
- c688743: Plugins run on the default editor with anchor geometry, overlays, sidebar cards, commands and edit batches. Adds `read.listStories` and `read.readStories` to list and read all stories in one call, and opt-in layout `reservations` (`DocxReservationSet`) for plugin-drawn boxes.
- c688743: The default editor supports `collaboration`, with remote cursors, reconnect synchronization and undo that keeps other participants' edits.
- c688743: The editor ref adds async members such as `readSelectionInfo`, `findParagraphs` and `readPositionAtPoint` and deprecates their synchronous counterparts. `onError` gets an optional second `DocxErrorInfo` argument with `recoverable`.
- c688743: Long documents paint their first pages early, stay responsive while layout finishes and render sharp at any zoom. Outside collaboration the editor replays edits after a worker crash. Adds `pageMirror`: `'text'` keeps a lighter, text-only accessibility mirror than the default `'full'`.
- e030e1d: Tracked-change cards are one compact row: author icon, name, time and icon-only accept and reject buttons. Adds `trackedChanges` with an opt-in `display: 'dots'` margin mode, `getAuthorAppearance` and `renderCard`.

### Patch Changes

- a3d6f65: Clicking in a long document places the caret right away from the page already on screen, instead of waiting for the editor to finish laying out the selection, and typing straight after a click starts echoing sooner.
- b63a700: A `CollaborationProvider` on the worker editor's replica runs its sync protocol and presence in the document worker. The main thread forwards transport frames undecoded, one message per burst, and a burst of edits merges as one change. Its API and transport contract are unchanged.
- 417fc25: Context menu items such as "Select entire table" no longer do nothing when the caret moves within the same target while the menu is open. Editing items are still refused if the document changed after the menu opened.
- 3690563: Renamed worker editor DOM hooks: `.paged-editor__peerless-input` is now `.paged-editor__input`, `data-peerless-docx` is `data-docx-worker-editor`, `data-peerless-pages-host` is `data-docx-pages-host`, and test id `peerless-paged-editor` is `docx-worker-paged-editor`. Update host CSS and tests that select them.
- b3bb722: In the default editor, the selection highlight follows the pointer smoothly while dragging, and holding Shift with the arrow keys, instead of flickering between moves.
- 4431638: Typing right after a click on a long document shows its characters immediately.
- 92cfe52: Typed characters appear immediately in more places: centered headings, the last line of justified paragraphs, and text set in fonts with ligatures such as Calibri.
- 3690563: A document that cannot open now shows a short explanation, with the technical message under Show details. When the editor itself fails to load, a Reload page button fetches it again. A failed save reports a plain reason instead of internal text.
- fd4922e: The canvas live region now announces the first selection made after a document opens, such as a double tap that selects a word on a tablet.
- f0f4d5c: Floating pictures can be dragged in the default editor with a dashed preview, Escape cancellation, and one-step undo. Drags follow paint order, track scrolling and zoom changes, and cancel when leaving editing mode; pictures in cells or text boxes retain their existing pointer behavior.
- da6ade2: Text typed into the link dialog right after it opens stays in the field it was typed into, so a link inserted at the caret keeps the display text typed for it.
- 7a7df8f: A single click in a page's header or footer margin now places the caret at the nearest body text and focuses the editor, so typing starts there. Double-clicking still opens the header or footer.
- 66a06e4: The accessibility page mirror now updates in place after an edit: only the blocks whose content changed are rebuilt, and blocks that only moved get their document positions shifted. On large documents this removes most of the per-keystroke main-thread layout and style work.
- 674dd6b: Plugin overlays in the editable editor no longer unmount and remount on caret moves. Plugin geometry keeps answering from the last built frame while the document version and layout are unchanged, and still answers `layout-unavailable` after an edit until it is rebuilt.
- 3690563: `experimentalPrewarm` now warns once in development that it has no effect on the default worker editor.
- f1c4e97: Rapidly scrolling a long document no longer replaces the editor with its error screen.
- c688743: The toolbar is monochrome by default. Fixes IME and touch input, Tab, Shift+Enter, PageUp and PageDown, find, table copy and paste, toolbar overflow, comment cards and jumps to pages not yet drawn.
- 57887c4: Exports `DocxEditorNotReadyError` (`code: "editor-not-ready"`), which ref reads, `applyEdits` and `save()` reject with before a document has finished opening, so hosts can check for it with `instanceof`.
- b08c0ec: Tracked-change cards hug their content up to 240px, draw the dotted leader for the hovered card as well as the active one, and show the change below the header only when their position is ambiguous.
- 43f168f: Exports `DocxSyncApiError` (`code: "sync-api-unavailable"`), which synchronous ref members throw on the default editor, so hosts can check for it with `instanceof`.
- 206292f: EMF, WMF and SVG pictures now paint in the worker-only editor instead of leaving empty space.
- 5e3a968: The toolbar lists the document's paragraph styles and fonts when the editor opens a parsed document (the `document` prop or `loadDocument`), as it does for a file opened from bytes.
- 2ba7286: Typing a burst of characters in a docx document sends the keys typed while one insertion is still being applied as a single insertion, so fast typing no longer queues one layout per key.
- a205b2a: Typing into a document that is still opening no longer disappears silently: the editor says typing is paused until the document is ready, and leaves the document unchanged.
- cff1536: The default editor's menu bar has its Help menu with Report issue again, and `showHelpMenu={false}` hides it.
- 3690563: The default worker editor now shows the "Link removed" and "Link copied to clipboard" notices, and both follow the editor locale.
- 3690563: Worker editor labels, context menu items, object dialogs, note buttons, the draft recovery notice and the document reader now follow the editor locale. New keys have English values; other locales fall back to English for them.
- 3690563: Zoom accepts 10% to 500%, `initialZoom` included, and the presets gain 90%. Redo shows Mod+Shift+Z first and still accepts Mod+Y. Unsupported commands, such as Insert > Table of contents, are hidden from the default menus.
- c7a0b66: Copy and cut now keep pictures in the default docx editor and reject unsupported mixed selections before cutting. Pasting into the same or another editor adds an independent picture with its own media, and other apps receive the picture as HTML.
- 92cbda8: Floating picture resizes save position and size together, and locked corners shrink along either axis. Rotated pictures keep selection without resize handles. `insertImage` locks new pictures by default while preserving explicit unlocks.
- 92cbda8: Adds picture selection handles and corner or side resizing in the worker editor, enabled by default. Corner resizing preserves locked aspect ratios and supports Shift to keep the ratio.
- 4bffe0d: Fixes Backspace after tables leaving an invalid caret and Backspace between tables deleting table content. Backspace now moves into the previous table's last cell, and forward Delete preserves table boundaries.
- b2b3149: Select all (Ctrl+A or Cmd+A) in the worker-only editor keeps the page where it is, as Word does, instead of scrolling to the start and then the end of the document.
- d0091d9: The worker-only editor shows the text cursor over its pages again. Its ruler markers and collaborators' cursors no longer flicker while you type.
- Updated dependencies [43f168f]
- Updated dependencies [43f168f]
- Updated dependencies [632b42e]
- Updated dependencies [9d18c7b]
- Updated dependencies [efa2982]
- Updated dependencies [a83a9ba]
- Updated dependencies [6690097]
- Updated dependencies [814b976]
- Updated dependencies [d31f5ae]
- Updated dependencies [5c2d4a0]
- Updated dependencies [1af18ef]
- Updated dependencies [a3d6f65]
- Updated dependencies [072bff8]
- Updated dependencies [b63a700]
- Updated dependencies [c688743]
- Updated dependencies [8275f83]
- Updated dependencies [08c51da]
- Updated dependencies [608a4b3]
- Updated dependencies [4431638]
- Updated dependencies [92cfe52]
- Updated dependencies [dfad2a2]
- Updated dependencies [d7027be]
- Updated dependencies [3690563]
- Updated dependencies [c688743]
- Updated dependencies [c688743]
- Updated dependencies [c688743]
- Updated dependencies [91287cd]
- Updated dependencies [f0f4d5c]
- Updated dependencies [9b4e48d]
- Updated dependencies [2d6a44f]
- Updated dependencies [7a78494]
- Updated dependencies [c5f2b75]
- Updated dependencies [1f6f8cc]
- Updated dependencies [dc2ed15]
- Updated dependencies [66a06e4]
- Updated dependencies [b37ed64]
- Updated dependencies [f07de43]
- Updated dependencies [f2de9e9]
- Updated dependencies [92cbda8]
- Updated dependencies [e030e1d]
- Updated dependencies [308aae2]
- Updated dependencies [c7bf7cb]
- Updated dependencies [a7718b8]
- Updated dependencies [d488ffd]
- Updated dependencies [74e227b]
- Updated dependencies [206292f]
- Updated dependencies [4025978]
- Updated dependencies [a5a589c]
- Updated dependencies [5e3a968]
- Updated dependencies [c46bf7f]
- Updated dependencies [9d85535]
- Updated dependencies [a205b2a]
- Updated dependencies [7c307be]
- Updated dependencies [9a62f65]
- Updated dependencies [c688743]
- Updated dependencies [5455c30]
- Updated dependencies [3690563]
- Updated dependencies [3690563]
- Updated dependencies [c7a0b66]
- Updated dependencies [92cbda8]
- Updated dependencies [4bffe0d]
- Updated dependencies [f9d9d72]
  - @betteroffice/docx@0.5.0
  - @betteroffice/docx-i18n@0.5.0

## 0.4.3

### Patch Changes

- 26e7db6: Plugin overlays get their positions when a document opened in a background tab is shown, without a scroll.
- 8a86196: Double-clicking a header or footer on any page of an editable document opens that header or footer for editing.
- 654df3c: With a header or footer open for editing, clicking another header or footer switches to it directly, without scrolling the page.
- f305310: With `experimentalWorkerOpen`, page counts stay whole while proposals are accepted, rejected or undone.
- Updated dependencies [d8fe3c0]
  - @betteroffice/docx@0.4.3
  - @betteroffice/docx-i18n@0.4.3

## 0.4.2

### Patch Changes

- 953cf7d: Double- and triple-click keep their selection when the pointer moves slightly.
- 3f09227: Plugin page overlays stay mounted while pages build in the background.
- 08c4763: Paragraphs lay out closer to Word: words across formatting runs, list numbers wider than their indent, `w:start`/`w:end` indents and bordered hanging indents. Picture outlines now paint.
- 195380d: While a long document lays out, pages that are not final yet show as placeholders instead of partial content.
- 260ba19: Read-only mode no longer opens header, footer or note editing.
- 4f10593: Repeated saves after adding a reply comment produce the same markup.
- ba93cf9: With `experimentalWorkerOpen`, read-only editors serve proposals, overlays, navigation and `search()` from the worker. New ref methods `getParagraphIdentities` and `resolveParagraphAnchors`; synchronous members that need the document throw `DocxReplicaNotReadyError` until it loads.
- 380dfac: Saving keeps what you didn't edit as it was, including inherited formatting, link targets and rich comments.
- 3b421e7: With `experimentalWorkerOpen`, layout stays in the worker after a synchronous ref call during load (a one-time warning names it), and a worker that fails after load is replaced; a repeated failure reaches `onError`.
- 5ff39d2: With `experimentalWorkerOpen`, "Page X of N" shows the saved page count until layout finishes.
- 864355f: With `experimentalWorkerOpen`, only pages near the viewport are prepared, so memory stays bounded on long documents; `whenLayoutComplete` also waits for the visible pages.
- 02c5459: With `experimentalWorkerOpen`, typing while an editable document loads is applied once it is ready.
- a0ea217: With `experimentalWorkerOpen`, the `previewFirstPage` preview runs in the worker and shows only final pages; `onFirstPagePainted` waits for one.
- bbfdeb2: With `experimentalWorkerOpen`, host proposals appear and decisions apply faster.
- Updated dependencies [08c4763]
- Updated dependencies [9c21cb8]
- Updated dependencies [4e6a9e4]
- Updated dependencies [195380d]
- Updated dependencies [4f10593]
- Updated dependencies [ba93cf9]
- Updated dependencies [380dfac]
- Updated dependencies [dcbc90b]
- Updated dependencies [4b5f430]
- Updated dependencies [ac0a55f]
- Updated dependencies [4797db4]
- Updated dependencies [1037096]
- Updated dependencies [5ff39d2]
- Updated dependencies [ed29b59]
- Updated dependencies [a0ea217]
- Updated dependencies [bbfdeb2]
  - @betteroffice/docx@0.4.2
  - @betteroffice/docx-i18n@0.4.2

## 0.4.1

### Patch Changes

- dab1fb3: Proposed changes, host edit batches and collaborators' updates are laid out in the background worker, so long documents stay responsive while they apply.
- ece75fd: Jumping to a proposal or paragraph no longer freezes long documents while the target is resolved. New `YrsSession.paragraphIdCount` counts the paragraphs of a story that carry an id.
- 2e160a2: Screen readers can read the text of every page again, including pages outside the visible window. Adds `reduceMirrorToText` and `buildMirrorPageText`.
- 90033fe: Saving no longer adds zero wrap distances or a zero effect extent to a picture that had none, so inline pictures keep their position in LibreOffice after a save.
- fbeac94: The first accept or reject of a proposal is laid out in the background worker like later ones, so it no longer freezes long documents.
- 85a0488: With `allowHostProposals`, clicking a host proposal no longer opens the built-in sidebar, and host proposals are left out of it unless `showHostProposalsInSidebar` is set.
- ddf51ae: With `experimentalWorkerOpen`, a read-only editor now loads its main-thread copy of the document only when something needs it, so a large document no longer freezes the page after it appears.
- 397bb00: Background page building is faster and keeps the editor responsive on documents with thousands of pages.
- e436875: Plugin overlays no longer vanish while an edit or proposal change lays out: they stay on the layout the pages still show until the new one arrives.
- 59ee81b: A picture inserted with the editor's Insert Image picker is now saved with its image, instead of a broken reference.
- 7460f7f: Accepting, rejecting or undoing a proposal no longer measures the whole document again when the decision shows or hides the only text in a font.
- 78a6325: Accepting, rejecting or undoing a proposal lays the document out in the resident worker only, instead of on the main thread first.
- a4c31e1: Saving from the editor keeps every part of the document you did not edit exactly as it was, so content the editor does not model survives the save.
- 9b7cbd5: Swapping the document on a mounted editor no longer opens the sidebar for re-proposed host proposals. Documents with their own tracked changes still open the sidebar automatically.
- db1a4b1: The sidebar no longer misses a new tracked change or comment that lands right after a document swap or relayout.
- 334b31f: Copying a table with extreme merged-cell spans no longer freezes the editor.
- 8231427: With `experimentalWorkerOpen` and `previewFirstPage`, the worker opens the full document while the preview paints, so large documents finish loading sooner.
- ff04916: The sidebar no longer re-reads a long document's unchanged paragraphs after each proposal or edit. `createYrsSidebarProjection` takes an optional `YrsStorySegmentSource` to read story segments through.
- ae7ffb2: Internal groundwork for keeping host proposals in the background worker while a read-only document opened there has no main-thread copy; nothing changes for editors yet.
- Updated dependencies [66d0d66]
- Updated dependencies [ff24d4d]
- Updated dependencies [9d8c52e]
- Updated dependencies [2624099]
- Updated dependencies [37a8ff8]
- Updated dependencies [36ab3fe]
- Updated dependencies [55d0103]
- Updated dependencies [4f2fcca]
- Updated dependencies [d83c2fd]
- Updated dependencies [81f0e0a]
- Updated dependencies [74322c9]
- Updated dependencies [dd21fb2]
- Updated dependencies [c58aebc]
- Updated dependencies [ece75fd]
- Updated dependencies [c3ebdd0]
- Updated dependencies [fd3f7d4]
- Updated dependencies [2e160a2]
- Updated dependencies [90033fe]
- Updated dependencies [e8fb199]
- Updated dependencies [a4c31e1]
- Updated dependencies [980b07b]
- Updated dependencies [a135ac1]
- Updated dependencies [540af05]
- Updated dependencies [eeffc30]
- Updated dependencies [7ab1ed4]
- Updated dependencies [28eaa43]
- Updated dependencies [ff04916]
- Updated dependencies [2988780]
- Updated dependencies [c407a61]
- Updated dependencies [570f8bf]
- Updated dependencies [ae7ffb2]
- Updated dependencies [7eeada9]
  - @betteroffice/docx@0.4.1
  - @betteroffice/docx-i18n@0.4.1

## 0.4.0

### Minor Changes

- 9ef6699: Add host proposals: `YrsSession.proposeChanges()` records a tracked-change batch outside undo history, and `setProposalStates()` previews accept/reject/restore via the new `revisionPreview` entry without changing the document. `getProposals()` and `YrsSession.onProposalChange()` read them; `DocxEditorRef`'s matching methods reach read-only viewers via the new `allowHostProposals` prop, off by default.
- b788552: Adds `search`, `searchNext`, `searchPrevious`, `searchGoTo`, `clearSearch`, `getSearchState` and `onSearchChange` to the editor ref, so a host's own find box can highlight and step through matches, also in a read-only editor. Find highlights now draw only for the pages in view.
- 73324c2: Add `getAnchorGeometry()`, page-aware plugin geometry for proposals, revisions, paragraphs, searches and text ranges. Proposal preview changes are now published and invalidate geometry, keeping overlays positioned as the document or preview changes.
- 0e3743c: Add the experimental `previewFirstPage` option to `DocxEditor`, off by default: it paints a read-only preview of a document's first pages while the whole document opens.
- 76026a5: Adds `withdrawProposals`, which settles finished host proposals as their decisions show, and `search: ''` proposals that fill an empty paragraph. Typing into an empty paragraph in the editor now takes the paragraph mark's formatting, as Word does.
- 6f0896c: Adds the opt-in `onFirstPagePainted` callback to `DocxEditor`, called once per document when its first pages are painted on screen.
- ae13248: Adds opt-in `experimentalWorkerOpen` for faster DOCX opening. Off by default.

### Patch Changes

- 66f7145: Pages stay painted, and scroll-to calls land on target, when a host scales the editor with CSS `zoom` on an ancestor. New `effectiveZoom(element)` export from `@betteroffice/docx/layout/render`.
- 6c1699f: `getAnchorGeometry` reads the document once per version and reuses those reads for later targets, so anchoring many proposals no longer rereads the whole document for each one.
- ef0bd77: Stop eagerly re-parsing the document after opening. The model for `onChange`/`onContentChange` now builds once the first pages appear, only if such a listener exists; save, export and `getDocument()` still build it on first use.
- 33e0e1d: `getCurrentPage()` now returns the page on screen at the moment it is called, and a read-only editor no longer scrolls back to its caret while pages build, so `scrollToPage` lands on its page.
- 62789d0: A document no longer fails to open with "resident pagination input is not built" when a layout reaches the display just as the editor switches to a new session, such as the handoff from a first-page preview.
- f47d11d: Editor teardown is more precise: a StrictMode remount keeps its worker, pages whose canvases no worker took repaint, a document that fails to open frees its session at once, and decoded images are released with their document.
- e4fd867: Highlights, remote cursors, table and image handles, link popups and comment cards now line up with the pages under a host's ancestor CSS `zoom`, and comment cards also at editor zoom other than 100%. `detectDisplayListTableInsertHover` takes an optional `buttonZoom`.
- a5b9424: Adds `preloadDocxEngine` and the `experimentalPrewarm` editor prop to prepare the editing engine ahead of opening a document. Both are opt-in.
- 3f1feb8: A superseded display-list query facade now answers from the live layout only within its own document line, never after the editor releases that document, and never across documents when no `line` is given. New `endDisplayListQueriesLine(line)` export from `@betteroffice/docx/layout/render`.
- a72d500: By default, editors sharing a page keep fonts apart: `onFontsLoaded` and `onError` ignore other editors' font loads, and same-named embedded fonts no longer override each other and are released on unmount. Direct callers opt in via `createFontLoadScope`, `registerDocumentFaces` and `loadEmbeddedFontFamilies`.
- add4cdb: Adds opt-in `set_windowed_incremental_builds` to limit incremental rebuilds to the display window and caret pages. The editor enables this for edits and proposal decisions, rebuilds other affected pages in the background, and waits for exact visible proposal geometry.
- 45e89f1: An editor that unmounts while its first layout is still running no longer throws "null pointer passed to rust" when that layout finishes.
- b626f7f: Adds `whenLayoutComplete()` to the editor ref, resolving with the page count once the whole document is laid out. Await it, not `onFirstPagePainted`, before reading page counts or content: until then `getTotalPages()` returns 0 and `getPageContent(n)` returns `null`, even for painted pages.
- 9c12794: The loading indicator stays centered over the editor until the first page paints, instead of jumping up when the toolbar and ruler mount; a custom `loadingIndicator` now shows too.
- 8a481c6: Embedded images stay compressed in the opened file until a page shows them. `createCanvasImageResolver` accepts a `media` source, and the new `mediaTokens` option (`DocxEditor`, `YrsOpeningOptions`), off by default, keeps images out of the shared document state.
- adb33ac: Selection and story queries on large documents no longer trigger whole-document rework; the first read of every story after an edit was quadratic in story count.
- 00f5a64: With opt-in windowed builds, full rebuilds build only visible pages and the caret's page. `set_display_retain_built_pages` keeps every built page, and the editor sets it while a page widget has focus.
- b7f564a: Page canvas lookups (pointer routing, caret, selection, highlight overlays, table handles, viewport anchoring) now read a registry instead of scanning the whole pages subtree.
- b6c407c: Large documents now keep each page's accessible text in the DOM only near the viewport, on by default. Tab, links, content controls and `RenderedDomContext.findElementsForRange()` still reach every page.
- 057dbf0: Plugin overlays, anchor geometry, sidebar cards and `RenderedDomContext` rectangles now line up with the pages when a host scales the editor with CSS `zoom` on an ancestor.
- 52040dd: A plugin's `scrollToParagraph` now waits for the layout to reach the target paragraph on large documents instead of failing after a second.
- 1e1c786: With both `previewFirstPage` and `experimentalWorkerOpen` on, the full document now opens in the worker after the preview paints, instead of on the main thread.
- 89c5d8e: Rebuild the editor's position projection incrementally: an edit now re-reads only changed paragraphs, via new `storiesChangedSince`, `storySegmentUnitDigests` and `storySegmentUnits` session queries.
- ea45cfd: `@betteroffice/docx-react` now re-exports the host-proposal types (`DocxProposalRequest`, `DocxProposalResult`, `DocxProposalStateRequest`, `DocxProposalSnapshot`, `DocxProposalFailure`, and related types), so hosts no longer need to import `@betteroffice/docx/yrs` directly.
- c5da06a: A read-only or viewing editor now selects text by dragging, double- or triple-clicking and Ctrl/Cmd+A, and copies it. Ctrl/Cmd+C copies the selection as plain text in every mode, with tabs, line breaks and tables kept.
- 9f65726: Loading another document into a mounted `DocxEditor` no longer sometimes replaces the editor with its error view and leaves the new document unlaid out.
- 6795634: Typing and deleting in table cells now goes through the resident engine worker in one request, like body paragraphs, instead of laying out the document first.
- f41899b: The resident worker now finishes a document's first layout in short steps, so requests that arrive meanwhile run between them, with identical results. `YrsSession.beginRegionLayout` and `resumeRegionLayout` expose the stepped region layout.
- 3f471de: Replacing or closing a document no longer throws "null pointer passed to rust" when the previous document's pages rebuild, or its fonts finish loading, after the switch.
- 0e8ca7e: Add `YrsRenderEnv.revisionPreview`, an opt-in map that lays out accepted or rejected tracked changes without changing the document. Plugin geometry follows a previewed decision once it is painted, and a paged export of a previewed layout is refused.
- c15d0ec: Reads a document's revisions and sidebar projection once per document version, so scrolling or building pages of a document with tracked changes no longer relists them.
- 0912663: Navigating to a distant page or position now jumps there directly, while nearby navigation still scrolls smoothly.
- cd2a6d7: The editor no longer loads, or reports errors for, East Asian or complex-script fonts a document names without having text in that script. `YrsDocxHost` gains `unusedScriptFonts`, which lists them.
- 4b39070: Suggested replacements now show the struck-out text before the new text, as Word does. `replaceRange` receipts carry the new text's `range`.
- cf221d8: Table resize handles are now built only for pages around the viewport, instead of every table on every page, via the new `deriveDisplayListTableFragmentsOnPages` query.
- dd9f00d: A new `tablePayload` session query reads just the current table's structure instead of the whole story, cutting per-keystroke cost in the toolbar and dialogs.
- 4538842: The viewport's scroll anchor now comes from the lines of on-screen pages instead of the whole document, via a new `visualLinesOnPage` query.
- 5c6e00c: Add `getMemoryStats()` and opt-in `onMemoryPressure` and `memoryBudget` for the editor's wasm memory. A worker that runs out of memory, or past the opt-in `memoryBudget.workerLimitBytes`, is replaced once, then reported as `ResidentWorkerOutOfMemoryError` without a main-thread fallback; other failures fall back as before.
- 4919560: The layout worker now starts while the document's fonts are still loading, so the first worker layout no longer waits for it to boot afterwards.
- 6809b31: Keep editing on the resident engine worker when a large document takes over five seconds to reply, instead of falling back to the main thread; only a worker silent for a minute is replaced. Queued keystrokes and worker-failure recovery now apply in order.
- Updated dependencies [f88ca8b]
- Updated dependencies [66f7145]
- Updated dependencies [726c5b4]
- Updated dependencies [81a2b31]
- Updated dependencies [c64ae45]
- Updated dependencies [5f5d4f0]
- Updated dependencies [b58c0b5]
- Updated dependencies [110414c]
- Updated dependencies [3d64f98]
- Updated dependencies [e4fd867]
- Updated dependencies [e49077d]
- Updated dependencies [a5b9424]
- Updated dependencies [3f1feb8]
- Updated dependencies [a72d500]
- Updated dependencies [384a90c]
- Updated dependencies [add4cdb]
- Updated dependencies [2763a8e]
- Updated dependencies [9ef6699]
- Updated dependencies [a6ac04e]
- Updated dependencies [ab5b7a8]
- Updated dependencies [86fcf80]
- Updated dependencies [0aa1c45]
- Updated dependencies [751515b]
- Updated dependencies [8a481c6]
- Updated dependencies [42ce38a]
- Updated dependencies [adb33ac]
- Updated dependencies [bf4471b]
- Updated dependencies [00f5a64]
- Updated dependencies [b204133]
- Updated dependencies [b7f564a]
- Updated dependencies [b6c407c]
- Updated dependencies [6ac2d8c]
- Updated dependencies [7ca1b0f]
- Updated dependencies [7205060]
- Updated dependencies [057dbf0]
- Updated dependencies [c4dbef0]
- Updated dependencies [89c5d8e]
- Updated dependencies [751515b]
- Updated dependencies [76026a5]
- Updated dependencies [7852788]
- Updated dependencies [77c07ec]
- Updated dependencies [6795634]
- Updated dependencies [f41899b]
- Updated dependencies [92cd82c]
- Updated dependencies [0e8ca7e]
- Updated dependencies [c15d0ec]
- Updated dependencies [4ad3ade]
- Updated dependencies [6a71241]
- Updated dependencies [d9472e7]
- Updated dependencies [85eac34]
- Updated dependencies [cd2a6d7]
- Updated dependencies [9b6cab0]
- Updated dependencies [0b8b954]
- Updated dependencies [4b39070]
- Updated dependencies [cf221d8]
- Updated dependencies [dd9f00d]
- Updated dependencies [dfa6b47]
- Updated dependencies [4538842]
- Updated dependencies [751515b]
- Updated dependencies [5c6e00c]
- Updated dependencies [2311375]
- Updated dependencies [91d414c]
- Updated dependencies [ae13248]
- Updated dependencies [92900b6]
- Updated dependencies [6809b31]
  - @betteroffice/docx@0.4.0
  - @betteroffice/docx-i18n@0.4.0

## 0.3.0

### Minor Changes

- 6c30f4a: TypeScript changes to check when upgrading from 0.2: parsed chart `ChartSeries.values`, `xValues` and `bubbleSizes` are `(number | null)[]`, with `null` for a point a sparse cache leaves empty; `YrsTableReceipt.changedStoryIds` is a required field, so receipt literals and mocks need it; `YrsResidentWorkerSnapshot.fonts` holds `YrsResidentFontRegistration` entries instead of raw bytes. In suggesting mode the editor now refuses edits it cannot record as tracked changes (inserting tables, page and section breaks, image layout and properties, page setup, watermarks, and table actions other than inserting and deleting rows), where 0.2 inserted tables as tracked rows and applied the rest untracked. Cmd/Ctrl+S now runs the editor's Save, including in read-only mode, and downloads the file unless `downloadOnSave` is `false`; hosts that handle the shortcut themselves take it over with `onSaveRequest` or by calling `preventDefault()` in a capture-phase listener.
- 9eb8d47: List DOCX content controls and fill text controls in version-checked edit batches. `YrsSession.listContentControls()` and `findContentControls(query)` return a session's controls in document order (body, headers, footers, footnotes, endnotes, comments; each control before the controls inside it) with the version they were read at: the structured export's control metadata (`controlId`, `ooxmlId`, `controlType`, `tag`, `alias`, `lock`, `showingPlaceholder`, `dataBound`) plus `placement`, `anchor`, `parentControlId`, the control's current text as `value` (or `unavailable` with a reason), `multiLine` and an `effectiveLock` that folds in the locks of the controls containing it. Tags, aliases and `ooxmlId`s match exactly, every match is returned, and `maxControls` and `maxBytes` refuse with `limit-exceeded` instead of returning part of the list; `complete: false` comes with diagnostics naming what could not be covered. `listDocxContentControls(bytes)` and `findDocxContentControls` read bytes without a session, `DocxEditorRef.listContentControls()` and `findContentControls()` flush pending input first, and the Rust `EditingDoc`, the `betteroffice-docx` `Document` (its current model) and the Python `Document` list the same controls.

  A `setContentControlText` batch step fills a plain- or rich-text control, addressed by `controlId` (the locator for the version it was read at), by a tag (the template author's name) or by `ooxmlId` (the authored `w:id`, which survives save and reopen), with plain text; a tag or `ooxmlId` must be carried by exactly one control of the document. The step replaces the inline control's content or the block control's paragraphs, clears the placeholder state in the typed flag, the captured `w:sdtPr` and the parsed properties, and keeps tags, aliases, ids, bindings and every other property as captured. LF is a line break, a plain-text control accepts it only with `w:multiLine` and keeps its lines in one paragraph, and a rich-text block control takes a paragraph per line; the text takes the first text run's formatting, or the control's own run properties while it shows its placeholder. Steps commit together as one undo step or not at all; refusals carry the batch code and a `reason` (`missing-tag`, `ambiguous-tag`, `missing-ooxml-id`, `ambiguous-ooxml-id`, `content-locked`, `bound-control`, `unsupported-children`, `nested-controls`, `multiline-not-allowed` and others). A header or footer part two relationships share is listed once and a fill writes both copies. Filling needs a session opened from DOCX bytes.

  Text controls now hold their text only as content. `setContentControlValue` with a string fills a text control through the same step, and every fill drops an authored value the control carried, outside undo history; embed and raw writes never give a text control an authored value, and retyping a valued control drops it. Collaboration updates still integrate whatever they carry: saving ignores a text control's value as before, and discovery reads the control's content and flags the value with `legacy-control-value`. An inline control is typed by its parsed properties before its flat attributes, as saving reads it. Checkbox, dropdown and date controls keep their typed setters. Parsing reads `w:text/@w:multiLine` instead of `w:val`, writes `w:multiLine` when it synthesizes plain-text properties, and keeps an inline control's `w:sdtEndPr`, which saving used to drop.

- 628cc9c: Add version-checked, all-or-nothing DOCX edit batches. `YrsSession.version()`, `readParagraphs()` and `findText()` return text with the session version it was read at, one U+FFFC per inline atom; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit text insertion, replacement and deletion plus paragraph insertion, deletion and style changes as one transaction and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `ambiguous-target`, `content-mismatch`, `overlapping-steps`, `locked-target`, `tracked-revision-conflict`, `unsupported`, `invalid-step`, `limit-exceeded`) with the document untouched. `history: "none"` keeps a batch out of undo history, and text steps can be recorded as tracked changes. `DocxEditorRef` gains the same four operations, flushing pending input first and refusing with `read-only` while the editor is read-only. Undo and redo now refresh every story they change before the next save. `proposeChange`, `addComment` and `applyFormatting` now resolve their targets in Rust, so text after a hard break, image, content control or note reference is addressed correctly. The Rust `EditingDoc` exposes the same API; its operation, target, failure-code and atom enums are `#[non_exhaustive]`.
- c28b2d4: Expose the DOCX editor's commands as `DocxEditorRef.commands`: serializable state with a stated reason for every disabled command, descriptors with shortcuts, and `execute` that runs after accepted input and checks availability again. Hosts compose built-in controls with their own actions through the `toolbar` prop, `DocxCommandProvider`, `useDocxCommand`/`useDocxCommandState`, `EditorToolbar` (now including `EditorToolbar.Review`), `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect`, `ToolbarButton`, `ToolbarGroup`, `ToolbarSeparator` and `ToolbarOverflow`, inside or outside the editor. Dialogs and pickers a command opens apply to the document and selection they opened with (failing with `document-replaced` or `target-changed` otherwise), replacements and print wait for accepted input, and engine refusals fail the command. Narrow toolbars move groups into a keyboard-accessible More menu that keeps every choice of the built-in controls, and the keyboard help lists the command bindings. The selection context reports superscript, subscript and highlight, and `toggleMark` accepts superscript and subscript. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases.
- 7b6173f: Attach page fragments to DOCX structured exports. `exportDocxStructuredWithPages(bytes, options, { fonts, fontChains?, defaultChain, measurementDefaults?, renderEnvironment?, compatibility? })` takes plain JSON options with base64 font data, lays the bytes out in a private session with exactly those fonts in a measurement font store of its own, and returns the structured content with a deterministic snapshot page map; `YrsSession.exportStructuredWithPages(options)` reads the region layout a session retains and `DocxEditorRef.exportStructuredWithPages(options)` flushes input and exports the editor's layout of that version, computed from its current fonts, measurement defaults, render environment and pagination options. Page references describe that authoritative layout at the returned version. The map lists every physical page (blank parity pages included) with its section and displayed PAGE label, an occurrence for the body, each header or footer part and each note on every page that shows it, and fragments naming the exported block or inline, its paragraph-local text range or whole atom (marked `partial` when only part is on the page), table row windows with continuation and repeated-header flags, and optional geometry in unzoomed CSS pixels from the page's top-left corner. Ordinary exports never lay anything out. Paged exports refuse `stale-document`, `stale-layout` (section, settings or note metadata, fonts, options or `expectLayoutVersion`), `layout-unavailable` (including a font requirement with no registered font), `layout-not-converged`, `unsupported` and, while any laid-out story holds pending revisions, `unsupported-revision-layout` for the accepted and original views; `maxFragments` and `maxLayoutBytes` bound the map and mark it `truncated`. `renderDocxMarkdownWithPages` adds optional `<!-- docx-pages: -->` markers after each block marker and refuses a map from other content. The map carries its own `schemaVersion: 1`; additive fields keep it and a change existing readers would misread bumps it. In Rust, `EngineSession::export_structured_with_pages`, `export_structured_with_pages_for` and `export_snapshot_with_private_fonts` expose the same map.

  Page numbers of a section without `w:pgNumType w:start` now continue from the previous section instead of restarting at one, and PAGE fields show the continued number.

- 4884924: Add `onSaveRequest` for host-controlled File > Save and Cmd/Ctrl+S, plus awaited `flushPendingInput()` on the editor refs. Built-in saves flush pending input before serialization, and concurrent UI save requests share one workflow.
- 4cf2e55: Host editor plugins in `DocxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `defineDocxPlugin` can contribute a docked panel (left, right or bottom), an overlay positioned with `geometry.toOverlayRect`, which returns null once its layout is no longer rendered, sidebar cards anchored to versioned paragraphs, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`DocxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `useDocxCommand` and `useDocxCommandState` accept those ids. Each activation receives `load`, `document-change`, `selection-change`, `mode-change`, `layout-change` and `grants-change` events, a restricted read, command, edit and navigation client, version-guarded state and `onCleanup` disposers that run on removal, document replacement, revision change, unmount or failure. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with the editor mode and document policy immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context, and a failing plugin is stopped and reported without affecting the editor or other plugins. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons. The snapshot-based `EditorPluginCore`, `PluginPanelProps`, `PanelConfig` and `SidebarItemContext` types in `@betteroffice/docx/plugin-api` are deprecated in favour of this API; `pluginOverlays`, `pluginSidebarItems` and `pluginRenderedDomContext` remain as deprecated unmanaged inputs.
- b153acd: Expose `RenderedDomContext.getPositionAtPoint()` for querying a client point without changing selection or focus, including page and story-region identity. The member is optional, so custom `RenderedDomContext` implementations written for earlier versions keep compiling; plugin and editor point queries answer `null` through a context that omits it.

  Add `DocxEditorRef.getPositionAtPoint()` and `DocxPluginGeometry.getPositionAtPoint()`, which return the hit with the document `version` its layout shows and a collapsed accepted-view `target` for edit batch steps, and `null` while input is pending or the painted layout is behind the document.

  Accept the hit result in `PagedEditorRef.displayPositionToYrsLoc()` to map body, header, footer, and note positions into their editing locations.

### Patch Changes

- 54e45fb: Save a comment moved with `setCommentRanges()` or a raw `setComment`, also into another story or by two collaborators at once, with one range and one reference at its new place, through undo, redo and collaborating replicas, instead of keeping the old reference beside a new one. A save writes one reference in each paragraph it rewrites that ends a comment's range, whatever order collaborators' changes arrived in, and drops that comment's references from the other paragraphs it rewrites while one remains; content kept as source bytes stays as it was.
- 3830d79: `saveYrsDocx` and the editor's Save write comment ranges that start or end inside a hyperlink, including one that holds a field or an equation, or inside a tracked change, or that follow a field, content control, equation, table or page break in their paragraph, as a paired start and end with a reference over the same text, and reopen them over that text. The editor's Save now also writes the ranges of comments added in the editor, in table cells and content controls too.
- ba7ca00: Keep DOCX paragraph identities across saves. Session keys and Word paragraph IDs (`w14:paraId`) are now separate: a session key is never saved, source IDs are kept as authored, and paragraphs authored in a session, edit batches included, get fresh, valid IDs that avoid every ID the package already uses. `saveYrsDocx()` returns the saved bytes plus a part-qualified persisted anchor for each saved paragraph, which `YrsSession.resolveParagraphAnchor()` resolves after reopening; session anchors resolve on every replica of one collaborative session, and each seeding open (`openDocx()`, `seedFromDocx()`, `documentToYrs()`) starts a new session so a stale anchor never resolves after reopening; a fixed `generation` option keeps shared seeds deterministic. Paragraphs whose ID the live session reassigned while a save ran are reported as `conflicts`. The React editor's Save writes and records the same IDs. `persistParagraphIds()` gives source paragraphs without an ID one on request across every story part, comments and note separators included, and refuses rather than guess at an ambiguous comment reference; a save whose stories are otherwise unchanged patches the IDs into the source bytes. `paragraphIdentities()` lists every paragraph's session, persisted and source anchors. Duplicate identities from concurrent edits or copies are repaired identically on every replica, source and saved IDs keeping theirs, and duplicate or malformed source IDs are no longer rewritten on parse; they save as authored until persisted. The Rust anchor-resolution, diagnostic and refusal enums are `#[non_exhaustive]`.
- ba2f5a7: Save no longer fails with "The document changed while saving" when the editor lays out again during the save; it still aborts when another document is loaded meanwhile. A failed input operation now fails only the flush, save or command that was waiting for it, so Save, print and toolbar commands keep working for the rest of the session.
- 25eca5d: Export DOCX as read-only structured content and Markdown. `exportDocxStructured(bytes, options)` returns schema version 1 JSON: ordered stories of paragraphs, headings with their outline-level source, list items with the rendered marker, tables on the source grid with spans, skipped grid columns and vertical-merge continuations, content controls, section breaks, and inlines for text, tabs, line, page and column breaks at their source positions, note and comment references, fields with their cached result read from the field's own runs, images (alt text and the owning part's relationship) and inline controls. Every block and inline carries an anchor (paragraph id, a batch-offset range in the view it names, table index, control id, a `sourcePart` location with the part's SHA-256 for retained XML, or `unlocated` with the reason content has no location of its own), and ids are deterministic. `revisionView` (`accepted`, `original` or `markup`) is required, and the markup view attributes insertions, deletions and moves; unreconstructed history becomes an anchored placeholder. Only the body is exported unless `stories` selects headers, footers, footnotes, endnotes or comments, and everything omitted or not represented is listed in `diagnostics`. `maxBlocks` and `maxBytes` stop the export at a whole block and set `truncated`. `exportDocxMarkdown` and `renderDocxMarkdown(content)` render Markdown, with entity-escaped HTML tables for complex tables and a `<!-- docx-export:N -->` marker per block mapped to its anchor. `YrsSession.exportStructured()` and `exportMarkdown()` read a live session and return the version the anchors belong to, changing nothing, and `YrsSession.headings(story)` lists a story's headings classified the same way. The Rust `EditingDoc`, the `betteroffice-docx` `Document` and the Python `Document` expose the same export; refusals are `invalid-options`, `limit-exceeded` or `unsupported` with `target: null`. JavaScript, React and the native editing session can attach page fragments from a configured layout.

  List numbering in sessions opened from DOCX now counts per list the way Word does: levels begin at their `w:start`, a numbering instance with a start override begins a list of its own, and deeper levels restart as `w:lvlRestart` says. Tracked insertions and deletions of images, shapes and charts stay on them in the editing session. The DOCX editor's outline reads headings from the engine, so document-default outline levels count and explicit body levels do not. `collectHeadings` is deprecated in favour of `YrsSession.headings()`.

- Updated dependencies [6c30f4a]
- Updated dependencies [9639a6b]
- Updated dependencies [8eddb2e]
- Updated dependencies [ca68499]
- Updated dependencies [6c30f4a]
- Updated dependencies [6c30f4a]
- Updated dependencies [6db9411]
- Updated dependencies [69b7cca]
- Updated dependencies [54e45fb]
- Updated dependencies [3830d79]
- Updated dependencies [432edfa]
- Updated dependencies [e62af65]
- Updated dependencies [9eb8d47]
- Updated dependencies [c087612]
- Updated dependencies [59d71c4]
- Updated dependencies [628cc9c]
- Updated dependencies [c28b2d4]
- Updated dependencies [7b6173f]
- Updated dependencies [0e9ca88]
- Updated dependencies [9b2fe7b]
- Updated dependencies [ebacc4e]
- Updated dependencies [9b2fe7b]
- Updated dependencies [72aed1b]
- Updated dependencies [b1d9284]
- Updated dependencies [6c30f4a]
- Updated dependencies [80432f3]
- Updated dependencies [e27dca8]
- Updated dependencies [ba7ca00]
- Updated dependencies [4cf2e55]
- Updated dependencies [b153acd]
- Updated dependencies [3c45811]
- Updated dependencies [023fad0]
- Updated dependencies [25eca5d]
- Updated dependencies [e4cb228]
- Updated dependencies [8273450]
- Updated dependencies [d655296]
- Updated dependencies [b46ad04]
- Updated dependencies [6c30f4a]
- Updated dependencies [4eb1d90]
- Updated dependencies [9b2fe7b]
- Updated dependencies [e151d79]
- Updated dependencies [2168e58]
- Updated dependencies [e5ad702]
- Updated dependencies [2958935]
- Updated dependencies [41f508b]
- Updated dependencies [1247270]
  - @betteroffice/docx@0.3.0
  - @betteroffice/docx-i18n@0.3.0

## 0.2.1

### Patch Changes

- 16d33a7: Fix locale declarations for TypeScript consumers with `skipLibCheck: false` and update React editors to depend on the corrected i18n packages.
- Updated dependencies [16d33a7]
  - @betteroffice/docx-i18n@0.2.1
  - @betteroffice/docx@0.2.1

## 0.2.0

### Minor Changes

- 295f42f: Keep one local undo history across document stories, group rapid keystrokes in WebAssembly, and preserve native undo in other inputs. Replace story-scoped history helpers with session-wide tracking and changed-story reporting.

  Migrate each removed API as follows: `historyStory()` returns the changed stories via `historyStories()` (sorted, empty before the first local edit instead of `null`); `undoDepth()` and `redoDepth()` are gone, query `canUndo()` and `canRedo()` instead; `markUndoGroup(startDepth)` is gone, rapid keystrokes now coalesce in WebAssembly with no host bookkeeping; `applyLocalUpdate(update, story)` drops its story argument and becomes `applyLocalUpdate(update)`; `beginUndoCapture(story, includeTableStories?)` drops its arguments and becomes `beginUndoCapture()`; `computeLayout()` no longer returns `blocks` and `measures`, read them lazily from `getLayoutKernelInputs(computation.layout)` as `measured` and `options`.

### Patch Changes

- 5069ad2: Keep accepted spreadsheet proposals undoable in collaborative sessions, preserve pending proposals through remote edits, and require a refreshed review when calculated previews change. Reject document suggestions that overlap partially tracked text. Existing public signatures and wire fields remain unchanged.
- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- 0b0a90a: Reuse successfully painted pages while scrolling and release temporary canvas buffers after replay.
- 43fad65: Reduce large-document interaction cost with per-line selection bands, lazy Unicode caret stops, compact retained-page shift replay, revision-bound lazy measured inputs, and stable page rendering identities.
- 1efec27: Improve DOCX fidelity with Word's 10 pt fallback for undeclared font sizes, short-paragraph widow control, and corrected table padding, minimum row heights, repeated headers, and rotated image sizing. Align automatic and wrapped tabs to the page grid, keep wrapped text metrics on their own lines, and hide list markers on page-break-only paragraphs. Preserve authored formatting and document state.
- 1d830df: Add a CDN-only font provider, settle Japanese font preflight without retry loops, and preserve floating header shapes without inflating body margins. Load and save alternate main-document filenames through their package relationships, and forward layout failures through the editor error callback.
- b1f5c91: Render embedded TIFF pictures in browser documents by converting them to PNG inside the DOCX parse WASM boundary. Uncompressed, LZW, PackBits and deflate sources are supported, including grayscale, RGB, palette and CMYK images; other compressions are skipped.
- 846b5d6: Fall back to the main-thread engine when the resident worker crashes, times out, or answers corruptly mid-input so typing survives worker failures. Replay the pending keystroke on the main-thread engine and keep genuine engine-level input rejections surfacing as errors.
- 0019657: Recover from resident worker crashes, WebAssembly traps, and unanswered requests so the editor can fall back to the main-thread engine. Reset retained worker frames and queries when switching engines so fresh main-thread frames render immediately.
- Updated dependencies [93971b5]
- Updated dependencies [b351bbe]
- Updated dependencies [2061849]
- Updated dependencies [4511b9a]
- Updated dependencies [4bf205b]
- Updated dependencies [0664bd3]
- Updated dependencies [5c04bc4]
- Updated dependencies [2c56acd]
- Updated dependencies [d4f4b85]
- Updated dependencies [a958376]
- Updated dependencies [cb2c6fe]
- Updated dependencies [356f67a]
- Updated dependencies [d4f4b85]
- Updated dependencies [2c658b6]
- Updated dependencies [297f43d]
- Updated dependencies [43fad65]
- Updated dependencies [6393137]
- Updated dependencies [4cc8dc0]
- Updated dependencies [1efec27]
- Updated dependencies [9281f7e]
- Updated dependencies [6779738]
- Updated dependencies [c1f9684]
- Updated dependencies [4d27f1e]
- Updated dependencies [b2ca63b]
- Updated dependencies [bd69e9e]
- Updated dependencies [20e913c]
- Updated dependencies [1d830df]
- Updated dependencies [6ce2439]
- Updated dependencies [e42ff8d]
- Updated dependencies [036f83e]
- Updated dependencies [a117530]
- Updated dependencies [9e4656f]
- Updated dependencies [1dc0e41]
- Updated dependencies [295f42f]
- Updated dependencies [56c3ca4]
- Updated dependencies [6f0e36d]
- Updated dependencies [284f0c4]
- Updated dependencies [d4f4b85]
- Updated dependencies [8adcd04]
- Updated dependencies [d4f4b85]
- Updated dependencies [b1f5c91]
- Updated dependencies [2ee434c]
- Updated dependencies [1a5ef23]
- Updated dependencies [1d0f41d]
- Updated dependencies [846b5d6]
- Updated dependencies [0019657]
- Updated dependencies [73cea54]
- Updated dependencies [d926fb0]
- Updated dependencies [c9b72bf]
- Updated dependencies [1e46a6f]
  - @betteroffice/docx@0.2.0
  - @betteroffice/docx-i18n@0.2.0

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

- e88e5e7: Typing and deletion in the DOCX editor now follow the visible caret after tables, page or column breaks, and block-level content controls.
- 8aa8b37: Edits made in an endnote now reach the saved file. Endnote stories were seeded into the collaborative document but never projected back on save, so every endnote edit was silently replaced by the imported text; footnotes and endnotes now project through one path, and typing in a note or header — including a table cell inside one — marks its root story for the changed-stories-only save.
- 5ff0142: Paragraphs with `lineRule="exact"` or `lineRule="atLeast"` now use Word's measured baseline model
- a2d08a8: The DOCX editor's mouse cursor now reflects what is under it. Hovering typeable text shows the caret cursor and everything else shows the arrow, where the canvas renderer previously painted one arrow over the whole document.

  A position alone could not drive this: the display hit test resolves a caret everywhere on a page that carries any text, margins included, so it cannot say whether a click there would type. `hit_test_regions` now also reports what the point landed on, as `target` on its result — `"text"`, `"image"` or `"none"`. It is the same answer a click acts on and follows the same order: a selectable picture first, since the pointer path picks one before it ever asks for a position, then a run's own box, then the page's typeable area. That area is the authored content box, so the gutter between columns counts like the columns it separates, minus the page's note areas, which this path cannot edit — a click in a footnote lands in the body above it, and the pointer no longer invites one. An area with no positionable text reads as no target for the same reason: a click there jumps the caret to the end of the document.

  A picture is a select target rather than text whatever its wrap mode, because both inline and anchored images carry a document position. One that carries none cannot be selected — a picture watermark — so text painted over it stays readable through it.

  `target` is additive and optional on `DisplayListRegionHit`, so a display-list query answered by an older wasm build still typechecks and reads as "not text". All three query paths — the stateless JSON exports, the session handle, and the resident editing engine — answer from the same resolver, so none can disagree.

  Header and footer bands read as text over their own runs and arrow elsewhere: a double-click there opens the band for editing at that word. While one is open only that band types; a read-only document types nowhere.

- ba687e8: Footnote and endnote text is now reachable by the display hit test. A point that lands in a note area resolves against that note instead of the body line above it, and the pointer shows the caret cursor over a note's glyphs where it used to show the arrow.

  A note is a document of its own, so the region vocabulary had to grow to name one. `hit_test_regions` answers `"footnote"` / `"endnote"` alongside `"body"`, `"header"` and `"footer"`, carrying `noteId` the way a band carries its `rId`: the position then addresses the `fn:{id}` / `en:{id}` story, never the body. A note area stacks several such stories, so the point resolves against the note nearest it rather than the area as a whole — a click can never borrow a position from another note. Nearest counts both axes, because a note area lays its notes out in columns it starts at the same vertical position: telling a pointer in one column from the next takes more than its `y`. An area that paints nothing still owns the click, like an empty header band does, and names no story to route it to.

  That made the display list's own positions load-bearing. A note's primitives kept the note story's range, but anything without one inherited the body range of the reference mark anchoring the note — and under a note region that body number reads as a note-story position, a different document entirely. The reference label leading every note is exactly such a primitive, so this was no edge case: hovering a footnote's number answered with a body position. Those primitives stay unpositioned, and the body anchor rides on the region's `notes` entry, where the accessibility mirror already reads it.

  The label being presentation rather than story content has a visible consequence: it reads as no target, so the cursor is an arrow over a note's number and a caret over its text. A band behaves the same way over its own non-text, and the rule the cursor follows is to under-claim rather than promise typing where a click will not.

  Selection geometry follows the same scoping. `range_rects_in_region` takes the region and the part that owns it as one argument, so a header/footer is named by an `rId` and a note by an id that is never optional — two notes are two unrelated documents whose positions must not mix. `noteRangeRects` is its query-facade twin, and a selection over a note that runs to a bordered paragraph or a table keeps every line it covers rather than stopping at the border.

  The test that pinned note areas as holes in the typeable area is replaced by tests of the new behavior, and the area subtraction it described is gone: a point inside a note is answered by the note before the body is ever asked.

  `region` may now be `"footnote"` or `"endnote"` and `noteId` is optional on `DisplayListRegionHit`, so a display-list query answered by an older wasm build still typechecks. Clicking a note still does nothing — routing a selection into a note story is the editing mode's job, not the layout API's.

- 3533411: The table border toolbar's buttons now do what their names say. `set_cell_borders` replaced a cell's whole `tcPr.borders` object with whatever it was handed, so pressing Top Border on a cell of a bordered table silently deleted that cell's other three rules, and Outside Borders gave every selected cell all four edges — a full grid rather than an outline. It now merges the sides it is given: an omitted side is left alone, `style: "none"` authors an explicit no-border, and a JSON `null` drops the authored side, the same patch convention `set_cell_text_format` already uses.

  Inside Borders wrote `insideH`/`insideV` straight onto each cell. Those keys describe a table's interior edges and have no meaning on a single cell, so nothing rendered them and the grid vanished on screen, while the writer still lifted a complete `w:tblBorders` into the file and the rules reappeared on reopen. `insideH`/`insideV` now resolve per cell to the physical edges interior to the selection, reusing the mapping seeding already applies when it pushes `w:tblBorders` down to cell positions — so an Inside Borders command paints the interior rules of whatever is selected and leaves the outline untouched, and a single-side button applies to the selection's own edge rather than to every cell in it.

  Saving no longer invents table borders no cell carries: the `w:tblBorders` lifted back out of a table is now read from the cells that own each boundary, with `insideH`/`insideV` taken from an interior edge, instead of filling every missing side from the first border found anywhere in the table.

- Updated dependencies [b962e66]
- Updated dependencies [53c583d]
- Updated dependencies [f6af707]
- Updated dependencies [8aa8b37]
- Updated dependencies [5ff0142]
- Updated dependencies [c2e9e69]
- Updated dependencies [a2d08a8]
- Updated dependencies [17f2ead]
- Updated dependencies [7799555]
- Updated dependencies [9540e23]
- Updated dependencies [ba687e8]
- Updated dependencies [43ab7ba]
- Updated dependencies [9540e23]
- Updated dependencies [335bb21]
- Updated dependencies [3533411]
- Updated dependencies [53c583d]
- Updated dependencies [d2e9577]
- Updated dependencies [cd305a5]
- Updated dependencies [6be0c18]
  - @betteroffice/docx@0.1.0
  - @betteroffice/docx-i18n@0.1.0

## 0.0.4

### Patch Changes

- 5c9a482: ArrowUp/ArrowDown move the caret by visual line with persistent goal-X (including across paragraphs, pages, columns, and into tables), and content below tables is clickable and editable again.
- 5c9a482: Collaborative presence: remote collaborator carets and selections render as colored overlays with name flags, anchored by yrs sticky indices so they rebase exactly under concurrent edits; carets follow remote typing instantly by inferring position from document updates.
- 5c9a482: Opening a document now seeds the collaborative session directly in the Rust engine instead of materializing the full TypeScript document model and projecting it; the TS model is built lazily only where the public API still exposes it, and the internal DrawingML host package is dissolved.
- 5c9a482: Remote collaborators' edits no longer move the local viewport: relayouts triggered by remote updates anchor to the topmost visible line via yrs sticky positions and compensate the scroll offset, while caret scrolling fires only for local actions. Anchoring holds across page boundaries too, so text overflowing onto a new page (or pulling back off one) no longer jumps the viewport for either the author or a viewer.
- Updated dependencies [5c9a482]
- Updated dependencies [5c9a482]
- Updated dependencies [5c9a482]
- Updated dependencies [5c9a482]
  - @betteroffice/docx@0.0.4
  - @betteroffice/docx-i18n@0.0.4

## 0.0.3

### Patch Changes

- Updated dependencies [b34bb01]
  - @betteroffice/docx@0.0.3
  - @betteroffice/docx-i18n@0.0.3

## 0.0.2

### Patch Changes

- eed05a6: Fix the published dependency ranges: 0.0.1 shipped the unresolved `workspace:*` protocol for `@betteroffice/docx` and `@betteroffice/docx-i18n`, which made `npm install @betteroffice/docx-react` fail. Ranges are now pinned to concrete versions at publish time.
  - @betteroffice/docx@0.0.2
  - @betteroffice/docx-i18n@0.0.2
