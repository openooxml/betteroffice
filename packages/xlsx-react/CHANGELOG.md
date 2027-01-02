# @betteroffice/xlsx-react

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- ee8af4a: In the default DOCX, XLSX and PPTX editors, `onError` tells an app when the engine could not be loaded in the worker: the error has the `reason` `engine-load-failed`.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.
- 1f39e6f: PDFs of presentations and workbooks and PNGs of sheets include photos of 48 megapixels and more; PNGs and PDFs of documents and PNGs of slides include progressive 48-megapixel photos. Sheet PNGs report pictures left out: `onDiagnostic`, `skipped_images`. **Breaking:** Rust's workbook `RenderedPng` gains a field.
- 2d80a0c: All three React editors take a `File`, `Blob`, `ArrayBuffer`, `Uint8Array` or `null` as `file`, and `onError` says in `info.recoverable` whether the editor keeps working. In Word, `documentBuffer` and `documentName` are deprecated: use `file` and `fileName`.
- 2d80a0c: The three React editors share more of one API: `ref` and `onReady` with a cleanup function, `collaboration.presence`, `flushPendingInput()`, `version()`, `clearSelection()`, `readPositionAtPoint()`, `proposeChanges()` and `readProposals()` work the same way in Word, Excel and PowerPoint. `PptxEditor` also gets `renderPng()`, `mediaBytes()` and the types `PptxProposalRequest` and `PptxProposalResult`.
- 402deef: **New:** Add, change and remove data validation with `addDataValidation` and `removeDataValidation`: lists, number, date, time and text length limits, custom formulas and messages. `dataValidations` and `readDataValidations` list a sheet's rules.
- bb12cd0: **New:** The async `XlsxEditor` accepts `formulaLocale` to type and show formulas in another language, starting with Dutch (`nl`); files keep English. `localizeFormula` and `delocalizeFormula` (Rust, Python: `localize_formula`, `delocalize_formula`) translate formulas. **Breaking:** Rust's `FormatConventions` gains `formula_locale`.
- 3179e63: `XlsxEditor` inserts PNG and JPEG images: with the new `insertImage` command, its toolbar button and Ctrl/Cmd+V. Images on a sheet can be selected, moved, resized and, with `removeImage`, removed again, each with undo. Large photos are scaled down to fit.
- cb80cc2: `XlsxEditor` offers the recovered workbook for download with a button, as `PptxEditor` does. Text in an open cell is part of it, also with `recoverySave()`.
- cb80cc2: `XlsxEditor` says when a save takes longer than usual.
- f0f3c58: Rows inserted into a table take the formulas of its columns when the rows around them hold the same one.

### Patch Changes

- a3414dd: Line, scatter, radar and area charts of a workbook show an empty cell the way the file says: as a gap, joined over, or as zero; a line passes over `#N/A`. **Breaking:** Rust's `ChartSpace`, `ChartSeries`, `PlotChart` and `PlotSeries` gain fields.
- aebc61e: Sheets with many large photos show every one, each decoded as large as it is drawn. `paintDisplayList` passes that size to `resolveImage` as an optional second argument.
- 3edf15b: Find and replace in a workbook finds a Greek word in capitals and in small letters also where it ends in sigma.
- 4cb7e36: `OR`, `AND` and `XOR` check every value of a list, as in `OR(A1={"x","y"})` and `OR(ISNUMBER(SEARCH({"north","south"},A1)))`; `INDEX` picks from a list inside any call. `SEARCH`, `LOWER`, `PROPER`, `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` treat a Greek sigma as Excel does.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- 2ef153a: `DocxEditor`, `XlsxEditor` and `PptxEditor` keep the open document, with everything typed into it, while a React `Suspense` boundary around them shows its fallback. Autosave goes on meanwhile.
- 741ce58: The names of the font button, the number format button and the proposals button now contain what each of them shows: the selected font, `123` and the number of proposals.
- e0f7bab: **New:** Copy and paste inside a workbook keeps formats and merged cells. The new `applyEdits` step `copyRange` copies a range, also to another sheet; `expect.sourceInputs` states what its source must still show. **Breaking:** `expect.cells` is optional, and Rust's `StepGuard` gains `source_inputs`.
- 0f21817: `COUNTIF`, `SUMIF`, the `...IFS` and the database functions read Dutch conditions such as `">0,5"`, `"WAAR"` and `">31-7-2023"` in workbooks saved by a Dutch Excel, and with `formulaLocale="nl"`.
- cca9d0c: A workbook opens when a font in `fonts` is damaged or cannot be fetched, or when `fontLoading="preload"` cannot load a pack: `onError` reports it with `recoverable: true`, and the text draws in the other fonts.
- 4114e61: Letters with an accent and Japanese, Chinese and Korean text can be typed straight onto a selected cell. With a screen reader the arrow keys move the cell after a click.
- 6237d09: The in-page editor, which browsers without `OffscreenCanvas` also get, reads `fontSource`, `fontLoading`, `fonts` and the `configureFonts` defaults like the default editor. Bold or italic text in a font from `fonts` asks no font service.
- 295cfb6: When a workbook opens but the changes of the others can't be loaded, the editor says that the file is fine and what to do.
- 78b2fed: A formula whose range begins or ends in a name of its own `LET` or `LAMBDA`, such as `=LET(last,B2,SUM(A1:last))`, is read when it is typed.
- b25fd0a: Text boxes linked to a cell and pictures of a range follow their cells when rows and columns are inserted or deleted and when a sheet is renamed. A link whose cells are deleted becomes `#REF!`.
- 703a3d0: A JPEG photo inserted through the engine stands upright in the sheet and in the saved file, as the camera noted it. A width or height given for it is that of the upright photo. A lying box given for a standing photo is exchanged.
- 2a3c42e: After undo, or when a workbook is recovered, cells show the pictures they had, and the saved file holds the pictures the screen shows. Undo also brings back formatting inside a cell's text.
- 030525c: In a workbook that is not shared, a cell that holds a picture keeps it in the saved file when the cell is formatted.
- 2a3c42e: A cut, a move by program and a sort of the agents leave cells with a picture where they are and say so. `CellEdit.isPicture` tells which cells hold one.
- f7407ee: `printDisplayList` now includes conditional fills, font colours, bold and italic by default, except on sheets set to print in black and white or draft mode.
- eda1ecc: A workbook whose structure is locked keeps its sheets: adding, deleting, moving and renaming them is refused with a message, for people and for programs. An agent's `applyEdits` batch can write through the lock with `protectedSheets: "allow"`.
- 3d058f0: The first download of the XLSX editor is smaller: code that only an open workbook needs now loads with the rest of the editor.
- a22cb9d: Cells that begin with Hebrew or Arabic stand at the right and read from right to left, on the sheet and in PNG and PDF, and a cell's reading order is followed. The display list names what a cell sets itself: `readingOrder`, `explicitAlign`.
- 413fd7b: Pictures that are mirrored or turned by 90, 180 or 270 degrees can be resized in a sheet.
- 914fe48: Rows and columns can be inserted and deleted above a picture or shape set to "Don't move or size with cells". It stays on its cells, as a chart with that setting does.
- ca47de2: Rows and columns can be inserted and deleted on a sheet with form controls such as check boxes, buttons, drop-downs, lists and scroll bars. The controls move with their cells, and their linked cells and lists follow.
- dcabfa7: A conditional format or a data validation on several areas reads its formula from the top left corner around all of them, in whatever order the file lists the areas.
- d810ce1: Cells with Hebrew or Arabic text show the bold, colored and resized words in it, on the screen, in PNG and in PDF. A text run of the display list carries the level of its writing direction in `bidiLevel`.
- e50eaba: Tables follow rows and columns inserted or deleted around them, and rows changed inside them. An edit that would add or remove a table column, its header or its last row is refused with a message.
- 625c4c3: Pictures that were turned or mirrored in Excel are drawn that way, in the editor and in PNG and PDF exports. In Rust, `PictureContent::Image` and `DrawCmd::Image` have a `turn`.
- Updated dependencies [1c01768]
- Updated dependencies [a3414dd]
- Updated dependencies [3bfc577]
- Updated dependencies [c296ebc]
- Updated dependencies [d4cd98a]
- Updated dependencies [5935d44]
- Updated dependencies [30a55ea]
- Updated dependencies [aebc61e]
- Updated dependencies [1669ff7]
- Updated dependencies [3edf15b]
- Updated dependencies [4f1f613]
- Updated dependencies [1f39e6f]
- Updated dependencies [4cb7e36]
- Updated dependencies [6f0cdf3]
- Updated dependencies [833a9fd]
- Updated dependencies [2c104d2]
- Updated dependencies [4ccbf86]
- Updated dependencies [aa9a613]
- Updated dependencies [7313eed]
- Updated dependencies [888eff1]
- Updated dependencies [5062bbb]
- Updated dependencies [df92864]
- Updated dependencies [fc05ac2]
- Updated dependencies [7bf0145]
- Updated dependencies [e0f7bab]
- Updated dependencies [1c0f1c3]
- Updated dependencies [0f21817]
- Updated dependencies [402deef]
- Updated dependencies [875cda3]
- Updated dependencies [888eff1]
- Updated dependencies [833a9fd]
- Updated dependencies [f5c9292]
- Updated dependencies [bb12cd0]
- Updated dependencies [0f324ec]
- Updated dependencies [1c0f1c3]
- Updated dependencies [295cfb6]
- Updated dependencies [295cfb6]
- Updated dependencies [888eff1]
- Updated dependencies [78b2fed]
- Updated dependencies [b25fd0a]
- Updated dependencies [5520a20]
- Updated dependencies [295cfb6]
- Updated dependencies [3179e63]
- Updated dependencies [158dad4]
- Updated dependencies [e50eaba]
- Updated dependencies [cea1f7f]
- Updated dependencies [39363ef]
- Updated dependencies [1c0f1c3]
- Updated dependencies [b0cc1c1]
- Updated dependencies [47d0c73]
- Updated dependencies [491563e]
- Updated dependencies [02d9f6c]
- Updated dependencies [d2a6ee7]
- Updated dependencies [e9de1cc]
- Updated dependencies [49a4f74]
- Updated dependencies [703a3d0]
- Updated dependencies [2a3c42e]
- Updated dependencies [030525c]
- Updated dependencies [e8aaf2d]
- Updated dependencies [2a3c42e]
- Updated dependencies [f7407ee]
- Updated dependencies [eda1ecc]
- Updated dependencies [eda1ecc]
- Updated dependencies [a22cb9d]
- Updated dependencies [cb80cc2]
- Updated dependencies [413fd7b]
- Updated dependencies [914fe48]
- Updated dependencies [ca47de2]
- Updated dependencies [dcabfa7]
- Updated dependencies [15e96b9]
- Updated dependencies [c178184]
- Updated dependencies [cb80cc2]
- Updated dependencies [d810ce1]
- Updated dependencies [f0f3c58]
- Updated dependencies [e50eaba]
- Updated dependencies [625c4c3]
- Updated dependencies [ceb1978]
- Updated dependencies [58dddbc]
- Updated dependencies [402e049]
- Updated dependencies [1c0f1c3]
- Updated dependencies [1c0f1c3]
- Updated dependencies [c251ebc]
- Updated dependencies [39363ef]
  - @betteroffice/xlsx@0.9.0
  - @betteroffice/xlsx-i18n@0.9.0
  - @betteroffice/fonts@0.7.0

## 0.8.1

### Patch Changes

- cb113ff: When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
- 1dd03ba: When saving by key, button or command fails, the page now says that the file could not be saved and your changes are still here. A complete translation of your own may leave the new text out; it then shows in English.
- 1dd03ba: Inside a shadow root, for example in a web component, the menus of the Word and Excel editors take the mouse, and the Word editor's shortcuts work. A field of your own in Word's toolbar keeps its own undo, also in a web component.
- 4407a07: In the default Excel editor, pressing Ctrl+S while the content of an open cell still loads no longer loses a digit typed meanwhile, or leaves the workbook unable to edit and save.
- 1dd03ba: A click from a cell you are typing in, into a field or on a button of your own page, now leaves the keyboard there. Before, the sheet took it back and the next text replaced the cell.
- 1dd03ba: In the default Excel editor, Korean typed into an empty cell on Linux arrives, and taking back composed text leaves the cell open instead of closing it and losing the keyboard.
- 1dd03ba: In the default Excel editor, clicking another cell or a header while text is still being composed with an input method keeps that text and moves on, instead of losing it to what is typed next.
- 1dd03ba: A failed save by key, button or command no longer ends the workbook session: the changes stay and the next save can work. `onError` receives the error, also one your `onSave` throws. An engine crash still ends the session.
- 1dd03ba: After saving while a cell is still being typed, the keyboard stays in the sheet: what you type next arrives.
- d28eb8a: Pasted text keeps its quotation marks: a formula such as `=IF(A1>0,"yes","no")` works after pasting, and lines such as `5" nail` stay in their own cells.
- 1dd03ba: Printing after a command the editor refused no longer ends the workbook session with "Reopen the workbook to keep editing". If the sheet cannot be drawn for printing, the editor says so and the workbook stays open.
- 1dd03ba: The default Excel editor can be typed into inside a shadow root, for example in a web component, and its shortcuts work there.
- Updated dependencies [cb113ff]
- Updated dependencies [1dd03ba]
- Updated dependencies [90d5fe4]
- Updated dependencies [a5105d9]
- Updated dependencies [26599e8]
- Updated dependencies [cb113ff]
- Updated dependencies [cb113ff]
- Updated dependencies [26599e8]
- Updated dependencies [26599e8]
- Updated dependencies [32602b1]
- Updated dependencies [26599e8]
- Updated dependencies [9890ed8]
- Updated dependencies [26599e8]
- Updated dependencies [092d63e]
- Updated dependencies [26599e8]
- Updated dependencies [26599e8]
- Updated dependencies [26599e8]
- Updated dependencies [7f2cc82]
- Updated dependencies [d28eb8a]
- Updated dependencies [26599e8]
- Updated dependencies [983d7f0]
- Updated dependencies [93148ed]
- Updated dependencies [26599e8]
  - @betteroffice/xlsx@0.8.1
  - @betteroffice/xlsx-i18n@0.8.1
  - @betteroffice/fonts@0.6.2

## 0.8.0

### Minor Changes

- fe9f7d6: **Breaking:** `XlsxEditOperation` and `XlsxEditStep` gain `addTable`, so handle the new `op` in exhaustive switches.
- 88ffcf3: The async `XlsxEditor` accepts an optional `formatLocale` for decimal and grouping separators in the grid, formula bar and typed numbers. The default remains `en-US`.
- df98ebd: `XlsxEditor` now uses the optional `formatLocale` for displaying and entering dates as well as numbers. The default remains en-US. With another region, typed dates follow its order, whatever the cell's format.

### Patch Changes

- 13b9063: The default editor now explains when the browser blocks clipboard access during a keyboard copy, cut or paste.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 13b9063: Paste into cells with Ctrl/Cmd+V without a browser prompt in the default editor.
- 0bd0e0d: When the toolbar has an overflow menu, the first menu you open no longer waits for its code after a busy start.
- 13b9063: Formulas copied in the sheet move their references when pasted in Firefox too.
- 13b9063: Within a workbook, negative numbers now stay numeric after copy and paste in both editors and after cut and paste in the default editor. Previously, they arrived as text and `SUM` skipped them.
- df98ebd: In the async `XlsxEditor`, F2 and the formula bar show a date, not its serial number, when typing it back gives the same value.
- df98ebd: Cells with the built-in minutes, seconds and tenths format show `30:12.5`, as Excel does.
- a147b43: Deleting rows or columns that would leave a picture or shape without height or width is now refused instead of making it disappear. The editor's alert now names charts, pictures and shapes as what can be in the way.
- 2a5c8b6: In the default editor, text typed in a protected cell is dropped with a message and no longer blocks saving. What you type next is kept.
- df98ebd: Dates typed with `/` into cells that show a weekday and the month before the day, like `Sunday, February 1, 2026`, are read month first: `2/1/2026` is stored as 1 February, not 2 January, and `31/1/2026` stays text.
- Updated dependencies [6c06b4f]
- Updated dependencies [f3611bd]
- Updated dependencies [2ab98a4]
- Updated dependencies [a18e167]
- Updated dependencies [05000e6]
- Updated dependencies [ad80b88]
- Updated dependencies [2929668]
- Updated dependencies [e40d305]
- Updated dependencies [102981d]
- Updated dependencies [802541a]
- Updated dependencies [7a143e5]
- Updated dependencies [fe9f7d6]
- Updated dependencies [7365f66]
- Updated dependencies [df98ebd]
- Updated dependencies [3cf7f8f]
- Updated dependencies [725d7d1]
- Updated dependencies [0a022fa]
- Updated dependencies [3a6aae5]
- Updated dependencies [df98ebd]
- Updated dependencies [df98ebd]
- Updated dependencies [dabf378]
- Updated dependencies [ce80d6b]
- Updated dependencies [9b5d2fa]
- Updated dependencies [b504e82]
- Updated dependencies [00d0e63]
- Updated dependencies [13b9063]
- Updated dependencies [dabf378]
- Updated dependencies [dabf378]
- Updated dependencies [dabf378]
- Updated dependencies [f7d94ea]
- Updated dependencies [88ffcf3]
- Updated dependencies [4aea5ac]
- Updated dependencies [426c1e0]
- Updated dependencies [a147b43]
- Updated dependencies [df98ebd]
- Updated dependencies [3f3c020]
- Updated dependencies [fb4fc9b]
- Updated dependencies [df98ebd]
- Updated dependencies [9aaa8f1]
- Updated dependencies [44b0d79]
- Updated dependencies [056a637]
- Updated dependencies [056a637]
- Updated dependencies [056a637]
- Updated dependencies [2a35bca]
- Updated dependencies [df98ebd]
- Updated dependencies [13b9063]
  - @betteroffice/xlsx@0.8.0
  - @betteroffice/fonts@0.6.1
  - @betteroffice/xlsx-i18n@0.8.0

## 0.7.1

### Patch Changes

- 2ae021c: With a filter on, deleting rows or clearing a selection no longer touches the rows the filter hides.
- Updated dependencies [1f9e08c]
  - @betteroffice/xlsx@0.7.1
  - @betteroffice/xlsx-i18n@0.7.1

## 0.7.0

### Minor Changes

- 053aec2: Adds `autosave`, which saves through the editor's own save path after a quiet period, plus `onSaveState` for host chrome and errors, and exports the `AutosaveState`, `AutosaveInfo` and `AutosavePolicy` types. Off by default; `autosave={false}` pauses.
- ba183f0: The PowerPoint and Excel editors accept `fontFamilies`, which sets the font menu's families, and `loadFontFace` (with its `FontFaceRequest` type), which supplies a missing face before bundled or remote faces. Both are optional; without them the editors behave as before.
- cbaf954: Adds `calculationStatus()` and `setCalculationContext()` to the async spreadsheet editor. Pin the clock and random seed for later edits by passing a context, or clear it by passing `null`.
- d47ba01: Adds `readConditionalFormats()` and `readDefinedNames()` to the async spreadsheet editor by default. Both read after pending input commits.
- 3462abe: Adds version-checked layout edits to `applyEdits` and `validateEdits` for row and column dimensions and visibility, freeze panes, merges, and AutoFilter. In-thread PNG exports honor `defaultFonts`.
- 9d885f2: Adds `mediaBytes(path)` to the async spreadsheet editor API. It returns the original picture bytes or `undefined` if the picture is missing.
- aea84ac: Adds `recalculate()` to the async spreadsheet editor. Call it to recalculate the workbook after pending edits and return the calculation status.
- be32ebc: Adds opt-in `save({ warnings: true })` to return workbook bytes and save warnings.

  **Breaking:** `XlsxAsyncEditorApi` implementations must overload `save({ warnings: true })` to return `Promise<SaveResult>` and add `calculationStatus`, `setCalculationContext`, `recalculate`, `mediaBytes`, `readProposals`, `readConditionalFormats`, `readDefinedNames` and `readSheetLayout`.

- fa0b02d: `readCells` returns each cell’s editable `input` when you opt in with `include: ["input"]`. Rust code constructing `CellRead` or `ReadRequest` with struct literals must set the new `input` or `include` field, respectively.

  **Breaking:** In `betteroffice-xlsx`, add `include: vec![]` to `ReadRequest` and `input: None` to `CellRead` literals.

- d6256d7: Adds `readProposals()` to the async spreadsheet editor API by default. It returns the workbook version and pending proposals with a `stale` flag after pending input commits.
- c80600a: Add `readSheetLayout` to the async XLSX editor API: column widths and row heights for A1 spans, read after pending input commits. Hidden tracks report the size unhiding restores; at most 100,000 entries.
- f06f91d: Sheet entries from the async `readCells` now carry `frozen` row and column counts and the `autoFilter` range, matching `sheetInfo()`. Rust `SheetEntry` literals must set `frozen` and `auto_filter`.

  **Breaking:** In `betteroffice-xlsx`, add the `frozen` counts and `auto_filter` range to `SheetEntry` literals.

- bcca256: `XlsxEditor` accepts `fontSource`, `fontLoading`, and `fonts` on the worker route. `defaultFonts`, `remoteFonts`, and `loadFontFace` are deprecated aliases. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.

### Patch Changes

- 9954840: Docs and sheets autosave report `saved` only after `onSave` received the bytes. If `onSave` is absent when a save finishes, the state stays `dirty` and autosave saves again once `onSave` is passed.
- 662a971: Arabic text in Latin fonts uses bundled Noto Naskh Arabic in document, presentation, and spreadsheet editors and in PNG exports, bringing its appearance closer to Office.
- 5686608: Clarifies that the deprecated `legacySyncApi` and `experimentalWorkerOpen` props stay available through 0.x and are planned for removal in 1.0.0. The same timeline applies to deprecated XLSX and DOCX font options, including string `weight` values in DOCX `fonts`.
- af30d36: Fixes memory retention when toolbar groups or submenu triggers are removed.
- 380de70: Sheets autosave now waits while a cell or formula-bar edit or an input-method composition is open, so an unfinished entry is never saved and Escape still reverts it. It saves once the edit is committed or cancelled.
- d7d8413: Spreadsheet PNG exports in the browser now include supported worksheet pictures.
- 53cdc7b: Worker spreadsheet editor: a typed cell no longer fails with an expired dependency after many later commands, because the page stops naming a dependency it has already seen applied.
- 5b63a31: The worker editor paints only PNG and JPEG worksheet pictures by default. A workbook session gains `mediaBytes(assetId)` to read a worksheet picture's image part.
- 8e56391: `fontSource.bundled.baseUrl` loads versioned packs and reports missing files through `onError` during preload or on-demand painting.
- a91e6f2: Typing after clicking a row or column header in the spreadsheet editor now edits the active cell. Closing a header's context menu with Escape or a menu choice returns the keyboard to the grid.
- 800fe52: A command session's edit state marks hidden and very hidden sheets with `hidden: true`, and the worker editor shows no tab for them, as Excel does. An active hidden sheet keeps its tab.
- 91df531: `createT`, `deepMerge` and `TFunction` are now available from `@betteroffice/xlsx-i18n/runtime` without loading locale data and remain available from the package root. The XLSX editor now uses the runtime entry.
- 8680a1c: `insertRows`, `insertColumns`, `deleteRows`, `deleteColumns`, `insertSheet`, `deleteSheet`, `renameSheet`, and `moveSheet` now work when the editor runs without a worker.
- e452fb5: Uses the page-wide remote font provider as the default for `remoteFonts`. An explicit `remoteFonts` prop takes precedence.

  **Breaking:** `setRemoteFontProvider` now sets the default for spreadsheet editors and viewers too, so pass `remoteFonts` explicitly to keep their previous provider.

- 8ff9f36: With `remoteFonts="off"`, spreadsheet editors and the viewer can draw missing families with a bundled last resort face. Only in-thread PNG exports can supply this face, when the sheet also uses a bundled family and every requested style of the missing family matches.
- 8c5d22c: Worksheets without panes open at their saved scroll position. The worker editor keeps that position available on sparse sheets and when switching tabs before a sheet finishes loading.
- 3bafc1a: The spreadsheet editor uses bundled fallbacks for missing glyphs in scripts such as Hebrew, Thai and Devanagari, with immediate retries after an editor closes mid-load. PNG exports also load script fallbacks for characters introduced by number formats.
- 48a267a: Text typed into a cell is no longer lost when a formatting, merge or Delete command sent just before it is refused, for example bold on a whole column.
- f4d528f: In the worker editor, text typed into a cell under a worksheet picture draws under the picture, as the next frame draws it.
- b12c844: On the worker route, Undo and Redo command states now refresh once queued input drains behind a host read, so Undo no longer stays enabled when the engine has nothing left to undo.
- Updated dependencies [f790982]
- Updated dependencies [87ce177]
- Updated dependencies [7b2aee7]
- Updated dependencies [3a284a9]
- Updated dependencies [305d381]
- Updated dependencies [926fbd3]
- Updated dependencies [a252262]
- Updated dependencies [e3868a7]
- Updated dependencies [ca6d115]
- Updated dependencies [e452fb5]
- Updated dependencies [2fe9952]
- Updated dependencies [71c52b6]
- Updated dependencies [21815d4]
- Updated dependencies [1581e2a]
- Updated dependencies [9a9dc4b]
- Updated dependencies [e163044]
- Updated dependencies [662a971]
- Updated dependencies [352eda1]
- Updated dependencies [d35415e]
- Updated dependencies [cbaf954]
- Updated dependencies [d47ba01]
- Updated dependencies [1581e2a]
- Updated dependencies [75837e8]
- Updated dependencies [3462abe]
- Updated dependencies [aea84ac]
- Updated dependencies [7f036d7]
- Updated dependencies [d7d8413]
- Updated dependencies [e92a4b2]
- Updated dependencies [287ef07]
- Updated dependencies [ae9c605]
- Updated dependencies [9972a86]
- Updated dependencies [5b63a31]
- Updated dependencies [aef80c8]
- Updated dependencies [8e56391]
- Updated dependencies [800fe52]
- Updated dependencies [d4a0e7a]
- Updated dependencies [91df531]
- Updated dependencies [2258d36]
- Updated dependencies [5abf26b]
- Updated dependencies [0ea1f19]
- Updated dependencies [185d71f]
- Updated dependencies [8e80c3d]
- Updated dependencies [8e97b12]
- Updated dependencies [6cda493]
- Updated dependencies [372e1e3]
- Updated dependencies [fa0b02d]
- Updated dependencies [c80600a]
- Updated dependencies [faf7f58]
- Updated dependencies [8c5d22c]
- Updated dependencies [46362d1]
- Updated dependencies [3bafc1a]
- Updated dependencies [f06f91d]
- Updated dependencies [1581e2a]
- Updated dependencies [948544f]
- Updated dependencies [1581e2a]
- Updated dependencies [1581e2a]
- Updated dependencies [d28d5c9]
  - @betteroffice/xlsx@0.7.0
  - @betteroffice/fonts@0.6.0
  - @betteroffice/xlsx-i18n@0.7.0

## 0.6.1

### Patch Changes

- @betteroffice/xlsx@0.6.1
- @betteroffice/xlsx-i18n@0.6.1

## 0.6.0

### Minor Changes

- 3773773: Attached agent proposals use the shared engine; standalone behavior is unchanged. Adds opt-in DOCX `editPeer`, `proposeAsync`, `rejectAsync`, `discardAsync`, `keepRevisions`, `replaceText.at`, typed `TrackedRevisionConflictError`, `AcceptDateUnsupportedError` and `ProposalDecidedInEditorError`, and XLSX `getProposalStatus`, `onProposalChange` and `isProposalStale`.
- 269d242: Adds `snapshot.focused`, `snapshot.locale`, `focus-change`, and `locale-change` for installed plugins by default. DOCX and PPTX also expose `geometry.viewport` and `viewport-change`; the experimental event unions gain variants affecting exhaustive switches.
- 86b9ec4: Granted mutating built-ins now run from a trusted gesture in the plugin's own UI until that event's dispatch and queued microtasks finish; other plugins and later calls refuse with `unsupported-policy`. Plugin panels, overlays and sidebar cards sit in a `display: contents` wrapper.
- 5945e66: Plugins gain experimental `selection-settle` events, `snapshot.selectionSettled` and `{ kind: 'selection' }` anchor geometry. DOCX plugins receive header and footer caret moves. Remote edits removing the caret's story clear selection. Supply `selectionSettled` in DOCX and XLSX snapshot providers and implement XLSX's new `readAnchorGeometries` in geometry providers.
- e4b365a: `resolveDocxShortcuts`, `resolveXlsxShortcuts` and `resolvePptxShortcuts` load from each package's `./shortcuts` subpath, keeping them out of the editor bundle. They were never released from the package root, so nothing breaks.
- 54d400a: DOCX no longer defaults to Google Fonts. Unbundled families share one substitution table. XLSX fetches only substitutes' visible-text character-range files from Bunny Fonts via `remoteFonts` or `setRemoteFontProvider` ('bunny', 'google', custom URL, 'off'). Python adds `font_substitute`. In DOCX, `setRemoteFontProvider` and `setGoogleFontsEnabled` have no effect.
- 3adc24b: Breaking: workbook `renderPng(viewport)` and `renderRangePng(options)` become `await renderPng({ sheet, viewport } | { sheet, range }, { scale, maxWidth, maxHeight })`, painted with the editor's painter on a canvas. It rejects with `PngExportError` rather than substitute a font.
- 57a2246: Selecting a chart now shows eight resize handles. Dragging one resizes a grid-anchored, two-cell chart and commits the new size in a single undo step. Pinned and one-cell charts remain non-resizable.
- 4955aa3: Conditional formats are decided once per edit, at most 10 ms a frame after rule compilation and range statistics, so frames can run over. Rule formula names parse once per frame. Display lists gain `conditionalPending`, cells left undecided; the editor asks for frames until 0.
- 0d9427d: A number format a workbook declares for a built-in id is shown as declared, as in Excel. Shared states of a workbook that declares such an id use schema version 8, which clients on an older version do not open; all other workbooks are unchanged.
- 1346f3c: The xlsx editor loads metric-compatible bundled fonts for workbook families from `@betteroffice/fonts` and repaints when they arrive. On by default; `defaultFonts={false}` opts out. Worker sessions expose `call.decodeFontFace`.
- c365dd4: Selected ranges can show an opt-in fill handle (`fillHandle` prop); dragging it copies the block down or right, adjusting relative formulas, as one undo step. Fills refuse arrays, merges, tables, chart anchors, hyperlinks, partially covering conditional formats, and sheets with comments or data validations.
- 1a02fb8: Find and replace text in a sheet or the workbook. Matches compare displayed values and ignore case unless `matchCase` is set; searches without `sheetIds` or `range` skip hidden sheets, as Excel does. Replacing edits entered text, refusing replacements that would break a formula.
- 7815a8f: Add opt-in column and row header bands via `showSheetHeaders` (off by default): select whole rows or columns, resize, select all, and freeze or unfreeze panes or insert and delete from a header menu. Hiding, unhiding and moving rows or columns are refused for now.
- 82fd297: Adds opt-in `allowHostProposals` for read-only proposal review and `proposeChanges` on legacy editor APIs. Adds proposal `getAnchorGeometry` queries and `proposal-change` events, plus optional `allowHostProposals` on session `setReadOnly` commands.
- 1519377: `XlsxEditor` gains `shortcuts` and `onShortcutIssue`: hosts can remap or disable keyboard shortcuts, clipboard keys included, in every engine mode; tooltips and context menus follow. Ctrl+Shift+V in the grid now pastes plain text.
- e2cc9dd: The experimental plugin edit gate now also covers paste and cut: plugins see each changed cell, pasted formulas already moved, with `source` `paste` or `cut`, and any refusal refuses the whole gesture before the clipboard or cells change. Exhaustive handlers must accept both sources.
- 7c568b9: Spreadsheet plugins can hit-test the grid: `geometry.getPositionAtPoint(clientX, clientY)` now answers the cell under a point, matching the editor's own answer, in every editor. It returns null outside the grid, over charts and after the workbook is replaced. `XlsxPluginCellPosition` literals must include `sheet`.
- ae849a2: Adds an experimental `rowDecorations` plugin hook to the XLSX editor: plugins show badges and dots in a row gutter left of the grid, and a click or Enter sends `row-decoration-activate` to the owning plugin. Exhaustive `XlsxPluginEvent` handlers must handle this event.
- 9ff8a3f: Typing into a locked cell on a protected sheet now reports `sheet-protected` ("This cell is on a protected sheet.") instead of a failed save; unlocked cells there can be edited. `XlsxCommandFailureCode` and `XlsxCommandAdmissionCode` gain `sheet-protected`, so exhaustive switches need a case.

### Patch Changes

- 79b93d3: The caret takes the colour of the text under it and stays visible on dark shading or highlights. The DOCX worker caret and the XLSX cell editor no longer pick up the host page's text colour.
- 1d5efb7: The editors keep a left-to-right layout on right-to-left host pages, so the spreadsheet grid paints and menus stay on screen in Arabic or Hebrew apps.
- 19c20c3: The spreadsheet editor no longer keeps decoded copies of bundled fonts after the browser has registered them, which cuts page memory by about 2.5 to 5 MB.
- 2919067: The deprecation warning for `legacySyncApi` and the `@deprecated` comments that named 0.6.0 as the release removing the synchronous editor API now name 0.7.0. 0.6.0 still ships it.
- 23825ed: Hyperlink cells are real links in the XLSX screen-reader grid. Following one takes the same path as a click: safe web and mail targets open in a new tab, places in the workbook are selected. `A11yCell.href` is new.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- ce6d66a: On XLSX and PPTX, focusing an input inside a plugin overlay now reports `focused` false, as DOCX does. On every engine, replacing the editor surface while it has focus reports `focused` false, and an editor opened in an unfocused window starts unfocused.
- c1d5485: Context menus, table tools, the shortcut dialog, rulers, error screens, presence chips and other labels that were always English now follow the editor locale, and numbers, units and times in them use its formatting.
- ad45f86: Editors decode packed fonts with their engine by default instead of downloading a separate decoder. Standalone font providers can opt into a decoder with `runtime.decoder`.
- 3af54c4: A menu opened while its list is still loading always appears once the list arrives, and keys pressed meanwhile no longer reach the document behind it; Escape and Tab still dismiss it.
- 8c70d22: Toolbar overflow and context menus now load their menu list separately and preload it when the browser is idle, so the editors' initial download is smaller. A menu that cannot load stays closed and retries.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- 9ce4911: Collaborators can add sheets at the end of a workbook and merge cells in the editor. Sheets added at once under one name read `Name (2)`. Collaborating peers must update together: older peers refuse the new schema.
- 303a383: The in-thread editor no longer stays in a fallback font after opening until the first scroll or edit.
- a00c73f: The fill handle is no longer shown when the selection covers a whole row or a whole column, select-all included. Before, it sat at the visible edge and a drag ended in a refusal.
- 5797065: Loads collaboration support and presence UI only when collaboration is configured. Default editor opens download less JavaScript, while collaborative sessions retain synchronization and presence behavior.
- 2922d83: The default spreadsheet editor downloads less code up front: the deprecated legacy editor and the in-thread fallback editor now load only when used.
- 9fa3613: Reduces the default worker editor download by loading PNG rendering on the first PNG export. PNG export remains available without changing editor or session APIs.
- c7f77c0: Reports `unsupported-policy` through `onPluginError` for each plugin passed to the deprecated read-only worker viewer, or logs it when no callback is supplied. Documents proposal events and geometry.
- f339d9a: The legacy read-only worker viewer (`experimentalWorkerOpen` with `legacySyncApi` and `readOnly`) reports unsupported plugins again through `onPluginError`, or `console.error` without it, after re-adding, a revision change, a file change, or a return from the editor.
- 792d593: Once the xlsx editor has mounted, a `loadingIndicator` of any size is shown over the grid area instead of above it, so a full-height indicator no longer hides the grid or keeps the workbook from finishing loading.
- 44dd5c9: The screen reader grid says where each row and cell sits in the sheet, as it holds only the painted viewport. Its empty corner is a plain cell, not an unnamed column header.
- 95f9416: The default editor no longer downloads the legacy worker session hook, editor API and input coordinator when it opens a workbook.
- 45da678: Adds experimental `cellEditable` and `beforeCellCommit` plugin hooks: plugins can lock cells for typing and clearing, rewrite typed input, or refuse it with `host-refused`. Works in the in-thread and default worker editors; the legacy worker editor ends plugins that define them.
- 421a628: Adds `headerFooter` facts to plugin `readCells` sheet entries: printable left, center and right sections and the active first, odd and even variants; null when a sheet has none. Workbook snapshots written by this version do not decode in 0.5.1. Rust `SheetEntry` literals must set `header_footer`.
- 3d988e4: `XlsxEditor` and `PptxEditor` with `legacySyncApi` now call `onReady` once the first frame is painted. A hidden or zero-size editor calls it once it is shown.
- e76f70d: Editors and direct writes now refuse locked cells, formats and chart moves and resizes on protected sheets by default, like Excel. Direct writes accept opt-in `protectedSheets: "allow"` (Python `protected_sheets="allow"`), which writes through and keeps the protection.
- 9ff8a3f: Protected cell entries now report `sheet-protected` with a localized message by default. Unlocked cells on protected sheets remain editable.
- 26e36a3: Switching to a neighbouring sheet tab in the spreadsheet editor shows the new sheet immediately. Neighbouring sheets are prepared in the background while the editor is idle and replaced by the confirmed view once it arrives.
- 210f855: Adds context menus for cells and sheet tabs (right-click, Menu key or Shift+F10) and the commands behind them: `cut`, `copy`, `paste`, `pastePlainText`, `clearContents`, `insertRows`, `insertColumns`, `deleteRows`, `deleteColumns`, `insertSheet`, `deleteSheet`, `renameSheet` and `moveSheet`.
- ae70d35: When a rejected plugin definition shares its id with an accepted one, edit gating and row decorations now use the accepted plugin's hooks instead of the rejected one's.
- 00a990d: When a collaborator or an agent deletes the sheet you are viewing, the editor now moves to the sheet the workbook keeps active instead of failing with "Sheet index is out of range".
- 4b9381b: A refused structural edit, such as a row insert a chart cannot follow, now shows why in the editor banner and says the workbook is unchanged, instead of "The cell entry before this could not be saved." Command results report it as `edit-unsupported`.
- 1a02fb8: `replaceText` takes `within: 'workbook'`, which skips hidden, very hidden and non-worksheet sheets; an explicit chartsheet target is refused. Replace stats add `refused`, counting every refused cell, including any past the 10,000 listed.
- 8d59669: Pending proposals now survive structural edits and undo/redo by default. Targets and formulas rebase; optional `ProposalCell.stale` reports drift, and optional `Proposal.forceBlocked` hides force with a translated reason when deleted targets or unrewritable formulas prevent acceptance. Rust `ProposedEdit` literals must set `stale`.
- 91f06b0: Screen readers now hear the active cell (address, value, "has formula"), range size and sheet switches in the spreadsheet editor. The grid, cell editor and sheet tabs are labelled, sheet tabs use arrow keys, and F6 moves between toolbar, grid and tabs.
- 169bdf2: XLSX rich text cells paint each run in its own size, style, colour and available font on screen, in PNG and print. Formula, number-formatted, rotated, stacked, right-to-left cells and cells without room stay plain. Rust code building or fully matching `DrawCmd::Text` must add `runs`.
- Updated dependencies [3773773]
- Updated dependencies [f99e53a]
- Updated dependencies [c548eea]
- Updated dependencies [8875bfa]
- Updated dependencies [de8f092]
- Updated dependencies [d17d538]
- Updated dependencies [9e9309a]
- Updated dependencies [1a82d79]
- Updated dependencies [3609ce4]
- Updated dependencies [5999962]
- Updated dependencies [57f4975]
- Updated dependencies [56c2c6c]
- Updated dependencies [a9897ef]
- Updated dependencies [d60b8e4]
- Updated dependencies [9ab2b61]
- Updated dependencies [fe023f2]
- Updated dependencies [ad45f86]
- Updated dependencies [b8395eb]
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
- Updated dependencies [4fb3025]
- Updated dependencies [7b30d80]
- Updated dependencies [df33f6a]
- Updated dependencies [37199d9]
- Updated dependencies [23825ed]
- Updated dependencies [b0d5d34]
- Updated dependencies [681b02e]
- Updated dependencies [cc65f8e]
- Updated dependencies [bd0a37d]
- Updated dependencies [6378188]
- Updated dependencies [842d624]
- Updated dependencies [d56440d]
- Updated dependencies [86b9ec4]
- Updated dependencies [5945e66]
- Updated dependencies [e65df1c]
- Updated dependencies [18b3628]
- Updated dependencies [98beb7f]
- Updated dependencies [dc78510]
- Updated dependencies [f1e7906]
- Updated dependencies [c14aa20]
- Updated dependencies [486e205]
- Updated dependencies [54d400a]
- Updated dependencies [7cf70f8]
- Updated dependencies [55c25ba]
- Updated dependencies [ad45f86]
- Updated dependencies [fd25d97]
- Updated dependencies [e6d5c52]
- Updated dependencies [9e9309a]
- Updated dependencies [702b174]
- Updated dependencies [dac1245]
- Updated dependencies [317d85c]
- Updated dependencies [f77d138]
- Updated dependencies [f92d560]
- Updated dependencies [c06b68d]
- Updated dependencies [f25a90c]
- Updated dependencies [451d540]
- Updated dependencies [74407d2]
- Updated dependencies [e028c97]
- Updated dependencies [f97d718]
- Updated dependencies [e5bb91a]
- Updated dependencies [cc8855a]
- Updated dependencies [2dbf721]
- Updated dependencies [3dd06dd]
- Updated dependencies [3d520f0]
- Updated dependencies [3adc24b]
- Updated dependencies [7e850af]
- Updated dependencies [71faa4b]
- Updated dependencies [b73727f]
- Updated dependencies [7aa4a92]
- Updated dependencies [43f6296]
- Updated dependencies [57a2246]
- Updated dependencies [fec61ca]
- Updated dependencies [e05c8d9]
- Updated dependencies [b5d9f51]
- Updated dependencies [34b0f7c]
- Updated dependencies [7183550]
- Updated dependencies [8017c8a]
- Updated dependencies [9ce4911]
- Updated dependencies [4955aa3]
- Updated dependencies [4955aa3]
- Updated dependencies [bb3e6b7]
- Updated dependencies [0d9427d]
- Updated dependencies [00744bc]
- Updated dependencies [1346f3c]
- Updated dependencies [d6787c5]
- Updated dependencies [fbfa843]
- Updated dependencies [4b01734]
- Updated dependencies [3a4bf3e]
- Updated dependencies [4300eb0]
- Updated dependencies [a04beaf]
- Updated dependencies [4955aa3]
- Updated dependencies [22d36b3]
- Updated dependencies [c365dd4]
- Updated dependencies [1a02fb8]
- Updated dependencies [763916f]
- Updated dependencies [5d3376b]
- Updated dependencies [14b82ff]
- Updated dependencies [9d433be]
- Updated dependencies [7815a8f]
- Updated dependencies [82fd297]
- Updated dependencies [1519377]
- Updated dependencies [f001b4e]
- Updated dependencies [66d3f7d]
- Updated dependencies [711c41a]
- Updated dependencies [5797065]
- Updated dependencies [9fa3613]
- Updated dependencies [2b444de]
- Updated dependencies [45959a2]
- Updated dependencies [6821205]
- Updated dependencies [6d5edbc]
- Updated dependencies [7b5ec3f]
- Updated dependencies [db2fca1]
- Updated dependencies [0036740]
- Updated dependencies [ecedd9f]
- Updated dependencies [642b9b6]
- Updated dependencies [9b6e233]
- Updated dependencies [f955a24]
- Updated dependencies [d12be21]
- Updated dependencies [9d85035]
- Updated dependencies [ed7c58f]
- Updated dependencies [e2cc9dd]
- Updated dependencies [45da678]
- Updated dependencies [421a628]
- Updated dependencies [ae849a2]
- Updated dependencies [a9f5adc]
- Updated dependencies [057f74a]
- Updated dependencies [abeaece]
- Updated dependencies [83d0750]
- Updated dependencies [e76f70d]
- Updated dependencies [9ff8a3f]
- Updated dependencies [9ff8a3f]
- Updated dependencies [210f855]
- Updated dependencies [ac02839]
- Updated dependencies [4b9381b]
- Updated dependencies [158dea3]
- Updated dependencies [a3630d1]
- Updated dependencies [d83fa7a]
- Updated dependencies [1a02fb8]
- Updated dependencies [8d59669]
- Updated dependencies [9246d4a]
- Updated dependencies [0422127]
- Updated dependencies [60abdd1]
- Updated dependencies [2c28650]
- Updated dependencies [0852138]
- Updated dependencies [00744bc]
- Updated dependencies [91f06b0]
- Updated dependencies [b5f3ca2]
- Updated dependencies [146b879]
- Updated dependencies [6dfe1b3]
- Updated dependencies [f0ec30f]
- Updated dependencies [e519913]
- Updated dependencies [9d9de00]
- Updated dependencies [e200f5e]
- Updated dependencies [df287ec]
- Updated dependencies [9113fc7]
- Updated dependencies [be0f1ae]
- Updated dependencies [06ef552]
- Updated dependencies [8001b2f]
- Updated dependencies [169bdf2]
- Updated dependencies [acf6184]
- Updated dependencies [c1525f7]
- Updated dependencies [5ee5cd3]
- Updated dependencies [3c4f665]
- Updated dependencies [4870194]
- Updated dependencies [511f33d]
- Updated dependencies [14251f8]
- Updated dependencies [916cbe2]
- Updated dependencies [f2df1e8]
  - @betteroffice/xlsx@0.6.0
  - @betteroffice/fonts@0.5.0
  - @betteroffice/xlsx-i18n@0.6.0

## 0.5.1

### Patch Changes

- 361b113: Adds `sheets[].visibility` to `readCells` results by default, including `unknown` when visibility cannot be determined. Exports the `XlsxSheetVisibility` type from both package roots.
- Updated dependencies [e5718f5]
- Updated dependencies [3d4b60c]
- Updated dependencies [baf21df]
- Updated dependencies [acbd0df]
- Updated dependencies [b1fb96b]
- Updated dependencies [23018b6]
- Updated dependencies [f694c05]
- Updated dependencies [ef5eaa7]
- Updated dependencies [d8f4d03]
- Updated dependencies [361b113]
- Updated dependencies [ae3902a]
- Updated dependencies [f0f9ffe]
- Updated dependencies [3b3af14]
  - @betteroffice/xlsx@0.5.1
  - @betteroffice/xlsx-i18n@0.5.1

## 0.5.0

### Minor Changes

- 43f168f: **Breaking:** `DocxEditorProps`, `XlsxEditorProps` and `PptxEditorProps` are unions, so interfaces can no longer extend them and `Omit` or `Pick` keep only shared props. Extend `DocxAsyncEditorProps`, `XlsxAsyncEditorProps` or `PptxAsyncEditorProps` instead. See https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** Worker-only editing is now the default, and `onReady` receives `XlsxAsyncEditorApi`. Until 0.6.0, the deprecated `legacySyncApi` keeps the synchronous API on the in-thread engine; `experimentalWorkerOpen={false}` selects the deprecated in-thread engine with the async API. See https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** Reading synchronous API members such as `saveAsync`, `cell` and `editCell` throws `XlsxAsyncApiSyncAccessError`, which names the replacement: `save()`, `readCells` and `applyEdits` on the API, `commands.execute` for undo and redo, and the plugin `navigation` and `geometry` APIs for selection and hit testing.
- c688743: **Breaking:** `collaboration.onReplica` receives a replica whose `encodeStateVector` and `encodeStateAsUpdate` throw. Call `await api.collaboration.encodeStateVector()` and `await api.collaboration.encodeStateAsUpdate()` on the `XlsxAsyncEditorApi` from `onReady` instead.
- c688743: **Breaking:** Collaboration refuses client ids of `Number.MAX_SAFE_INTEGER - 1` and above. Pin lower ids.
- e8619ae: Adds async `version`, `readCells`, `findText`, `validateEdits`, `applyEdits`, and `save` host methods, plus ArrayBuffer files and `onDocumentChange`. Adds opt-in `initialZoom`, `loadingIndicator`, and `style`; `downloadOnSave` defaults to downloading only when `onSave` is absent.
- c688743: The default editor supports `plugins`, collaboration with remote presence, `proposeChanges` for tracked cell edits, and `onSaveRequest` to intercept saving.
- 9e828cd: A workbook that fails to open, or an editor that fails to load, shows a styled, localized state; a failed load offers Reload page. Save and Export PNG move to a File group after history; Search menus is hidden. Zoom spans 10% to 500%.

### Patch Changes

- a5d5ad1: Worker editors joining a collaboration room merge queued remote updates in one worker command instead of replaying them one at a time. Custom async replicas can opt in through the optional `applyUpdateChunks`.
- 0197c5d: End (and Shift+End) in the xlsx editor goes to the last visible cell with data in the current row, falling back to the used range's last column on an empty row, instead of the sheet's last column.
- 3684610: Show no previous-cell text in the worker formula bar while the next cell's text loads, and keep a whole-text selection when it lands, so typing after Enter cannot append to stale text.
- 56a6424: The in-thread XLSX editor now calls `onChange` when a collaborator's edit changes the workbook, including a full-state update into a freshly opened replica, like the worker editor. `WorkbookHandle.onUpdate` listeners also receive `{ fromPeer }`.
- 6e68827: Navigation and typing treat a merged cell as one cell, as Excel does: Enter, Tab, arrows, paging and jumps land on a merge's top-left cell and step past it, and typing into a merge edits that cell. Adds optional `SelectionData.merge` and a `'merge'` lookup direction.
- c688743: Fixes IME and F2 editing, typing over select-all, recovery saves, per-sheet selection and scroll memory, merged cell outlines and the active cell in range selections.
- 6c2f9c3: Worker-only workbook sessions no longer fail after 256 edits or selection moves without a recovery checkpoint. The session now checkpoints its recovery log itself, including headless sessions, and a checkpoint that fails reports a typed session failure.
- 159e00a: Paint the frame attached to a collaboration update in the worker spreadsheet editor instead of requesting a second one from the worker.
- 6e68827: Shift+Arrow selection across merged cells now preserves its row or column, so reversing direction returns to the original cell.
- 87b5946: Worker editors now run `CollaborationProvider` in the workbook worker by default, batching incoming transport frames into one session command. Existing collaboration and awareness APIs remain compatible.
- Updated dependencies [43f168f]
- Updated dependencies [165a4e1]
- Updated dependencies [efa2982]
- Updated dependencies [4858ff4]
- Updated dependencies [0158ba0]
- Updated dependencies [0148a86]
- Updated dependencies [0690b4a]
- Updated dependencies [6b2d297]
- Updated dependencies [00f3792]
- Updated dependencies [7337b7c]
- Updated dependencies [4131734]
- Updated dependencies [31693d0]
- Updated dependencies [4c020da]
- Updated dependencies [d72abd4]
- Updated dependencies [b0c4c69]
- Updated dependencies [f9d9d72]
- Updated dependencies [a5d5ad1]
- Updated dependencies [74a65da]
- Updated dependencies [fd516a7]
- Updated dependencies [fd516a7]
- Updated dependencies [7c7d619]
- Updated dependencies [b32f72c]
- Updated dependencies [c688743]
- Updated dependencies [0197c5d]
- Updated dependencies [e7bee5e]
- Updated dependencies [cee61bc]
- Updated dependencies [a9de3a6]
- Updated dependencies [c688743]
- Updated dependencies [c688743]
- Updated dependencies [d082b81]
- Updated dependencies [56a6424]
- Updated dependencies [c688743]
- Updated dependencies [6e68827]
- Updated dependencies [1b4e828]
- Updated dependencies [94295ef]
- Updated dependencies [9e828cd]
- Updated dependencies [6c2f9c3]
- Updated dependencies [fd4922e]
- Updated dependencies [60b97de]
- Updated dependencies [c0a9c4b]
- Updated dependencies [c688743]
- Updated dependencies [8a3684c]
- Updated dependencies [5455c30]
- Updated dependencies [e8619ae]
- Updated dependencies [87b5946]
- Updated dependencies [6057fec]
- Updated dependencies [60b801b]
  - @betteroffice/xlsx@0.5.0
  - @betteroffice/xlsx-i18n@0.5.0

## 0.3.0

### Minor Changes

- 8132fe0: Add version-checked, all-or-nothing XLSX edit batches. `WorkbookHandle.version()`, `readCells()` and `findText()` return values, formulas and display text with the session version they were read at; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit cell inputs, formulas, number formats and style patches as one recalculated change and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `content-mismatch`, `overlapping-steps`, `locked-target`, `unsupported`, `invalid-step`, `limit-exceeded`) with the workbook untouched. Steps can guard each cell's value, formula or display text, the experimental `history: "none"` keeps a batch out of undo, and volatile functions see only the request's `nowSerial`. `XlsxEditorApi` gains the same operations, committing pending drafts, nudges and pastes first, rejecting with the newly exported `XlsxCommandAdmissionError` (`input-failed`, `gesture-active`, `document-replaced`) when that input cannot be written, a chart drag is unfinished or the workbook was replaced, and refusing with `read-only` while the editor is read-only. The Rust `Workbook` and the Python bindings expose the same API. Update observers now run after recalculation, cell batches, raw operations and proposal acceptance stage the authority change before adopting it, and `StaleProposalError` gains `targets` naming each drifted cell's sheet. Edits to cells that carry formats created in the same session now reach the shared Yrs state with the right format, and a value-changing `recalculate_all` notifies Rust observers with a new `UpdateOrigin::Recalculation` event that carries no update. The editor's cut now clears only the cells selected when it was accepted, and only while that workbook is still open and writable. The Rust `EditOperation` and `EditFailureCode` enums are non-exhaustive.
- f07e295: Expose the XLSX editor's commands as `XlsxEditorApi.commands`: serializable state with a stated reason for every disabled command, descriptors with shortcuts, and `execute`, which runs in order with the pastes, cell entries and chart moves accepted before it, ends an IME composition and writes the text typed so far, and checks availability again, failing with `target-changed` when its selection moved meanwhile; print waits for the canvas to paint that text and fails with `render-failed` otherwise. The synchronous `api.save()` throws the new `XlsxSaveRefusedError` (`input-pending`, `input-failed`) instead of returning bytes without accepted input. A cell entry the engine refuses keeps the cell editor open with its error, and Save and Mod+S fail with `input-failed` until the entry is corrected or cancelled with Escape. Hosts compose built-in controls with their own actions through the `toolbar` and `showToolbar` props, `XlsxCommandProvider`, `useXlsxCommands`/`useXlsxCommandState`/`useXlsxCommand`, `EditorToolbar mode="commands"` (with `EditorToolbar.FormulaBar`), `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect` and `ToolbarOverflow`, inside or outside the editor. The prop-based `EditorToolbar`, `Toolbar` and `useEditorToolbar` keep working in the default legacy mode. Toolbars, shortcuts and the proposals panel share one gate: read-only mode, cell selection, merge shape, collaboration and PNG support each disable commands with a coded reason. Shortcuts dispatch from the descriptors with platform-aware labels (now including Mod+B and Mod+I), only for the editor that owns the event, and leave text undo to the cell editor. Narrow toolbars move trailing groups into a keyboard-accessible More menu with radio choices, custom size and zoom prompts and color pickers, and `ToolbarDropdown` popups follow menu or dialog semantics by their content. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases.
- 5206ccf: Add host-controlled viewing mode, change notifications, imperative save, and cell selection APIs.
- 667fae3: Host editor plugins in `XlsxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `defineXlsxPlugin` can contribute a docked panel (left, right or bottom of the grid, above the sheet tabs), an overlay on the grid, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`XlsxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `useXlsxCommand` and `useXlsxCommandState` accept those ids. Each activation receives `load`, `document-change` (the committed version after recalculation), `selection-change` (sheet, cells in their direction, chart), `mode-change`, `layout-change` and `grants-change` events, restricted clients (versioned `readCells`, `findText` and `validateEdits`, commands, granted edit batches, and `selectCells` and `scrollToCell` navigation that keeps focus unless asked), grid geometry that returns cell and range rectangles in overlay pixels for the painted frame, zoom, scroll and frozen panes, version-guarded state and `onCleanup` disposers. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with `readOnly` immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context and without the editor's formula bar binding, its keys and clicks never reach the grid, and a failing plugin is stopped and reported without affecting the editor or other plugins. Plugin shortcuts must use Mod or Alt, or a function key; built-in shortcuts win and a clashing plugin shortcut, including one the grid handles itself, is reported and not bound. The proposals panel now opens inside the grid area. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons.

### Patch Changes

- Updated dependencies [6c30f4a]
- Updated dependencies [9639a6b]
- Updated dependencies [80341ac]
- Updated dependencies [e7f4868]
- Updated dependencies [d1c6a55]
- Updated dependencies [3153c95]
- Updated dependencies [ae8c931]
- Updated dependencies [6bd3783]
- Updated dependencies [c01cc85]
- Updated dependencies [0f23444]
- Updated dependencies [21d83b3]
- Updated dependencies [21d83b3]
- Updated dependencies [91554bf]
- Updated dependencies [d1c6a55]
- Updated dependencies [8132fe0]
- Updated dependencies [f07e295]
- Updated dependencies [d1c6a55]
- Updated dependencies [d1c6a55]
- Updated dependencies [ddbfd29]
- Updated dependencies [b56efb3]
- Updated dependencies [b4db492]
- Updated dependencies [65f0ce9]
- Updated dependencies [667fae3]
- Updated dependencies [6d28c9d]
- Updated dependencies [d1c6a55]
- Updated dependencies [dfb5c82]
- Updated dependencies [d1c6a55]
- Updated dependencies [d1c6a55]
- Updated dependencies [9a6cdd5]
- Updated dependencies [adb8999]
- Updated dependencies [d1c6a55]
- Updated dependencies [6d28c9d]
- Updated dependencies [6c30f4a]
- Updated dependencies [bcc90ba]
- Updated dependencies [35f9cec]
- Updated dependencies [d1c6a55]
- Updated dependencies [c01cc85]
- Updated dependencies [d1c6a55]
- Updated dependencies [b56efb3]
- Updated dependencies [b56efb3]
  - @betteroffice/xlsx@0.3.0
  - @betteroffice/xlsx-i18n@0.3.0

## 0.2.1

### Patch Changes

- 16d33a7: Fix locale declarations for TypeScript consumers with `skipLibCheck: false` and update React editors to depend on the corrected i18n packages.
- Updated dependencies [16d33a7]
  - @betteroffice/xlsx-i18n@0.2.1
  - @betteroffice/xlsx@0.2.1

## 0.2.0

### Patch Changes

- 5069ad2: Keep accepted spreadsheet proposals undoable in collaborative sessions, preserve pending proposals through remote edits, and require a refreshed review when calculated previews change. Reject document suggestions that overlap partially tracked text. Existing public signatures and wire fields remain unchanged.
- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- Updated dependencies [5069ad2]
- Updated dependencies [93971b5]
- Updated dependencies [fb06233]
- Updated dependencies [d926fb0]
- Updated dependencies [cae162d]
- Updated dependencies [8a27bb7]
- Updated dependencies [7f062e0]
- Updated dependencies [0c5c4fc]
- Updated dependencies [5798031]
- Updated dependencies [13016f2]
- Updated dependencies [e8c4f5b]
  - @betteroffice/xlsx@0.2.0
  - @betteroffice/xlsx-i18n@0.2.0

## 0.1.0

### Minor Changes

- fe1145a: A chart on a worksheet is now a selectable object instead of a picture the click falls through. Every frame publishes each chart's id, rect, clipped hit area and whether it can be repinned, and chrome resolves a press against that frame's own regions, so the answer cannot drift from the pixels. Clicking a chart selects it and outlines it; dragging it, or nudging it with the arrow keys, slides it through the op log as one undoable edit; and the moved anchor — cell and EMU offset alike — is written back into the drawing part on save, synthesising the `colOff`/`rowOff` a drawing omitted rather than saving a move that lost half of itself. Clicking off the chart restores the cell selection, and while a chart is selected the keyboard no longer reaches the cells hidden behind it.

  A chart the renderer could not draw is selectable too: it degrades to a placeholder but still occupies its space, so it stays an object that can be picked up and moved out of the way.

  Two limits worth stating. A chart pinned by an absolute anchor can be selected but not moved: its position lives in attributes the writer cannot rewrite, and the frame reports this as `movable: false` so the UI never offers the drag. And moving a chart is a standalone-session edit — chart state syncs as one blob per sheet, so a collaborative session refuses it exactly as it refuses freeze panes and hyperlinks.

  Minor rather than patch: `DisplayList.charts` changes its element contract. The elements gain `id`, `rect`, `clip` and `movable` beside `placeholder`, and lose `Eq` on the Rust side, so anything that _constructs_ one must be updated — `ChartA11yAttrs` survives only as an alias for readers. `Op::SetChartAnchor` is a new variant and breaks exhaustive matches on `Op`.

### Patch Changes

- 148ba02: A workbook snapshot persisted by the previous release opens again. A replica bootstraps the workbook it opened into a document whose client ID is the head of the base fingerprint, and that fingerprint hashes the collaboration schema version — so raising the version for charts gave every workbook a different bootstrap identity. A snapshot an earlier release wrote no longer deduplicated against the one this build seeds: the two bases doubled up, one was tombstoned by client ID, and restoring reported that the shared workbook structure had changed or silently handed back the pristine file.

  A replica that has not been edited yet now takes a whole snapshot as its state and upgrades it in place, rather than merging it against a bootstrap it can never agree with. Where the two bootstraps do agree the snapshot and the merge describe the same document, so this is never the worse answer. The upgraded state, not the snapshot, is what peers are told about: the upgrade writes new structs, and an incremental update that later builds on them would sit unintegrated forever on a peer that never received them. What the frozen structure describes — sheet order and names, merges, freeze panes, hyperlinks and charts — must still match, disregarding the shared-type identities a replaced bootstrap changes by construction. A snapshot that fails that, or a whole document this build cannot read, is now an error rather than a silent no-op.

  A charted workbook pairs with a pre-chart snapshot again. Such a snapshot carries no chart state to disagree about — charts come from the file the replica opened, keyed to the sheet they were parsed from — so refusing the pairing only made charted workbooks the ones that could never be restored.

  Workbooks with a hidden row or column restore too. This release began modelling those as a zero dimension where earlier ones recorded nothing at all, and both dimension maps are fingerprinted, so such a workbook could not be recognised as the base its own snapshot had started from. The dimensions an earlier release would have stored are now read from the source sheet alongside the current ones and accepted as a legacy fingerprint, and restoring puts the hidden dimensions back rather than letting the row silently unhide.

  Each feature is now pinned to the schema that introduced it rather than to whichever schema is current, so the next version bump cannot reclassify the newest schema as predating charts and manufacture this same failure again.

- Updated dependencies [692f2c7]
- Updated dependencies [ab39d50]
- Updated dependencies [56fde13]
- Updated dependencies [0f1ae6b]
- Updated dependencies [fe1145a]
- Updated dependencies [d143a82]
- Updated dependencies [5989039]
- Updated dependencies [64eecea]
- Updated dependencies [a7b8062]
- Updated dependencies [623ee21]
- Updated dependencies [36c87cf]
- Updated dependencies [f5d1b03]
- Updated dependencies [9534169]
- Updated dependencies [148ba02]
  - @betteroffice/xlsx@0.1.0
  - @betteroffice/xlsx-i18n@0.1.0

## 0.0.8

### Patch Changes

- 4e04087: Formulas referencing defined names now resolve correctly, frozen panes render, and hyperlinks survive the round trip. The collaboration schema advances to version 5 and upgrades version 3 and 4 snapshots when read, so a client on this release cannot share a collaboration room with an older one: upgrade every peer together.
- 0d3baa1: Collaborative presence: remote collaborators' cell and range selections render as colored outlines with name flags, plus toolbar avatar chips; worksheets expose stable collaborative ids so presence survives sheet renames.
- Updated dependencies [4e04087]
- Updated dependencies [47c37b0]
- Updated dependencies [0d3baa1]
  - @betteroffice/xlsx@0.0.8
  - @betteroffice/xlsx-i18n@0.0.8

## 0.0.7

### Patch Changes

- 793b761: Render pending proposals as Word-style tracked changes: struck-through old
  values with a red run highlight, new values in green with a dashed underline
  and green run highlight, laid out side by side or new-over-old and following
  cell alignment. Proposal staging recalculates the formula graph and ghosts
  downstream dependents whose computed values change, proposal edits can carry
  a number format, and no-op proposals render unmarked.
- c6ad184: Add a Google Sheets-style toolbar to the XLSX editor backed by new engine
  APIs for range styling, number formats, selection-format aggregation, format
  painting, merge queries, and history state. Formatting is fully collaborative
  through a content-addressed style catalog (collaboration schema v3; v2 state
  does not migrate). Merging replaces intersecting ranges like Excel, parsing
  repairs overlapping merges in third-party files, and display-list font fields
  now serialize correctly so styled text renders with its real font, size, and
  weight.
- Updated dependencies [793b761]
- Updated dependencies [c6ad184]
- Updated dependencies [793b761]
  - @betteroffice/xlsx@0.0.7
  - @betteroffice/xlsx-i18n@0.0.7

## 0.0.6

### Patch Changes

- a34e721: Add deterministic Yrs replicas, bounded and validated sync-v1 exchange, a
  transport-agnostic npm collaboration provider, and React peer-update repainting.
  Collaborative sessions support nonstructural cell and dimension edits; inverse-op
  undo and redo remain disabled until a Yrs-aware undo manager can preserve
  concurrent edits.
- 69d62f1: Refine the XLSX and PPTX editor toolbars with compact DOCX-style control rails,
  grouped icon actions, and responsive value fields.
- Updated dependencies [a34e721]
  - @betteroffice/xlsx@0.0.6
  - @betteroffice/xlsx-i18n@0.0.6

## 0.0.5

### Patch Changes

- Updated dependencies [e8678aa]
  - @betteroffice/xlsx@0.0.5

## 0.0.4

### Patch Changes

- 6a1ab98: Publish the spreadsheet packages as ESM-only and load the WebAssembly core as a separate asset.
- Updated dependencies [6a1ab98]
  - @betteroffice/xlsx@0.0.4

## 0.0.3

### Patch Changes

- 68d15b8: Fix `@betteroffice/xlsx-react` so its dependency on `@betteroffice/xlsx` resolves to the matching published version.
- Updated dependencies [68d15b8]
  - @betteroffice/xlsx@0.0.3
