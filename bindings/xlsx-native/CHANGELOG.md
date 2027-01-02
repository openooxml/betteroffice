# @betteroffice/xlsx-native

## 0.9.0

### Minor Changes

- 1f39e6f: PDFs of presentations and workbooks and PNGs of sheets include photos of 48 megapixels and more; PNGs and PDFs of documents and PNGs of slides include progressive 48-megapixel photos. Sheet PNGs report pictures left out: `onDiagnostic`, `skipped_images`. **Breaking:** Rust's workbook `RenderedPng` gains a field.
- e0f7bab: **New:** Copy and paste inside a workbook keeps formats and merged cells. The new `applyEdits` step `copyRange` copies a range, also to another sheet; `expect.sourceInputs` states what its source must still show. **Breaking:** `expect.cells` is optional, and Rust's `StepGuard` gains `source_inputs`.
- 402deef: **New:** Add, change and remove data validation with `addDataValidation` and `removeDataValidation`: lists, number, date, time and text length limits, custom formulas and messages. `dataValidations` and `readDataValidations` list a sheet's rules.
- 833a9fd: Worksheets show text boxes, shapes, lines, equations, check boxes, option buttons, box and whisker charts and pictures placed in cells. `SheetPicture` in `xlsx-model` now holds a `PictureContent`; `media()` returns the image part.
- bb12cd0: **New:** The async `XlsxEditor` accepts `formulaLocale` to type and show formulas in another language, starting with Dutch (`nl`); files keep English. `localizeFormula` and `delocalizeFormula` (Rust, Python: `localize_formula`, `delocalize_formula`) translate formulas. **Breaking:** Rust's `FormatConventions` gains `formula_locale`.
- d98a5b6: Adds built-in `exportPdf` on native workbook handles to return PDF bytes, page locations and warnings. Hidden sheets are skipped by default and included with `includeHidden`.
- e8aaf2d: A frame lists the images on its sheet in `pictures`, each with its ID, alternative text and place. `order` on them and on the charts says which one lies on top.
- f0f3c58: Rows inserted into a table take the formulas of its columns when the rows around them hold the same one.
- c251ebc: `addPicture`, `movePicture`, `resizePicture` and `removePicture` edit the pictures on a sheet, `pictures` lists them.

### Patch Changes

- 1c01768: Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
- a3414dd: Line, scatter, radar and area charts of a workbook show an empty cell the way the file says: as a gap, joined over, or as zero; a line passes over `#N/A`. **Breaking:** Rust's `ChartSpace`, `ChartSeries`, `PlotChart` and `PlotSeries` gain fields.
- 3bfc577: Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
- 1669ff7: Printed Excel pages and PDF exports give columns without a width of their own the default width that the sheet sets in `baseColWidth`.
- c4a3dac: PNG and PDF exports in Rust, Python and Node draw 'Segoe UI', 'Segoe UI Light', 'Segoe UI Semilight' and 'Segoe UI Semibold' each in its own weight when one workbook uses several of them.
- 3edf15b: Find and replace in a workbook finds a Greek word in capitals and in small letters also where it ends in sigma.
- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.
- 4cb7e36: `OR`, `AND` and `XOR` check every value of a list, as in `OR(A1={"x","y"})` and `OR(ISNUMBER(SEARCH({"north","south"},A1)))`; `INDEX` picks from a list inside any call. `SEARCH`, `LOWER`, `PROPER`, `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` treat a Greek sigma as Excel does.
- a555faa: PNGs of documents, slides and sheets show pages with many photos of 12 megapixels, and in documents and slides photos of 108 and 200 megapixels.
- f445bc5: Arabic and Persian text in PDF exports can now be copied and searched in its reading order in Chrome and other viewers.
- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- aa9a613: Excel workbooks whose main part has another name open, also beside a workbook that nothing links. An edited workbook is saved with the names Excel uses.
- 7313eed: `AGGREGATE` calculates functions 18 and 19, `PERCENTILE.EXC` and `QUARTILE.EXC`. They gave `#VALUE!` before. A missing or surplus argument of functions 14 to 19 is `#VALUE!` with every option, and so is an error as the percentile or quartile.
- 888eff1: `PRICE`, `YIELD`, `DURATION`, `MDURATION`, `ODDLPRICE` and `ODDLYIELD` give Excel's values on the actual/360 and actual/365 day counts (basis 2 and 3). `PRICE` takes simple interest when one coupon is left, as Excel does.
- 5062bbb: Editing a sheet with a color scale over many rows is faster.
- df92864: A chart follows its cells after one between two others was cleared. Before, it kept the values stored in the file.
- fc05ac2: Going back to a checkpoint of a workbook in Rust keeps the colors of its tables and paints conditional fills as before.
- 7bf0145: `=`, `<>`, `<`, `<=`, `>` and `>=` compare two numbers at fifteen significant digits, as Excel does: `=0.1*3=0.3` is `TRUE`.
- 1c0f1c3: Conditions in `COUNTIF`, `SUMIF` and their relatives find the cells Excel finds: `TRUE` is not 1, `">0"` counts numbers only, `""` also finds an empty text from a formula, and dates such as `">=7/31/2023"` are read.
- 0f21817: `COUNTIF`, `SUMIF`, the `...IFS` and the database functions read Dutch conditions such as `">0,5"`, `"WAAR"` and `">31-7-2023"` in workbooks saved by a Dutch Excel, and with `formulaLocale="nl"`.
- 875cda3: `HOUR`, `TEXT` and other functions read the time of a date written as text, such as `7/18/2011 7:45`; `TIME` takes whole parts, a time below 0 is `#NUM!`, and `DATEDIF` with `"yd"` counts as Excel does.
- 888eff1: `DDB`, and `VDB` from the start of a period on, give the last digits Excel stores: `=VDB(24000,3000,10,1,2)` is 3840.
- f5c9292: As soon as a filter is on, that of the sheet or of a table, totals such as `SUBTOTAL(9,Sales[Amount])` leave out every hidden row of the sheet, as in Excel. In Rust `Table` says whether it is filtered.
- 0f324ec: `FORMULATEXT` shows a formula as you type it, without the prefixes a file stores, and `MONTH("January"&0)` is 1, as in Excel.
- 1c0f1c3: `GCD` and `LCM` read numbers and dates written as text in cells, and `LCM(4,E1)` with a blank E1 is 4, as in Excel.
- 295cfb6: People can work together in a workbook with hundreds of thousands of filled cells.
- 888eff1: `DB` gives the last digits Excel stores.
- 78b2fed: A formula whose range begins or ends in a name of its own `LET` or `LAMBDA`, such as `=LET(last,B2,SUM(A1:last))`, is read when it is typed.
- b25fd0a: Text boxes linked to a cell and pictures of a range follow their cells when rows and columns are inserted or deleted and when a sheet is renamed. A link whose cells are deleted becomes `#REF!`.
- 5520a20: Rows and columns can be inserted and deleted, and cells moved, in a workbook whose formulas read another workbook without quotes, such as `[1]Budget!A1`. The link stays as it is written.
- cdcdb36: Bold text in a sheet has its full weight in PNG and PDF exports at every size, also where its font has no bold face.
- 158dad4: Markdown exports of a workbook show a line break inside a cell as `<br>`, like those of Word and PowerPoint, instead of a space, except at the end of a cell.
- e50eaba: Handing over a workbook's state is refused when inserted or deleted rows or columns have moved or resized a table a formula calculates with: save the file and share that. In Rust, use `try_encode_state_as_update_v1`, which returns this error; `encode_state_as_update_v1` panics.
- cea1f7f: A text that spells a fraction or a time too large for a number is no number in a formula: it gives `#VALUE!`.
- 39363ef: `(-8)^(1/3)` and `POWER(-8,1/3)` are -2, `HYPGEOM.DIST` answers for a number of successes that cannot occur, and `TEXT(-0.001,"0.00")` is `0.00`, as in Excel.
- 1c0f1c3: An argument left out of `AVERAGE`, `MIN`, `COUNT`, `MEDIAN`, `STDEV` and similar functions counts as 0, as in Excel: `AVERAGE(1,)` is 0.5.
- 47d0c73: Large workbooks open faster, because the cells of a sheet are read only once.
- 491563e: Large workbooks open faster, most of all when a sheet has a filter.
- 02d9f6c: Workbooks open faster, because ordinary rows of a sheet are read in a quicker way.
- d2a6ee7: Large workbooks with conditional formatting or a filter open faster.
- e9de1cc: Large workbooks without conditional formatting open faster.
- 49a4f74: Formulas read a text with many percent signs, such as `5%%`, in one pass. The results stay the same.
- 703a3d0: A JPEG photo inserted through the engine stands upright in the sheet and in the saved file, as the camera noted it. A width or height given for it is that of the upright photo. A lying box given for a standing photo is exchanged.
- 2a3c42e: After undo, or when a workbook is recovered, cells show the pictures they had, and the saved file holds the pictures the screen shows. Undo also brings back formatting inside a cell's text.
- 030525c: In a workbook that is not shared, a cell that holds a picture keeps it in the saved file when the cell is formatted.
- 2a3c42e: A cut, a move by program and a sort of the agents leave cells with a picture where they are and say so. `CellEdit.isPicture` tells which cells hold one.
- f7407ee: `printDisplayList` now includes conditional fills, font colours, bold and italic by default, except on sheets set to print in black and white or draft mode.
- eda1ecc: A workbook whose structure is locked keeps its sheets: adding, deleting, moving and renaming them is refused with a message, for people and for programs. An agent's `applyEdits` batch can write through the lock with `protectedSheets: "allow"`.
- aa135ba: PNG and PDF exports of worksheets set Hebrew and Arabic words in reading order, also inside an English cell and beside numbers.
- a22cb9d: Cells that begin with Hebrew or Arabic stand at the right and read from right to left, on the sheet and in PNG and PDF, and a cell's reading order is followed. The display list names what a cell sets itself: `readingOrder`, `explicitAlign`.
- 413fd7b: Pictures that are mirrored or turned by 90, 180 or 270 degrees can be resized in a sheet.
- 914fe48: Rows and columns can be inserted and deleted above a picture or shape set to "Don't move or size with cells". It stays on its cells, as a chart with that setting does.
- ca47de2: Rows and columns can be inserted and deleted on a sheet with form controls such as check boxes, buttons, drop-downs, lists and scroll bars. The controls move with their cells, and their linked cells and lists follow.
- dcabfa7: A conditional format or a data validation on several areas reads its formula from the top left corner around all of them, in whatever order the file lists the areas.
- 15e96b9: Saving an edited workbook is faster, above all with many rows.
- c178184: Freezing fewer rows or columns than before, or none, no longer leaves selections of panes that are gone in the saved file. Excel reported such a file as damaged.
- d810ce1: Cells with Hebrew or Arabic text show the bold, colored and resized words in it, on the screen, in PNG and in PDF. A text run of the display list carries the level of its writing direction in `bidiLevel`.
- e50eaba: Tables follow rows and columns inserted or deleted around them, and rows changed inside them. An edit that would add or remove a table column, its header or its last row is refused with a message.
- 625c4c3: Pictures that were turned or mirrored in Excel are drawn that way, in the editor and in PNG and PDF exports. In Rust, `PictureContent::Image` and `DrawCmd::Image` have a `turn`.
- ceb1978: An error typed or pasted into a cell, such as `#N/A` or `#REF!`, is that error and no longer a text. An apostrophe in front keeps it a text.
- 58dddbc: Undo and redo now restore values and formulas even when an array formula has filled their cells in the meantime.
- 402e049: Updates of a shared workbook that arrive before an earlier one are taken in together once it has come.
- 1c0f1c3: `INT`, `TRUNC`, `ROUNDDOWN` and `ROUNDUP` take a calculated number at fifteen digits before they cut it, as Excel does. The minutes from 7:45 to 8:34, `INT((B1-A1)*1440)`, are 49.
- 1c0f1c3: `WORKDAY` from a Saturday or Sunday ends on a working day, also after whole weeks, and `WORKDAY` and `NETWORKDAYS` read holidays written as text.
- 39363ef: `VLOOKUP`, `HLOOKUP` and `XMATCH` search a table written as a list in braces, as in `VLOOKUP(2,{1,"a";2,"b"},2,FALSE)`.
- Updated dependencies [d4cd98a]
- Updated dependencies [4ccbf86]
  - @betteroffice/fonts@0.7.0
  - @betteroffice/fonts-cjk@0.7.0
  - @betteroffice/fonts-intl@0.7.0
  - @betteroffice/fonts-latin@0.7.0

## 0.8.1

### Patch Changes

- a5105d9: Text with mixed formatting in one cell looks the same again when deleting it is undone. Before, the bold or colored parts came back plain on the page.
- 26599e8: Formulas that Google Sheets exports as `IFERROR(__xludf.DUMMYFUNCTION("..."), value)` give that value, as in Excel, when it is a number, a text or a logical. Formulas that read such a cell recalculate after an edit instead of keeping their old value.
- 26599e8: `MATCH`, `VLOOKUP` and `HLOOKUP` with a blank lookup value look for the number 0, as Excel does. Before, they also stopped at `FALSE` and at an empty text.
- 26599e8: `MMULT`, `SERIESSUM` and `INDEX` read a whole array constant like `{1,2;3,4}` when the call is the whole formula of an ordinary cell and its other arguments are numbers or cells. `INDEX` needs a row and a column if the constant has several of both.
- 32602b1: CONVERT reads `pica` as 1/6 inch, as Excel does. `Pica` stays 1/72 inch, and its other name, `Picapt`, works too.
- 26599e8: `FLOOR` with a step of 0 is `#DIV/0!`, as in Excel. Before, it was 0. `FLOOR(0,0)` stays 0.
- 9890ed8: `SUBTOTAL` 101 to 111 and `AGGREGATE` with options 1, 3, 5 and 7 leave out hidden rows, as Excel does. `SUBTOTAL` 1 to 11 leaves out rows the sheet's own filter hides. Rows hidden by a table's filter still count there.
- 26599e8: `INDEX` over a single row or column takes 0 or nothing for the other index, so `INDEX(B3:D3,,2)` gives the second value. Before, it was `#REF!`. A negative index gives `#VALUE!`, as in Excel.
- 092d63e: Inserting or deleting rows and columns, and moving a range, keep an argument left out of a formula: OFFSET(A1,,2) no longer turns into OFFSET(A2,"",2), which shows #VALUE!.
- 26599e8: `*` and `?` work as wildcards, with `~` to look for the character itself, in `MATCH`, `VLOOKUP` and `HLOOKUP` with exact matching, in `XMATCH` with match mode 2, and in `SEARCH`. `VLOOKUP` gives `#VALUE!` for a text of more than 255 characters, as Excel does.
- 26599e8: `SUMIF`, `SUMIFS`, `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS` and `MINIFS` pass on an error in a cell that matches, as Excel does. A criterion such as `"#N/A"` or `"<>#N/A"` picks or skips that error; `COUNTIF` counts it.
- 26599e8: `MMULT` gives `#VALUE!` for a cell that is blank or holds a text or a logical value, as in Excel. Before, an array formula read it as a number. `SERIESSUM` refuses a logical value, and 0 to the power of 0 in it is `#NUM!`.
- 7f2cc82: Formulas that name a defined name of their own workbook as `[0]!Name` are now calculated and follow an edit, instead of keeping the saved result.
- 26599e8: `ROW`, `COLUMN`, `ROWS` and `COLUMNS` over a defined name that calculates its place, such as `INDEX(Data!$A$1:$A$5,Data!$B$1)`, now follow a change to the cells that place depends on.
- 983d7f0: `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `FLOOR`, `CEILING` and, in rare cases, `CEILING.MATH`, `FLOOR.MATH`, `CEILING.PRECISE`, `FLOOR.PRECISE` and `ISO.CEILING` no longer change amounts that need no rounding. Before, `ROUNDDOWN(19.99,2)` was 19.98 and `ROUNDUP(1.1,2)` was 1.11.
- 93148ed: Saving keeps a dynamic array formula dynamic when its result changes or its references move. An error value the editor does not calculate, such as `#FIELD!`, stays an error when its cell is formatted or rows and columns are inserted or deleted.
- 26599e8: `0^0` and `POWER(0,0)` are now `#NUM!`, as in Excel. Before, they were 1. A negative power that is too large, such as `0^-1` or `0.1^-400`, is `#DIV/0!` instead of `#NUM!`.
- Updated dependencies [90d5fe4]
  - @betteroffice/fonts@0.6.2
  - @betteroffice/fonts-cjk@0.6.2
  - @betteroffice/fonts-intl@0.6.2
  - @betteroffice/fonts-latin@0.6.2

## 0.8.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- fe9f7d6: **Breaking:** `XlsxEditOperation` and `XlsxEditStep` gain `addTable`, so handle the new `op` in exhaustive switches.
- 7365f66: `applyEdits` takes an `addTable` step that turns a range into an Excel table with a header row, optional totals row and built-in style. Breaking: the Rust `Table` struct gains a `created` field.
- 0a022fa: Conditional color scales with two or three colors are painted, unless a stop reads a formula. A scale that an inserted or deleted row or column moves is hidden until the edit is undone.
- dabf378: Add `blockMarkers`, on by default, to the Markdown options of Excel exports (`block_markers` in Rust and in Python's `render_xlsx_markdown`); `false` omits the numbered comments and leaves `anchors` empty. Rust literals listing every field of `XlsxMarkdownOptions` must add `block_markers`.
- dabf378: Excel Markdown exports now share grid positions and bytes across sheets by default and keep whole rows. The smaller supplied `maxBytes` limits the UTF-8 bytes of the returned Markdown.
- 2a35bca: Excel exports now show text in symbol fonts as the characters a reader sees, in `displayText` and in Markdown. Edit guards accept both those characters and the stored formatted text.

### Patch Changes

- 2ab98a4: Font preflight reuses the folded family-and-style key from the previous run instead of allocating a new String for every run.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
- 05000e6: Without Aptos Narrow installed, its text is drawn with a narrow font in Word documents, most pictures of sheets and the WOPI app; the sheet editor needs `remoteFonts: 'off'`. In those documents and pictures, signs the narrow font lacks still come from Liberation Sans.
- 2929668: Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
- e40d305: xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
  instead of copying every event into an owned one, removing a per-event
  allocation on the parse and sanitize paths.
- 102981d: Reading a package now sizes each part's first buffer from its declared size, capped at the part's compressed bytes, so stored parts are read in one allocation and deflated parts regrow fewer times.
- 7a143e5: XLOOKUP over ranges honours its match mode (next smaller, next larger, wildcard) and its search mode (last match first), and gives #N/A when nothing is found and the fourth argument is left out. Ranges of different shape give #VALUE!.
- df98ebd: Typed amounts with both brackets and a sign after the dollar sign, such as "($-5)", stay text instead of becoming the positive number 5.
- 3cf7f8f: Recalculating workbooks with many formulas is faster.
- 725d7d1: Reading cells on a chart sheet returns empty cells instead of an error.
- 3a6aae5: The fill colour of a new conditional formatting rule is saved as the background colour, the form Excel itself writes.
- df98ebd: Cells with the built-in minutes, seconds and tenths format show `30:12.5`, as Excel does.
- dabf378: Before any edits or recalculation, structured XLSX export now reports `formulaResult` as `"missing"` instead of `"unverified"` for formulas with an empty numeric `<v>` and emits the `formula-result-missing` diagnostic.
- ce80d6b: Large workbooks recalculate faster after edits to cells that feed many formulas.
- 9b5d2fa: Excel charts with no cached or literal data now draw series from local worksheet ranges. Saving leaves these charts free of generated points.
- b504e82: `VALUE`, arithmetic and numeric function arguments now read amounts such as "+1,234.56" stored as text. Functions such as `ROUND`, `YEAR` and `DAYS` no longer interpret amounts such as "1,001.50" as dates.
- 00d0e63: Workbooks whose cells store ISO 8601 dates (`t="d"`) open: dates and times become numbers, unreadable ones text. Saving other edits keeps these dates.
- dabf378: The Markdown export of a workbook shows the formula, as inline code, in a cell whose formula has no stored or calculated result, instead of an empty cell. A formula whose result is empty text still gives an empty cell.
- f7d94ea: Deleting the first or last rows or columns of a merged range now keeps the remaining cells merged when at least two cells remain.
- e529c3a: Fix a crash when exporting a sheet with text in a very large merged range to PNG.
- 4aea5ac: Fix workbooks that lost all their text when saved after an edit because the file spells a part name, such as `xl/SharedStrings.xml`, with other capitals than the places that refer to it.
- 426c1e0: Cells with phonetic (furigana) text now read as their base text in formulas, lookups, search and the grid; the phonetic runs are kept on save. A collaborative snapshot of such a workbook from an earlier version is refused with an error; reopen the file.
- a147b43: Deleting rows or columns that would leave a picture or shape without height or width is now refused instead of making it disappear. The editor's alert now names charts, pictures and shapes as what can be in the way.
- 3f3c020: Sheets with styled rows or columns render faster.
- fb4fc9b: Sheets with long labels next to formatted numbers draw and scroll faster.
- df98ebd: The first fill colour added to a workbook without fills is stored after the `none` and `gray125` entries, as Excel writes them.
- 9aaa8f1: Workbooks whose rows carry no number, as some exporters write them, open with every row in its place. Before, each of them was read as the first row, so cells or heights could replace each other.
- 44b0d79: Merged worksheet cells stay painted with their own fill, borders and text when their top-left cell scrolls out of view, also in frozen rows and columns. A conditional format on that cell shows again once it is back in view.
- 056a637: Edits that change many cells recalculate faster when many formulas read the same large range.
- 056a637: Editing a cell that thousands of formulas filling several cells depend on recalculates faster.
- 056a637: Recalculating a sheet where thousands of formulas each read a range filled by many other formulas takes less time and much less memory.
- df98ebd: Dates typed with `/` into cells that show a weekday and the month before the day, like `Sunday, February 1, 2026`, are read month first: `2/1/2026` is stored as 1 February, not 2 January, and `31/1/2026` stays text.
- 13b9063: Removing the active sheet through `applyOps` now activates the next visible sheet, as `applyEdits` does, and undo makes the removed sheet active again. Removing a sheet, or redoing the removal, no longer activates a hidden sheet while a visible one exists.
- Updated dependencies [05000e6]
  - @betteroffice/fonts@0.6.1
  - @betteroffice/fonts-cjk@0.6.1
  - @betteroffice/fonts-intl@0.6.1
  - @betteroffice/fonts-latin@0.6.1

## 0.7.1

### Patch Changes

- 1f9e08c: Charts now follow their data after row and column insertions, deletions, and sheet renames.

## 0.7.0

### Minor Changes

- fa0b02d: `readCells` returns each cell’s editable `input` when you opt in with `include: ["input"]`. Rust code constructing `CellRead` or `ReadRequest` with struct literals must set the new `input` or `include` field, respectively.

  **Breaking:** In `betteroffice-xlsx`, add `include: vec![]` to `ReadRequest` and `input: None` to `CellRead` literals.

### Patch Changes

- 305d381: A font picked for Chinese, Japanese or Korean text in a document now stays after saving and reopening in Word, and Latin text keeps its East Asian font. Spreadsheet cells given a font no longer follow the theme font in Excel.
- 926fbd3: `fontPreflight` and `preloadPreflightWasm` are no longer marked experimental.
- 8475b31: The Linux GNU binaries load again on glibc 2.17 and newer on both supported architectures.
- a42798b: Documents saved on Windows are now byte-identical to the same documents saved on Linux and macOS. Saved content does not change.
- 5abf26b: Workbooks with tens of thousands of merged ranges open and save without comparing every range with every other one.
- 9e2c03b: On the native engine, `renderPng` now draws WOFF2 faces passed in `fonts`, within the same size limits, and `decodeFontFace` accepts `'woff2'`. A WOFF2 face that cannot be decoded still fails with `font-unavailable`.
- e8d543a: Spreadsheet PNG export now reports `unsupported font face codec: woff2` when it selects a supplied WOFF2 face for native rendering.
- 372e1e3: Printed sheets keep their stored row heights when the default row height is below the font's natural height, so they paginate closer to Excel.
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

- cf72bb4: The native packages now export the full `@betteroffice/docx`, `@betteroffice/xlsx` and `@betteroffice/pptx` APIs as ES modules, and `require()` of them needs Node 20.19 or 22.12: `engines` now says so. `@betteroffice/agents`, which depends on them, requires Node 22.12.
- f1e7906: Adds experimental `fontPreflight` and `preloadPreflightWasm` for the active slide and the opening sheet, without opening the editing engine. DOCX `fontPreflight` answers now follow the engine for notes, the main part, numbering, theme script fonts, style defaults and table columns.
- 702b174: The calculation engine now evaluates RATE, IRR, MIRR, XNPV, XIRR, IPMT, PPMT, CUMIPMT, CUMPRINC, ISPMT, DB, DDB, VDB, SLN, SYD, EFFECT, NOMINAL, PDURATION, RRI, FVSCHEDULE, DOLLARDE, DOLLARFR and CELL. RATE follows Excel's own iteration, so results match Excel's saved values.
- dac1245: The calculation engine now evaluates GAMMA, GAMMALN and the gamma, beta, normal, lognormal, chi-square, t and F distribution functions with their inverses and compatibility names, ERF and ERFC, PHI, GAUSS, CHISQ.TEST, T.TEST, F.TEST and the CONFIDENCE functions.
- 317d85c: The calculation engine now evaluates Excel's database functions DAVERAGE, DCOUNT, DCOUNTA, DGET, DMAX, DMIN, DPRODUCT, DSTDEV, DSTDEVP, DSUM, DVAR and DVARP, including OR rows, repeated columns, wildcards and computed criteria.
- f92d560: The calculation engine now evaluates the binomial, negative binomial, hypergeometric, Poisson, exponential and Weibull distribution functions, FISHER, STANDARDIZE, PERMUT, PEARSON, STEYX, SKEW.P, the A-variance functions, the exclusive percentile and rank functions, MODE.MULT, PROB, Z.TEST, GROWTH and LOGEST.
- c06b68d: The calculation engine now evaluates Excel's engineering functions: base conversions (BIN2DEC through OCT2HEX), the BIT functions, DELTA, GESTEP, COMPLEX, every IM complex-number function and the four Bessel functions. Complex results are written as Excel writes them.
- 451d540: The calculation engine now evaluates GROUPBY, PIVOTBY, TRIMRANGE and EUROCONVERT, with function names such as SUM as arguments. PRODUCT of a block without numbers returns 0 and ARRAYTOTEXT keeps 15 significant digits. GETPIVOTDATA, FORECAST.ETS and two GROUPBY/PIVOTBY function layouts keep Excel's saved values.
- 74407d2: The calculation engine now evaluates more information and text functions: ERROR.TYPE, INFO, ISFORMULA, ISNONTEXT, ISOMITTED, ISREF, SHEET, SHEETS, TYPE, UNICHAR, UNICODE, DOLLAR, VALUETOTEXT, ARRAYTOTEXT, ASC, JIS, DBCS, BAHTTEXT, PHONETIC, ENCODEURL and the byte-count text functions such as LENB.
- e5bb91a: The calculation engine now evaluates 33 more math and trig functions, including the hyperbolic and reciprocal trig functions, ROMAN, ARABIC, BASE, DECIMAL, CEILING.MATH, FLOOR.MATH, MDETERM, MINVERSE, MUNIT, RANDARRAY, the SUMX2 family, PERCENTOF and DAYS360.
- 2dbf721: The calculation engine now evaluates Excel's securities functions: the COUP functions, ACCRINT, ACCRINTM, PRICE, YIELD and their discount and at-maturity variants, DISC, INTRATE, RECEIVED, DURATION, MDURATION, the TBILL functions, the odd-period functions and AMORDEGRC and AMORLINC.
- 57a2246: Selecting a chart now shows eight resize handles. Dragging one resizes a grid-anchored, two-cell chart and commits the new size in a single undo step. Pinned and one-cell charts remain non-resizable.
- 4955aa3: Conditional formats are decided once per edit, at most 10 ms a frame after rule compilation and range statistics, so frames can run over. Rule formula names parse once per frame. Display lists gain `conditionalPending`, cells left undecided; the editor asks for frames until 0.
- 0d9427d: A number format a workbook declares for a built-in id is shown as declared, as in Excel. Shared states of a workbook that declares such an id use schema version 8, which clients on an older version do not open; all other workbooks are unchanged.
- 4520944: Adds `install_panic_hook`, matching the WebAssembly engine. The package installs it on load, so on macOS and Linux a Rust panic writes one `[xlsx-native] panic:` line to stderr, then Rust's default report. The thrown error is unchanged; calling it again does nothing.
- 3adc24b: `renderPng` draws in the native engine through the new raw `renderPngTarget(targetJson, optionsJson)`, which honours scale and maxWidth and maxHeight for viewports and ranges. The raw `renderPng(viewportJson)` and `renderRangePng(args)` are removed.
- 7a91087: Now exposes exactly the `@betteroffice/xlsx` API (same entry points, exports and types) on the native engine for Node.js, Bun and Deno; pick the engine by import. The `browser` condition throws. The `openWorkbook(Buffer)`/`Workbook` facade is removed.
- ed7c58f: Adds the `openWorkbook` option `recalculate: 'stale'`, which shows the formula results a file cached and recalculates only when a formula has none or `calcPr` requests it. Defaults to `'all'`.
- 83d0750: Listed spreadsheet proposals now name their moved cells in `staleTargets` (`stale_targets` in Python), so hosts can warn before accepting. Python also gains `list_proposals()`, an alias of `proposals()`.
- e76f70d: Editors and direct writes now refuse locked cells, formats and chart moves and resizes on protected sheets by default, like Excel. Direct writes accept opt-in `protectedSheets: "allow"` (Python `protected_sheets="allow"`), which writes through and keeps the protection.
- d83fa7a: Renaming a sheet also rewrites data-validation, extension conditional-format and sparkline formulas that reference it, as Excel does; a rename they cannot follow is refused. Adds save-warning code `unrewritable-formula`.
- 2c28650: After `WorkbookHandle.recalculate()`, saved files carry the recalculated values; formulas the engine cannot evaluate keep the result the file stored. A save without edits, showing the stored active sheet, does not write the recalculation at open; applying a collaborative update counts as an edit.
- 0852138: Adds `saveWithWarnings()` (`save_with_warnings()` in Python): the saved bytes plus `{ code, part, element?, sheet?, message }` for each part a save kept as the file wrote it. Plain `save()` reports them as Node or Python warnings; ordinary saves carry none.
- f0ec30f: Tables stay on their own sheets when a sheet is inserted or deleted, so structured references keep reading the right cells; deleting a sheet drops its tables and turns references to them into `#REF!`. Undo restores them via a new internal `setTables` op.
- c1525f7: Formulas using functions that cannot be computed offline (CUBE functions, WEBSERVICE, RTD, STOCKHISTORY, IMAGE, add-in calls and similar), and formulas reading them, keep the value Excel saved, even inside IFERROR, and the calculation report lists them as `unevaluatedCells` in JS and `unevaluated` in Python.
- 4870194: Breaking: `DrawCmd` gains `Image`, `build_display_list_with_geometry` and `build_print_display_list_with_charts` take pictures, and `WorkbookHandle` requires `mediaBytes`. Screen and print display lists carry worksheet pictures, drawn by the native PNG export and by `paintDisplayList` given `resolveImage`; the JavaScript PNG export, bundled editor and viewer do not paint them yet.

### Patch Changes

- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- ad45f86: Adds opt-in `decodeFontFace` for packed fonts. Format package roots return a promise of `font` and optional `payload` ArrayBuffers; native bindings return byte arrays synchronously. Invalid options and decode errors reject or throw without retrying another decoder.
- b8395eb: `fontPackDiagnostics()` names installed font add-ons that cannot be used (another release, missing files, unreadable manifest). Native packages also warn once per pack with code `BETTEROFFICE_FONT_PACK`. Exports keep substituting those faces.
- b0d5d34: The native xlsx engine has the same 4 GiB memory budget per thread as the WebAssembly engine. A call past the budget fails the worker session with the typed out-of-memory error, and a failed workbook handle refuses later calls except dispose().
- 1af9969: Adds prebuilt binaries for musl Linux on x64 and arm64, such as Alpine, and for Windows on arm64.
- ec04baa: The native packages require Node.js 20.16+ or 22.3+, which they need to read installed font packs from disk.
- 7f439b2: The native packages and each of their platform packages now ship the project's `LICENSE` file in the tarball, as the WebAssembly packages do. They declared Apache-2.0 without carrying the text.
- 681b02e: A Rust panic in a native engine now fails its session as a trap, as on WebAssembly, instead of aborting the process. The engine object that panicked refuses every later call except free.
- 4687b6f: `require()` of the native packages from CommonJS resolves, as it does for the WebAssembly packages: every export gains a `default` condition beside `import`. Before, it failed with `ERR_PACKAGE_PATH_NOT_EXPORTED`. Loading an ES module by `require()` needs Node 20.19+ or 22.12+.
- a121ec6: Native engine classes now have `[Symbol.dispose]`, the same function as `free()`, as on the wasm packages, so `using` declarations release them at scope exit.
- 9e9309a: Each worker loads as one file.
- 6378188: Worker sessions now run on Node.js >= 20.16 / 22.3 through `worker_threads`, keeping the process alive until disposed. DOCX worker editing needs `OffscreenCanvas` and fails with a clear error without it (Node.js, Bun, Deno); open, read and save still work.
- d56440d: In Safari and WebKit, apps that bundle the editors with ES module workers (Vite `worker.format: 'es'`) could run a worker twice and fail on its first command. Each worker entry now loads its code once.
- 7cf70f8: Worker entries no longer import the module that constructs their own worker, so Next.js (Turbopack) production builds of apps that use `./worker` finish instead of hanging.
- 55c25ba: Worker files and main-thread entries import no private `#` specifiers, so worker sessions open from a CDN or with an import map, without a bundler. On Node.js, a worker thread that fails to start now fails the session instead of throwing synchronously.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- f77d138: Date functions in workbooks that use the 1904 date system now return 1904 serials: `DATE(2026,11,1)` is 44865, as in Excel. `nowSerial` is always a 1900-system serial, so TODAY(), NOW() and typed dates without a year match the calendar in 1904 workbooks too.
- f25a90c: Calculation matches Excel at numeric limits: numbers become text with 15 significant digits (`""&(0.1+0.2)` is "0.3"), formula literals keep 15 digits within Excel's range, subnormal results are 0, and MOD, MULTINOMIAL, BESSELK, the TBILL, T and F functions follow Excel's limits.
- e028c97: Full recalculation of an xlsx workbook can be faster and use less memory when its formulas, names, tables and sheets did not change since the previous calculation.
- f97d718: Recalculation is faster for formulas that depend on a sheet's last used row, such as SUMPRODUCT over whole columns.
- cc8855a: Full recalculation of an xlsx workbook is faster when its formulas did not change since the previous calculation.
- 3dd06dd: Browser `renderPng` without `fonts` paints with the bundled faces native uses, so canvas and native PNGs match; a face that cannot load rejects with `font-unavailable`. Native chart text in a family list (`Calibri, sans-serif`) now resolves its first family.
- b73727f: Inserting or deleting rows or columns inside a range a chart plots through a numeric cache whose points carry their own number format now rebuilds the cache, with each point's format taken from its cell, instead of being refused.
- 7aa4a92: XLSX chart colours apply their `lumMod`, `lumOff`, `tint`, `shade` and other colour transforms, so lighter or darker series shades and grey axis text draw as Excel shows them. `sysClr` and `prstClr` colours resolve, and translucent colours keep their alpha.
- 43f6296: A workbook whose chart reference holds a character XML cannot carry now opens, and its chart is kept as authored. An edit that would have to rewrite such a reference is refused up front, so saving never fails.
- 4990e8d: Native XLSX rendering draws charts much faster: a chart sheet that took about 400 ms now takes about 20 ms. Pixel output is unchanged.
- fec61ca: Row and column edits that reshape a range plotted through an unrebuildable cache or would split two sheets' shared chart part are refused upfront. Previously the next save failed. Cell edits under shifted ranges save. Drop the final original-workbook and sheet tuple from `chart_bytes`.
- e05c8d9: A chart that reads another workbook, carries literal series text, holds a lost `Sheet!#REF!` area or an extension range no longer blocks deleting or editing sheets it does not plot. Refusals in an untrusted package name a chart or pivot part.
- b5d9f51: Collaborators can add and remove conditional formats and set or clear auto filters, with undo. The schema is unchanged, but older peers refuse a room once a rule or filter is edited, so collaborating peers must update together.
- 34b0f7c: In a collaborative session, charts can be moved after merging cells or adding a hyperlink. The move used to fail with "remote update changes the frozen workbook structure".
- 7183550: Undoing a freeze pane that won a concurrent edit no longer fails: every peer shows the source file's pane and redo brings the winner back. Peers on older versions refuse that undo's update, so update them together.
- 8017c8a: Collaborators can set and delete defined names, with undo. The schema is unchanged, but older peers refuse a room once a name is edited, so collaborating peers must update together. Over-limit name tables save, report `overLimit`, but won't reopen here. `DefinedNamesResult` literals must set `over_limit`.
- 9ce4911: Collaborators can add sheets at the end of a workbook and merge cells in the editor. Sheets added at once under one name read `Name (2)`. Collaborating peers must update together: older peers refuse the new schema.
- 4955aa3: Conditional formats paint fill, font color, bold and italic, on screen and in PNG renders, only where the result is certain; after a cell edit, value paste or recalculation, an undecided cell keeps its previous format. On by default. Rust `xlsx_render` gains `CellFormats` and `build_display_list_with_geometry_and_formats`.
- 4b01734: Editing many defined names in one `applyOps` call now takes time and memory linear in the number of names. Re-committing all 66,000 names of a large workbook used to exhaust memory.
- 3a4bf3e: Deleting a sheet turns references to it into `#REF!` in formulas, defined names, conditional formats and data validations, as Excel saves them; 3-D spans narrow. Chart spans no longer change when a sheet inside them goes. Undo restores the text.
- a04beaf: A drawing that a sheet names with extra leading slashes, or through several relationships, is read once, so its charts and drawing objects are no longer listed several times, and such a workbook no longer fails to open with too many charts.
- 4955aa3: A conditional format whose fill names two different colors paints no fill, and a rule the calc engine cannot evaluate in full paints nothing. A cell with rich text runs takes only the fill. Rust: `DifferentialFormat` gains `is_released_reading_of`, `Stylesheet` gains `dxf_fill_colors_differ`, and `xlsx_calc::EvalContext::has_unhandled_unsupported_function` is public.
- 763916f: Number format codes in styles and chart caches are read and written as `ST_Xstring`, as Excel does: its `_x000a_` line break reads as a line break, any format set through the API saves as valid XML, and a literal `_xHHHH_` round-trips.
- 14b82ff: Shown and returned formula text drops Excel's storage prefixes (`_xlfn.`, `_xlws.`, `_xlpm.`, `_xleta.`): the formula bar, `readCells`, structured export, defined names, conditional formats, agent reads and Python `formula()` give `=SEQUENCE(2,2)`. Saved files keep the prefixes; re-committing a shown formula leaves the cell unchanged.
- 9d433be: Formulas written in BetterOffice that use newer Excel functions (XLOOKUP, IFS, LET, LAMBDA, FILTER and others) are saved with the `_xlfn.` prefixes Excel expects, so Excel no longer opens them as #NAME?. Unedited formulas keep their exact text.
- 7b5ec3f: Sheet, defined and font names are read and written as `ST_Xstring`, as Excel does: an escape Excel wrote reads decoded, and any name set through the API, including control characters, saves as valid XML and reads back unchanged.
- 6d749ac: PNG export uses the installed Latin, international and CJK font packs by default, reading faces from disk with nothing fetched.
- db2fca1: `renderPng` now paints with the faces passed in `fonts`, as the wasm engine does, and rejects with `font-unavailable` when a supplied face cannot be used. The option was previously ignored.
- 0036740: `renderPng` with a bad range now rejects with the same `Error` and `bad range: ...` message on native as on wasm, not a plain string. A1 ranges are read in either case on every engine, as Excel does: `a1:b2` is `A1:B2`.
- 445f40f: A native XLSX callback that uses or frees a workbook or snapshot builder already in use now gets an error, as with the wasm binding.
- 607aa41: Native XLSX rendering shapes and draws cell text through the shared font store and glyph cache, in about half the time. A no-break hyphen in a font without one draws as a hyphen, not a missing-glyph box. `FontStore` gains `register_shared`.
- 642b9b6: A save with no edit since open returns the file unchanged, also after an open that recalculated a full-calculation file, while the stored active sheet is shown and the archive is reusable. Applying a collaborative update or `recalculate()` counts as an edit.
- f955a24: Number formats with commas after the decimal digits, such as `0.0,,"M"` and `#,##0.0,"K"`, now divide by 1,000 per comma in cell display and `TEXT()`, as Excel does. A comma after a literal or percent sign no longer scales.
- a3630d1: Renaming a sheet rewrites the conditional-format formulas that reference it, as Excel does. Rules from the file keep everything else they hold, undo restores them, and rules added in the session no longer block the rename.
- 60abdd1: XLSX wrapped text shows only the lines whose top half fits its whole row or merged area, at any zoom and scroll position; the display list's `TextWrap` gains `maxLines`, which every painter obeys.
- 6dfe1b3: Renaming a sheet to a name holding a character XML cannot carry is refused as an invalid step when a formula, defined name or hyperlink references the sheet, instead of writing invalid XML; unreferenced sheets still take any name.
- e519913: Sheets whose first sheet view sets `showGridLines="0"` render on screen without gridlines and keep the setting on save. Print gridlines still follow the `gridlines` argument. Rust `SheetFormat` gains `hide_gridlines`.
- e200f5e: Speeds up style patches and number format changes on bounded ranges in standalone workbooks. Enabled by default, with the same saved files, updates and undo behavior.
- 9113fc7: A table or comments part that a sheet relates several ways is read once, so tables are not listed twice, comment counts are not multiplied, and such a workbook no longer fails to open with too many tables.
- be0f1ae: A table cell whose own font has no color, in a workbook whose normal font has one, keeps its automatic text color instead of the table style's, as Excel prints it.
- 06ef552: Excel tables now render their built-in or workbook-defined table style by default: header, total, banded and first or last column fills, font colours and bold. Breaking: Rust `Table` gains a public `style` field, so struct literals must set it.
- 169bdf2: XLSX rich text cells paint each run in its own size, style, colour and available font on screen, in PNG and print. Formula, number-formatted, rotated, stacked, right-to-left cells and cells without room stay plain. Rust code building or fully matching `DrawCmd::Text` must add `runs`.
- acf6184: Cell fonts with `<u val="single"/>`, `double` or accounting underlines now read as underlined, and double kinds paint two lines. Accounting underlines draw as plain single or double for now. Text commands add `underlineStyle`, captured fonts add `underline_style`; Rust `Font.underline` is now a `RunUnderline`.
- 5ee5cd3: Formulas calling a function the engine does not know keep the value Excel saved, even inside IFERROR, and are listed as unevaluated with the function name. GAMMA, GAMMALN and FACT are exact at integers.
- 14251f8: Line breaks stored as CR LF or a lone CR read as one line feed, as in Excel, so table references to multi-line column names calculate instead of returning #REF!. Saves keep carriage returns in cell text, formulas and hyperlink tooltips.
- 916cbe2: Cell text decodes Excel's `_xHHHH_` escapes, so `_x000D_` reads as a carriage return, and saves write control characters the way Excel does. Opened formulas keep control characters; new ones store them as `CHAR(n)`, and chart caches over such cells save.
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
