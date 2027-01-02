# @betteroffice/xlsx

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.
- aebc61e: Sheets with many large photos show every one, each decoded as large as it is drawn. `paintDisplayList` passes that size to `resolveImage` as an optional second argument.
- 1f39e6f: PDFs of presentations and workbooks and PNGs of sheets include photos of 48 megapixels and more; PNGs and PDFs of documents and PNGs of slides include progressive 48-megapixel photos. Sheet PNGs report pictures left out: `onDiagnostic`, `skipped_images`. **Breaking:** Rust's workbook `RenderedPng` gains a field.
- e0f7bab: **New:** Copy and paste inside a workbook keeps formats and merged cells. The new `applyEdits` step `copyRange` copies a range, also to another sheet; `expect.sourceInputs` states what its source must still show. **Breaking:** `expect.cells` is optional, and Rust's `StepGuard` gains `source_inputs`.
- 402deef: **New:** Add, change and remove data validation with `addDataValidation` and `removeDataValidation`: lists, number, date, time and text length limits, custom formulas and messages. `dataValidations` and `readDataValidations` list a sheet's rules.
- 833a9fd: Worksheets show text boxes, shapes, lines, equations, check boxes, option buttons, box and whisker charts and pictures placed in cells. `SheetPicture` in `xlsx-model` now holds a `PictureContent`; `media()` returns the image part.
- bb12cd0: **New:** The async `XlsxEditor` accepts `formulaLocale` to type and show formulas in another language, starting with Dutch (`nl`); files keep English. `localizeFormula` and `delocalizeFormula` (Rust, Python: `localize_formula`, `delocalize_formula`) translate formulas. **Breaking:** Rust's `FormatConventions` gains `formula_locale`.
- e8aaf2d: A frame lists the images on its sheet in `pictures`, each with its ID, alternative text and place. `order` on them and on the charts says which one lies on top.
- 2a3c42e: A cut, a move by program and a sort of the agents leave cells with a picture where they are and say so. `CellEdit.isPicture` tells which cells hold one.
- a22cb9d: Cells that begin with Hebrew or Arabic stand at the right and read from right to left, on the sheet and in PNG and PDF, and a cell's reading order is followed. The display list names what a cell sets itself: `readingOrder`, `explicitAlign`.
- d810ce1: Cells with Hebrew or Arabic text show the bold, colored and resized words in it, on the screen, in PNG and in PDF. A text run of the display list carries the level of its writing direction in `bidiLevel`.
- f0f3c58: Rows inserted into a table take the formulas of its columns when the rows around them hold the same one.
- c251ebc: `addPicture`, `movePicture`, `resizePicture` and `removePicture` edit the pictures on a sheet, `pictures` lists them.

### Patch Changes

- 1c01768: Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
- a3414dd: Line, scatter, radar and area charts of a workbook show an empty cell the way the file says: as a gap, joined over, or as zero; a line passes over `#N/A`. **Breaking:** Rust's `ChartSpace`, `ChartSeries`, `PlotChart` and `PlotSeries` gain fields.
- 3bfc577: Pie slices, doughnut slices and bubbles now honor hidden and solid outlines, including point overrides, and stay hollow where they have no fill. Rust callers constructing `ChartPoint` or `PlotPoint` can set the new `line` field to `None` to inherit the series outline.
- 5935d44: Large workbooks save and recalculate faster in the browser.
- 1669ff7: Printed Excel pages and PDF exports give columns without a width of their own the default width that the sheet sets in `baseColWidth`.
- 3edf15b: Find and replace in a workbook finds a Greek word in capitals and in small letters also where it ends in sigma.
- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.
- 4cb7e36: `OR`, `AND` and `XOR` check every value of a list, as in `OR(A1={"x","y"})` and `OR(ISNUMBER(SEARCH({"north","south"},A1)))`; `INDEX` picks from a list inside any call. `SEARCH`, `LOWER`, `PROPER`, `TEXTBEFORE`, `TEXTAFTER` and `TEXTSPLIT` treat a Greek sigma as Excel does.
- 833a9fd: Equations written with italic mathematical letters, as Word and Excel store them, now show those letters where no installed font has them.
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
- 295cfb6: When a workbook opens but the changes of the others can't be loaded, the editor says that the file is fine and what to do.
- 888eff1: `DB` gives the last digits Excel stores.
- 78b2fed: A formula whose range begins or ends in a name of its own `LET` or `LAMBDA`, such as `=LET(last,B2,SUM(A1:last))`, is read when it is typed.
- b25fd0a: Text boxes linked to a cell and pictures of a range follow their cells when rows and columns are inserted or deleted and when a sheet is renamed. A link whose cells are deleted becomes `#REF!`.
- 5520a20: Rows and columns can be inserted and deleted, and cells moved, in a workbook whose formulas read another workbook without quotes, such as `[1]Budget!A1`. The link stays as it is written.
- 158dad4: Markdown exports of a workbook show a line break inside a cell as `<br>`, like those of Word and PowerPoint, instead of a space, except at the end of a cell.
- e50eaba: Handing over a workbook's state is refused when inserted or deleted rows or columns have moved or resized a table a formula calculates with: save the file and share that. In Rust, use `try_encode_state_as_update_v1`, which returns this error; `encode_state_as_update_v1` panics.
- cea1f7f: A text that spells a fraction or a time too large for a number is no number in a formula: it gives `#VALUE!`.
- 39363ef: `(-8)^(1/3)` and `POWER(-8,1/3)` are -2, `HYPGEOM.DIST` answers for a number of successes that cannot occur, and `TEXT(-0.001,"0.00")` is `0.00`, as in Excel.
- 1c0f1c3: An argument left out of `AVERAGE`, `MIN`, `COUNT`, `MEDIAN`, `STDEV` and similar functions counts as 0, as in Excel: `AVERAGE(1,)` is 0.5.
- b0cc1c1: The XLSX browser engine reads and writes edit requests in one place instead of two. Requests and answers keep their form.
- 47d0c73: Large workbooks open faster, because the cells of a sheet are read only once.
- 491563e: Large workbooks open faster, most of all when a sheet has a filter.
- 02d9f6c: Workbooks open faster, because ordinary rows of a sheet are read in a quicker way.
- d2a6ee7: Large workbooks with conditional formatting or a filter open faster.
- e9de1cc: Large workbooks without conditional formatting open faster.
- 49a4f74: Formulas read a text with many percent signs, such as `5%%`, in one pass. The results stay the same.
- 703a3d0: A JPEG photo inserted through the engine stands upright in the sheet and in the saved file, as the camera noted it. A width or height given for it is that of the upright photo. A lying box given for a standing photo is exchanged.
- 2a3c42e: After undo, or when a workbook is recovered, cells show the pictures they had, and the saved file holds the pictures the screen shows. Undo also brings back formatting inside a cell's text.
- 030525c: In a workbook that is not shared, a cell that holds a picture keeps it in the saved file when the cell is formatted.
- f7407ee: `printDisplayList` now includes conditional fills, font colours, bold and italic by default, except on sheets set to print in black and white or draft mode.
- eda1ecc: A workbook whose structure is locked keeps its sheets: adding, deleting, moving and renaming them is refused with a message, for people and for programs. An agent's `applyEdits` batch can write through the lock with `protectedSheets: "allow"`.
- 413fd7b: Pictures that are mirrored or turned by 90, 180 or 270 degrees can be resized in a sheet.
- 914fe48: Rows and columns can be inserted and deleted above a picture or shape set to "Don't move or size with cells". It stays on its cells, as a chart with that setting does.
- ca47de2: Rows and columns can be inserted and deleted on a sheet with form controls such as check boxes, buttons, drop-downs, lists and scroll bars. The controls move with their cells, and their linked cells and lists follow.
- dcabfa7: A conditional format or a data validation on several areas reads its formula from the top left corner around all of them, in whatever order the file lists the areas.
- 15e96b9: Saving an edited workbook is faster, above all with many rows.
- c178184: Freezing fewer rows or columns than before, or none, no longer leaves selections of panes that are gone in the saved file. Excel reported such a file as damaged.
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

## 0.8.1

### Patch Changes

- cb113ff: When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
- a5105d9: Text with mixed formatting in one cell looks the same again when deleting it is undone. Before, the bold or colored parts came back plain on the page.
- 26599e8: Formulas that Google Sheets exports as `IFERROR(__xludf.DUMMYFUNCTION("..."), value)` give that value, as in Excel, when it is a number, a text or a logical. Formulas that read such a cell recalculate after an edit instead of keeping their old value.
- cb113ff: The editor now waits up to five minutes for its engine to download instead of one, so that files also open on a slow line. If the engine does not come, the message says so and no longer blames the file.
- cb113ff: When the editor's worker script cannot be loaded, the editor now says so and offers to reload the page, instead of saying that the file may be damaged.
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
- d28eb8a: Pasted text keeps its quotation marks: a formula such as `=IF(A1>0,"yes","no")` works after pasting, and lines such as `5" nail` stay in their own cells.
- 26599e8: `ROW`, `COLUMN`, `ROWS` and `COLUMNS` over a defined name that calculates its place, such as `INDEX(Data!$A$1:$A$5,Data!$B$1)`, now follow a change to the cells that place depends on.
- 983d7f0: `ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `FLOOR`, `CEILING` and, in rare cases, `CEILING.MATH`, `FLOOR.MATH`, `CEILING.PRECISE`, `FLOOR.PRECISE` and `ISO.CEILING` no longer change amounts that need no rounding. Before, `ROUNDDOWN(19.99,2)` was 19.98 and `ROUNDUP(1.1,2)` was 1.11.
- 93148ed: Saving keeps a dynamic array formula dynamic when its result changes or its references move. An error value the editor does not calculate, such as `#FIELD!`, stays an error when its cell is formatted or rows and columns are inserted or deleted.
- 26599e8: `0^0` and `POWER(0,0)` are now `#NUM!`, as in Excel. Before, they were 1. A negative power that is too large, such as `0^-1` or `0.1^-400`, is `#DIV/0!` instead of `#NUM!`.
- Updated dependencies [90d5fe4]
  - @betteroffice/fonts@0.6.2

## 0.8.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- fe9f7d6: **Breaking:** `XlsxEditOperation` and `XlsxEditStep` gain `addTable`, so handle the new `op` in exhaustive switches.
- 7365f66: `applyEdits` takes an `addTable` step that turns a range into an Excel table with a header row, optional totals row and built-in style. Breaking: the Rust `Table` struct gains a `created` field.
- 0a022fa: Conditional color scales with two or three colors are painted, unless a stop reads a formula. A scale that an inserted or deleted row or column moves is hidden until the edit is undone.
- dabf378: Add `blockMarkers`, on by default, to the Markdown options of Excel exports (`block_markers` in Rust and in Python's `render_xlsx_markdown`); `false` omits the numbered comments and leaves `anchors` empty. Rust literals listing every field of `XlsxMarkdownOptions` must add `block_markers`.
- dabf378: Excel Markdown exports now share grid positions and bytes across sheets by default and keep whole rows. The smaller supplied `maxBytes` limits the UTF-8 bytes of the returned Markdown.
- 88ffcf3: The async `XlsxEditor` accepts an optional `formatLocale` for decimal and grouping separators in the grid, formula bar and typed numbers. The default remains `en-US`.
- df98ebd: `XlsxEditor` now uses the optional `formatLocale` for displaying and entering dates as well as numbers. The default remains en-US. With another region, typed dates follow its order, whatever the cell's format.
- 2a35bca: Excel exports now show text in symbol fonts as the characters a reader sees, in `displayText` and in Markdown. Edit guards accept both those characters and the stored formatted text.

### Patch Changes

- f3611bd: Collaboration now explains in plain words when a document or change is too large to share.
- 2ab98a4: Font preflight reuses the folded family-and-style key from the previous run instead of allocating a new String for every run.
- a18e167: Shape-cache inserts go through the entry API, hashing the key once instead of twice per insert.
- 05000e6: Without Aptos Narrow installed, its text is drawn with a narrow font in Word documents, most pictures of sheets and the WOPI app; the sheet editor needs `remoteFonts: 'off'`. In those documents and pictures, signs the narrow font lacks still come from Liberation Sans.
- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 2929668: Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
- e40d305: xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
  instead of copying every event into an owned one, removing a per-event
  allocation on the parse and sanitize paths.
- 102981d: Reading a package now sizes each part's first buffer from its declared size, capped at the part's compressed bytes, so stored parts are read in one allocation and deflated parts regrow fewer times.
- 802541a: Share one picture file check between the editors. No user-visible change.
- 7a143e5: XLOOKUP over ranges honours its match mode (next smaller, next larger, wildcard) and its search mode (last match first), and gives #N/A when nothing is found and the fourth argument is left out. Ranges of different shape give #VALUE!.
- df98ebd: Typed amounts with both brackets and a sign after the dollar sign, such as "($-5)", stay text instead of becoming the positive number 5.
- 3cf7f8f: Recalculating workbooks with many formulas is faster.
- 725d7d1: Reading cells on a chart sheet returns empty cells instead of an error.
- 3a6aae5: The fill colour of a new conditional formatting rule is saved as the background colour, the form Excel itself writes.
- df98ebd: In the async `XlsxEditor`, F2 and the formula bar show a date, not its serial number, when typing it back gives the same value.
- df98ebd: Cells with the built-in minutes, seconds and tenths format show `30:12.5`, as Excel does.
- dabf378: Before any edits or recalculation, structured XLSX export now reports `formulaResult` as `"missing"` instead of `"unverified"` for formulas with an empty numeric `<v>` and emits the `formula-result-missing` diagnostic.
- ce80d6b: Large workbooks recalculate faster after edits to cells that feed many formulas.
- 9b5d2fa: Excel charts with no cached or literal data now draw series from local worksheet ranges. Saving leaves these charts free of generated points.
- b504e82: `VALUE`, arithmetic and numeric function arguments now read amounts such as "+1,234.56" stored as text. Functions such as `ROUND`, `YEAR` and `DAYS` no longer interpret amounts such as "1,001.50" as dates.
- 00d0e63: Workbooks whose cells store ISO 8601 dates (`t="d"`) open: dates and times become numbers, unreadable ones text. Saving other edits keeps these dates.
- 13b9063: Worksheet pictures above 16,777,216 pixels, such as phone photos and large screenshots, are now drawn on screen and in the browser PNG export, at a smaller decoded size. Pictures above 134,217,728 pixels stay empty as before.
- dabf378: The Markdown export of a workbook shows the formula, as inline code, in a cell whose formula has no stored or calculated result, instead of an empty cell. A formula whose result is empty text still gives an empty cell.
- f7d94ea: Deleting the first or last rows or columns of a merged range now keeps the remaining cells merged when at least two cells remain.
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

## 0.7.1

### Patch Changes

- 1f9e08c: Charts now follow their data after row and column insertions, deletions, and sheet renames.

## 0.7.0

### Minor Changes

- d35415e: `validateEdits` and `applyEdits` accept `applyFormat`. The step copies a source range's formatting onto a target range and tiles it to fill the target.
- 1581e2a: **Breaking:** Some `XlsxEditOperation` and `XlsxEditStep` variants lack `target`, so check `'target' in step` before reading `step.target`.
- 75837e8: Adds conditional-format and defined-name steps to `applyEdits` and `validateEdits`. The `addConditionalFormat` receipt includes the committed `ruleId`, which can be passed to `removeConditionalFormat`.
- 3462abe: Adds version-checked layout edits to `applyEdits` and `validateEdits` for row and column dimensions and visibility, freeze panes, merges, and AutoFilter. In-thread PNG exports honor `defaultFonts`.
- 7f036d7: `validateEdits` and `applyEdits` accept row, column, and sheet structure steps by default, one per request, and `addSheet` returns `sheetId`. Steps without a target were added, so code reading `step.target` must narrow on `op` first. The experimental `changed` event gains optional `sheets` and `activeSheet`.
- 9972a86: `setCellInputs` and `setFormulas` accept an optional `copyFrom` cell for the top-left entry of a matrix. Formulas shift by the paste offset and retain carried formula text.
- aef80c8: `validateEdits` and `applyEdits` accept `fillRange`, which tiles values, formulas and styles down or right from a source range on the same sheet.
- 0ea1f19: `validateEdits` and `applyEdits` accept `moveRange` as a single undoable step that moves cells within one sheet and updates formula references across the workbook.
- fa0b02d: `readCells` returns each cell’s editable `input` when you opt in with `include: ["input"]`. Rust code constructing `CellRead` or `ReadRequest` with struct literals must set the new `input` or `include` field, respectively.

  **Breaking:** In `betteroffice-xlsx`, add `include: vec![]` to `ReadRequest` and `input: None` to `CellRead` literals.

- c80600a: Add `readSheetLayout` to the async XLSX editor API: column widths and row heights for A1 spans, read after pending input commits. Hidden tracks report the size unhiding restores; at most 100,000 entries.
- f06f91d: Sheet entries from the async `readCells` now carry `frozen` row and column counts and the `autoFilter` range, matching `sheetInfo()`. Rust `SheetEntry` literals must set `frozen` and `auto_filter`.

  **Breaking:** In `betteroffice-xlsx`, add the `frozen` counts and `auto_filter` range to `SheetEntry` literals.

- 1581e2a: **Breaking:** Style and border patches with unknown keys are now refused instead of ignored, so send only `RangeStylePatch` and `BorderPatch` fields.
- 948544f: Adds `underline` support to `RangeStylePatch` and `StyleProperty`, and rejects unknown fields on style and border patches instead of ignoring them silently.

  **Breaking:** `StyleProperty` now includes `'underline'`, so add it to exhaustive switches and complete lookup tables.

### Patch Changes

- f790982: Charts whose categories are cached as `c:multiLvlStrCache`, as pptxgenjs writes every category axis, now show their category names instead of 1, 2, 3.
- 87ce177: A chart with no title of its own no longer shows its value axis title again as the chart title.
- 305d381: A font picked for Chinese, Japanese or Korean text in a document now stays after saving and reopening in Word, and Latin text keeps its East Asian font. Spreadsheet cells given a font no longer follow the theme font in Excel.
- 926fbd3: `fontPreflight` and `preloadPreflightWasm` are no longer marked experimental.
- 662a971: Arabic text in Latin fonts uses bundled Noto Naskh Arabic in document, presentation, and spreadsheet editors and in PNG exports, bringing its appearance closer to Office.
- 352eda1: Saving a workbook no longer writes a second copy of cells kept inside `mc:AlternateContent` in a worksheet; an edit that would change such a cell is refused with an error before anything changes.
- cbaf954: Adds `calculationStatus()` and `setCalculationContext()` to the async spreadsheet editor. Pin the clock and random seed for later edits by passing a context, or clear it by passing `null`.
- d47ba01: Adds `readConditionalFormats()` and `readDefinedNames()` to the async spreadsheet editor by default. Both read after pending input commits.
- aea84ac: Adds `recalculate()` to the async spreadsheet editor. Call it to recalculate the workbook after pending edits and return the calculation status.
- d7d8413: Spreadsheet PNG exports in the browser now include supported worksheet pictures.
- e92a4b2: Charts now draw the text boxes and shapes their `c:userShapes` part lays over them, such as quadrant labels on a scatter or bubble chart.

  **Breaking:** In `betteroffice-drawingml`, add `user_shapes` to `ChartSpace` and `PlotChart` literals or use `..Default::default()` for charts without shapes.

- 287ef07: Collaborative spreadsheet sessions keep the authored height or width of hidden rows and columns: saving writes it instead of zero, and unhiding restores it on every replica.
- ae9c605: Saving after a collaborative update, undo, redo or snapshot restore now changes only the edited cells, keeping shared strings and row attributes such as `spans` and `x14ac:dyDescent` on the rest of the sheet.
- 5b63a31: The worker editor paints only PNG and JPEG worksheet pictures by default. A workbook session gains `mediaBytes(assetId)` to read a worksheet picture's image part.
- 8e56391: Re-exports the shared font option types.
- 800fe52: A command session's edit state marks hidden and very hidden sheets with `hidden: true`, and the worker editor shows no tab for them, as Excel does. An active hidden sheet keeps its tab.
- d4a0e7a: A hyperlink cell with its own font draws in that font and rich text, as Excel does; an empty cell's link label keeps link style. `setHyperlink` leaves the style: for Excel's link look, also apply `patchRangeStyle` (link colour, underline) in one `applyOps` call.
- 2258d36: Inserting or deleting rows and columns now moves comments, notes and data validations with their cells, dropping those on deleted cells, and a protected sheet refuses these edits unless its protection allows them, as Excel does.
- 5abf26b: Workbooks with tens of thousands of merged ranges open and save without comparing every range with every other one.
- 185d71f: Recalculation returns 0 when a formula's outermost addition or subtraction leaves only a rounding residue (at most 2^-50 of the larger operand), as Excel does; a formula wholly enclosed in parentheses keeps its exact result, and typed formulas match recalculation.
- 8e80c3d: At default print scale with fit-to-page off, worksheets with a 10 pt Arial Normal style print rows without stored heights at their natural pitch when the unpinned sheet default exceeds it by more than one point, unless an unsized row uses a larger font.
- 8e97b12: Printing worksheets at default scale with fit-to-page off and an 11 pt Calibri Normal style now matches Excel's row heights for custom rows and rows with low unpinned default heights.
- 6cda493: Printing worksheets with a 10 pt Arial Normal style now refits tall, unpinned defaults to the natural row height with fit-to-page or custom scaling. A larger font in a visible row without a stored height still prevents refitting.
- 372e1e3: Printed sheets keep their stored row heights when the default row height is below the font's natural height, so they paginate closer to Excel.
- faf7f58: Inserting or deleting rows and columns, moving a range, and updating defined names, links and validation formulas keep a formula's parentheses, so a grouped subtraction such as (A1-B1) keeps its exact result after the edit.
- 8c5d22c: Worksheets without panes open at their saved scroll position. The worker editor keeps that position available on sparse sheets and when switching tabs before a sheet finishes loading.
- 46362d1: On screen, rows without stored heights keep positive `defaultRowHeight` values up to 409.5 pt when content fits, and stored heights stay as set. Print is unchanged. PNG export uses stored heights, so images can be taller and oversized ranges return the existing error.
- 3bafc1a: The spreadsheet editor uses bundled fallbacks for missing glyphs in scripts such as Hebrew, Thai and Devanagari, with immediate retries after an editor closes mid-load. PNG exports also load script fallbacks for characters introduced by number formats.
- 1581e2a: **Breaking:** Shared sessions now reject local edits to table header content and updates from any peer that change it, so rename headers outside shared sessions.
- 1581e2a: **Breaking:** Table headers now reject formulas and names over 255 characters including any suffix added to resolve duplicates, so use short, unique text.

  **Breaking:** Table headers now store numbers and Booleans as text, so read them as strings.

- d28d5c9: Editing a table header cell now renames the table column as Excel does, so saved workbooks open in Excel without repair; duplicate or cleared headers become unique names such as `Name2` or `Column1`.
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

- 3773773: Attached agent proposals use the shared engine; standalone behavior is unchanged. Adds opt-in DOCX `editPeer`, `proposeAsync`, `rejectAsync`, `discardAsync`, `keepRevisions`, `replaceText.at`, typed `TrackedRevisionConflictError`, `AcceptDateUnsupportedError` and `ProposalDecidedInEditorError`, and XLSX `getProposalStatus`, `onProposalChange` and `isProposalStale`.
- c548eea: Uses a binary workbook recovery checkpoint codec. Checkpoints from earlier engine versions or codecs are refused, and restoring a checkpoint requires the same engine version and codec.
- a9897ef: DOCX PNG export tells onDiagnostic, once per page, which kinds of effect the engine does not draw (`effects-skipped`). The shared PNG diagnostic type gains that code, so a host with an exhaustive switch on the code gets a new case.
- ad45f86: Adds opt-in `decodeFontFace` for packed fonts. Format package roots return a promise of `font` and optional `payload` ArrayBuffers; native bindings return byte arrays synchronously. Invalid options and decode errors reject or throw without retrying another decoder.
- f52a44a: Browser pages load font packs that are not installed (`@betteroffice/fonts-intl`, `@betteroffice/fonts-cjk`) from jsDelivr; under a strict content policy, allow cdn.jsdelivr.net, install the packs, or call `configureFontCdn({ baseUrl: false })`. A blocked CDN substitutes as before, with one console warning per pack.
- 98beb7f: Resize handles stay on a PowerPoint text box while you edit its text, so it can be resized without leaving editing. Worker selections report `canResize`, `setShapeRect` accepts a handle and delta, and `SubmitOptions` gains `waitForAfter`.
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
- 3adc24b: Breaking: workbook `renderPng(viewport)` and `renderRangePng(options)` become `await renderPng({ sheet, viewport } | { sheet, range }, { scale, maxWidth, maxHeight })`, painted with the editor's painter on a canvas. It rejects with `PngExportError` rather than substitute a font.
- 57a2246: Selecting a chart now shows eight resize handles. Dragging one resizes a grid-anchored, two-cell chart and commits the new size in a single undo step. Pinned and one-cell charts remain non-resizable.
- 4955aa3: Conditional formats are decided once per edit, at most 10 ms a frame after rule compilation and range statistics, so frames can run over. Rule formula names parse once per frame. Display lists gain `conditionalPending`, cells left undecided; the editor asks for frames until 0.
- 0d9427d: A number format a workbook declares for a built-in id is shown as declared, as in Excel. Shared states of a workbook that declares such an id use schema version 8, which clients on an older version do not open; all other workbooks are unchanged.
- 1346f3c: The xlsx editor loads metric-compatible bundled fonts for workbook families from `@betteroffice/fonts` and repaints when they arrive. On by default; `defaultFonts={false}` opts out. Worker sessions expose `call.decodeFontFace`.
- c365dd4: Selected ranges can show an opt-in fill handle (`fillHandle` prop); dragging it copies the block down or right, adjusting relative formulas, as one undo step. Fills refuse arrays, merges, tables, chart anchors, hyperlinks, partially covering conditional formats, and sheets with comments or data validations.
- 1a02fb8: Find and replace text in a sheet or the workbook. Matches compare displayed values and ignore case unless `matchCase` is set; searches without `sheetIds` or `range` skip hidden sheets, as Excel does. Replacing edits entered text, refusing replacements that would break a formula.
- 7815a8f: Add opt-in column and row header bands via `showSheetHeaders` (off by default): select whole rows or columns, resize, select all, and freeze or unfreeze panes or insert and delete from a header menu. Hiding, unhiding and moving rows or columns are refused for now.
- 82fd297: Adds opt-in `allowHostProposals` for read-only proposal review and `proposeChanges` on legacy editor APIs. Adds proposal `getAnchorGeometry` queries and `proposal-change` events, plus optional `allowHostProposals` on session `setReadOnly` commands.
- 45959a2: Smaller WebAssembly cores. Behaviour change: after `initWasm(input, { png: false })`, the standalone `renderXlsxMarkdown` now rejects, as PNG export already does there. Sessions, `exportMarkdown` and the default init are unchanged.
- 6d5edbc: Adds opt-in `initWasm(input, { png: false })` and worker session `png: false` to load a smaller WASM binary without PNG export. PNG export remains enabled by default and on the native backend.
- ed7c58f: Adds the `openWorkbook` option `recalculate: 'stale'`, which shows the formula results a file cached and recalculates only when a formula has none or `calcPr` requests it. Defaults to `'all'`.
- 83d0750: Listed spreadsheet proposals now name their moved cells in `staleTargets` (`stale_targets` in Python), so hosts can warn before accepting. Python also gains `list_proposals()`, an alias of `proposals()`.
- e76f70d: Editors and direct writes now refuse locked cells, formats and chart moves and resizes on protected sheets by default, like Excel. Direct writes accept opt-in `protectedSheets: "allow"` (Python `protected_sheets="allow"`), which writes through and keeps the protection.
- 9ff8a3f: Typing into a locked cell on a protected sheet now reports `sheet-protected` ("This cell is on a protected sheet.") instead of a failed save; unlocked cells there can be edited. `XlsxCommandFailureCode` and `XlsxCommandAdmissionCode` gain `sheet-protected`, so exhaustive switches need a case.
- d83fa7a: Renaming a sheet also rewrites data-validation, extension conditional-format and sparkline formulas that reference it, as Excel does; a rename they cannot follow is refused. Adds save-warning code `unrewritable-formula`.
- 1a02fb8: `replaceText` takes `within: 'workbook'`, which skips hidden, very hidden and non-worksheet sheets; an explicit chartsheet target is refused. Replace stats add `refused`, counting every refused cell, including any past the 10,000 listed.
- 60abdd1: XLSX wrapped text shows only the lines whose top half fits its whole row or merged area, at any zoom and scroll position; the display list's `TextWrap` gains `maxLines`, which every painter obeys.
- 2c28650: After `WorkbookHandle.recalculate()`, saved files carry the recalculated values; formulas the engine cannot evaluate keep the result the file stored. A save without edits, showing the stored active sheet, does not write the recalculation at open; applying a collaborative update counts as an edit.
- 0852138: Adds `saveWithWarnings()` (`save_with_warnings()` in Python): the saved bytes plus `{ code, part, element?, sheet?, message }` for each part a save kept as the file wrote it. Plain `save()` reports them as Node or Python warnings; ordinary saves carry none.
- f0ec30f: Tables stay on their own sheets when a sheet is inserted or deleted, so structured references keep reading the right cells; deleting a sheet drops its tables and turns references to them into `#REF!`. Undo restores them via a new internal `setTables` op.
- 169bdf2: XLSX rich text cells paint each run in its own size, style, colour and available font on screen, in PNG and print. Formula, number-formatted, rotated, stacked, right-to-left cells and cells without room stay plain. Rust code building or fully matching `DrawCmd::Text` must add `runs`.
- acf6184: Cell fonts with `<u val="single"/>`, `double` or accounting underlines now read as underlined, and double kinds paint two lines. Accounting underlines draw as plain single or double for now. Text commands add `underlineStyle`, captured fonts add `underline_style`; Rust `Font.underline` is now a `RunUnderline`.
- c1525f7: Formulas using functions that cannot be computed offline (CUBE functions, WEBSERVICE, RTD, STOCKHISTORY, IMAGE, add-in calls and similar), and formulas reading them, keep the value Excel saved, even inside IFERROR, and the calculation report lists them as `unevaluatedCells` in JS and `unevaluated` in Python.
- 3c4f665: `renderPng` without a canvas now rejects with `PngExportError` code `canvas-unavailable`; use `@betteroffice/xlsx-native` there. The vendored wasm module no longer declares `XlsxDocument.renderPng` or `renderRangePng`.
- 4870194: Breaking: `DrawCmd` gains `Image`, `build_display_list_with_geometry` and `build_print_display_list_with_charts` take pictures, and `WorkbookHandle` requires `mediaBytes`. Screen and print display lists carry worksheet pictures, drawn by the native PNG export and by `paintDisplayList` given `resolveImage`; the JavaScript PNG export, bundled editor and viewer do not paint them yet.

### Patch Changes

- 8875bfa: Chart data labels and value axes linked to their source cells use the cached format of the values, so a `"$"#,##0` series labels $3,750; without a cached format they keep their own code. Linked pie percentages show a plain percentage.
- d17d538: A remote collaboration update or pipe frame is no longer refused as stale when local edits moved the document on while it was in flight, so peers stay in sync and no typed character is lost.
- 9e9309a: Worker sessions build successfully with the default worker format again.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- 56c2c6c: Native docx page PNGs draw SVG, EMF and WMF pictures. A picture the renderer still cannot draw rejects `renderPng` with the new `picture-unavailable` code instead of leaving it blank.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- b8395eb: `fontPackDiagnostics()` names installed font add-ons that cannot be used (another release, missing files, unreadable manifest). Native packages also warn once per pack with code `BETTEROFFICE_FONT_PACK`. Exports keep substituting those faces.
- 58a8ca6: Bold text in a light family such as `Calibri Light` now draws the bundled bold face instead of the regular weight, where the substitute has a bold face in that style. Such text gets heavier and slightly wider, so lines can wrap differently.
- 23825ed: Hyperlink cells are real links in the XLSX screen-reader grid. Following one takes the same path as a click: safe web and mail targets open in a new tab, places in the workbook are selected. `A11yCell.href` is new.
- b0d5d34: The native xlsx engine has the same 4 GiB memory budget per thread as the WebAssembly engine. A call past the budget fails the worker session with the typed out-of-memory error, and a failed workbook handle refuses later calls except dispose().
- 681b02e: A Rust panic in a native engine now fails its session as a trap, as on WebAssembly, instead of aborting the process. The engine object that panicked refuses every later call except free.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- bd0a37d: `initWasm()` without an input now works on Node.js: the packaged WASM asset is read from disk instead of fetched as a `file:` URL. When the asset cannot load, the error names it and says to pass bytes to `initWasm`.
- 6378188: Worker sessions now run on Node.js >= 20.16 / 22.3 through `worker_threads`, keeping the process alive until disposed. DOCX worker editing needs `OffscreenCanvas` and fails with a clear error without it (Node.js, Bun, Deno); open, read and save still work.
- d56440d: In Safari and WebKit, apps that bundle the editors with ES module workers (Vite `worker.format: 'es'`) could run a worker twice and fail on its first command. Each worker entry now loads its code once.
- 5945e66: Adds selection-cause helpers to `@betteroffice/docx/yrs` (`yrsSelectionCause`, `withYrsSelectionCause`, `subscribeYrsSelection`) and an optional remote `cause` on command results; XLSX and PPTX gain matching internal fields.
- 486e205: The WebAssembly engines are built with a single codegen unit, so the optimizer sees each crate whole and the engines download smaller.
- 7cf70f8: Worker entries no longer import the module that constructs their own worker, so Next.js (Turbopack) production builds of apps that use `./worker` finish instead of hanging.
- 55c25ba: Worker files and main-thread entries import no private `#` specifiers, so worker sessions open from a CDN or with an import map, without a bundler. On Node.js, a worker thread that fails to start now fails the session instead of throwing synchronously.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- f77d138: Date functions in workbooks that use the 1904 date system now return 1904 serials: `DATE(2026,11,1)` is 44865, as in Excel. `nowSerial` is always a 1900-system serial, so TODAY(), NOW() and typed dates without a year match the calendar in 1904 workbooks too.
- f25a90c: Calculation matches Excel at numeric limits: numbers become text with 15 significant digits (`""&(0.1+0.2)` is "0.3"), formula literals keep 15 digits within Excel's range, subnormal results are 0, and MOD, MULTINOMIAL, BESSELK, the TBILL, T and F functions follow Excel's limits.
- e028c97: Full recalculation of an xlsx workbook can be faster and use less memory when its formulas, names, tables and sheets did not change since the previous calculation.
- f97d718: Recalculation is faster for formulas that depend on a sheet's last used row, such as SUMPRODUCT over whole columns.
- cc8855a: Full recalculation of an xlsx workbook is faster when its formulas did not change since the previous calculation.
- 3dd06dd: Browser `renderPng` without `fonts` paints with the bundled faces native uses, so canvas and native PNGs match; a face that cannot load rejects with `font-unavailable`. Native chart text in a family list (`Calibri, sans-serif`) now resolves its first family.
- 3d520f0: Canvas PNG exports without `fonts` now draw text in Korean, Japanese, Chinese, Arabic and other scripts through the same bundled fallback faces as the native engine, in its order, from installed font packages only. Sheets with Latin text only load nothing more.
- 7e850af: Cell text on the canvas paints at its face's own width. Linux Chromium rounded every glyph advance to a whole pixel, so digits ran up to 8% wider than the workbook's layout.
- 71faa4b: Formula cells whose value and formula sit inside `mc:AlternateContent` show their cached value again and keep it when the workbook is saved.
- b73727f: Inserting or deleting rows or columns inside a range a chart plots through a numeric cache whose points carry their own number format now rebuilds the cache, with each point's format taken from its cell, instead of being refused.
- 7aa4a92: XLSX chart colours apply their `lumMod`, `lumOff`, `tint`, `shade` and other colour transforms, so lighter or darker series shades and grey axis text draw as Excel shows them. `sysClr` and `prstClr` colours resolve, and translucent colours keep their alpha.
- 43f6296: A workbook whose chart reference holds a character XML cannot carry now opens, and its chart is kept as authored. An edit that would have to rewrite such a reference is refused up front, so saving never fails.
- fec61ca: Row and column edits that reshape a range plotted through an unrebuildable cache or would split two sheets' shared chart part are refused upfront. Previously the next save failed. Cell edits under shifted ranges save. Drop the final original-workbook and sheet tuple from `chart_bytes`.
- e05c8d9: A chart that reads another workbook, carries literal series text, holds a lost `Sheet!#REF!` area or an extension range no longer blocks deleting or editing sheets it does not plot. Refusals in an untrusted package name a chart or pivot part.
- b5d9f51: Collaborators can add and remove conditional formats and set or clear auto filters, with undo. The schema is unchanged, but older peers refuse a room once a rule or filter is edited, so collaborating peers must update together.
- 34b0f7c: In a collaborative session, charts can be moved after merging cells or adding a hyperlink. The move used to fail with "remote update changes the frozen workbook structure".
- 7183550: Undoing a freeze pane that won a concurrent edit no longer fails: every peer shows the source file's pane and redo brings the winner back. Peers on older versions refuse that undo's update, so update them together.
- 8017c8a: Collaborators can set and delete defined names, with undo. The schema is unchanged, but older peers refuse a room once a name is edited, so collaborating peers must update together. Over-limit name tables save, report `overLimit`, but won't reopen here. `DefinedNamesResult` literals must set `over_limit`.
- 9ce4911: Collaborators can add sheets at the end of a workbook and merge cells in the editor. Sheets added at once under one name read `Name (2)`. Collaborating peers must update together: older peers refuse the new schema.
- 4955aa3: Conditional formats paint fill, font color, bold and italic, on screen and in PNG renders, only where the result is certain; after a cell edit, value paste or recalculation, an undecided cell keeps its previous format. On by default. Rust `xlsx_render` gains `CellFormats` and `build_display_list_with_geometry_and_formats`.
- bb3e6b7: Lookup tables that list the nth match of a key with `SMALL(IF(...))` array formulas over large data sheets now calculate every row instead of stopping with #NUM! partway through.
- 00744bc: On screen, XLSX columns without their own width now use the sheet's `defaultColWidth`, or its `baseColWidth` when that is absent, instead of always 64px.
- d6787c5: Opening an XLSX workbook defers its collaboration state until an edit, encode, snapshot or recovery checkpoint needs it, so reading, rendering, recalculating and saving a large workbook take about 70% less memory. New `try_client_id` and `try_encode_state_*` methods return errors instead of panicking.
- fbfa843: Editing a standalone XLSX workbook no longer builds its collaboration state: edits are logged and replayed only when something needs that state. A first edit on a large workbook no longer waits seconds, and an editing session keeps its open-time memory. `Stylesheet` gains `same_state`.
- 4b01734: Editing many defined names in one `applyOps` call now takes time and memory linear in the number of names. Re-committing all 66,000 names of a large workbook used to exhaust memory.
- 3a4bf3e: Deleting a sheet turns references to it into `#REF!` in formulas, defined names, conditional formats and data validations, as Excel saves them; 3-D spans narrow. Chart spans no longer change when a sheet inside them goes. Undo restores the text.
- 4300eb0: Pictures and shapes stored inside an alternate-content wrapper now follow XLSX row and column edits too, every branch alike. A wrapper whose branches sit on different cells or hold anything but one anchor still refuses the edit.
- a04beaf: A drawing that a sheet names with extra leading slashes, or through several relationships, is read once, so its charts and drawing objects are no longer listed several times, and such a workbook no longer fails to open with too many charts.
- 4955aa3: A conditional format whose fill names two different colors paints no fill, and a rule the calc engine cannot evaluate in full paints nothing. A cell with rich text runs takes only the fill. Rust: `DifferentialFormat` gains `is_released_reading_of`, `Stylesheet` gains `dxf_fill_colors_differ`, and `xlsx_calc::EvalContext::has_unhandled_unsupported_function` is public.
- 22d36b3: Collaborative state saved by 0.5.1 for workbooks with empty boolean cells opens again.
- 763916f: Number format codes in styles and chart caches are read and written as `ST_Xstring`, as Excel does: its `_x000a_` line break reads as a line break, any format set through the API saves as valid XML, and a literal `_xHHHH_` round-trips.
- 5d3376b: Committing a shown formula unchanged keeps it a formula when it references another workbook (`[1]Sheet1!A1`) or was stored with a leading `=`, which now shows one `=` and calculates. Typing into a Text-formatted cell still enters text, as in Excel.
- 14b82ff: Shown and returned formula text drops Excel's storage prefixes (`_xlfn.`, `_xlws.`, `_xlpm.`, `_xleta.`): the formula bar, `readCells`, structured export, defined names, conditional formats, agent reads and Python `formula()` give `=SEQUENCE(2,2)`. Saved files keep the prefixes; re-committing a shown formula leaves the cell unchanged.
- 9d433be: Formulas written in BetterOffice that use newer Excel functions (XLOOKUP, IFS, LET, LAMBDA, FILTER and others) are saved with the `_xlfn.` prefixes Excel expects, so Excel no longer opens them as #NAME?. Unedited formulas keep their exact text.
- f001b4e: An XLSX column insert no longer refuses when column formatting reaches the last column: formatting pushed past the edge is dropped, as Excel does; content there still refuses. A column inserted inside a uniform width or hidden run takes that run's width. Last-row heights likewise.
- 66d3f7d: Inserting or deleting XLSX rows or columns now moves pictures and shapes with their cells on save, as charts already move. An edit that would leave one where a save cannot place it, such as an object wholly inside deleted rows, is refused.
- 711c41a: Opens workbooks faster while preserving compatibility with existing collaboration states and snapshots.
- 5797065: Loads collaboration support and presence UI only when collaboration is configured. Default editor opens download less JavaScript, while collaborative sessions retain synchronization and presence behavior.
- 9fa3613: Reduces the default worker editor download by loading PNG rendering on the first PNG export. PNG export remains available without changing editor or session APIs.
- 2b444de: The lean spreadsheet engine core used by the editor's worker no longer carries the peer snapshot code that only full-core edit peers use, making each editor open's WebAssembly download smaller. Recovery, collaboration and exports are unchanged.
- 6821205: Spreadsheet editor sessions no longer download and start a second, full copy of the spreadsheet engine when they decode their first font, saving about 2.9 MB of compressed download per open.
- 7b5ec3f: Sheet, defined and font names are read and written as `ST_Xstring`, as Excel does: an escape Excel wrote reads decoded, and any name set through the API, including control characters, saves as valid XML and reads back unchanged.
- db2fca1: `renderPng` now paints with the faces passed in `fonts`, as the wasm engine does, and rejects with `font-unavailable` when a supplied face cannot be used. The option was previously ignored.
- 0036740: `renderPng` with a bad range now rejects with the same `Error` and `bad range: ...` message on native as on wasm, not a plain string. A1 ranges are read in either case on every engine, as Excel does: `a1:b2` is `A1:B2`.
- ecedd9f: Conditional format rules and groups holding a nested element of the same name are now read whole, ending only at their own closing tag, so a later save no longer writes them truncated. Content after the nested closing tag is now read.
- 642b9b6: A save with no edit since open returns the file unchanged, also after an open that recalculated a full-calculation file, while the stored active sheet is shown and the archive is reusable. Applying a collaborative update or `recalculate()` counts as an edit.
- 9b6e233: Number formats now round displayed digits as Excel does, from the value at 15 significant digits: `0.00` shows 1.005 as 1.01 and `0.00%` shows 0.00035 as 0.04%, and fraction parts follow, in cells and in `TEXT`.
- f955a24: Number formats with commas after the decimal digits, such as `0.0,,"M"` and `#,##0.0,"K"`, now divide by 1,000 per comma in cell display and `TEXT()`, as Excel does. A comma after a literal or percent sign no longer scales.
- d12be21: Time formats with many fractional-second digits, such as `ss.` followed by dozens of zeros, no longer crash or show wrong digits. Seconds round to milliseconds as in Excel, and further digits show as zeros.
- 9d85035: Smaller WebAssembly core and faster `applyOps`. Operations whose `type` key is not first take a slower fallback, so put `type` first. Malformed operation JSON may report different errors. Apps sending their own operation JSON across package versions should send operations as this package serializes them.
- 421a628: Adds `headerFooter` facts to plugin `readCells` sheet entries: printable left, center and right sections and the active first, odd and even variants; null when a sheet has none. Workbook snapshots written by this version do not decode in 0.5.1. Rust `SheetEntry` literals must set `header_footer`.
- a9f5adc: XLSX text with no font of its own, including display-only hyperlink text, now names the workbook's Normal font (or Calibri) on screen and in PNG export, so canvas no longer falls back to a system sans-serif.
- 057f74a: Formula results and chart and rotated text geometry are now computed bit for bit the same on WebAssembly and the native engine. WebAssembly results are unchanged.
- abeaece: Workbooks saved with Excel's "Set precision as displayed" now round formula results to their displayed precision, as Excel does. Sessions of such workbooks saved by this version cannot be opened by older versions.
- 9ff8a3f: Protected cell entries now report `sheet-protected` with a localized message by default. Unlocked cells on protected sheets remain editable.
- ac02839: Spreadsheet sessions release their copy of the original file once crash recovery holds a checkpoint, saving memory equal to the file size. An unreadable checkpoint now fails recovery with a clear `checkpoint-unreadable` error.
- 4b9381b: A refused structural edit, such as a row insert a chart cannot follow, now shows why in the editor banner and says the workbook is unchanged, instead of "The cell entry before this could not be saved." Command results report it as `edit-unsupported`.
- 158dea3: Workbooks whose collaborative state exceeds its size limits are refused at open, as in 0.5.1, instead of opening and failing at the first edit.
- a3630d1: Renaming a sheet rewrites the conditional-format formulas that reference it, as Excel does. Rules from the file keep everything else they hold, undo restores them, and rules added in the session no longer block the rename.
- 8d59669: Pending proposals now survive structural edits and undo/redo by default. Targets and formulas rebase; optional `ProposalCell.stale` reports drift, and optional `Proposal.forceBlocked` hides force with a translated reason when deleted targets or unrewritable formulas prevent acceptance. Rust `ProposedEdit` literals must set `stale`.
- 9246d4a: Rich text written by Excel keeps its runs in `Workbook::cell_text_runs`: font family, scheme or charset, other run properties and phonetic guides no longer make the string plain. Replacing text in such a cell now says it holds rich text.
- 0422127: `ROUND` now matches Excel on values that sit at a decimal tie or carry more than 15 significant digits: `ROUND(1.005,2)` is 1.01 and `ROUND(1000000000000000+0.75,0)` is 1000000000000000.
- 00744bc: On-screen XLSX columns now match Excel's widths: stored widths no longer gain extra padding, and widths count in the workbook's Normal font digit instead of always Calibri's.
- b5f3ca2: Smaller WebAssembly core: sorts that run once on open, save or metadata writes share one implementation.
- 146b879: After two row or column edits in one save, a shared formula with a gap is no longer written back as a different formula. A group whose members moved unevenly, or fall outside the written range, is now written with each cell's own formula.
- 6dfe1b3: Renaming a sheet to a name holding a character XML cannot carry is refused as an invalid step when a formula, defined name or hyperlink references the sheet, instead of writing invalid XML; unreferenced sheets still take any name.
- e519913: Sheets whose first sheet view sets `showGridLines="0"` render on screen without gridlines and keep the setting on save. Print gridlines still follow the `gridlines` argument. Rust `SheetFormat` gains `hide_gridlines`.
- 9d9de00: Sorting a range and copying formats now keep each cell's own style, so default cells no longer pick up a look-alike style with extra settings and sorts no longer add new styles to the workbook.
- e200f5e: Speeds up style patches and number format changes on bounded ranges in standalone workbooks. Enabled by default, with the same saved files, updates and undo behavior.
- df287ec: `SUBTOTAL` and `AGGREGATE` now skip other subtotals inside their ranges, so grand totals over grouped data no longer count the group subtotals twice.
- 9113fc7: A table or comments part that a sheet relates several ways is read once, so tables are not listed twice, comment counts are not multiplied, and such a workbook no longer fails to open with too many tables.
- be0f1ae: A table cell whose own font has no color, in a workbook whose normal font has one, keeps its automatic text color instead of the table style's, as Excel prints it.
- 06ef552: Excel tables now render their built-in or workbook-defined table style by default: header, total, banded and first or last column fills, font colours and bold. Breaking: Rust `Table` gains a public `style` field, so struct literals must set it.
- 8001b2f: `TEXT` now formats text that reads as a number or date, as Excel does, so `TEXT` over a cell holding "November 2025" with a date format gives the formatted date.
- 5ee5cd3: Formulas calling a function the engine does not know keep the value Excel saved, even inside IFERROR, and are listed as unevaluated with the function name. GAMMA, GAMMALN and FACT are exact at integers.
- 511f33d: Wrapped cells with mixed font sizes show their text up to the cell edge, including partially visible lines.
- 14251f8: Line breaks stored as CR LF or a lone CR read as one line feed, as in Excel, so table references to multi-line column names calculate instead of returning #REF!. Saves keep carriage returns in cell text, formulas and hyperlink tooltips.
- 916cbe2: Cell text decodes Excel's `_xHHHH_` escapes, so `_x000D_` reads as a carriage return, and saves write control characters the way Excel does. Opened formulas keep control characters; new ones store them as `CHAR(n)`, and chart caches over such cells save.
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

- e5718f5: Adds opt-in `protectedSheets: "allow"` to agent cell writes, formatting, sorting and find/replace. Protection is kept, and `protectedCells` reports edits through protection. The default remains `"refuse"`.
- 3d4b60c: Bar and column data labels sit where PowerPoint and Excel put them: past a negative bar's end for outside end, inside the bar for inside end and inside base, centred on horizontal bars, and centred by default on stacked charts.
- baf21df: Pie and doughnut data labels sit where PowerPoint and Excel put them: centred on their slice, just inside the rim for best fit and inside end, just outside for outside end, and in the middle of a doughnut's ring.
- acbd0df: Chart axes honour their tick label position: none hides the labels and gives the plot their room, high moves them to the far side of the plot, and a deleted category axis draws no labels.
- b1fb96b: A zero-valued bar or column's data label sits on the side its value axis gives it, including on a reversed axis, as for other bars.
- 23018b6: Dashboards that sum large data sheets with `SUMPRODUCT((range=key)*...*values)` inside array (Ctrl+Shift+Enter) formulas now calculate every cell instead of stopping with #NUM! partway through.
- f694c05: Dashboards whose `SUMPRODUCT` data columns contain a few formula cells now calculate every cell instead of stopping with #NUM! partway through.
- ef5eaa7: Formulas coerce currency text when workbook number formats supply currency evidence. Formula entry and formatting edits use the same evidence as recalculation.
- d8f4d03: INDIRECT now resolves references written in lowercase and in R1C1 style (`INDIRECT("R5C2", FALSE)`), and a formula pointing at a deleted cell on another sheet (`'Sheet'!#REF!`) shows #REF! as in Excel, instead of a blank or a stale value.
- 361b113: Adds `sheets[].visibility` to `readCells` results by default, including `unknown` when visibility cannot be determined. Exports the `XlsxSheetVisibility` type from both package roots.
- ae3902a: Keeps worksheet titles and sheet-qualified named-range titles in workbook properties current when sheets are renamed or moved. Preserves properties unchanged when their worksheet titles cannot be mapped reliably.
- f0f9ffe: Sheets styled on more than 65,536 rows now open, edit and save instead of failing with "worksheet row style count exceeded cap". Live collaboration on a sheet with more than about 333,000 styled rows is refused for now.
- 3b3af14: Dashboards that sum large data sheets with `SUMPRODUCT((range=key)*...*values)` now calculate every cell instead of stopping with #NUM! partway through.

## 0.5.0

### Minor Changes

- 43f168f: **Breaking:** Code that implements `WorkbookHandle` must add its new members, such as `moveRange`, `setHyperlink` and `listDefinedNames`.
- 165a4e1: Adds `xlsx_edit_defined_names` and `xlsx_list_defined_names` for workbook and sheet scoped names, including hidden flags. Adds typed defined name operations through `applyOps` and paginated `listDefinedNames` reads.
- 0148a86: `calculationStatus()` reports `budgetExhausted: true` when the last recalculation ran out of its budget, so an app can tell that the cells it could not evaluate kept their saved values.
- d72abd4: Adds chart discovery and atomic title and series edits, available by default. Use `charts` and `editCharts`, or the agents tools `xlsx_list_charts`, `xlsx_read_chart_text` and `xlsx_edit_charts`, to replace or remove titles, rename series and change category or value references on unshared chart parts.
- fd516a7: Adds conditional formatting: `conditionalFormats(sheet)` lists rules, and agents add or delete `cellIs` and `expression` rules with a differential format via `xlsx_list_conditional_formats` and `xlsx_edit_conditional_formats`. Structural edits that would invalidate session-authored rules are refused; source rules keep their geometry.
- c688743: Workbooks add `setHyperlink`, `removeHyperlink`, `moveRange`, a `setCellValues` step and a shared `calculation` context. Collaborative workbooks accept merges, freeze panes and hyperlinks, and `createAsyncCollaborationReplica` syncs replicas whose state lives in a worker.
- c688743: Keyboard navigation follows Excel by default: Ctrl/Meta+Arrow stops at data edges, Ctrl/Meta+A selects in two stages, Ctrl+End reaches the used range, and hidden rows and columns are skipped.
- c688743: Adds experimental `openWorkbookSession`, which keeps the workbook in a worker for async reads, version-checked edits, saving, per-viewport `call.frame` display lists and cancellation through `signal`.
- 5455c30: Adds the `@betteroffice/xlsx/worker` entry point with the worker session API: `openWorkbookSession`, `createWorkbookEditSession`, `workbookSessionRecovery` and their types. The root entry still exports them.
- e8619ae: The internal worker editing plumbing (edit peers, recovery helpers and command protocol types) is exported only from `@betteroffice/xlsx/worker`. The root keeps the public worker session API.

### Patch Changes

- efa2982: Charts draw a quoted or escaped `%` in a number format (`0.0"%"`, `0.0\%`, `0.0[$%]`) as literal text instead of scaling the value by 100 and adding a second `%`.
- 4858ff4: A long recalculation no longer ends the workbook session after 60 seconds: the engine reports progress while it works, so the 60-second watchdog only fires for a worker that has really gone silent, and edits queued behind the recalculation apply once it returns.
- 0158ba0: Adds `setAutoFilter` operations and `xlsx_set_auto_filter` to set, extend or remove worksheet filter buttons while preserving filter criteria. Sheet outlines include `autoFilter` by default; ranges overlapping tables are refused.
- 0690b4a: Formulas the recalculation budget cuts short keep their saved values under `IFERROR`, `ISERROR` and the other `IS` functions instead of showing the fallback, and show `#NUM!` when there is no saved value.
- 6b2d297: `CHAR` returns the Windows-1252 character for codes 128 to 159, such as an en dash for `CHAR(150)`, and `CODE` maps those characters back, as Excel does.
- 00f3792: Recalculation after an edit finds the formulas that read a cell through an index instead of scanning every dependency on the sheet, so a long chain such as a running total over 100,000 rows recalculates in time proportional to its length.
- 7337b7c: Structured references to a table column whose header starts or ends with a space, such as `Table1[[#This Row],[ Total]]`, resolve to that column instead of `#REF!`, and keep the space when the formula is rewritten.
- 4131734: Formulas that union references in parentheses, such as `RANK(A1,(B1:B9,D1:D9))` or `SUM((A1:A3,C1))`, now recalculate, and `AREAS` and `RANK.AVG` are supported.
- 31693d0: A scalar `XLOOKUP` over a lookup or result array the formula computes now answers instead of erroring, reads each reference argument once, and returns `#VALUE!` when the lookup vector's orientation does not match the result array, as Excel does.
- 4c020da: Conditional formats keep italic text: opening, saving and recovery preserve `<i/>` in differential formats, `DifferentialFormatInput` and `ConditionalFormatInfo.format` gain `italic`, and the agent conditional format tools accept and list it. Recovery data from earlier releases still restores.
- b0c4c69: Recovery checkpoints of large workbooks with long undo history no longer run out of wasm memory: each sheet state is written once. Checkpoints over the capture budget are refused while the session keeps working. Engine panics are logged.
- f9d9d72: Workbooks with sized hidden rows or columns checkpoint their recovery state again, and recovery keeps undo history after row inserts above row default styles. A checkpoint that cannot be captured is retried while the session keeps working.
- a5d5ad1: Worker editors joining a collaboration room merge queued remote updates in one worker command instead of replaying them one at a time. Custom async replicas can opt in through the optional `applyUpdateChunks`.
- 74a65da: Digits separated only by commas, such as `1,2,3` or `12,31,2024`, typed into a cell now stay text, as in Excel, instead of becoming a date. Month-name dates with commas still parse.
- fd516a7: Structural edits that would affect conditional format rules added or edited in the session are refused without changing the workbook. Saves retain differential-only styles, and rule colors resolve through workbook themes and indexed palettes.
- 7c7d619: Workbooks with more than 65,536 defined names open and recalculate. The name table is now bounded by 32 MiB of name and formula text, and edits that would grow it past that bound are refused without changing the workbook.
- b32f72c: Keep workbook edits in order when an edit waiting behind a read is joined by one submitted as the read settles.
- 0197c5d: End (and Shift+End) in the xlsx editor goes to the last visible cell with data in the current row, falling back to the used range's last column on an empty row, instead of the sheet's last column.
- e7bee5e: A workbook too large for the spreadsheet engine's memory now fails the session with an `out-of-memory` failure that says the workbook is too large, instead of a bare `trap` reading "unreachable", whether it runs out while opening or later.
- cee61bc: Recalculation now computes `RAND`, `FORECAST`, `FORECAST.LINEAR`, `GCD`, `LCM`, `EVEN`, `ODD`, `FACT`, `COMBIN` and `FIXED` instead of returning `#NAME?`, following Excel's argument truncation and error rules.
- a9de3a6: Exact-match `VLOOKUP`, `HLOOKUP`, `MATCH`, `XMATCH` and `XLOOKUP` no longer match a blank cell to a key of 0, "" or FALSE, so they return what Excel does (often `#N/A`, or a later match).
- c688743: Formulas, number formats and typed dates follow Excel more closely, edited saves keep untouched markup and styles, and opening, editing, scrolling and saving are faster.
- c688743: Renders stacked, logarithmic, scatter, bubble and 3-D charts, patterned fills, every border style, rotated and indented text, and sheets with hidden or very large row and column ranges.
- d082b81: Indented cells now start where Excel puts them: each indent level is three spaces of the workbook's normal font instead of one fixed width.
- 56a6424: The in-thread XLSX editor now calls `onChange` when a collaborator's edit changes the workbook, including a full-state update into a freshly opened replica, like the worker editor. `WorkbookHandle.onUpdate` listeners also receive `{ fromPeer }`.
- 6e68827: Navigation and typing treat a merged cell as one cell, as Excel does: Enter, Tab, arrows, paging and jumps land on a merge's top-left cell and step past it, and typing into a merge edits that cell. Adds optional `SelectionData.merge` and a `'merge'` lookup direction.
- 1b4e828: Opening a large workbook now reports progress while it is read, built and recalculated.
- 94295ef: Printed sheets now size rows and default columns as Excel's print does: rows without a height take the font's printed height, stored heights land on whole points, and unsized columns are as wide as the base width implies.
- 6c2f9c3: Worker-only workbook sessions no longer fail after 256 edits or selection moves without a recovery checkpoint. The session now checkpoints its recovery log itself, including headless sessions, and a checkpoint that fails reports a typed session failure.
- fd4922e: Opening XLSX files now rejects a workbook part with an unsupported main namespace or a non-workbook root instead of opening it, and the current document stays open.
- 60b97de: Recalculation now supports `RSQ` instead of returning `#NAME?`. `SLOPE`, `INTERCEPT`, `CORREL` and `RSQ` over ranges with no numeric pairs return `#DIV/0!`, as Excel does.
- c0a9c4b: Inserting or deleting rows or columns no longer blocks saving workbooks whose chart caches hold unmodelled content, such as per-point number formats. The cache is kept while its cells read the same; otherwise the refusal names the chart and series.
- 8a3684c: Workbooks with SUMPRODUCT over long, mostly empty ranges now recalculate to Excel's results instead of showing `#NUM!`.
- 87b5946: Worker editors now run `CollaborationProvider` in the workbook worker by default, batching incoming transport frames into one session command. Existing collaboration and awareness APIs remain compatible.
- 6057fec: Cells with Wrap Text now break into lines on screen and in print, at line breaks and between words, aligned within the cell. Rows without a set height grow to fit their wrapped lines, as in Excel.
- 60b801b: Arithmetic on text holding a year-first date, such as `2024-03-05` or `2024/3/5 18:00`, reads its date serial as Excel does. Text padded with non-breaking or other non-ASCII spaces stays text and gives `#VALUE!`.

## 0.3.0

### Minor Changes

- 80341ac: Expose opt-in operation profiles for XLSX edits and display lists, and PPTX layout, edits, and history operations.
- d1c6a55: Evaluate array formulas as arrays and spill them across the range they occupy. A cell stored as `<f t="array" ref="A1:G100">` now evaluates once and writes its whole rectangle instead of only its anchor, ranges and operators produce blocks, and single-argument scalar functions such as `TRIM` and `CLEAN` run once per element when they receive one. `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `CHOOSECOLS`, `CHOOSEROWS`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `EXPAND`, `DROP`, `TAKE` and `ANCHORARRAY` compute, `TRANSPOSE`, `INDEX`, `MATCH`, `ROW`, `COLUMN`, `MMULT`, `SUMPRODUCT`, `IF`, `IFERROR` and the numeric aggregates understand blocks, and `MAXIFS`, `MINIFS` and `LOOKUP` are implemented. Array constants (`{1,2;3,4}`) and omitted arguments (`INDEX(a,,2)`) parse. Over 165 recalculated corpus workbooks scored against Excel's own results, cell accuracy rises from 68.4866% to 86.4922% with the scalar functions this branch stacks on, and the workbooks scoring nothing at all fall from 36 to 20.
- 8132fe0: Add version-checked, all-or-nothing XLSX edit batches. `WorkbookHandle.version()`, `readCells()` and `findText()` return values, formulas and display text with the session version they were read at; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit cell inputs, formulas, number formats and style patches as one recalculated change and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `content-mismatch`, `overlapping-steps`, `locked-target`, `unsupported`, `invalid-step`, `limit-exceeded`) with the workbook untouched. Steps can guard each cell's value, formula or display text, the experimental `history: "none"` keeps a batch out of undo, and volatile functions see only the request's `nowSerial`. `XlsxEditorApi` gains the same operations, committing pending drafts, nudges and pastes first, rejecting with the newly exported `XlsxCommandAdmissionError` (`input-failed`, `gesture-active`, `document-replaced`) when that input cannot be written, a chart drag is unfinished or the workbook was replaced, and refusing with `read-only` while the editor is read-only. The Rust `Workbook` and the Python bindings expose the same API. Update observers now run after recalculation, cell batches, raw operations and proposal acceptance stage the authority change before adopting it, and `StaleProposalError` gains `targets` naming each drifted cell's sheet. Edits to cells that carry formats created in the same session now reach the shared Yrs state with the right format, and a value-changing `recalculate_all` notifies Rust observers with a new `UpdateOrigin::Recalculation` event that carries no update. The editor's cut now clears only the cells selected when it was accepted, and only while that workbook is still open and writable. The Rust `EditOperation` and `EditFailureCode` enums are non-exhaustive.
- d1c6a55: Evaluate `LET`, `LAMBDA` and the callback builtins. `LET` binds each name for the values that follow it and for the calculation, a name bound to a plain reference still reaches a callee that wants an area, and `LAMBDA` values are invoked by `BYROW`, `BYCOL`, `MAP`, `REDUCE`, `SCAN` and `MAKEARRAY`, with `BYROW`/`BYCOL` handing over each row or column as a reference. `TEXTSPLIT` splits a string into a grid, `TEXTJOIN` and `CONCAT` read every cell of a computed block, `COUNTIF`/`SUMIF`/`AVERAGEIF`/the `-IFS` family answer once per criterion given as a block while their ranges stay references, `VLOOKUP`/`HLOOKUP`/`XLOOKUP` answer once per key, and `INDEX` with a zero or omitted index returns a whole row or column. An array builtin called from a cell the file did not mark as an array formula now evaluates instead of reporting `#NAME?`. Over 165 recalculated corpus workbooks scored against Excel's own results, cell accuracy rises from 86.4906% to 87.6274%, and the workbooks scoring nothing at all fall from 20 to 15.
- adb8999: Add read-only structured export for XLSX. XLSX exports bounded sparse worksheet content and Markdown with positional anchors, formulas, stored values, formatted text, explicit hidden-content options, and omission diagnostics. Export reads stored values. `WorkbookHandle.exportStructured()` and `exportMarkdown()` return the content with the session version it was read at, or a typed refusal (`invalid-scope`, `invalid-options`, `limit-exceeded`) with `target` naming the sheet or `null`; `exportXlsxStructured`, `exportXlsxMarkdown` and `renderXlsxMarkdown` work from bytes or content without a session, reading bytes as stored with no clock. Sheet anchors carry the `sheetId` edit batches take in that session (`sheet:{index}` for bytes) beside the descriptive index and name, so a cell or range anchor's sheet id and A1 are its batch target at the exported version. Cells carry a typed value, the formula, the engine's display text, the number format and merge membership, and formula results are marked `unverified`, `missing` (none stored and nothing calculated since), `uncertain`, `cycle` or `limited`; sheets list merges, tables, hyperlinks, hidden row and column spans, and charts, pictures and shapes as placeholders with alt text and source-part provenance; defined names are listed read-only. Hidden sheets, rows, columns and names are opt-in, and sheets whose visibility is unavailable (a model handed to `Workbook::from_model`, a replica's peers) are excluded as unknown unless added in the session; drawing objects keep their grid anchor while the rows and columns under them have not moved. `maxCells` and `maxBytes` stop at a complete record with `truncated`, and so does a retained part past a parser cap or the export's inspection budget. Markdown renders one labelled grid per sheet within row, column, cell and byte limits, escapes all document text and keeps it on one line, links hyperlinks only to `http`, `https` and `mailto` destinations checked after entity, percent and whitespace decoding, uses escaped HTML tables for merges, and returns the anchor of every `<!-- xlsx-export:N -->` marker. The Rust `Workbook` and the Python bindings expose the same API, and the renderer and exporter share the row and column visibility rules. `recalculate_all` now also moves the version, with a `Recalculation` event, when it changes which cells are in a cycle or at a limit, or on the first calculation of a file that stored formulas without results, so one version never exports two different contents.
- bcc90ba: Add a format-owned text search API for formatted workbook cell values.

### Patch Changes

- 6c30f4a: Draw charts closer to Office: an overlaid legend sits on the plot and a side legend is laid out from its font, number formats apply their sections, stacked category labels break onto lines, series fills keep their opacity, a value-axis title stands on its side and its ticks start at the minimum, line points sit in the middle of their categories, unstyled markers take Office's size and symbol, a gridline whose `spPr` draws no line is hidden, line and scatter labels go where `dLblPos` says, chart text is centred where the plot geometry centres it, and a lone bar series varies its colours unless `varyColors` is `0`.
- 9639a6b: Charts whose cached data names a very large point index no longer allocate a slot for every index up to it, which let a small chart use hundreds of megabytes and run WebAssembly out of memory. A cache now spans no more than its `c:ptCount`, points past it are ignored, and empty slots between points count against the chart's point limit; missing points still draw as gaps.
- e7f4868: Honor Text cell formatting when entering values, including numeric strings, booleans, and formula-looking text. General cells retain Excel-style input coercion. Apply the same format-aware behavior to cell assignments, batches, and proposals.
- d1c6a55: xlsx: recalculation now supports `SUBTOTAL`, `AGGREGATE` and `XMATCH`. `SUBTOTAL` selects one of eleven aggregates by code. `AGGREGATE` adds `LARGE`, `SMALL`, `PERCENTILE` and `QUARTILE` on top, and its error-ignoring options recompute over the cells that are not errors. `XMATCH` supports exact, next-smaller and next-larger match modes and a reverse search.
- 3153c95: xlsx: row heights stored against a cached `sheetFormatPr/@defaultRowHeight` render at the height Excel recomputes for a Calibri normal font
- ae8c931: Keep the value a workbook already carries when recalculation names a function outside the engine's function table, so a sheet built on such a function renders the numbers its authoring app computed instead of `#NAME?`; a formula with no cached value still reports the error, and a supported function still overwrites a stale cache. Text that outgrows its cell now spills over the blank cells beside it, towards whichever side its alignment points, stopping at the first neighbour that draws something, at a merge, and at the edge of the laid-out columns; wrapped, shrink-to-fit, merged and non-text cells stay boxed.
- 6bd3783: xlsx: recalculation now reads an argument that computes an array wherever a range is accepted, resolves whole-row and reference-range references, and answers per element where Excel does. Together with twenty-three functions that had no implementation — `DATEVALUE`, `FV`, `TREND`, `FREQUENCY`, `YEARFRAC`, `NORM.DIST`, `ADDRESS`, `HYPERLINK`, the `.INTL` workday pair and the `-A` aggregates among them — this covers the idioms real workbooks are built from: `MEDIAN(IF(range=key,range))` and the other CSE aggregates, `INDEX(data,MATCH(key,a&b,0))` over concatenated keys, `AGGREGATE(15,6,ROW(range)/(range=key),n)` for the nth match, `SUMPRODUCT(--(range=key))`, `ROWS($1:1)` as a running counter, and `AA9:INDEX(AA9:AH9,n)` as a computed endpoint.

  `INDEX` now picks its reference or array form from its first argument as Excel does, `MATCH` answers once per key, and a formula whose result is an empty reference stores 0 rather than staying blank. A whole-column reference costs the rows the sheet actually reaches, so a handful of `COUNTIFS(F:F,…)` formulas no longer exhaust the recalculation budget and leave the rest of the workbook reporting `#NUM!`.

  On the 165-workbook calculation benchmark, which strips cached values and compares against Excel's own full rebuild, this moves the corpus from 92.0076% to 99.5993% of cells matching Excel — 133 of 165 workbooks now match exactly, up from 49 — with no workbook regressing. LibreOffice scores 85.8713% on the same corpus.

- c01cc85: xlsx: recalculation keeps a hostile workbook inside its work and memory budget, so a formula that would exceed it stops early and keeps its cached value instead of running for minutes or exhausting memory: array builtins, callbacks, lifted calls, sorts, blocks of lookup keys, `SUMPRODUCT` broadcasts and array-formula fills charge their work before doing it, the text a formula builds or copies has its own byte budget per formula and per recalculation, a spill that shrinks retires only the cells its old rectangle stores, and an array formula the budget refuses keeps its rectangle and cached cells. `MAKEARRAY` charges its cells once, so a 600,000-cell block that fits the budget now evaluates instead of returning `#NUM!`.
- 0f23444: Resolve `ROW()` and `COLUMN()` against the calling cell, and treat `ROW`/`COLUMN`/`ROWS`/`COLUMNS` of a reference as the positional queries they are. Recalculation now tells the evaluator which cell it is evaluating, so the referenceless forms answer that cell's own 1-based row and column — the shape `OFFSET($E$6, ROW()-ROW($BP$6), 0, 1, 48)` builds its offset from. Asking where a reference sits reads nothing from it, so such an argument no longer creates a dependency edge: a cell holding `ROW($X$1)` at `$X$1` computes instead of being reported as a cycle and zeroed, and a computed argument such as `ROW(OFFSET(A1,B1,0))` is still tracked for the cells it reads. The one-argument forms, and every context built without a calling cell, are unchanged.
- 21d83b3: Keep a column style attached to its columns through an edit, and make it part of what identifies a workbook. Inserting or deleting columns now moves the `<col>` runs with the cells: a run the insert splits widens over the new columns, a run to its right shifts, and a delete clips a run to the columns that survive and drops one it consumes whole. The collaboration fingerprint hashes column styles at the current schema version, so two peers whose workbooks differ only there no longer share a session and render differently; a workbook that declares no column style keeps the fingerprint every earlier release computed, and one that declares some carries that pre-change fingerprint in its accepted set, so saved snapshots still attach. A worksheet may declare at most 65,536 style-bearing `<col>` runs, refused as `TooManyColumnStyles` in the shape of the existing cell, hyperlink and chart caps.
- 21d83b3: Give a cell the format its column declares. A `<col>` run's `style` is now parsed, including on a run that sets no width, which every declaration used to be dropped from, and a cell with no `s` of its own takes it. A column style that names a solid fill now paints the whole column, so a sheet tinted through its columns arrives tinted instead of white, and a column filled white covers the gridlines Excel covers there. A cell's own style still wins, and an unsized row fits its content through the column style when the cell names none. On the eight XLSX fidelity samples this moves `bootstrapping-calculator` from 0.72960 to 0.90937 and `wazobia-valuation-model` from 0.88167 to 0.90700, with the other six unchanged and every page range still exact. Column styles stay a render projection: nothing is written back, so an untouched sheet still re-serializes byte-identically.
- 91554bf: Restore inherited column formatting on undo and redo of structural edits. History retains the original ordered column-style runs, including overlapping, clipped and entirely deleted runs, so restored columns and sheets render with their original formatting.
- d1c6a55: xlsx: recalculation now supports `LINEST` over one or more predictors, with the full statistics block its fourth argument asks for, and a scalar cell reading an array-only result through `INDEX` now evaluates it as an array instead of returning `#VALUE!`. The fit uses Householder QR rather than the normal equations, so a polynomial design such as `LINEST(y, x^{1,2,3,4,5,6})` stays conditioned. On the 165-workbook calculation benchmark this takes `sheetpedia-def4407b7c16` from 0 to 1989 of 1989 cells and `sheetpedia-c70e22c95a64` from 36 to 93 of 97, moving the corpus from 88.4700% to 90.1053% of cells matching Excel with no workbook regressing.
- ddbfd29: Add `MMULT` to the XLSX formula engine. The matrix product requires `cols(array1)` to equal `rows(array2)`, gives `#VALUE!` for a dimension mismatch, and propagates an argument's error. `MMULT` returns the whole product as an array, which spills from a dynamic-array formula and fills a legacy array formula's range.
- b56efb3: Open workbooks that declare a negative column width. A `<col width="-0.42">` has no extent to render, and the whole workbook was refused with `workbook contains an invalid column width` rather than the one column narrowed. A negative width now collapses to zero exactly as a hidden column already does, while the authored attribute is left alone so the worksheet part still saves byte-identically. Sample sheetpedia-91e613e07d4c went from failing to capture to 0.7294; no other sample in the 208-sample xlsx fidelity corpus changed by a single bit.
- b4db492: xlsx: a row with no explicit height now fits the workbook's normal font. A cell that names no style used to be measured at a fixed 11pt while the text in it was drawn at the normal size, so a workbook whose normal font is Arial 10 or Calibri 12 got a row grid that disagreed with its own text. When printing, the row fit and the text now read the same resolved face, so the two cannot diverge.
- 65f0ce9: Add `OFFSET` to the formula engine. It returns a reference, not a value, so it feeds every area-taking function — `SUM`, `AVERAGE`, `VLOOKUP`, `MATCH`, `INDEX` and a nested `OFFSET` all accept one. `height` and `width` default to the anchor's own extent and may be negative, extending the rectangle back from the shifted corner; a zero size or a rectangle that leaves the sheet is `#REF!`, and a multi-cell result used as a scalar is `#VALUE!`, matching the engine's existing no-implicit-intersection rule for bare ranges. The dependency graph carries the exact resolved rectangle whenever the offsets and sizes are literal, so a downstream cell recalculates when its real target is edited; where an offset is computed the target cannot be known before evaluation, so the calling cell is marked volatile rather than left reading stale values.
- 6d28c9d: Add `RANDBETWEEN` to the XLSX formula engine, where it previously read `#NAME?`. Its rounding was measured against Excel over 400 draws per case: a raw `bottom > top` is `#NUM!` before any rounding, the draw spans `ceil(bottom)` through `floor(top)`, and a span that rounds away to nothing yields `ceil(bottom)` — so `RANDBETWEEN(1.2, 3.8)` draws 2 or 3, never 4. The dependency graph already treated the name as volatile, so such cells re-draw on every recalculation. The stream is seedable through `EvalContext::rand_seed` for reproducible output; unseeded, each evaluation context takes a fresh stream from a process-local counter, so sibling cells differ and a run that evaluates in the same order replays the same draws.
- d1c6a55: xlsx: `RANK`, `RANK.EQ`, `RANK.AVG` and `MATCH` given a range of values now answer one result per value instead of a single error, which is the shape the classic `LOOKUP(2, 1/(RANK(col,col,1)=n), col)` sorting idiom depends on. Their reference argument stays a range. On the 165-workbook calculation benchmark this takes `sheetpedia-eb5de1652388` from 133 to 945 of 946 cells, moving the corpus from 90.1053% to 90.7508% with no workbook regressing.
- dfb5c82: Fit every unsized row to its tallest content, and read an `<xf>` whose `applyX` flag is simply absent as applying its indexed font, fill, border and number format. A row with no `ht` now takes the height Excel gives it — measured off Excel's own renders as `1.4615 × point size − 2.0769`, snapped to Excel's quarter-point grid, which reproduces Calibri 11 at 14.0pt and Comic Sans MS 24 at 33.0pt exactly — while `sheetFormatPr/@customHeight` still pins every unsized row at the declared default and an authored `ht` still wins. A `defaultRowHeight` declared without `customHeight` is the cached hint Excel recomputes, so a row with content there takes its fitted height outright; a sheet that declares none keeps its font-derived default and only taller content grows a row. Together with the `applyX` reading, which follows ECMA-376 §18.8.45 and leaves an explicit `applyX="0"` holding its facet back, a sheet whose 24pt and 30pt headings carry their font through an `applyAlignment`-only `<xf>` now paints those headings in rows tall enough to hold them: sheet content height on the `vietnamese-lunar-calendar` sample moves from 647px to 1010px against Excel's 1013px. Row heights stay a render projection — a fitted height is never written back, so an untouched sheet still re-serializes byte-identically.
- d1c6a55: xlsx: recalculation now supports `QUOTIENT`, `SERIESSUM`, `ISEVEN`, `ISODD` and `INDIRECT`. `INDIRECT` resolves as a reference as well as a value, so it works as the argument to `SUM`, `INDEX` and the other range-taking functions; it accepts only a reference-shaped string, so the text cannot smuggle in another call. On the 165-workbook calculation benchmark this takes `sheetpedia-9b13ef8593b1` from 0 to 2886 of 2916 cells and `sheetpedia-58e0d15358b7` from 0 to 28 of 28, moving the corpus from 68.4866% to 70.8031% of cells matching Excel with no workbook regressing.
- d1c6a55: Print built-in number formats 14 and 22 with the two-digit year Excel gives them. Both were mapped to a four-digit year (`m/d/yyyy` and `m/d/yyyy h:mm`); ECMA-376 §18.8.30 gives each a two-digit one, and Excel 16.112.3 prints `1/1/22` and `1/10/24 20:37`, matched cell by cell against its own PDF exports over 1201 dates in 33 of the 208 xlsx fidelity samples with no counter-example. Format 14 is the most common format code in that corpus, carried by 43 samples. 34 samples move, none down: sample sheetpedia-d72939b08fd0 0.6327 → 0.6390, sheetpedia-441e60078db9 0.6331 → 0.6395, sheetpedia-26bb0bfaf865 0.5664 → 0.5727, sheetpedia-1c26b6e9518d 0.6629 → 0.6678, sheetpedia-9eaec72339d9 0.6647 → 0.6690, betteroffice-workbook 0.9004 → 0.9030. Together with the `_xlfn.` prefix fix on the same branch the corpus mean goes 0.7371 → 0.7375 over the 205 scored samples. The `Date` number-format mutation still maps to built-in 14, so its proposal preview now reads `7/1/26`.
- 9a6cdd5: Restore persisted collaboration snapshots after the recalculation performed on open. Recalculation dirties saved formula caches without creating an authored edit; snapshot adoption now uses the authority's existing pristine-state check, while real local edits and incompatible workbook structures still prevent replacement.
- d1c6a55: Read `xl/tables/*.xml` into the workbook model and resolve structured table references in formulas. `Table[]`, `Table[Column]`, the `#All`/`#Headers`/`#Data`/`#Totals` bands, `[#This Row]` with its `@` shorthand, and a `[[First]:[Last]]` column span all resolve to a live area, so `VLOOKUP`, `SUMIFS`, `AVERAGEIFS` and `OFFSET` see a range rather than a copied block, and the dependency graph reads the exact rectangle each reference designates. `INDEX` now yields a reference too, so a zero or omitted index keeps a whole row or column addressable.

  Measured on the 165-document Excel-rebuild calculation corpus: 90.1053% -> 91.3557% (+1,573 cells), twelve zero-scoring documents down to nine, no document regressed. Unmodified packages still re-serialize byte-identically (165/165) and recalc-save-reopen stays stable (165/165).

- 6d28c9d: Add `TANH` to the XLSX formula engine. Workbooks calling it previously read `#NAME?`; it now returns the hyperbolic tangent, coercing its argument like the other one-argument math functions (blank → 0, `TRUE` → 1, non-numeric text → `#VALUE!`).
- 6c30f4a: `TEXT` formats dates with the workbook's date system, so 1904-based workbooks no longer show dates four years off.
- 35f9cec: Recognise `TRANSPOSE` in the formula engine. It swaps the rows and columns of a range, array or scalar, with a blank cell transposing to `0`; errors propagate.
- d1c6a55: xlsx: recalculation now supports the trigonometric family (`SIN`, `COS`, `TAN`, `SINH`, `COSH`, `ASIN`, `ACOS`, `ATAN`, `ATAN2`, `DEGREES`, `RADIANS`), linear-fit statistics (`CORREL`, `SLOPE`, `INTERCEPT`, `COVARIANCE.P`, `COVARIANCE.S`), order statistics (`PERCENTILE.INC`, `QUARTILE.INC`), week numbering (`WEEKNUM` including the ISO type 21, `ISOWEEKNUM`) and delimiter splitting (`TEXTBEFORE`, `TEXTAFTER` with instance counting from either end, case-insensitive matching and an if-not-found fallback). On the 165-workbook calculation benchmark this takes `sheetpedia-441e60078db9` from 306 to 879 of 918 cells and `sheetpedia-8dc99d663d40` from 12 to 380 of 636, moving the corpus from 86.4906% to 87.3023% of cells matching Excel with no workbook regressing.
- c01cc85: xlsx: whole-column and whole-row references count the blanks past the used range again, so `COUNTBLANK(A:A)`, `COUNTIF(A:A,"")`, `COUNTIFS` and `TEXTJOIN(",",FALSE,A:A)` match Excel and `VLOOKUP`/`HLOOKUP` can return a column or row past the data. `SUMIF`, `SUMIFS`, `AVERAGEIF` and the other criteria functions, `SUMPRODUCT` and `CORREL` pair whole references on different sheets, or with an anchored value cell such as `SUMIF(A:A,"",Sheet2!B1)`, row for row, and `SUMPRODUCT` and `MMULT` over whole references return a value or `#VALUE!` instead of panicking.
- d1c6a55: Resolve the `_xlfn.` prefix Excel stores on post-2007 functions. Excel writes every function added after the 2007 grammar under `_xlfn.`, and the worksheet-only subset under `_xlfn._xlws.`, so a stored `_xlfn.TEXTJOIN` never matched the builtin table and recalculated to `#NAME?` even though TEXTJOIN is implemented. The prefix is now stripped before the lookup, so `TEXTJOIN`, `CONCAT`, `IFNA`, `IFS`, `SWITCH`, `XLOOKUP`, `RANK.EQ`, `STDEV.P` and `VAR.S` compute under their stored names. 25 of the 208 xlsx fidelity samples store such a name. Most already displayed correctly because recalculation keeps Excel's cached value for a function name outside its function table, so the change is visible only where that cached value was absent: sample sheetpedia-517dc2896b7e 0.6141 → 0.6147, sheetpedia-f155b9332371 0.9177 → 0.9178, sheetpedia-9eaddd49cfb3 0.9162 → 0.9162, sheetpedia-6f3940c8975e 0.7614 → 0.7615, sheetpedia-06dfb94ff719 0.5785 → 0.5785.
- b56efb3: Print sheets that declare a zero default row height. A sheet that hides every unsized row writes `zeroHeight="1"` next to `defaultRowHeight="0"`, and the print-metrics validator required a default row height of at least one point, so such a workbook reported `viewport must have finite positive dimensions` and never rendered at all. Zero is now accepted, exactly as a zero default column width already was; rows carrying an explicit `ht` keep their height and unsized rows collapse. Sample sheetpedia-738df30d7382 went from failing to capture to 0.7516; no other sample in the 208-sample xlsx fidelity corpus changed by a single bit.
- b56efb3: xlsx: a sheet declaring `sheetFormatPr/@zeroHeight` now hides the rows that carry no height of their own, as Excel does. The attribute was read nowhere, so those rows took a fitted or default height and rendered visible.

## 0.2.1

## 0.2.0

### Minor Changes

- fb06233: Add font-aware range printing with device-specific grid geometry and optional print gridlines. Paint cell and preview fonts at their declared point size in print and raster output, and scale on-screen canvas text by the same points-to-pixels factor, so default-zoom cell text grows by roughly a third and pixel-based consumer tests shift, with consistent text alignment across canvas and raster rendering.

### Patch Changes

- 5069ad2: Keep accepted spreadsheet proposals undoable in collaborative sessions, preserve pending proposals through remote edits, and require a refreshed review when calculated previews change. Reject document suggestions that overlap partially tracked text. Existing public signatures and wire fields remain unchanged.
- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- d926fb0: Correct tint proportions in shared OOXML color resolution so lighter theme colors blend toward white as authored.
- cae162d: Drop redundant buffer copies around the wasm boundary and per collaboration update.
- 8a27bb7: Keep unmodeled row, column, and cell markup on edited sheets. A save now
  patches only the cells, rows, and columns an edit changed instead of
  reserializing the sheet, so the rest of the sheet survives byte for byte. Sheets
  whose rows or cells lack `r` attributes or arrive out of order, and sheets replayed
  from collaboration updates, are still reserialized.
- 7f062e0: Render print ranges with hidden default columns while preserving explicitly visible column widths.
- 0c5c4fc: Use workbook-specific indexed color palettes for cell fills, text, borders and formatting controls, preserving them through collaboration and XLSX saves.

  Preserve empty palette entries and reject invalid model colors before saving.

- 5798031: Load Excel shared formulas by expanding followers into plain cells with correct absolute and relative references, so they evaluate and save with correct values. Shared-formula markup is not written back: an edited sheet writes each follower as its own formula.
- 13016f2: Support whole-column formula references such as `VLOOKUP(..., S:V, ...)` with limits: narrow hits evaluate without materialising the column, but wide aggregates such as `SUM(A:XFD)` return `#NUM!`, and every lookup miss scans the full column height against the shared per-recalculation budget, so a workbook with many misses can turn later formulas `#NUM!`.
- e8c4f5b: Fix opening large workbooks and workbooks with high-precision theme colors while preserving collaboration update limits.

## 0.1.0

### Minor Changes

- 56fde13: A chart frame is now addressed by the drawing anchor it sits at rather than by the chart part behind it. Two anchors in one drawing may point at one `chart1.xml`, and both frames used to publish the same `ChartRegion.id`: hit-testing the second one and dragging it moved the first, the selection outline snapped to the first, and the workbook then refused to save at all because one part matched two charts. Each frame now carries its own id, so a drag moves the frame that was picked up and a save writes each anchor back where it sits.

  `ChartRegion.id` is `"<drawing part>#<anchor index>"`, opaque, and never a chart part path. `WorkbookHandle.moveChart`, `Workbook::move_chart` and `Op::SetChartAnchor` all take it.

  An anchor index names a position in a drawing, not an object, so an op stored against one outlives the structure it was recorded against: another editor that adds, reorders or removes an anchor renumbers every ordinal after it. `Op::SetChartAnchor` is therefore a compare-and-set — it carries `part` and `from`, the chart part and anchor the frame held when the op was recorded, beside `to` — and replay onto a drawing whose anchors have shifted is refused rather than landing on whichever frame now sits at that ordinal. The refusal is the typed `Error::ChartFrameShifted`, so a host replaying a stored log can drop that op and carry on instead of matching on prose. Two frames pinned to byte-identical anchors _and_ backed by one chart part are the only case left that the guard cannot tell apart, and they are interchangeable: same part, same rect.

  A worksheet that reaches one drawing through two relationships now walks it once; following each separately emitted every anchor twice, and the twins then shared an ordinal.

  The refusal that protects a shared chart part is unchanged in strength, only re-expressed per anchor: a save still demands that every frame a sheet carries match exactly one frame the source sheet was read with, that none be dropped, that none be carried twice, and that sheets sharing a part or a drawing agree on what it holds.

- fe1145a: A chart on a worksheet is now a selectable object instead of a picture the click falls through. Every frame publishes each chart's id, rect, clipped hit area and whether it can be repinned, and chrome resolves a press against that frame's own regions, so the answer cannot drift from the pixels. Clicking a chart selects it and outlines it; dragging it, or nudging it with the arrow keys, slides it through the op log as one undoable edit; and the moved anchor — cell and EMU offset alike — is written back into the drawing part on save, synthesising the `colOff`/`rowOff` a drawing omitted rather than saving a move that lost half of itself. Clicking off the chart restores the cell selection, and while a chart is selected the keyboard no longer reaches the cells hidden behind it.

  A chart the renderer could not draw is selectable too: it degrades to a placeholder but still occupies its space, so it stays an object that can be picked up and moved out of the way.

  Two limits worth stating. A chart pinned by an absolute anchor can be selected but not moved: its position lives in attributes the writer cannot rewrite, and the frame reports this as `movable: false` so the UI never offers the drag. And moving a chart is a standalone-session edit — chart state syncs as one blob per sheet, so a collaborative session refuses it exactly as it refuses freeze panes and hyperlinks.

  Minor rather than patch: `DisplayList.charts` changes its element contract. The elements gain `id`, `rect`, `clip` and `movable` beside `placeholder`, and lose `Eq` on the Rust side, so anything that _constructs_ one must be updated — `ChartA11yAttrs` survives only as an alias for readers. `Op::SetChartAnchor` is a new variant and breaks exhaustive matches on `Op`.

- 5989039: Dragging a chart works in a collaborative session. It used to fail outright with "structural operations are unavailable in collaborative mode", because repinning a chart sat in the structural list beside inserting a row — so the feature could not work at all in the mode the collaborative demo runs in.

  A chart anchor is not workbook structure. What is frozen is now what a chart _is_: the drawing anchor it sits at, the part behind it, the references it reads, and the shape of that anchor — its kind, its `editAs` mode, a one-cell extent, an absolute position. Where a grid-anchored chart sits travels through the shared document like any other edit, and a peer picks it up the same way it picks up a cell.

  Two things follow from letting an anchor merge, and both are worth knowing.

  An arriving anchor is judged only on what is true of it whatever grid it sits over: offsets in range, corners in order, extents positive. Whether it resolves to a rectangle with room to draw depends on the column widths it spans, and those are replicated too — so that question is settled where the chart is drawn, not where the update arrives. Collapsing the columns under a chart while someone else drags it leaves both replicas holding the same workbook; the chart simply has nowhere to render, which is what collapsing those columns asked for.

  One drawing anchor is one element however many sheets point at it, so a drag repins every sheet holding it, and a workbook read back from the shared document always shows them agreeing. Where two sheets have been written separately, the first in sheet order supplies the anchor.

  Chart state is one value per sheet, so two people dragging different charts on the same sheet keep only one of the two drags. The replicas agree on which; nothing is corrupted and no one is disconnected. Dragging the same chart at once already resolves to a single anchor.

### Patch Changes

- 692f2c7: Upgrade the XLSX raster backend to tiny-skia 0.12 with deterministic PNG encoding.
- ab39d50: The active tab now survives a round trip. Opening a workbook reads `activeTab` from the first `workbookView` rather than always starting on the first sheet, and saving writes the selection back — patched into the preserved `bookViews` where the source has one, emitted where it does not. An `activeTab` past the last sheet falls back to the first, and a save that leaves the active sheet alone still returns the source bytes untouched.
- 0f1ae6b: Classic charts are now part of the workbook model rather than an opaque preserved part. Their series, category and title references follow row and column edits, sheet renames and sheet removals the same way cell formulas do, the cached points beside each reference are regenerated from the edited workbook, anchors move and resize according to their `editAs` mode, and the chart part is patched in place so unmodelled chart markup survives. Structural edits on a workbook whose charts are all covered are no longer refused; a ChartEx part, an unclaimed chart part, a pivot-sourced or externally cached chart, a `sqref` extension reference, and a cache beside a reference that is not a direct one-dimensional range still refuse them. Charts are preserved from the package they were read with; creating one is not supported, and a chart-bearing model with no source package is refused rather than saved without its charts.
- d143a82: Worksheet charts now render in both the browser canvas and native PNG output. Two-cell, one-cell and absolute anchors follow worksheet geometry, including hidden rows and columns, viewport scrolling, partial visibility and frozen panes. Charts use the shared chart geometry, chart paths have matching fill and stroke behavior in both backends, and visible charts now carry screen-reader labels. Charts paint above cells, gridlines and proposal ghosts, while frozen-pane dividers and the editor's selection, presence and editing overlays remain above them. A frame that would exceed 65,536 chart operations is refused with a visible rendering error instead of returning a plausible-looking partial frame.

  A chart that cannot be drawn never takes the worksheet down with it. Every chart family the shared geometry draws is rendered: column, bar, line, pie, doughnut, area, scatter, bubble, radar, stock, of-pie and surface. A family outside that set, a 3-D plot, stacked or percent-stacked grouping, a secondary-axis combination and a logarithmic axis are each drawn as a neutral placeholder box in that chart's own anchor rectangle, rather than substituted with a plot that would misrepresent them. A chart part that cannot be read, or that is missing from the package, degrades the same way. The rest of the frame — cells, gridlines, ghosts and the other charts — renders normally, so one unsupported chart can no longer blank the sheet. A placeholder keeps a screen-reader label suffixed with "not shown", built from the chart's title, family and series counts when those could still be read, and its display-list entry carries a `placeholder` flag so surrounding UI can tell a drawn chart from an undrawn one. A chart whose anchor does not resolve to a rectangle on the grid is skipped, matching how the used-range calculation already treats it. Placeholders are charged against the same 65,536-operation frame budget.

  Known limits. The renderer does not yet reproduce authored chart-area and plot-area fills, gradients, pattern or picture fills, transparency, shape effects, shadows, glow, bevels, trendlines, error bars, drop lines, high-low lines, up/down bars, data tables or data-label layout. Axis titles, tick formatting and placement, custom number formats, line smoothing, marker symbols, pie rotation and authored doughnut hole size are not yet reproduced; fonts use the backend's available Calibri-compatible face, and unsupported text and shape effects are omitted.

- 64eecea: A workbook whose chart or drawing part cannot be read now opens with that chart missing, instead of the whole file being refused; cells, formulas and styles come through intact, and the part it declined to read is written back untouched on save. Such a workbook is cell-editable but structurally frozen: inserting or deleting rows and columns, and renaming or removing a sheet, are refused, because nothing can move what a part it cannot read names — the deal a chart part no sheet anchors already got. A chart part a drawing names but the package does not hold now freezes those edits too, where before it let them strand the chart silently.
- a7b8062: Rows and columns can be inserted and deleted again on a sheet a defined name points at with the dynamic-range idiom — a whole-column reference inside a call such as `SUM(Data!$A:$A)`, the range operator applied to `INDEX`, or the `Data!#REF!` Excel leaves behind. A spill (`A1#`), an implicit intersection (`@A1`) and a range written around whitespace move with the grid too. An edit whose effect on a name cannot be settled — a reference that could equally be a name of the same shape, or an unqualified one in a workbook-scope name — is still refused rather than guessed at.
- 623ee21: Rendering a sheet without an explicit range no longer fails on a workbook whose chart is parked far below the data. The frame still grows to take in a chart near the used range, but one that would push the image past the renderer's pixel caps is now left out of frame — the way a chart past the edge of an explicit viewport already is — instead of taking the whole render down with it. A render capped by `max_width` / `max_height` that used to pad out to the cap around such a chart now returns the tighter used-range frame, so its reported dimensions can be smaller than before.
- 36c87cf: Charts now follow the cells they reference. A chart used to be drawn from the value cache stored inside its chart part, so editing a referenced cell — or recalculating a formula that feeds one — left the chart plotting the numbers the file was saved with, and the stale plot survived a save and reopen. Every chart reference this engine can resolve is now read from the current workbook on each render, so a chart repaints with the cell edit in both the browser canvas and native PNG output.

  This is a rendering change only. The bytes a save writes back for an imported chart are unchanged: a chart part is still rewritten solely when its reference formulas move, and a chart that was merely rendered against live cells saves byte for byte as it was imported.

  A series is projected whole or not at all. A chart pairs a series' values with its categories slot by slot, so refreshing one while the other kept its authored values would draw a pairing no version of the file ever held. If any reference in a series cannot be resolved, that whole series keeps the values it was authored with. Series are independent of each other, so a chart can show one live series beside one authored series when only part of it is resolvable.

  Known limits. A reference the engine cannot resolve safely keeps the values the file was authored with, because a wrong number is worse than a stale one: references into another workbook, defined names, unions, three-dimensional and two-dimensional areas, references naming a sheet the workbook does not hold, `#REF!`, multi-level category caches, caches carrying extension markup or per-point number formats, and any part exceeding 256 references or 4,096 resolved cells. A chart whose data does not come from plain worksheet references at all — ChartEx, a pivot or external data source, or a filtered-series `sqref` — is never projected, since the references beside those do not mean what a plain one means. A populated cache whose cells the workbook reads as empty also keeps its authored values, so a chart whose source rows were deleted does not blank.

  A gap between plotted points is never projected. A cache omits the points a consumer cannot read, and the point list is read back by position rather than by index, so a cleared cell, text where a number was, or an `=NA()` in the middle of a range would slide every later value into an earlier slot and under another point's label. Any such range keeps the values it was authored with, and a chart therefore stops following the grid until the gap is filled. A gap after the last plotted point shifts nothing and still follows the cells.

  Two cases render and save differently. A text cache over cells that now hold numbers, booleans or errors is drawn with the live value, but a save still writes the text the file was authored with, because writing a number into a text cache would need the cell's number format applied and the engine will not guess it. Separately, a cache whose cells all read as empty keeps its authored values on screen, but if that reference is later moved by a row, column or sheet edit, the save regenerates it as genuinely empty — so a chart can be drawn with data and then saved without it. Reopening the saved file shows the empty chart; the data returns by pointing the reference back at populated cells.

- f5d1b03: Saving a workbook now preserves the parts the model does not represent — charts, drawings, pivot tables, comments, macros, custom XML and their relationships — instead of rebuilding the package and dropping them. Sheets you did not touch are copied through byte for byte, so an edit on one sheet no longer strips hidden rows, outline levels, rich inline strings or shared-formula attributes from the rest of the workbook. The stylesheet is left alone unless styles actually change, and adding a format now patches one pool entry instead of rewriting every pool. Chartsheets keep their type, freeze-pane and hyperlink edits reach both the worksheet and its relationship part, and an edited save drops the stale calculation chain so Excel recalculates on open. Cells keep the shared-string entry they were authored against, and keep it through row and column edits that move them. A new occurrence of the same text is written without borrowing an existing rich-text entry. A save is refused when removing only some duplicate entries would leave too few entries for the distinct formatting still used by cells. Print areas and print titles are rewritten by row and column edits, not left pointing at the old ranges. Chart formula references are rewritten by sheet rename and row or column edits, and their caches are regenerated when the modeled cache shape can be preserved.

  Known limits. A sheet you edit is still reserialized from the model, so unmodeled row, column and cell markup on that one sheet is lost. Autofilter, data-validation, conditional-formatting, table and sparkline ranges on an edited sheet remain at their source coordinates, as do internal hyperlink locations outside the formula parser. Editing an existing style pool entry regenerates that entry from the modeled subset. Sheet rename, sheet removal and row or column edits are refused while a pivot table or a chart part outside modeled coverage is preserved, because those references are not modeled; formulas naming a removed sheet keep that name instead of collapsing to `#REF!`. A row or column edit is also refused when a defined name aimed at that sheet is beyond the reference rewriter — a whole-row or whole-column reference nested inside a function, a structured table reference, or anything else the formula parser rejects. In a workbook with multiple sheets, the edit is refused for a workbook-scoped name with unqualified cell references because those references bind to whichever sheet uses the name. Collaborative sessions compare only the modeled workbook, so two peers holding the same cells but different macros or custom XML still accept each other as the same base. Replaying collaborative history drops which shared-string entry each cell was authored against; when an edited sheet is saved afterward, those cells are written as plain inline text rather than assigned another entry's formatting.

- 9534169: A chart or drawing part that two sheets both anchor is no longer written from whichever sheet came last. Saving such a workbook used to patch the shared part once, silently rewriting the chart the other sheet shows: inserting a row on one sheet moved its references and, on reopen, the other sheet's chart had moved with it. A part is now written only when every sheet anchoring it patches it into the same bytes, which covers the sheet a cache is rebuilt against, and the save is refused with an error naming the part and both sheets otherwise. Workbooks whose sheets want the same content out of a shared part — including every workbook that shares no part at all — save exactly as before, byte for byte.
- 148ba02: A workbook snapshot persisted by the previous release opens again. A replica bootstraps the workbook it opened into a document whose client ID is the head of the base fingerprint, and that fingerprint hashes the collaboration schema version — so raising the version for charts gave every workbook a different bootstrap identity. A snapshot an earlier release wrote no longer deduplicated against the one this build seeds: the two bases doubled up, one was tombstoned by client ID, and restoring reported that the shared workbook structure had changed or silently handed back the pristine file.

  A replica that has not been edited yet now takes a whole snapshot as its state and upgrades it in place, rather than merging it against a bootstrap it can never agree with. Where the two bootstraps do agree the snapshot and the merge describe the same document, so this is never the worse answer. The upgraded state, not the snapshot, is what peers are told about: the upgrade writes new structs, and an incremental update that later builds on them would sit unintegrated forever on a peer that never received them. What the frozen structure describes — sheet order and names, merges, freeze panes, hyperlinks and charts — must still match, disregarding the shared-type identities a replaced bootstrap changes by construction. A snapshot that fails that, or a whole document this build cannot read, is now an error rather than a silent no-op.

  A charted workbook pairs with a pre-chart snapshot again. Such a snapshot carries no chart state to disagree about — charts come from the file the replica opened, keyed to the sheet they were parsed from — so refusing the pairing only made charted workbooks the ones that could never be restored.

  Workbooks with a hidden row or column restore too. This release began modelling those as a zero dimension where earlier ones recorded nothing at all, and both dimension maps are fingerprinted, so such a workbook could not be recognised as the base its own snapshot had started from. The dimensions an earlier release would have stored are now read from the source sheet alongside the current ones and accepted as a legacy fingerprint, and restoring puts the hidden dimensions back rather than letting the row silently unhide.

  Each feature is now pinned to the schema that introduced it rather than to whichever schema is current, so the next version bump cannot reclassify the newest schema as predating charts and manufacture this same failure again.

## 0.0.8

### Patch Changes

- 4e04087: Formulas referencing defined names now resolve correctly, frozen panes render, and hyperlinks survive the round trip. The collaboration schema advances to version 5 and upgrades version 3 and 4 snapshots when read, so a client on this release cannot share a collaboration room with an older one: upgrade every peer together.
- 47c37b0: The default collaboration frame limit drops from 64 MiB to 16 MiB to match what the relay accepts and retains, and an oversized frame now raises a protocol error before it is sent instead of closing the socket. Hosts running their own relay can restore the previous ceiling with the `maxFrameBytes` option.
- 0d3baa1: Collaborative presence: remote collaborators' cell and range selections render as colored outlines with name flags, plus toolbar avatar chips; worksheets expose stable collaborative ids so presence survives sheet renames.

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
- 793b761: Pending agent proposals render as in-cell tracked-change ghosts painted by the engine: the new value in green above the old value struck through in red, repainting immediately on propose, accept, and reject. Display-list text commands now serialize camelCase so cell fonts, sizes, and strike/underline offsets reach the canvas, and uninstalled workbook fonts fall back to sans-serif instead of the browser serif default.

## 0.0.6

### Patch Changes

- a34e721: Add deterministic Yrs replicas, bounded and validated sync-v1 exchange, a
  transport-agnostic npm collaboration provider, and React peer-update repainting.
  Collaborative sessions support nonstructural cell and dimension edits; inverse-op
  undo and redo remain disabled until a Yrs-aware undo manager can preserve
  concurrent edits.

## 0.0.5

### Patch Changes

- e8678aa: Route workbook sessions through the shared Rust facade and harden editing, calculation, and rendering limits.

## 0.0.4

### Patch Changes

- 6a1ab98: Publish the spreadsheet packages as ESM-only and load the WebAssembly core as a separate asset.

## 0.0.3

### Patch Changes

- 68d15b8: Fix `@betteroffice/xlsx-react` so its dependency on `@betteroffice/xlsx` resolves to the matching published version.
