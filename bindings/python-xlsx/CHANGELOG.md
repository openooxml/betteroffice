# @betteroffice/python-xlsx

## 0.6.0

### Minor Changes

- 1f39e6f: PDFs of presentations and workbooks and PNGs of sheets include photos of 48 megapixels and more; PNGs and PDFs of documents and PNGs of slides include progressive 48-megapixel photos. Sheet PNGs report pictures left out: `onDiagnostic`, `skipped_images`. **Breaking:** Rust's workbook `RenderedPng` gains a field.
- d98a5b6: Adds built-in `Workbook.export_pdf()` with sheet selection by name or index and hidden sheets skipped by default. It returns a `PdfExport` with bytes, page locations and `PdfWarning` entries.
- e8aaf2d: `apply_ops` inserts, moves, resizes and removes pictures on a sheet: `AddPictureOp`, `SetPictureAnchorOp` and `RemovePictureOp`.
- e0f7bab: **New:** Copy and paste inside a workbook keeps formats and merged cells. The new `applyEdits` step `copyRange` copies a range, also to another sheet; `expect.sourceInputs` states what its source must still show. **Breaking:** `expect.cells` is optional, and Rust's `StepGuard` gains `source_inputs`.
- 402deef: **New:** Add, change and remove data validation with `addDataValidation` and `removeDataValidation`: lists, number, date, time and text length limits, custom formulas and messages. `dataValidations` and `readDataValidations` list a sheet's rules.
- 833a9fd: Worksheets show text boxes, shapes, lines, equations, check boxes, option buttons, box and whisker charts and pictures placed in cells. `SheetPicture` in `xlsx-model` now holds a `PictureContent`; `media()` returns the image part.
- bb12cd0: **New:** The async `XlsxEditor` accepts `formulaLocale` to type and show formulas in another language, starting with Dutch (`nl`); files keep English. `localizeFormula` and `delocalizeFormula` (Rust, Python: `localize_formula`, `delocalize_formula`) translate formulas. **Breaking:** Rust's `FormatConventions` gains `formula_locale`.
- 4ccbf86: **Breaking:** `betteroffice-xlsx-parse`, `betteroffice-xlsx` and the crates that use them build for 64-bit x86, 64-bit ARM and WebAssembly with SIMD only. On another processor the build stops and says so, also when `pip` builds `betteroffice-xlsx` itself because no wheel fits.
- f0f3c58: Rows inserted into a table take the formulas of its columns when the rows around them hold the same one.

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

## 0.5.1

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

## 0.5.0

### Minor Changes

- 6c06b4f: 3D pie charts are drawn tilted with their depth instead of flat. In `@betteroffice/docx`, `ChartPlotGroup` gains the optional `pieTilt`.
- 4a04c93: Adds `Workbook.new()`, which creates a workbook with one empty sheet named `Sheet1`.
- 7365f66: `applyEdits` takes an `addTable` step that turns a range into an Excel table with a header row, optional totals row and built-in style. Breaking: the Rust `Table` struct gains a `created` field.
- 0a022fa: Conditional color scales with two or three colors are painted, unless a stop reads a formula. A scale that an inserted or deleted row or column moves is hidden until the edit is undone.
- dabf378: Add `blockMarkers`, on by default, to the Markdown options of Excel exports (`block_markers` in Rust and in Python's `render_xlsx_markdown`); `false` omits the numbered comments and leaves `anchors` empty. Rust literals listing every field of `XlsxMarkdownOptions` must add `block_markers`.
- dabf378: Excel Markdown exports now share grid positions and bytes across sheets by default and keep whole rows. The smaller supplied `maxBytes` limits the UTF-8 bytes of the returned Markdown.
- 2a35bca: Excel exports now show text in symbol fonts as the characters a reader sees, in `displayText` and in Markdown. Edit guards accept both those characters and the stored formatted text.

### Patch Changes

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

## 0.4.1

### Patch Changes

- 1f9e08c: Charts now follow their data after row and column insertions, deletions, and sheet renames.

## 0.4.0

### Minor Changes

- d0b1d51: `Workbook` adds `preview_proposal`, which reports each changed cell's input and value before and after a pending proposal, and `render_proposal`, which renders a sheet with the proposal applied. Neither changes the workbook.
- fa0b02d: `readCells` returns each cell’s editable `input` when you opt in with `include: ["input"]`. Rust code constructing `CellRead` or `ReadRequest` with struct literals must set the new `input` or `include` field, respectively.

  **Breaking:** In `betteroffice-xlsx`, add `include: vec![]` to `ReadRequest` and `input: None` to `CellRead` literals.

### Patch Changes

- 305d381: A font picked for Chinese, Japanese or Korean text in a document now stays after saving and reopening in Word, and Latin text keeps its East Asian font. Spreadsheet cells given a font no longer follow the theme font in Excel.
- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
- a42798b: Documents saved on Windows are now byte-identical to the same documents saved on Linux and macOS. Saved content does not change.
- 2258d36: Inserting or deleting rows and columns now moves comments, notes and data validations with their cells, dropping those on deleted cells, and a protected sheet refuses these edits unless its protection allows them, as Excel does.
- 5abf26b: Workbooks with tens of thousands of merged ranges open and save without comparing every range with every other one.
- 372e1e3: Printed sheets keep their stored row heights when the default row height is below the font's natural height, so they paginate closer to Excel.

## 0.3.0

### Minor Changes

- 750cbbb: `render_png` takes a target: `{"sheet": name_or_index, "range": ...}` or `{"sheet": name_or_index, "viewport": {...}}`, with `scale`, `max_width` and `max_height` as keywords. `range` is an A1 string or an address dictionary. For the old `render_png(sheet)`, which frames the used range, call `render_sheet(sheet)`.
- fafce81: Adds opt-in `range="used"` to XLSX `render_png` target dictionaries to frame the sheet's used range at call time, matching `render_sheet`. The keyword is case sensitive; targets still require a range or viewport.
- 07d88ce: `Sheet.render_png()` renders its own sheet again when called without a target, with `scale`, `range`, `max_width` and `max_height` as before. A target without a `sheet` now renders that sheet too.
- 257ab37: Adds `apply_ops` for the raw structural ops TypeScript's `applyOps` takes, typed in `betteroffice_xlsx.ops`, and `move_range`, `set_hyperlink`, `remove_hyperlink`, `edit_charts`, `move_chart`, `capture_format` and `apply_format`. Refusals raise `OperationError` or `CollaborativeStructureError` with TypeScript's message.
- b27572c: Adds Python workbook reads for cells, ranges, sheet metadata, calculation status, defined names, conditional formats, text search, selection formatting, merged ranges and charts. Results use plain dictionaries and lists with camelCase keys, matching TypeScript workbook reads.
- 54d400a: DOCX no longer defaults to Google Fonts. Unbundled families share one substitution table. XLSX fetches only substitutes' visible-text character-range files from Bunny Fonts via `remoteFonts` or `setRemoteFontProvider` ('bunny', 'google', custom URL, 'off'). Python adds `font_substitute`. In DOCX, `setRemoteFontProvider` and `setGoogleFontsEnabled` have no effect.
- 702b174: The calculation engine now evaluates RATE, IRR, MIRR, XNPV, XIRR, IPMT, PPMT, CUMIPMT, CUMPRINC, ISPMT, DB, DDB, VDB, SLN, SYD, EFFECT, NOMINAL, PDURATION, RRI, FVSCHEDULE, DOLLARDE, DOLLARFR and CELL. RATE follows Excel's own iteration, so results match Excel's saved values.
- dac1245: The calculation engine now evaluates GAMMA, GAMMALN and the gamma, beta, normal, lognormal, chi-square, t and F distribution functions with their inverses and compatibility names, ERF and ERFC, PHI, GAUSS, CHISQ.TEST, T.TEST, F.TEST and the CONFIDENCE functions.
- 317d85c: The calculation engine now evaluates Excel's database functions DAVERAGE, DCOUNT, DCOUNTA, DGET, DMAX, DMIN, DPRODUCT, DSTDEV, DSTDEVP, DSUM, DVAR and DVARP, including OR rows, repeated columns, wildcards and computed criteria.
- f92d560: The calculation engine now evaluates the binomial, negative binomial, hypergeometric, Poisson, exponential and Weibull distribution functions, FISHER, STANDARDIZE, PERMUT, PEARSON, STEYX, SKEW.P, the A-variance functions, the exclusive percentile and rank functions, MODE.MULT, PROB, Z.TEST, GROWTH and LOGEST.
- c06b68d: The calculation engine now evaluates Excel's engineering functions: base conversions (BIN2DEC through OCT2HEX), the BIT functions, DELTA, GESTEP, COMPLEX, every IM complex-number function and the four Bessel functions. Complex results are written as Excel writes them.
- 451d540: The calculation engine now evaluates GROUPBY, PIVOTBY, TRIMRANGE and EUROCONVERT, with function names such as SUM as arguments. PRODUCT of a block without numbers returns 0 and ARRAYTOTEXT keeps 15 significant digits. GETPIVOTDATA, FORECAST.ETS and two GROUPBY/PIVOTBY function layouts keep Excel's saved values.
- 74407d2: The calculation engine now evaluates more information and text functions: ERROR.TYPE, INFO, ISFORMULA, ISNONTEXT, ISOMITTED, ISREF, SHEET, SHEETS, TYPE, UNICHAR, UNICODE, DOLLAR, VALUETOTEXT, ARRAYTOTEXT, ASC, JIS, DBCS, BAHTTEXT, PHONETIC, ENCODEURL and the byte-count text functions such as LENB.
- e5bb91a: The calculation engine now evaluates 33 more math and trig functions, including the hyperbolic and reciprocal trig functions, ROMAN, ARABIC, BASE, DECIMAL, CEILING.MATH, FLOOR.MATH, MDETERM, MINVERSE, MUNIT, RANDARRAY, the SUMX2 family, PERCENTOF and DAYS360.
- 2dbf721: The calculation engine now evaluates Excel's securities functions: the COUP functions, ACCRINT, ACCRINTM, PRICE, YIELD and their discount and at-maturity variants, DISC, INTRATE, RECEIVED, DURATION, MDURATION, the TBILL functions, the odd-period functions and AMORDEGRC and AMORLINC.
- 0d9427d: A number format a workbook declares for a built-in id is shown as declared, as in Excel. Shared states of a workbook that declares such an id use schema version 8, which clients on an older version do not open; all other workbooks are unchanged.
- 1a02fb8: Find and replace text in a sheet or the workbook. Matches compare displayed values and ignore case unless `matchCase` is set; searches without `sheetIds` or `range` skip hidden sheets, as Excel does. Replacing edits entered text, refusing replacements that would break a formula.
- 83d0750: Listed spreadsheet proposals now name their moved cells in `staleTargets` (`stale_targets` in Python), so hosts can warn before accepting. Python also gains `list_proposals()`, an alias of `proposals()`.
- e76f70d: Editors and direct writes now refuse locked cells, formats and chart moves and resizes on protected sheets by default, like Excel. Direct writes accept opt-in `protectedSheets: "allow"` (Python `protected_sheets="allow"`), which writes through and keeps the protection.
- 1a02fb8: `replaceText` takes `within: 'workbook'`, which skips hidden, very hidden and non-worksheet sheets; an explicit chartsheet target is refused. Replace stats add `refused`, counting every refused cell, including any past the 10,000 listed.
- 0852138: Adds `saveWithWarnings()` (`save_with_warnings()` in Python): the saved bytes plus `{ code, part, element?, sheet?, message }` for each part a save kept as the file wrote it. Plain `save()` reports them as Node or Python warnings; ordinary saves carry none.
- c1525f7: Formulas using functions that cannot be computed offline (CUBE functions, WEBSERVICE, RTD, STOCKHISTORY, IMAGE, add-in calls and similar), and formulas reading them, keep the value Excel saved, even inside IFERROR, and the calculation report lists them as `unevaluatedCells` in JS and `unevaluated` in Python.
- 4870194: Breaking: `DrawCmd` gains `Image`, `build_display_list_with_geometry` and `build_print_display_list_with_charts` take pictures, and `WorkbookHandle` requires `mediaBytes`. Screen and print display lists carry worksheet pictures, drawn by the native PNG export and by `paintDisplayList` given `resolveImage`; the JavaScript PNG export, bundled editor and viewer do not paint them yet.

### Patch Changes

- 8875bfa: Chart data labels and value axes linked to their source cells use the cached format of the values, so a `"$"#,##0` series labels $3,750; without a cached format they keep their own code. Linked pie percentages show a plain percentage.
- 57f4975: Arabic text set in Simplified Arabic or Traditional Arabic now falls back to the bundled Naskh face, closer to those fonts' style and width.
- fe023f2: Negative luminance offsets now darken DrawingML colours.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- 2758dfd: The Python packages now install the bundled fonts as `betteroffice-fonts-latin`, `betteroffice-fonts-intl` and `betteroffice-fonts-cjk` and render with them from disk; nothing is downloaded. `register_font` still adds or replaces a family.
- 00744bc: `render_png` now draws XLSX columns at Excel's on-screen widths, using the sheet's `defaultColWidth` or `baseColWidth` for columns without their own width, so rendered images can change.
- 8076eb7: A held `Sheet` keeps addressing the same sheet as sheets are added, moved, or removed. A handle to a removed sheet raises `KeyError`. The Rust `Workbook::sheet_ids` returns the sheet ids alone.
- ad45f86: Adds opt-in `decode_font_face` calls for zstd and woff2t font pack faces. Rust facades expose the shared `betteroffice-fonts` decoder as `fonts`; Python returns font bytes and an optional transformed payload.
- fd25d97: Text in the Symbol font draws the Greek letters, arrows and math signs Office shows for it, in documents, slides and cells alike. Wingdings and Webdings run text uses the same shared slot table as bullets. Saved text is unchanged. Handle `SymbolFont::Symbol` in exhaustive matches.
- f77d138: Date functions in workbooks that use the 1904 date system now return 1904 serials: `DATE(2026,11,1)` is 44865, as in Excel. `nowSerial` is always a 1900-system serial, so TODAY(), NOW() and typed dates without a year match the calendar in 1904 workbooks too.
- f25a90c: Calculation matches Excel at numeric limits: numbers become text with 15 significant digits (`""&(0.1+0.2)` is "0.3"), formula literals keep 15 digits within Excel's range, subnormal results are 0, and MOD, MULTINOMIAL, BESSELK, the TBILL, T and F functions follow Excel's limits.
- e028c97: Full recalculation of an xlsx workbook can be faster and use less memory when its formulas, names, tables and sheets did not change since the previous calculation.
- f97d718: Recalculation is faster for formulas that depend on a sheet's last used row, such as SUMPRODUCT over whole columns.
- cc8855a: Full recalculation of an xlsx workbook is faster when its formulas did not change since the previous calculation.
- 3dd06dd: Browser `renderPng` without `fonts` paints with the bundled faces native uses, so canvas and native PNGs match; a face that cannot load rejects with `font-unavailable`. Native chart text in a family list (`Calibri, sans-serif`) now resolves its first family.
- 7aa4a92: XLSX chart colours apply their `lumMod`, `lumOff`, `tint`, `shade` and other colour transforms, so lighter or darker series shades and grey axis text draw as Excel shows them. `sysClr` and `prstClr` colours resolve, and translucent colours keep their alpha.
- 41c3d3a: The `setColWidth` op documents its unit: the width is the column width stored in the file, in character units with cell padding included, not the number of characters shown.
- b5d9f51: Collaborators can add and remove conditional formats and set or clear auto filters, with undo. The schema is unchanged, but older peers refuse a room once a rule or filter is edited, so collaborating peers must update together.
- 34b0f7c: In a collaborative session, charts can be moved after merging cells or adding a hyperlink. The move used to fail with "remote update changes the frozen workbook structure".
- 7183550: Undoing a freeze pane that won a concurrent edit no longer fails: every peer shows the source file's pane and redo brings the winner back. Peers on older versions refuse that undo's update, so update them together.
- 8017c8a: Collaborators can set and delete defined names, with undo. The schema is unchanged, but older peers refuse a room once a name is edited, so collaborating peers must update together. Over-limit name tables save, report `overLimit`, but won't reopen here. `DefinedNamesResult` literals must set `over_limit`.
- 9ce4911: Collaborators can add sheets at the end of a workbook and merge cells in the editor. Sheets added at once under one name read `Name (2)`. Collaborating peers must update together: older peers refuse the new schema.
- 4955aa3: Conditional formats paint fill, font color, bold and italic, on screen and in PNG renders, only where the result is certain; after a cell edit, value paste or recalculation, an undecided cell keeps its previous format. On by default. Rust `xlsx_render` gains `CellFormats` and `build_display_list_with_geometry_and_formats`.
- d6787c5: Opening an XLSX workbook defers its collaboration state until an edit, encode, snapshot or recovery checkpoint needs it, so reading, rendering, recalculating and saving a large workbook take about 70% less memory. New `try_client_id` and `try_encode_state_*` methods return errors instead of panicking.
- fbfa843: Editing a standalone XLSX workbook no longer builds its collaboration state: edits are logged and replayed only when something needs that state. A first edit on a large workbook no longer waits seconds, and an editing session keeps its open-time memory. `Stylesheet` gains `same_state`.
- a04beaf: A drawing that a sheet names with extra leading slashes, or through several relationships, is read once, so its charts and drawing objects are no longer listed several times, and such a workbook no longer fails to open with too many charts.
- 4955aa3: A conditional format whose fill names two different colors paints no fill, and a rule the calc engine cannot evaluate in full paints nothing. A cell with rich text runs takes only the fill. Rust: `DifferentialFormat` gains `is_released_reading_of`, `Stylesheet` gains `dxf_fill_colors_differ`, and `xlsx_calc::EvalContext::has_unhandled_unsupported_function` is public.
- 14b82ff: Shown and returned formula text drops Excel's storage prefixes (`_xlfn.`, `_xlws.`, `_xlpm.`, `_xleta.`): the formula bar, `readCells`, structured export, defined names, conditional formats, agent reads and Python `formula()` give `=SEQUENCE(2,2)`. Saved files keep the prefixes; re-committing a shown formula leaves the cell unchanged.
- 9d433be: Formulas written in BetterOffice that use newer Excel functions (XLOOKUP, IFS, LET, LAMBDA, FILTER and others) are saved with the `_xlfn.` prefixes Excel expects, so Excel no longer opens them as #NAME?. Unedited formulas keep their exact text.
- 0036740: `renderPng` with a bad range now rejects with the same `Error` and `bad range: ...` message on native as on wasm, not a plain string. A1 ranges are read in either case on every engine, as Excel does: `a1:b2` is `A1:B2`.
- 642b9b6: A save with no edit since open returns the file unchanged, also after an open that recalculated a full-calculation file, while the stored active sheet is shown and the archive is reusable. Applying a collaborative update or `recalculate()` counts as an edit.
- f955a24: Number formats with commas after the decimal digits, such as `0.0,,"M"` and `#,##0.0,"K"`, now divide by 1,000 per comma in cell display and `TEXT()`, as Excel does. A comma after a literal or percent sign no longer scales.
- 750cbbb: PNG size caps (`max_width`, `max_height`) are no longer exceeded by 1 px at fractional scales, including in `render_sheet`.
- 60abdd1: XLSX wrapped text shows only the lines whose top half fits its whole row or merged area, at any zoom and scroll position; the display list's `TextWrap` gains `maxLines`, which every painter obeys.
- 2c28650: After `WorkbookHandle.recalculate()`, saved files carry the recalculated values; formulas the engine cannot evaluate keep the result the file stored. A save without edits, showing the stored active sheet, does not write the recalculation at open; applying a collaborative update counts as an edit.
- f0ec30f: Tables stay on their own sheets when a sheet is inserted or deleted, so structured references keep reading the right cells; deleting a sheet drops its tables and turns references to them into `#REF!`. Undo restores them via a new internal `setTables` op.
- e519913: Sheets whose first sheet view sets `showGridLines="0"` render on screen without gridlines and keep the setting on save. Print gridlines still follow the `gridlines` argument. Rust `SheetFormat` gains `hide_gridlines`.
- 9113fc7: A table or comments part that a sheet relates several ways is read once, so tables are not listed twice, comment counts are not multiplied, and such a workbook no longer fails to open with too many tables.
- be0f1ae: A table cell whose own font has no color, in a workbook whose normal font has one, keeps its automatic text color instead of the table style's, as Excel prints it.
- 06ef552: Excel tables now render their built-in or workbook-defined table style by default: header, total, banded and first or last column fills, font colours and bold. Breaking: Rust `Table` gains a public `style` field, so struct literals must set it.
- 169bdf2: XLSX rich text cells paint each run in its own size, style, colour and available font on screen, in PNG and print. Formula, number-formatted, rotated, stacked, right-to-left cells and cells without room stay plain. Rust code building or fully matching `DrawCmd::Text` must add `runs`.
- acf6184: Cell fonts with `<u val="single"/>`, `double` or accounting underlines now read as underlined, and double kinds paint two lines. Accounting underlines draw as plain single or double for now. Text commands add `underlineStyle`, captured fonts add `underline_style`; Rust `Font.underline` is now a `RunUnderline`.
- 5ee5cd3: Formulas calling a function the engine does not know keep the value Excel saved, even inside IFERROR, and are listed as unevaluated with the function name. GAMMA, GAMMALN and FACT are exact at integers.
- 14251f8: Line breaks stored as CR LF or a lone CR read as one line feed, as in Excel, so table references to multi-line column names calculate instead of returning #REF!. Saves keep carriage returns in cell text, formulas and hyperlink tooltips.
- 916cbe2: Cell text decodes Excel's `_xHHHH_` escapes, so `_x000D_` reads as a carriage return, and saves write control characters the way Excel does. Opened formulas keep control characters; new ones store them as `CHAR(n)`, and chart caches over such cells save.

## 0.2.2

### Patch Changes

- 3d4b60c: Bar and column data labels sit where PowerPoint and Excel put them: past a negative bar's end for outside end, inside the bar for inside end and inside base, centred on horizontal bars, and centred by default on stacked charts.
- baf21df: Pie and doughnut data labels sit where PowerPoint and Excel put them: centred on their slice, just inside the rim for best fit and inside end, just outside for outside end, and in the middle of a doughnut's ring.
- acbd0df: Chart axes honour their tick label position: none hides the labels and gives the plot their room, high moves them to the far side of the plot, and a deleted category axis draws no labels.
- b1fb96b: A zero-valued bar or column's data label sits on the side its value axis gives it, including on a reversed axis, as for other bars.

## 0.2.1

### Patch Changes

- c688743: Saves keep conditional format styles and authored row heights and column widths.

## 0.2.0

### Minor Changes

- 67e0ae4: Release the accumulated DOCX, PPTX, and XLSX engine improvements in the Python bindings as minor updates.
- 8132fe0: Add version-checked, all-or-nothing XLSX edit batches. `WorkbookHandle.version()`, `readCells()` and `findText()` return values, formulas and display text with the session version they were read at; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit cell inputs, formulas, number formats and style patches as one recalculated change and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `content-mismatch`, `overlapping-steps`, `locked-target`, `unsupported`, `invalid-step`, `limit-exceeded`) with the workbook untouched. Steps can guard each cell's value, formula or display text, the experimental `history: "none"` keeps a batch out of undo, and volatile functions see only the request's `nowSerial`. `XlsxEditorApi` gains the same operations, committing pending drafts, nudges and pastes first, rejecting with the newly exported `XlsxCommandAdmissionError` (`input-failed`, `gesture-active`, `document-replaced`) when that input cannot be written, a chart drag is unfinished or the workbook was replaced, and refusing with `read-only` while the editor is read-only. The Rust `Workbook` and the Python bindings expose the same API. Update observers now run after recalculation, cell batches, raw operations and proposal acceptance stage the authority change before adopting it, and `StaleProposalError` gains `targets` naming each drifted cell's sheet. Edits to cells that carry formats created in the same session now reach the shared Yrs state with the right format, and a value-changing `recalculate_all` notifies Rust observers with a new `UpdateOrigin::Recalculation` event that carries no update. The editor's cut now clears only the cells selected when it was accepted, and only while that workbook is still open and writable. The Rust `EditOperation` and `EditFailureCode` enums are non-exhaustive.
- adb8999: Add read-only structured export for XLSX. XLSX exports bounded sparse worksheet content and Markdown with positional anchors, formulas, stored values, formatted text, explicit hidden-content options, and omission diagnostics. Export reads stored values. `WorkbookHandle.exportStructured()` and `exportMarkdown()` return the content with the session version it was read at, or a typed refusal (`invalid-scope`, `invalid-options`, `limit-exceeded`) with `target` naming the sheet or `null`; `exportXlsxStructured`, `exportXlsxMarkdown` and `renderXlsxMarkdown` work from bytes or content without a session, reading bytes as stored with no clock. Sheet anchors carry the `sheetId` edit batches take in that session (`sheet:{index}` for bytes) beside the descriptive index and name, so a cell or range anchor's sheet id and A1 are its batch target at the exported version. Cells carry a typed value, the formula, the engine's display text, the number format and merge membership, and formula results are marked `unverified`, `missing` (none stored and nothing calculated since), `uncertain`, `cycle` or `limited`; sheets list merges, tables, hyperlinks, hidden row and column spans, and charts, pictures and shapes as placeholders with alt text and source-part provenance; defined names are listed read-only. Hidden sheets, rows, columns and names are opt-in, and sheets whose visibility is unavailable (a model handed to `Workbook::from_model`, a replica's peers) are excluded as unknown unless added in the session; drawing objects keep their grid anchor while the rows and columns under them have not moved. `maxCells` and `maxBytes` stop at a complete record with `truncated`, and so does a retained part past a parser cap or the export's inspection budget. Markdown renders one labelled grid per sheet within row, column, cell and byte limits, escapes all document text and keeps it on one line, links hyperlinks only to `http`, `https` and `mailto` destinations checked after entity, percent and whitespace decoding, uses escaped HTML tables for merges, and returns the anchor of every `<!-- xlsx-export:N -->` marker. The Rust `Workbook` and the Python bindings expose the same API, and the renderer and exporter share the row and column visibility rules. `recalculate_all` now also moves the version, with a `Recalculation` event, when it changes which cells are in a cycle or at a limit, or on the first calculation of a file that stored formulas without results, so one version never exports two different contents.

### Patch Changes

- 6c30f4a: Draw charts closer to Office: an overlaid legend sits on the plot and a side legend is laid out from its font, number formats apply their sections, stacked category labels break onto lines, series fills keep their opacity, a value-axis title stands on its side and its ticks start at the minimum, line points sit in the middle of their categories, unstyled markers take Office's size and symbol, a gridline whose `spPr` draws no line is hidden, line and scatter labels go where `dLblPos` says, chart text is centred where the plot geometry centres it, and a lone bar series varies its colours unless `varyColors` is `0`.
- 9639a6b: Charts whose cached data names a very large point index no longer allocate a slot for every index up to it, which let a small chart use hundreds of megabytes and run WebAssembly out of memory. A cache now spans no more than its `c:ptCount`, points past it are ignored, and empty slots between points count against the chart's point limit; missing points still draw as gaps.
- e7f4868: Honor Text cell formatting when entering values, including numeric strings, booleans, and formula-looking text. General cells retain Excel-style input coercion. Apply the same format-aware behavior to cell assignments, batches, and proposals.
- d1c6a55: xlsx: recalculation now supports `SUBTOTAL`, `AGGREGATE` and `XMATCH`. `SUBTOTAL` selects one of eleven aggregates by code. `AGGREGATE` adds `LARGE`, `SMALL`, `PERCENTILE` and `QUARTILE` on top, and its error-ignoring options recompute over the cells that are not errors. `XMATCH` supports exact, next-smaller and next-larger match modes and a reverse search.
- 3153c95: xlsx: row heights stored against a cached `sheetFormatPr/@defaultRowHeight` render at the height Excel recomputes for a Calibri normal font
- 6bd3783: xlsx: recalculation now reads an argument that computes an array wherever a range is accepted, resolves whole-row and reference-range references, and answers per element where Excel does. Together with twenty-three functions that had no implementation — `DATEVALUE`, `FV`, `TREND`, `FREQUENCY`, `YEARFRAC`, `NORM.DIST`, `ADDRESS`, `HYPERLINK`, the `.INTL` workday pair and the `-A` aggregates among them — this covers the idioms real workbooks are built from: `MEDIAN(IF(range=key,range))` and the other CSE aggregates, `INDEX(data,MATCH(key,a&b,0))` over concatenated keys, `AGGREGATE(15,6,ROW(range)/(range=key),n)` for the nth match, `SUMPRODUCT(--(range=key))`, `ROWS($1:1)` as a running counter, and `AA9:INDEX(AA9:AH9,n)` as a computed endpoint.

  `INDEX` now picks its reference or array form from its first argument as Excel does, `MATCH` answers once per key, and a formula whose result is an empty reference stores 0 rather than staying blank. A whole-column reference costs the rows the sheet actually reaches, so a handful of `COUNTIFS(F:F,…)` formulas no longer exhaust the recalculation budget and leave the rest of the workbook reporting `#NUM!`.

  On the 165-workbook calculation benchmark, which strips cached values and compares against Excel's own full rebuild, this moves the corpus from 92.0076% to 99.5993% of cells matching Excel — 133 of 165 workbooks now match exactly, up from 49 — with no workbook regressing. LibreOffice scores 85.8713% on the same corpus.

- c01cc85: xlsx: recalculation keeps a hostile workbook inside its work and memory budget, so a formula that would exceed it stops early and keeps its cached value instead of running for minutes or exhausting memory: array builtins, callbacks, lifted calls, sorts, blocks of lookup keys, `SUMPRODUCT` broadcasts and array-formula fills charge their work before doing it, the text a formula builds or copies has its own byte budget per formula and per recalculation, a spill that shrinks retires only the cells its old rectangle stores, and an array formula the budget refuses keeps its rectangle and cached cells. `MAKEARRAY` charges its cells once, so a 600,000-cell block that fits the budget now evaluates instead of returning `#NUM!`.
- 21d83b3: Keep a column style attached to its columns through an edit, and make it part of what identifies a workbook. Inserting or deleting columns now moves the `<col>` runs with the cells: a run the insert splits widens over the new columns, a run to its right shifts, and a delete clips a run to the columns that survive and drops one it consumes whole. The collaboration fingerprint hashes column styles at the current schema version, so two peers whose workbooks differ only there no longer share a session and render differently; a workbook that declares no column style keeps the fingerprint every earlier release computed, and one that declares some carries that pre-change fingerprint in its accepted set, so saved snapshots still attach. A worksheet may declare at most 65,536 style-bearing `<col>` runs, refused as `TooManyColumnStyles` in the shape of the existing cell, hyperlink and chart caps.
- 21d83b3: Give a cell the format its column declares. A `<col>` run's `style` is now parsed, including on a run that sets no width, which every declaration used to be dropped from, and a cell with no `s` of its own takes it. A column style that names a solid fill now paints the whole column, so a sheet tinted through its columns arrives tinted instead of white, and a column filled white covers the gridlines Excel covers there. A cell's own style still wins, and an unsized row fits its content through the column style when the cell names none. On the eight XLSX fidelity samples this moves `bootstrapping-calculator` from 0.72960 to 0.90937 and `wazobia-valuation-model` from 0.88167 to 0.90700, with the other six unchanged and every page range still exact. Column styles stay a render projection: nothing is written back, so an untouched sheet still re-serializes byte-identically.
- d1c6a55: xlsx: recalculation now supports `LINEST` over one or more predictors, with the full statistics block its fourth argument asks for, and a scalar cell reading an array-only result through `INDEX` now evaluates it as an array instead of returning `#VALUE!`. The fit uses Householder QR rather than the normal equations, so a polynomial design such as `LINEST(y, x^{1,2,3,4,5,6})` stays conditioned. On the 165-workbook calculation benchmark this takes `sheetpedia-def4407b7c16` from 0 to 1989 of 1989 cells and `sheetpedia-c70e22c95a64` from 36 to 93 of 97, moving the corpus from 88.4700% to 90.1053% of cells matching Excel with no workbook regressing.
- b4db492: xlsx: a row with no explicit height now fits the workbook's normal font. A cell that names no style used to be measured at a fixed 11pt while the text in it was drawn at the normal size, so a workbook whose normal font is Arial 10 or Calibri 12 got a row grid that disagreed with its own text. When printing, the row fit and the text now read the same resolved face, so the two cannot diverge.
- d1c6a55: xlsx: `RANK`, `RANK.EQ`, `RANK.AVG` and `MATCH` given a range of values now answer one result per value instead of a single error, which is the shape the classic `LOOKUP(2, 1/(RANK(col,col,1)=n), col)` sorting idiom depends on. Their reference argument stays a range. On the 165-workbook calculation benchmark this takes `sheetpedia-eb5de1652388` from 133 to 945 of 946 cells, moving the corpus from 90.1053% to 90.7508% with no workbook regressing.
- d1c6a55: xlsx: recalculation now supports `QUOTIENT`, `SERIESSUM`, `ISEVEN`, `ISODD` and `INDIRECT`. `INDIRECT` resolves as a reference as well as a value, so it works as the argument to `SUM`, `INDEX` and the other range-taking functions; it accepts only a reference-shaped string, so the text cannot smuggle in another call. On the 165-workbook calculation benchmark this takes `sheetpedia-9b13ef8593b1` from 0 to 2886 of 2916 cells and `sheetpedia-58e0d15358b7` from 0 to 28 of 28, moving the corpus from 68.4866% to 70.8031% of cells matching Excel with no workbook regressing.
- 9a6cdd5: Restore persisted collaboration snapshots after the recalculation performed on open. Recalculation dirties saved formula caches without creating an authored edit; snapshot adoption now uses the authority's existing pristine-state check, while real local edits and incompatible workbook structures still prevent replacement.
- 6c30f4a: `TEXT` formats dates with the workbook's date system, so 1904-based workbooks no longer show dates four years off.
- d1c6a55: xlsx: recalculation now supports the trigonometric family (`SIN`, `COS`, `TAN`, `SINH`, `COSH`, `ASIN`, `ACOS`, `ATAN`, `ATAN2`, `DEGREES`, `RADIANS`), linear-fit statistics (`CORREL`, `SLOPE`, `INTERCEPT`, `COVARIANCE.P`, `COVARIANCE.S`), order statistics (`PERCENTILE.INC`, `QUARTILE.INC`), week numbering (`WEEKNUM` including the ISO type 21, `ISOWEEKNUM`) and delimiter splitting (`TEXTBEFORE`, `TEXTAFTER` with instance counting from either end, case-insensitive matching and an if-not-found fallback). On the 165-workbook calculation benchmark this takes `sheetpedia-441e60078db9` from 306 to 879 of 918 cells and `sheetpedia-8dc99d663d40` from 12 to 380 of 636, moving the corpus from 86.4906% to 87.3023% of cells matching Excel with no workbook regressing.
- c01cc85: xlsx: whole-column and whole-row references count the blanks past the used range again, so `COUNTBLANK(A:A)`, `COUNTIF(A:A,"")`, `COUNTIFS` and `TEXTJOIN(",",FALSE,A:A)` match Excel and `VLOOKUP`/`HLOOKUP` can return a column or row past the data. `SUMIF`, `SUMIFS`, `AVERAGEIF` and the other criteria functions, `SUMPRODUCT` and `CORREL` pair whole references on different sheets, or with an anchored value cell such as `SUMIF(A:A,"",Sheet2!B1)`, row for row, and `SUMPRODUCT` and `MMULT` over whole references return a value or `#VALUE!` instead of panicking.
- b56efb3: xlsx: a sheet declaring `sheetFormatPr/@zeroHeight` now hides the rows that carry no height of their own, as Excel does. The attribute was read nowhere, so those rows took a fitted or default height and rendered visible.

## 0.1.0

### Minor Changes

- fb916eb: Release the DOCX and XLSX Python bindings as 0.1.0. They wrap the 0.2.0 engines and now share a version line with the PPTX binding.

### Patch Changes

- 5069ad2: Keep accepted spreadsheet proposals undoable in collaborative sessions, preserve pending proposals through remote edits, and require a refreshed review when calculated previews change. Reject document suggestions that overlap partially tracked text. Existing public signatures and wire fields remain unchanged.
- 5798031: Load Excel shared formulas by expanding followers into plain cells with correct absolute and relative references, so they evaluate and save with correct values. Shared-formula markup is not written back: an edited sheet writes each follower as its own formula.
- 13016f2: Support whole-column formula references such as `VLOOKUP(..., S:V, ...)` with limits: narrow hits evaluate without materialising the column, but wide aggregates such as `SUM(A:XFD)` return `#NUM!`, and every lookup miss scans the full column height against the shared per-recalculation budget, so a workbook with many misses can turn later formulas `#NUM!`.

## 0.0.2

### Patch Changes

- 98b9225: Both distributions point their PyPI `Documentation` link at
  https://docs.betteroffice.dev/docs/python, a page that names the package, gives
  the install line and a first example. The link used to land on the documentation
  root, which never mentioned Python at all.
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

- ab39d50: The Python binding now reaches collaboration, history, agent proposals, formatting and sheet metadata instead of stopping at open, read and save. `open_collaborative`, `state_vector`, `state_as_update`, `diff` and `apply_update` expose the Yrs primitives directly, so replicas converge over any transport without the package taking on an event loop. `undo`, `redo`, `history` and `set_many` give a local undo stack where a batch is one step and a peer's update stays out of it. `propose`, `proposals`, `accept_proposal` and `reject_proposal` carry the before and after text of every proposed edit and write nothing to the sheet until acceptance. `set_style` and `set_number_format` apply across a range and refuse an unknown alignment rather than ignoring it. `active_sheet`, `set_active_sheet`, `merged_ranges` and `last_calculation` read metadata the engine already tracked.

  Breaking. `set` returns `Mutation` instead of `bool`, matching every other mutating call. `Mutation.__bool__` is `applied`, so `if wb.set(...)` reads the same; `wb.set(...) is True` no longer holds. `Mutation.changed` lists the cells the engine recalculated, which does not include a cell written directly.
