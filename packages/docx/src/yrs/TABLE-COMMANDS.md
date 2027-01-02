# Editor commands and unavailable tables

A table that crossing undos left without its `tblPr`, `grid` or `rows` is unavailable: the engine
refuses every operation on it with the coded `table-unavailable` error, and it does so before it
writes anything (`read_table` is the first read in each table operation). `applyDocxCommand` turns
that error into a clean `table-unavailable` refusal, which is sound only while no command writes
the document before its first table operation. This table lists every command kind of
`DocxCommandPayloads`; `tableCommands.test.ts` fails when a kind has no row or a `table-op` row
writes first. A table in a content control with locked contents is refused in the same place and in
the same way, with `locked-target`.

- `none`: reaches no table operation that can refuse.
- `table-op`: reaches one; `mutates before` must be `no`.
- `reads-payload`: reads a table payload in TS; an incomplete payload is rejected as shown.

`target` says where the command's story comes from. No target is refused for lying in a cell of an
unavailable table: a change made there is kept, shows again when the table is restored, and saves
are refused until then.

- `selection`: the command selection, through `readCommandSelection`; a caret left in a cell of
  an unavailable table stays there.
- `explicit`: a range, story or handle in the payload, resolved in TS.
- `explicit-root`: an explicit target that can only name a root story or a section.
- `explicit-layout`: a layout hit, so laid out by construction.
- `named-limit-pr2`: an explicit target that resolves only in Rust, by id or anchor.
- `none`: no story target.

| kind | reaches | engine call | mutates before | incomplete payload | target |
|---|---|---|---|---|---|
| applyRemoteUpdate | none | engine.applyUpdate residentCollaboration.ts:114; afterRemoteMerge to repairCommandSelection Actions:1448 (setCellSelection :884 only on projection-live cells) | n/a | a merge can make a table unavailable; repair clears the cell selection (:841) and re-places the caret outside | none |
| applyRemoteUpdateChunks | none | engine.applyUpdateChunks residentCollaboration.ts:113; same repair | n/a | as applyRemoteUpdate | none |
| collabPipe | none | transport into the same merge path (residentCollaboration.ts:105) | n/a | as applyRemoteUpdate | none |
| applyEdits | none | proposalEngine.applyEdits via residentCommandBatches.ts:12; batch steps are text/paragraph/section only (batch.rs) | n/a | DeleteText/DeleteParagraphs remove a table embed whole; no payload read | explicit: story, paragraph, range and paragraphs targets per step; search and content-control targets resolve in Rust |
| refreshPageNumbers | none | engine.refreshPageNumbers Actions:1230 | n/a | none | none |
| setRenderEnvironment | none | none | n/a | none | none |
| setFontEnvironment | none | none | n/a | none | none |
| setContentControlValue | none | engine.setControlValue Actions:974 | n/a | a control inside an unavailable table does not resolve (stale-control) | explicit: the resolved control's story |
| addRepeatingItem | none | engine.repeatControlAt Actions:976 (Rust repeat_control_at) | n/a | Rust repeat_control_at refuses with table-unavailable before writing when the item holds an incomplete table | explicit: the resolved control's story |
| removeRepeatingItem | none | engine.repeatControlAt(remove) Actions:976 | n/a | removes the item and any table in it; works on unavailable tables | explicit: the resolved control's story |
| openPart | none | none | n/a | none | explicit-root: a header, footer or note part |
| ensurePart | none | setPartDocument Actions:1006 (part metadata only) | n/a | none | explicit-root: a header, footer or note part |
| removePart | none | setPartDocument Actions:1014 | n/a | none | explicit-root: a header, footer or note part |
| setHyperlink | none | applyPropertyCommand residentPropertyCommands.ts:150-158 | n/a | none | explicit: the payload range |
| setObjectProperties | none | setImageGeometryAt residentPropertyCommands.ts:174 (image only) | n/a | none | explicit: the resolved image's story (propertyCommandTarget) |
| setSectionProperties | none | setPropertyDocument residentPropertyCommands.ts:183 | n/a | none | explicit-root: a section, not a story |
| setNoteProperties | none | setPropertyDocument residentPropertyCommands.ts:183 | n/a | none | explicit-root: a section, not a story |
| setWatermark | none | setPropertyDocument residentPropertyCommands.ts:190 | n/a | none | none |
| setSectionMargins | none | engine.setSectionMargins Actions:1028 | n/a | none | explicit-root: a section, not a story |
| setTabStops | reads-payload | engine.setParagraphAttrs per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| removeTabStop | reads-payload | engine.setParagraphAttrs per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| formatSelection | reads-payload | engine.formatRange per cell of selectedCellRanges, else the selection | n/a | formattingRangeContainsContainer reads selected cell segments and follows nested tables and block controls; selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| toggleStrike | reads-payload | engine.formatRange per cell through toggleAcross, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| toggleList | reads-payload | engine.setParagraphAttrs per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| changeIndent | reads-payload | engine.setParagraphAttrs per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| insertShape | none | insertShape, which deletes the range | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| setShape | none | setShape, for the selected shape or the one with an id | n/a | none | selection: resolveCommandSelection, readCommandSelection; none with an id |
| insertEquation | none | insertEquation, which deletes the range | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| insertImage | none | deleteRange Actions:1326, insertImage :1332 | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| insertTable | none | setCellSelection Actions:1341 on the table just created by insertTable :1336 | n/a | its only table call selects the table insertTable just created, complete by construction | selection: resolveCommandSelection, readCommandSelection |
| convertTextToTable | none | textToTable, then setCellSelection on the table it just created. A selection that leaves out part of a paragraph is refused. Rust refuses content a cell could not keep, before writing (tableConversionRefusal). A collaborating session refuses it, as another editor's change to the text would be lost or moved | n/a | as insertTable | selection: resolveCommandSelection, readCommandSelection |
| insertTableRow | table-op | setCellSelection residentCommandTables.ts:223, then insertRow :224 | no | the projection gives an unavailable table no cells, and a caret story that is not itself a laid-out cell resolves to an outer cell only while the layout shows it (resolveLiveCell); otherwise preflight refuses table-unavailable when a story the caret's id starts with holds an unavailable table, invalid-cell-target when none does | selection: resolveCommandSelection, readCommandSelection |
| insertTableColumn | table-op | setCellSelection Tables.ts:228, then insertColumn :229 | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| deleteTableRow | table-op | deleteRow Tables.ts:235; afterwards syncCellSelectionWithCaret :179 | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| deleteTableColumn | table-op | deleteColumn Tables.ts:236 | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| deleteTable | none | deleteTable Tables.ts:246 (Rust removes an unavailable table instead of refusing) | n/a | with the caret in no laid-out cell, preflight targets the one unavailable table whose rows name the caret's story (unavailableTableHolding) and Rust removes it; never an outer table. A table that lost its rows names no cell, so the command refuses table-unavailable; the host deletes it by locator (YrsSession.deleteTable) or undo / redo restores it. While suggesting, a row with a pending deletion keeps it as a change of its own, and an unavailable table cannot carry the row marks, so the command refuses table-unavailable | selection: resolveCommandSelection, readCommandSelection |
| autoFitTable | table-op | fitTableColumns Tables.ts (fittedColumnWidths in preflight is read-only) | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| convertTableToText | table-op | tableToText Tables.ts; Rust refuses content the text could not keep, before writing (tableConversionRefusal). A collaborating session refuses it, as another editor's change to a cell would be lost | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| mergeTableCells | table-op | mergeCells Tables.ts:250 | no | as insertTableRow; liveAnchors rejects an incomplete payload | selection: resolveCommandSelection, readCommandSelection |
| splitTableCell | table-op | splitCell Tables.ts:257 (liveAnchor :256 is read-only) | no | as insertTableRow; liveAnchors rejects an incomplete payload | selection: resolveCommandSelection, readCommandSelection |
| setTableCellShading | table-op | setCellShading Tables.ts:262 | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| setTableBorders | table-op | setCellBorders Tables.ts:265 | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| setTableProperties | table-op | setTableProperties, setColumnWidths, setRowFormats, setCellTextFormat, or reorderTableRows for a sort (applyTableCommand); preflight reads equalRowHeights and shownColumnWidths, and a sort the cells | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| setTableHeaderRows | table-op | setTableHeaderRows Tables.ts | no | as insertTableRow | selection: resolveCommandSelection, readCommandSelection |
| pasteFragment | none | applyClipboardFragment (clipboardFragment.ts:839): deleteRange :857, insertTableFragment :869 (new table), insertText/insertImage | n/a | the pasted fragment needs tblPr, grid and rows; copying an incomplete table throws the coded refusal (fragmentFromPayload) | selection: resolveCommandSelection, readCommandSelection |
| replacePasteFragment | none | engine.undo (refused unless the last paste is the latest change), then applyClipboardFragment over the last paste's range, as pasteFragment | n/a | as pasteFragment | selection: the last paste's range, taken from the pasteFragment selection and checked by commandSelectionRange |
| insertFootnote | none | insertFootnote residentNotes.ts: part metadata, then a noteRef embed | n/a | none; a cell's text takes the reference | selection: resolveCommandSelection, readCommandSelection |
| deleteFootnote | none | engine.deleteRange over the reference (residentNotes.ts footnoteAt) | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| insertPageBreak | none | engine.insertPageBreak Actions:1345 | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| insertSectionBreak | none | engine.splitSection Actions:1350 | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| resizeObject | table-op | setColumnWidth Actions:1056; setRowHeight :1068; setColumnWidth :1084, :1085 and setTableProperties :1088 | no | the cell handle resolves through the projection (residentObjectGeometry.ts:141-163), so stale-object. If reached: missing rows leave stored undefined and setRowHeight throws (refused table-unavailable); missing grid refuses unsupported-object (:1077), not the coded reason; isUnavailableTablePayload is not used | explicit: the resolved object's story and its table's story |
| moveObject | none | setImageGeometryAt Actions:1114 (image only, :685) | n/a | none | explicit: the resolved object's story |
| moveEmbed | none | engine.moveEmbed Actions:1038 (image only, :644, :652) | n/a | none | explicit: the resolved image's story; the drop is a layout hit |
| replaceMatches | none | proposalEngine.applyEdits replaceText Actions:1122 | n/a | a target range removes a table embed whole | explicit: every target story |
| undo | none | engine.undo then syncCellSelectionWithCaret, which turns a refusal into a cleared cell selection | n/a | a caret in a cell of a table the undo leaves unavailable stays in that cell | selection: resolveCommandSelection, readCommandSelection |
| redo | none | engine.redo then syncCellSelectionWithCaret, which turns a refusal into a cleared cell selection | n/a | as undo | selection: resolveCommandSelection, readCommandSelection |
| addComment | none | addComment residentReviewCommands.ts:69 | n/a | none | explicit: each payload range |
| updateComment | none | updateComment ReviewCommands.ts:72 | n/a | none | explicit-root: comment metadata |
| setCommentRanges | none | setCommentRanges ReviewCommands.ts:73 | n/a | none | explicit: each payload range |
| removeComment | none | applyRawOps ReviewCommands.ts:74 | n/a | none | named-limit-pr2: removal by id reaches anchors in any story |
| acceptRevision | none | acceptChange ReviewCommands.ts:75 (Rust skips unavailable tables, ops/table.rs:1695); afterwards repairCommandSelection Actions:1182 | n/a | row revisions in an unavailable table are not listed (push_table_row_changes :1609), so preflight returns unknown-revision (ReviewCommands.ts:47); a revision id spanning text and such a table resolves partly, silently (RISK 4) | named-limit-pr2: settles by revision id in Rust |
| rejectRevision | none | rejectChange ReviewCommands.ts:76 | n/a | as acceptRevision | named-limit-pr2: settles by revision id in Rust |
| propose | none | proposals registry to applyEdits (ReviewCommands.ts:58) | n/a | none | named-limit-pr2: proposal anchors resolve in Rust |
| setProposalStates | none | proposals.setStates ReviewCommands.ts:59 (accepts and rejects through the same resolve path) | n/a | as acceptRevision | named-limit-pr2: settles proposal revisions by id in Rust |
| withdrawProposals | none | proposals.withdraw ReviewCommands.ts:60 | n/a | as acceptRevision | named-limit-pr2: settles proposal revisions by id in Rust |
| navigateCell | table-op | preflight engine.cellSelection residentCommandCells.ts:38 (unguarded). Apply: plain Tab or Shift+Tab calls only setCellSelection Cells.ts:74. createLastRow in the last cell (Tab, or Enter in the last cell) calls insertRow Cells.ts:65, then tablePayload :66 (cast, no check), then setCellSelection :74 | no | preflight rejects an incomplete payload (isUnavailableTablePayload) and reads the cell selection through readCellSelection; insertRow, the first write, is refused coded | selection: resolveCommandSelection, readCommandSelection |
| selectTableCells | reads-payload | resolveLiveCell, then tableRangeFor to anchorsOf to validPayload (TableSelection.ts:99-107); apply writeCellSelection Actions:1212 (swallows errors) | n/a | rejected: invalid-cell-target | selection: resolveCommandSelection, readCommandSelection |
| select | none | cellsForCaret (projection) Actions:746; writeCellSelection :1212 | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| navigate | reads-payload | resolveShiftArrowCellRange or cellSelectionHeadPosition to anchorsOf (TableSelection.ts:152, 255, 283) | n/a | rejected (validPayload); falls back to text navigation | selection: resolveCommandSelection, readCommandSelection |
| selectPoint | reads-payload | shift-click: resolvePointerCellRange (residentCommandSelection.ts:475) to commonTableFor (projection) and anchorsOf | n/a | rejected (validPayload); an unavailable table has no laid-out cells to hit | explicit-layout: a layout hit, laid out by construction; writes nothing |
| extendSelection | reads-payload | as selectPoint | n/a | rejected | explicit-layout: a layout hit, laid out by construction; writes nothing |
| insertText | none | insertText or replaceRange Actions:1263-1265; writeCellSelection (guarded) | n/a | a range removes a table embed whole; ranges cannot span cells (single-story check, residentCommandAnchors.ts:49) | selection: resolveCommandSelection, readCommandSelection |
| replaceSelection | none | as insertText | n/a | as insertText | selection: resolveCommandSelection, readCommandSelection |
| deleteBackward | reads-payload | preflight tableBoundaryDeleteTarget (tableBoundaryDelete.ts:27-35 via Actions:788 and :485-493); apply deleteRange Actions:1276 | n/a | tableBoundaryDeleteTarget treats an incomplete payload as no table to enter, so Backspace never moves into a hidden cell | selection: resolveCommandSelection, readCommandSelection |
| deleteForward | none | as deleteBackward | n/a | forward returns `at` for any table without reading the payload, so Delete before a table is a noop | selection: resolveCommandSelection, readCommandSelection |
| paragraphBreak | none | deleteRange Actions:1306, splitParagraph :1311 | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| lineBreak | none | deleteRange Actions:1289, insertLineBreak :1293 | n/a | none | selection: resolveCommandSelection, readCommandSelection |
| toggleMark | reads-payload | engine.formatRange per cell for toggles, engine.toggleMark for value marks and for a text selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| formatRange | reads-payload | engine.formatRange per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| clearFormatting | reads-payload | engine.clearFormatting per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| setParagraphAttrs | reads-payload | engine.setParagraphAttrs per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| applyParagraphStyle | reads-payload | engine.applyParagraphStyle per cell of selectedCellRanges, else the selection | n/a | selectedCellRanges (TableSelection.ts) reads it for a multi-cell range only; an unavailable table holds no live cell, so the text selection is formatted | selection: resolveCommandSelection, readCommandSelection |
| setReadOnly | none | none | n/a | none | none |
