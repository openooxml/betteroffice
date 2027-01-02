import type { YrsCellLoc, YrsLoc, YrsStoryRange, YrsTableLoc, YrsTableRange } from './index';
import { cellSelectionContainsCaret } from './cellSelectionFormatting';
import { cellsInRange, embedPlainText, leadingHeaderRows, tableAnchors, tableRowGrid, type TableCellAnchor, type TablePayload } from './storyPlainText';
import { sortRows } from './tableSort';
import type {
  DocxCommandIntent,
  DocxCommandSelection,
  DocxRowFormat,
  DocxTableColumnPatch,
  DocxTableSortPatch,
  DocxWorkerCommandEngine,
  DocxWorkerCommandState,
} from './residentCommandProtocol';
import { readCellSelection, resolveLiveCell, rootOf } from './residentCommandTableSelection';
import { isLockedContentRefusal } from './lockedControls';
import { prepareFormulas, type FormulaEdit } from './tableFormulaCommand';
import { isTableUnavailableRefusal, isUnavailableTablePayload } from './tableUnavailable';

export type TableCommandKind =
  | 'autoFitTable'
  | 'insertTableRow' | 'insertTableColumn'
  | 'deleteTableRow' | 'deleteTableColumn' | 'deleteTable'
  | 'mergeTableCells' | 'splitTableCell' | 'setTableCellShading' | 'setTableBorders' | 'setTableProperties'
  | 'setTableHeaderRows';

export type TableCommandIntent = Extract<DocxCommandIntent, { kind: TableCommandKind }>;

export const MIN_COLUMN_TWIPS = 300;
export const MAX_TABLE_TWIPS = 31680;

export interface DocxTableCommandTarget {
  /** Width of every laid-out column once the command is applied. */
  columnWidths?: number[];
  /** What fixes the table at the sum of `columnWidths`; missing when it has these properties. */
  fixedWidth?: { tableLayout: 'fixed'; widthType: 'dxa'; width: number };
  rowFormats?: DocxRowFormat[];
  focused: YrsCellLoc;
  range: YrsTableRange;
  table: YrsTableLoc;
  near: YrsLoc | null;
  /** Current row indexes in their sorted order. */
  order?: number[];
  /** Grid widths that fit the content, none when the table already has them, `null` until the document is laid out. */
  fittedColumns?: number[] | null;
  formulas?: FormulaEdit;
}

const TABLE_COMMANDS = {
  insertTableRow: true, insertTableColumn: true, deleteTableRow: true, deleteTableColumn: true,
  deleteTable: true, mergeTableCells: true, splitTableCell: true, setTableCellShading: true, setTableBorders: true, setTableProperties: true,
  autoFitTable: true,
  setTableHeaderRows: true,
} satisfies Record<TableCommandKind, true>;

export function isTableCommandKind(kind: string): kind is TableCommandKind {
  return Object.hasOwn(TABLE_COMMANDS, kind);
}

/** @internal The table the selection is in, and the cells selected there. */
export function resolveTableTarget(
  engine: DocxWorkerCommandEngine,
  selection: DocxCommandSelection
): { focused: YrsCellLoc; range: YrsTableRange; table: YrsTableLoc } | null {
  const focused = resolveLiveCell(engine, selection.focus.story);
  if (!focused) return null;
  const table = { story: focused.story, tableIndex: focused.tableIndex };
  const selected = readCellSelection(engine);
  const range = selected && [selected.anchor, selected.head].every((end) =>
    end.story === focused.story && end.tableIndex === focused.tableIndex) &&
    cellSelectionContainsCaret(engine, selected, selection.focus.story)
    ? selected : { anchor: focused, head: focused };
  return { focused, range, table };
}

/**
 * For a story in no laid-out cell, the one unavailable table whose rows name it as a cell, looked
 * up in every story the story id starts with: `undefined` when no such story holds an unavailable
 * table, `null` when none or several of them name it.
 */
function unavailableTableHolding(
  engine: DocxWorkerCommandEngine,
  story: string
): { cell: YrsCellLoc; table: YrsTableLoc } | null | undefined {
  let seen = false;
  const tied: YrsCellLoc[] = [];
  for (let cut = story.indexOf(':'); cut > 0; cut = story.indexOf(':', cut + 1)) {
    const parent = story.slice(0, cut);
    if (!engine.geometryReader.hasStory(parent)) continue;
    for (let tableIndex = 0; ; tableIndex += 1) {
      const payload = engine.tablePayload(parent, tableIndex) as TablePayload | null;
      if (!payload) break;
      if (!isUnavailableTablePayload(payload)) continue;
      seen = true;
      if (!Array.isArray(payload.rows)) continue;
      payload.rows.forEach((row, rowIndex) => row.cells?.forEach((cell, column) => {
        if (cell.story === story) tied.push({ story: parent, tableIndex, row: rowIndex, column });
      }));
    }
  }
  if (!seen) return undefined;
  if (tied.length !== 1) return null;
  const cell = tied[0]!;
  return { cell, table: { story: cell.story, tableIndex: cell.tableIndex } };
}

export function nearTable(engine: DocxWorkerCommandEngine, table: YrsTableLoc): YrsLoc | null {
  const segments = engine.geometryReader.storySegments(table.story);
  let ordinal = 0;
  let target = -1;
  for (let index = 0; index < segments.length; index += 1) {
    const segment = segments[index]!;
    if (segment.kind !== 'embed' || segment.embedKind !== 'table') continue;
    if (ordinal === table.tableIndex) {
      target = index;
      break;
    }
    ordinal += 1;
  }
  if (target < 0) return null;
  const following = segments.slice(target + 1).find((segment) => segment.kind === 'pilcrow');
  const preceding = segments.slice(0, target).reverse().find((segment) => segment.kind === 'pilcrow');
  const paragraph = following ?? preceding;
  return paragraph?.kind === 'pilcrow'
    ? { story: table.story, paraId: paragraph.paraId, offset: 0 }
    : null;
}

/** Live tables holding a story, innermost first; empty outside tables. */
export function liveTableAncestors(engine: DocxWorkerCommandEngine, story: string): YrsTableLoc[] {
  const tables: YrsTableLoc[] = [];
  for (let cell = resolveLiveCell(engine, story); cell; cell = resolveLiveCell(engine, cell.story)) {
    tables.push({ story: cell.story, tableIndex: cell.tableIndex });
  }
  return tables;
}

type TableFormat = Extract<Extract<TableCommandIntent, { kind: 'setTableProperties' }>['payload'], { op: 'format' }>['patch'];

function tableFormat(payload: Extract<TableCommandIntent, { kind: 'setTableProperties' }>['payload']): TableFormat {
  switch (payload.op) {
    case 'patch': return { table: payload.patch };
    case 'equalRows': case 'sort': case 'formula': case 'updateFormulas': return {};
    case 'format': return payload.patch;
  }
}

/** The rows or columns `range` covers, or all `count` of them when it covers one. */
function sharedSpan(range: YrsTableRange, axis: 'row' | 'column', count: number): [number, number] {
  const first = Math.min(range.anchor[axis], range.head[axis]);
  const last = Math.max(range.anchor[axis], range.head[axis]);
  return first === last ? [0, count - 1] : [first, last];
}

/**
 * The width of every laid-out column after `width` is given to the columns `range` covers. Fixing
 * the layout stops autofit, so the other columns keep the widths they are `shown` at. Grid columns
 * no laid-out row reaches are not in `shown` and take no part in the table width.
 */
function changedColumnWidths(data: TablePayload, range: YrsTableRange, { width }: DocxTableColumnPatch, shown: readonly number[]):
  Pick<DocxTableCommandTarget, 'columnWidths' | 'fixedWidth'> | { reason: string } {
  if (Math.max(range.anchor.column, range.head.column) >= shown.length || shown.length > tableAnchors(data).columns ||
    !shown.every((column) => column > 0)) {
    return { reason: 'invalid-cell-target' };
  }
  const columnWidths = [...shown];
  if (width === 'equal') {
    const [first, last] = sharedSpan(range, 'column', shown.length);
    const count = last - first + 1;
    const total = shown.slice(first, last + 1).reduce((sum, column) => sum + column, 0);
    for (let index = 0; index < count; index += 1) {
      columnWidths[first + index] = Math.round(total * (index + 1) / count) - Math.round(total * index / count);
    }
    if (total / count < MIN_COLUMN_TWIPS) return { reason: 'invalid-table-size' };
  } else {
    columnWidths.fill(width, Math.min(range.anchor.column, range.head.column), Math.max(range.anchor.column, range.head.column) + 1);
  }
  const tableWidth = Math.round(columnWidths.reduce((sum, column) => sum + column, 0));
  const { tableLayout, widthType, width: stored } = data.tblPr ?? {};
  return { columnWidths, ...(tableLayout === 'fixed' && widthType === 'dxa' && stored === tableWidth
    ? {} : { fixedWidth: { tableLayout: 'fixed', widthType: 'dxa', width: tableWidth } }) };
}

export function preflightTableCommand(
  engine: DocxWorkerCommandEngine,
  command: TableCommandIntent,
  selection: DocxCommandSelection,
  range: YrsStoryRange
): { target: DocxTableCommandTarget } | { reason: string } {
  let resolved = resolveTableTarget(engine, selection);
  if (!resolved) {
    const held = unavailableTableHolding(engine, selection.focus.story);
    if (held === undefined) return { reason: 'invalid-cell-target' };
    if (command.kind !== 'deleteTable' || command.payload.suggesting !== undefined || !held) return { reason: 'table-unavailable' };
    resolved = { focused: held.cell, range: { anchor: held.cell, head: held.cell }, table: held.table };
  }
  if (rootOf(resolved.table.story) !== 'body') return { reason: 'invalid-selection' };
  if (command.payload.suggesting !== undefined &&
    command.kind !== 'insertTableRow' && command.kind !== 'deleteTableRow' && command.kind !== 'deleteTable') {
    return { reason: 'unsupported-suggesting' };
  }
  if (command.kind === 'mergeTableCells' &&
    expandedRangeAnchorCount(engine, resolved.focused, resolved.range) < 2) {
    return { reason: 'invalid-selection' };
  }
  if (command.kind === 'splitTableCell') {
    const found = liveAnchor(engine, resolved.focused);
    if (!found) return { reason: 'invalid-cell-target' };
    if (command.payload.rows < found.rowspan || command.payload.columns < found.colspan ||
      (command.payload.rows === 1 && command.payload.columns === 1)) {
      return { reason: 'invalid-table-size' };
    }
  }
  if (command.kind === 'setTableHeaderRows') {
    const payload = engine.tablePayload(resolved.table.story, resolved.table.tableIndex) as TablePayload | null;
    if (payload && !isUnavailableTablePayload(payload) && command.payload.count > payload.rows.length) return { reason: 'invalid-table-size' };
  }
  if (command.kind === 'setTableProperties' && command.payload.expectVersion !== undefined &&
    command.payload.expectVersion !== engine.proposalEngine.version()) {
    return { reason: 'stale-version' };
  }
  if (command.kind === 'setTableProperties' && command.payload.op === 'sort') {
    const order = sortedOrder(engine, resolved, command.payload.patch);
    return typeof order === 'string' ? { reason: order } : { target: { ...resolved, near: null, order } };
  }
  if (command.kind === 'setTableProperties' && (command.payload.op === 'formula' || command.payload.op === 'updateFormulas')) {
    const formulas = prepareFormulas(engine, resolved, command.payload.patch, range);
    return 'reason' in formulas ? formulas : { target: { ...resolved, near: null, formulas } };
  }
  if (command.kind === 'autoFitTable') {
    return { target: { ...resolved, near: null, fittedColumns: engine.fittedColumnWidths(resolved.table) } };
  }
  if (command.kind === 'setTableProperties' && command.payload.op !== 'patch') {
    const data = engine.tablePayload(resolved.table.story, resolved.table.tableIndex) as TablePayload | null;
    if (!data || isUnavailableTablePayload(data)) return { reason: 'invalid-cell-target' };
    const { anchors } = tableAnchors(data);
    const range = wholeCellRange(anchors, resolved.range);
    if (command.payload.op === 'equalRows') {
      const [first, last] = sharedSpan(range, 'row', data.rows.length);
      const heights = engine.equalRowHeights(resolved.table, first, last);
      if (heights === undefined) return { reason: 'layout-pending' };
      if (heights === null) return { reason: 'unsupported-table-rows' };
      if (heights.some(([, height]) => typeof height === 'object' &&
        ('exact' in height ? height.exact : height.atLeast) > MAX_TABLE_TWIPS)) return { reason: 'invalid-table-size' };
      return { target: { ...resolved, near: null,
        rowFormats: heights.map(([row, height]) => [row, row, { height }] as const) } };
    }
    const { rows, columns } = tableFormat(command.payload);
    const shown = columns && engine.shownColumnWidths(resolved.table);
    if (columns && shown === undefined) return { reason: 'layout-pending' };
    if (shown === null) return { reason: 'unsupported-table-columns' };
    const widths = columns && shown && changedColumnWidths(data, range, columns, shown);
    if (widths && 'reason' in widths) return widths;
    const rowFormats = rows && [[range.anchor.row, lastStartingRow(anchors, range), rows] as const];
    return { target: { ...resolved, near: null, ...widths, ...(rowFormats ? { rowFormats } : {}) } };
  }
  const removes = command.kind === 'deleteTable' || command.kind === 'deleteTableRow' || command.kind === 'deleteTableColumn';
  return { target: { ...resolved, near: removes ? nearTable(engine, resolved.table) : null } };
}

/** What a cell shows, without text suggested for deletion. */
function cellText(engine: DocxWorkerCommandEngine, story: string): string {
  return engine.geometryReader.storySegments(story).map((part) => {
    if (part.kind === 'pilcrow') return '\n';
    if (part.attributes.del) return '';
    return part.kind === 'text' ? part.text : embedPlainText(engine.geometryReader, part.embedKind, part.payload);
  }).join('').trim();
}

/** The sorted order of all rows of the table, or the reason it cannot be sorted. */
function sortedOrder(
  engine: DocxWorkerCommandEngine,
  { table, range }: { table: YrsTableLoc; range: YrsTableRange },
  { keys, header, rows: chosen, language = 'en' }: DocxTableSortPatch
): number[] | string {
  const payload = engine.tablePayload(table.story, table.tableIndex) as TablePayload | null;
  if (!payload || isUnavailableTablePayload(payload) || !payload.rows?.length) return 'invalid-cell-target';
  const { rows } = payload;
  const columns = rows[0]!.cells.length;
  if (rows.some((row) => row.trPr?.trIns || row.trPr?.trDel)) return 'pending-revisions';
  // A cell that the file merges with the one above, but that holds something of its own, has no span here.
  const continuesMerge = (cell: { tcPr?: Record<string, unknown> }) =>
    (cell.tcPr?._originalFormatting as { vMerge?: unknown } | null | undefined)?.vMerge === 'continue';
  if (rows.some((row) => row.cells.length !== columns || tableRowGrid(row.trPr).before || tableRowGrid(row.trPr).after || row.cells.some(continuesMerge)) ||
    tableAnchors(payload).anchors.some((cell) => cell.rowspan > 1 || cell.colspan > 1)) return 'merged-cells';
  if (keys.some((key) => key.column >= columns)) return 'invalid-cell-target';
  const [top, last] = chosen === 'all' ? [0, rows.length - 1]
    : [Math.min(range.anchor.row, range.head.row), Math.max(range.anchor.row, range.head.row)];
  // Rows repeated on every page have to stay first, so they are the header of the whole table.
  let first = Math.max(top, leadingHeaderRows(payload));
  if (header && first === top) first += 1;
  if (last <= first) return 'too-few-rows';
  const moved = sortRows(rows.slice(first, last + 1).map((row) => row.cells.map((cell) => cellText(engine, cell.story))), keys, language);
  if (typeof moved === 'string') return moved;
  const order = rows.map((_, row) => row < first || row > last ? row : first + moved[row - first]!);
  return order.every((from, to) => from === to) || !engine.tableRowsSharingRanges(table).some((row) => order[row] !== row)
    ? order : 'range-across-rows';
}

/** @internal The last row a cell of `range` starts in. Word gives no height to the rows below it and leaves their page breaks alone. */
export function lastStartingRow(anchors: readonly TableCellAnchor[], range: YrsTableRange): number {
  return Math.max(range.anchor.row, ...cellsInRange(anchors, range).map(({ row }) => row));
}

function liveAnchors(engine: DocxWorkerCommandEngine, at: YrsCellLoc) {
  const payload = engine.tablePayload(at.story, at.tableIndex) as TablePayload | null;
  return payload && !isUnavailableTablePayload(payload) && Array.isArray(payload.rows)
    ? tableAnchors(payload).anchors
    : null;
}

function coveringAnchor(anchors: readonly TableCellAnchor[], at: YrsCellLoc): TableCellAnchor | null {
  return anchors.find((anchor) =>
    anchor.row <= at.row && at.row < anchor.row + anchor.rowspan &&
    anchor.column <= at.column && at.column < anchor.column + anchor.colspan) ?? null;
}

/**
 * @internal `range` widened to hold whole every cell it touches, as the engine widens it. One slot
 * stays in its row and takes every column of its cell: Word gives a width to all of them and a
 * height to the first row alone.
 */
export function wholeCellRange(anchors: readonly TableCellAnchor[], range: YrsTableRange): YrsTableRange {
  if (range.anchor.row === range.head.row && range.anchor.column === range.head.column) {
    const cell = coveringAnchor(anchors, range.anchor);
    return !cell ? range : { anchor: { ...range.anchor, column: cell.column },
      head: { ...range.head, column: cell.column + cell.colspan - 1 } };
  }
  let top = Math.min(range.anchor.row, range.head.row);
  let bottom = Math.max(range.anchor.row, range.head.row) + 1;
  let left = Math.min(range.anchor.column, range.head.column);
  let right = Math.max(range.anchor.column, range.head.column) + 1;
  for (;;) {
    const beforeTop = top;
    const beforeBottom = bottom;
    const beforeLeft = left;
    const beforeRight = right;
    for (const anchor of anchors) {
      const intersects = anchor.row < bottom && anchor.row + anchor.rowspan > top &&
        anchor.column < right && anchor.column + anchor.colspan > left;
      if (!intersects) continue;
      top = Math.min(top, anchor.row);
      bottom = Math.max(bottom, anchor.row + anchor.rowspan);
      left = Math.min(left, anchor.column);
      right = Math.max(right, anchor.column + anchor.colspan);
    }
    if (beforeTop === top && beforeBottom === bottom && beforeLeft === left && beforeRight === right) break;
  }
  return { anchor: { ...range.anchor, row: top, column: left }, head: { ...range.head, row: bottom - 1, column: right - 1 } };
}

function expandedRangeAnchorCount(
  engine: DocxWorkerCommandEngine,
  at: YrsCellLoc,
  range: YrsTableRange
): number {
  const anchors = liveAnchors(engine, at);
  return anchors ? cellsInRange(anchors, range).length : 0;
}

function liveAnchor(engine: DocxWorkerCommandEngine, at: YrsCellLoc) {
  const anchors = liveAnchors(engine, at);
  return anchors ? coveringAnchor(anchors, at) : null;
}

function nearestCellStory(engine: DocxWorkerCommandEngine, at: YrsCellLoc): string | null {
  const anchors = liveAnchors(engine, at);
  if (!anchors) return null;
  const covering = coveringAnchor(anchors, at);
  if (covering) return covering.story;
  const column = anchors
    .filter((anchor) => anchor.column <= at.column && at.column < anchor.column + anchor.colspan)
    .sort((left, right) => Math.abs(left.row - at.row) - Math.abs(right.row - at.row));
  const ordered = anchors.slice().sort((left, right) =>
    (Math.abs(left.row - at.row) - Math.abs(right.row - at.row)) ||
    (Math.abs(left.column - at.column) - Math.abs(right.column - at.column)));
  return (column[0] ?? ordered[0])?.story ?? null;
}

export function syncCellSelectionWithCaret(engine: DocxWorkerCommandEngine, story: string): void {
  const cell = resolveLiveCell(engine, story);
  if (!cell) {
    engine.clearCellSelection();
    return;
  }
  try {
    engine.setCellSelection({ anchor: cell, head: cell });
  } catch (error) {
    if (!isTableUnavailableRefusal(error)) throw error;
    engine.clearCellSelection();
  }
}

export interface TableCommandSink {
  caret(at: YrsLoc): void;
  repair(): boolean;
}

function caretInCellStory(
  engine: DocxWorkerCommandEngine,
  story: string | null,
  keep: YrsLoc
): YrsLoc | null {
  if (!story || !engine.geometryReader.hasStory(story)) return null;
  if (keep.story === story) {
    const spans = engine.geometryReader.paragraphSpans(story);
    const length = spans.find((span) => span.paraId === keep.paraId)?.length;
    if (length !== undefined) return { story, paraId: keep.paraId, offset: Math.min(keep.offset, length) };
  }
  const paragraph = engine.geometryReader.paragraphSpans(story)[0];
  return paragraph ? { story, paraId: paragraph.paraId, offset: 0 } : null;
}

function writeFormulas(
  engine: DocxWorkerCommandEngine,
  edit: FormulaEdit,
  keep: YrsLoc,
  place: (at: YrsLoc | null) => void
): void {
  if ('update' in edit) {
    if (edit.update.length) engine.updateFormulas(edit.update);
    place(caretInCellStory(engine, keep.story, keep));
    return;
  }
  const { range } = engine.insertFormula(edit.insert);
  if (!range) throw new Error('Formula receipt lacks range');
  // The text goes after the formula is in, so that the formula is formatted like it.
  const removed = edit.over && engine.deleteRange(edit.over).range;
  place(removed ? { story: removed.story, paraId: removed.start.paraId, offset: removed.start.offset + 1 }
    : { story: range.story, ...range.end });
}

/** Runs inside the caller's discrete undo group. */
export function applyTableCommand(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  command: TableCommandIntent,
  target: DocxTableCommandTarget,
  keep: YrsLoc,
  sink: TableCommandSink
): void {
  const version = engine.proposalEngine.version();
  const place = (at: YrsLoc | null) => {
    if (!at) {
      sink.repair();
      return;
    }
    sink.caret(at);
    syncCellSelectionWithCaret(engine, at.story);
  };
  switch (command.kind) {
    case 'insertTableRow':
    case 'insertTableColumn':
      engine.setCellSelection({ anchor: target.focused, head: target.focused });
      try {
        if (command.kind === 'insertTableRow') engine.insertRow(target.focused, command.payload.side, command.payload.suggesting);
        else engine.insertColumn(target.focused, command.payload.side);
      } catch (error) {
        if (isLockedContentRefusal(error)) engine.setCellSelection(target.range);
        throw error;
      }
      place(caretInCellStory(engine, keep.story, keep));
      break;
    case 'deleteTableRow':
    case 'deleteTableColumn': {
      const receipt = command.kind === 'deleteTableRow'
        ? engine.deleteRow(target.range, command.payload.suggesting)
        : engine.deleteColumn(target.range);
      if (receipt.deletedTable) {
        place(target.near);
        break;
      }
      const surviving = readCellSelection(engine)?.anchor ?? target.focused;
      place(caretInCellStory(engine, nearestCellStory(engine, surviving), keep));
      break;
    }
    case 'deleteTable':
      place(engine.deleteTable(target.table, command.payload.suggesting).deletedTable
        ? target.near : caretInCellStory(engine, keep.story, keep));
      break;
    case 'mergeTableCells': {
      engine.mergeCells(target.range);
      const surviving = readCellSelection(engine)?.anchor ?? target.range.anchor;
      place(caretInCellStory(engine, nearestCellStory(engine, surviving), keep));
      break;
    }
    case 'splitTableCell': {
      const topLeft = liveAnchor(engine, target.focused)?.story ?? target.focused.story;
      engine.splitCell(target.focused, command.payload.rows, command.payload.columns);
      place(caretInCellStory(engine, topLeft, keep));
      break;
    }
    case 'autoFitTable':
      if (target.fittedColumns?.length) engine.fitTableColumns(target.table, target.fittedColumns);
      break;
    case 'setTableCellShading':
      engine.setCellShading(target.range, command.payload.color);
      break;
    case 'setTableBorders':
      engine.setCellBorders(target.range, command.payload.borders);
      break;
    case 'setTableProperties': {
      if (command.payload.op === 'sort') {
        if (target.order?.some((from, to) => from !== to)) {
          engine.reorderTableRows(target.table, target.order);
          if (command.payload.patch.rows === 'all') place(caretInCellStory(engine, keep.story, keep));
          else engine.setCellSelection(target.range);
        }
        break;
      }
      if (target.formulas) {
        writeFormulas(engine, target.formulas, keep, place);
        break;
      }
      const { table, cells } = tableFormat(command.payload);
      const { columnWidths, fixedWidth, rowFormats } = target;
      if (fixedWidth || table) engine.setTableProperties(target.table, { ...fixedWidth, ...table });
      if (columnWidths) engine.setColumnWidths(target.table, columnWidths);
      if (rowFormats) engine.setRowFormats(target.table, rowFormats);
      if (cells) engine.setCellTextFormat(target.range, { ...cells });
      break;
    }
    case 'setTableHeaderRows':
      engine.setTableHeaderRows(target.table, command.payload.count);
      break;
  }
  if (engine.proposalEngine.version() !== version) state.storedMarks = null;
}
