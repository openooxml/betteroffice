import type { YrsCellLoc, YrsLoc, YrsTableLoc, YrsTableRange } from './index';
import { tableAnchors, type TableCellAnchor, type TablePayload } from './storyPlainText';
import type {
  DocxColumnWidthPatch,
  DocxCommandIntent,
  DocxCommandSelection,
  DocxTableRowPatch,
  DocxWorkerCommandEngine,
  DocxWorkerCommandState,
} from './residentCommandProtocol';
import { readCellSelection, resolveLiveCell, rootOf } from './residentCommandTableSelection';
import { isTableUnavailableRefusal, isUnavailableTablePayload } from './tableUnavailable';

export type TableCommandKind =
  | 'insertTableRow' | 'insertTableColumn'
  | 'deleteTableRow' | 'deleteTableColumn' | 'deleteTable'
  | 'mergeTableCells' | 'splitTableCell' | 'setTableCellShading' | 'setTableBorders' | 'setTableProperties';

export type TableCommandIntent = Extract<DocxCommandIntent, { kind: TableCommandKind }>;

export const MIN_COLUMN_TWIPS = 300;
/** Painted columns within this of the stored grid count as the same width. */
const PAINTED_GRID_TOLERANCE_TWIPS = 30;

export interface DocxTableCommandTarget {
  /** Width of every column once the command is applied. */
  columnWidths?: number[];
  rowFormat?: { first: number; last: number; format: DocxTableRowPatch };
  focused: YrsCellLoc;
  range: YrsTableRange;
  table: YrsTableLoc;
  near: YrsLoc | null;
}

const TABLE_COMMANDS = {
  insertTableRow: true, insertTableColumn: true, deleteTableRow: true, deleteTableColumn: true,
  deleteTable: true, mergeTableCells: true, splitTableCell: true, setTableCellShading: true, setTableBorders: true, setTableProperties: true,
} satisfies Record<TableCommandKind, true>;

export function isTableCommandKind(kind: string): kind is TableCommandKind {
  return Object.hasOwn(TABLE_COMMANDS, kind);
}

function resolveTableTarget(
  engine: DocxWorkerCommandEngine,
  selection: DocxCommandSelection
): { focused: YrsCellLoc; range: YrsTableRange; table: YrsTableLoc } | null {
  const focused = resolveLiveCell(engine, selection.focus.story);
  if (!focused) return null;
  const table = { story: focused.story, tableIndex: focused.tableIndex };
  const selected = readCellSelection(engine);
  const range = selected && [selected.anchor, selected.head].every((end) =>
    end.story === focused.story && end.tableIndex === focused.tableIndex) &&
    Math.min(selected.anchor.row, selected.head.row) <= focused.row &&
    focused.row <= Math.max(selected.anchor.row, selected.head.row) &&
    Math.min(selected.anchor.column, selected.head.column) <= focused.column &&
    focused.column <= Math.max(selected.anchor.column, selected.head.column)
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
    case 'rows': return { rows: payload.patch };
    case 'columnWidth': return { columnWidth: payload.patch };
    case 'equalRows': return {};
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
 * The width of every column after `width` is given to the columns `range` covers. Fixing the layout
 * stops autofit, so the other columns keep the widths they are shown at.
 */
function changedColumnWidths(data: TablePayload, range: YrsTableRange, { width, paintedColumnTwips: painted }: DocxColumnWidthPatch):
  { columnWidths: number[] } | { reason: string } {
  const stored = data.grid ?? [];
  const refit = painted?.length === stored.length &&
    painted.some((shown, column) => !(Math.abs(shown - Number(stored[column])) <= PAINTED_GRID_TOLERANCE_TWIPS));
  const grid: readonly unknown[] = refit ? painted : stored;
  const { columns } = tableAnchors(data);
  if (grid.length !== columns || !grid.every((n): n is number => typeof n === 'number' && n > 0)) {
    return { reason: 'invalid-cell-target' };
  }
  const columnWidths = [...grid];
  if (width === 'equal') {
    const [first, last] = sharedSpan(range, 'column', columns);
    const count = last - first + 1;
    const total = grid.slice(first, last + 1).reduce((sum, column) => sum + column, 0);
    for (let index = 0; index < count; index += 1) {
      columnWidths[first + index] = Math.round(total * (index + 1) / count) - Math.round(total * index / count);
    }
    if (total / count < MIN_COLUMN_TWIPS) return { reason: 'invalid-table-size' };
  } else {
    columnWidths.fill(width, Math.min(range.anchor.column, range.head.column), Math.max(range.anchor.column, range.head.column) + 1);
  }
  return { columnWidths };
}

export function preflightTableCommand(
  engine: DocxWorkerCommandEngine,
  command: TableCommandIntent,
  selection: DocxCommandSelection
): { target: DocxTableCommandTarget } | { reason: string } {
  let resolved = resolveTableTarget(engine, selection);
  if (!resolved) {
    const held = unavailableTableHolding(engine, selection.focus.story);
    if (held === undefined) return { reason: 'invalid-cell-target' };
    if (command.kind !== 'deleteTable' || !held) return { reason: 'table-unavailable' };
    resolved = { focused: held.cell, range: { anchor: held.cell, head: held.cell }, table: held.table };
  }
  if (rootOf(resolved.table.story) !== 'body') return { reason: 'invalid-selection' };
  if (command.payload.suggesting !== undefined &&
    command.kind !== 'insertTableRow' && command.kind !== 'deleteTableRow') {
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
  if (command.kind === 'setTableProperties' && command.payload.expectVersion !== undefined &&
    command.payload.expectVersion !== engine.proposalEngine.version()) {
    return { reason: 'stale-version' };
  }
  if (command.kind === 'setTableProperties' && command.payload.op !== 'patch') {
    const data = engine.tablePayload(resolved.table.story, resolved.table.tableIndex) as TablePayload | null;
    if (!data || isUnavailableTablePayload(data)) return { reason: 'invalid-cell-target' };
    const { range } = resolved;
    if (command.payload.op === 'equalRows') {
      const painted = command.payload.patch.paintedRowTwips;
      if (painted.length !== data.rows.length) return { reason: 'stale-version' };
      const [first, last] = sharedSpan(range, 'row', painted.length);
      // The tallest row: at a smaller height its content would keep it taller than the others.
      const height = Math.round(painted.slice(first, last + 1).reduce((tallest, row) => Math.max(tallest, row), 0));
      return { target: { ...resolved, near: null, rowFormat: { first, last, format: { height: { atLeast: height } } } } };
    }
    const { rows, columnWidth } = tableFormat(command.payload);
    const widths = columnWidth && changedColumnWidths(data, range, columnWidth);
    if (widths && 'reason' in widths) return widths;
    const rowFormat = rows && { first: Math.min(range.anchor.row, range.head.row),
      last: Math.max(range.anchor.row, range.head.row), format: rows };
    return { target: { ...resolved, near: null, ...widths, ...(rowFormat ? { rowFormat } : {}) } };
  }
  const removes = command.kind === 'deleteTable' || command.kind === 'deleteTableRow' || command.kind === 'deleteTableColumn';
  return { target: { ...resolved, near: removes ? nearTable(engine, resolved.table) : null } };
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

function expandedRangeAnchorCount(
  engine: DocxWorkerCommandEngine,
  at: YrsCellLoc,
  range: YrsTableRange
): number {
  const anchors = liveAnchors(engine, at);
  if (!anchors) return 0;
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
  return anchors.filter((anchor) =>
    anchor.row >= top && anchor.row + anchor.rowspan <= bottom &&
    anchor.column >= left && anchor.column + anchor.colspan <= right).length;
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
      engine.setCellSelection({ anchor: target.focused, head: target.focused });
      engine.insertRow(target.focused, command.payload.side, command.payload.suggesting);
      place(caretInCellStory(engine, keep.story, keep));
      break;
    case 'insertTableColumn':
      engine.setCellSelection({ anchor: target.focused, head: target.focused });
      engine.insertColumn(target.focused, command.payload.side);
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
      engine.deleteTable(target.table);
      place(target.near);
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
    case 'setTableCellShading':
      engine.setCellShading(target.range, command.payload.color);
      break;
    case 'setTableBorders':
      engine.setCellBorders(target.range, command.payload.borders);
      break;
    case 'setTableProperties': {
      const { table } = tableFormat(command.payload);
      const { columnWidths, rowFormat } = target;
      const fixed = columnWidths && { tableLayout: 'fixed' as const, widthType: 'dxa',
        width: Math.round(columnWidths.reduce((sum, width) => sum + width, 0)) };
      if (fixed || table) engine.setTableProperties(target.table, { ...fixed, ...table });
      columnWidths?.forEach((width, column) => engine.setColumnWidth({ ...target.focused, column }, width));
      if (rowFormat) engine.setRowFormat(target.table, rowFormat.first, rowFormat.last, rowFormat.format);
      break;
    }
  }
  if (engine.proposalEngine.version() !== version) state.storedMarks = null;
}
