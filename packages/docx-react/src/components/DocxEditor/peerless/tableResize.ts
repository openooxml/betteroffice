import { tableRowEdges, type TableCellBox, type TableRowEdge } from '../internals/tableRowEdges';
import type { PeerlessPropertyIntent } from './inputEvents';
import { geometryMatchesDocument, type PeerlessFrameGeometry, type PeerlessViewSnapshot } from './viewStore';

/** Twips per layout pixel. */
const TWIPS_PER_PX = 15;
const MIN_COLUMN_PX = 20;
const MIN_ROW_PX = 1;

/** @internal A draggable border of one table fragment on one page, in page-local layout px. */
export interface TableResizeHandle {
  id: string;
  /** Shared by the pieces of one border that merged cells interrupt. */
  border: string;
  kind: 'col' | 'right';
  table: string;
  pageIndex: number;
  /** Grid boundary the border sits on: the right edge of column `columnEdge - 1`. */
  columnEdge: number;
  x: number;
  top: number;
  bottom: number;
  /** How far left the border may go before a neighbouring column reaches its minimum width; -Infinity for an outer edge there. */
  minDelta: number;
  /** How far right it may go, or Infinity for the outer edge. */
  maxDelta: number;
  /** A drag to the left widens the column before the border, in a table that runs from right to left. */
  mirrored: boolean;
  /** A cell of the table: the worker resolves the table from it, and its handle outlives other tables moving. */
  cell: string;
  /** Grid column of `cell` and columns of its table when the handle was built. */
  cellColumn: number;
  columns: number;
}

/** Joins touching stretches, so a border has one handle for each piece no merged cell covers. */
function visibleStretches(parts: { start: number; end: number }[]) {
  const stretches: { start: number; end: number }[] = [];
  for (const { start, end } of parts.sort((a, b) => a.start - b.start)) {
    const last = stretches[stretches.length - 1];
    if (last && start <= last.end + 0.5) last.end = Math.max(last.end, end);
    else stretches.push({ start, end });
  }
  return stretches;
}

function isBodyStory(story: string): boolean {
  return story === 'body' || story.startsWith('body:');
}

function presentedObjects(geometry: PeerlessFrameGeometry | null | undefined) {
  const objects = geometry?.objects;
  return geometry && objects && objects.version === geometry.documentVersion &&
    objects.frameEpoch === geometry.frameEpoch && objects.layoutRevision === geometry.layoutRevision ? objects : null;
}

type Placement = { column: number; columns: number };

/** Where a cell sits in the grid that a resize counts, which its row may enter late. */
const inGrid = (placement: Placement): Placement => (placement as { grid?: Placement }).grid ?? placement;

/** Whether the columns of the table run from right to left, and whether its left side moves with its width, as at the right side of the text. */
const direction = (placement: Placement) => {
  const { rightToLeft = false, growsLeft = false } = placement as { rightToLeft?: boolean; growsLeft?: boolean };
  return { rightToLeft, growsLeft };
};

interface PlacedCell { column: number; colspan: number; rect: { x: number; y: number; width: number; height: number } }

/**
 * Column borders and right edges of the body tables on `pageIndices`, from the
 * cell boxes the worker's frame geometry carries. Empty while that geometry
 * belongs to another frame or document version than the pages shown.
 */
export function tableResizeHandles(geometry: PeerlessFrameGeometry | null | undefined, pageIndices: ReadonlySet<number>): TableResizeHandle[] {
  const objects = presentedObjects(geometry);
  if (!objects) return [];
  const fragments = new Map<string, { table: string; pageIndex: number; place?: number; columns: number; cell: string; cellColumn: number; rightToLeft: boolean; growsLeft: boolean;
    cells: PlacedCell[];
    unfilled: { start: number; end: number }[] }>();
  // The cells of a row with skipped columns do not fill it, so its span keeps every border.
  const filled = new Map<string, number>();
  for (const { cell } of objects.objects) {
    if (!cell) continue;
    for (let row = cell.row; row < cell.row + cell.rowspan; row += 1) {
      filled.set(`${cell.table}:${row}`, (filled.get(`${cell.table}:${row}`) ?? 0) + cell.colspan);
    }
  }
  for (const object of objects.objects) {
    const placement = object.cell;
    if (object.kind !== 'cell' || !placement?.exact || !isBodyStory(object.story)) continue;
    const { column, columns } = inGrid(placement);
    for (const rect of object.rects as TableCellBox[]) {
      if (!pageIndices.has(rect.pageIndex) || !(rect.width > 0) || !(rect.height > 0)) continue;
      const key = `${placement.table}@${rect.pageIndex}:${rect.place ?? 0}`;
      let fragment = fragments.get(key);
      if (!fragment) {
        fragment = { table: placement.table, pageIndex: rect.pageIndex, place: rect.place, columns, cell: object.handle,
          cellColumn: column, ...direction(placement), cells: [], unfilled: [] };
        fragments.set(key, fragment);
      }
      fragment.cells.push({ column, colspan: placement.colspan, rect });
      if (filled.get(`${placement.table}:${placement.row}`)! < columns) {
        fragment.unfilled.push({ start: rect.y, end: rect.y + rect.height });
      }
    }
  }
  const handles: TableResizeHandle[] = [];
  for (const fragment of fragments.values()) {
    const { rightToLeft } = fragment;
    const edges = new Map<number, { x: number; start: number; end: number }[]>();
    for (const { column, colspan, rect } of fragment.cells) {
      const sides = [rect.x, rect.x + rect.width];
      if (rightToLeft) sides.reverse();
      for (const [index, edge] of [column, column + colspan].entries()) {
        const piece = { x: sides[index]!, start: rect.y, end: rect.y + rect.height };
        const seen = edges.get(edge);
        if (seen) seen.push(piece);
        else edges.set(edge, [piece]);
      }
    }
    const at = (edge: number) => {
      const seen = edges.get(edge);
      return seen ? seen.reduce((sum, { x }) => sum + x, 0) / seen.length : undefined;
    };
    const known = [...edges.keys()].sort((a, b) => a - b);
    for (let edge = 1; edge <= fragment.columns; edge += 1) {
      // The outer handle stands on the side that moves, which is the right one of most tables that run from right to left too.
      const fromLeft = rightToLeft && (edge < fragment.columns || fragment.growsLeft);
      const side = rightToLeft && !fromLeft ? 0 : edge;
      const x = at(side);
      const before = known.filter((candidate) => candidate < edge).pop();
      const after = edge < fragment.columns ? known.find((candidate) => candidate > edge) : undefined;
      if (x === undefined || at(edge) === undefined || before === undefined || (edge < fragment.columns && after === undefined)) continue;
      const shrinksBefore = Math.max(0, Math.abs(at(edge)! - at(before)!) - MIN_COLUMN_PX);
      const shrinksAfter = after === undefined ? Infinity : Math.max(0, Math.abs(at(after)! - x) - MIN_COLUMN_PX);
      const kind = edge === fragment.columns ? 'right' : 'col';
      const border = `${fragment.table}@${fragment.pageIndex}${fragment.place ? `.${fragment.place}` : ''}:${edge}`;
      visibleStretches([...edges.get(side)!, ...fragment.unfilled]).forEach(({ start: top, end: bottom }, index) => handles.push({
        id: `${border}:${index}`, border, kind, table: fragment.table, pageIndex: fragment.pageIndex,
        columnEdge: edge, x, top, bottom, cell: fragment.cell,
        cellColumn: fragment.cellColumn, columns: fragment.columns,
        minDelta: 0 - (fromLeft ? shrinksAfter : shrinksBefore), maxDelta: fromLeft ? shrinksBefore : shrinksAfter,
        mirrored: fromLeft,
      }));
    }
  }
  return handles;
}

/**
 * @internal Height in twips the selected row is shown at, over every page it is on. Missing when a page
 * that is not built may hold a part of the row, when only vertically merged cells reach it, and while
 * the geometry is not of the current document.
 */
export function paintedRowHeight(view: PeerlessViewSnapshot | null | undefined): number | undefined {
  const context = view?.editState?.tableContext;
  const objects = view && geometryMatchesDocument(view) && !view.geometry?.layoutProvisional ? presentedObjects(view.geometry) : null;
  if (!context || !objects) return undefined;
  let rowHeight = 0;
  const pages = new Map<number, { firstRow: number; lastRow: number }>();
  for (const { kind, cell, rects } of objects.objects) {
    if (kind !== 'cell' || cell?.table !== `${context.story}#${context.tableIndex}` || !cell.exact) continue;
    let height = 0;
    for (const rect of rects) {
      const page = pages.get(rect.pageIndex) ?? { firstRow: Infinity, lastRow: -1 };
      pages.set(rect.pageIndex, page);
      if (rect.repeatedHeader || cell.rowspan !== 1) continue;
      height += rect.height;
      page.firstRow = Math.min(page.firstRow, cell.row);
      page.lastRow = Math.max(page.lastRow, cell.row);
    }
    if (cell.row === context.rowIndex) rowHeight = Math.max(rowHeight, height);
  }
  // A row can only go on where no other row follows it on its last page, or precedes it on its first.
  const cut = objects.unbuiltPages.some((page) =>
    (pages.get(page - 1)?.lastRow ?? Infinity) <= context.rowIndex || (pages.get(page + 1)?.firstRow ?? -1) >= context.rowIndex);
  return rowHeight > 0 && !cut ? Math.round(rowHeight * TWIPS_PER_PX) : undefined;
}

/** @internal The handle whose border is nearest page-local `x`, `y` on `pageIndex`, within `tolerance` px. */
export function tableHandleAt(handles: readonly TableResizeHandle[], pageIndex: number, x: number, y: number, tolerance: number): TableResizeHandle | null {
  let nearest: TableResizeHandle | null = null;
  for (const handle of handles) {
    if (handle.pageIndex !== pageIndex || y < handle.top || y > handle.bottom) continue;
    const distance = Math.abs(x - handle.x);
    if (distance <= tolerance && (!nearest || distance < Math.abs(x - nearest.x))) nearest = handle;
  }
  return nearest;
}

/**
 * @internal The worker command for dragging `handle` by `deltaPx` layout px, or null for no change.
 * Null too once the table the drag began on is gone or its columns changed: a table's index is
 * not its identity, so another table moving into that index must not take the drag.
 */
export function tableResizeIntent(geometry: PeerlessFrameGeometry | null | undefined, handle: TableResizeHandle, deltaPx: number): PeerlessPropertyIntent | null {
  const objects = presentedObjects(geometry);
  const placement = objects?.objects.find((object) => object.handle === handle.cell)?.cell;
  const moved = Math.min(Math.max(deltaPx, handle.minDelta), handle.maxDelta);
  const deltaTwips = Math.round((handle.mirrored ? 0 - moved : moved) * TWIPS_PER_PX);
  if (!objects || !placement || inGrid(placement).column !== handle.cellColumn || inGrid(placement).columns !== handle.columns || deltaTwips === 0) return null;
  return { kind: 'resizeObject', payload: { handle: handle.cell, expectVersion: objects.version,
    columnEdge: handle.columnEdge, deltaTwips } };
}

/** @internal A draggable row bottom border of one table, in page-local layout px. */
export interface TableRowHandle extends TableRowEdge<string> {
  id: string;
  border: string;
  minDelta: number;
}

/** Row bottom borders of the body tables ending on `pageIndices`, bound to a cell of each row. */
export function tableRowResizeHandles(geometry: PeerlessFrameGeometry | null | undefined, pageIndices: ReadonlySet<number>): TableRowHandle[] {
  const objects = presentedObjects(geometry);
  if (!objects) return [];
  const tables = new Map<string, { row: number; rowspan: number; boxes: TableCellBox[]; cell: string }[]>();
  for (const object of objects.objects) {
    const placement = object.cell;
    if (object.kind !== 'cell' || !placement?.exact || !isBodyStory(object.story)) continue;
    const cells = tables.get(placement.table) ?? [];
    cells.push({ row: placement.row, rowspan: placement.rowspan, boxes: object.rects, cell: object.handle });
    tables.set(placement.table, cells);
  }
  return [...tables].flatMap(([table, cells]) => {
    const bottoms = new Map<number, TableCellBox[]>();
    for (const { row, rowspan, boxes } of cells) {
      const last = row + rowspan - 1;
      const list = bottoms.get(last);
      if (list) list.push(...boxes);
      else bottoms.set(last, [...boxes]);
    }
    return tableRowEdges(cells, pageIndices).flatMap((edge) => {
      const border = `${table}@${edge.pageIndex}:row${edge.row}`;
      const parts = (bottoms.get(edge.row) ?? [])
        .filter((box) => box.pageIndex === edge.pageIndex && box.place === edge.place && !box.repeatedHeader)
        .map((box) => ({ start: box.x, end: box.x + box.width }));
      return visibleStretches(parts).map(({ start: left, end: right }, index) => ({
        ...edge, left, right, id: `${border}:${index}`, border, minDelta: Math.min(0, MIN_ROW_PX - edge.paintedHeight),
      }));
    });
  });
}

/** @internal The row border nearest page-local `x`, `y` on `pageIndex`, within `tolerance` px. */
export function tableRowHandleAt(handles: readonly TableRowHandle[], pageIndex: number, x: number, y: number, tolerance: number): TableRowHandle | null {
  let nearest: TableRowHandle | null = null;
  for (const handle of handles) {
    if (handle.pageIndex !== pageIndex || x < handle.left || x > handle.right) continue;
    const distance = Math.abs(y - handle.y);
    if (distance <= tolerance && (!nearest || distance < Math.abs(y - nearest.y))) nearest = handle;
  }
  return nearest;
}

/** @internal The worker command for dragging `handle` by `deltaPx` layout px, or null once its cell is gone or merged. */
export function tableRowResizeIntent(geometry: PeerlessFrameGeometry | null | undefined, handle: TableRowHandle, deltaPx: number): PeerlessPropertyIntent | null {
  const objects = presentedObjects(geometry);
  const placement = objects?.objects.find((object) => object.handle === handle.cell)?.cell;
  const rowDeltaTwips = Math.round(Math.max(deltaPx, handle.minDelta) * TWIPS_PER_PX);
  if (!objects || placement?.rowspan !== 1 || rowDeltaTwips === 0) return null;
  return { kind: 'resizeObject', payload: { handle: handle.cell, expectVersion: objects.version,
    paintedRowTwips: Math.round(handle.paintedHeight * TWIPS_PER_PX), rowDeltaTwips } };
}
