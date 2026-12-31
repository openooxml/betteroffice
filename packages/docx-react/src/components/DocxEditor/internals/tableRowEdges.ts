/** A cell's box on one page, in page-local layout px. */
export interface TableCellBox {
  pageIndex: number;
  x: number;
  y: number;
  width: number;
  height: number;
  /** A header row's copy on a continuation page. */
  repeatedHeader?: boolean;
  /** The text column of the page it stands in, counted from 0, of a table that goes on in the next one there. */
  place?: number;
}

/** The bottom border of one table row, in page-local layout px. */
export interface TableRowEdge<Cell> {
  row: number;
  pageIndex: number;
  place?: number;
  left: number;
  right: number;
  y: number;
  /** Height of the row across every page it covers. */
  paintedHeight: number;
  /** A cell that sits in this row alone. */
  cell: Cell;
}

/**
 * Bottom borders of one table's rows that end on `pageIndices`. A row split
 * across pages or text columns ends on its last box, a repeated header row counts only where
 * it really sits, and a row only vertically merged cells reach has no cell of
 * its own to resize by, so it has no edge.
 */
export function tableRowEdges<Cell>(
  cells: ReadonlyArray<{ row: number; rowspan: number; boxes: readonly TableCellBox[]; cell: Cell }>,
  pageIndices: ReadonlySet<number>
): TableRowEdge<Cell>[] {
  const extents = new Map<string, { left: number; right: number }>();
  const placeKey = ({ pageIndex, place = 0 }: { pageIndex: number; place?: number }) => `${pageIndex}:${place}`;
  const after = (a: TableCellBox, b: { pageIndex: number; place?: number }) => a.pageIndex - b.pageIndex || (a.place ?? 0) - (b.place ?? 0);
  const rows = new Map<number, { pageIndex: number; place?: number; y: number; paintedHeight: number; cell: Cell }>();
  const repeated = new Set(cells.flatMap(({ row, boxes }) =>
    boxes.filter((box) => box.repeatedHeader).map((box) => `${row}:${placeKey(box)}`)));
  for (const { row, rowspan, boxes, cell } of cells) {
    for (const box of boxes) {
      const extent = extents.get(placeKey(box));
      extents.set(placeKey(box), {
        left: Math.min(extent?.left ?? box.x, box.x),
        right: Math.max(extent?.right ?? box.x + box.width, box.x + box.width),
      });
    }
    const own = boxes.filter((box) => !repeated.has(`${row}:${placeKey(box)}`));
    if (rowspan !== 1 || own.length === 0) continue;
    const last = own.reduce((latest, box) =>
      after(box, latest) > 0 || (after(box, latest) === 0 && box.y > latest.y) ? box : latest);
    const paintedHeight = own.reduce((sum, box) => sum + box.height, 0);
    const y = last.y + last.height;
    const seen = rows.get(row);
    if (!seen || after(last, seen) > 0 || (after(last, seen) === 0 && y > seen.y)) {
      rows.set(row, { pageIndex: last.pageIndex, place: last.place, y, paintedHeight: Math.max(paintedHeight, seen?.paintedHeight ?? 0), cell });
    } else seen.paintedHeight = Math.max(seen.paintedHeight, paintedHeight);
  }
  const edges: TableRowEdge<Cell>[] = [];
  for (const [row, edge] of rows) {
    const extent = extents.get(placeKey(edge));
    if (extent && pageIndices.has(edge.pageIndex)) edges.push({ row, ...edge, ...extent });
  }
  return edges.sort((a, b) => a.row - b.row);
}
