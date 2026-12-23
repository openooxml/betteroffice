import type { Table, TableCell } from '../types/document';

/** @internal */
export type RowSpanInfo = { rowSpan: number; skip: boolean };

/** Whether a cell holds nothing but empty paragraphs, and no tracked change of its own. */
function isBlankCell(cell: TableCell): boolean {
  return !cell.structuralChange && !cell.propertyChanges?.length &&
    cell.content.every((block) => block.type === 'paragraph' && block.content.length === 0);
}

/** @internal Vertical-merge spans keyed by `row-column`; continuation cells under an open span are skipped when seeding. */
export function calculateRowSpans(table: Table): Map<string, RowSpanInfo> {
  const result = new Map<string, RowSpanInfo>();
  const active = new Map<number, { row: number; span: number }>();
  const columns = Math.max(table.columnWidths?.length ?? 0, ...table.rows.map(({ cells, formatting }) => cells.reduce(
    (sum, cell) => sum + (cell.formatting?.gridSpan ?? 1), (formatting?.gridBefore ?? 0) + (formatting?.gridAfter ?? 0))));
  table.rows.forEach((row, rowIndex) => {
    let column = row.formatting?.gridBefore ?? 0;
    const cells = row.cells.map((cell) => {
      const current = column;
      const span = cell.formatting?.gridSpan ?? 1;
      column += span;
      return { column: current, span, vMerge: cell.formatting?.vMerge, key: `${rowIndex}-${current}` };
    });
    const continues = cells.every((cell) => cell.vMerge === 'continue' && active.has(cell.column));
    // Joining leaves the row no cell, so the merges must fill it and hide nothing in it.
    const joins =
      !row.formatting?.gridBefore && column === columns &&
      cells.every((cell) => active.get(cell.column)?.span === cell.span) &&
      row.cells.every(isBlankCell);
    if (continues && !joins) {
      for (const cell of cells) {
        active.delete(cell.column);
        result.set(cell.key, { rowSpan: 1, skip: false });
      }
      return;
    }
    for (const cell of cells) {
      if (cell.vMerge === 'restart') {
        active.set(cell.column, { row: rowIndex, span: cell.span });
        result.set(cell.key, { rowSpan: 1, skip: false });
      } else if (cell.vMerge === 'continue') {
        const start = active.get(cell.column)?.row;
        if (start === undefined) result.set(cell.key, { rowSpan: 1, skip: false });
        else {
          const owner = result.get(`${start}-${cell.column}`);
          if (owner) owner.rowSpan += 1;
          result.set(cell.key, { rowSpan: 1, skip: true });
        }
      } else {
        active.delete(cell.column);
        result.set(cell.key, { rowSpan: 1, skip: false });
      }
    }
  });
  return result;
}

/** @internal For each row of `table`, the source index of every cell that seeding keeps as a cell story. */
export function seededCellIndices(table: Table): number[][] {
  const spans = calculateRowSpans(table);
  return table.rows.map((row, rowIndex) => {
    let column = row.formatting?.gridBefore ?? 0;
    const kept: number[] = [];
    row.cells.forEach((cell, index) => {
      const start = column;
      column += cell.formatting?.gridSpan ?? 1;
      if (!spans.get(`${rowIndex}-${start}`)?.skip) kept.push(index);
    });
    return kept;
  });
}
