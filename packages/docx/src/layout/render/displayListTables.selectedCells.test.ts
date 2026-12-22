import { expect, test } from 'bun:test';
import type { DisplayList, DisplayPrimitive } from './displayList';
import { deriveDisplayListSelectedCellRects } from './displayListTables';

const table = { tableId: 'A' };
const ref = (row: number, col: number) => ({ row, col, rowSpan: 1, colSpan: 1 });

function line(row: number, col: number, y: number, strokeWidth: number): DisplayPrimitive {
  return { kind: 'line', role: 'table-border', x1: 10 + col * 100, x2: 110 + col * 100, y1: y, y2: y, strokeWidth,
    color: '#000000', cell: ref(row, col), table } as DisplayPrimitive;
}

/** Two columns and three rows of 20px; the top border of a cell is painted inside it, as the engine does. */
function selectedRows(topWidths: [number, number]) {
  const primitives: DisplayPrimitive[] = [];
  for (let row = 0; row < 3; row += 1) {
    for (let col = 0; col < 2; col += 1) {
      primitives.push({ kind: 'rect', x: 15 + col * 100, y: 14 + row * 20, w: 30, h: 12, fill: '#ffffff', cell: ref(row, col),
        table, docStart: 5 + row * 4 + col * 2, docEnd: 6 + row * 4 + col * 2 } as DisplayPrimitive);
      if (row === 0) primitives.push(line(row, col, 10 + topWidths[col]! / 2, topWidths[col]!));
      primitives.push(line(row, col, 30 + row * 20, 1));
    }
  }
  const list: DisplayList = { pages: [{ pageIndex: 0, width: 600, height: 800, primitives }] };
  return deriveDisplayListSelectedCellRects(list, [0, 1, 2].map((row) => ({ tableKey: 'A', ...ref(row, 1) })), () => 'A')
    .map(({ y, h }) => [y, y + h]);
}

test('a cell with a thicker top border does not move the rows of its table', () => {
  expect(selectedRows([1, 1])).toEqual([[10.5, 30], [30, 50], [50, 70]]);
  expect(selectedRows([3, 1])).toEqual([[10.5, 30], [30, 50], [50, 70]]);
  expect(selectedRows([1, 8])).toEqual([[10.5, 30], [30, 50], [50, 70]]);
});
