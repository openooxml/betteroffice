import { expect, test } from 'bun:test';
import type { DisplayList, DisplayPrimitive } from './displayList';
import { deriveDisplayListSelectedCellRects } from './displayListTables';

const table = { tableId: 'A' };
const ref = (row: number, col: number) => ({ row, col, rowSpan: 1, colSpan: 1 });

function line(row: number, col: number, y: number, strokeWidth: number): DisplayPrimitive {
  return { kind: 'line', role: 'table-border', x1: 10 + col * 100, x2: 110 + col * 100, y1: y, y2: y, strokeWidth,
    color: '#000000', cell: ref(row, col), table } as DisplayPrimitive;
}

/**
 * Two columns and three rows; the borders around the table are painted inside it, as the engine does.
 * `first` is the height of the first row and `inner` the width of the border below it, the other rows are 20px.
 */
function selectedRows(topWidths: [number, number], { first = 20, inner = 1, bottomWidths = [1, 1] } = {}) {
  const primitives: DisplayPrimitive[] = [];
  const bottoms = [10 + first, 30 + first, 50 + first];
  for (let row = 0; row < 3; row += 1) {
    for (let col = 0; col < 2; col += 1) {
      primitives.push({ kind: 'rect', x: 15 + col * 100, y: bottoms[row]! - 2, w: 30, h: 1, fill: '#ffffff', cell: ref(row, col),
        table, docStart: 5 + row * 4 + col * 2, docEnd: 6 + row * 4 + col * 2 } as DisplayPrimitive);
      if (row === 0) primitives.push(line(row, col, 10 + topWidths[col]! / 2, topWidths[col]!));
      primitives.push(row === 2 ? line(row, col, bottoms[row]! - bottomWidths[col]! / 2, bottomWidths[col]!)
        : line(row, col, bottoms[row]!, row === 0 ? inner : 1));
    }
  }
  const list: DisplayList = { pages: [{ pageIndex: 0, width: 600, height: 800, primitives }] };
  return deriveDisplayListSelectedCellRects(list, [0, 1, 2].map((row) => ({ tableKey: 'A', ...ref(row, 1) })), () => 'A')
    .map(({ y, h }) => [y, y + h]);
}

test('a cell with a thicker top border does not move the rows of its table', () => {
  expect(selectedRows([1, 1])).toEqual([[10.5, 30], [30, 50], [50, 69.5]]);
  expect(selectedRows([3, 1])).toEqual([[10.5, 30], [30, 50], [50, 69.5]]);
  expect(selectedRows([1, 8])).toEqual([[10.5, 30], [30, 50], [50, 69.5]]);
});

test('a thick border below a short first row still separates it from the next', () => {
  // The 8px border around y 14 starts at y 10, as the top border does.
  expect(selectedRows([1, 1], { first: 4, inner: 8 })).toEqual([[10.5, 14], [14, 34], [34, 53.5]]);
  expect(selectedRows([1, 1], { first: 4, inner: 8, bottomWidths: [1, 8] })).toEqual([[10.5, 14], [14, 34], [34, 50]]);
  expect(selectedRows([3, 1], { first: 4, inner: 8 })).toEqual([[10.5, 14], [14, 34], [34, 53.5]]);
});
