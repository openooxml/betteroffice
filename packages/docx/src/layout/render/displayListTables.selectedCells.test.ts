import { expect, test } from 'bun:test';
import type { DisplayList, DisplayPrimitive } from './displayList';
import { deriveDisplayListSelectedCellRects, detectDisplayListTableInsertHover } from './displayListTables';

const table = { tableId: 'A', rowStart: 0, rowEnd: 3 };
const ref = (row: number, col: number) => ({ row, col, rowSpan: 1, colSpan: 1 });

function line(row: number, col: number, y: number, strokeWidth: number): DisplayPrimitive {
  return { kind: 'line', role: 'table-border', x1: 10 + col * 100, x2: 110 + col * 100, y1: y, y2: y, strokeWidth,
    color: '#000000', cell: ref(row, col), table } as DisplayPrimitive;
}

/** The text of a cell, cut off at the box of the cell. */
function content(row: number, col: number, top: number, bottom: number, rowSpan = 1): DisplayPrimitive {
  return { kind: 'rect', x: 15 + col * 100, y: top + 1, w: 30, h: bottom - top - 2, fill: '#ffffff', cell: { ...ref(row, col), rowSpan },
    clipGroup: { id: `${row}:${col}`, clip: { x: 10 + col * 100, y: top, w: 100, h: bottom - top } },
    table, docStart: 5 + row * 4 + col * 2, docEnd: 6 + row * 4 + col * 2 } as DisplayPrimitive;
}

/** The same `by` px to the right. */
function beside(primitive: DisplayPrimitive, by = 300): DisplayPrimitive {
  const moved = structuredClone(primitive) as unknown as Record<string, number> & { clipGroup?: { clip: { x: number } } };
  for (const key of ['x', 'x1', 'x2']) if (key in moved) moved[key]! += by;
  if (moved.clipGroup) moved.clipGroup.clip.x += by;
  return moved as unknown as DisplayPrimitive;
}

function rowsOf(primitives: DisplayPrimitive[], col = 1) {
  const list: DisplayList = { pages: [{ pageIndex: 0, width: 600, height: 800, primitives }] };
  return deriveDisplayListSelectedCellRects(list, [0, 1, 2].map((row) => ({ tableKey: 'A', ...ref(row, col) })), () => 'A')
    .map(({ y, h }) => [y, y + h]);
}

/** Two columns and three rows of 20px; the top border of a cell is painted inside it, as the engine does. */
function selectedRows(topWidths: [number, number]) {
  const primitives: DisplayPrimitive[] = [];
  for (let row = 0; row < 3; row += 1) {
    for (let col = 0; col < 2; col += 1) {
      primitives.push(content(row, col, 10 + row * 20, 30 + row * 20));
      if (row === 0) primitives.push(line(row, col, 10 + topWidths[col]! / 2, topWidths[col]!));
      primitives.push(line(row, col, 30 + row * 20, 1));
    }
  }
  return rowsOf(primitives);
}

test('a cell with a thicker top border does not move the rows of its table', () => {
  expect(selectedRows([1, 1])).toEqual([[10.5, 30], [30, 50], [50, 70]]);
  expect(selectedRows([3, 1])).toEqual([[10.5, 30], [30, 50], [50, 70]]);
  expect(selectedRows([1, 8])).toEqual([[10.5, 30], [30, 50], [50, 70]]);
});

test('a thick border below a low first row is not a top border', () => {
  const rows = (topWidths: [number, number]) =>
    rowsOf([0, 1].flatMap((col) => [
      content(0, col, 10, 14),
      line(0, col, 10 + topWidths[col]! / 2, topWidths[col]!),
      line(0, col, 14, 8),
      content(1, col, 14, 34),
      line(1, col, 34, 1),
      content(2, col, 34, 54),
      line(2, col, col === 0 ? 50 : 53.5, col === 0 ? 8 : 1),
    ]));
  expect(rows([1, 1])).toEqual([[10.5, 14], [14, 34], [34, 50]]);
  expect(rows([1, 8])).toEqual([[10.5, 14], [14, 34], [34, 50]]);
});

test('beside a merged cell, a thick border below a cell without a top border ends the first row', () => {
  expect(rowsOf([
    content(0, 0, 10, 34, 2),
    line(0, 0, 10.5, 1),
    line(0, 0, 34, 1),
    content(0, 1, 10, 14),
    line(0, 1, 14, 8),
    content(1, 1, 14, 34),
    line(1, 1, 34, 1),
    content(2, 0, 34, 54),
    line(2, 0, 53.5, 1),
    content(2, 1, 34, 54),
    line(2, 1, 53.5, 1),
  ])).toEqual([[10.5, 14], [14, 34], [34, 53.5]]);
});

test('the cut above the rest of a split row ends the low header row above it', () => {
  expect(rowsOf([0, 1].flatMap((col) => [
    content(0, col, 10, 14),
    line(0, col, 10.5, 1),
    { ...line(1, col, 14, 8), role: 'table-cut' } as DisplayPrimitive,
    content(1, col, 14, 42),
    line(1, col, 42, 1),
    content(2, col, 42, 62),
    line(2, col, 61.5, 1),
  ]))).toEqual([[10.5, 14], [14, 42], [42, 61.5]]);
});

test('a low first row beside a cell without a box ends at its own edge', () => {
  expect(rowsOf([
    { ...content(0, 0, 10, 14), clipGroup: undefined } as DisplayPrimitive,
    line(0, 0, 10.5, 1),
    line(0, 0, 14, 7),
    content(0, 1, 10, 14),
    line(0, 1, 11.5, 3),
    ...[0, 1].flatMap((col) => [
      content(1, col, 14, 34),
      line(1, col, 34, 1),
      content(2, col, 34, 54),
      line(2, col, 53.5, 1),
    ]),
  ])).toEqual([[10.5, 14], [14, 34], [34, 54]]);
});

test('uneven top borders are told apart where the end of a row is not exactly the start of the next', () => {
  // 50.067 + 20 is a little more than 70.067.
  const box = (row: number, col: number, y: number) => {
    const cell = content(row, col, y, y + 20);
    cell.clipGroup!.clip!.h = 20;
    return cell;
  };
  const rows = rowsOf([0, 1].flatMap((col) => [
    line(0, col, 50.067 + (col === 0 ? 1.5 : 0.5), col === 0 ? 3 : 1),
    ...[50.067, 70.067, 90.067].flatMap((y, row) => [box(row, col, y), line(row, col, row === 2 ? 109.567 : y + 20, 1)]),
  ]));
  expect(rows.map((row) => row.map((y) => Math.round(y * 1000) / 1000))).toEqual([[50.567, 70.067], [70.067, 90.067], [90.067, 110.067]]);
});

test('a repeated header merged into a row of an earlier page ends at its own line', () => {
  const header = (primitive: DisplayPrimitive) =>
    ({ ...primitive, cell: { ...primitive.cell!, repeatedHeader: true } }) as DisplayPrimitive;
  expect(rowsOf([
    header(content(0, 0, 10, 50, 2)),
    header(content(0, 1, 10, 30)),
    ...[0, 1].flatMap((col) => [
      line(0, col, 10.5, 1),
      line(0, col, 30, 1),
      content(2, col, 30, 90),
      line(2, col, 89.5, 1),
    ]),
  ])).toEqual([[10.5, 30], [30, 89.5]]);
});

test('one row split over two text columns keeps the edge of its lower border', () => {
  expect(rowsOf([0, 1].flatMap((col) => [
    content(0, col, 10, 150),
    line(0, col, 10.5, 1),
    line(0, col, 150, 1),
    beside(content(0, col, 10, 90)),
    beside(line(0, col, 10.5, 1)),
    beside(line(0, col, 89.5, 1)),
  ]))).toEqual([[10.5, 89.5]]);
});

test('a thick border at the end of a page stays the edge of the last row', () => {
  expect(rowsOf([0, 1].flatMap((col) => [
    line(0, col, 10.5, 1),
    ...[0, 1, 2].flatMap((row) => [
      content(row, col, 10 + row * 20, 30 + row * 20),
      row < 2 ? line(row, col, 30 + row * 20, 1) : line(row, col, 62, 8),
    ]),
  ]))).toEqual([[10.5, 30], [30, 50], [50, 62]]);
});

test('a merged cell does not move the first row over a last row that shows nothing', () => {
  expect(rowsOf([
    content(0, 0, 10, 30),
    content(0, 1, 10, 50, 2),
    ...[0, 1].map((col) => line(0, col, 10.5, 1)),
    line(0, 0, 30, 1),
    line(1, 0, 49.5, 1),
    line(0, 1, 49.5, 1),
  ], 0)).toEqual([[10.5, 30]]);
});

test('repeated headers of broken heights keep the line between them and the rows', () => {
  expect(rowsOf([0, 1].flatMap((col) => [
    line(0, col, 10.5, 1),
    ...([[0, 10, 30.4], [1, 30.4, 51.4], [2, 50.6, 90]] as const).flatMap(([row, top, bottom]) => {
      const cell = content(row, col, top, bottom);
      return [
        { ...cell, cell: { ...cell.cell!, repeatedHeader: row < 2 } } as DisplayPrimitive,
        line(row, col, row === 2 ? 89.5 : bottom, 1),
      ];
    }),
  ]))).toEqual([[10.5, 30.4], [30.4, 51.4], [51.4, 89.5]]);
});

/** The rows the insert row button offers at `ys`, beside the left edge of the table; 'column' for the other button. */
function buttonRows(primitives: DisplayPrimitive[], ys: number[]) {
  const size = { width: 600, height: 800 };
  return ys.map((y) => {
    let found = -1;
    const hit = detectDisplayListTableInsertHover({
      list: { pages: [{ pageIndex: 0, ...size, primitives }] }, pageIndex: 0, x: 10, y,
      canvasRect: { left: 0, top: 0, ...size }, pageSize: size, tableKeyOf: () => 'A',
      cellPmPosOf: (_, row) => { found = row; return 1; },
    });
    return hit?.type === 'row' ? found : hit?.type ?? null;
  });
}

test('the insert row button beside a merged cell finds the row when no line parts the rows next to it', () => {
  expect(buttonRows([
    content(0, 0, 10, 70, 2),
    line(0, 0, 14, 8),
    line(0, 0, 70, 1),
    content(0, 1, 10, 30),
    line(0, 1, 10.5, 1),
    content(1, 1, 30, 70),
    line(1, 1, 70, 1),
    content(2, 0, 70, 90),
    line(2, 0, 89.5, 1),
    content(2, 1, 70, 90),
    line(2, 1, 89.5, 1),
  ], [28, 50, 80])).toEqual([0, 1, 2]);
});

test('the insert row button finds the rows between uneven borders without a line between the first two', () => {
  const rows = (bottoms: [number, number], text = 28) =>
    [0, 1].flatMap((col) => [
      content(0, col, 10, 40),
      line(0, col, col === 0 ? 10.5 : 14, col === 0 ? 1 : 8),
      content(1, col, 40, 70),
      line(1, col, 70, 1),
      { ...content(2, col, 70, 200), h: text } as DisplayPrimitive,
      line(2, col, 200 - bottoms[col]! / 2, bottoms[col]!),
    ]);
  expect(buttonRows(rows([1, 8]), [25, 55, 80, 190])).toEqual([0, 1, 2, 2]);
  expect(buttonRows(rows([1, 1]), [25, 55, 80, 190])).toEqual([0, 1, 2, 2]);
});

test('without lines, a row whose cells are all merged ends with the shortest', () => {
  expect(buttonRows([content(0, 0, 10, 90, 3), content(0, 1, 10, 50, 2), content(2, 1, 50, 90)], [40, 70])).toEqual([0, 2]);
});

test('without lines, a row beside another one in a turned cell keeps its height', () => {
  expect(buttonRows([content(0, 0, 10, 50), beside(content(1, 0, 10, 50))], [30])).toEqual([0]);
});

test('without lines, a cell without a box does not end the row of a merged cell', () => {
  const bar = { ...content(0, 1, 10, 14), clipGroup: undefined } as DisplayPrimitive;
  expect(buttonRows([content(0, 0, 10, 110, 2), bar, content(1, 1, 60, 110)], [45])).toEqual([0]);
});

test('each part of a table on a page has the borders the engine drew for it', () => {
  const upright = (row: number, col: number, x: number, top: number, bottom: number) =>
    ({ ...line(row, col, top, 1), x1: x, x2: x, y1: top, y2: bottom }) as DisplayPrimitive;
  const box = (row: number, col: number, top: number, bottom: number) => [line(row, col, top + 0.5, 1),
    upright(row, col, 110 + col * 100, top, bottom), line(row, col, bottom, 1), ...(col === 0 ? [upright(row, col, 10, top, bottom)] : [])];
  const later = (primitives: DisplayPrimitive[], by: number) => primitives.map((primitive) => ({ ...beside(primitive, by), table: { ...table, place: 1 } }) as unknown as DisplayPrimitive);
  // The short cell ended in the first text column: in the next one only its borders are drawn, before any text.
  const short = [...box(0, 0, 700, 790), content(0, 0, 700, 790), ...box(0, 1, 700, 790), content(0, 1, 700, 790),
    ...later([...box(0, 0, 10, 200), ...box(0, 1, 10, 200), content(0, 1, 10, 200)], 212)];
  for (const col of [0, 1]) expect(rowsOf(short, col)).toEqual([[700.5, 790], [10.5, 200]]);
  // Its long neighbour shows nothing in the first one.
  const low = [...box(0, 0, 700, 790), content(0, 0, 700, 790), ...box(0, 1, 700, 790),
    ...later([...box(0, 0, 10, 200), ...box(0, 1, 10, 200), content(0, 1, 10, 200)], 212)];
  for (const col of [0, 1]) expect(rowsOf(low, col)).toEqual([[700.5, 790], [10.5, 200]]);
  // One cell, no upright borders, the text columns 12px apart.
  const lines = (top: number, bottom: number) => [line(0, 0, top + 0.5, 1), line(0, 0, bottom, 1)];
  expect(rowsOf([...lines(700, 790), content(0, 0, 700, 790), ...later([...lines(10, 200), content(0, 0, 10, 200)], 112)], 0)).toEqual([[700.5, 790], [10.5, 200]]);
  // A part that shows only borders leaves the other one as it is.
  expect(rowsOf([...lines(700, 790), ...later([...lines(10, 200), content(0, 0, 10, 200)], 112)], 0)).toEqual([[10.5, 200]]);
});

test('a table split over two text columns keeps the rows of its left part', () => {
  const part = (rowEnd: number, x: number, primitive: DisplayPrimitive) => {
    const { id, clip } = primitive.clipGroup!;
    return { ...primitive, x: (primitive as { x: number }).x + x, table: { ...table, rowEnd },
      clipGroup: { id, clip: { ...clip, x: clip!.x! + x } } } as DisplayPrimitive;
  };
  expect(buttonRows([
    part(1, 0, content(0, 0, 10, 150, 2)),
    part(2, 300, content(0, 0, 10, 90, 2)),
    part(2, 300, content(0, 1, 10, 50)),
    part(2, 300, content(1, 1, 50, 90)),
  ], [30, 70])).toEqual([0, 0]);
});
