import { expect, test } from 'bun:test';
import { paintedRowHeight, tableHandleAt, tableResizeHandles, tableResizeIntent, tableRowHandleAt, tableRowResizeHandles, tableRowResizeIntent } from './tableResize';
import type { PeerlessFrameGeometry } from './viewStore';

type Cell = { story: string; row: number; column: number; colspan?: number; rowspan?: number; rects: { pageIndex: number; x: number; y: number; width: number; height: number }[] };

function geometry(cells: Cell[], overrides: { version?: string; columns?: number; table?: string; handles?: string; exact?: boolean } = {}): PeerlessFrameGeometry {
  return {
    documentVersion: 'v1', frameEpoch: 3, layoutRevision: 7,
    objects: {
      version: overrides.version ?? 'v1', frameEpoch: 3, layoutRevision: 7, selection: [], unbuiltPages: [],
      objects: cells.map((cell, index) => ({
        kind: 'cell' as const, handle: `${overrides.handles ?? 'cell'}-${index}`, story: cell.story,
        rects: cell.rects.map((rect) => ({ pageId: `p${rect.pageIndex}`, ...rect })),
        cell: { table: overrides.table ?? 'body#0', row: cell.row, column: cell.column, rowspan: cell.rowspan ?? 1, colspan: cell.colspan ?? 1, columns: overrides.columns ?? 3,
          exact: overrides.exact ?? true },
      })),
    },
  } as unknown as PeerlessFrameGeometry;
}

const grid = (row: number, y: number, pageIndex = 0): Cell[] => [0, 1, 2].map((column) => ({
  story: `body:t0:r${row}c${column}`, row, column, rects: [{ pageIndex, x: 96 + column * 208, y, width: 208, height: 20 }],
}));

test('column borders and the right edge sit on the cell edges and span the fragment', () => {
  const handles = tableResizeHandles(geometry([...grid(0, 100), ...grid(1, 120)]), new Set([0]));
  expect(handles.map(({ kind, columnEdge, x, top, bottom }) => ({ kind, columnEdge, x, top, bottom }))).toEqual([
    { kind: 'col', columnEdge: 1, x: 304, top: 100, bottom: 140 },
    { kind: 'col', columnEdge: 2, x: 512, top: 100, bottom: 140 },
    { kind: 'right', columnEdge: 3, x: 720, top: 100, bottom: 140 },
  ]);
  expect(handles[0]).toMatchObject({ minDelta: -188, maxDelta: 188 });
  expect(handles[2]).toMatchObject({ minDelta: -188, maxDelta: Infinity });
});

test('the height a row is shown at comes from the current document and built pages', () => {
  const split = grid(1, 900).map((cell) => ({ ...cell, rects: [...cell.rects, { ...cell.rects[0]!, pageIndex: 1, y: 96, height: 30 }] }));
  const height = (cells: Cell[], rowIndex: number, unbuiltPages: number[] = [], view: Record<string, unknown> = {}, provisional = false) => {
    const shown = geometry(cells);
    return paintedRowHeight({ throughSeq: 4, presentedThroughSeq: 4, editState: { tableContext: { story: 'body', tableIndex: 0, rowIndex,
      columnIndex: 0, rowCount: 2, columnCount: 3 } }, geometry: { ...shown, coversThroughSeq: 4, layoutProvisional: provisional,
      objects: { ...shown.objects, unbuiltPages } }, ...view } as never);
  };
  const whole = [...grid(0, 880), ...split];
  expect(height(whole, 0)).toBe(300);
  expect(height(whole, 1)).toBe(750);
  expect(height([...grid(0, 880), ...grid(1, 900)], 1, [1])).toBeUndefined();
  expect(height([...grid(0, 880), ...grid(1, 900)], 0, [1])).toBe(300);
  expect(height(grid(1, 96, 1), 1, [0])).toBeUndefined();
  expect(height(whole, 1, [3])).toBe(750);
  expect(height(whole, 1, [], {}, true)).toBeUndefined();
  expect(height(whole, 1, [], { throughSeq: 5 })).toBeUndefined();
  expect(height(whole, 1, [], { throughSeq: 5, versionSinceSeq: 3 })).toBe(750);
  expect(height(grid(0, 880).slice(1), 0)).toBe(300);
  expect(paintedRowHeight(null)).toBeUndefined();
});

test('in a table that runs from right to left the borders follow the pointer and the outer handle stands on the side that moves', () => {
  const mirrored = [0, 1].flatMap((row) => grid(row, 100 + row * 20).map((cell) => ({ ...cell, rects: cell.rects.map((rect) => ({ ...rect, x: 96 + (2 - cell.column) * 208 })) })));
  const table = geometry(mirrored);
  for (const { cell } of table.objects!.objects) Object.assign(cell!, { rightToLeft: true });
  const handles = tableResizeHandles(table, new Set([0]));
  expect(handles.map(({ kind, columnEdge, x, minDelta, maxDelta }) => [kind, columnEdge, x, minDelta, maxDelta])).toEqual([
    ['col', 1, 512, -188, 188], ['col', 2, 304, -188, 188], ['right', 3, 720, -188, Infinity],
  ]);
  expect(tableResizeIntent(table, handles[0]!, -10)?.payload).toMatchObject({ columnEdge: 1, deltaTwips: 150 });
  expect(tableResizeIntent(table, handles[2]!, 400)?.payload).toMatchObject({ columnEdge: 3, deltaTwips: 6000 });
  expect(tableResizeIntent(table, handles[2]!, -400)?.payload).toMatchObject({ columnEdge: 3, deltaTwips: -2820 });
  // At the right side of the text the left side of the table moves.
  for (const { cell } of table.objects!.objects) Object.assign(cell!, { growsLeft: true });
  const left = tableResizeHandles(table, new Set([0]));
  expect(left.map(({ kind, x, minDelta, maxDelta }) => [kind, x, minDelta, maxDelta])).toEqual([['col', 512, -188, 188], ['col', 304, -188, 188], ['right', 96, -Infinity, 188]]);
  expect(tableResizeIntent(table, left[2]!, -400)?.payload).toMatchObject({ columnEdge: 3, deltaTwips: 6000 });
  // On a later page the rest of a merged column stands beside one cell of another row.
  const beside = geometry([{ story: 'body:t0:r0c1', row: 0, column: 1, rowspan: 4, rects: [{ pageIndex: 1, x: 304, y: 96, width: 208, height: 40 }] },
    { story: 'body:t0:r3c2', row: 3, column: 2, rects: [{ pageIndex: 1, x: 96, y: 96, width: 208, height: 40 }] }]);
  for (const { cell } of beside.objects!.objects) Object.assign(cell!, { rightToLeft: true });
  expect(tableResizeHandles(beside, new Set([1])).map(({ columnEdge, x, mirrored: turned }) => [columnEdge, x, turned])).toEqual([[2, 304, true]]);
});

test('a table in two text columns of a page has the handles of each part, and a split row those of its end', () => {
  const at = (place: number, y: number, height: number) => (cell: Cell) => ({ pageIndex: 0, x: (place ? 460 : 96) + cell.column * 100, y, width: 100, height, place });
  const cells = [...grid(0, 0).map((cell) => ({ ...cell, rects: [at(0, 900, 30)(cell)] })), ...grid(1, 0).map((cell) => ({ ...cell, rects: [at(0, 930, 70)(cell), at(1, 96, 50)(cell)] })),
    ...grid(2, 0).map((cell) => ({ ...cell, rects: [at(1, 146, 30)(cell)] }))];
  const handles = tableResizeHandles(geometry(cells), new Set([0]));
  expect(handles.map(({ x, top, bottom }) => [x, top, bottom])).toEqual([[196, 900, 1000], [296, 900, 1000], [396, 900, 1000], [560, 96, 176], [660, 96, 176], [760, 96, 176]]);
  expect(new Set(handles.map(({ id }) => id)).size).toBe(6);
  expect(tableRowResizeHandles(geometry(cells), new Set([0])).map(({ row, left, right, y, minDelta }) => [row, left, right, y, minDelta]))
    .toEqual([[0, 96, 396, 930, -29], [1, 460, 760, 146, -119], [2, 460, 760, 176, -29]]);
});

test('a table split across pages gets handles per page fragment and only on the pages asked for', () => {
  const cells = [...grid(0, 900, 0), ...grid(1, 96, 1)];
  expect(tableResizeHandles(geometry(cells), new Set([0, 1])).map(({ pageIndex, top, bottom }) => [pageIndex, top, bottom]))
    .toEqual([[0, 900, 920], [0, 900, 920], [0, 900, 920], [1, 96, 116], [1, 96, 116], [1, 96, 116]]);
  expect(tableResizeHandles(geometry(cells), new Set([1])).every(({ pageIndex }) => pageIndex === 1)).toBe(true);
});

test('a border every row spans has no handle, its neighbours clamp from the nearest borders, and header, footer and note tables get none', () => {
  const merged: Cell[] = [
    { story: 'body:t0:r0c0', row: 0, column: 0, colspan: 2, rects: [{ pageIndex: 0, x: 96, y: 100, width: 416, height: 20 }] },
    { story: 'body:t0:r0c2', row: 0, column: 2, rects: [{ pageIndex: 0, x: 512, y: 100, width: 208, height: 20 }] },
  ];
  expect(tableResizeHandles(geometry(merged), new Set([0])).map(({ columnEdge, minDelta }) => [columnEdge, minDelta])).toEqual([[2, -396], [3, -188]]);
  const header = grid(0, 20).map((cell) => ({ ...cell, story: cell.story.replace('body', 'hf:rId1') }));
  expect(tableResizeHandles(geometry(header), new Set([0]))).toEqual([]);
});

test('a border is dragged by its place in the grid when every row skips the first column', () => {
  const late = geometry([0, 1].flatMap((row) => grid(row, 100 + row * 20).slice(1).map((cell) => ({ ...cell, column: cell.column - 1 }))), { columns: 2 });
  for (const { cell } of late.objects!.objects) Object.assign(cell!, { grid: { column: cell!.column + 1, columns: 3 } });
  const handles = tableResizeHandles(late, new Set([0]));
  expect(handles.map(({ kind, columnEdge, x }) => ({ kind, columnEdge, x }))).toEqual([
    { kind: 'col', columnEdge: 2, x: 512 }, { kind: 'right', columnEdge: 3, x: 720 },
  ]);
  expect(tableResizeIntent(late, handles[0]!, 10)?.payload).toMatchObject({ columnEdge: 2, deltaTwips: 150 });
});

test('geometry of another document version or frame gives no handles', () => {
  expect(tableResizeHandles(geometry(grid(0, 100), { version: 'v0' }), new Set([0]))).toEqual([]);
  expect(tableResizeHandles({ ...geometry(grid(0, 100)), frameEpoch: 4 }, new Set([0]))).toEqual([]);
  expect(tableResizeHandles(undefined, new Set([0]))).toEqual([]);
});

test('a drag becomes one clamped twips delta against the latest geometry', () => {
  const before = geometry(grid(0, 100));
  const [first, , right] = tableResizeHandles(before, new Set([0]));
  expect(tableResizeIntent(before, first!, 60)).toEqual({ kind: 'resizeObject',
    payload: { handle: 'cell-0', expectVersion: 'v1', columnEdge: 1, deltaTwips: 900 } });
  expect(tableResizeIntent(before, first!, 1000)?.payload).toMatchObject({ deltaTwips: 188 * 15 });
  expect(tableResizeIntent(before, right!, -1000)?.payload).toMatchObject({ columnEdge: 3, deltaTwips: -188 * 15 });
  expect(tableResizeIntent(before, first!, 0.01)).toBeNull();
  const later = { ...geometry(grid(0, 140), { version: 'v2' }), documentVersion: 'v2' };
  expect(tableResizeIntent(later, first!, 60)?.payload).toMatchObject({ expectVersion: 'v2', handle: 'cell-0' });
});

test('a drag follows its own table and never one that took its index', () => {
  const before = geometry(grid(0, 100), { table: 'body#1' });
  const [first] = tableResizeHandles(before, new Set([0]));
  expect(tableResizeIntent(geometry(grid(0, 100), { table: 'body#0' }), first!, 60)?.payload).toMatchObject({ handle: 'cell-0', columnEdge: 1 });
  expect(tableResizeIntent(geometry(grid(0, 100), { table: 'body#1', handles: 'other' }), first!, 60)).toBeNull();
  expect(tableResizeIntent(geometry(grid(0, 100), { table: 'body#1', columns: 4 }), first!, 60)).toBeNull();
  expect(tableResizeIntent(geometry(grid(0, 100).map((cell) => ({ ...cell, column: cell.column + 1 })), { table: 'body#1' }), first!, 60)).toBeNull();
  expect(tableResizeIntent(null, first!, 60)).toBeNull();
});

test('estimated cell boxes get no handles, since their edges are not the real ones', () => {
  expect(tableResizeHandles(geometry(grid(0, 100), { exact: false }), new Set([0]))).toEqual([]);
  expect(tableRowResizeHandles(geometry(grid(0, 100), { exact: false }), new Set([0]))).toEqual([]);
});

test('a point finds the nearest border within the tolerance, on its own page and span', () => {
  const handles = tableResizeHandles(geometry([...grid(0, 100), ...grid(1, 120)]), new Set([0]));
  expect(tableHandleAt(handles, 0, 306, 110, 3)?.columnEdge).toBe(1);
  expect(tableHandleAt(handles, 0, 510, 139, 3)?.columnEdge).toBe(2);
  expect(tableHandleAt(handles, 0, 310, 110, 3)).toBeNull();
  expect(tableHandleAt(handles, 0, 304, 99, 3)).toBeNull();
  expect(tableHandleAt(handles, 0, 304, 141, 3)).toBeNull();
  expect(tableHandleAt(handles, 1, 304, 110, 3)).toBeNull();
});

test('row borders sit under each row, bound to a cell of that row, on body tables only', () => {
  const handles = tableRowResizeHandles(geometry([...grid(0, 100), ...grid(1, 120)]), new Set([0]));
  expect(handles.map(({ row, y, left, right, paintedHeight, cell }) => ({ row, y, left, right, paintedHeight, cell }))).toEqual([
    { row: 0, y: 120, left: 96, right: 720, paintedHeight: 20, cell: 'cell-0' },
    { row: 1, y: 140, left: 96, right: 720, paintedHeight: 20, cell: 'cell-3' },
  ]);
  const header = grid(0, 20).map((cell) => ({ ...cell, story: cell.story.replace('body', 'hf:rId1') }));
  expect(tableRowResizeHandles(geometry(header), new Set([0]))).toEqual([]);
  expect(tableRowResizeHandles(geometry(grid(0, 100), { version: 'v0' }), new Set([0]))).toEqual([]);
});

test('a row drag sends the painted height and a clamped delta, and follows its own cell', () => {
  const before = geometry(grid(0, 100));
  const [row] = tableRowResizeHandles(before, new Set([0]));
  expect(tableRowResizeIntent(before, row!, 30)).toEqual({ kind: 'resizeObject',
    payload: { handle: 'cell-0', expectVersion: 'v1', paintedRowTwips: 300, rowDeltaTwips: 450 } });
  expect(tableRowResizeIntent(before, row!, -500)?.payload).toMatchObject({ rowDeltaTwips: -19 * 15 });
  expect(tableRowResizeIntent(before, row!, 0.01)).toBeNull();
  expect(tableRowResizeIntent(geometry(grid(0, 100), { handles: 'other' }), row!, 30)).toBeNull();
  expect(tableRowResizeIntent(null, row!, 30)).toBeNull();
});

test('a point finds the row border near it', () => {
  const handles = tableRowResizeHandles(geometry([...grid(0, 100), ...grid(1, 120)]), new Set([0]));
  expect(tableRowHandleAt(handles, 0, 200, 122, 3)?.row).toBe(0);
  expect(tableRowHandleAt(handles, 0, 200, 124, 3)).toBeNull();
  expect(tableRowHandleAt(handles, 0, 90, 120, 3)).toBeNull();
  expect(tableRowHandleAt(handles, 1, 200, 120, 3)).toBeNull();
});

test('a cell merged across columns interrupts the column border it covers', () => {
  const [left, , right] = grid(1, 120);
  left!.colspan = 2;
  left!.rects[0]!.width = 416;
  const handles = tableResizeHandles(geometry([...grid(0, 100), left!, right!, ...grid(2, 140)]), new Set([0]));
  expect(tableHandleAt(handles, 0, 304, 130, 3)).toBeNull();
  const above = tableHandleAt(handles, 0, 304, 110, 3)!;
  const below = tableHandleAt(handles, 0, 304, 150, 3)!;
  expect([above.columnEdge, below.columnEdge]).toEqual([1, 1]);
  expect(above.id).not.toBe(below.id);
  expect(above.border).toBe(below.border);
  expect(tableHandleAt(handles, 0, 512, 130, 3)?.columnEdge).toBe(2);
});

test('a cell merged across rows interrupts the row border it covers', () => {
  const first = grid(0, 100);
  first[1]!.rowspan = 2;
  first[1]!.rects[0]!.height = 40;
  const handles = tableRowResizeHandles(geometry([...first, ...grid(1, 120).filter((cell) => cell.column !== 1)]), new Set([0]));
  expect(tableRowHandleAt(handles, 0, 400, 120, 3)).toBeNull();
  const [left, right] = [150, 550].map((x) => tableRowHandleAt(handles, 0, x, 120, 3)!);
  expect([left!.row, right!.row]).toEqual([0, 0]);
  expect(left!.id).not.toBe(right!.id);
  expect(left!.border).toBe(right!.border);
  expect(tableRowHandleAt(handles, 0, 400, 140, 3)?.row).toBe(1);
});

test('every border keeps its handle beside a row that starts after a skipped column', () => {
  const late = grid(1, 120).slice(0, 2);
  const handles = tableResizeHandles(geometry([...grid(0, 100), ...late]), new Set([0]));
  for (const y of [110, 130]) {
    expect([304, 512, 720].map((x) => tableHandleAt(handles, 0, x, y, 3)?.columnEdge)).toEqual([1, 2, 3]);
  }
});
