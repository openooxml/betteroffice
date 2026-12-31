import { expect, test } from 'bun:test';
import { clampToTable, tableAt, tableSelectAt, tableSelectFragments, tableSelectHead } from './tableSelect';
import type { PeerlessFrameGeometry } from './viewStore';

type Cell = { name: string; place?: number; table?: string; story?: string; x: number; y: number; width: number; height: number; pageIndex?: number; repeatedHeader?: boolean };

function geometry(cells: Cell[], version = 'v1'): PeerlessFrameGeometry {
  return {
    documentVersion: 'v1', frameEpoch: 3, layoutRevision: 7,
    objects: { version, frameEpoch: 3, layoutRevision: 7, selection: [], unbuiltPages: [], objects: cells.map(({ name, table, story, pageIndex, ...box }) => ({
      kind: 'cell', handle: name, story: story ?? `body:${name}`, rects: [{ pageId: 'p', pageIndex: pageIndex ?? 0, ...box }],
      cell: { table: table ?? 'body#0', row: 0, column: 0, rowspan: 1, colspan: 1, columns: 2, exact: true },
    })) },
  } as unknown as PeerlessFrameGeometry;
}

const grid: Cell[] = [
  { name: 'a1', x: 96, y: 100, width: 200, height: 30 }, { name: 'b1', x: 296, y: 100, width: 200, height: 30 },
  { name: 'a2', x: 96, y: 130, width: 200, height: 30 }, { name: 'b2', x: 296, y: 130, width: 200, height: 30 },
];
const pages = new Set([0, 1]);

test('the page margin beside a table names a row and its top border a column', () => {
  const fragments = tableSelectFragments(geometry(grid), pages);
  const at = (x: number, y: number) => tableSelectAt(fragments, 0, x, y, 1, 96);
  expect(at(4, 115)).toEqual({ target: 'row', table: 'body#0', cell: 'a1' });
  expect(at(94, 145)).toEqual({ target: 'row', table: 'body#0', cell: 'a2' });
  expect(at(320, 95)).toEqual({ target: 'column', table: 'body#0', cell: 'b1' });
  expect(at(120, 102)).toEqual({ target: 'column', table: 'body#0', cell: 'a1' });
  expect([at(120, 115), at(120, 90), at(94, 90), at(94, 170), at(500, 115)]).toEqual([null, null, null, null, null]);
});

test('a table away from the text edge leaves the text beside it alone', () => {
  const fragments = tableSelectFragments(geometry(grid.map((cell) => ({ ...cell, x: cell.x + 300 }))), pages);
  expect(tableSelectAt(fragments, 0, 380, 115, 1, 96)?.target).toBe('row');
  expect(tableSelectAt(fragments, 0, 360, 115, 1, 96)).toBeNull();
});

test('merged cells do not hide the rows and columns they cover', () => {
  const fragments = tableSelectFragments(geometry([
    { name: 'tall', x: 96, y: 100, width: 200, height: 60 }, { name: 'b1', x: 296, y: 100, width: 200, height: 30 },
    { name: 'b2', x: 296, y: 130, width: 200, height: 30 }, { name: 'wide', x: 96, y: 160, width: 400, height: 30 },
  ]), pages);
  expect(tableSelectAt(fragments, 0, 90, 145, 1, 96)?.cell).toBe('b2');
  expect(tableSelectAt(fragments, 0, 320, 99, 1, 96)?.cell).toBe('b1');
});

test('a nested table selects its own rows inside the cell that holds it', () => {
  const fragments = tableSelectFragments(geometry([...grid,
    { name: 'n1', table: 'body:b1#0', x: 303, y: 105, width: 80, height: 20 }]), pages);
  expect(tableSelectAt(fragments, 0, 300, 115, 1, 96)).toEqual({ target: 'row', table: 'body:b1#0', cell: 'n1' });
  expect(tableSelectAt(fragments, 0, 90, 115, 1, 96)).toEqual({ target: 'row', table: 'body#0', cell: 'a1' });
});

test('a zone stops where another table begins', () => {
  const fragments = tableSelectFragments(geometry([...grid,
    { name: 'below', table: 'body#1', x: 96, y: 162, width: 200, height: 30 },
    { name: 'beside', table: 'body#2', x: 508, y: 100, width: 80, height: 60 }]), pages);
  const at = (x: number, y: number) => tableSelectAt(fragments, 0, x, y, 1, 96);
  expect([at(120, 158), at(490, 115)]).toEqual([null, null]);
  expect(at(120, 161)).toEqual({ target: 'column', table: 'body#1', cell: 'below' });
  expect(at(502, 115)).toEqual({ target: 'row', table: 'body#2', cell: 'beside' });
});

test('a zone of a nested table stops at the table before it in the same cell', () => {
  const fragments = tableSelectFragments(geometry([...grid,
    { name: 'n1', table: 'body:b1#0', x: 303, y: 101, width: 80, height: 12 },
    { name: 'n2', table: 'body:b1#1', x: 303, y: 115, width: 80, height: 12 }]), pages);
  expect(tableSelectAt(fragments, 0, 320, 111, 1, 96)).toBeNull();
  expect(tableSelectAt(fragments, 0, 320, 114, 1, 96)).toEqual({ target: 'column', table: 'body:b1#1', cell: 'n2' });
});

test('the text line above a table keeps its clicks', () => {
  const fragments = tableSelectFragments(geometry(grid), pages);
  const at = (y: number) => tableSelectAt(fragments, 0, 120, y, 1, 96, () => y < 97 ? { x: 120, y: 77, height: 20 } : null)?.target ?? null;
  expect([at(95), at(98), at(100), at(102)]).toEqual([null, 'column', 'column', 'column']);
});

test("the table's own first line, whose caret reaches above the border, is no line above the table", () => {
  const fragments = tableSelectFragments(geometry(grid), pages);
  const at = (y: number) => tableSelectAt(fragments, 0, 120, y, 1, 96, () => y >= 97.6 ? { x: 120, y: 97.6, height: 16.7 } : null)?.target ?? null;
  expect([93, 94, 95, 96, 97, 98, 99, 100].map(at)).toEqual([null, ...Array(7).fill('column')]);
});

test('letters under the top border keep their clicks, and zooming out does not reach further into the table', () => {
  const fragments = tableSelectFragments(geometry(grid), pages);
  const at = (x: number, y: number, pixel: number) =>
    tableSelectAt(fragments, 0, x, y, pixel, 96, () => y >= 97.6 && y < 114.3 ? { x: Math.min(x, 130), y: 97.6, height: 16.7 } : null)?.target ?? null;
  for (const pixel of [1, 4]) {
    expect([95, 99, 100].map((y) => at(120, y, pixel))).toEqual(['column', 'column', 'column']);
    expect([101, 103, 112].map((y) => at(120, y, pixel))).toEqual([null, null, null]);
    expect([102, 112].map((y) => at(200, y, pixel))).toEqual(['column', null]);
    expect([93, 80].map((y) => at(120, y, pixel))).toEqual([null, null]);
  }
});

test('a table that runs on in the next text column of a page has a part in each, and a drag stays in the one it began in', () => {
  const cells: Cell[] = [0, 1, 2, 3].flatMap((row) => ['a', 'b'].map((name, column) => ({ name: `${name}${row}`, place: row >> 1, x: (row < 2 ? 96 : 320) + column * 100,
    y: (row < 2 ? 900 : 96) + (row % 2) * 30, width: 100, height: 30 })));
  const fragments = tableSelectFragments(geometry(cells), pages);
  const at = (x: number, y: number) => tableSelectAt(fragments, 0, x, y, 1, 96);
  expect([at(20, 110), at(20, 910), at(304, 110), at(304, 140), at(304, 910)].map((hit) => hit?.cell ?? null)).toEqual([null, 'a0', 'a2', 'a3', null]);
  const drag = (x: number, y: number, to: [number, number][]) => to.map(([toX, toY]) => tableSelectHead(fragments, at(x, y)!, 0, toX, toY, { pageIndex: 0, x, y }));
  expect(drag(304, 110, [[304, 140], [290, 140], [250, 905], [304, 1000]])).toEqual(['a3', 'a3', 'a3', 'a3']);
  expect(drag(20, 910, [[20, 940], [310, 940], [400, 100]])).toEqual(['a1', 'a1', 'a0']);
  // Drawn beside each other the parts are as tall as the page; the gap still belongs to the rows it selects.
  const tall = tableSelectFragments(geometry(cells.map((cell) => ({ ...cell, y: 96 + (Number(cell.name[1]) % 2) * 400, height: 400 }))), pages);
  expect(tableSelectHead(tall, { target: 'row', table: 'body#0', cell: 'a2' }, 0, 304, 600, { pageIndex: 0, x: 304, y: 110 })).toBe('a3');
  // From another page: the nearest part, by its zone.
  const next = tableSelectFragments(geometry([...cells.map((cell) => ({ ...cell, pageIndex: 1 })), { name: 'z', x: 96, y: 900, width: 200, height: 30 }]), pages);
  expect([[20, 940], [304, 140], [304, 600]].map(([x, y]) => tableSelectHead(next, { target: 'row', table: 'body#0', cell: 'z' }, 1, x!, y!, { pageIndex: 0, x: 20, y: 910 }))).toEqual(['a1', 'a3', 'a0']);
  // A drag from cell to cell goes where the pointer is, and outside every part stays in its own.
  const press = { pageIndex: 0, x: 330, y: 100 };
  expect([[150, 910], [304, 110], [600, 20]].map(([x, y]) => clampToTable(fragments, 'body#0', 0, x!, y!, press))).toEqual(
    [{ pageIndex: 0, x: 150, y: 910 }, { pageIndex: 0, x: 321, y: 110 }, { pageIndex: 0, x: 519, y: 97 }]);
});

test('text beside a floating table keeps its clicks and the gap after it names a row', () => {
  const fragments = tableSelectFragments(geometry([{ name: 'a', x: 300, y: 100, width: 200, height: 60 }]), pages);
  const at = (x: number, caret: number) => tableSelectAt(fragments, 0, x, 115, 1, 96, () => ({ x: caret, y: 104, height: 18 }))?.target ?? null;
  expect([at(280, 276), at(280, 284)]).toEqual([null, null]);
  expect([at(295, 282), at(295, 307)]).toEqual(['row', 'row']);
});

test('a drag reaches the nearest row or column of its own table, on every page it is on', () => {
  const fragments = tableSelectFragments(geometry([...grid, { name: 'a3', x: 96, y: 40, width: 200, height: 30, pageIndex: 1 }]), pages);
  const row = { target: 'row', table: 'body#0', cell: 'a1' } as const;
  expect(tableSelectHead(fragments, row, 0, 300, 900)).toBe('a2');
  expect(tableSelectHead(fragments, row, 1, 300, 50)).toBe('a3');
  expect(tableSelectHead(fragments, { ...row, target: 'column' }, 0, 480, 0)).toBe('b1');
  expect(tableSelectHead(fragments, { ...row, table: 'body#1' }, 0, 300, 110)).toBeNull();
  // Pages without the table: the end of the table on the page before, its start on the page after.
  const after = tableSelectFragments(geometry(grid.map((cell) => ({ ...cell, pageIndex: 1 }))), pages);
  expect(tableSelectHead(after, row, 2, 300, 50)).toBe('a2');
  expect(tableSelectHead(after, { ...row, cell: 'a2' }, 0, 300, 900)).toBe('a1');
  expect(tableSelectHead(after, { ...row, target: 'column' }, 2, 480, 0)).toBe('b1');
});

test('a row drag across a header row repeated on the next page goes on to the rows under it', () => {
  const fragments = tableSelectFragments(geometry([...grid,
    { name: 'a1', x: 96, y: 40, width: 200, height: 30, pageIndex: 1, repeatedHeader: true },
    { name: 'a3', x: 96, y: 70, width: 200, height: 30, pageIndex: 1 }]), pages);
  const row = { target: 'row', table: 'body#0', cell: 'a2' } as const;
  expect([45, 60, 80].map((y) => tableSelectHead(fragments, row, 1, 4, y))).toEqual(['a3', 'a3', 'a3']);
  const pressed = tableSelectAt(fragments, 1, 4, 50, 1, 96)!;
  expect(pressed.cell).toBe('a1');
  // A drag that began in the repeated row stays on it until it leaves it.
  expect([20, 50, 51, 69, 80].map((y) => tableSelectHead(fragments, pressed, 1, 5, y))).toEqual(['a1', 'a1', 'a1', 'a1', 'a3']);
  // One that began in the row itself, on the page before, crosses it.
  expect(tableSelectHead(fragments, tableSelectAt(fragments, 0, 4, 115, 1, 96)!, 1, 4, 50)).toBe('a3');
});

test('a drag that leaves its table is held to the outermost one it began in', () => {
  const fragments = tableSelectFragments(geometry([...grid,
    { name: 'n1', table: 'body:b1#0', x: 303, y: 105, width: 80, height: 20 }]), pages);
  expect(tableAt(fragments, 0, 320, 110)).toBe('body#0');
  expect([tableAt(fragments, 0, 320, 200), tableAt(fragments, 1, 320, 110)]).toEqual([null, null]);
  expect(clampToTable(fragments, 'body#0', 0, 400, 300)).toEqual({ pageIndex: 0, x: 400, y: 159 });
  expect(clampToTable(fragments, 'body#0', 0, 20, 110)).toEqual({ pageIndex: 0, x: 97, y: 110 });
  expect(clampToTable(fragments, 'body#0', 1, 20, 300)).toEqual({ pageIndex: 0, x: 97, y: 159 });
});

test('geometry of another document version selects nothing', () => {
  expect(tableSelectFragments(geometry(grid, 'v0'), pages)).toEqual([]);
  expect(tableSelectFragments(null, pages)).toEqual([]);
});
