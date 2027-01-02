import { expect, test } from 'bun:test';
import type { DisplayList, DisplayPrimitive } from '@betteroffice/docx/layout/render';
import type { YrsPositionProjection } from '../internals/yrsPositionProjection';
import { selectedCellRects } from './CanvasCellSelectionOverlay';

const table = { tableId: 'A' };
const cell = (row: number, col: number) =>
  ({
    kind: 'rect', x: 12 + col * 50, y: 10 + row * 20, w: 40, h: 16, fill: '#ffffff', docStart: 5, table,
    cell: { row, col, rowSpan: 1, colSpan: 1 },
    clipGroup: { clip: { x: 10 + col * 50, y: 10 + row * 20, w: 50, h: 20 } },
  }) as DisplayPrimitive;
const line = (x: number) =>
  ({ kind: 'line', role: 'table-border', x1: x, x2: x, y1: 10, y2: 90, table }) as DisplayPrimitive;
const row = (y: number) =>
  ({ kind: 'line', role: 'table-border', x1: 10, x2: 160, y1: y, y2: y, table }) as DisplayPrimitive;
const page = (pageIndex: number, primitives: DisplayPrimitive[]) => ({ pageIndex, width: 600, height: 800, primitives });
const projection = (skipped: number, wide = 1) => {
  const cells = [0, 1, 2].flatMap((row) =>
    [0, 1, 2].slice(row && skipped).map((gridColumn) => ({
      row, column: row ? gridColumn - skipped : gridColumn, gridColumn, rowspan: 1, colspan: row ? wide : 1,
    }))
  );
  return { tableAtPosition: () => ({ start: 3 }), tableAtStart: () => ({ cells }) } as unknown as YrsPositionProjection;
};
const boxes = (list: DisplayList, row: number, col: number, skipped = 1) =>
  selectedCellRects(list, [{ tableKey: '3', row, col, rowSpan: 1, colSpan: 1 }], projection(skipped), { kind: 'body' })
    .map(({ pageIndex, x, w }) => ({ pageIndex, x, w }));

test('the highlight stays on a late row beside full rows and on a page of late rows only', () => {
  const list = {
    pages: [
      page(0, [cell(0, 0), cell(0, 1), cell(0, 2), cell(1, 1), cell(1, 2), ...[10, 60, 110, 160].map(line)]),
      page(1, [cell(2, 1), cell(2, 2), ...[60, 110, 160].map(line)]),
    ],
  } as DisplayList;
  expect(boxes(list, 1, 1)).toEqual([{ pageIndex: 0, x: 60, w: 50 }]);
  expect(boxes(list, 1, 2)).toEqual([{ pageIndex: 0, x: 110, w: 50 }]);
  expect(boxes(list, 2, 1)).toEqual([{ pageIndex: 1, x: 60, w: 50 }]);
  expect(boxes(list, 2, 2)).toEqual([{ pageIndex: 1, x: 110, w: 50 }]);
});

test('the highlight of a late cell without borders comes from the cell itself', () => {
  const list = { pages: [page(0, [cell(0, 1), cell(0, 2)])] } as DisplayList;
  expect(boxes(list, 0, 2)).toEqual([{ pageIndex: 0, x: 110, w: 50 }]);
});

test('a late cell keeps its own box where the page paints no line between the cells', () => {
  const list = { pages: [page(0, [cell(0, 1), cell(0, 2), ...[60, 160].map(line)])] } as DisplayList;
  expect(boxes(list, 0, 1)).toEqual([{ pageIndex: 0, x: 60, w: 50 }]);
  expect(boxes(list, 0, 2)).toEqual([{ pageIndex: 0, x: 110, w: 50 }]);
});

test('columns selected from a full row show each late cell once on its page', () => {
  const list = {
    pages: [
      page(0, [cell(0, 0), cell(0, 1), cell(0, 2), ...[10, 60, 110, 160].map(line)]),
      page(1, [cell(1, 1), cell(1, 2), ...[60, 110, 160].map(line)]),
    ],
  } as DisplayList;
  const specs = [0, 1].flatMap((row) => [0, 1, 2].map((col) => ({ tableKey: '3', row, col, rowSpan: 1, colSpan: 1 })));
  const rects = selectedCellRects(list, specs, projection(1), { kind: 'body' });
  expect(rects.map(({ pageIndex, x }) => [pageIndex, x])).toEqual([[0, 10], [0, 60], [0, 110], [1, 60], [1, 110]]);
});

test('a late row in a header takes its highlight from the header, not from a table in the body', () => {
  const header = { kind: 'header', rId: 'r1', primitives: [cell(0, 1), cell(0, 2), ...[60, 110, 160].map(line)] };
  const list = { pages: [{ ...page(0, [cell(0, 0), line(10), line(60)]), header }] } as unknown as DisplayList;
  const spec = { tableKey: '3', row: 0, col: 1, rowSpan: 1, colSpan: 1 };
  const rects = selectedCellRects(list, [spec], projection(1), { kind: 'header', rId: 'r1' });
  expect(rects.map(({ x, w }) => ({ x, w }))).toEqual([{ x: 60, w: 50 }]);
});

test('a page keeps the box its lines give when the picture in a late cell paints less than the cell', () => {
  const picture = { ...cell(1, 1), clipGroup: { clip: { x: 70, y: 30, w: 20, h: 20 } } } as DisplayPrimitive;
  const list = { pages: [page(0, [cell(0, 0), picture, ...[10, 60, 110, 160].map(line)])] } as DisplayList;
  expect(boxes(list, 1, 1)).toEqual([{ pageIndex: 0, x: 60, w: 50 }]);
});

test('a merged late cell is shown once, over its whole width', () => {
  const merged = { ...cell(1, 1), clipGroup: { clip: { x: 60, y: 30, w: 100, h: 20 } } } as DisplayPrimitive;
  const list = { pages: [page(0, [cell(0, 0), merged, ...[10, 60, 110, 160].map(line), row(10), row(30), row(50)])] };
  const specs = [1, 2].map((col) => ({ tableKey: '3', row: 1, col, rowSpan: 1, colSpan: 1 }));
  const rects = selectedCellRects(list as DisplayList, specs, projection(1, 2), { kind: 'body' });
  expect(rects.map(({ x, w }) => ({ x, w }))).toEqual([{ x: 60, w: 100 }]);
});
