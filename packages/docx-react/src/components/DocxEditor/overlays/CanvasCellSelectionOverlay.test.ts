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
  ({ kind: 'line', role: 'table-border', x1: 60, x2: 160, y1: y, y2: y, table }) as DisplayPrimitive;
const page = (pageIndex: number, primitives: DisplayPrimitive[]) => ({ pageIndex, width: 600, height: 800, primitives });
const projection = (skipped: number) =>
  ({
    tableAtPosition: () => ({ start: 3 }),
    tableAtStart: () => ({ cells: [{ column: 0, gridColumn: skipped }] }),
  }) as unknown as YrsPositionProjection;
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

test('columns selected from a full row show each late cell once on its page, an empty one too', () => {
  const list = {
    pages: [
      page(0, [cell(0, 0), cell(0, 1), cell(0, 2), ...[10, 60, 110, 160].map(line)]),
      page(1, [cell(1, 1), ...[60, 110, 160].map(line), row(30), row(50)]),
    ],
  } as DisplayList;
  const specs = [0, 1].flatMap((r) => [0, 1, 2].map((col) => ({ tableKey: '3', row: r, col, rowSpan: 1, colSpan: 1 })));
  const rects = selectedCellRects(list, specs, projection(1), { kind: 'body' });
  expect(rects.map(({ pageIndex, x }) => [pageIndex, x])).toEqual([[0, 10], [0, 60], [0, 110], [1, 60], [1, 110]]);
});
