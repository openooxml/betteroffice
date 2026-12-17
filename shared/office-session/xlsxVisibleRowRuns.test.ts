import { describe, expect, it, mock } from 'bun:test';
import { xlsxVisibleRowRuns } from './xlsxVisibleRowRuns';

describe('xlsx selection row runs', () => {
  const rows = { top: 1, bottom: 3 };
  const filter = { a1: '$A$1:$C$5', headerRows: 1 };
  const hidden = (row: number) => row === 2;

  it('keeps the entire selection without a filter or without hidden rows', () => {
    expect(xlsxVisibleRowRuns(rows, hidden, [])).toEqual([{ start: 1, end: 3 }]);
    expect(xlsxVisibleRowRuns(rows, () => false, [filter])).toEqual([{ start: 1, end: 3 }]);
  });

  it('skips even a row hidden by hand inside a filter body', () => {
    expect(xlsxVisibleRowRuns(rows, hidden, [filter])).toEqual([{ start: 1, end: 1 }, { start: 3, end: 3 }]);
    expect(xlsxVisibleRowRuns(rows, () => true, [filter])).toEqual([]);
  });

  it('keeps a hidden header and hand-hidden rows outside a partially selected filter', () => {
    expect(xlsxVisibleRowRuns({ top: 0, bottom: 8 }, () => true, [{ a1: 'B3:D6', headerRows: 1 }]))
      .toEqual([{ start: 0, end: 2 }, { start: 6, end: 8 }]);
    expect(xlsxVisibleRowRuns({ top: 3, bottom: 6 }, (row) => row === 5, [filter]))
      .toEqual([{ start: 3, end: 6 }]);
  });

  it('keeps hidden totals rows even when the selection ends inside the table', () => {
    const table = { ...filter, totalsRows: 2 };
    expect(xlsxVisibleRowRuns(rows, () => true, [table], [[1, 4]])).toEqual([{ start: 3, end: 3 }]);
    expect(xlsxVisibleRowRuns({ top: 1, bottom: 2 }, () => true, [table])).toEqual([]);
  });

  it('unions overlapping table and sheet bodies and respects zero or multiple header rows', () => {
    const areas = [{ a1: 'A7:C9', headerRows: 2 }, { a1: 'D5:E6', headerRows: 0 }, filter];
    expect(xlsxVisibleRowRuns({ top: 0, bottom: 9 }, () => true, areas, [[0, 9]]))
      .toEqual([{ start: 0, end: 0 }, { start: 6, end: 7 }, { start: 9, end: 9 }]);
  });

  it('visits only filter intersections or hidden spans for full columns', () => {
    const column = { top: 0, bottom: 1_048_575 };
    const check = mock(hidden);
    expect(xlsxVisibleRowRuns(column, check, [filter])).toHaveLength(2);
    expect(check).toHaveBeenCalledTimes(4);
    check.mockClear();
    expect(xlsxVisibleRowRuns(column, check, [{ a1: 'A1:C1048576', headerRows: 1 }], [[2, 900_000], [950_000, 999_999]]))
      .toHaveLength(3);
    expect(check).not.toHaveBeenCalled();
  });
});
