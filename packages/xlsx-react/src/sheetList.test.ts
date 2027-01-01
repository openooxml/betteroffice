import { describe, expect, test } from 'bun:test';
import { followSheets, type SheetList } from './sheetList';

/** The keys the sheets have after each list of names, as a standalone workbook numbers its ids. */
function keys(...lists: string[]): number[] {
  let list: SheetList | null = null;
  for (const names of lists) {
    const sheetNames = names.split(' ');
    list = followSheets(list, { sheetNames, sheetIds: sheetNames.map((_, at) => `sheet:${at}`) }, false);
  }
  return list!.keys;
}

describe('sheet list', () => {
  test('a sheet keeps its key when one is added, removed, moved or renamed', () => {
    expect(keys('A B C')).toEqual([0, 1, 2]);
    expect(keys('A B C', 'New A B C')).toEqual([3, 0, 1, 2]);
    expect(keys('A B C', 'A C')).toEqual([0, 2]);
    expect(keys('A B C', 'B C A')).toEqual([1, 2, 0]);
    expect(keys('A B C', 'A Z C')).toEqual([0, 1, 2]);
  });

  test('another sheet never takes the key of one whose name or place it has', () => {
    expect(keys('A B', 'Old B', 'A Old B')).toEqual([2, 0, 1]);
    expect(keys('A B', 'B', 'A B')).toEqual([2, 1]);
    expect(keys('A B', 'Old B', 'Old A')).toEqual([0, 1]);
  });

  test('sheets get new keys where more than one change was missed', () => {
    expect(keys('A B C', 'C B A')).toEqual([3, 4, 5]);
    expect(keys('A B', 'C D')).toEqual([2, 3]);
    expect(keys('A B C', 'X C')).toEqual([3, 4]);
  });

  test('sheets of a shared workbook are known by their ids', () => {
    const before = followSheets(null, { sheetIds: ['a', 'b'], sheetNames: ['A', 'B'] }, true);
    expect(followSheets(before, { sheetIds: ['c', 'b', 'a'], sheetNames: ['A', 'C', 'D'] }, true).keys).toEqual([2, 1, 0]);
  });
});
