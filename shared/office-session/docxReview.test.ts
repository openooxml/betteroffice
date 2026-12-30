import { expect, test } from 'bun:test';
import { changeBeside, changesInTurn, changesStillInTurn, commentRanges } from './docxReview';

test('a range in a second paragraph with the same id has no address', () => {
  const ranges = commentRanges({
    paragraphSpans: () => [{ paraId: 'same', length: 2 }, { paraId: 'same', length: 4 }, { paraId: 'next', length: 3 }],
    resolveComment: () => [{ story: 'body', start: 3, end: 7 }, { story: 'body', start: 0, end: 2 }, { story: 'body', start: 8, end: 11 }],
  });
  expect(ranges('1')).toEqual([
    { story: 'body', start: { paraId: 'same', offset: 0 }, end: { paraId: 'same', offset: 2 } },
    { story: 'body', start: { paraId: 'next', offset: 0 }, end: { paraId: 'next', offset: 3 } },
  ]);
});

test('stepping meets each change once, both ways, round to where it began, also when several share a place', () => {
  const order = ['a', 'b', 'c', 'd'];
  expect(order.map(from => changesInTurn(order, from, 'next').join(''))).toEqual(['bcda', 'cdab', 'dabc', 'abcd']);
  expect(order.map(from => changesInTurn(order, from, 'previous').join(''))).toEqual(['dcba', 'adcb', 'badc', 'cbad']);
  expect(changesInTurn(['a'], 'a', 'next')).toEqual(['a']);
  expect(changesInTurn(order, 'gone', 'next')).toEqual([]);
});

test('behind a change that is gone the old order counts for those that still stand, and the place when a new one came', () => {
  const at = { revisionId: 'b', order: ['a', 'b', 'c', 'd'] };
  expect(changesStillInTurn(['a', 'b', 'new', 'c'], at, 'next')).toEqual(['new', 'c', 'a', 'b']);
  expect(changesStillInTurn(['a', 'd'], at, 'next')).toEqual(['d', 'a']);
  expect(changesStillInTurn(['a', 'd'], at, 'previous')).toEqual(['a', 'd']);
  expect(changesStillInTurn(['a', 'new', 'c'], at, 'next')).toEqual([]);
  expect(changesStillInTurn([], at, 'next')).toEqual([]);
});

test('a caret leads to the change it stands in front of, and a selection by hand to the next one behind its start', () => {
  const changes = [{ id: 'a', position: 0 }, { id: 'b', position: 3 }, { id: 'c', position: 10 }];
  const beside = (from: number, to: number, direction: 'next' | 'previous') => changeBeside(changes, { from, to }, direction, ({ id }) => id !== 'c')?.id;
  expect([beside(0, 0, 'next'), beside(3, 3, 'next'), beside(4, 4, 'next'), beside(11, 11, 'next'), beside(0, 3, 'next'), beside(1, 11, 'next'), beside(10, 10, 'next')]).toEqual(['a', 'b', 'c', 'a', 'b', 'b', 'a']);
  expect([beside(3, 3, 'previous'), beside(4, 4, 'previous'), beside(0, 0, 'previous'), beside(4, 11, 'previous')]).toEqual(['a', 'b', 'c', 'b']);
  expect([changeBeside(changes, null, 'next', () => true)?.id, changeBeside(changes, null, 'previous', () => true)?.id, changeBeside([], null, 'next', () => true)]).toEqual(['a', 'c', undefined]);
});
