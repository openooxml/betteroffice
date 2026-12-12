import { expect, test } from 'bun:test';
import { commentRanges } from './docxReview';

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
