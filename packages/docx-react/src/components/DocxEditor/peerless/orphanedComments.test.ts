import { expect, test } from 'bun:test';
import type { Comment } from '@betteroffice/docx/types/content';
import { withoutOrphanedComments } from './orphanedComments';

const comment = (id: number, parentId?: number): Comment => ({ id, parentId, author: 'Ada', content: [] });

test('delisting follows parents to the root and preserves order even with cycles', () => {
  const comments = [comment(9), comment(5, 1), comment(8, 7), comment(0), comment(1, 0), comment(7, 8), comment(2)];
  expect(withoutOrphanedComments(comments, new Set([0]))).toEqual([comments[0], comments[2], comments[5], comments[6]]);
  expect(withoutOrphanedComments(comments, new Set())).toBe(comments);
});
