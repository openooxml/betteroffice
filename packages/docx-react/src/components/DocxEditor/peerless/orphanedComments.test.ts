import { expect, test } from 'bun:test';
import type { Comment } from '@betteroffice/docx/types/content';
import { checkOrphanedComments, forgetComment, noOrphanedComments, withRetainedComments } from './orphanedComments';

const comment = (id: number, parentId?: number): Comment => ({ id, parentId, author: 'Ada', content: [] });
const loose = comment(9);
const first = comment(3);
const second = comment(1);
const reply = comment(5, 1);
const anchor = comment(2);
const comments = [loose, first, second, reply, anchor];
const projection = (live: number[]) => ({ comments, live, initiallyLive: [first.id, second.id, anchor.id] });

test('prunes only previously live roots in list order and restores threads in their previous positions', () => {
  const prune = checkOrphanedComments(noOrphanedComments, projection([anchor.id]));
  expect(prune.removed).toEqual([first, second]);
  expect(prune.comments).toEqual([loose, anchor]);
  const stillPruned = checkOrphanedComments(prune.state, projection([anchor.id]));
  expect(stillPruned.comments).toBeNull();
  const undo = checkOrphanedComments(stillPruned.state, projection([first.id, second.id, anchor.id]));
  expect(undo.comments).toEqual(comments);
  expect(checkOrphanedComments(undo.state, projection([anchor.id])).removed).toEqual([first, second]);
});

test('retains only pruned host entries for save until the host receives them back', () => {
  const host = comments.slice(0, -1);
  const prune = checkOrphanedComments(noOrphanedComments, projection([anchor.id]), host);
  expect(prune.comments).toEqual([loose]);
  expect(withRetainedComments([loose], prune.state.threads.values())).toEqual(host);
  expect(checkOrphanedComments(prune.state, projection([anchor.id]), host).comments).toBeNull();
  const undo = checkOrphanedComments(prune.state, projection([second.id, anchor.id]), [loose]);
  expect(undo.comments).toEqual([loose, second, reply]);
  expect(withRetainedComments([loose], undo.state.threads.values())).toEqual(host);
  const explicitDelete = forgetComment(prune.state, second.id);
  const afterDelete = checkOrphanedComments(explicitDelete, projection([second.id, anchor.id]), [loose]);
  expect(afterDelete.comments).toBeNull();
  expect(withRetainedComments([loose], afterDelete.state.threads.values())).toEqual([loose, first]);
});
