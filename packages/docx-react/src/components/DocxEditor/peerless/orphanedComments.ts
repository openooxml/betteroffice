import type { Comment } from '@betteroffice/docx/types/content';

type Thread = { entries: Comment[]; order: number[]; native: ReadonlySet<number>; hidden: boolean };
type State = { live: ReadonlySet<number>; threads: ReadonlyMap<number, Thread> };

export const noOrphanedComments: State = { live: new Set(), threads: new Map() };

const rootId = (comment: Comment) => comment.parentId ?? comment.id;

export function withoutOrphanedComments(comments: Comment[], state: State): Comment[] {
  const visible = (comment: Comment) => !state.threads.get(rootId(comment))?.hidden;
  return comments.every(visible) ? comments : comments.filter(visible);
}

export function withRetainedComments(comments: Comment[], threads: Iterable<Thread>): Comment[] {
  const result = [...comments];
  const ids = new Set(comments.map(({ id }) => id));
  for (const { entries, order } of threads) {
    for (const comment of entries) {
      if (ids.has(comment.id)) continue;
      const position = order.indexOf(comment.id);
      const following = order.slice(position + 1).find(id => ids.has(id));
      const previous = order.slice(0, position).reverse().find(id => ids.has(id));
      const index = following !== undefined ? result.findIndex(({ id }) => id === following)
        : previous !== undefined ? result.findIndex(({ id }) => id === previous) + 1 : result.length;
      result.splice(index, 0, comment);
      ids.add(comment.id);
    }
  }
  return result;
}

export function forgetComment(state: State, id: number): State {
  const threads = new Map(state.threads);
  threads.delete(id);
  for (const [root, thread] of threads) {
    if (thread.entries.some(comment => comment.id === id)) {
      threads.set(root, { ...thread, entries: thread.entries.filter(comment => comment.id !== id) });
    }
  }
  return { live: new Set([...state.live].filter(known => known !== id)), threads };
}

export function acceptHostComments(state: State, comments: Comment[]): State {
  const ids = new Set(comments.map(({ id }) => id));
  return { ...state, threads: new Map([...state.threads].filter(([, thread]) =>
    thread.hidden || !thread.entries.every(({ id }) => ids.has(id)))) };
}

export function checkOrphanedComments(state: State, projection: {
  comments: Comment[]; live: number[]; initiallyLive: number[];
}, host?: Comment[]) {
  const live = new Set(projection.live);
  const hadLive = new Set([...state.live, ...projection.initiallyLive, ...live]);
  const engineIds = new Set(projection.comments.map(({ id }) => id));
  const threads = new Map([...state.threads].flatMap(([id, thread]): [number, Thread][] => engineIds.has(id)
    ? [[id, { ...thread, entries: thread.entries.filter(comment => !thread.native.has(comment.id) || engineIds.has(comment.id)) }]] : []));
  const base = host ?? projection.comments;
  const order = withRetainedComments(base, threads.values());
  const orderedIds = order.map(comment => comment.id);
  const restored = [...threads].filter(([id, thread]) => thread.hidden && live.has(id));
  for (const [id, thread] of restored) {
    if (host) threads.set(id, { ...thread, hidden: false });
    else threads.delete(id);
  }
  const removed = order.filter(comment => comment.parentId == null && engineIds.has(comment.id) &&
    hadLive.has(comment.id) && !live.has(comment.id) && !threads.get(comment.id)?.hidden);
  for (const { id } of removed) {
    const entries = order.filter(comment => rootId(comment) === id);
    threads.set(id, { entries, order: orderedIds,
      native: new Set(entries.filter(comment => engineIds.has(comment.id)).map(comment => comment.id)), hidden: true });
  }
  const next = { live: hadLive, threads };
  const changed = removed.length > 0 || restored.length > 0;
  return { state: host ? acceptHostComments(next, host) : next, removed,
    comments: changed ? withoutOrphanedComments(withRetainedComments(base, restored.map(([, thread]) => thread)), next) : null };
}
