import { isEngineTrap } from './trap';
import { commentBodyText } from './commentBodyText';

interface CommentReader {
  paragraphSpans(story: string): { paraId: string; length: number }[];
  resolveComment(id: string): { story: string; start: number; end: number }[];
}

const liveAnchor = Symbol.for('betteroffice.docx.hasLiveCommentAnchor');
type CommentLiveness = { [liveAnchor]?: (id: string) => boolean };

export function commentLiveness(session: object): CommentLiveness {
  const raw = session as { has_live_comment_anchor?(id: string): boolean };
  if (!raw.has_live_comment_anchor) return {};
  return { [liveAnchor]: raw.has_live_comment_anchor.bind(raw) };
}

export function hasLiveCommentAnchor(reader: Pick<CommentReader, 'resolveComment'> & CommentLiveness, id: string): boolean {
  try {
    return reader[liveAnchor]?.(id) ?? (reader.resolveComment(id).length > 0);
  } catch (error) {
    if (isEngineTrap(error)) throw error;
    return false;
  }
}

interface ReviewComment {
  id: number;
  parentId?: number;
  author: string;
  date?: string;
  done?: boolean;
  content: unknown;
  blockContent?: readonly unknown[];
}

export function commentRanges(reader: CommentReader) {
  const spans = new Map<string, { paraId: string; start: number; end: number; addressable: boolean }[]>();
  const locationAt = (story: string, offset: number) => {
    let paragraphs = spans.get(story);
    if (!paragraphs) {
      let start = 0;
      const seen = new Set<string>();
      try {
        paragraphs = reader.paragraphSpans(story).map(({ paraId, length }) => {
          const span = { paraId, start, end: start + length, addressable: !seen.has(paraId) };
          seen.add(paraId);
          start = span.end + 1;
          return span;
        });
      } catch (error) {
        if (isEngineTrap(error)) throw error;
        paragraphs = [];
      }
      spans.set(story, paragraphs);
    }
    let low = 0;
    let high = paragraphs.length;
    while (low < high) {
      const mid = Math.floor((low + high) / 2);
      if (paragraphs[mid]!.end < offset) low = mid + 1;
      else high = mid;
    }
    const span = paragraphs[low];
    return span?.addressable && offset >= span.start ? { paraId: span.paraId, offset: offset - span.start } : null;
  };
  return (id: string) => {
    let anchors: ReturnType<CommentReader['resolveComment']>;
    try { anchors = reader.resolveComment(id); }
    catch (error) { if (isEngineTrap(error)) throw error; return []; }
    return anchors.flatMap(anchor => {
      const start = locationAt(anchor.story, anchor.start);
      const end = locationAt(anchor.story, anchor.end);
      return start && end ? [{ story: anchor.story, start, end }] : [];
    });
  };
}

export function commentThreadRanges(
  reader: CommentReader, comments: readonly Pick<ReviewComment, 'id' | 'parentId'>[], sessionIds?: ReadonlyMap<number, string>
) {
  const resolve = commentRanges(reader);
  const parents = new Map(comments.map(comment => [comment.id, comment.parentId]));
  return (id: number) => threadRanges(id, parents, current => resolve(sessionIds?.get(current) ?? String(current)));
}

function threadRanges<T>(id: number, parents: ReadonlyMap<number, number | undefined>, rangesOf: (id: number) => T[]): T[] {
  const visited = new Set<number>();
  let current: number | undefined = id;
  while (current !== undefined && !visited.has(current)) {
    visited.add(current);
    const ranges = rangesOf(current);
    if (ranges.length) return ranges;
    current = parents.get(current);
  }
  return [];
}

export function readReviewComments(
  reader: CommentReader, comments: readonly ReviewComment[], sessionIds?: ReadonlyMap<number, string>, bodyOf?: (id: number) => unknown
) {
  return describeComments(comments, commentThreadRanges(reader, comments, sessionIds), bodyOf);
}

/** A host's comment list, each comment with the ranges the document holds for it or for its thread. */
export function hostReviewComments<T>(host: readonly ReviewComment[], document: readonly { id: number; anchors: T[] }[]) {
  const anchors = new Map(document.map(comment => [comment.id, comment.anchors]));
  const parents = new Map(host.map(comment => [comment.id, comment.parentId]));
  return describeComments(host, id => threadRanges(id, parents, current => anchors.get(current) ?? []));
}

function describeComments<T>(comments: readonly ReviewComment[], ranges: (id: number) => T[], bodyOf?: (id: number) => unknown) {
  return comments.map(comment => ({
    id: comment.id,
    parentId: comment.parentId ?? null,
    author: comment.author,
    date: comment.date || null,
    text: commentBodyText(bodyOf?.(comment.id) ?? (comment.blockContent?.length ? comment.blockContent : comment.content)),
    done: comment.done ?? false,
    anchors: ranges(comment.id),
  }));
}

/** The tracked changes behind or before the one at `from`, in the order in which stepping meets them, round to that one itself. */
export function changesInTurn(order: readonly string[], from: string, direction: 'next' | 'previous'): string[] {
  const at = order.indexOf(from);
  if (at < 0) return [];
  return direction === 'next' ? [...order.slice(at + 1), ...order.slice(0, at + 1)] : [...order.slice(at), ...order.slice(0, at)].reverse();
}

/** Of those, the ones that still stand in the list `now`. None when the change at `from` is gone and the list holds one its order does not know: then the place decides. */
export function changesStillInTurn(now: readonly string[], { revisionId, order }: { revisionId: string; order: readonly string[] }, direction: 'next' | 'previous'): string[] {
  const listed = new Set(now);
  if (listed.has(revisionId)) return changesInTurn(now, revisionId, direction);
  const known = new Set(order);
  return now.every(id => known.has(id)) ? changesInTurn(order, revisionId, direction).filter(id => listed.has(id)) : [];
}

/** The tracked change behind or before a selection somebody made, round at the ends: behind a caret also the one that begins there, unless it has no length, as nothing would tell that it was reached. */
export function changeBeside<C extends { position: number }>(changes: readonly C[], selected: { from: number; to: number } | null, direction: 'next' | 'previous', hasLength: (change: C) => boolean): C | undefined {
  const last = changes[changes.length - 1];
  if (!selected) return direction === 'next' ? changes[0] : last;
  const { from, to } = selected;
  if (direction === 'next') return changes.find(change => change.position > from || (from === to && change.position === from && hasLength(change))) ?? changes[0];
  const before = changes.filter(({ position }) => position < from);
  return before[before.length - 1] ?? last;
}
