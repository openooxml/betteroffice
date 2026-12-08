import { isEngineTrap } from './trap';
import { commentBodyText } from './commentBodyText';

interface CommentReader {
  paragraphSpans(story: string): { paraId: string; length: number }[];
  resolveComment(id: string): { story: string; start: number; end: number }[];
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
  const spans = new Map<string, { paraId: string; start: number; end: number }[]>();
  const locationAt = (story: string, offset: number) => {
    let paragraphs = spans.get(story);
    if (!paragraphs) {
      let start = 0;
      try {
        paragraphs = reader.paragraphSpans(story).map(({ paraId, length }) => {
          const span = { paraId, start, end: start + length };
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
    return span && offset >= span.start ? { paraId: span.paraId, offset: offset - span.start } : null;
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
  return (id: number) => {
    const visited = new Set<number>();
    let current: number | undefined = id;
    while (current !== undefined && !visited.has(current)) {
      visited.add(current);
      const ranges = resolve(sessionIds?.get(current) ?? String(current));
      if (ranges.length) return ranges;
      current = parents.get(current);
    }
    return [];
  };
}

export function readReviewComments(
  reader: CommentReader, comments: readonly ReviewComment[], sessionIds?: ReadonlyMap<number, string>, bodyOf?: (id: number) => unknown
) {
  const ranges = commentThreadRanges(reader, comments, sessionIds);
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
