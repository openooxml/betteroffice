import { commentRanges, commentThreadRanges, hasLiveCommentAnchor, readReviewComments } from '@betteroffice/shared/office-session/docxReview';
import type { YrsCommentInfo, YrsRevisionInfo, YrsStoryRange } from './index';
import type { ResidentEngineSession } from './residentEngineSession';
import { savedCommentIds } from './residentCommentProjection';
import type { DocxProposalRegistry, DocxProposalSnapshot } from './proposals';
import { computeProposalGeometryMirror, type ProposalGeometryMirror } from './proposalGeometry';
import { DisplayPositionIndex } from './displayPositionIndex';
import type { DisplayListQueries, DisplayListRect } from '../layout/render/displayListQueries';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import { residentDisplayListQueries } from './residentDisplayListQueries';
import type { RetainedFrame } from '../layout/render/frameDelta';
import type { Comment } from '../types/content';

export interface DocxCommentPatch {
  body?: unknown;
  author?: string;
  date?: string;
  done?: boolean;
  parentId?: string | null;
}

/** A comment, by the id saves and the host use, or a revision, by its session id. */
export type DocxReviewTarget = { kind: 'comment'; id: number } | { kind: 'revision'; revisionId: string };

/** The session id and story ranges of a review target, or null when it does not exist. */
export interface DocxReviewTargetRanges {
  id: string;
  ranges: YrsStoryRange[];
}

export interface DocxReviewSnapshot {
  version: string;
  previewVersion: number;
  layoutRevision: number;
  frameEpoch: number;
  comments: YrsCommentInfo[];
  uiComments?: Comment[];
  commentIds?: Record<string, number>;
  revisions: YrsRevisionInfo[];
  proposals: DocxProposalSnapshot;
  proposalGeometry: ProposalGeometryMirror;
  commentGeometry: Record<string, DisplayListRect[]>;
  revisionGeometry: Record<string, DisplayListRect[]>;
  proposalHighlights: Record<string, DisplayListRect[]>;
}

const LINE_CHANGES: ReadonlySet<YrsRevisionInfo['kind']> = new Set<YrsRevisionInfo['kind']>(['pPrIns', 'pPrDel', 'pPrChange']);

function rangeHighlightGeometry(
  index: DisplayPositionIndex, queries: DisplayListQueries, ranges: readonly YrsStoryRange[], anchorCollapsed = false
): DisplayListRect[][] {
  return ranges.map(range => {
    const root = range.story === 'body' || range.story.startsWith('body:') ? 'body'
      : range.story.split(':').slice(0, 2).join(':');
    const from = index.positionOf({ story: range.story, ...range.start }, root);
    const to = index.positionOf({ story: range.story, ...range.end }, root);
    if (from === null || to === null || from > to || (from === to && !anchorCollapsed)) return [];
    const [kind, id] = root.split(':');
    if (from === to) {
      if (root === 'body') return [queries.anchorRect(from)].filter((rect): rect is DisplayListRect => !!rect);
      if (kind === 'hf') return [...queries.hfAnchorRects('header', id!, from), ...queries.hfAnchorRects('footer', id!, from)];
      if (kind === 'fn' || kind === 'en') return queries.noteCaretRects(kind === 'fn' ? 'footnote' : 'endnote', Number(id), from);
      return [];
    }
    if (root === 'body') return queries.rangeRects(from, to);
    if (kind === 'hf') return [...queries.hfRangeRects('header', id!, from, to), ...queries.hfRangeRects('footer', id!, from, to)];
    if (kind === 'fn' || kind === 'en') return queries.noteRangeRects(kind === 'fn' ? 'footnote' : 'endnote', Number(id), from, to);
    return [];
  });
}

function commentReader(engine: ResidentEngineSession) {
  return { paragraphSpans: engine.geometryReader.paragraphSpans, resolveComment: engine.resolveComment };
}

function reviewComments(engine: ResidentEngineSession) {
  const projection = engine.commentProjection();
  if (projection) return projection;
  const native = engine.listComments();
  const ids = savedCommentIds([], native);
  const parentOf = (id: string | null) => id === null ? undefined
    : ids.get(id) ?? (/^\d+$/u.test(id) ? Number(id) : undefined);
  return {
    sessionIds: new Map(native.map(comment => [ids.get(comment.id)!, comment.id])),
    bodyOf: undefined,
    comments: native.map(({ id, parentId, author, date, done, body }) => ({
      id: ids.get(id)!, parentId: parentOf(parentId), author, date, done, content: body,
    })),
  };
}

export function readResidentReviewComments(engine: ResidentEngineSession) {
  const { comments, sessionIds, bodyOf } = reviewComments(engine);
  return readReviewComments(commentReader(engine), comments, sessionIds, bodyOf);
}

export function readResidentCommentLiveness(engine: ResidentEngineSession, includeComments?: boolean) {
  const { comments, sessionIds } = reviewComments(engine);
  const live: number[] = [];
  for (const [id, nativeId] of sessionIds) {
    if (hasLiveCommentAnchor(engine, nativeId)) live.push(id);
  }
  return { live, ...(includeComments ? { comments } : {}) };
}

export function readReviewTarget(engine: ResidentEngineSession, target: DocxReviewTarget): DocxReviewTargetRanges | null {
  if (target.kind === 'revision') {
    const ranges = engine.geometryReader.listRevisions().filter(revision => revision.revisionId === target.revisionId)
      .map(({ range }) => ({ story: range.story, start: range.start, end: range.end }));
    return ranges.length ? { id: target.revisionId, ranges } : null;
  }
  const { comments, sessionIds } = reviewComments(engine);
  const id = sessionIds.get(target.id) ?? String(target.id);
  if (!engine.listComments().some(comment => comment.id === id)) return null;
  return { id, ranges: commentThreadRanges(commentReader(engine), comments, sessionIds)(target.id) };
}

const reviewSnapshots = new WeakMap<RetainedFrame, { engine: ResidentEngineSession; key: string; snapshot: DocxReviewSnapshot }>();

export async function readResidentReviewSnapshot(
  engine: ResidentEngineSession, registry: DocxProposalRegistry, frame: RetainedFrame, layoutRevision: number,
  reads?: { queries?: (frame: RetainedFrame, version: string) => DisplayListQueries | undefined; index?: DisplayPositionIndex }
): Promise<DocxReviewSnapshot> {
  await loadRustDisplayListQueryEngine();
  const keyOf = () => engine.commentRecoveryState && JSON.stringify([
    engine.proposalEngine.version(), frame.frameEpoch, layoutRevision, registry.snapshot(), engine.commentRecoveryState(),
  ]);
  const cached = reviewSnapshots.get(frame);
  if (cached?.engine === engine && cached.key === keyOf()) return cached.snapshot;
  const queries = reads?.queries?.(frame, engine.proposalEngine.version()) ?? residentDisplayListQueries(engine, frame);
  const index = reads?.index ?? new DisplayPositionIndex({ ...engine.geometryReader, selectionText: engine.selectionText });
  const proposals = registry.snapshot();
  const comments = engine.listComments();
  const projection = engine.commentProjection();
  const revisions = engine.geometryReader.listRevisions();
  const resolveRanges = commentRanges(commentReader(engine));
  const commentGeometry = Object.fromEntries(comments.map(({ id }) =>
    [id, rangeHighlightGeometry(index, queries, resolveRanges(id)).flat()]
  ));
  const revisionGeometry: Record<string, DisplayListRect[]> = {};
  for (const revision of revisions) {
    (revisionGeometry[revision.revisionId] ??= []).push(...rangeHighlightGeometry(index, queries, [revision.range], true).flat());
  }
  // What is suggested for a line is on its end, which shows no letter: it stands at the last thing ahead of it, on the
  // first page that has the line. A break shows nothing either, so the thing ahead of that counts.
  for (const { revisionId, kind, range: { story, start: { paraId, offset } } } of revisions) {
    const rects = revisionGeometry[revisionId]!;
    if (!LINE_CHANGES.has(kind)) continue;
    for (let at = offset - 1; rects.length === 0 && at >= Math.max(0, offset - 2); at -= 1) {
      const [last] = rangeHighlightGeometry(index, queries, [{ story, start: { paraId, offset: at }, end: { paraId, offset: at + 1 } }]);
      rects.push(...last!.slice(0, 1));
    }
  }
  const proposalGeometry = computeProposalGeometryMirror(engine.geometryReader, proposals);
  const proposalHighlights = Object.fromEntries(Object.entries(proposalGeometry.targets).map(([id, target]) => [
    id, target.ok ? target.ranges.flatMap(range => queries.rangeRects(range.from, range.to)) : [],
  ]));
  const state = queries.sourceState();
  if (state.status === 'error') throw new Error(`Review highlight layout is unavailable: ${String(state.error)}`);
  const snapshot: DocxReviewSnapshot = {
    version: proposals.version, previewVersion: proposals.previewVersion, layoutRevision,
    frameEpoch: frame.frameEpoch, comments, ...(projection ? { uiComments: projection.comments, commentIds: projection.ids } : {}),
    revisions, proposals, proposalGeometry,
    commentGeometry, revisionGeometry, proposalHighlights,
  };
  // Keyed after the compute: the comment projection assigns aliases for new comments.
  const key = keyOf();
  if (key) reviewSnapshots.set(frame, { engine, key, snapshot });
  return snapshot;
}
