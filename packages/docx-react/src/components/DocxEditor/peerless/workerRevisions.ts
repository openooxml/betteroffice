import { yrsIdToNumericId, type DisplayListRect } from '@betteroffice/docx/layout/render';
import type { DocxDocumentRead, DocxDocumentReadValues, DocxReviewSnapshot } from '@betteroffice/docx/yrs';
import type { DocxRevisionEnvironment } from '../../../commands/evaluate';
import type { DocxCommandResult } from '../../../commands/types';
import type { CommentCallbacks } from '../../../hooks/useCommentSidebarItems';
import type { TrackedChangeEntry } from '../../sidebar/cardUtils';

export interface WorkerRevisionState {
  ids: ReadonlySet<string>;
  navigation: readonly DocxRevisionEnvironment[];
  entries: TrackedChangeEntry[];
  anchors: ReadonlyMap<string, DisplayListRect>;
}

const proposalRevisionIds = (review: DocxReviewSnapshot) => new Set(review.proposals.proposals.flatMap(proposal => proposal.revisionIds));

export function workerRevisionRequest(review: { version: string; value: DocxReviewSnapshot | null } | null): (DocxDocumentRead & { kind: 'sidebar' }) | null {
  const value = review?.value;
  if (!value) return null;
  const proposals = proposalRevisionIds(value);
  return value.revisions.some(revision => !proposals.has(revision.revisionId)) ? { kind: 'sidebar', commentIds: [], expectVersion: review.version } : null;
}

export function workerRevisions(review: DocxReviewSnapshot, sidebar: DocxDocumentReadValues['sidebar']): WorkerRevisionState | null {
  const proposals = proposalRevisionIds(review);
  const indexed = review.revisions.map((site, index) => ({ site, index })).filter(({ site }) => !proposals.has(site.revisionId));
  if (indexed.length && (!sidebar || sidebar.revisions.length !== review.revisions.length)) return null;
  const numeric = new Map(indexed.map(({ site }) => [yrsIdToNumericId(site.revisionId), site.revisionId]));
  const navigation = new Map<string, DocxRevisionEnvironment>();
  for (const { site, index } of indexed) {
    const point = sidebar!.revisions[index]!;
    if (point.key !== `revision-${yrsIdToNumericId(site.revisionId)}`) return null;
    if (point.start && point.start.hfRid === undefined && !navigation.has(site.revisionId)) navigation.set(site.revisionId, { revisionId: site.revisionId, position: point.start.position });
  }
  const anchors = new Map<string, DisplayListRect>();
  for (const [key, revisionId] of numeric) {
    const rect = review.revisionGeometry[revisionId]?.[0];
    if (rect) anchors.set(`revision-${key}`, rect);
  }
  return {
    ids: new Set(review.revisions.map(site => site.revisionId)),
    navigation: [...navigation.values()].sort((first, second) => first.position - second.position),
    entries: (sidebar?.trackedChanges.entries ?? []).filter(entry => numeric.has(entry.revisionId) &&
      (entry.insertionRevisionId == null || numeric.has(entry.insertionRevisionId))),
    anchors,
  };
}

export function workerRevisionCallbacks(controller: {
  trackedChanges(): WorkerRevisionState | null;
  pressTrackedChanges(): <T>(send: () => T) => T;
  commands: { store: { execute(id: 'reviewAccept' | 'reviewReject', args: { revisionId: string }): Promise<DocxCommandResult> } };
}, refused: (result: DocxCommandResult) => void, pressed: () => void = () => {}): Pick<CommentCallbacks, 'onAcceptChangeById' | 'onRejectChangeById'> {
  const running = new Set<string>();
  /** The presses that decided a change of the list the page still shows. */
  let decided: { list: WorkerRevisionState | null; presses: Set<string> } = { list: null, presses: new Set() };
  const decide = async (id: 'reviewAccept' | 'reviewReject', numeric: number) => {
    pressed();
    const list = controller.trackedChanges();
    const revisionId = [...list?.ids ?? []].find(candidate => yrsIdToNumericId(candidate) === numeric);
    const press = `${id} ${revisionId}`;
    if (!revisionId || running.has(press)) return;
    running.add(press);
    try {
      const result = await controller.pressTrackedChanges()(() => controller.commands.store.execute(id, { revisionId }));
      if (decided.list !== list) decided = { list, presses: new Set() };
      if (result.ok) decided.presses.add(press);
      else if (result.failure.code !== 'revision-not-found' || !decided.presses.has(press)) refused(result);
    } finally { running.delete(press); }
  };
  return { onAcceptChangeById: numeric => decide('reviewAccept', numeric), onRejectChangeById: numeric => decide('reviewReject', numeric) };
}
