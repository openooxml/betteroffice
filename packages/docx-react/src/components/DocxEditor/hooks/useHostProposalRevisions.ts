import { useCallback, useEffect, useRef, useState } from 'react';
import { proposalRevisionPreview, type DocxProposalSnapshot, type YrsSession } from '@betteroffice/docx/yrs';
import { yrsIdToNumericId, type TrackedChangesResult } from '@betteroffice/docx/layout/render';
import { proposalAnchorKeys } from '../internals/sidebarAutoOpen';
import { EMPTY_TRACKED_CHANGES_RESULT } from '../internals/viewerSidebarReads';
import { hasEditorWorkerProposalRounds, registeredWorkerProposalAuthority, subscribeEditorWorkerProposalAuthority } from '../internals/workerProposalAuthority';

const NO_REVISIONS = new Set<string>();

function ownership(session: YrsSession, snapshot: DocxProposalSnapshot) {
  const worker = hasEditorWorkerProposalRounds(session)
    ? registeredWorkerProposalAuthority(session)?.snapshot()
    : null;
  const proposals = worker ? [...snapshot.proposals, ...worker.proposals] : snapshot.proposals;
  return { keys: proposalAnchorKeys(proposals), snapshot, worker };
}

function withdrawnKeys(before?: DocxProposalSnapshot | null, after?: DocxProposalSnapshot | null) {
  if (!before || !after?.withdrawn?.length) return NO_REVISIONS;
  const withdrawn = new Set(after.withdrawn.map(record => record.id));
  if (!before.proposals.some(record => withdrawn.has(record.id))) return NO_REVISIONS;
  const decisions = proposalRevisionPreview(before);
  const remaining = new Set(after.proposals.map(record => record.id));
  const keys = new Set<string>();
  for (const record of before.proposals) {
    if (remaining.has(record.id)) continue;
    for (const id of record.revisionIds) {
      if (decisions?.[id] !== 'accepted') keys.add(`revision-${yrsIdToNumericId(id)}`);
    }
  }
  return keys;
}

/** Sidebar anchor keys of the session's host-proposal revisions, updated as proposals change. */
export function useHostProposalRevisions(session: YrsSession | null, onWithdrawal?: (keys: string[]) => void): Set<string> {
  const [state, setState] = useState<{ session: YrsSession; keys: Set<string> } | null>(null);
  useEffect(() => {
    if (!session) return;
    let owned: ReturnType<typeof ownership> | undefined;
    const update = (snapshot: DocxProposalSnapshot): void => {
      const previous = owned;
      owned = ownership(session, snapshot);
      const { keys, worker } = owned;
      const removed = previous ? [...previous.keys].filter(key => !keys.has(key)) : [];
      if (!removed.length && previous?.keys.size === keys.size) return;
      if (removed.length && onWithdrawal) {
        const local = withdrawnKeys(previous?.snapshot, snapshot);
        const remote = withdrawnKeys(previous?.worker, worker);
        const candidates = removed.filter(key => local.has(key) || remote.has(key));
        if (candidates.length && session.workerDocumentMirrored()) {
          if (registeredWorkerProposalAuthority(session)?.removingRevisions) onWithdrawal(candidates);
        } else if (candidates.length) {
          const live = new Set(session.listRevisions().map(({ revisionId }) => `revision-${yrsIdToNumericId(revisionId)}`));
          const absent = candidates.filter(key => !live.has(key));
          if (absent.length) onWithdrawal(absent);
        }
      }
      setState({ session, keys });
    };
    update(session.getProposals());
    const unsubscribe = session.onProposalChange(update);
    const unsubscribeWorker = subscribeEditorWorkerProposalAuthority(session, () => update(session.getProposals()));
    return () => { unsubscribe(); unsubscribeWorker(); };
  }, [session, onWithdrawal]);
  if (!session) return NO_REVISIONS;
  const keys = state?.session === session ? state.keys : ownership(session, session.getProposals()).keys;
  return keys.size ? keys : NO_REVISIONS;
}

const emptyProjection = {
  result: EMPTY_TRACKED_CHANGES_RESULT,
  withdrawn: NO_REVISIONS,
};

export function useSidebarProjection() {
  const [projection, setProjection] = useState(emptyProjection);
  const epoch = useRef<{ deliver(result: TrackedChangesResult): void } | null>(null);
  const beginRead = useCallback(() => {
    if (epoch.current) return epoch.current;
    const started = {
      deliver(result: TrackedChangesResult) {
        if (epoch.current !== started) return;
        setProjection(previous =>
          previous.result === result && !previous.withdrawn.size
            ? previous
            : { result, withdrawn: NO_REVISIONS }
        );
      },
    };
    epoch.current = started;
    return started;
  }, []);
  const reset = useCallback(() => {
    epoch.current = null;
    setProjection(emptyProjection);
  }, []);
  const withdraw = useCallback((keys: string[]) => {
    epoch.current = null;
    setProjection(previous => ({ ...previous, withdrawn: new Set([...previous.withdrawn, ...keys]) }));
  }, []);
  return { ...projection, reset, withdraw, beginRead };
}
