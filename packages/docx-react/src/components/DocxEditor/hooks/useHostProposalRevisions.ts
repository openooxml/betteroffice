import { useCallback, useEffect, useRef, useState } from 'react';
import type { DocxProposalSnapshot, YrsSession } from '@betteroffice/docx/yrs';
import type { TrackedChangesResult } from '@betteroffice/docx/layout/render';
import { proposalAnchorKeys } from '../internals/sidebarAutoOpen';
import { EMPTY_TRACKED_CHANGES_RESULT } from '../internals/viewerSidebarReads';
import { hasEditorWorkerProposalRounds, registeredWorkerProposalAuthority, subscribeEditorWorkerProposalAuthority } from '../internals/workerProposalAuthority';

const NO_REVISIONS = new Set<string>();

/** Sidebar anchor keys of the session's host-proposal revisions, updated as proposals change. */
export function useHostProposalRevisions(session: YrsSession | null, onWithdrawal?: (keys: string[]) => void): Set<string> {
  const [state, setState] = useState<{ session: YrsSession; keys: Set<string> } | null>(null);
  useEffect(() => {
    if (!session) return;
    let owned: Set<string> | undefined;
    const update = (snapshot: DocxProposalSnapshot): void => {
      const workerSnapshot = hasEditorWorkerProposalRounds(session)
        ? registeredWorkerProposalAuthority(session)?.snapshot()
        : null;
      const proposals = workerSnapshot ? [...snapshot.proposals, ...workerSnapshot.proposals] : snapshot.proposals;
      const keys = proposalAnchorKeys(proposals);
      const removed = owned ? [...owned].filter(key => !keys.has(key)) : [];
      if (!removed.length && owned?.size === keys.size) return;
      owned = keys;
      if (removed.length) onWithdrawal?.(removed);
      setState({ session, keys });
    };
    update(session.getProposals());
    const unsubscribe = session.onProposalChange(update);
    const unsubscribeWorker = subscribeEditorWorkerProposalAuthority(session, () => update(session.getProposals()));
    return () => { unsubscribe(); unsubscribeWorker(); };
  }, [session, onWithdrawal]);
  return state && state.session === session && state.keys.size > 0 ? state.keys : NO_REVISIONS;
}

const emptyProjection = {
  result: EMPTY_TRACKED_CHANGES_RESULT,
  version: 0,
  lastWithdrawal: 0,
  withdrawn: new Map<string, number>(),
};

export function useSidebarProjection() {
  const sequence = useRef(0);
  const [projection, setProjection] = useState(emptyProjection);
  const reset = useCallback(() => {
    const version = ++sequence.current;
    setProjection({ ...emptyProjection, version, lastWithdrawal: version });
  }, []);
  const withdraw = useCallback((keys: string[]) => {
    const lastWithdrawal = ++sequence.current;
    setProjection(previous => {
      const withdrawn = new Map(previous.withdrawn);
      for (const key of keys) withdrawn.set(key, lastWithdrawal);
      return { ...previous, withdrawn, lastWithdrawal };
    });
  }, []);
  // Keeping revisions can release ownership without changing the document version.
  const { lastWithdrawal } = projection;
  const deliver = useCallback((result: TrackedChangesResult) => {
    const version = ++sequence.current;
    setProjection(previous => {
      if (lastWithdrawal !== previous.lastWithdrawal || version <= previous.version) return previous;
      const withdrawn = previous.withdrawn.size
        ? new Map([...previous.withdrawn].filter(([, at]) => at >= version))
        : previous.withdrawn;
      return { ...previous, result, version, withdrawn };
    });
  }, [lastWithdrawal]);
  return { ...projection, reset, withdraw, deliver };
}
