import { PptxWorkerEditorDisposedError, ProposalPictureMediaTooLargeError, type Proposal } from '@betteroffice/pptx';
import type { PresentationCommandAck, PresentationCommandMutation } from '@betteroffice/pptx/worker';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { commandReason } from '../commands/evaluate';
import type { PptxCommandArgs } from '../commands/types';
import type { PptxAsyncEditorAccess, PptxProposalRequest, PptxProposalResult } from './createPeerlessEditorApi';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export function copyExportFaceBytes(bytes: Uint8Array): Uint8Array {
  if (bytes.byteLength > 64 * 1024 * 1024) throw new PptxCommandAdmissionError('invalid-arguments');
  const snapshot = bytes.slice();
  return snapshot.buffer === bytes.buffer ? new Uint8Array(snapshot) : snapshot;
}

export function checkProposalPictureMedia(mutation: PresentationCommandMutation): void {
  if (mutation.method !== 'propose' || !Array.isArray(mutation.args[2])) return;
  let totalBytes = 0;
  for (const edit of mutation.args[2]) {
    if (edit?.type !== 'addPicture' || typeof edit.draft?.mediaBase64 !== 'string') continue;
    try { totalBytes += atob(edit.draft.mediaBase64).length; }
    catch { continue; }
  }
  if (totalBytes > 8 * 1024 * 1024) throw new ProposalPictureMediaTooLargeError(totalBytes);
}

export async function proposeChanges(access: PptxAsyncEditorAccess, request: PptxProposalRequest): Promise<PptxProposalResult> {
  try {
    const { agentId, note, edits } = structuredClone(request);
    return { ok: true, proposal: await access.propose(agentId, note ?? null, edits) };
  } catch (error) {
    const code = error instanceof PptxCommandAdmissionError ? error.code
      : error instanceof ProposalPictureMediaTooLargeError ? 'invalid-arguments'
      : error instanceof PptxWorkerEditorDisposedError ? 'document-replaced' : 'command-failed';
    return { ok: false, failure: commandReason(code, null) };
  }
}

export function proposalSnapshot(version: string, proposals: Proposal[] = []) {
  return { ok: true as const, version, proposals: structuredClone(proposals).map((proposal) => ({
    ...proposal, stale: proposal.staleTargets.length > 0,
  })) };
}

export function invokePeerless(run: PeerlessPresentation, mutation: PresentationCommandMutation,
  options?: { reportRefusal?: boolean }): Promise<PresentationCommandAck> {
  run.require();
  checkProposalPictureMedia(mutation);
  return run.store.dispatch({ kind: 'invoke', payload: { ...mutation, inputTime: performance.now(), undoGroup: 'object' } }, options);
}

export async function peerlessObjectCommand(run: PeerlessPresentation, action:
  { kind: 'fill'; color: string | null } | { kind: 'strokeColor'; color: string | null } |
  { kind: 'strokeWidth'; points: number | null } | { kind: 'adjust'; name: string; value: number } |
  { kind: 'zOrder'; value: PptxCommandArgs['zOrder']['value'] } | { kind: 'remove' }) {
  const selected = run.store.getSnapshot().selection;
  if (selected?.kind !== 'object') return null;
  await run.store.fence();
  run.require();
  const view = run.store.getSnapshot();
  if (view.selection?.kind !== 'object' || view.selection.shapeId !== selected.shapeId || view.selection.slideId !== selected.slideId) return null;
  const ids = [selected.slideId, selected.shapeId] as const;
  const context = view.editState.object;
  let mutation: PresentationCommandMutation;
  switch (action.kind) {
    case 'fill': mutation = { method: 'setShapeFill', args: [...ids, action.color] }; break;
    case 'strokeColor': mutation = { method: 'setShapeStroke', args: [...ids, action.color === null ? {} : { color: action.color }] }; break;
    case 'strokeWidth': mutation = { method: 'setShapeStroke', args: [...ids, action.points === null ? {} : { widthPt: action.points }] }; break;
    case 'adjust': mutation = { method: 'setShapeAdjust', args: [...ids,
      { ...context?.adjustments, [action.name]: action.value }] }; break;
    case 'remove': mutation = { method: 'removeShape', args: [...ids] }; break;
    case 'zOrder': {
      const method = { front: 'bringShapeToFront', forward: 'bringShapeForward', backward: 'sendShapeBackward', back: 'sendShapeToBack' } as const;
      mutation = { method: method[action.value], args: [...ids] }; break;
    }
  }
  return invokePeerless(run, mutation);
}
