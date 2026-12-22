import { clipboardPictureFiles, readClipboardPictures, type PictureRefusal } from '../../../../shared/clipboard-picture';
import type { PresentationCommandSelected, PresentationCommandSelection } from '@betteroffice/pptx/worker';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { sameSelection } from './peerlessClipboard';
import { peerlessKnownState } from './peerlessViewStore';
import { insertPeerlessPicture, peerlessInsertionOrigin, type PeerlessInsertionOrigin } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const queues = new WeakMap<PeerlessPresentation, Promise<void>>();

function refusalError(refused: PictureRefusal): Error {
  return new Error(refused === 'too-many' ? 'Too many clipboard pictures' : 'Unsupported picture type or size');
}

function samePictureSelection(captured: PresentationCommandSelected | null,
  current: PresentationCommandSelected | null): boolean {
  if (!captured || !current) return captured === current;
  if (captured.kind === 'object' || current.kind === 'object') {
    return captured.kind === 'object' && current.kind === 'object' &&
      captured.slideId === current.slideId && captured.shapeId === current.shapeId;
  }
  return sameSelection(captured, current);
}

async function capturePictureTarget(run: PeerlessPresentation): Promise<PresentationCommandSelected | null> {
  await run.store.fence();
  return run.store.getSnapshot().selection;
}

async function requirePictureTarget(run: PeerlessPresentation,
  captured: PresentationCommandSelected | null): Promise<PresentationCommandSelection | null> {
  const textTarget = captured !== null && captured.kind !== 'object' && captured.kind !== 'shape' ? captured : null;
  for (let attempt = 0; attempt < 20; attempt++) {
    await run.store.fence();
    run.require();
    const view = run.store.getSnapshot();
    if (view.composition || !run.inputEnabled) throw new PptxCommandAdmissionError('target-changed');
    if (textTarget) {
      const current = view.selection;
      if (!current || current.kind === 'object' || current.kind === 'shape' || current.slideId !== textTarget.slideId)
        throw new PptxCommandAdmissionError('target-changed');
      if (peerlessKnownState(run.store)) return current;
    } else {
      if (!samePictureSelection(captured, view.selection)) throw new PptxCommandAdmissionError('target-changed');
      if (peerlessKnownState(run.store)) return null;
    }
  }
  throw new PptxCommandAdmissionError('target-changed');
}

async function process(run: PeerlessPresentation, files: readonly File[], origin: PeerlessInsertionOrigin,
  onError: (error: Error) => void): Promise<void> {
  const report = (error: Error) => { if (run.current) { try { onError(error); } catch {} } };
  try {
    let target = await capturePictureTarget(run);
    if (!run.current) return;
    const { pictures, refused } = await readClipboardPictures(files);
    if (!run.current) return;
    if (!pictures.length) {
      if (refused.length) report(refusalError(refused[0]!));
      return;
    }
    for (let index = 0; index < pictures.length; index++) {
      const picture = pictures[index]!;
      const file = new File([picture.bytes], picture.name || 'Picture', { type: picture.type });
      await insertPeerlessPicture(origin, file, { offset: index, guard: () => requirePictureTarget(run, target) });
      if (!run.current) return;
      target = await capturePictureTarget(run);
      if (!run.current) return;
    }
    if (refused.length) report(refusalError(refused[0]!));
  } catch (error) {
    if (!run.current) return;
    report(error instanceof PptxCommandAdmissionError ? new Error('Picture target changed')
      : error instanceof Error ? error : new Error(String(error)));
  }
}

export function pastePeerlessPictures(run: PeerlessPresentation, event: ClipboardEvent,
  options: { reviewing: boolean; onError(error: Error): void }): boolean {
  const files = clipboardPictureFiles(event.clipboardData);
  if (!files.length) return false;
  const origin = peerlessInsertionOrigin(run);
  const view = run.store.getSnapshot();
  if (!origin || options.reviewing || view.composition || view.editState.readOnly) return false;
  event.preventDefault();
  const previous = queues.get(run) ?? Promise.resolve();
  const next = previous.then(() => process(run, files, origin, options.onError));
  queues.set(run, next);
  void next.finally(() => { if (queues.get(run) === next) queues.delete(run); });
  return true;
}
