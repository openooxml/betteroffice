import { clipboardPictureFiles, readClipboardPictures, type PictureRefusal } from '@betteroffice/shared/clipboard-picture';
import type { PresentationCommandSelection } from '@betteroffice/pptx/worker';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { peerlessPendingSlideId } from './peerlessNavigation';
import { peerlessKnownState } from './peerlessViewStore';
import { insertPeerlessPicture, type PeerlessInsertionOrigin } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const queues = new WeakMap<PeerlessPresentation, Promise<void>>();

function refusalError(refused: PictureRefusal): Error {
  return new Error(refused === 'too-many' ? 'Too many clipboard pictures' : 'Unsupported picture type or size');
}

function targetChanged(error: unknown): boolean {
  return error instanceof PptxCommandAdmissionError ||
    error instanceof Error && error.message === 'Picture target changed';
}

function pictureName(name: string): string {
  let cleaned = '';
  for (const character of name) {
    const point = character.codePointAt(0)!;
    if (point < 0x20 || point >= 0x7f && point <= 0x9f ||
      point >= 0xd800 && point <= 0xdfff || point === 0xfffe || point === 0xffff) continue;
    cleaned += character;
  }
  return cleaned || 'Picture';
}

async function settlePictureTarget(run: PeerlessPresentation, origin: PeerlessInsertionOrigin,
  blocked: () => boolean): Promise<PresentationCommandSelection | null> {
  while (true) {
    await run.store.fence();
    run.require();
    if (!run.inputEnabled || blocked()) throw new PptxCommandAdmissionError('target-changed');
    if (peerlessKnownState(run.store) && !run.store.getSnapshot().composition) break;
    await new Promise((resolve) => setTimeout(resolve, 16));
  }
  const selection = run.store.getSnapshot().selection;
  return selection && selection.kind !== 'object' && selection.kind !== 'shape' &&
    selection.slideId === origin.slideId ? selection : null;
}

async function process(run: PeerlessPresentation, files: readonly File[], origin: PeerlessInsertionOrigin,
  blocked: () => boolean, onError: (error: Error) => void): Promise<void> {
  const report = (error: Error) => { if (run.current) { try { onError(error); } catch {} } };
  try {
    await settlePictureTarget(run, origin, blocked);
    if (!run.current) return;
    const { pictures, refused } = await readClipboardPictures(files);
    if (!run.current) return;
    if (!pictures.length) {
      if (refused.length) report(refusalError(refused[0]!));
      return;
    }
    for (let index = 0; index < pictures.length; index++) {
      const picture = pictures[index]!;
      const file = new File([picture.bytes], pictureName(picture.name), { type: picture.type });
      try {
        await insertPeerlessPicture(origin, file, { offset: index, last: pictures.length - 1, guard: () => settlePictureTarget(run, origin, blocked) });
      } catch (error) {
        if (!run.current) return;
        if (targetChanged(error)) { report(new Error('Picture target changed')); return; }
        report(error instanceof Error ? error : new Error(String(error)));
      }
      if (!run.current) return;
    }
    if (refused.length) report(refusalError(refused[0]!));
  } catch (error) {
    if (!run.current) return;
    report(targetChanged(error) ? new Error('Picture target changed')
      : error instanceof Error ? error : new Error(String(error)));
  }
}

export function pastePeerlessPictures(run: PeerlessPresentation, event: ClipboardEvent,
  options: { blocked: () => boolean; onError(error: Error): void }): boolean {
  const files = clipboardPictureFiles(event.clipboardData);
  if (!files.length) return false;
  const slideId = peerlessPendingSlideId(run) ?? run.store.getSnapshot().confirmed?.frame.slideId;
  const origin: PeerlessInsertionOrigin | null = run.inputEnabled && slideId ? { run, slideId } : null;
  const view = run.store.getSnapshot();
  if (!origin || options.blocked() || view.composition || view.editState.readOnly) return false;
  event.preventDefault();
  const previous = queues.get(run) ?? Promise.resolve();
  const next = previous.then(() => process(run, files, origin, options.blocked, options.onError));
  queues.set(run, next);
  void next.finally(() => { if (queues.get(run) === next) queues.delete(run); });
  return true;
}
