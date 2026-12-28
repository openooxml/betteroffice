import { clipboardPictureFiles, readClipboardPictures, type PictureRefusal } from '@betteroffice/shared/clipboard-picture';
import type { PresentationCommandSelection } from '@betteroffice/pptx/worker';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { peerlessPendingSlideId } from './peerlessNavigation';
import { peerlessKnownState } from './peerlessViewStore';
import { insertPeerlessPicture, type PeerlessInsertionOrigin } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const queues = new WeakMap<PeerlessPresentation, Promise<void>>();
type PicturePasteOptions = { blocked: () => boolean; onError(error: Error): void };
type PictureSource = readonly File[] | (() => Promise<File | null>);
type PictureResult = 'executed' | 'target-changed' | 'command-failed';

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

async function process(origin: PeerlessInsertionOrigin, source: PictureSource,
  { blocked, onError }: PicturePasteOptions): Promise<PictureResult> {
  const { run } = origin;
  const report = (error: Error) => { if (run.current) { try { onError(error); } catch {} } };
  const guard = () => settlePictureTarget(run, origin, blocked);
  let inserted = false;
  let changed = false;
  try {
    await guard();
    if (!run.current) return 'target-changed';
    if (typeof source === 'function') {
      const file = await source();
      if (!file) throw refusalError('unsupported');
      source = [file];
    }
    const { pictures, refused } = await readClipboardPictures(source);
    for (let index = 0; run.current && index < pictures.length; index++) {
      const picture = pictures[index]!;
      const file = new File([picture.bytes], pictureName(picture.name), { type: picture.type });
      try {
        const ack = await insertPeerlessPicture(origin, file, { offset: index, last: pictures.length - 1, guard });
        const outcome = ack.outcomes.find(({ seq }) => seq === ack.throughSeq);
        if (outcome?.committed) inserted = true;
        if (outcome?.reason === 'bad-target' || outcome?.reason === 'stale-basis') changed = true;
      } catch (error) {
        if (targetChanged(error)) throw error;
        report(error instanceof Error ? error : new Error(String(error)));
      }
    }
    if (refused.length) report(refusalError(refused[0]!));
  } catch (error) {
    if (targetChanged(error)) {
      changed = true;
      report(new Error('Picture target changed'));
    } else report(error instanceof Error ? error : new Error(String(error)));
  }
  return inserted ? 'executed' : changed || !run.current ? 'target-changed' : 'command-failed';
}

export function capturePeerlessPicturePaste(run: PeerlessPresentation, options: PicturePasteOptions) {
  const view = run.store.getSnapshot();
  const slideId = peerlessPendingSlideId(run) ?? view.confirmed?.frame.slideId;
  if (!run.inputEnabled || !slideId || options.blocked() || view.composition || view.editState.readOnly) return null;
  const origin = { run, slideId };
  return (source: PictureSource) => {
    const previous = queues.get(run) ?? Promise.resolve();
    const next = previous.then(() => process(origin, source, options));
    const release = () => { if (queues.get(run) === tail) queues.delete(run); };
    const tail = next.then(release, release);
    queues.set(run, tail);
    return next;
  };
}

export function pastePeerlessPictures(run: PeerlessPresentation, event: ClipboardEvent, options: PicturePasteOptions): boolean {
  const files = clipboardPictureFiles(event.clipboardData);
  if (!files.length) return false;
  const paste = capturePeerlessPicturePaste(run, options);
  if (!paste) return false;
  event.preventDefault();
  void paste(files);
  return true;
}
