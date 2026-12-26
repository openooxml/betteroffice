import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import { clipboardPictureFiles } from '@betteroffice/shared/clipboard-picture';
import type {
  PresentationCommandAck,
  PresentationCommandSelected,
  PresentationCommandSelection,
} from '@betteroffice/pptx/worker';
import { peerlessKnownState } from './peerlessViewStore';
import type { capturePeerlessPicturePaste } from './peerlessPicturePaste';
import type { PeerlessPresentation } from './usePeerlessPresentation';

function sameSelection(
  left: PresentationCommandSelection,
  right: PresentationCommandSelected | null
): boolean {
  return right?.kind !== 'object' && left.slideId === right?.slideId &&
    left.shapeId === right.shapeId && left.storyId === right.storyId &&
    left.anchor === right.anchor && left.focus === right.focus &&
    left.affinity === right.affinity && left.kind === right.kind;
}

export async function peerlessClipboard(run: PeerlessPresentation, cut: boolean, strict = false): Promise<PresentationCommandAck | null> {
  run.require();
  if (typeof navigator === 'undefined' || typeof navigator.clipboard?.writeText !== 'function') {
    if (strict) throw new DOMException('Clipboard unavailable', 'NotAllowedError');
    return null;
  }
  const view = run.store.getSnapshot();
  const selection = view.selection;
  if (!selection || selection.kind === 'object' || selection.kind === 'shape' || selection.anchor === selection.focus || view.composition || cut && view.editState.readOnly) {
    if (strict) throw new PptxCommandAdmissionError('target-changed');
    return null;
  }
  const read = (async () => {
    await run.store.fence();
    run.require();
    const result = (await run.client.read({ slideIds: [selection.slideId] })).result;
    run.require();
    if (!result.ok) throw new Error(result.failure.message);
    if (!sameSelection(selection, run.store.getSnapshot().selection)) throw new PptxCommandAdmissionError('target-changed');
    const story = result.stories.find((story) => story.storyId === selection.storyId && story.shapeId === selection.shapeId);
    if (!story) throw new PptxCommandAdmissionError('target-changed');
    return { text: story.text.slice(Math.min(selection.anchor, selection.focus), Math.max(selection.anchor, selection.focus)), version: result.version };
  })();
  read.catch(() => {});
  if (typeof ClipboardItem === 'function' && typeof navigator.clipboard.write === 'function') {
    const payload = read.then(({ text }) => new Blob([text], { type: 'text/plain' }));
    payload.catch(() => {});
    await navigator.clipboard.write([new ClipboardItem({ 'text/plain': payload })]);
  } else await navigator.clipboard.writeText((await read).text);
  const { version } = await read;
  run.require();
  if (!cut) return null;
  await run.store.fence();
  run.require();
  if (run.store.getSnapshot().composition || !run.inputEnabled || !peerlessKnownState(run.store) || version !== run.client.state.version ||
    !sameSelection(selection, run.store.getSnapshot().selection)) throw new PptxCommandAdmissionError('target-changed');
  return run.store.dispatch({ kind: 'replaceText', payload: { at: { source: 'confirmed', selection },
    text: '', inputTime: performance.now(), undoGroup: 'cut' } });
}

async function readPaste(clipboard: Clipboard) {
  let items: ClipboardItem[];
  try {
    items = await clipboard.read();
  } catch (error) {
    if (error && typeof error === 'object' && 'name' in error && error.name === 'NotAllowedError') throw error;
    return clipboard.readText();
  }
  let plain: ClipboardItem | undefined;
  let rich: ClipboardItem | undefined;
  let picture: { type: string; read(): Promise<Blob> } | undefined;
  for (const item of items) {
    for (const type of item.types) {
      if (type === 'text/plain') plain ??= item;
      else if (type === 'text/html') rich ??= item;
      else if (type === 'image/png' || type === 'image/jpeg') picture ??= { type, read: async () => item.getType(type) };
    }
  }
  const text = plain ? await (await plain.getType('text/plain')).text() : '';
  if (!picture) return text;
  let html = '';
  if (rich) {
    try { html = await (await rich.getType('text/html')).text(); }
    catch (error) {
      if (plain) return text;
      throw error;
    }
  }
  if (!clipboardPictureFiles({ files: [picture], getData: type => type === 'text/plain' ? text : html }).length) return text;
  const { type, read } = picture;
  const file = read().then(blob => new File([blob], type === 'image/png' ? 'image.png' : 'image.jpg', { type })).catch(() => null);
  return () => file;
}

export type CapturePicturePaste = () => ReturnType<typeof capturePeerlessPicturePaste>;

/** @internal */
export async function peerlessPaste(run: PeerlessPresentation, capturePicturePaste?: CapturePicturePaste) {
  run.require();
  if (typeof navigator === 'undefined' || typeof navigator.clipboard?.readText !== 'function')
    throw new DOMException('Clipboard unavailable', 'NotAllowedError');
  const view = run.store.getSnapshot();
  const selection = view.selection;
  if (!selection || selection.kind === 'object' || selection.kind === 'shape' || view.composition)
    throw new PptxCommandAdmissionError('target-changed');
  const version = run.client.state.version;
  const pastePicture = capturePicturePaste?.();
  const text = capturePicturePaste && typeof navigator.clipboard.read === 'function'
    ? await readPaste(navigator.clipboard) : await navigator.clipboard.readText();
  if (typeof text !== 'string') {
    if (!pastePicture) throw new PptxCommandAdmissionError('target-changed');
    return pastePicture(text);
  }
  await run.store.fence();
  run.require();
  if (run.store.getSnapshot().composition || !run.inputEnabled || !peerlessKnownState(run.store) ||
    version !== run.client.state.version || !sameSelection(selection, run.store.getSnapshot().selection))
    throw new PptxCommandAdmissionError('target-changed');
  if (!text) return null;
  return run.store.dispatch({ kind: 'replaceText', payload: { at: { source: 'confirmed', selection },
    text, inputTime: performance.now(), undoGroup: `paste-${++nextPasteGroup}` } });
}

let nextPasteGroup = 0;
