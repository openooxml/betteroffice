import { clipboardFragmentHasPictures, clipboardFragmentIsTextOnly } from '@betteroffice/docx/yrs';
import type { DocxClipboardFragment, DocxClipboardSlice, DocxCommandSelection, YrsSelectionText, YrsTableRange } from '@betteroffice/docx/yrs';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import type { CommandReason } from '../../../commands/types';
import { clipboardFragmentHtml } from '../internals/clipboardHtml';
import { cutRefusalFrom, DocxCutRefusedError } from '../internals/cutRefused';
import { flushAdmittedInput, type PeerlessQueuedCut } from './inputAdmission';
import type { PeerlessViewIdentity, PeerlessViewSnapshot } from './viewStore';

interface SelectionRead {
  binding: PeerlessEditSessionBinding;
  readSelection(selection: DocxCommandSelection): Promise<YrsSelectionText>;
  isCurrent(): boolean;
}

export async function readWorkerSelection(options: SelectionRead) {
  const { binding } = options;
  await flushAdmittedInput(binding);
  if (!options.isCurrent()) throw new Error('Document was replaced');
  const state = binding.viewStore.getSnapshot();
  const identity = { ...state.identity };
  if (!state.workerSelection) return null;
  const selection = structuredClone(state.workerSelection);
  const { anchor, focus } = selection;
  if (anchor.story !== focus.story) throw new Error('Cross-story selection is unavailable');
  const info = await options.readSelection(selection);
  if (!options.isCurrent()) throw new Error('Document was replaced');
  if (!sameIdentity(identity, binding.viewStore.getSnapshot().identity) || state.version !== binding.viewStore.getSnapshot().version) throw new Error('Selection read was superseded');
  return { selection, text: info.selectedText, version: state.version, identity, info };
}

type ReadClipboardSlice = (selection: DocxCommandSelection, cells: YrsTableRange | null) => Promise<DocxClipboardSlice>;
type ClipboardSliceRead = SelectionRead & { readClipboardSlice: ReadClipboardSlice };

async function readSnapshotSlice(options: ClipboardSliceRead, state: PeerlessViewSnapshot) {
  const identity = { ...state.identity };
  if (!state.workerSelection) return null;
  const selection = structuredClone(state.workerSelection);
  const { anchor, focus } = selection;
  if (anchor.story !== focus.story) throw new Error('Cross-story selection is unavailable');
  const cells = state.editState?.tableContext?.cells;
  const slice = await options.readClipboardSlice(selection, cells ? structuredClone(cells) : null);
  if (!options.isCurrent()) throw new Error('Document was replaced');
  return { selection, slice, version: state.version, identity, html: slice.fragment ? clipboardFragmentHtml(slice.fragment) : null };
}

export async function readWorkerClipboardSlice(options: ClipboardSliceRead) {
  const { binding } = options;
  await flushAdmittedInput(binding);
  if (!options.isCurrent()) throw new Error('Document was replaced');
  const state = binding.viewStore.getSnapshot();
  const captured = await readSnapshotSlice(options, state);
  if (captured && (!sameIdentity(state.identity, binding.viewStore.getSnapshot().identity) || state.version !== binding.viewStore.getSnapshot().version)) throw new Error('Selection read was superseded');
  return captured;
}

/** Waits for the input admitted before the call, not for input that arrives later. */
async function settleEarlierInput(binding: PeerlessEditSessionBinding): Promise<void> {
  const submitted = binding.session.flush();
  await binding.admission?.whenCompositionSettled?.();
  await binding.admission?.getSnapshot?.().tail?.ack;
  await submitted;
}

export function isPasteFragmentAllowed(commands: {
  getState(id: 'insertTable' | 'bold', args?: unknown): { enabled: boolean; disabledReason?: CommandReason };
}, fragment?: DocxClipboardFragment, onSuggestionRefused?: (message: string) => void): boolean {
  if (fragment && clipboardFragmentIsTextOnly(fragment)) return commands.getState('bold').enabled === true;
  const { enabled, disabledReason } = commands.getState('insertTable', { rows: 1, columns: 1 });
  if (!enabled && disabledReason?.code === 'suggesting-unsupported' && fragment && clipboardFragmentHasPictures(fragment)) {
    onSuggestionRefused?.(disabledReason.message);
  }
  return enabled === true;
}

/** @internal A clipboard slice read for one selection at one document version. */
export interface ClipboardCapture {
  selection: DocxCommandSelection;
  slice: DocxClipboardSlice;
  version: number;
  identity: PeerlessViewIdentity;
  html: string | null;
}

function sameIdentity(a: PeerlessViewIdentity, b: PeerlessViewIdentity): boolean {
  return a?.session === b?.session && a?.incarnation === b?.incarnation && a?.epoch === b?.epoch;
}

function selectionKey(identity: PeerlessViewIdentity, version: number, selection: DocxCommandSelection | null | undefined): string | null {
  if (!selection) return null;
  const { anchor: a, focus: f } = selection;
  if (a.story !== f.story || (a.paraId === f.paraId && a.offset === f.offset)) return null;
  return JSON.stringify([identity?.session, identity?.incarnation, identity?.epoch, version, a.story, a.paraId, a.offset, f.paraId, f.offset]);
}

function snapshotKey(binding: PeerlessEditSessionBinding): string | null {
  const { identity, version, workerSelection } = binding.viewStore.getSnapshot();
  return selectionKey(identity, version, workerSelection);
}

function inputSettled(binding: PeerlessEditSessionBinding): boolean {
  const admission = binding.admission?.getSnapshot();
  return !admission || (!admission.tail && admission.compositionSlot === null && admission.heldIntents === 0);
}

/**
 * @internal Reads the settled selection's clipboard slice ahead of a copy so the copy event can fill its clipboardData.
 * Nothing is read ahead while `held` answers true; `resume` reads the selection it then shows.
 */
export function createClipboardPrefetch(options: ClipboardSliceRead & { held?(): boolean }) {
  const { binding } = options;
  let cached: { key: string; capture: ClipboardCapture | null; error?: unknown } | null = null;
  let reading: { key: string; capture: Promise<ClipboardCapture | null> } | null = null;
  let disposed = false;
  const dispose = () => {
    disposed = true;
    unsubscribe();
    cached = null;
  };
  const layoutOf = () => binding.viewStore.getSnapshot().geometry?.layoutEpoch ?? null;
  const laidOut = (key: string | null, layout: number | null) => key && `${key}|${layout}`;
  const schedule = () => {
    if (disposed) return;
    if (!options.isCurrent()) { dispose(); return; }
    const layout = layoutOf();
    const key = laidOut(snapshotKey(binding), layout);
    if (cached && key !== cached.key) cached = null;
    if (!key || key === cached?.key || reading || options.held?.()) return;
    const capture = readWorkerClipboardSlice(options);
    reading = { key, capture };
    void capture.then(captured => {
      if (disposed) return;
      const capturedKey = captured ? laidOut(selectionKey(captured.identity, captured.version, captured.selection), layout) : key;
      if (capturedKey) cached = { key: capturedKey, capture: (captured?.slice.text || captured?.slice.fragment || captured?.slice.leftOut?.length) ? captured : null };
    }, error => {
      if (!disposed) cached = { key, capture: null, error };
    }).finally(() => { reading = null; schedule(); });
  };
  const unsubscribe = binding.viewStore.subscribe(schedule);
  const take = (): ClipboardCapture | null =>
    !disposed && cached && options.isCurrent() && inputSettled(binding) && laidOut(snapshotKey(binding), layoutOf()) === cached.key
      ? cached.capture : null;
  schedule();
  return {
    take,
    resume: schedule,
    /** Reads the selection as it stood at the call, whatever the selection does while the read runs; a cut rechecks it before acting. */
    async read(): Promise<ClipboardCapture | null> {
      await settleEarlierInput(binding);
      if (disposed || !options.isCurrent()) return null;
      const state = binding.viewStore.getSnapshot();
      const key = selectionKey(state.identity, state.version, state.workerSelection);
      const current = laidOut(key, state.geometry?.layoutEpoch ?? null);
      if (current && cached?.key === current && !cached.error) return cached.capture;
      if (current && reading?.key === current) {
        const captured = await reading.capture.catch(() => null);
        if (captured && selectionKey(captured.identity, captured.version, captured.selection) === key) return captured;
      }
      if (!sameIdentity(state.identity, binding.viewStore.getSnapshot().identity)) return null;
      return readSnapshotSlice(options, state);
    },
    dispose,
  };
}

const CLIPBOARD_ANSWER_MS = 3000;

class ClipboardSilentError extends Error {}

/** @internal The answer of the system clipboard to a write; input waits behind a cut, so no answer is a refusal. */
export function clipboardAnswer(written: Promise<void>, patience = CLIPBOARD_ANSWER_MS): Promise<void> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const silent = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new ClipboardSilentError('The clipboard did not answer')), patience);
  });
  return Promise.race([written, silent]).finally(() => clearTimeout(timer));
}

/** @internal Fills a copy event's clipboardData from a capture; false when there is nothing to write. */
export function writeClipboardCapture(data: DataTransfer, capture: ClipboardCapture): boolean {
  if (!capture.slice.text && !capture.slice.fragment) return false;
  data.setData('text/plain', capture.slice.text);
  if (capture.html) data.setData('text/html', capture.html);
  return true;
}

/** @internal Whether a copy event still carries the words written into it, and nothing else. */
export function holdsClipboardCapture(data: DataTransfer | null, capture: ClipboardCapture): boolean {
  return data?.getData('text/plain') === capture.slice.text && data.getData('text/html') === (capture.html ?? '');
}

function refuseLeftOut(slice: DocxClipboardSlice): void {
  if (slice.leftOut?.length) throw new DocxCutRefusedError(slice.leftOut);
}

export async function copyWorkerSelection(options: SelectionRead & { write(text: string): Promise<void>; cut?: boolean;
  readClipboardSlice?: ReadClipboardSlice;
  writeSlice?(text: string, html: string): Promise<void>;
  data?: DataTransfer | null; prefetched?: ClipboardCapture | null;
  readCapture?(): Promise<ClipboardCapture | null>;
  queuedCut?: PeerlessQueuedCut;
  writeNative?(capture: ClipboardCapture): boolean }) {
  const { binding } = options;
  const identity = { ...binding.viewStore.getSnapshot().identity };
  if (options.cut && binding.viewStore.getSnapshot().editState?.readOnly) return false;
  let captured: { selection: DocxCommandSelection; version: number; identity?: PeerlessViewIdentity; slice?: DocxClipboardSlice };
  if (options.data && options.prefetched) {
    if (!sameIdentity(options.prefetched.identity, binding.viewStore.getSnapshot().identity)) return false;
    if (options.cut) refuseLeftOut(options.prefetched.slice);
    if (!writeClipboardCapture(options.data, options.prefetched)) return false;
    captured = options.prefetched;
  } else if (options.readClipboardSlice || options.readCapture) {
    let sliceCaptured: ClipboardCapture | Awaited<ReturnType<typeof readWorkerClipboardSlice>>;
    try {
      sliceCaptured = options.queuedCut && options.readClipboardSlice
        ? await readSnapshotSlice({ ...options, readClipboardSlice: options.readClipboardSlice }, binding.viewStore.getSnapshot())
        : options.readCapture ? await options.readCapture()
        : await readWorkerClipboardSlice({ ...options, readClipboardSlice: options.readClipboardSlice! });
    } catch (error) {
      throw (options.cut ? cutRefusalFrom(error) : null) ?? error;
    }
    if (options.cut && sliceCaptured) refuseLeftOut(sliceCaptured.slice);
    if (!sliceCaptured || (!sliceCaptured.slice.text && !sliceCaptured.slice.fragment)) return false;
    if (!options.isCurrent() || !sameIdentity(identity, sliceCaptured.identity) ||
      !sameIdentity(sliceCaptured.identity, binding.viewStore.getSnapshot().identity)) return false;
    if (options.cut && selectionKey(sliceCaptured.identity, sliceCaptured.version, sliceCaptured.selection) !== snapshotKey(binding))
      throw new Error('Selection read was superseded');
    if (!options.writeNative?.(sliceCaptured)) {
      if (sliceCaptured.html) {
        try {
          if (!options.writeSlice) throw new Error('Rich clipboard writing is unavailable');
          await options.writeSlice(sliceCaptured.slice.text, sliceCaptured.html);
        } catch (error) {
          if (error instanceof ClipboardSilentError || clipboardFragmentHasPictures(sliceCaptured.slice.fragment)) throw error;
          await options.write(sliceCaptured.slice.text);
        }
      } else await options.write(sliceCaptured.slice.text);
    }
    captured = sliceCaptured;
  } else {
    const textCaptured = await readWorkerSelection(options);
    if (!textCaptured?.text) return false;
    await options.write(textCaptured.text);
    captured = textCaptured;
  }
  if (!options.isCurrent()) return false;
  if (!options.cut) return true;
  if (binding.viewStore.getSnapshot().editState?.readOnly) return false;
  if (captured.identity && !sameIdentity(captured.identity, binding.viewStore.getSnapshot().identity)) return false;
  if (binding.viewStore.getSnapshot().editState?.tableContext?.hasMultiCellSelection) return true;
  if (binding.viewStore.getSnapshot().version !== captured.version &&
    (!captured.selection.anchor.sticky || !captured.selection.focus.sticky)) return false;
  if (options.queuedCut) return options.queuedCut.deleteSelection(captured.selection, captured.slice);
  const result = binding.commands.submit({ kind: 'replaceSelection', payload: { text: '', cut: true, selection: captured.selection } },
    { source: 'paste', fence: true });
  if (result.status !== 'submitted') return false;
  const outcome = await result.ticket.ack;
  return outcome.status === 'applied' && outcome.committed !== false;
}
