import { keepSelection, keptSelection } from './encodedSelection';
import type { YrsLoc, YrsParagraphSpan, YrsStickyPosition, YrsStoryRange } from './index';
import type {
  DocxCommandApplyContext,
  DocxCommandEnvelope,
  DocxCommandPosition,
  DocxCommandSelection,
  DocxKeptRange,
  DocxWorkerCommandEngine,
  DocxWorkerCommandState,
  ResolvedDocxCommandSelection,
} from './residentCommandProtocol';

const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u;
const commandStates = new WeakMap<DocxWorkerCommandEngine, DocxWorkerCommandState>();

export function registerCommandAnchorState(engine: DocxWorkerCommandEngine, state: DocxWorkerCommandState): void {
  commandStates.set(engine, state);
}

export function readCommandStickyPosition(engine: DocxWorkerCommandEngine, at: YrsLoc): YrsStickyPosition {
  const sticky = engine.encodeStickyPosition(at);
  commandStates.get(engine)?.stickyPositions.set(stickyPositionKey(sticky.story, sticky.encoded), {
    story: sticky.story, encoded: sticky.encoded.slice(),
  });
  return sticky;
}

export function stickyPositionKey(story: string, bytes: Uint8Array): string {
  return `${story}\0${Array.from(bytes).join(',')}`;
}

function position(value: unknown): value is DocxCommandPosition {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
    Object.keys(value).some((key) => !['story', 'paraId', 'offset', 'sticky'].includes(key))) return false;
  const at = value as DocxCommandPosition;
  return typeof at.story === 'string' && at.story.length > 0 &&
    typeof at.paraId === 'string' && at.paraId.length > 0 &&
    !LONE_SURROGATE.test(at.story) && !LONE_SURROGATE.test(at.paraId) &&
    Number.isSafeInteger(at.offset) && at.offset >= 0 && at.offset <= 0xffffffff &&
    (at.sticky === undefined || (at.sticky instanceof Uint8Array && at.sticky.length > 0));
}

export function commandSelectionRange(
  engine: Pick<DocxWorkerCommandEngine, 'geometryReader'>,
  selected: DocxCommandSelection,
  onInteriorCaret?: (length: number) => void
): YrsStoryRange | null {
  if (!selected || typeof selected !== 'object' || Array.isArray(selected) ||
    Object.keys(selected).some((key) => !['anchor', 'focus'].includes(key)) ||
    !position(selected.anchor) || !position(selected.focus) ||
    selected.anchor.story !== selected.focus.story) return null;
  const { anchor, focus } = selected;
  if (!engine.geometryReader.hasStory(anchor.story)) return null;
  if ([anchor, focus].some((at) => engine.geometryReader.paragraphIdCount(at.story, at.paraId) !== 1)) return null;
  if (anchor.paraId !== focus.paraId) {
    const paragraphs = engine.geometryReader.paragraphSpans(anchor.story);
    const indices = [anchor, focus].map((at) => paragraphs.findIndex(({ paraId }) => paraId === at.paraId));
    if (indices.some((index) => index < 0)) return null;
    for (const paragraph of paragraphs.slice(Math.min(...indices), Math.max(...indices) + 1)) {
      if (engine.geometryReader.paragraphIdCount(anchor.story, paragraph.paraId) !== 1) return null;
    }
  }
  let caretSpan: YrsParagraphSpan | undefined;
  const offsets = [anchor, focus].map((at) => {
    const span = caretSpan ?? engine.geometryReader.locateParagraph(at.story, at.paraId);
    const length = span.end - span.start;
    if (!caretSpan && onInteriorCaret && anchor.paraId === focus.paraId && anchor.offset === focus.offset &&
      anchor.offset > 0 && anchor.offset < length) {
      caretSpan = span;
      onInteriorCaret(length);
    }
    return at.offset <= length ? span.start + at.offset : -1;
  });
  if (offsets.some((offset) => offset < 0)) return null;
  const [start, end] = offsets[0]! <= offsets[1]! ? [anchor, focus] : [focus, anchor];
  return {
    story: start.story,
    start: { paraId: start.paraId, offset: start.offset },
    end: { paraId: end.paraId, offset: end.offset },
  };
}

function rangeKey(anchor: Uint8Array, focus: Uint8Array, story: string): string {
  return `${stickyPositionKey(story, anchor)}\0${focus}`;
}

export function keptRange(state: DocxWorkerCommandState, { anchor, focus }: DocxCommandSelection): DocxKeptRange | undefined {
  return anchor.sticky && focus.sticky ? state.ranges?.get(rangeKey(anchor.sticky, focus.sticky, anchor.story)) : undefined;
}

export function endEmptied(state: DocxWorkerCommandState): void {
  const { anchor, focus } = state.selection ?? {};
  if (anchor?.sticky && focus?.sticky && keptRange(state, { anchor, focus })?.emptied) state.ranges!.delete(rangeKey(anchor.sticky, focus.sticky, anchor.story));
}

/** Two places read one by one are a range of their own, whatever was selected from the one to the other before. */
export function readCommandStickyRange(engine: DocxWorkerCommandEngine, start: YrsStickyPosition, end: YrsStickyPosition): void {
  const state = commandStates.get(engine);
  const selected = state?.selection;
  for (const [anchor, focus] of [[start, end], [end, start]] as const) {
    const key = rangeKey(anchor.encoded, focus.encoded, anchor.story);
    if (!selected?.anchor.sticky || !selected.focus.sticky || key !== rangeKey(selected.anchor.sticky, selected.focus.sticky, selected.anchor.story)) state?.ranges?.delete(key);
  }
}

export function readCommandSelection(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  selected = state.selection,
  requireSticky = false,
  onInteriorCaret?: (length: number) => void,
  afterSeq = Infinity
): ResolvedDocxCommandSelection {
  if (!selected || typeof selected !== 'object' || Array.isArray(selected) ||
    Object.keys(selected).some((key) => !['anchor', 'focus'].includes(key)) ||
    !position(selected.anchor) || !position(selected.focus) ||
    selected.anchor.story !== selected.focus.story) return { ok: false, reason: 'invalid-selection' };
  const issue = (at: DocxCommandPosition): YrsStickyPosition | null => {
    const issued = at.sticky && state.stickyPositions.get(stickyPositionKey(at.story, at.sticky));
    return issued && issued.story === at.story && engine.geometryReader.hasStory(issued.story) ? issued : null;
  };
  const resolve = (at: DocxCommandPosition, standing?: YrsLoc): DocxCommandPosition | null => {
    if (!at.sticky) return requireSticky ? null : { ...at };
    const issued = issue(at);
    const resolved = issued && (standing ?? engine.resolveStickyPosition(issued));
    return resolved && resolved.story === at.story ? { ...resolved, sticky: at.sticky.slice() } : null;
  };
  const found = keptRange(state, selected);
  const kept = found?.emptied && afterSeq < found.seq ? undefined : found;
  const [start, end] = [issue(selected.anchor), issue(selected.focus)];
  const now = kept?.since !== undefined && start && end ? keptSelection(engine, { anchor: start, head: end, since: kept.since }) : null;
  const emptied = !!kept?.emptied || (!!now?.emptied && !kept?.choice?.own);
  const made = emptied && kept?.choice && engine.resolveStickyPosition({ story: selected.focus.story, encoded: kept.choice.focus });
  const focus = resolve(selected.focus, made || (emptied ? undefined : now?.head));
  const anchor = emptied ? focus && { ...focus } : resolve(selected.anchor, now?.anchor);
  if (!anchor || !focus) return { ok: false, reason: 'stale-anchor' };
  const selection = { anchor, focus };
  const range = commandSelectionRange(engine, selection, onInteriorCaret);
  return range ? { ok: true, selection, range, ...(emptied ? { emptied } : {}), ...(now?.cut ? { cut: true } : {}), ...(kept ? { kept } : {}) }
    : { ok: false, reason: 'invalid-selection' };
}

/** The range a selection covers in the current document; positions carrying an issued sticky follow later edits. */
export function currentSelectionRange(engine: DocxWorkerCommandEngine, selected: DocxCommandSelection): YrsStoryRange | null {
  const state = commandStates.get(engine);
  if (!state) return commandSelectionRange(engine, selected);
  const read = readCommandSelection(engine, state, selected);
  return read.ok ? read.range : null;
}

export function mintCommandSelection(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  selected: DocxCommandSelection,
  kept?: DocxKeptRange
): DocxCommandSelection {
  const ends = keepSelection(engine, selected.anchor, selected.focus);
  const mint = (at: YrsLoc, sticky: YrsStickyPosition): DocxCommandPosition => {
    state.stickyPositions.set(stickyPositionKey(at.story, sticky.encoded), {
      story: at.story, encoded: sticky.encoded.slice(),
    });
    return { story: at.story, paraId: at.paraId, offset: at.offset, sticky: sticky.encoded.slice() };
  };
  const minted = { anchor: mint(selected.anchor, ends.anchor), focus: mint(selected.focus, ends.head) };
  const key = rangeKey(ends.anchor.encoded, ends.head.encoded, selected.anchor.story);
  if (kept?.emptied) (state.ranges ??= new Map()).set(key, kept);
  else if (ends.since === undefined) state.ranges?.delete(key);
  else (state.ranges ??= new Map()).set(key, kept ? { ...kept } : { since: ends.since, choice: { focus: ends.head.encoded } });
  return minted;
}

export function resolveCommandSelection(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  command: DocxCommandEnvelope,
  context: DocxCommandApplyContext,
  onInteriorCaret?: (length: number) => void
): ResolvedDocxCommandSelection {
  if (!command.basis || !Number.isSafeInteger(command.basis.epoch) || command.basis.epoch < 0 ||
    !Number.isSafeInteger(command.basis.version) || command.basis.version < 0 ||
    command.basis.epoch !== context.basis.epoch || command.basis.version !== context.basis.version ||
    command.basis.version > context.currentVersion) return { ok: false, reason: 'stale-anchor' };
  const stale = command.basis.version !== context.currentVersion;
  if (stale && command.expectVersion) return { ok: false, reason: 'stale-version' };
  if (!command.payload || typeof command.payload !== 'object' || Array.isArray(command.payload)) {
    return { ok: false, reason: 'invalid-payload' };
  }
  const payload = command.payload as { selection?: DocxCommandSelection };
  const dependent = payload.selection === undefined && command.afterSeq !== undefined;
  const merges = state.remoteMerges;
  const behindMerges = merges?.to === context.currentVersion && merges.from <= command.basis.version;
  if (stale && payload.selection === undefined && !dependent && !behindMerges) return { ok: false, reason: 'stale-anchor' };
  if (dependent && (!Number.isSafeInteger(command.afterSeq) || command.afterSeq! <= 0 ||
    command.afterSeq! >= command.seq || !context.predecessorSelection)) {
    return { ok: false, reason: 'stale-anchor' };
  }
  const selected = payload.selection !== undefined ? payload.selection : dependent ? context.predecessorSelection : state.selection;
  return readCommandSelection(engine, state, selected, stale && !dependent, onInteriorCaret, dependent ? command.afterSeq : undefined);
}
