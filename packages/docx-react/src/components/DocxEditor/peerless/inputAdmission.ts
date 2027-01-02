import { docxInputText } from '../../../../../../shared/docxText';
import type { CommandTicket, PresentationStatus, SubmitOptions, TicketOutcome } from '../../../../../../shared/office-session/commands/types';
import type {
  DocxCommandSelection,
  DocxCommandPayloads,
  DocxWorkerEditSession,
} from '@betteroffice/docx/worker';
import type { DocxClipboardFragment, DocxClipboardSlice, YrsAuthor } from '@betteroffice/docx/yrs';
import type { PeerlessEchoIntent, PeerlessEchoPainter } from './echoPainter';
import { hasImplicitVerticalGoal, type PeerlessInputIntent, type PeerlessProposalIntent, type PeerlessRevisionIntent, type PeerlessTextIntent } from './inputEvents';
import type { PeerlessViewStore } from './viewStore';
import { notifySelectionActivity } from '../../../plugins/selectionIdentity';
import { caretGoalX } from '../overlays/caretBar';

/** @internal */
export const DOCX_ECHO_MAX_UNACKED_INTENTS = 256;

/** @internal Formatting operations that resolve from the causal predecessor selection. */
export type PeerlessFormattingIntent = {
  [K in 'toggleMark' | 'formatRange' | 'clearFormatting' | 'setParagraphAttrs' | 'applyParagraphStyle' | 'formatSelection' | 'toggleStrike' | 'toggleList' | 'changeIndent']:
    { kind: K; payload: Omit<DocxCommandPayloads[K], 'selection'> };
}['toggleMark' | 'formatRange' | 'clearFormatting' | 'setParagraphAttrs' | 'applyParagraphStyle' | 'formatSelection' | 'toggleStrike' | 'toggleList' | 'changeIndent'];

/** @internal Original-intent accounting happens before the shared coalescing hook. */
export interface PeerlessAdmissionSnapshot {
  readOnly: boolean;
  tail: CommandTicket | undefined;
  originalUnackedIntents: number;
  pendingInputs: number;
  echoEnabled: boolean;
  echoDisabledReason: 'context-cap' | 'intent-cap' | 'fence' | 'unsupported-shaping' | null;
  compositionSlot: number | null;
  heldIntents: number;
}

/** @internal Composition targets are worker snapshots or predecessor tickets. */
export type PeerlessAdmissionTarget =
  | { kind: 'predecessor'; ticket: CommandTicket; suggesting?: YrsAuthor }
  | { kind: 'worker-selection'; snapshot: ReturnType<PeerlessViewStore['getSnapshot']>; suggesting?: YrsAuthor };

/** @internal */
export interface PeerlessQueuedCut {
  isCurrent(): boolean;
  /** Deletes what the clipboard has taken: `slice`. */
  deleteSelection(selection: DocxCommandSelection, slice?: DocxClipboardSlice): Promise<boolean>;
}

/** @internal A paste slot reserved in input order while async clipboard content is decoded. */
export interface PeerlessQueuedPaste {
  isCurrent(): boolean;
  pasteFragment(fragment: DocxClipboardFragment, onRefused: () => void): PeerlessAdmissionResult;
}

/** @internal */
export interface PeerlessDeferredPasteOptions {
  inputTime?: number;
  isCurrent(): boolean;
  resolve(queuedPaste: PeerlessQueuedPaste): Promise<readonly PeerlessTextIntent[]>;
}

/** @internal */
export interface PeerlessAdmissionOptions extends Omit<SubmitOptions<PeerlessEchoIntent>, 'after' | 'echo'> {
  source?: 'typing' | 'paste' | 'formatting' | 'selection' | 'composition';
  tabDirection?: 'forward' | 'backward';
  /** A cut at its place in the input order. With nothing selected Shift+Delete deletes forward, and a cut that is `onlySelected` does nothing. */
  shiftDelete?: { isCurrent(): boolean; cut(queuedCut: PeerlessQueuedCut): Promise<void>; onlySelected?: true };
  onSubmitted?(ticket: CommandTicket): void;
  hostProposal?: boolean;
}

/** @internal Held intents remain admitted and `released` settles with their admission when the composition ends; cap overflow only suppresses their echo. */
export type PeerlessAdmissionResult =
  | { status: 'submitted'; ticket: CommandTicket; echoEnabled: boolean }
  | { status: 'held'; slot: number; echoEnabled: false; released: Promise<PeerlessAdmissionResult> }
  | { status: 'ignored'; reason: 'read-only' | 'empty-composition';
    /** The step that removes what a cancelled composition typed. */
    removal?: CommandTicket };

/** @internal */
export interface PeerlessInputAdmission {
  session: DocxWorkerEditSession<PeerlessEchoIntent>;
  viewStore: PeerlessViewStore;
  echoPainter: PeerlessEchoPainter;
  getSnapshot(): PeerlessAdmissionSnapshot;
  whenCompositionSettled?(): Promise<void>;
  setReadOnly(readOnly: boolean): CommandTicket;
  setSuggesting?(author: string | null): void;
  subscribeReadOnly(listener: () => void): () => void;
  /** `inputTime` is when the composition started; every step of it is stamped with it, so it undoes as one edit. */
  reserveComposition(inputTime?: number): { slot: number; target: PeerlessAdmissionTarget };
  /**
   * Types the composition's text into the document as it is composed: the first step at the reserved target, each
   * later one over the text the step before it typed. Undefined when the document already shows `text`.
   */
  composeText(slot: number, text: string, inputTime?: number): PeerlessAdmissionResult | undefined;
  /** Ends the composition with `commit`'s text in the document, or with none for a cancelled composition. */
  settleComposition(
    slot: number,
    commit: { text: string; target: PeerlessAdmissionTarget } | null,
    inputTime?: number
  ): PeerlessAdmissionResult;
  dispose(): void;
}

/** @internal */
export interface PeerlessInputAdmissionOptions {
  session: DocxWorkerEditSession<PeerlessEchoIntent>;
  viewStore: PeerlessViewStore;
  echoPainter: PeerlessEchoPainter;
  onDeferredPasteChoice?(ack: Promise<unknown>): void;
  /**
   * The page input is meant for: another number once a restart of the worker left something out, and below 0 until the page without it
   * is shown. Input for a page that is gone would land where nobody pointed, so it is not sent.
   */
  page?(): number;
  /** Told of input that was never sent; `gone` when its page is. */
  onUnsent?(command: { kind: string; payload: object }, gone: boolean): void;
}

export async function flushAdmittedInput(binding: {
  admission?: PeerlessInputAdmission;
  session: Pick<DocxWorkerEditSession<PeerlessEchoIntent>, 'flush'>;
}): Promise<void> {
  await binding.admission?.whenCompositionSettled?.();
  await binding.admission?.getSnapshot?.().tail?.ack;
  await binding.session.flush();
}

/** @internal */
export function createInputAdmission(_options: PeerlessInputAdmissionOptions): PeerlessInputAdmission {
  const { session, viewStore, echoPainter } = _options;
  const pending = new Map<CommandTicket, number>();
  const prefixes = new WeakMap<CommandTicket, Promise<boolean>>();
  const reviewDependencies = new WeakMap<CommandTicket, CommandTicket | undefined>();
  /** What each admitted decision on a tracked change was asked for. */
  const decisions = new WeakMap<CommandTicket, PeerlessRevisionIntent['payload']>();
  /** What waits for the answer to a decision, and what was admitted behind it. */
  const waiting = new WeakSet<CommandTicket>();
  const deferred = new WeakMap<CommandTicket, Promise<{ ticket?: CommandTicket; blocked?: boolean }>>();
  const cancellations = new Set<() => void>();
  const held: Array<{ run(): PeerlessAdmissionResult; release(result: PeerlessAdmissionResult): void; drop(error: Error): void }> = [];
  let tail: CommandTicket | undefined;
  let originalUnackedIntents = 0;
  let pendingInputs = 0;
  let echoDisabledReason: PeerlessAdmissionSnapshot['echoDisabledReason'] = null;
  let echoFence: {
    ticket?: CommandTicket;
    outcome?: TicketOutcome;
    aborted?: boolean;
    tickets: Array<{ ticket?: CommandTicket; outcome?: TicketOutcome; settled?: boolean; dropped?: boolean }>;
  } | undefined;
  let attachingEcho = false;
  let compositionSlot: number | null = null;
  /** The text the composition's steps have typed into the document, and the last step's ticket. */
  let composed: { target: PeerlessAdmissionTarget; page: number; text: string; ticket?: CommandTicket; startTime?: number;
    failed?: CommandTicket; modeRemoval?: CommandTicket } | null = null;
  let nextSlot = 0;
  let nextTicket = 0;
  let disposed = false;
  const disposedError = () => Object.assign(new Error('Input admission is disposed'), { code: 'disposed' });
  const compositionWaiters = new Set<{ resolve(): void; reject(error: Error): void }>();
  let verticalGoal: number | undefined;
  let suggesting: string | null = null;
  const stamped = new WeakSet<AdmissionIntent>();
  let requestedReadOnly: boolean | undefined;
  let modeBarrier: CommandTicket | undefined;
  const modeListeners = new Set<() => void>();

  const disableEcho = (reason: NonNullable<PeerlessAdmissionSnapshot['echoDisabledReason']>) => {
    if (echoDisabledReason === reason) return;
    echoDisabledReason = reason;
    echoPainter.disable(reason);
  };
  // Text sent without echo is not in the painter's draft. Later text echoes only on a context that
  // covers it, or the echo would leave it out until the engine frame. Text that does not apply
  // leaves nothing to cover.
  const unechoed = new Map<CommandTicket, number | undefined>();
  const markUnechoed = (ticket: CommandTicket) => {
    unechoed.set(ticket, ticket.seq);
    void ticket.ack.then((outcome) => {
      if (!unechoed.has(ticket)) return;
      if (outcome.status === 'applied' && outcome.seq !== undefined) unechoed.set(ticket, outcome.seq);
      else unechoed.delete(ticket);
    }, () => { unechoed.delete(ticket); });
  };
  const coversUnechoed = () => {
    const through = echoPainter.contextThroughSeq;
    for (const [ticket, known] of unechoed) {
      const seq = ticket.seq ?? known;
      if (seq === undefined || through === undefined || seq > through) return false;
      unechoed.delete(ticket);
    }
    return true;
  };
  const count = () => {
    originalUnackedIntents += 1;
    if (originalUnackedIntents > DOCX_ECHO_MAX_UNACKED_INTENTS) disableEcho('intent-cap');
  };
  const resetIdle = () => {
    if (originalUnackedIntents !== 0) return;
    if (tail !== modeBarrier) tail = undefined;
    if (compositionSlot === null && (echoDisabledReason !== 'fence' || echoFence?.ticket?.seq === undefined ||
      echoFence?.outcome?.status !== 'applied')) {
      echoDisabledReason = null;
      abortEchoFence(echoFence, echoFence?.outcome?.status === 'applied');
    }
  };
  const releaseCount = (count = 1) => {
    originalUnackedIntents -= count;
    resetIdle();
    notifySelectionActivity(session);
  };
  const pageNow = () => _options.page?.() ?? 0;
  const isGone = (page: number) => page < 0 || page !== pageNow();
  const isLeftOut = ({ status, reason }: TicketOutcome) => status === 'cancelled' && reason === 'left-out';
  const leftOutTickets = new WeakSet<CommandTicket>();
  const leftOut = (): CommandTicket => {
    const ticket: CommandTicket = { id: --nextTicket, seq: undefined, ack: Promise.resolve({ status: 'cancelled', reason: 'left-out' }),
      presented: Promise.resolve('dropped') };
    leftOutTickets.add(ticket);
    return ticket;
  };
  /** Tells of a command whose ticket ends before it was sent. */
  const watchUnsent = (ticket: CommandTicket, command: () => { kind: string; payload: object }) => {
    void ticket.ack.then((outcome) => {
      if (outcome.status === 'cancelled' && ticket.seq === undefined) _options.onUnsent?.(command(), isLeftOut(outcome));
    }, () => {});
  };
  const readOnly = () => requestedReadOnly ?? viewStore.getSnapshot().editState?.readOnly ?? session.state.editState?.readOnly ?? false;
  const workerSelection = () => latestSelection(session, viewStore);
  const latestEditState = () => (session.state.throughSeq >= viewStore.getSnapshot().throughSeq ? session.state.editState : undefined) ??
    viewStore.getSnapshot().editState;
  const documentVersion = () => latestEditState()?.documentVersion ?? viewStore.getSnapshot().editState?.documentVersion ?? '';
  /** Settles behind `after`: what waits for the last command waits for those before it. */
  const refusal = (reason: string, after?: CommandTicket): CommandTicket => {
    const refused = (): TicketOutcome => ({ status: 'refused', reason });
    return { id: --nextTicket, seq: undefined, ack: after ? after.ack.then(refused, refused) : Promise.resolve(refused()), presented: Promise.resolve('dropped') };
  };
  /** Cuts whose words the clipboard did not take, and what stood right behind them and left the words selected. */
  const refusedCuts = new WeakSet<CommandTicket>();
  /** Puts the caret behind words that are still chosen once `predecessor` is done. */
  const closeBehindCut = async (predecessor: CommandTicket | undefined) => {
    await predecessor?.ack.catch(() => undefined);
    const selection = workerSelection();
    return disposed || !selection || isCollapsed(selection) ? predecessor
      : session.submit('navigate', { unit: 'character', direction: 'forward', extend: false }, { after: dependencyOf(predecessor), fence: true });
  };
  const dependencyOf = (ticket: CommandTicket | undefined) => ticket && reviewDependencies.has(ticket) ? reviewDependencies.get(ticket) : ticket;
  const track = (ticket: CommandTicket, review = false, recover = false) => {
    const prefix = tail && !recover ? prefixes.get(tail) ?? Promise.resolve(true) : Promise.resolve(true);
    prefixes.set(ticket, Promise.all([prefix, ticket.ack]).then(([ok, outcome]) =>
      ok && (review || isLeftOut(outcome) || (outcome.status !== 'refused' && outcome.status !== 'cancelled')), () => false));
    tail = ticket;
    pending.set(ticket, 1);
    const settle = (outcome?: TicketOutcome) => {
      if (disposed) return;
      if (echoFence?.ticket === ticket) echoFence.outcome = outcome ?? { status: 'cancelled', reason: 'failed' };
      const count = pending.get(ticket) ?? 0;
      pending.delete(ticket);
      releaseCount(count);
    };
    void ticket.ack.then(settle, () => settle());
  };
  const geometryGoal = (predecessor: CommandTicket | undefined, direction: 'up' | 'down'): Promise<number> => new Promise((resolve, reject) => {
    let unsubscribe = () => {};
    const finish = () => {
      unsubscribe();
      cancellations.delete(cancel);
    };
    const cancel = () => { finish(); reject(disposedError()); };
    const check = () => {
      const snapshot = viewStore.getSnapshot();
      const geometry = snapshot.geometry;
      const throughSeq = Math.max(predecessor?.seq ?? 0, snapshot.throughSeq, session.state.throughSeq);
      if (!geometry || geometry.coversThroughSeq < throughSeq) return;
      const rect = direction === 'down' ? geometry.selectionRects.at(-1) : geometry.selectionRects[0];
      const focus = geometry.caret ?? geometry.selectionFocus;
      const goalX = focus ? verticalGoal ?? caretGoalX(focus)
        : rect ? rect.x + (direction === 'down' ? rect.width : 0)
          : verticalGoal ?? geometry.pages[0]?.bounds.x ?? 0;
      finish();
      resolve(goalX);
    };
    cancellations.add(cancel);
    unsubscribe = viewStore.subscribe(check);
    check();
  });
  const abortEchoFence = (barrier: typeof echoFence, includeFence = false) => {
    if (!barrier || barrier.aborted) return;
    barrier.aborted = true;
    if (includeFence && barrier.ticket && (!barrier.outcome || barrier.outcome.status === 'applied')) {
      markUnechoed(barrier.ticket);
    }
    for (const entry of barrier.tickets) {
      if (entry.ticket && !entry.dropped && (!entry.outcome || entry.outcome.status === 'applied')) {
        markUnechoed(entry.ticket);
      }
    }
    if (echoFence === barrier) echoFence = undefined;
  };
  const defer = (
    after: CommandTicket | undefined,
    waitForSelection: boolean,
    send: (predecessor: CommandTicket | undefined, goalX?: number) => CommandTicket | { passthrough: CommandTicket | undefined } | undefined | Promise<CommandTicket | { passthrough: CommandTicket | undefined } | undefined>,
    verticalDirection?: 'up' | 'down',
    barrier = false,
    recover?: () => CommandTicket | undefined
  ): CommandTicket => {
    let backing: CommandTicket | undefined;
    let resolveAck!: (outcome: TicketOutcome) => void;
    let rejectAck!: (error: unknown) => void;
    let resolvePresented!: (status: PresentationStatus) => void;
    let resolveReady!: (value: { ticket?: CommandTicket; blocked?: boolean }) => void;
    const ticket: CommandTicket = {
      id: --nextTicket,
      get seq() { return backing?.seq; },
      ack: new Promise((resolve, reject) => { resolveAck = resolve; rejectAck = reject; }),
      presented: new Promise((resolve) => { resolvePresented = resolve; }),
    };
    const ready = new Promise<{ ticket?: CommandTicket; blocked?: boolean }>((resolve) => { resolveReady = resolve; });
    deferred.set(ticket, ready);
    if (after && waiting.has(after)) waiting.add(ticket);
    const cancel = (reason = 'disposed') => {
      resolveAck({ status: 'cancelled', reason });
      resolvePresented('dropped');
      resolveReady({ blocked: true });
    };
    cancellations.add(cancel);
    const dependency = after ? deferred.get(after) ?? Promise.resolve({ ticket: after }) : Promise.resolve({});
    void dependency.then(async (value: { ticket?: CommandTicket; blocked?: boolean }) => {
      if (disposed) return cancel();
      // Whether what waited behind it is still sent hangs on its own page.
      if (value.ticket && leftOutTickets.has(value.ticket)) value = {};
      let failed = value.blocked && !barrier;
      if (waitForSelection && value.ticket && !failed) {
        const ok = after && prefixes.has(after) ? await prefixes.get(after)! :
          await value.ticket.ack.then((outcome) => outcome.status !== 'refused' && outcome.status !== 'cancelled');
        if (disposed) return cancel();
        failed = !ok;
      }
      if (failed && !recover) return cancel('dependency-refused');
      const goalX = verticalDirection ? await geometryGoal(value.ticket, verticalDirection) : undefined;
      if (disposed) return cancel();
      const sent = failed ? recover!() : send(value.ticket, goalX);
      const resolved = sent instanceof Promise ? await sent : sent;
      if (disposed) return cancel();
      if (resolved && 'passthrough' in resolved) {
        resolveReady({ ticket: resolved.passthrough });
        resolveAck({ status: 'noop' });
        resolvePresented('dropped');
      } else {
        backing = resolved;
        resolveReady({ ticket: backing });
        if (backing) {
          void backing.ack.then(resolveAck, rejectAck);
          void backing.presented.then(resolvePresented, () => resolvePresented('dropped'));
        } else {
          resolveAck({ status: 'noop' });
          resolvePresented('dropped');
        }
      }
    }).catch((error: unknown) => {
      rejectAck(error);
      resolvePresented('dropped');
      resolveReady({ blocked: true });
    }).finally(() => { cancellations.delete(cancel); });
    return ticket;
  };
  const submit = (
    intent: AdmissionIntent,
    options: PeerlessAdmissionOptions = {},
    counted = false,
    target?: PeerlessAdmissionTarget,
    deletionExtension = false,
    outdated = false,
    page = pageNow()
  ): PeerlessAdmissionResult => {
    if (disposed) throw disposedError();
    const environment = intent.kind === 'setRenderEnvironment' || intent.kind === 'setFontEnvironment';
    const { source, tabDirection, shiftDelete, onSubmitted, hostProposal, ...metadata } = options;
    const granted = isProposal(intent) && hostProposal === true;
    if (readOnly() && !environment && (!isSelection(intent) || deletionExtension) && !granted) {
      if (counted) releaseCount();
      return { status: 'ignored', reason: 'read-only' };
    }
    if (!isText(intent) || tabDirection !== undefined || source === 'paste' || source === 'composition') viewStore.setProvisionalCaret(null);
    if (isProposal(intent)) {
      const { hostProposal: _grant, ...payload } = intent.payload;
      intent = { ...intent, payload: granted ? { ...payload, hostProposal: true } : payload } as AdmissionIntent;
    }
    const authored = SUGGESTED[intent.kind] && (intent.kind !== 'navigateCell' || intent.payload.createLastRow === true);
    if (authored && !stamped.has(intent)) {
      const author = target ? target.suggesting : suggesting === null ? undefined : { name: suggesting, date: new Date().toISOString() };
      intent = { ...intent, payload: { ...intent.payload, ...(authored && author ? { suggesting: author } : {}) } } as AdmissionIntent;
      stamped.add(intent);
    }
    let barrier: typeof echoFence;
    let echoTicket: { ticket?: CommandTicket; outcome?: TicketOutcome; settled?: boolean; dropped?: boolean } | undefined;
    try {
      if (!counted) count();
      if (!counted && !environment) notifySelectionActivity(session);
      const captured = target?.kind === 'worker-selection' ? target.snapshot.workerSelection
        : 'selection' in intent.payload ? intent.payload.selection : undefined;
      // A place in numbers holds for the version it was read at, and the decision changes that.
      if (tail && waiting.has(tail) && captured && !(captured.anchor?.sticky && captured.focus?.sticky) && !('found' in intent.payload && intent.payload.found)) outdated = true;
      if (compositionSlot !== null && !target) {
        let release!: (result: PeerlessAdmissionResult) => void;
        let drop!: (error: Error) => void;
        const released = new Promise<PeerlessAdmissionResult>((resolve, reject) => { release = resolve; drop = reject; });
        released.catch(() => {});
        held.push({ run: () => submit(intent, options, true, undefined, deletionExtension, outdated, page), release, drop });
        return { status: 'held', slot: compositionSlot, echoEnabled: false, released };
      }
      const fence = tabDirection !== undefined || 'suggesting' in intent.payload || metadata.fence || isSelection(intent) || !isText(intent) ||
        intent.kind === 'paragraphBreak' || intent.kind === 'lineBreak' || intent.kind === 'replaceSelection' ||
        source === 'paste' || source === 'composition';
      const fenceEcho = fence || shiftDelete !== undefined;
      if (fenceEcho) {
        abortEchoFence(echoFence, true);
        echoFence = source === 'composition' ? undefined : { tickets: [] };
        if (echoDisabledReason !== 'intent-cap') disableEcho('fence');
      }
      barrier = echoFence;
      if (!fenceEcho && echoDisabledReason === 'fence' && barrier) {
        echoTicket = {};
        barrier.tickets.push(echoTicket);
      }
      const after = target?.kind === 'predecessor' ? target.ticket : tail;
      const preview = !echoDisabledReason && isText(intent) && coversUnechoed() ? echoPainter.preview(intent) : undefined;
      const echo = preview ? { ...preview, originalIntentCount: 1 } : undefined;
      const vertical = intent.kind === 'navigate' && (intent.payload.direction === 'up' || intent.payload.direction === 'down')
        ? intent.payload.direction : undefined;
      const send = (predecessor: CommandTicket | undefined, goalX?: number,
        { recoverTab = false, cutSelection, taken = false }: { recoverTab?: boolean; cutSelection?: DocxCommandSelection; taken?: boolean } = {}) => {
        if (!environment && isGone(page)) return leftOut();
        const selection = workerSelection();
        if (tabDirection && latestEditState()?.tableContext) {
          const suggesting = 'suggesting' in intent.payload ? intent.payload.suggesting : undefined;
          const createLastRow = tabDirection === 'forward' && !readOnly();
          intent = { kind: 'navigateCell', payload: {
            direction: tabDirection, extend: false, createLastRow,
            ...(createLastRow && suggesting ? { suggesting } : {}),
          } };
        } else if (recoverTab && tabDirection === 'backward') return;
        else if (tabDirection && !recoverTab) {
          const toolbar = latestEditState()?.toolbar;
          const numPr = toolbar?.paragraphProperties.numPr as { numId?: number; ilvl?: number } | null | undefined;
          if (selection && (!isCollapsed(selection) || selection.focus.offset === 0) &&
            (toolbar?.paraId === selection.focus.paraId || toolbar?.paraId === selection.anchor.paraId) && numPr?.numId && numPr.numId > 0) {
            if (tabDirection === 'backward' && isCollapsed(selection) && (numPr.ilvl ?? 0) === 0) return;
            const suggesting = 'suggesting' in intent.payload ? intent.payload.suggesting : undefined;
            intent = { kind: 'changeIndent', payload: {
              direction: tabDirection === 'backward' ? 'decrease' : 'increase',
              ...(tabDirection === 'backward' ? { preserveNumbering: true } : {}),
              ...(suggesting ? { suggesting } : {}),
            } };
          } else if (tabDirection === 'backward') return;
        }
        if (deletionExtension && !isCollapsed(selection)) return predecessor;
        if (cutSelection) {
          const suggesting = 'suggesting' in intent.payload ? intent.payload.suggesting : undefined;
          intent = { kind: 'replaceSelection', payload: { text: '', cut: true, selection: cutSelection, ...(suggesting ? { suggesting } : {}) } };
        }
        if (intent.kind === 'navigate' && 'goalX' in intent.payload) {
          verticalGoal = hasImplicitVerticalGoal(intent) ? goalX : intent.payload.goalX;
          goalX = verticalGoal;
        } else verticalGoal = undefined;
        const revisionId = isRevision(intent) ? intent.payload.revisionId ?? latestEditState()?.currentRevisionId : undefined;
        if (isRevision(intent) && !revisionId) {
          const refused = refusal('revision-required');
          reviewDependencies.set(refused, dependencyOf(predecessor));
          return refused;
        }
        const payload = intent.kind === 'formatRange'
          ? { ...intent.payload, selection: requireSelection(selection) }
          : isRevision(intent) ? { revisionId: revisionId ?? '', expectVersion: intent.payload.expectVersion ?? documentVersion() }
          : vertical && intent.kind === 'navigate' && goalX !== undefined
            ? { ...intent.payload, goalX }
            : target?.kind === 'worker-selection' && target.snapshot.workerSelection && isText(intent)
              ? { ...intent.payload, selection: target.snapshot.workerSelection } : intent.payload;
        const commandFence = !!fence || cutSelection !== undefined;
        const ticket = session.submit(intent.kind, payload, {
          ...metadata, after: taken ? predecessor : dependencyOf(predecessor), fence: commandFence,
          coalesceKey: commandFence ? undefined : metadata.coalesceKey ?? intent.kind,
          echo,
        });
        if (echoTicket) {
          echoTicket.ticket = ticket;
          if (barrier?.aborted) markUnechoed(ticket);
        }
        if (isRevision(intent)) reviewDependencies.set(ticket, dependencyOf(predecessor));
        if (onSubmitted) {
          try { onSubmitted(ticket); } catch (error) { console.error('[DocxEditor] submission observer failed', error); }
        }
        return ticket;
      };
      // Words that the clipboard did not take stay: what would replace them goes behind them, and no deletion without a cut takes them.
      const sendBehindRefusedCut = (predecessor: CommandTicket | undefined, goalX?: number) => {
        if (REPLACES_SELECTION.has(intent.kind)) return closeBehindCut(predecessor).then((behind) => disposed ? undefined : send(behind, goalX));
        const deletes = intent.kind === 'deleteBackward' || intent.kind === 'deleteForward';
        if (deletes || KEEPS_SELECTION.has(intent.kind) || CHANGES_A_THING.has(intent.kind) || intent.kind === 'extendSelection' ||
          ('extend' in intent.payload && intent.payload.extend)) refusedCuts.add(ticket);
        return deletes ? predecessor : send(predecessor, goalX);
      };
      const sendShiftDelete = shiftDelete && ((predecessor: CommandTicket | undefined) => {
        if (isGone(page)) return leftOut();
        const isCurrent = () => !disposed && !readOnly() && !isGone(page) && shiftDelete.isCurrent();
        if (!isCurrent()) return predecessor;
        const selection = workerSelection();
        const cells = latestEditState()?.tableContext?.hasMultiCellSelection;
        if (!cells && (!selection || isCollapsed(selection))) {
          return selection && !shiftDelete.onlySelected ? send(predecessor) : predecessor;
        }
        let deletion = predecessor, kept = !cells;
        return shiftDelete.cut({ isCurrent, async deleteSelection(selection) {
          if (!isCurrent()) return false;
          const ticket = send(predecessor, undefined, { cutSelection: selection });
          if (!ticket) return false;
          kept = false;
          const outcome = await ticket.ack;
          if (outcome.status === 'applied' || outcome.status === 'noop') deletion = ticket;
          return outcome.status === 'applied' && outcome.committed !== false;
        } }).then(() => {
          if (kept) refusedCuts.add(ticket);
          return deletion;
        });
      });
      // Both halves of a replacement leave together, so nobody's edit comes between them.
      const before = after && decisions.get(after);
      const otherHalf = isRevision(intent) && before?.revisionId !== undefined && intent.payload.revisionId !== undefined && intent.payload.expectVersion !== undefined &&
        before.expectVersion === intent.payload.expectVersion && before.revisionId !== intent.payload.revisionId;
      const waitForSelection = shiftDelete !== undefined || tabDirection !== undefined || intent.kind === 'formatRange' ||
        (isRevision(intent) && !otherHalf) || deletionExtension || vertical !== undefined;
      // The worker drops what works at the caret of an older version, and a refused decision would take what hangs on it along.
      const behindDecision = after !== undefined && decisions.has(after) && !waitForSelection && !captured && worksAtCaret(intent);
      const sendBehindDecision = async (decision: CommandTicket | undefined) => {
        const taken = await decision?.ack.then(({ status }) => status === 'applied', () => false);
        if (!taken) waiting.delete(ticket);
        return disposed ? undefined : send(decision, undefined, { taken });
      };
      const refused = outdated ? refusal('stale-anchor', after) : undefined;
      if (refused) deferred.set(refused, refused.ack.then(() => ({ blocked: true })));
      const ticket = refused ?? (sendShiftDelete || deletionExtension || vertical || behindDecision || (after && (waitForSelection || deferred.has(after))) ||
        (intent.kind === 'formatRange' && !workerSelection())
        ? defer(after, waitForSelection, sendShiftDelete ?? (behindDecision ? sendBehindDecision
          : (predecessor, goalX) => after && refusedCuts.has(after) ? sendBehindRefusedCut(predecessor, goalX) : send(predecessor, goalX)), vertical, false,
          tabDirection ? () => send(undefined, undefined, { recoverTab: true }) : undefined)
        : send(after) ?? defer(after, false, () => undefined));
      if (behindDecision) waiting.add(ticket);
      if (isRevision(intent)) decisions.set(ticket, intent.payload);
      if (fenceEcho && barrier) barrier.ticket = ticket;
      if (isText(intent) && !echo && !echoTicket && (!fenceEcho || source === 'composition')) markUnechoed(ticket);
      if (echoTicket) {
        const entry = echoTicket;
        const drop = () => { entry.dropped = true; };
        void ticket.ack.then((outcome) => {
          entry.outcome = outcome;
          if (outcome.status === 'refused' || outcome.status === 'cancelled') drop();
        }, drop);
      }
      // A composition gives its text back by itself.
      if (!environment && source !== 'composition') watchUnsent(ticket, () => intent);
      track(ticket, isRevision(intent) || CHANGES_A_THING.has(intent.kind), tabDirection !== undefined);
      if (!environment) {
        pendingInputs += 1;
        const done = () => {
          if (echoTicket) echoTicket.settled = true;
          if (!disposed) {
            pendingInputs -= 1;
            notifySelectionActivity(session);
          }
        };
        void ticket.ack.then(done, done);
      }
      return { status: 'submitted', ticket, echoEnabled: echo !== undefined };
    } catch (error) {
      const failed = barrier && echoTicket ? barrier.tickets.indexOf(echoTicket) : -1;
      if (failed >= 0) barrier?.tickets.splice(failed, 1);
      if (!counted) releaseCount();
      throw error;
    }
  };
  const deferPaste = (
    pasteOptions: PeerlessDeferredPasteOptions,
    counted = false,
    capturedSuggesting?: YrsAuthor | null,
    page = pageNow()
  ): PeerlessAdmissionResult => {
    if (disposed) throw disposedError();
    if (readOnly()) {
      if (counted) releaseCount();
      return { status: 'ignored', reason: 'read-only' };
    }
    viewStore.setProvisionalCaret(null);
    const author = capturedSuggesting !== undefined
      ? capturedSuggesting ?? undefined
      : suggesting === null ? undefined : { name: suggesting, date: new Date().toISOString() };
    try {
      if (!counted) count();
      if (!counted) notifySelectionActivity(session);
      if (compositionSlot !== null) {
        let release!: (result: PeerlessAdmissionResult) => void;
        let drop!: (error: Error) => void;
        const released = new Promise<PeerlessAdmissionResult>((resolve, reject) => { release = resolve; drop = reject; });
        released.catch(() => {});
        held.push({ run: () => deferPaste(pasteOptions, true, author ?? null, page), release, drop });
        return { status: 'held', slot: compositionSlot, echoEnabled: false, released };
      }
      abortEchoFence(echoFence, true);
      echoFence = { tickets: [] };
      if (echoDisabledReason !== 'intent-cap') disableEcho('fence');
      const barrier = echoFence;
      const after = tail;
      const metadata = pasteOptions.inputTime === undefined ? {} : { inputTime: pasteOptions.inputTime };
      let ticket!: CommandTicket;
      ticket = defer(after, false, async (predecessor) => {
        const isCurrent = () => !disposed && !readOnly() && !isGone(page) && pasteOptions.isCurrent();
        if (after && refusedCuts.has(after) && isCurrent()) predecessor = await closeBehindCut(predecessor);
        let submitted: CommandTicket | undefined;
        let used = false;
        const queuedPaste: PeerlessQueuedPaste = {
          isCurrent,
          pasteFragment(fragment, onRefused) {
            if (used) throw new Error('Queued paste slot was already used');
            used = true;
            if (!isCurrent()) return { status: 'ignored', reason: 'read-only' };
            verticalGoal = undefined;
            const payload = author ? { fragment, suggesting: author } : { fragment };
            const backing = session.submit('pasteFragment', payload, {
              ...metadata, after: dependencyOf(predecessor), fence: true,
            });
            submitted = backing;
            void backing.ack.then((outcome) => { if (isUntoldRefusal(outcome)) onRefused(); }, () => {});
            return { status: 'submitted', ticket, echoEnabled: false };
          },
        };
        try {
          const fallbackIntents = await pasteOptions.resolve(queuedPaste);
          if (disposed) {
            abortEchoFence(barrier);
            return undefined;
          }
          if (submitted) return submitted;
          if (isGone(page)) {
            abortEchoFence(barrier);
            return leftOut();
          }
          if (used || !isCurrent() || fallbackIntents.length === 0) {
            abortEchoFence(barrier);
            return { passthrough: predecessor };
          }
          verticalGoal = undefined;
          let current = predecessor;
          let last: CommandTicket | undefined;
          for (const intent of fallbackIntents) {
            if (last) void last.ack.catch(() => {});
            const payload = SUGGESTED[intent.kind] && author
              ? { ...intent.payload, suggesting: author }
              : intent.payload;
            last = session.submit(intent.kind, payload, {
              ...metadata, after: dependencyOf(current), fence: true,
            });
            current = last;
          }
          return last!;
        } catch (error) {
          abortEchoFence(barrier);
          throw error;
        }
      });
      barrier.ticket = ticket;
      watchUnsent(ticket, () => ({ kind: 'pasteFragment', payload: {} }));
      track(ticket);
      pendingInputs += 1;
      const done = () => {
        if (!disposed) {
          pendingInputs -= 1;
          notifySelectionActivity(session);
        }
      };
      void ticket.ack.then(done, done);
      return { status: 'submitted', ticket, echoEnabled: false };
    } catch (error) {
      if (!counted) releaseCount();
      throw error;
    }
  };
  const compose = (
    current: NonNullable<typeof composed>, text: string, inputTime: number | undefined
  ): PeerlessAdmissionResult | undefined => {
    if (text === current.text || current.failed) return undefined;
    const intent: AdmissionIntent = current.text
      ? { kind: 'insertText', payload: { text, replaceBefore: current.text } }
      : { kind: 'replaceSelection', payload: { text } };
    const target: PeerlessAdmissionTarget = current.ticket
      ? { kind: 'predecessor', ticket: current.ticket, suggesting: current.target.suggesting } : current.target;
    const start = current.startTime;
    const result = submit(intent, {
      source: 'composition', fence: true,
      ...(start === undefined ? {} : { inputTime: start, lastInputTime: Math.max(start, inputTime ?? start) }),
    }, false, target, false, false, current.page);
    if (result.status === 'submitted') {
      current.ticket = result.ticket;
      current.text = text;
      current.modeRemoval = undefined;
      const fail = () => { current.failed ??= result.ticket; };
      void result.ticket.ack.then((outcome) => {
        if (outcome.status === 'refused' || outcome.status === 'cancelled' || outcome.committed === false) fail();
      }, fail);
    }
    return result;
  };
  const resumeEcho = (throughSeq: number) => {
    const barrier = echoFence;
    const seq = barrier?.ticket?.seq;
    const contextThroughSeq = echoPainter.contextThroughSeq;
    if (disposed || attachingEcho || echoDisabledReason !== 'fence' || !barrier || seq === undefined ||
      compositionSlot !== null || readOnly() || contextThroughSeq === undefined ||
      seq > throughSeq || contextThroughSeq !== throughSeq || !session.attachEcho) return;
    const tickets: CommandTicket[] = [];
    for (const entry of barrier.tickets) {
      if (entry.dropped) continue;
      if (!entry.ticket) {
        if (entry.settled) continue;
        return;
      }
      if (entry.ticket.seq === undefined || entry.ticket.seq > throughSeq) tickets.push(entry.ticket);
    }
    const ticketCount = barrier.tickets.length;
    let originalIntents = 0;
    let attached: boolean;
    attachingEcho = true;
    try {
      attached = session.attachEcho(tickets, (draft, originalIntentCount) => {
        originalIntents += originalIntentCount;
        if (originalIntents > DOCX_ECHO_MAX_UNACKED_INTENTS) return undefined;
        const intent = { kind: draft.kind, payload: draft.payload } as AdmissionIntent;
        if (!isText(intent)) return undefined;
        const preview = echoPainter.preview(intent);
        return preview ? { ...preview, originalIntentCount } : undefined;
      });
    } finally { attachingEcho = false; }
    if (barrier === echoFence && barrier.tickets.length !== ticketCount) {
      abortEchoFence(barrier);
      echoPainter.disable('fence');
      return;
    }
    if (!attached) { echoPainter.disable('fence'); return; }
    if (disposed || barrier !== echoFence || echoDisabledReason !== 'fence') return;
    echoDisabledReason = null;
    echoFence = undefined;
  };
  const unsubscribeEcho = session.attachEcho ? session.subscribe((state) => resumeEcho(state.presentedThroughSeq)) : () => {};
  const unsubscribeAck = session.subscribeAck?.((ack) => {
    const seq = echoFence?.ticket?.seq;
    if (disposed || attachingEcho || echoDisabledReason !== 'fence' || seq === undefined ||
      compositionSlot !== null || readOnly() || !session.attachEcho || !ack.echoContext || ack.throughSeq !== seq ||
      ack.throughSeq < session.state.throughSeq ||
      !ack.outcomes.some((outcome) => outcome.seq === seq && outcome.status === 'noop')) return;
    if (echoPainter.installAckContext?.(ack.echoContext, seq)) resumeEcho(seq);
  });
  const admission: PeerlessInputAdmission = {
    session, viewStore, echoPainter,
    whenCompositionSettled() {
      if (disposed) return Promise.reject(disposedError());
      if (compositionSlot === null) return Promise.resolve();
      return new Promise<void>((resolve, reject) => { compositionWaiters.add({ resolve, reject }); });
    },
    getSnapshot: () => ({
      readOnly: readOnly(),
      tail, originalUnackedIntents, pendingInputs, echoEnabled: echoDisabledReason === null,
      echoDisabledReason, compositionSlot, heldIntents: held.length,
    }),
    setSuggesting(author) { suggesting = author; },
    setReadOnly(value) {
      if (disposed) throw disposedError();
      viewStore.setProvisionalCaret(null);
      if (value && composed?.text) {
        const removal = compose(composed, '', undefined);
        if (removal?.status === 'submitted') composed.modeRemoval = removal.ticket;
      }
      const send = () => session.submit('setReadOnly', { readOnly: value }, { fence: true });
      const ticket = tail && deferred.has(tail) ? defer(tail, false, send, undefined, true) : send();
      abortEchoFence(echoFence, true);
      requestedReadOnly = value;
      modeBarrier = tail = ticket;
      prefixes.set(ticket, ticket.ack.then((outcome) =>
        outcome.status !== 'refused' && outcome.status !== 'cancelled', () => false));
      disableEcho('fence');
      modeListeners.forEach((listener) => listener());
      const settle = (failed: boolean) => {
        if (disposed || modeBarrier !== ticket) return;
        modeBarrier = undefined;
        if (failed) requestedReadOnly = undefined;
        if (tail === ticket && originalUnackedIntents === 0) tail = undefined;
        modeListeners.forEach((listener) => listener());
      };
      void ticket.ack.then((outcome) => settle(outcome.status === 'refused' || outcome.status === 'cancelled'), () => settle(true));
      return ticket;
    },
    subscribeReadOnly(listener) {
      modeListeners.add(listener);
      return () => { modeListeners.delete(listener); };
    },
    reserveComposition(inputTime) {
      if (disposed) throw disposedError();
      if (compositionSlot !== null) throw new Error('Composition is already active');
      viewStore.setProvisionalCaret(null);
      abortEchoFence(echoFence, true);
      compositionSlot = ++nextSlot;
      countCaretInput(admission);
      notifySelectionActivity(session);
      const target: PeerlessAdmissionTarget = tail
        ? { kind: 'predecessor', ticket: tail, suggesting: suggesting === null ? undefined : { name: suggesting, date: new Date().toISOString() } }
        : { kind: 'worker-selection', snapshot: viewStore.getSnapshot(), suggesting: suggesting === null ? undefined : { name: suggesting, date: new Date().toISOString() } };
      composed = { target, page: pageNow(), text: '', ...(inputTime === undefined ? {} : { startTime: inputTime }) };
      const fence = () => { void session.flush().catch(() => {}); return undefined; };
      if (tail && deferred.has(tail)) defer(tail, false, fence, undefined, true);
      else fence();
      if (echoDisabledReason !== 'intent-cap') disableEcho('fence');
      return { slot: compositionSlot, target };
    },
    composeText(slot, text, inputTime) {
      if (disposed) throw disposedError();
      if (slot !== compositionSlot || !composed) throw new Error('Composition slot is not active');
      const clean = docxInputText(text);
      if (text && !clean) return undefined;
      return compose(composed, clean, inputTime);
    },
    settleComposition(slot, commit, inputTime) {
      if (disposed) throw disposedError();
      if (slot !== compositionSlot || !composed) throw new Error('Composition slot is not active');
      const current = composed;
      compositionSlot = null;
      composed = null;
      let failed = false;
      let failure: unknown;
      let result: PeerlessAdmissionResult = { status: 'ignored', reason: 'empty-composition' };
      try {
        const text = docxInputText(commit?.text ?? '');
        const sent = compose(current, text, inputTime);
        if (text) result = sent ?? { status: 'submitted', ticket: current.failed ?? current.ticket!, echoEnabled: false };
        else {
          const removal = sent?.status === 'submitted' ? sent.ticket : current.modeRemoval ?? current.failed;
          if (removal) result = { status: 'ignored', reason: 'empty-composition', removal };
        }
      } catch (error) { failed = true; failure = error; }
      if (current.failed && tail === current.ticket) tail = undefined;
      const compositionFailed = failed;
      for (const entry of held.splice(0)) {
        if (!failed) {
          try { entry.release(entry.run()); continue; } catch (error) { failed = true; failure = error; }
        }
        releaseCount();
        entry.drop(failure instanceof Error ? failure : new Error(String(failure)));
      }
      for (const waiter of compositionWaiters) waiter.resolve();
      compositionWaiters.clear();
      resetIdle();
      notifySelectionActivity(session);
      if (compositionFailed) throw failure;
      return result;
    },
    dispose() {
      disposed = true;
      unsubscribeEcho();
      unsubscribeAck?.();
      echoFence = undefined;
      for (const waiter of compositionWaiters) waiter.reject(disposedError());
      compositionWaiters.clear();
      for (const cancel of cancellations) cancel();
      cancellations.clear();
      for (const entry of held.splice(0)) entry.drop(disposedError());
      pending.clear();
      pendingInputs = 0;
      modeListeners.clear();
      tail = undefined;
      compositionSlot = null;
      composed = null;
      originalUnackedIntents = 0;
      admissions.delete(admission);
      deferredPastes.delete(admission);
    },
  };
  admissions.set(admission, (intent, options, deletionExtension) => {
    const result = submit(intent, options, false, undefined, deletionExtension);
    if (intent.kind === 'replacePasteFragment' && (result.status === 'held' || (result.status === 'submitted' && deferred.has(result.ticket)))) {
      _options.onDeferredPasteChoice?.(appliedTicket(result));
    }
    return result;
  });
  deferredPastes.set(admission, deferPaste);
  return admission;
}

/** Whether a paste was refused for a reason that no notice tells. */
function isUntoldRefusal({ status, reason }: TicketOutcome): boolean {
  return status === 'refused' && reason !== 'locked-target';
}

/**
 * Submits a clipboard fragment paste, returns its submission and calls `onRefused` when the worker
 * refuses it, so a paste that does not land is never silent.
 * @internal
 */
export function submitPasteFragment(
  admission: PeerlessInputAdmission,
  fragment: DocxClipboardFragment,
  options: PeerlessAdmissionOptions,
  onRefused: () => void,
  merge = false
): PeerlessAdmissionResult {
  const watch = (result: PeerlessAdmissionResult): void => {
    if (result.status === 'submitted') {
      void result.ticket.ack.then((outcome) => { if (isUntoldRefusal(outcome)) onRefused(); }, () => {});
    } else if (result.status === 'held') {
      void result.released.then(watch, () => {});
    }
  };
  const submission = admitIntent(admission, { kind: 'pasteFragment', payload: { fragment, ...(merge ? { merge: true as const } : {}) } }, options);
  watch(submission);
  return submission;
}

/**
 * The submission's ticket once the worker applied it, or null when it was refused, cancelled, ignored or a no-op;
 * a held submission counts as applied when its released admission is.
 * @internal
 */
export function appliedTicket(submission: PeerlessAdmissionResult): Promise<CommandTicket | null> {
  if (submission.status === 'submitted') {
    return submission.ticket.ack.then((outcome) => outcome.status === 'applied' ? submission.ticket : null, () => null);
  }
  if (submission.status === 'held') return submission.released.then(appliedTicket, () => null);
  return Promise.resolve(null);
}

/** @internal */
export function admitIntent(
  _admission: PeerlessInputAdmission,
  _intent: PeerlessInputIntent,
  _options?: PeerlessAdmissionOptions
): PeerlessAdmissionResult {
  return submitAdmission(_admission, _intent, _options);
}

/** @internal */
export function admitInputIntents(
  admission: PeerlessInputAdmission,
  intents: readonly PeerlessInputIntent[],
  options: PeerlessAdmissionOptions
): PeerlessAdmissionResult[] {
  const results: PeerlessAdmissionResult[] = [];
  for (const [index, intent] of intents.entries()) {
    const next = intents[index + 1];
    const deletionExtension = intent.kind === 'navigate' && intent.payload.extend &&
      (next?.kind === 'deleteBackward' || next?.kind === 'deleteForward');
    const snapshot = admission.getSnapshot();
    const waiting = snapshot.tail !== undefined || snapshot.compositionSlot !== null;
    if (!waiting && intents.length === 1 && (intent.kind === 'insertText' || intent.kind === 'replaceSelection') &&
      !intent.payload.selection && !('replaceBefore' in intent.payload) && !docxInputText(intent.payload.text)) {
      const selection = latestSelection(admission.session, admission.viewStore);
      if (!selection || isCollapsed(selection)) continue;
    }
    const readOnly = admission.getSnapshot().readOnly;
    if (deletionExtension && readOnly) continue;
    if (deletionExtension && !waiting && !isCollapsed(latestSelection(admission.session, admission.viewStore))) continue;
    results.push(submitAdmission(admission, intent, {
      ...options, source: intent.kind === 'navigate' ? 'selection' : options.source,
    }, deletionExtension && waiting));
  }
  return results;
}

/** @internal Submits one input intent and returns its admission, for callers that act on the outcome. */
export function submitInputIntent(
  admission: PeerlessInputAdmission,
  intent: PeerlessInputIntent,
  options: PeerlessAdmissionOptions
): PeerlessAdmissionResult {
  return submitAdmission(admission, intent, options);
}

/** @internal */
export function submitFormattingIntent(
  _admission: PeerlessInputAdmission,
  _intent: PeerlessFormattingIntent,
  _options?: PeerlessAdmissionOptions
): PeerlessAdmissionResult {
  return submitAdmission(_admission, _intent, { ..._options, source: 'formatting', fence: true });
}

type AdmissionIntent = PeerlessInputIntent | PeerlessFormattingIntent;

const REPLACES_SELECTION: ReadonlySet<AdmissionIntent['kind']> = new Set(['insertText', 'replaceSelection', 'paragraphBreak', 'lineBreak',
  'pasteFragment', 'insertImage', 'insertEquation', 'insertShape', 'insertTable', 'insertPageBreak', 'insertSectionBreak'] as const);
const KEEPS_SELECTION: ReadonlySet<AdmissionIntent['kind']> = new Set(['toggleMark', 'formatRange', 'clearFormatting', 'setParagraphAttrs',
  'applyParagraphStyle', 'formatSelection', 'toggleStrike', 'toggleList', 'changeIndent'] as const);

/** Changes of a thing that the command names: the session knows whether what was sent behind a refused one goes on. */
const CHANGES_A_THING: ReadonlySet<AdmissionIntent['kind']> = new Set(['moveEmbed', 'moveObject', 'resizeObject', 'setObjectProperties', 'setShape',
  'setContentControlValue', 'addRepeatingItem', 'removeRepeatingItem'] as const);

/** Kinds the worker records as suggestions; suggesting mode stamps its author on exactly these. */
const SUGGESTED = {
  insertText: true, replaceSelection: true, deleteBackward: true, deleteForward: true, paragraphBreak: true, lineBreak: true,
  pasteFragment: true,
  replacePasteFragment: true,
  applyEdits: true, replaceMatches: true, insertImage: true, insertEquation: true, insertShape: true, insertFootnote: true, deleteFootnote: true, insertTable: true, insertPageBreak: true, insertSectionBreak: true,
  toggleMark: true, formatRange: true, clearFormatting: true, setParagraphAttrs: true, applyParagraphStyle: true,
  formatSelection: true, toggleStrike: true, toggleList: true, changeIndent: true, navigateCell: true,
  insertTableRow: true, insertTableColumn: true, deleteTableRow: true, deleteTableColumn: true,
  autoFitTable: true,
  deleteTable: true, convertTableToText: true, convertTextToTable: true, mergeTableCells: true, splitTableCell: true, setTableCellShading: true, setTableBorders: true, setTableProperties: true, setTableHeaderRows: true,
  selectTableCells: false,
  addComment: false, updateComment: false, removeComment: false, resizeObject: false, moveObject: false, moveEmbed: true,
  setHyperlink: true, setShape: false, setObjectProperties: false, setSectionProperties: false, setNoteProperties: false, setWatermark: false,
  setSectionMargins: false, setTabStops: false, removeTabStop: false,
  setContentControlValue: false, addRepeatingItem: false, removeRepeatingItem: false,
  openPart: false, ensurePart: false, removePart: false,
  select: false, navigate: false, selectPoint: false, extendSelection: false,
  undo: false, redo: false, refreshPageNumbers: false, setRenderEnvironment: false, setFontEnvironment: false,
  propose: false, setProposalStates: false, withdrawProposals: false, acceptRevision: false, rejectRevision: false,
} satisfies Record<AdmissionIntent['kind'], boolean>;
const admissions = new WeakMap<PeerlessInputAdmission,
  (intent: AdmissionIntent, options?: PeerlessAdmissionOptions, deletionExtension?: boolean) => PeerlessAdmissionResult>();
const deferredPastes = new WeakMap<PeerlessInputAdmission,
  (options: PeerlessDeferredPasteOptions) => PeerlessAdmissionResult>();

const pointerExtensions = new WeakMap<PeerlessInputAdmission, () => void>();

/**
 * @internal A pointer extension held back while an earlier one is in flight. Any newer admission submits it first,
 * so it never lands after a command the user issued later.
 */
export function holdPointerExtension(admission: PeerlessInputAdmission, flush: (() => void) | null): void {
  if (flush) pointerExtensions.set(admission, flush);
  else pointerExtensions.delete(admission);
}

function flushPointerExtension(admission: PeerlessInputAdmission): void {
  const held = pointerExtensions.get(admission);
  if (held) {
    pointerExtensions.delete(admission);
    held();
  }
}

/** @internal Reserves a paste's place in input order while async clipboard media is decoded. */
export function admitDeferredPaste(
  admission: PeerlessInputAdmission,
  options: PeerlessDeferredPasteOptions
): PeerlessAdmissionResult {
  const deferPaste = deferredPastes.get(admission);
  if (!deferPaste) throw new Error('Input admission is unavailable');
  flushPointerExtension(admission);
  countCaretInput(admission);
  return deferPaste(options);
}

function submitAdmission(
  admission: PeerlessInputAdmission, intent: AdmissionIntent, options?: PeerlessAdmissionOptions,
  deletionExtension = false
): PeerlessAdmissionResult {
  const submit = admissions.get(admission);
  if (!submit) throw new Error('Input admission is unavailable');
  flushPointerExtension(admission);
  if (movesCaret(intent)) countCaretInput(admission);
  else if (isRevision(intent)) decidedAt.set(admission, caretInputsOf(admission));
  return submit(intent, options, deletionExtension);
}

const caretInputs = new WeakMap<PeerlessInputAdmission, number>();

/** @internal How many inputs so far moved the caret or wrote at it. */
export function caretInputsOf(admission: PeerlessInputAdmission): number {
  return caretInputs.get(admission) ?? 0;
}

const decidedAt = new WeakMap<PeerlessInputAdmission, number>();

/** @internal Whether the last thing the person did was to decide a tracked change. It may move the caret with the text around it. */
export function decidedLast(admission: PeerlessInputAdmission): boolean {
  return decidedAt.get(admission) === caretInputsOf(admission);
}

function countCaretInput(admission: PeerlessInputAdmission): void {
  caretInputs.set(admission, caretInputsOf(admission) + 1);
}

function movesCaret(intent: AdmissionIntent): boolean {
  return isSelection(intent) || intent.kind === 'ensurePart' || intent.kind === 'undo' || intent.kind === 'redo' || (SUGGESTED[intent.kind] === true && intent.kind !== 'applyEdits');
}

function latestSelection(session: DocxWorkerEditSession<PeerlessEchoIntent>, viewStore: PeerlessViewStore) {
  const snapshot = viewStore.getSnapshot();
  return session.state.throughSeq >= snapshot.throughSeq && session.state.selection !== undefined
    ? session.state.selection : snapshot.workerSelection;
}

export function isCollapsed(selection: DocxCommandSelection | null | undefined): boolean {
  return !!selection && selection.anchor.story === selection.focus.story &&
    selection.anchor.paraId === selection.focus.paraId && selection.anchor.offset === selection.focus.offset;
}

function requireSelection(selection: DocxCommandSelection | null | undefined): DocxCommandSelection {
  if (!selection) throw new Error('Worker selection is unavailable');
  return selection;
}

function isProposal(intent: AdmissionIntent): intent is PeerlessProposalIntent {
  return intent.kind === 'propose' || intent.kind === 'setProposalStates' || intent.kind === 'withdrawProposals';
}

function isRevision(intent: AdmissionIntent): intent is PeerlessRevisionIntent {
  return intent.kind === 'acceptRevision' || intent.kind === 'rejectRevision';
}

function isSelection(intent: AdmissionIntent): boolean {
  return intent.kind === 'openPart' || intent.kind === 'select' || intent.kind === 'navigate' || intent.kind === 'navigateCell' ||
    intent.kind === 'selectTableCells' || intent.kind === 'selectPoint' || intent.kind === 'extendSelection';
}

/** Whether a command does its work where the caret stands by then: it names no version, and pastes nothing. */
function worksAtCaret(intent: AdmissionIntent): boolean {
  if (intent.kind === 'applyEdits' || intent.kind === 'pasteFragment' || intent.kind === 'replacePasteFragment') return false;
  if ('expectVersion' in intent.payload && intent.payload.expectVersion !== undefined) return false;
  return SUGGESTED[intent.kind] || intent.kind === 'undo' || intent.kind === 'redo' || intent.kind === 'navigate';
}

function isText(intent: AdmissionIntent): intent is PeerlessTextIntent {
  return intent.kind === 'insertText' || intent.kind === 'replaceSelection' ||
    intent.kind === 'deleteBackward' || intent.kind === 'deleteForward' || intent.kind === 'paragraphBreak' || intent.kind === 'lineBreak';
}
