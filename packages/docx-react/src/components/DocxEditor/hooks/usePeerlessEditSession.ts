import { useEffect, useRef, useState } from 'react';
import { ResidentWorkerOutOfMemoryError } from '@betteroffice/docx/yrs';
import { createDocxWorkerEditSession, discardCommandPresentation, SessionFailure } from '@betteroffice/docx/worker';
import type {
  DocxCommandFrame,
  DocxCommandPageIdentity,
  DocxWorkerEditSession,
  DocxWorkerEditSessionOptions,
  DocxCommandConnection,
  DocxCommandViewportRequest,
} from '@betteroffice/docx/worker';
import { createCommandReplay } from '../peerless/commandReplay';
import { createPeerlessCommandBinding, type PeerlessCommandBinding } from '../peerless/commandBinding';
import { createEchoPainter } from '../peerless/echoPainter';
import type { PeerlessEchoIntent, PeerlessEchoPainter } from '../peerless/echoPainter';
import { createFramePresentation, type PeerlessFramePresentation } from '../peerless/framePresentation';
import { coalesceInputDrafts, holdInputForCoalescing } from '../peerless/inputCoalescing';
import type { Document } from '@betteroffice/docx/types/document';
import { createInputAdmission, type PeerlessInputAdmission } from '../peerless/inputAdmission';
import { createPeerlessViewStore, type PeerlessFrameGeometry, type PeerlessProvisionalCaret, type PeerlessViewStore } from '../peerless/viewStore';
import type { CommandTicket, TicketOutcome } from '../../../../../../shared/office-session/commands/types';
import { useDocumentEffect } from '../../../../../../shared/documentEffect';

const MAX_DEFERRED_COMMANDS = 32;

/** How many lost workers are replaced, and within which time. */
const RECOVERIES = { most: 3, within: 10 * 60_000 };
/** How long, in milliseconds, what was left out waits for the new page before it is told. */
const PAGE_WAIT = 1_000;
/** Commands that say how the document is shown, not what is in it. */
const ENVIRONMENT: ReadonlySet<string> = new Set(['setReadOnly', 'setRenderEnvironment', 'setFontEnvironment']);

/** @internal Opens worker authority without creating a main-thread document. */
export type PeerlessDocumentSource = Uint8Array | Document;

type SessionRecovery = NonNullable<DocxWorkerEditSessionOptions<PeerlessDocumentSource, PeerlessEchoIntent>['recovery']>;

export interface UsePeerlessEditSessionOptions {
  source: PeerlessDocumentSource;
  rasterScale?: number;
  openConnection(source: PeerlessDocumentSource, signal: AbortSignal, getRasterScale?: () => number): Promise<DocxCommandConnection>;
  recovery?: Omit<SessionRecovery, 'reopen'> & {
    /** `lostVersion` is the document version the lost worker gave out last. */
    reopen(input: Parameters<SessionRecovery['reopen']>[0] & { lostVersion?: string }): ReturnType<SessionRecovery['reopen']>;
  };
  canvasForPage(page: DocxCommandPageIdentity): HTMLCanvasElement | null;
  prepareGeometry(frame: DocxCommandFrame, rasterScale?: number): PeerlessFrameGeometry | undefined;
  /** The same frame geometry with page boxes snapped to another raster scale. */
  rescaleGeometry?(geometry: PeerlessFrameGeometry, rasterScale: number): PeerlessFrameGeometry | undefined;
  onError?(error: Error, recoveryFailed?: boolean): void;
  /** What could not be played again after a worker was lost: the text it typed, and whether more than text was among it. */
  onLeftOut?(typed: string, more: boolean): void;
  /** Failures the editor survives, such as pages that cannot be painted until the viewport or zoom changes. */
  onRecoverableError?(error: Error): void;
  /** What became of a command of this kind, whoever gave it. */
  onOutcome?(kind: string, outcome: TicketOutcome): void;
}

/** @internal */
export interface PeerlessEditSessionBinding {
  session: DocxWorkerEditSession<PeerlessEchoIntent>;
  viewStore: PeerlessViewStore;
  admission: PeerlessInputAdmission;
  commands: PeerlessCommandBinding;
  echoPainter: PeerlessEchoPainter;
  presentation: PeerlessFramePresentation;
  setPasteOptionsLive?(dismiss: (() => void) | null): void;
  setDisplayWindow?(start: number, end: number): void;
  setRasterScale?(scale: number): void;
}

/** @internal */
export type UsePeerlessEditSessionResult =
  | { status: 'opening'; binding: null; error: null }
  | { status: 'ready'; binding: PeerlessEditSessionBinding; error: null }
  | { status: 'failed'; binding: null; error: Error; recoveryFailed: boolean };

/** @internal */
export function usePeerlessEditSession(
  options: UsePeerlessEditSessionOptions
): UsePeerlessEditSessionResult {
  const [result, setResult] = useState<UsePeerlessEditSessionResult>({ status: 'opening', binding: null, error: null });
  const callbacks = useRef(options);
  callbacks.current = options;
  const { source, rasterScale = 1 } = options;
  const appliedRasterScale = useRef(rasterScale);
  useDocumentEffect(() => {
    const controller = new AbortController();
    let binding: PeerlessEditSessionBinding | undefined;
    let connection: DocxCommandConnection | undefined;
    let unsubscribe: (() => void) | undefined;
    let incarnation = 0;
    let sessionCreated = false;
    let recoveries: number[] = [];
    let checkpointed = true;
    let reopens = true;
    let heldThrough = 0;
    const replay = createCommandReplay();
    let lostVersion: string | undefined;
    let recovering = false;
    /** A worker was lost, and what came of it is not told yet. */
    let restarting = false;
    /** The page input is meant for, see `PeerlessInputAdmissionOptions.page`, and how many a restart took away. */
    let page = 0;
    let pagesGone = 0;
    /** The command the new page has to show. */
    let shownFrom: number | undefined;
    let telling: ReturnType<typeof setTimeout> | undefined;
    const tell = () => {
      telling = undefined;
      restarting = false;
      const left = replay.told();
      if (left && !controller.signal.aborted) callbacks.current.onLeftOut?.(left.typed, left.more);
    };
    const tellWithin = (time: number) => {
      if (telling !== undefined && time > 0) return;
      clearTimeout(telling);
      telling = setTimeout(tell, time);
    };
    const onShown = (presentedThroughSeq: number) => {
      if (shownFrom === undefined || presentedThroughSeq < shownFrom) return;
      shownFrom = undefined;
      if (page < 0) page = ++pagesGone;
      tellWithin(0);
    };
    let crash: Error | undefined;
    const exhausted = new SessionFailure('message', 'The worker editor session failed');
    let receiveRequestedFrame: ((frame: DocxCommandFrame) => void) | undefined;
    const connect = (resident: DocxCommandConnection, refusedSeqs?: readonly number[], edit = replay.edits(resident, refusedSeqs)): DocxCommandConnection => ({
      ...resident,
      client: {
        ...resident.client,
        get failure() { return resident.client.failure; },
        call: callbacks.current.recovery ? { ...resident.client.call, edit } : resident.client.call,
        onFrame(listener) {
          receiveRequestedFrame = listener;
          const stop = resident.client.onFrame?.(listener);
          return () => {
            if (receiveRequestedFrame === listener) receiveRequestedFrame = undefined;
            stop?.();
          };
        },
      },
    });
    const cleanups: (() => void)[] = [() => { clearTimeout(telling); }];
    const close = () => {
      unsubscribe?.();
      for (const cleanup of cleanups.splice(0).reverse()) cleanup();
      if (!sessionCreated && connection) {
        discardCommandPresentation(connection.initial.frame);
        void connection.client.dispose().catch(() => {});
      }
    };
    const fail = (cause: unknown) => {
      if (controller.signal.aborted) return;
      const error = cause instanceof Error ? cause : new Error(String(cause));
      const recoveryFailed = binding !== undefined;
      controller.abort();
      close();
      setResult({ status: 'failed', binding: null, error, recoveryFailed });
      callbacks.current.onError?.(error, recoveryFailed);
    };
    setResult({ status: 'opening', binding: null, error: null });
    void (async () => {
      try {
        const getRasterScale = () => {
          appliedRasterScale.current = callbacks.current.rasterScale ?? 1;
          return appliedRasterScale.current;
        };
        getRasterScale();
        connection = await callbacks.current.openConnection(source, controller.signal, getRasterScale);
        if (controller.signal.aborted) {
          close();
          return;
        }
        const initial = connection.initial;
        incarnation = initial.incarnation;
        const viewStore = createPeerlessViewStore({
          identity: { session: initial.session, incarnation, epoch: initial.epoch },
          version: initial.version, throughSeq: initial.throughSeq, presentedThroughSeq: -1,
          workerSelection: initial.selection, anchors: null, editState: initial.editState, geometry: null,
        });
        cleanups.push(() => viewStore.dispose());
        const canvasForPage = (page: DocxCommandPageIdentity) => callbacks.current.canvasForPage(page);
        const requestFullFrame = (settled: () => void = () => {}) => {
          if (!connection || controller.signal.aborted) { settled(); return; }
          const resident = connection;
          void resident.requestFullFrame().then((ack) => {
            settled();
            if (!ack.frame) return;
            if (!controller.signal.aborted && resident === connection && receiveRequestedFrame) receiveRequestedFrame(ack.frame);
            else discardCommandPresentation(ack.frame);
          }).catch((error: unknown) => {
            settled();
            if (resident === connection && !recovering) fail(error);
          });
        };
        let echoCaret: PeerlessProvisionalCaret | undefined;
        const clearEchoCaret = () => {
          if (echoCaret && viewStore.getSnapshot().provisionalCaret === echoCaret) viewStore.setProvisionalCaret(null);
          echoCaret = undefined;
        };
        const echoPainter = createEchoPainter({ canvasForPage, requestFullFrame, onPaint: (predicted) => {
          if (!predicted) { clearEchoCaret(); return; }
          const bounds = viewStore.getSnapshot().geometry?.pages.find((item) => item.page.pageIndex === predicted.pageIndex)?.bounds;
          if (!bounds) { clearEchoCaret(); return; }
          const caret: PeerlessProvisionalCaret = { source: 'echo', get throughSeq() { return predicted.throughSeq; },
            pageIndex: predicted.pageIndex,
            rect: { x: predicted.rect.x + bounds.x, y: predicted.rect.y + bounds.y, width: predicted.rect.width, height: predicted.rect.height } };
          viewStore.setProvisionalCaret(caret);
          const shown = viewStore.getSnapshot().provisionalCaret;
          echoCaret = shown === caret ? caret : shown === echoCaret ? echoCaret : undefined;
        } });
        cleanups.push(() => echoPainter.dispose());
        const presentation = createFramePresentation({
          viewStore, echoPainter, canvasForPage, prepareGeometry: (frame) => callbacks.current.prepareGeometry(frame),
          requestFullFrame,
          onError: (error) => { if (!controller.signal.aborted) callbacks.current.onRecoverableError?.(error); },
        });
        cleanups.push(() => presentation.dispose());
        let displayWindow = { start: 0, end: 3 };
        let viewport: Omit<DocxCommandViewportRequest, 'frameEpoch'> | undefined;
        let viewportPending = false;
        const requestViewport = async () => {
          if (viewportPending || !connection?.requestViewport || controller.signal.aborted) return;
          viewportPending = true;
          const resident = connection;
          try {
            while (viewport && !controller.signal.aborted) {
              const request = viewport;
              viewport = undefined;
              await resident.requestViewport?.({ ...request, frameEpoch: viewStore.getSnapshot().geometry?.frameEpoch ?? 0 });
              if (resident !== connection) break;
            }
          } catch (error) {
            if (resident === connection && !recovering) fail(error);
          } finally {
            viewportPending = false;
            if (viewport && !recovering) void requestViewport();
          }
        };
        let dismissPasteOptions: (() => void) | null = null;
        let pendingChoices = 0;
        let submitted = 0;
        let firstDue: number | undefined;
        const closingCompositions = new Set<CommandTicket>();
        const session: DocxWorkerEditSession<PeerlessEchoIntent> = createDocxWorkerEditSession<PeerlessDocumentSource, PeerlessEchoIntent>({
          source, connection: connect(connection), echo: presentation.hooks, coalesce: coalesceInputDrafts,
          holdForCoalescing: holdInputForCoalescing,
          transactionalPresentation: true, echoOverflow: 'decline', maxEchoEntries: 256,
          maxRecoveryAttempts: callbacks.current.recovery ? 4 : 0,
          /** A Paste Options choice never lands after a checkpoint that follows its paste, so its replay can never be refused. */
          checkpointPolicy: (stats) => {
            if (stats.applied < 128 && stats.bytes < 1024 * 1024) return false;
            firstDue ??= submitted;
            if (submitted - firstDue >= MAX_DEFERRED_COMMANDS) {
              dismissPasteOptions?.();
            }
            return !dismissPasteOptions && pendingChoices === 0 &&
              binding?.admission.getSnapshot().compositionSlot == null && closingCompositions.size === 0;
          },
          recovery: {
            checkpoint: callbacks.current.recovery?.checkpoint
              ? async (resident) => {
                const checkpoint = await (callbacks.current.recovery?.checkpoint?.(resident) ?? resident.client.call.checkpoint());
                firstDue = undefined;
                checkpointed = true;
                // The session may still turn this one down, so what the one before it holds goes only now.
                replay.forget(heldThrough);
                heldThrough = checkpoint.throughSeq;
                return checkpoint;
              } : undefined,
            onRecovery(event, cancelUnsent) {
              if (controller.signal.aborted) return;
              if (event.phase === 'failed') fail((event.failure === exhausted ? crash : event.failure) ?? exhausted);
              if (event.phase !== 'diverged') recovering = event.phase === 'recovering';
              if (event.phase === 'recovering') {
                crash = event.failure;
                dismissPasteOptions?.();
                viewStore.setRecovering?.(true);
                // What an earlier restart left out is told now: this one may fail.
                if (telling !== undefined) { clearTimeout(telling); tell(); }
                shownFrom = undefined;
                restarting = true;
              }
              if (event.phase === 'recovered') {
                crash = undefined;
                lostVersion = undefined;
                checkpointed = false;
                recoveries.push(Date.now());
                shownFrom = session.state.throughSeq;
                if (replay.leftOut(event.diverged)) {
                  page = -1;
                  cancelUnsent?.(kind => !ENVIRONMENT.has(kind));
                }
                tellWithin(PAGE_WAIT);
                onShown(session.state.presentedThroughSeq);
                viewport = { ...displayWindow, ...viewport };
                void requestViewport();
              }
              callbacks.current.recovery?.onRecovery?.(event);
            },
            async reopen(input) {
              const recovery = callbacks.current.recovery;
              if (!recovery) throw new Error('Worker editor recovery is unavailable');
              recoveries = recoveries.filter(at => Date.now() - at < RECOVERIES.within);
              if (!reopens || !checkpointed || recoveries.length >= RECOVERIES.most) throw exhausted;
              replay.forget(input.checkpoint?.throughSeq ?? 0);
              lostVersion ??= viewStore.getSnapshot().editState?.documentVersion;
              const reopened = await recovery.reopen({ ...input, lostVersion }).catch((error: unknown) => {
                reopens = false;
                if (error instanceof ResidentWorkerOutOfMemoryError) {
                  throw new SessionFailure('out-of-memory', error.message, JSON.stringify(error.memory));
                }
                throw error;
              });
              if (controller.signal.aborted) {
                discardCommandPresentation(reopened.initial.frame);
                void reopened.client.dispose().catch(() => {});
                throw new Error('The worker editor session was closed');
              }
              connection = reopened;
              incarnation = reopened.initial.incarnation;
              viewStore.acceptWorkerState({ session: reopened.initial.session, incarnation, epoch: reopened.initial.epoch }, {
                epoch: reopened.initial.epoch, version: reopened.initial.version, throughSeq: reopened.initial.throughSeq,
                presentedThroughSeq: -1, selection: reopened.initial.selection, editState: reopened.initial.editState,
              });
              return connect(reopened, input.refusedSeqs);
            },
          },
        });
        sessionCreated = true;
        cleanups.push(() => { void session.dispose().catch(() => {}); });
        if (controller.signal.aborted) {
          close();
          return;
        }
        const trackPasteChoice = (ack: Promise<unknown>) => {
          pendingChoices++;
          const settled = () => {
            pendingChoices--;
            if (!pendingChoices && firstDue !== undefined) void session.flush().catch(() => {});
          };
          void ack.then(settled, settled);
        };
        const submit = session.submit;
        session.submit = (kind, payload, options) => {
          const ticket = submit(kind, payload, options);
          submitted++;
          if (kind === 'replacePasteFragment') trackPasteChoice(ticket.ack);
          void ticket.ack.then(outcome => { if (!controller.signal.aborted) callbacks.current.onOutcome?.(kind, outcome); }, () => {});
          return ticket;
        };
        const admission = createInputAdmission({ session, viewStore, echoPainter, onDeferredPasteChoice: trackPasteChoice, page: () => page,
          onUnsent(command, gone) {
            if (controller.signal.aborted || !(gone || restarting)) return;
            replay.dropped(command as Parameters<typeof replay.dropped>[0]);
            if (!restarting) tellWithin(page < 0 ? PAGE_WAIT : 0);
          } });
        const settleComposition = admission.settleComposition;
        admission.settleComposition = (...args) => {
          const pending = admission.getSnapshot().tail;
          const result = settleComposition(...args);
          const ticket = result.status === 'submitted' ? result.ticket :
            (result.status === 'ignored' ? result.removal : undefined) ?? pending;
          const settled = () => {
            if (ticket) closingCompositions.delete(ticket);
            if (firstDue !== undefined) void session.flush().catch(() => {});
          };
          if (ticket) {
            closingCompositions.add(ticket);
            void ticket.ack.then(settled, settled);
          } else settled();
          return result;
        };
        cleanups.push(() => admission.dispose());
        binding = { session, viewStore, admission, commands: createPeerlessCommandBinding(admission), echoPainter, presentation,
          setPasteOptionsLive(dismiss) {
            dismissPasteOptions = dismiss;
            if (!dismiss && firstDue !== undefined) void session.flush().catch(() => {});
          },
          setDisplayWindow(start, end) {
            displayWindow = { start, end };
            viewport = { ...viewport, ...displayWindow };
            void requestViewport();
            presentation.invalidate();
          },
          setRasterScale(scale) {
            viewport = { ...displayWindow, ...viewport, rasterScale: scale };
            void requestViewport();
            presentation.invalidate();
          },
        };
        unsubscribe = session.subscribe((state) => {
          viewStore.acceptWorkerState({ session: initial.session, incarnation, epoch: state.epoch }, state);
          onShown(state.presentedThroughSeq);
        });
        viewStore.acceptWorkerState({ session: initial.session, incarnation, epoch: session.state.epoch }, session.state);
        setResult({ status: 'ready', binding, error: null });
      } catch (cause) {
        fail(cause);
      }
    })();
    return () => {
      controller.abort();
      close();
    };
  }, [source]);
  useEffect(() => {
    if (result.status !== 'ready' || rasterScale === appliedRasterScale.current) return;
    const timer = setTimeout(() => {
      appliedRasterScale.current = rasterScale;
      result.binding.setRasterScale?.(rasterScale);
    }, 150);
    return () => clearTimeout(timer);
  }, [result.binding, rasterScale]);
  return result;
}
