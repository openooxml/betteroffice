import { pipeOpBuffers, type PipeOp, type PipeOutputBatch } from '../../../../shared/collaboration-pipe/protocol';
import type { LayoutMetaV1 } from './layoutMeta';
import { isCommandAck } from '../../../../shared/office-session/commands/types';
import { ENGINE_SILENCE_MS } from '../../../../shared/office-session/engineLoad';
import { SessionFailure } from '../../../../shared/office-session/types';
import { discardCommandPresentation } from './residentCommandPresentation';
import type {
  DocxCommandAck,
  DocxCommandEnvelope,
  DocxCommandFrame,
  DocxCommandClient,
  DocxCommandCheckpoint,
  DocxCommandInitReply,
  DocxCommandInitRequest,
  DocxCommandViewportRequest,
  DocxHostImage,
} from './residentCommandProtocol';
import type {
  YrsEngineApplyProfile,
  YrsResidentCaretSnapshot,
  YrsResidentWorkerSnapshot,
  YrsSelection,
} from './index';
import type { CollaborationCursor } from '../collaboration/types';
import type { CollaborationTextInsertion } from '../collaboration/types';
import type { ResidentCaretPaintStyle } from './residentCaret';
import type {
  DocxDocumentRead,
  DocxDocumentReadValues,
  DocxEngineWorkerHostModule,
  DocxEngineWorkerRequest,
  ResidentEngineWorkerRequestWithoutId,
  DocxEngineWorkerResponse,
  ResidentProposalOperation,
  ResidentProposalResponse,
} from './residentEngineWorkerProtocol';
import type { DocxProposalRegistryState } from './proposals';
import type { WasmModuleMemory } from '../wasm/loadWasmAsset';
import type { Comment } from '../types/content';
import type { Document } from '../types/document';
import { shipsWasmAsset } from '../wasm/assetEdit';
import { editWasmModule } from './wasm/index';
import { fontBytes, type FontDecoder } from '../../../../shared/office-session/fontDecoder';
import {
  attachFontPackSource, createPageFontPackResponder, getFontPackSourceDetach, hasFontPackSource,
} from '../../../../shared/office-session/fontPackSource';
import { isFontPackRequest } from '../../../../shared/office-session/optionalFontPacks';
import { createSessionWorker } from './sessionWorker';

/** @internal */
export interface ResidentProposalReply
  extends Omit<ResidentProposalResponse, 'updates' | 'stateVector' | 'peerDiff'> {
  updates: Uint8Array[];
  peerDiff?: Uint8Array;
  stateVector: Uint8Array;
}

export interface ResidentEngineWorkerFrame {
  commandInitial?: DocxCommandInitReply;
  frame: Uint8Array;
  pageFrames?: Uint8Array[];
  updates: Uint8Array[];
  engineMs: number;
  workerTotalMs: number;
  engineProfile?: YrsEngineApplyProfile;
  caret: YrsResidentCaretSnapshot;
  selection: YrsSelection | null;
  /** The same selection as sticky positions, for the host to resolve against its content. */
  selectionCursor?: CollaborationCursor | null;
  /** The presented frame carries the worker-painted caret line. */
  caretPainted: boolean;
  replayMs: number;
  replayedPages: number;
  layoutRevision: number;
  /** The worker document version the frame lays out. */
  documentVersion?: string;
  documentPreview?: boolean;
  documentAsOpened?: boolean;
  /** Characters an applyDelete removed. */
  deletedUnits: number;
  /** The region layout the worker ran, when the request handed it the layout. */
  layoutJson?: string;
  layoutMeta?: LayoutMetaV1 | { v: number };
  /** `layoutJson` covers only the first pages; `completeLayout` finishes it. */
  layoutProvisional?: boolean;
}

/** A bootstrap/sync whose snapshot layout the worker runs as the only layout. */
export interface ResidentEngineWorkerLayoutOptions {
  /** Display extras minus the header/footer payload the worker's layout supplies. */
  layoutExtras?: string;
  layoutReply?: 'meta';
  headersFootersEpoch?: number;
  /** The host state vector the snapshot brings the worker to. */
  stateVector?: Uint8Array;
  /** Lay out just the body's first pages before replying. */
  provisionalPages?: number;
  /** Bootstrap only: lay out the document {@link ResidentEngineWorkerClient.open} opened. */
  opened?: boolean;
  /** Bootstrap only: the epoch of the frame the host shows; the worker's frames follow it. */
  frameEpoch?: number;
  /**
   * Bootstrap only: the most the worker's editing core may allocate at once.
   * An allocation past it stops the worker with {@link ResidentWorkerOutOfMemoryError}.
   */
  heapLimitBytes?: number;
}

/** What an {@link ResidentEngineWorkerClient.open} seeded in the worker. */
export interface ResidentEngineWorkerOpened {
  /** The package's host metadata JSON, for `decodeDocxHostJson`. */
  hostJson: string;
  /** The worker replica's state vector once seeded. */
  stateVector: Uint8Array;
}

/** How a bootstrap or sync builds its frame. */
export interface ResidentEngineWorkerSnapshotOptions {
  /** Pages `[start, end)` the frame builds; the rest stay unbuilt. */
  displayWindow?: [number, number];
}

export interface ResidentEngineOffscreenPage {
  pageId: string;
  canvas: OffscreenCanvas;
}

export interface ResidentEngineWorkerApplyResult extends ResidentEngineWorkerFrame {
  applied: true;
}

const EMPTY_YRS_UPDATE_V1_BYTES = 2;

// Not `completeLayout`: page builds run between the steps of a sliced completion.
const FRAME_REQUESTS = new Set<AwaitedRequest['type']>([
  'commandInit',
  'edit',
  'requestFullFrame',
  'commandUpdate',
  'commandViewport',
  'bootstrap',
  'sync',
  'layoutJson',
  'buildFrame',
  'releasePages',
  'applyInput',
  'applyDelete',
  'proposal',
  'documentRead',
]);

type PendingRequest = {
  type: AwaitedRequest['type'];
  resolve(response: DocxEngineWorkerResponse & { ok: true }): void;
  reject(error: Error): void;
};

type AwaitedRequest = Exclude<
  ResidentEngineWorkerRequestWithoutId,
  { type: 'applyUpdate' | 'eraseCaret' | 'prepare-save' | 'destroy' }
>;

/**
 * How long the worker may stay silent while requests wait. A large document
 * legitimately takes seconds per request, and the main thread would take just
 * as long, so this only catches a worker that stopped answering altogether.
 */
export const RESIDENT_WORKER_SILENCE_MS = 60_000;

export interface ResidentEngineWorkerPort {
  onmessage: ((event: MessageEvent<DocxEngineWorkerResponse>) => void) | null;
  onerror: ((event: ErrorEvent) => void) | null;
  onmessageerror: ((event: MessageEvent) => void) | null;
  postMessage(
    message: DocxEngineWorkerRequest | DocxEngineWorkerHostModule,
    transfer?: Transferable[]
  ): void;
  terminate(): void;
}

function spawnResidentEngineWorker(): ResidentEngineWorkerPort {
  return createSessionWorker();
}

/** Dedicated-worker owner for resident input, pagination, and FrameDelta output. */
export class ResidentEngineWorkerClient implements DocxCommandClient {
  readonly fontRuntime: { decoder: FontDecoder } = {
    decoder: (bytes, options) => this.decodeFontFace(bytes, options),
  };

  async decodeFontFace(bytes: ArrayBuffer | Uint8Array,
    { codec, dict, maxOutput }: Parameters<FontDecoder>[1]): ReturnType<FontDecoder> {
    const encoded = fontBytes(bytes).buffer;
    const dictionary = dict === undefined ? undefined : fontBytes(dict).buffer;
    const response = await this.request({ type: 'decodeFontFace', bytes: encoded, codec, dict: dictionary, maxOutput },
      dictionary === undefined ? [encoded] : [encoded, dictionary]);
    if (!response.decodedFontFace) throw new ResidentWorkerFailureError('Document worker omitted the decoded font');
    return response.decodedFontFace;
  }

  protected readonly pending = new Map<number, PendingRequest>();
  private watchdog: ReturnType<typeof setTimeout> | null = null;
  private nextId = 1;
  protected terminalError: Error | null = null;
  private commandSession = false;
  private commandGenerationValue = 0;
  private readonly commandInitialGenerations = new WeakMap<DocxCommandInitReply, number>();
  private commandReplacementPending = false;
  private ready = false;
  protected revision = 0;
  protected documentSequence = 0;
  private remoteVector: Uint8Array | null = null;
  private appliedFontsRevision: number | null = null;
  protected bootstrapped = false;
  /** Set once `open` is sent, with the heap limit it opened under. */
  protected openedHeapLimit: { bytes?: number } | null = null;
  private bootstraps = 0;
  /** The font-requirements read still in flight, shared while nothing was posted after it. */
  private fontRead: { layoutInput: string; id: number; reply: Promise<string> } | null = null;
  /** Id of the last snapshot request sent; replies to earlier requests must
   * not replace the state it recorded. */
  private lastSnapshotId = 0;
  private lastFailedFontsSnapshotId = 0;
  private keepSurfaces = false;
  private bootstrapWaiters: Array<() => void> = [];
  private lastMemory: WasmModuleMemory[] | null = null;
  private answeredFrameEpoch = 0;
  private retainBuiltPages = false;
  private failureListener: ((error: Error) => void) | null = null;
  private readonly frameListeners = new Set<(frame: DocxCommandFrame) => void>();
  private readonly pipeListeners = new Set<(batches: readonly PipeOutputBatch[]) => void>();
  private readonly collabListeners = new Set<(event: { updates: Uint8Array[]; inferences: Array<{ seq: number; insertion: CollaborationTextInsertion }>; clock?: number }) => void>();
  protected readonly worker: ResidentEngineWorkerPort;
  private readonly detachFontPackSource: (() => void) | undefined;
  private readonly fontPackFallback = createPageFontPackResponder((message) =>
    (this.worker.postMessage as (message: unknown) => void)(message));
  protected commandIdentity: { session: string; incarnation: number; epoch: number } | null = null;

  constructor(worker?: ResidentEngineWorkerPort) {
    this.worker = worker ?? spawnResidentEngineWorker();
    this.detachFontPackSource = worker && 'addEventListener' in worker
      ? attachFontPackSource(worker as Worker) : getFontPackSourceDetach(this.worker);
    this.worker.onmessage = (event) => {
      if (isFontPackRequest(event.data)) {
        if (!this.terminalError && !hasFontPackSource(this.worker)) this.fontPackFallback.receive(event.data);
        return;
      }
      const response = event.data;
      if (response.ok && response.commandFrame) {
        const pushed = response.commandFrame;
        const identity = this.commandIdentity;
        if (this.terminalError || this.commandReplacementPending || !identity ||
          pushed.session !== identity.session || pushed.incarnation !== identity.incarnation ||
          pushed.epoch !== identity.epoch) {
          discardCommandPresentation(pushed.frame);
          const pending = this.pending.get(response.id);
          if (pending) {
            this.pending.delete(response.id);
            pending.reject(new SessionFailure('disposed', 'Worker command frame was superseded'));
          }
          if (this.pending.size > 0) this.armWatchdog();
          else this.disarmWatchdog();
          return;
        }
        if (!isCommandAck({ ...identity, version: 0, throughSeq: 0, outcomes: [], frame: pushed.frame })) {
          discardCommandPresentation(pushed.frame);
          this.fail(new SessionFailure('message', 'Malformed worker command frame'));
          return;
        }
      }
      if (response.memory) this.lastMemory = response.memory;
      const collaboration = response.collabUpdates;
      const identity = response.ok ? response.commandInitial ?? this.commandIdentity : this.commandIdentity;
      if (collaboration && !this.terminalError && !this.commandReplacementPending &&
        (collaboration.session === undefined || (identity && collaboration.session === identity.session &&
          collaboration.incarnation === identity.incarnation && collaboration.epoch === identity.epoch))) {
        const event = { updates: collaboration.updates.map(buffer => new Uint8Array(buffer)), inferences: collaboration.inferences, clock: collaboration.clock };
        for (const listener of [...this.collabListeners]) { try { listener(event); } catch {} }
        if (collaboration.pipe) for (const listener of [...this.pipeListeners]) { try { listener(collaboration.pipe); } catch {} }
      }
      if (response.ok && response.caret) {
        this.answeredFrameEpoch = Math.max(this.answeredFrameEpoch, response.caret.frameEpoch);
      }
      if (response.ok && response.id >= this.lastSnapshotId) {
        const stateVector = response.proposal?.stateVector ?? response.stateVector;
        if (stateVector) this.remoteVector = new Uint8Array(stateVector);
      }
      if (!response.ok && response.terminal) {
        this.fail(
          this.commandSession
            ? new SessionFailure(response.failureCode ?? (response.outOfMemory ? 'out-of-memory' : 'trap'), response.error)
            : response.outOfMemory
            ? new ResidentWorkerOutOfMemoryError(response.error, response.memory ?? [])
            : new ResidentWorkerUnavailableError(response.error)
        );
        return;
      }
      if (this.pending.size > 0) this.armWatchdog();
      if (response.ok && response.commandFrame) {
        const pushed = response.commandFrame;
        if (this.frameListeners.size === 0) discardCommandPresentation(pushed.frame);
        this.answeredFrameEpoch = Math.max(this.answeredFrameEpoch, pushed.frame.revision);
        this.revision = pushed.frame.payload.layoutRevision;
        for (const listener of [...this.frameListeners]) {
          try { listener(pushed.frame); } catch {}
        }
      }
      const pending = this.pending.get(response.id);
      if (!pending) {
        if (response.ok) {
          discardCommandPresentation(response.commandInitial?.frame);
          discardCommandPresentation(response.commandAck?.frame);
        }
        return;
      }
      this.pending.delete(response.id);
      if (this.pending.size === 0) this.disarmWatchdog();
      else if (pending.type === 'warm' && response.ok) this.armWatchdog();
      if (response.ok) pending.resolve(response);
      else {
        if (pending.type === 'bootstrap' || pending.type === 'sync') {
          this.appliedFontsRevision = null;
          this.lastFailedFontsSnapshotId = this.nextId - 1;
        }
        pending.reject(
          response.commandError
            ? response.failureCode
              ? new SessionFailure(response.failureCode, response.commandError.message)
              : Object.assign(new Error(response.commandError.message), response.commandError)
            : response.code === 'save-unavailable'
            ? new DocxWorkerSaveUnavailableError(response.error)
            : response.code === 'cut-kept'
            ? new ResidentWorkerCutKeptError(response.error)
            : response.code === 'invalid-selection'
            ? new ResidentWorkerInvalidSelectionError(response.error)
            : response.code === 'table-unavailable'
            ? new ResidentWorkerTableUnavailableError(response.error)
            : residentWorkerError(response.error, response.residentUnavailable)
        );
      }
    };
    this.worker.onerror = (event) => {
      this.fail(new ResidentWorkerFailureError(`Document worker failed: ${event.message}`));
    };
    this.worker.onmessageerror = () => {
      const message = 'Document worker returned an unreadable message';
      this.fail(this.commandSession ? new SessionFailure('message', message) : new ResidentWorkerFailureError(message));
    };
  }

  isReady(): boolean {
    return this.ready;
  }

  get commandGeneration(): number {
    return this.commandGenerationValue;
  }

  get commandFailure(): Error | undefined {
    return this.terminalError ?? undefined;
  }

  commandInitialGeneration(initial: DocxCommandInitReply): number | undefined {
    return this.commandInitialGenerations.get(initial);
  }

  async commandInit(request: DocxCommandInitRequest): Promise<DocxCommandInitReply> {
    this.commandSession = true;
    const generation = this.commandGeneration;
    const response = await this.request({ type: 'commandInit', request }, request.hostImages?.map(({ image }) => image));
    if (generation !== this.commandGeneration) {
      discardCommandPresentation(response.commandInitial?.frame);
      throw new SessionFailure('disposed', 'Worker command initialization was superseded');
    }
    const initial = response.commandInitial;
    if (!initial || !isCommandAck(initial) || initial.selection === undefined ||
      initial.editState === undefined || !initial.frame) {
      discardCommandPresentation(initial?.frame);
      throw new SessionFailure('message', 'Worker command initialization omitted its state or frame');
    }
    this.commandInitialGenerations.set(initial, generation);
    this.commandIdentity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
    this.ready = true;
    this.revision = initial.frame.payload.layoutRevision;
    this.answeredFrameEpoch = Math.max(this.answeredFrameEpoch, initial.frame.revision);
    return initial;
  }

  async edit(command: DocxCommandEnvelope): Promise<DocxCommandAck> {
    const transfer: ArrayBuffer[] = [];
    const owned = (update: ArrayBuffer) => {
      const copy = update.slice(0);
      transfer.push(copy);
      return copy;
    };
    if (command.kind === 'applyRemoteUpdate' && command.payload && typeof command.payload === 'object' &&
      'update' in command.payload && command.payload.update instanceof ArrayBuffer) {
      command = { ...command, payload: { ...command.payload, update: owned(command.payload.update) } };
    } else if (command.kind === 'applyRemoteUpdateChunks' && command.payload && typeof command.payload === 'object' &&
      'updates' in command.payload && Array.isArray(command.payload.updates) &&
      command.payload.updates.every(update => update instanceof ArrayBuffer)) {
      command = { ...command, payload: { ...command.payload, updates: command.payload.updates.map(owned) } };
    } else if (command.kind === 'collabPipe' && command.payload && typeof command.payload === 'object' &&
      'ops' in command.payload && Array.isArray(command.payload.ops)) {
      transfer.push(...pipeOpBuffers(command.payload.ops as PipeOp[]));
    }
    const response = await this.request({ type: 'edit', command }, transfer);
    return this.commandAck(response);
  }

  async checkpoint(): Promise<DocxCommandCheckpoint> {
    const response = await this.request({ type: 'checkpoint' });
    if (!response.checkpoint || !(response.checkpoint.state instanceof Uint8Array)) {
      throw new SessionFailure('message', 'Worker command checkpoint omitted its state');
    }
    return response.checkpoint as DocxCommandCheckpoint;
  }

  async requestFullFrame(): Promise<DocxCommandAck> {
    return this.commandAck(await this.request({ type: 'requestFullFrame' }));
  }

  /** Hands the worker pictures the host decoded after `commandInit`; the displayed pages repaint with them. */
  async provideHostImages(images: DocxHostImage[]): Promise<void> {
    const owner = this.commandIdentity;
    if (!owner) throw new SessionFailure('disposed', 'Resident command session is not initialized');
    await this.request({ type: 'buildPages', pages: [], expectedFrameEpoch: this.answeredFrameEpoch, paintCaret: false,
      hostImages: images, hostImagesFor: { ...owner } }, images.map(({ image }) => image));
  }

  async requestViewport(request: DocxCommandViewportRequest): Promise<void> {
    await this.request({ type: 'commandViewport', request });
  }

  onFrame(listener: (frame: DocxCommandFrame) => void): () => void {
    this.frameListeners.add(listener);
    return () => { this.frameListeners.delete(listener); };
  }

  /** Output of the collaboration providers the worker runs, per provider, in order. */
  onCollabPipe(listener: (batches: readonly PipeOutputBatch[]) => void): () => void {
    this.pipeListeners.add(listener);
    return () => { this.pipeListeners.delete(listener); };
  }

  onCollabUpdates(listener: (event: { updates: Uint8Array[]; inferences: Array<{ seq: number; insertion: CollaborationTextInsertion }>; clock?: number }) => void): () => void {
    this.collabListeners.add(listener);
    return () => { this.collabListeners.delete(listener); };
  }

  async applyRemoteUpdate(update: Uint8Array): Promise<void> {
    const owned = update.slice();
    await this.request({ type: 'commandUpdate', update: owned }, [owned.buffer]);
  }

  private commandAck(response: DocxEngineWorkerResponse & { ok: true }): DocxCommandAck {
    const frame = response.commandAck?.frame;
    if (!response.commandAck || !isCommandAck(response.commandAck)) {
      discardCommandPresentation(frame);
      throw new SessionFailure('message', 'Worker command response omitted its acknowledgement');
    }
    if (response.commandAck.frame) {
      this.answeredFrameEpoch = Math.max(this.answeredFrameEpoch, response.commandAck.frame.revision);
      this.revision = response.commandAck.frame.payload.layoutRevision;
    }
    return response.commandAck;
  }

  /** @internal */
  hasFailed(): boolean {
    return this.terminalError !== null;
  }

  /** The worker's wasm memories as of its latest reply; null before one. */
  memory(): WasmModuleMemory[] | null {
    return this.lastMemory;
  }

  layoutRevision(): number {
    return this.revision;
  }

  /** @internal */
  stateSequence(): number {
    return this.documentSequence;
  }

  /** @internal The newest frame epoch a reply carried; 0 before any frame. */
  answeredFrame(): number {
    return this.answeredFrameEpoch;
  }

  /** @internal */
  setRetainBuiltPages(retain: boolean): void {
    this.retainBuiltPages = retain;
  }

  /** @internal Called once when the worker fails, whether or not a request was waiting; not on `destroy`. */
  onFailure(listener: ((error: Error) => void) | null): void {
    this.failureListener = listener;
  }

  /** @internal Whether foreground document or frame work awaits its reply; `reads: false` leaves document reads out. */
  frameRequestPending(reads = true): boolean {
    for (const { type } of this.pending.values()) {
      if (FRAME_REQUESTS.has(type) && (reads || type !== 'documentRead')) return true;
    }
    return false;
  }

  /** The worker replica's last reported yrs state vector (null before any). */
  remoteStateVector(): Uint8Array | null {
    return this.remoteVector;
  }

  /** The fonts revision this worker last applied (null before bootstrap). */
  syncedFontsRevision(): number | null {
    return this.appliedFontsRevision;
  }

  /** A bootstrap was sent; later snapshots go as syncs queued behind it. */
  bootstrapSent(): boolean {
    return this.bootstrapped;
  }

  /** Resolves once a bootstrap is sent, at once when one was. */
  whenBootstrapSent(): Promise<void> {
    if (this.bootstrapped) return Promise.resolve();
    return new Promise((resolve) => this.bootstrapWaiters.push(resolve));
  }

  /**
   * Starts over with another document in the same worker: the next request
   * is a bootstrap, which keeps the page surfaces already attached so the
   * new document's pages paint where the old ones were.
   */
  rebootstrap(): void {
    if (this.commandSession) this.fenceCommands();
    this.documentSequence += 1;
    this.bootstrapped = false;
    this.remoteVector = null;
    this.appliedFontsRevision = null;
    this.lastSnapshotId = this.nextId;
    this.revision = 0;
    this.keepSurfaces = true;
    // The bootstrap it asks for frees the worker's document, opened there or not.
    this.openedHeapLimit = null;
  }

  /**
   * Parses and seeds a DOCX in the worker, which then holds the document:
   * its first layout is a bootstrap with `opened`, and the main replica loads
   * {@link encodeState}. A copy of `bytes` is transferred.
   */
  async open(
    bytes: Uint8Array,
    options: { digest?: string; generation?: string; heapLimitBytes?: number; localizedNormalName?: string } = {}
  ): Promise<ResidentEngineWorkerOpened> {
    if (this.openedHeapLimit || this.bootstrapped) {
      throw new ResidentWorkerFailureError('Document worker already holds a document');
    }
    const reservation = { bytes: options.heapLimitBytes };
    this.openedHeapLimit = reservation;
    let response: DocxEngineWorkerResponse & { ok: true };
    try {
      const copy = new Uint8Array(bytes);
      response = await this.request(
        {
          type: 'open',
          bytes: copy.buffer,
          ...(options.digest !== undefined ? { digest: options.digest } : {}),
          ...(options.generation !== undefined ? { generation: options.generation } : {}),
          ...(options.heapLimitBytes !== undefined ? { heapLimitBytes: options.heapLimitBytes } : {}),
          ...(options.localizedNormalName !== undefined ? { localizedNormalName: options.localizedNormalName } : {}),
        },
        [copy.buffer]
      );
    } catch (error) {
      // The worker freed the session a failed open made, so it can open again.
      if (this.openedHeapLimit === reservation) this.openedHeapLimit = null;
      throw error;
    }
    if (response.hostJson === undefined || !response.stateVector) {
      throw new ResidentWorkerFailureError('Document worker omitted the opened document');
    }
    return { hostJson: response.hostJson, stateVector: new Uint8Array(response.stateVector) };
  }

  /**
   * Opens a display-only preview of the first `blocks` body blocks of a DOCX in the worker, or
   * resolves null when the package cannot open as a preview. Its first layout is a bootstrap
   * with `opened`; {@link rebootstrap} then lets {@link open} replace it with the whole document.
   * A copy of `bytes` is transferred.
   */
  async openPreview(
    bytes: Uint8Array,
    blocks: number,
    options: { heapLimitBytes?: number; paragraphBudget?: number; localizedNormalName?: string } = {}
  ): Promise<ResidentEngineWorkerOpened | null> {
    if (this.openedHeapLimit || this.bootstrapped) {
      throw new ResidentWorkerFailureError('Document worker already holds a document');
    }
    const reservation = { bytes: options.heapLimitBytes };
    this.openedHeapLimit = reservation;
    let response: DocxEngineWorkerResponse & { ok: true };
    try {
      const copy = new Uint8Array(bytes);
      response = await this.request(
        {
          type: 'open',
          bytes: copy.buffer,
          previewBlocks: blocks,
          ...(options.paragraphBudget !== undefined
            ? { previewParagraphBudget: options.paragraphBudget }
            : {}),
          ...(options.heapLimitBytes !== undefined ? { heapLimitBytes: options.heapLimitBytes } : {}),
          ...(options.localizedNormalName !== undefined ? { localizedNormalName: options.localizedNormalName } : {}),
        },
        [copy.buffer]
      );
    } catch (error) {
      if (this.openedHeapLimit === reservation) this.openedHeapLimit = null;
      throw error;
    }
    if (response.previewRefused) {
      if (this.openedHeapLimit === reservation) this.openedHeapLimit = null;
      return null;
    }
    if (response.hostJson === undefined || !response.stateVector) {
      throw new ResidentWorkerFailureError('Document worker omitted the opened preview');
    }
    return { hostJson: response.hostJson, stateVector: new Uint8Array(response.stateVector) };
  }

  /** The font requirements of a region layout request, read from the opened document. */
  fontRequirements(layoutInput: string): Promise<string> {
    const shared = this.fontRead;
    if (shared && shared.layoutInput === layoutInput && shared.id === this.nextId - 1) {
      return shared.reply;
    }
    const reply = this.request({ type: 'fontRequirements', layoutInput }).then((response) => {
      if (response.requirementsJson === undefined) {
        throw new ResidentWorkerFailureError('Document worker omitted the font requirements');
      }
      return response.requirementsJson;
    });
    const read = { layoutInput, id: this.nextId - 1, reply };
    this.fontRead = read;
    const settle = () => {
      if (this.fontRead === read) this.fontRead = null;
    };
    reply.then(settle, settle);
    return reply;
  }

  async layoutJson(layoutRevision: number): Promise<{ status: 'ok'; layoutJson: string } | { status: 'stale' }> {
    const response = await this.request({ type: 'layoutJson', layoutRevision });
    if (response.layoutJsonStatus === 'stale') return { status: 'stale' };
    if (response.layoutJsonStatus !== 'ok' || response.layoutJson === undefined) {
      throw new ResidentWorkerFailureError('Document worker omitted its retained layout');
    }
    return { status: 'ok', layoutJson: response.layoutJson };
  }

  /** @internal */
  async proposal(operation: ResidentProposalOperation): Promise<ResidentProposalReply> {
    if (!this.bootstrapped && !this.commandSession) {
      throw new ResidentWorkerFailureError('Document worker has not laid out its document');
    }
    const response = await this.request({ type: 'proposal', operation });
    if (!response.proposal) {
      throw new ResidentWorkerFailureError('Document worker omitted the proposal result');
    }
    const { peerDiff, ...proposal } = response.proposal;
    return {
      ...proposal,
      updates: response.proposal.updates.map((update) => new Uint8Array(update)),
      ...(peerDiff === undefined
        ? {}
        : { peerDiff: new Uint8Array(peerDiff) }),
      stateVector: new Uint8Array(response.proposal.stateVector),
    };
  }

  /** @internal */
  async documentRead<K extends DocxDocumentRead['kind']>(
    read: DocxDocumentRead & { kind: K }
  ): Promise<{ version: string; value: DocxDocumentReadValues[K] }> {
    const response = await this.request({ type: 'documentRead', read });
    if (!response.read) {
      throw new ResidentWorkerFailureError('Document worker omitted the document read');
    }
    return response.read as { version: string; value: DocxDocumentReadValues[K] };
  }

  /**
   * Reads the document at `expectVersion`. A later message may run first; the
   * read then answers `superseded` when the document moved on meanwhile.
   * @internal
   */
  async documentReadAt<K extends DocxDocumentRead['kind']>(
    read: DocxDocumentRead & { kind: K },
    expectVersion: string
  ): Promise<
    | { status: 'ok'; version: string; value: DocxDocumentReadValues[K] }
    | { status: 'superseded' }
  > {
    const response = await this.request({ type: 'documentRead', read, expectVersion });
    if (response.superseded) return { status: 'superseded' };
    if (!response.read) {
      throw new ResidentWorkerFailureError('Document worker omitted the document read');
    }
    const { version, value } = response.read as {
      version: string;
      value: DocxDocumentReadValues[K];
    };
    return { status: 'ok', version, value };
  }

  /** @internal */
  async handOver(peerMetadata?: true): Promise<{
    state: Uint8Array;
    metadata?: Uint8Array;
    metadataReason?: string;
    version: string;
    proposals: DocxProposalRegistryState;
  }> {
    const response = await this.request({ type: 'encodeState', ...(peerMetadata ? { peerMetadata } : {}) });
    if (!response.state || response.version === undefined || !response.proposals) {
      throw new ResidentWorkerFailureError('Document worker omitted its document handoff');
    }
    return {
      state: new Uint8Array(response.state),
      version: response.version,
      proposals: response.proposals,
      ...(peerMetadata ? {
        metadata: response.peerMetadata === undefined ? undefined : new Uint8Array(response.peerMetadata),
        metadataReason: response.peerMetadata === undefined
          ? response.peerMetadataReason ?? 'missing-capability: Worker omitted peer metadata'
          : undefined,
      } : {}),
    };
  }

  /** The worker's whole document state as one yrs v1 update. */
  async encodeState(): Promise<Uint8Array> {
    const response = await this.request({ type: 'encodeState' });
    if (!response.state) {
      throw new ResidentWorkerFailureError('Document worker omitted its state');
    }
    return new Uint8Array(response.state);
  }

  /** @internal */
  async encodeVersionedState(peerMetadata?: true): Promise<{
    state: Uint8Array;
    version: string | undefined;
    metadata?: Uint8Array;
    metadataReason?: string;
  }> {
    const response = await this.request({ type: 'encodeState', ...(peerMetadata ? { peerMetadata } : {}) });
    if (!response.state) {
      throw new ResidentWorkerFailureError('Document worker omitted its state');
    }
    return {
      state: new Uint8Array(response.state),
      version: response.version,
      ...(peerMetadata ? {
        metadata: response.peerMetadata === undefined ? undefined : new Uint8Array(response.peerMetadata),
        metadataReason: response.peerMetadata === undefined
          ? response.peerMetadataReason ?? 'missing-capability: Worker omitted peer metadata'
          : undefined,
      } : {}),
    };
  }

  /**
   * @internal Saves the opened document in the worker. With the editor copy's
   * `stateVector`, `updates` carry what the worker holds beyond it (the
   * paragraph IDs the save wrote among them) for that copy to integrate;
   * `version` is the document version after the save.
   */
  save(request: {
    comments: Comment[];
    /** @internal */
    commentsSource?: 'host';
    host?: Document;
    stateVector?: Uint8Array;
    /** @internal */
    stories?: readonly string[];
  }): Promise<{ bytes: ArrayBuffer; updates: Uint8Array[]; version: string }>;
  async save(request: Parameters<ResidentEngineWorkerClient['save']>[0] & {
    onSaveReport?: (report: Extract<DocxEngineWorkerResponse, { ok: true }>['saveReport']) => void;
  }): Promise<{ bytes: ArrayBuffer; updates: Uint8Array[]; version: string }> {
    const response = await this.request({
      type: 'save',
      comments: request.comments,
      ...(request.commentsSource === undefined ? {} : { commentsSource: request.commentsSource }),
      ...(request.host === undefined ? {} : { host: request.host }),
      ...(request.stateVector === undefined ? {} : { stateVector: request.stateVector.slice() }),
      ...(request.stories === undefined ? {} : { stories: [...request.stories] }),
    });
    if (
      !(response.saved instanceof ArrayBuffer) ||
      !Array.isArray(response.updates) ||
      typeof response.version !== 'string'
    ) {
      throw new ResidentWorkerFailureError('Document worker omitted the saved document');
    }
    if (typeof request.onSaveReport === 'function') request.onSaveReport(response.saveReport);
    return {
      bytes: response.saved,
      updates: response.updates.map((update) => new Uint8Array(update)),
      version: response.version,
    };
  }

  prepareSave(): void {
    if (this.terminalError) return;
    const id = this.nextId++;
    try { this.worker.postMessage({ id, type: 'prepare-save' }); } catch {}
  }

  async revisionCount(): Promise<number> {
    const response = await this.request({ type: 'revisionCount' });
    if (
      typeof response.revisionCount !== 'number' ||
      !Number.isInteger(response.revisionCount) ||
      response.revisionCount < 0
    ) {
      throw new ResidentWorkerFailureError('Document worker omitted a valid revision count');
    }
    return response.revisionCount;
  }

  async warm(hostModule = false): Promise<void> {
    if (!hostModule || !shipsWasmAsset) {
      await this.request({ type: 'warm' });
      return;
    }
    const response = this.request({ type: 'warm', hostModule: true });
    const postModule = (module: WebAssembly.Module | null): void => {
      if (this.terminalError) return;
      try {
        this.worker.postMessage({ type: 'editModule', module });
      } catch {
        try {
          this.worker.postMessage({ type: 'editModule', module: null });
        } catch {}
      }
    };
    void editWasmModule().then(postModule, () => postModule(null));
    await response;
  }

  async bootstrap(
    snapshot: YrsResidentWorkerSnapshot,
    extras: string,
    options: ResidentEngineWorkerLayoutOptions & ResidentEngineWorkerSnapshotOptions = {}
  ): Promise<ResidentEngineWorkerFrame> {
    if (options.opened && !this.openedHeapLimit) {
      throw new ResidentWorkerFailureError('Document worker has no opened document');
    }
    if (
      options.opened &&
      options.heapLimitBytes !== undefined &&
      options.heapLimitBytes !== this.openedHeapLimit?.bytes
    ) {
      throw new ResidentWorkerFailureError(
        'Document worker opened its document under another heap limit'
      );
    }
    const fontsRevision = snapshot.fontsRevision;
    const commandReplacement = this.commandSession && !options.opened;
    if (commandReplacement) this.fenceCommands();
    this.bootstrapped = true;
    for (const resolve of this.bootstrapWaiters.splice(0)) resolve();
    const keepSurfaces = this.keepSurfaces;
    this.keepSurfaces = false;
    const generation = ++this.bootstraps;
    const commandGeneration = this.commandGeneration;
    const pending = this.request(
      {
        type: 'bootstrap',
        snapshot,
        extras,
        expectedFrameEpoch: options.frameEpoch ?? 0,
        ...(options.layoutExtras !== undefined ? { layoutExtras: options.layoutExtras } : {}),
        ...(options.layoutReply ? { layoutReply: options.layoutReply } : {}),
        ...(options.headersFootersEpoch !== undefined ? { headersFootersEpoch: options.headersFootersEpoch } : {}),
        ...(options.displayWindow
          ? {
              displayWindow: options.displayWindow,
              ...(this.retainBuiltPages ? { retainBuiltPages: true } : {}),
            }
          : {}),
        ...(options.provisionalPages !== undefined
          ? { provisionalPages: options.provisionalPages }
          : {}),
        ...(keepSurfaces ? { keepSurfaces: true } : {}),
        ...(options.opened ? { opened: true } : {}),
        ...(options.heapLimitBytes !== undefined ? { heapLimitBytes: options.heapLimitBytes } : {}),
      },
      snapshotTransfers(snapshot)
    );
    this.recordSent(options.stateVector, fontsRevision);
    let response: DocxEngineWorkerResponse & { ok: true };
    try {
      response = await pending;
    } catch (error) {
      // The open it was queued behind failed, so the worker holds no document to bootstrap.
      if (options.opened && !this.openedHeapLimit && generation === this.bootstraps) {
        this.bootstrapped = false;
        this.remoteVector = null;
        this.appliedFontsRevision = null;
      }
      throw error;
    }
    const result = frameResult(response);
    if (commandReplacement) {
      if (generation !== this.bootstraps) {
        discardCommandPresentation(response.commandInitial?.frame);
        throw new SessionFailure('disposed', 'Worker command replacement was superseded');
      }
      const initial = response.commandInitial;
      if (!initial || !isCommandAck(initial) || initial.selection === undefined ||
        initial.editState === undefined || !initial.frame || initial.frame.baseRevision !== undefined) {
        discardCommandPresentation(initial?.frame);
        throw new SessionFailure('message', 'Worker replacement omitted its initial command state');
      }
      result.commandInitial = initial;
      this.commandInitialGenerations.set(initial, commandGeneration);
      this.commandIdentity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
      this.commandReplacementPending = false;
    }
    this.recordSync(response, fontsRevision);
    this.ready = true;
    this.revision = result.layoutRevision;
    return result;
  }

  async sync(
    snapshot: YrsResidentWorkerSnapshot,
    extras: string,
    expectedFrameEpoch: number,
    paintCaret = false,
    options: ResidentEngineWorkerLayoutOptions & ResidentEngineWorkerSnapshotOptions = {}
  ): Promise<ResidentEngineWorkerFrame> {
    const fontsRevision = snapshot.fontsRevision;
    const pending = this.request(
      {
        type: 'sync',
        snapshot,
        extras,
        expectedFrameEpoch,
        paintCaret,
        ...(options.layoutExtras !== undefined ? { layoutExtras: options.layoutExtras } : {}),
        ...(options.layoutReply ? { layoutReply: options.layoutReply } : {}),
        ...(options.headersFootersEpoch !== undefined ? { headersFootersEpoch: options.headersFootersEpoch } : {}),
        ...(options.provisionalPages !== undefined
          ? { provisionalPages: options.provisionalPages }
          : {}),
        ...(options.displayWindow
          ? {
              displayWindow: options.displayWindow,
              ...(this.retainBuiltPages ? { retainBuiltPages: true } : {}),
            }
          : {}),
      },
      snapshotTransfers(snapshot)
    );
    this.recordSent(options.stateVector, fontsRevision);
    const response = await pending;
    const result = frameResult(response);
    this.recordSync(response, fontsRevision);
    this.ready = true;
    this.revision = result.layoutRevision;
    return result;
  }

  /**
   * Lay out the rest of a provisional bootstrap layout: its frame and full
   * layout, or null when a later snapshot already replaced it.
   */
  async completeLayout(
    expectedFrameEpoch: number,
    paintCaret = false,
    sliceBlocks?: number
  ): Promise<ResidentEngineWorkerFrame | null> {
    const response = await this.request({
      type: 'completeLayout',
      expectedFrameEpoch,
      paintCaret,
      ...(sliceBlocks ? { sliceBlocks } : {}),
    });
    return response.frame ? frameResult(response) : null;
  }

  async buildFrame(
    extras: string,
    expectedFrameEpoch: number,
    paintCaret = false,
    displayWindow?: [number, number]
  ): Promise<ResidentEngineWorkerFrame> {
    const result = frameResult(
      await this.request({
        type: 'buildFrame',
        extras,
        expectedFrameEpoch,
        paintCaret,
        ...(displayWindow
          ? { displayWindow, ...(this.retainBuiltPages ? { retainBuiltPages: true } : {}) }
          : {}),
      })
    );
    return result;
  }

  /** Build unbuilt display pages; the reply frame carries them. */
  buildPages(
    pages: number[], expectedFrameEpoch: number, paintCaret?: boolean
  ): Promise<ResidentEngineWorkerFrame>;
  /** @internal */
  buildPages(
    pages: number[], expectedFrameEpoch: number, paintCaret: boolean, background: boolean
  ): Promise<ResidentEngineWorkerFrame | null>;
  async buildPages(
    pages: number[],
    expectedFrameEpoch: number,
    paintCaret = false,
    background = false
  ): Promise<ResidentEngineWorkerFrame | null> {
    const response = await this.request({
      type: 'buildPages', pages, expectedFrameEpoch, paintCaret,
      ...(background ? { background: true } : {}),
    });
    return background && response.pageBuildSuperseded ? null : frameResult(response);
  }

  async releasePages(
    pages: Array<{ index: number; pageId: string }>,
    expectedFrameEpoch: number,
    paintCaret = false
  ): Promise<ResidentEngineWorkerFrame | { superseded: true }> {
    const response = await this.request({
      type: 'releasePages',
      pages,
      expectedFrameEpoch,
      paintCaret,
    });
    return response.superseded ? { superseded: true } : frameResult(response);
  }

  async applyInput(
    text: string,
    selection: YrsSelection,
    expectedFrameEpoch: number,
    profile = false,
    paintCaret = false,
    displayWindow?: [number, number]
  ): Promise<ResidentEngineWorkerApplyResult | { applied: false }> {
    if (!this.ready) return { applied: false };
    try {
      const result = frameResult(
        await this.request({
          type: 'applyInput',
          text,
          selection,
          expectedFrameEpoch,
          profile,
          paintCaret,
          ...(displayWindow
            ? { displayWindow, ...(this.retainBuiltPages ? { retainBuiltPages: true } : {}) }
            : {}),
        })
      );
      return { applied: true, ...result };
    } catch (error) {
      if (inputUnavailable(error)) return { applied: false };
      throw error;
    }
  }

  async applyDelete(
    direction: 'backward' | 'forward',
    selection: YrsSelection,
    expectedFrameEpoch: number,
    profile = false,
    paintCaret = false,
    count = 1,
    displayWindow?: [number, number]
  ): Promise<ResidentEngineWorkerApplyResult | { applied: false }> {
    if (!this.ready) return { applied: false };
    try {
      const result = frameResult(
        await this.request({
          type: 'applyDelete',
          direction,
          count,
          selection,
          expectedFrameEpoch,
          profile,
          paintCaret,
          ...(displayWindow
            ? { displayWindow, ...(this.retainBuiltPages ? { retainBuiltPages: true } : {}) }
            : {}),
        })
      );
      return { applied: true, ...result };
    } catch (error) {
      if (inputUnavailable(error)) return { applied: false };
      throw error;
    }
  }

  /** Drop the worker-painted caret line by re-presenting the caret page's
   * retained raster. Fire-and-forget and idempotent. */
  eraseCaret(): void {
    if (this.terminalError) return;
    const id = this.nextId++;
    const message: DocxEngineWorkerRequest = { id, type: 'eraseCaret' };
    this.worker.postMessage(message);
  }

  invalidate(update: Uint8Array, selection: YrsSelection | null): void {
    if (this.terminalError) return;
    this.documentSequence += 1;
    this.ready = false;
    const owned = update.slice();
    const id = this.nextId++;
    const message: DocxEngineWorkerRequest = {
      id,
      type: 'applyUpdate',
      update: owned,
      selection,
    };
    this.worker.postMessage(message, [owned.buffer]);
  }

  async syncUpdate(update: Uint8Array, stateVector: Uint8Array): Promise<{
    version: string;
    stateVector: Uint8Array;
    repair: Uint8Array | null;
  }> {
    const owned = update.slice();
    const vector = stateVector.slice();
    const response = await this.request(
      { type: 'syncUpdate', update: owned, stateVector: vector },
      [owned.buffer, vector.buffer]
    );
    if (
      typeof response.version !== 'string' ||
      !(response.stateVector instanceof ArrayBuffer) ||
      (response.repair !== null && !(response.repair instanceof ArrayBuffer))
    ) {
      throw new ResidentWorkerFailureError('Document worker omitted the update acknowledgment');
    }
    return {
      version: response.version,
      stateVector: new Uint8Array(response.stateVector),
      repair: response.repair === null ? null : new Uint8Array(response.repair),
    };
  }

  async attachCanvases(
    pages: ResidentEngineOffscreenPage[],
    activePageIds: string[],
    devicePixelRatio: number,
    zoom: number,
    caretStyle: ResidentCaretPaintStyle
  ): Promise<void> {
    const canvases = pages.map((page) => page.canvas);
    await this.request(
      { type: 'attachCanvases', pages, activePageIds, devicePixelRatio, zoom, caretStyle },
      canvases
    );
  }

  destroy(): void {
    if (this.terminalError) return;
    const id = this.nextId++;
    const message: DocxEngineWorkerRequest = { id, type: 'destroy' };
    this.worker.postMessage(message);
    this.fail(Object.assign(new ResidentWorkerFailureError('Document worker was destroyed'), { code: 'disposed' }), false);
  }

  protected request(
    request: AwaitedRequest,
    transfer: Transferable[] = []
  ): Promise<DocxEngineWorkerResponse & { ok: true }> {
    if (this.terminalError) return Promise.reject(this.terminalError);
    if (this.commandReplacementPending &&
      (request.type === 'edit' || request.type === 'checkpoint' || request.type === 'requestFullFrame' ||
        request.type === 'commandUpdate' || request.type === 'buildPages' || request.type === 'commandViewport')) {
      return Promise.reject(new SessionFailure('disposed', 'Worker command document is being replaced'));
    }
    if (
      request.type === 'open' ||
      ((request.type === 'bootstrap' || request.type === 'sync') &&
        !request.snapshot.workerAuthoritative &&
        request.snapshot.state.byteLength > EMPTY_YRS_UPDATE_V1_BYTES &&
        (request.type !== 'bootstrap' || !request.opened)) ||
      request.type === 'applyInput' || request.type === 'applyDelete' ||
      (request.type === 'proposal' && request.operation.kind !== 'snapshot')
    ) this.documentSequence += 1;
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const first = this.pending.size === 0;
      this.pending.set(id, { type: request.type, resolve, reject });
      if (first || request.type === 'warm') this.armWatchdog();
      this.worker.postMessage({ ...request, id } as DocxEngineWorkerRequest, transfer);
    });
  }

  protected fenceCommands(): void {
    this.commandReplacementPending = true;
    this.commandGenerationValue += 1;
    this.commandIdentity = null;
    const failure = new SessionFailure('disposed', 'Worker command document was replaced');
    const listener = this.failureListener;
    this.failureListener = null;
    for (const [id, pending] of this.pending) {
      if (pending.type !== 'edit' && pending.type !== 'checkpoint' && pending.type !== 'requestFullFrame' &&
        pending.type !== 'commandUpdate' && pending.type !== 'buildPages' && pending.type !== 'commandViewport') continue;
      this.pending.delete(id);
      pending.reject(failure);
    }
    if (this.pending.size === 0) this.disarmWatchdog();
    listener?.(failure);
  }

  /**
   * Requests run in order, so once a snapshot is sent every later request
   * finds its state and fonts in the worker: the next sync can diff against
   * them before this one answers.
   */
  private recordSent(stateVector: Uint8Array | undefined, fontsRevision: number): void {
    if (this.terminalError) return;
    this.lastSnapshotId = this.nextId - 1;
    if (stateVector) this.remoteVector = stateVector.slice();
    this.appliedFontsRevision = fontsRevision;
  }

  /** Restarted by every message, so a queue of slow but answered requests never trips it. */
  private armWatchdog(): void {
    this.disarmWatchdog();
    // `warm` only loads the engine, which can take minutes on a slow line.
    const warming = [...this.pending.values()].some(({ type }) => type === 'warm');
    const limit = warming ? ENGINE_SILENCE_MS : RESIDENT_WORKER_SILENCE_MS;
    this.watchdog = setTimeout(() => {
      this.watchdog = null;
      const waiting = this.pending.values().next().value?.type ?? 'a request';
      const message = `Document worker did not answer ${waiting} within ${limit}ms`;
      this.fail(
        this.commandSession ? new SessionFailure('silence', message) : new ResidentWorkerFailureError(message)
      );
    }, limit);
  }

  private disarmWatchdog(): void {
    if (this.watchdog === null) return;
    clearTimeout(this.watchdog);
    this.watchdog = null;
  }

  /** Record a successfully applied bootstrap/sync payload's fonts revision.
   * The state vector is tracked centrally in `onmessage`. */
  private recordSync(
    response: DocxEngineWorkerResponse & { ok: true },
    fontsRevision: number
  ): void {
    if (response.id >= this.lastSnapshotId && response.id > this.lastFailedFontsSnapshotId) {
      this.appliedFontsRevision = fontsRevision;
    }
  }

  protected fail(error: Error, notify = true): void {
    const first = this.terminalError === null;
    this.terminalError = error;
    this.ready = false;
    this.disarmWatchdog();
    this.detachFontPackSource?.();
    this.worker.terminate();
    for (const pending of this.pending.values()) pending.reject(error);
    this.pending.clear();
    this.frameListeners.clear();
    this.collabListeners.clear();
    this.pipeListeners.clear();
    for (const resolve of this.bootstrapWaiters.splice(0)) resolve();
    if (notify && first) this.failureListener?.(error);
  }
}

class ResidentWorkerUnavailableError extends Error {}

/** The worker itself failed (crash, timeout, torn-down, corrupt reply). */
export class ResidentWorkerFailureError extends Error {}

/** The worker has no whole opened package to save. @internal */
export class DocxWorkerSaveUnavailableError extends ResidentWorkerFailureError {}

/** A whole source failed to open and the worker still holds the source cut it was to replace. @internal */
export class ResidentWorkerCutKeptError extends Error {}

/** The worker refused a read of a selection it cannot answer, such as one across stories; the session stays usable. @internal */
export class ResidentWorkerInvalidSelectionError extends Error {
  readonly code = 'invalid-selection' as const;
}

/** The worker refused a read over a table a concurrent undo left without its properties, grid or rows; the session stays usable. @internal */
export class ResidentWorkerTableUnavailableError extends Error {
  readonly code = 'table-unavailable' as const;
}

/** The worker trapped because its wasm memory could not grow any further. */
export class ResidentWorkerOutOfMemoryError extends ResidentWorkerUnavailableError {
  constructor(
    message: string,
    /** The worker's wasm memories when it trapped. */
    readonly memory: WasmModuleMemory[]
  ) {
    super(message);
  }
}

/** Input the worker could not take; running out of memory is left to the caller. */
function inputUnavailable(error: unknown): boolean {
  return (
    error instanceof ResidentWorkerUnavailableError &&
    !(error instanceof ResidentWorkerOutOfMemoryError)
  );
}

function residentWorkerError(message: string, unavailable = false): Error {
  return unavailable ? new ResidentWorkerUnavailableError(message) : new Error(message);
}

function snapshotTransfers(snapshot: YrsResidentWorkerSnapshot): Transferable[] {
  return [
    snapshot.state.buffer,
    ...snapshot.fonts.flatMap((font) => (font instanceof Uint8Array ? [font.buffer] : [])),
  ];
}

function frameResult(
  response: DocxEngineWorkerResponse & { ok: true }
): ResidentEngineWorkerFrame {
  if (!response.frame)
    throw new ResidentWorkerFailureError('Document worker response omitted its FrameDelta');
  if (!response.caret)
    throw new ResidentWorkerFailureError('Document worker response omitted its caret snapshot');
  if (response.selection === undefined) {
    throw new ResidentWorkerFailureError('Document worker response omitted its selection');
  }
  return {
    frame: new Uint8Array(response.frame),
    ...(response.pageFrames ? { pageFrames: response.pageFrames.map((frame) => new Uint8Array(frame)) } : {}),
    updates: (response.updates ?? []).map((update) => new Uint8Array(update)),
    engineMs: response.engineMs ?? 0,
    workerTotalMs: response.workerTotalMs ?? 0,
    engineProfile: response.engineProfile,
    caret: response.caret,
    selection: response.selection,
    selectionCursor: response.selectionCursor ?? null,
    caretPainted: response.caretPainted ?? false,
    replayMs: response.replayMs ?? 0,
    replayedPages: response.replayedPages ?? 0,
    layoutRevision: response.layoutRevision ?? 0,
    ...(response.documentVersion === undefined ? {} : { documentVersion: response.documentVersion }),
    ...(response.documentPreview === undefined ? {} : { documentPreview: response.documentPreview }),
    ...(response.documentAsOpened === undefined ? {} : { documentAsOpened: response.documentAsOpened }),
    deletedUnits: response.deletedUnits ?? 0,
    ...(response.layoutJson !== undefined ? { layoutJson: response.layoutJson } : {}),
    ...(response.layoutMeta !== undefined ? { layoutMeta: response.layoutMeta } : {}),
    ...(response.layoutProvisional ? { layoutProvisional: true } : {}),
  };
}

export function canUseResidentEngineWorker(): boolean {
  return typeof Worker !== 'undefined';
}

interface PreloadedWorker {
  client: ResidentEngineWorkerClient;
  factory: typeof Worker;
  ready: Promise<void> | null;
  owners: number;
  idleTimer: ReturnType<typeof setTimeout> | null;
  releaseTimer: ReturnType<typeof setTimeout> | null;
}

let preloadedWorker: PreloadedWorker | null = null;

function clearPreloadedWorkerTimers(worker: PreloadedWorker): void {
  if (worker.idleTimer !== null) clearTimeout(worker.idleTimer);
  if (worker.releaseTimer !== null) clearTimeout(worker.releaseTimer);
  worker.idleTimer = null;
  worker.releaseTimer = null;
}

function discardPreloadedWorker(worker: PreloadedWorker): void {
  if (preloadedWorker !== worker) return;
  preloadedWorker = null;
  clearPreloadedWorkerTimers(worker);
  worker.client.destroy();
}

/** @internal */
export function preloadResidentEngineWorker(): Promise<void> {
  if (!canUseResidentEngineWorker()) return Promise.resolve();
  if (
    preloadedWorker &&
    (preloadedWorker.factory !== Worker || preloadedWorker.client.hasFailed())
  ) {
    discardPreloadedWorker(preloadedWorker);
  }
  if (!preloadedWorker) {
    preloadedWorker = {
      client: new ResidentEngineWorkerClient(),
      factory: Worker,
      ready: null,
      owners: 0,
      idleTimer: null,
      releaseTimer: null,
    };
  }
  const worker = preloadedWorker;
  if (!worker.ready) {
    worker.ready = worker.client.warm().catch((error: unknown) => {
      if (worker.client.hasFailed()) discardPreloadedWorker(worker);
      else worker.ready = null;
      throw error;
    });
  }
  clearPreloadedWorkerTimers(worker);
  if (worker.owners === 0) {
    worker.idleTimer = setTimeout(() => discardPreloadedWorker(worker), RESIDENT_WORKER_SILENCE_MS);
  }
  return worker.ready;
}

/** @internal */
export function retainPreloadedResidentEngineWorker(): () => void {
  const worker = preloadedWorker;
  if (!worker) return () => {};
  clearPreloadedWorkerTimers(worker);
  worker.owners += 1;
  let released = false;
  return () => {
    if (released) return;
    released = true;
    worker.owners -= 1;
    if (worker.owners === 0 && preloadedWorker === worker) {
      worker.releaseTimer = setTimeout(() => discardPreloadedWorker(worker), 0);
    }
  };
}

/** @internal */
export function takePreloadedResidentEngineWorker(): ResidentEngineWorkerClient | null {
  const worker = preloadedWorker;
  if (!worker) return null;
  if (!canUseResidentEngineWorker() || worker.factory !== Worker || worker.client.hasFailed()) {
    discardPreloadedWorker(worker);
    return null;
  }
  preloadedWorker = null;
  clearPreloadedWorkerTimers(worker);
  return worker.client;
}
