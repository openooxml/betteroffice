import { getFontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import type { CollaborationPipeChannel } from '@betteroffice/shared/collaboration-pipe/main';
import { markEngineLoadError } from '@betteroffice/shared/office-session/engineLoad';
import type { XlsxPngOptions, XlsxPngTarget } from '../wasm/pngTarget';
import { REPLICA_RETIRED, pipeOpBuffers, type PipeCommandPayload, type PipeOutputBatch } from '@betteroffice/shared/collaboration-pipe/protocol';
import { isHostMessage } from '@betteroffice/shared/office-session/protocol';
import type { AwarenessCursor, AwarenessPeer } from '../collaboration/types';
import {
  createSessionClient, requestWasmCompile, type SessionClient,
} from '@betteroffice/shared/office-session/client';
import { createWorkerTransport, type SessionTransport } from '@betteroffice/shared/office-session/transport';
import { createSessionWorker } from './sessionWorker';
import { SessionFailure, type MethodPolicy, type Promisified } from '@betteroffice/shared/office-session/types';
import { PngExportError } from '@betteroffice/shared/office-session/pngExportError';
import { warnSaveWarnings, type SaveResult } from '@betteroffice/shared/office-session/saveWarnings';
import { wasmAssetUrl } from '../wasm/asset';
import { engineKind } from '../wasm/engine';
import type { FormulaLanguageOptions } from '../wasm/formulaLanguage';
import {
  createWorkbookSnapshotBuilder, initWasm, openWorkbookPeer,
  type OpenWorkbookOptions, type Viewport, type WorkbookCalculationContext, type WorkbookHandle,
} from '../wasm/loader';
import {
  WORKBOOK_SESSION_METHODS,
  WORKBOOK_SESSION_POLICIES,
  WorkbookPngUnavailableError,
  type WorkbookCollaborationPipeReply,
  type WorkbookFrame,
  type WorkbookFrameOptions,
  type WorkbookInitialPaint,
  type WorkbookPngReply,
  type WorkbookSessionEvents,
  type WorkbookSessionMethods,
  type WorkbookSessionOpenOptions,
  type WorkbookSessionOpenReply,
  type WorkbookSessionState,
  type WorkbookWireFrame,
} from './methods';
import {
  WORKBOOK_INTERNAL_SESSION_METHODS,
  stampPictureOp,
  workbookSessionInternals,
  type WorkbookInternalSessionMethods,
  type WorkbookReplayEnvelope,
} from './replay';
import { WorkbookPeerHydrationError } from './peerHydrationError';
import { workbookPeerSources as peerSources, type WorkbookPeerSource } from './clientInternals';
import type {
  CommandBasis, CommandIdentity, CommandStatus, WorkbookAck, WorkbookCommand,
  WorkbookCommandContext, WorkbookCommandFrame, WorkbookCommandSelection, WorkbookEditState,
  WorkbookSharedAck, WorkbookSharedWireAck,
} from './commandProtocol';
import { createWorkbookEditSession, type WorkbookEditSession } from './editSession';
import { runAfterEditsUntilPosted } from './postedReads';
import { type AsyncReplicaAdapter } from '../collaboration/asyncReplica';
import { sampleCalculationContext } from './calculationClock';
import { copyPicturePayload, createWorkbookSessionRecovery, workbookSessionRecovery } from './clientRecovery';
import { isWorkbookCalculationContextCommand } from '@betteroffice/shared/office-session/workbookCalculationContext';
import { workbookCollaborationClientLoader } from './collaborationLoader';
import type { FontDecoder } from '@betteroffice/shared/office-session/fontDecoder';
import { recordXlsxPaintFont, xlsxSessionPaint, type XlsxSessionPaint } from '@betteroffice/shared/office-session/xlsxSessionPaint';
import type { WorkbookSessionPaintMethods } from './workerPaint';

type Events = { [K in keyof WorkbookSessionEvents]: WorkbookSessionEvents[K] } & {
  peerOpened: { version: string; initialCalculation?: WorkbookCalculationContext | null };
  collaborationPipe: PipeOutputBatch<AwarenessPeer>[];
};
type Methods = WorkbookSessionMethods & WorkbookInternalSessionMethods & WorkbookSessionPaintMethods;
const wasmModules = new Map<string, WebAssembly.Module>();
const PEER_SNAPSHOT_BUDGET = { records: 256, bytes: 16 * 1024 } as const;
const PEER_SNAPSHOT_SLICE_MS = 8;

/**
 * Options for opening a workbook in a dedicated worker.
 * @experimental
 */
export interface OpenWorkbookSessionOptions extends OpenWorkbookOptions {
  worker?: () => Worker;
  wasm?: ArrayBuffer | WebAssembly.Module;
  png?: boolean;
  /** Retain source bytes and a compiled module for edit peer hydration. */
  retainPeerHydration?: boolean;
  /** Aborting closes the session worker while the open is still in flight. */
  signal?: AbortSignal;
  initialViewport?: WorkbookSessionOpenOptions['initialViewport'];
  includeEditState?: boolean;
  initialUpdate?: Uint8Array;
}

/**
 * Async workbook access and its current local projection.
 * @experimental
 */
export interface WorkbookSession {
  readonly pngExport?: boolean;
  readonly replica?: AsyncReplicaAdapter;
  bindCollaboration?(
    apply: (update: Uint8Array) => Promise<unknown>,
    applyChunks?: (updates: Uint8Array[]) => Promise<unknown>,
    applyPipe?: (payload: PipeCommandPayload<AwarenessCursor>) => Promise<unknown>
  ): () => void;
  readonly state: WorkbookSessionState;
  readonly initialPaint?: WorkbookInitialPaint;
  readonly commandIdentity: CommandIdentity;
  readonly confirmedBasis: CommandBasis;
  readonly throughSeq: number;
  readonly presentedThroughSeq: number;
  readonly editState: Readonly<Partial<WorkbookEditState>>;
  readonly selection: WorkbookCommandSelection | undefined;
  readonly editSession?: WorkbookEditSession;
  submit(command: WorkbookCommand): Promise<CommandStatus>;
  onAck(listener: (ack: WorkbookAck) => void): () => void;
  markPresented(frame: WorkbookCommandFrame | Pick<WorkbookCommandFrame, 'session' | 'incarnation' | 'coversThroughSeq'>): boolean;
  whenPresented(seq: number): Promise<void>;
  readonly call: Promisified<Omit<WorkbookSessionMethods,
    'open' | 'openRecovery' | 'dispose' | 'frame' | 'command' | 'edit' | 'checkpoint' | 'commandFrame' | 'decodeFontFace' |
    'renderPng' | 'printDisplayList'>> & {
    decodeFontFace: FontDecoder;
    renderPng(target: XlsxPngTarget, options?: XlsxPngOptions): Promise<Uint8Array>;
    printDisplayList(...args: Parameters<WorkbookHandle['printDisplayList']>): Promise<ReturnType<WorkbookHandle['printDisplayList']>>;
    command(command: WorkbookCommand): Promise<WorkbookAck>;
    /**
     * @experimental A newer `frame` call replaces a queued one, which rejects with an error
     * named `SessionSuperseded`.
     */
    frame(viewport: Viewport, options?: WorkbookFrameOptions): Promise<WorkbookFrame>;
  };
  /** saved bytes; each save warning is also emitted as a Node process warning on this thread. */
  save(): Promise<Uint8Array>;
  /** saved bytes with a warning for every part the save wrote differently from what the workbook holds. */
  saveWithWarnings(): Promise<SaveResult>;
  on<K extends keyof WorkbookSessionEvents>(
    name: K, listener: (payload: WorkbookSessionEvents[K]) => void
  ): () => void;
  onFailure(listener: (failure: SessionFailure) => void): () => void;
  readonly failure: SessionFailure | undefined;
  dispose(): Promise<void>;
}

function copyBytes(bytes: Uint8Array | ArrayBuffer): Uint8Array<ArrayBuffer> {
  return ArrayBuffer.isView(bytes)
    ? new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength).slice()
    : new Uint8Array(bytes).slice();
}

function decodeWorkbookFrame(frame: WorkbookWireFrame): WorkbookFrame {
  return {
    ...frame,
    displayList: JSON.parse(new TextDecoder().decode(frame.displayList)) as WorkbookFrame['displayList'],
  };
}

async function pngBytes(render: Promise<WorkbookPngReply>, onDiagnostic: XlsxPngOptions['onDiagnostic']): Promise<Uint8Array> {
  try {
    const reply = await render;
    if (!('png' in reply)) return new Uint8Array(reply);
    onDiagnostic?.(reply.diagnostic);
    return new Uint8Array(reply.png);
  }
  catch (error) {
    if (error instanceof Error && error.name === 'WorkbookPngUnavailableError') throw new WorkbookPngUnavailableError();
    if (error instanceof Error && error.name === 'PngExportError' && 'code' in error &&
      (error.code === 'canvas-unavailable' || error.code === 'canvas-too-large' || error.code === 'font-unavailable')) {
      throw new PngExportError(error.code, error.message);
    }
    throw error;
  }
}

function prepareOpen(bytes: Uint8Array | ArrayBuffer, options: OpenWorkbookSessionOptions): {
  document: ArrayBuffer;
  input: WorkbookSessionOpenOptions & { retainPeerHydration?: boolean } & FormulaLanguageOptions;
  transfer: Transferable[];
} {
  const document = copyBytes(bytes).buffer;
  const transfer: Transferable[] = [document];
  const calculation = options.calculation ?? (options.includeEditState && !options.retainPeerHydration && !options.collaborative
    ? sampleCalculationContext()
    : undefined);
  const fontCdn = getFontCdnConfiguration();
  const { formulaLocale }: FormulaLanguageOptions = options;
  const input: WorkbookSessionOpenOptions & { retainPeerHydration?: boolean } & FormulaLanguageOptions = {
    ...(fontCdn ? { fontCdn } : {}),
    collaborative: options.collaborative,
    clientId: options.clientId,
    calculation: calculation ? { ...calculation } : undefined,
    recalculate: options.recalculate,
    ...formulaLocale && { formulaLocale },
    retainPeerHydration: options.retainPeerHydration,
    initialViewport: options.initialViewport ? { ...options.initialViewport } : undefined,
    includeEditState: options.includeEditState,
    initialUpdate: options.initialUpdate?.slice(),
    png: options.png,
  };
  if (options.wasm instanceof ArrayBuffer ||
    Object.prototype.toString.call(options.wasm) === '[object ArrayBuffer]') {
    input.wasm = copyBytes(options.wasm as ArrayBuffer).buffer;
    transfer.push(input.wasm);
  } else if (options.wasm !== undefined) input.wasm = options.wasm;
  else if (!options.worker) input.wasm = wasmModules.get(wasmAssetUrl(options.png !== false).href);
  return { document, input, transfer };
}

async function openPeerFromSource(source: WorkbookPeerSource): Promise<WorkbookHandle> {
  if (!source.module) throw new WorkbookPeerHydrationError('missing-module',
    'Workbook peer hydration requires a worker-compiled module');
  await initWasm(source.module);
  if (source.disposed) throw new SessionFailure('disposed', 'Workbook session was disposed');
  if (source.hydration === undefined) throw new WorkbookPeerHydrationError('missing-hydration',
    'Workbook worker did not retain peer calculation state');
  if (source.snapshot) {
    const snapshot = source.snapshot;
    let builder: ReturnType<typeof createWorkbookSnapshotBuilder> | undefined;
    let peer: WorkbookHandle | undefined;
    try {
      const pinned = await snapshot.beginPeerSnapshot(PEER_SNAPSHOT_BUDGET.records, PEER_SNAPSHOT_BUDGET.bytes);
      if (pinned.version !== source.version || pinned.sequence !== source.sequence) {
        throw new Error('Workbook snapshot differs from retained peer hydration');
      }
      builder = createWorkbookSnapshotBuilder(source.options);
      for (;;) {
        if (source.disposed) throw new SessionFailure('disposed', 'Workbook session was disposed');
        const chunks = await snapshot.pullPeerSnapshot();
        if (chunks === undefined) break;
        for (const chunk of chunks) builder.push(new Uint8Array(chunk));
      }
      let ready = false;
      for (;;) {
        await new Promise<void>((resolve) => setTimeout(resolve, 0));
        const deadline = performance.now() + PEER_SNAPSHOT_SLICE_MS;
        do {
          if (source.disposed) throw new SessionFailure('disposed', 'Workbook session was disposed');
          ready = builder.advance(PEER_SNAPSHOT_BUDGET.records, PEER_SNAPSHOT_BUDGET.bytes);
        } while (!ready && performance.now() < deadline);
        if (ready) break;
      }
      peer = builder.finish();
      if (peer.version() !== pinned.version) throw new Error('Workbook snapshot peer version differs from worker');
      await snapshot.endPeerSnapshot(false);
      if (source.disposed) throw new SessionFailure('disposed', 'Workbook session was disposed');
      source.bytes = undefined;
      source.hydration = undefined;
      return peer;
    } catch (error) {
      try { peer?.dispose(); } catch {}
      try { await snapshot.endPeerSnapshot(true); } catch {}
      if (source.disposed) throw new SessionFailure('disposed', 'Workbook session was disposed');
      try {
        console.warn(`xlsx worker editor: snapshot hydration fell back: ${error instanceof Error ? error.message : String(error)}`);
      } catch {}
    } finally {
      try { builder?.dispose(); } catch {}
    }
  }
  if (source.bytes === undefined || source.hydration === undefined) {
    throw new WorkbookPeerHydrationError('missing-hydration',
      'Workbook worker did not retain peer source bytes or calculation state');
  }
  try { return openWorkbookPeer(source.bytes, source.options, source.hydration); } catch (error) {
    throw new WorkbookPeerHydrationError('missing-hydration',
      `Workbook worker supplied invalid peer hydration: ${error instanceof Error ? error.message : String(error)}`);
  }
}

/** @internal */
export function hydratePeer(session: WorkbookSession): Promise<WorkbookHandle> {
  const source = peerSources.get(session);
  if (!source) return Promise.reject(new TypeError('Workbook session does not retain peer hydration state'));
  if (source.disposed) return Promise.reject(new SessionFailure('disposed', 'Workbook session was disposed'));
  if (!source.pending) {
    const pending = openPeerFromSource(source);
    source.pending = pending;
    void pending.catch(() => {
      if (source.pending === pending) source.pending = undefined;
    });
  }
  return source.pending;
}

/**
 * Opens a worker session, transferring copies so caller buffers stay usable.
 * @experimental
 */
export async function openWorkbookSession(
  bytes: Uint8Array | ArrayBuffer,
  options: OpenWorkbookSessionOptions = {}
): Promise<WorkbookSession> {
  const transport = createWorkerTransport(
    options.worker ? options.worker() : createSessionWorker()
  );
  if (engineKind !== 'native' && !options.worker && options.wasm === undefined && options.png !== false &&
    !wasmModules.has(wasmAssetUrl().href)) {
    requestWasmCompile(transport);
  }
  return createWorkbookSession(bytes, options, transport);
}

export async function createWorkbookSession(
  bytes: Uint8Array | ArrayBuffer,
  options: OpenWorkbookSessionOptions,
  transport: SessionTransport
): Promise<WorkbookSession> {
  const endpoints = new Map<number, { receive: Parameters<CollaborationPipeChannel<AwarenessCursor, AwarenessPeer>['open']>[0];
    lost: (reason: string) => void }>();
  let nextProvider = 0;
  const receivePipe = (batches: PipeOutputBatch<AwarenessPeer>[]) => {
    for (const batch of batches) endpoints.get(batch.provider)?.receive(batch.out);
  };
  const losePipes = (reason: string) => {
    const active = [...endpoints.values()];
    endpoints.clear();
    for (const endpoint of active) endpoint.lost(reason);
  };
  const pipeTransport: SessionTransport = { ...transport, listen(listener) {
    return transport.listen((message) => {
      if (isHostMessage(message) && message.kind === 'reply') {
        const batches = (message as typeof message & WorkbookCollaborationPipeReply).collabPipe;
        if (batches) receivePipe(batches);
      }
      listener(message);
    });
  } };
  let document: ArrayBuffer;
  let input: WorkbookSessionOpenOptions & { sessionPaint?: true };
  let transfer: Transferable[];
  let client: SessionClient<Methods, Events>;
  let peerSource: WorkbookPeerSource | undefined;
  let rejectHydration: ((error: WorkbookPeerHydrationError) => void) | undefined;
  let hydrationFailure: Promise<never> | undefined;
  let recoverySource: Uint8Array | undefined;
  const paintFrames = (options as Record<symbol, unknown>)[xlsxSessionPaint] === true
    ? new WeakMap<WorkbookFrame['displayList'], ArrayBuffer>() : undefined;
  const decodeFrame = paintFrames ? (wire: WorkbookWireFrame) => {
    const frame = decodeWorkbookFrame(wire);
    paintFrames.set(frame.displayList, wire.displayList);
    return frame;
  } : decodeWorkbookFrame;
  try {
    ({ document, input, transfer } = prepareOpen(bytes, options));
    if (paintFrames) input.sessionPaint = true;
    if (options.includeEditState && !options.retainPeerHydration && !input.collaborative) {
      recoverySource = new Uint8Array(document).slice();
    }
    if (options.retainPeerHydration) {
      hydrationFailure = new Promise<never>((_, reject) => { rejectHydration = reject; });
      void hydrationFailure.catch(() => {});
      peerSource = {
        bytes: new Uint8Array(document).slice(),
        options: {
          collaborative: input.collaborative, clientId: input.clientId, calculation: input.calculation,
        },
        module: input.wasm instanceof WebAssembly.Module ? input.wasm : undefined,
        disposed: false,
      };
    }
    const methods = { ...WORKBOOK_SESSION_METHODS, ...WORKBOOK_INTERNAL_SESSION_METHODS };
    if (paintFrames) Object.assign(methods, { paintSessionFrame: true });
    client = createSessionClient<Methods, Events>(pipeTransport, {
      methods: methods as { readonly [K in keyof Methods]: true },
      onWasmModuleMessage: ({ url, module, hydration, version, sequence }) => {
        if (url !== wasmAssetUrl(options.png !== false).href) return;
        if (peerSource) {
          if (hydration === undefined) {
            rejectHydration!(new WorkbookPeerHydrationError('missing-hydration',
              'Workbook worker did not retain peer calculation state'));
            return;
          }
          if (typeof version !== 'string' || typeof sequence !== 'number' ||
            !Number.isSafeInteger(sequence) || sequence < 0) {
            rejectHydration!(new WorkbookPeerHydrationError('missing-hydration',
              'Workbook worker hydration is missing its committed version or sequence'));
            return;
          }
          peerSource.module = module;
          peerSource.hydration = hydration;
          peerSource.version = version;
          peerSource.sequence = sequence;
        }
        if (options.wasm === undefined && !options.worker && !wasmModules.has(url)) {
          wasmModules.set(url, module);
        }
      },
    });
  } catch (error) {
    try { transport.close(); } catch {}
    throw error;
  }
  let state: WorkbookSessionState;
  let commandContext: WorkbookCommandContext | undefined;
  let initialVersion: string | undefined;
  let initialPaint: WorkbookInitialPaint | undefined;
  let openedEditState: WorkbookEditState | undefined;
  let openedSelection: WorkbookCommandSelection | undefined;
  let pngExport = false;
  let clientId: number | undefined;
  let collaboration: typeof import('./collaborationClient') | undefined;
  if (peerSource) client.on('peerOpened', (opened) => {
    initialVersion = opened.version;
    if (peerSource) peerSource.initialCalculation = opened.initialCalculation;
  });
  client.on('collaborationPipe', receivePipe);
  client.on('changed', (change) => { state = { ...state, ...change }; });
  client.onFailure(() => { state = { ...state, stage: 'failed' }; losePipes('Collaboration worker failed'); });
  const signal = options.signal;
  let rejectCollaborationLoad: ((error: SessionFailure) => void) | undefined;
  const abort = () => {
    rejectCollaborationLoad?.(new SessionFailure('disposed', 'Session was disposed'));
    if (peerSource) peerSource.disposed = true;
    void client.dispose().catch(() => {});
    try { transport.close(); } catch {}
  };
  try {
    signal?.addEventListener('abort', abort, { once: true });
    if (signal?.aborted) abort();
    const opening = client.callWithTransfer('open', [document, input], transfer);
    const reply: WorkbookSessionOpenReply = await (hydrationFailure ? Promise.race([opening, hydrationFailure]) : opening);
    const { commandContext: openedCommands, initialPaint: paint, clientId: replicaId,
      editState: edits, selection: selected, pngExport: png, ...projection } = reply;
    pngExport = png === true;
    if (paint) initialPaint = { ...paint, frame: { ...paint.frame, ...decodeFrame(paint.frame) } };
    openedEditState = edits ?? paint?.editState;
    openedSelection = selected;
    clientId = replicaId;
    commandContext = openedCommands;
    initialVersion ??= openedCommands?.basis.version;
    state = projection;
    if (client.failure) throw client.failure;
    if (clientId !== undefined && !peerSource) {
      const stopped = new Promise<never>((_, reject) => { rejectCollaborationLoad = reject; });
      const offFailure = client.onFailure((error) => rejectCollaborationLoad?.(error));
      try { collaboration = await Promise.race([workbookCollaborationClientLoader.load(), stopped]); }
      finally { offFailure(); rejectCollaborationLoad = undefined; }
    }
    if (client.failure) throw client.failure;
    if (signal?.aborted) throw new SessionFailure('disposed', 'Session was disposed');
    if (peerSource && !peerSource.module) {
      throw new WorkbookPeerHydrationError('missing-module',
        'Workbook worker did not retain a compiled module for peer hydration');
    }
    if (peerSource && peerSource.hydration === undefined) {
      throw new WorkbookPeerHydrationError('missing-hydration',
        'Workbook worker did not retain peer calculation state');
    }
  } catch (error) {
    // Silence while opening, before the worker has shared its engine: the download stalled.
    if (error instanceof SessionFailure && error.code === 'silence' && engineKind !== 'native' && !options.worker && !peerSource &&
      !input.wasm && !wasmModules.has(wasmAssetUrl(input.png !== false).href)) markEngineLoadError(error);
    await client.dispose();
    throw error;
  } finally { signal?.removeEventListener('abort', abort); }

  const calls = { ...client.call };
  for (const method of Object.keys(WORKBOOK_SESSION_METHODS) as (keyof WorkbookSessionMethods)[]) {
    Object.defineProperty(calls, method, { value: (...args: unknown[]) => {
      if (method === 'command' && (peerSource || workbookSessionInternals.get(session)?.editPeerAttached)) {
        return Promise.reject(new Error('Workbook commands require a session without an edit peer'));
      }
      if (method === 'applyEdits' && commandMode) {
        return Promise.reject(new Error('Workbook command sessions require command batches'));
      }
      if (peerSource || workbookSessionInternals.get(session)?.editPeerAttached) {
        const configured = WORKBOOK_SESSION_POLICIES[method];
        const policy = typeof configured === 'function'
          ? (configured as (...args: unknown[]) => MethodPolicy)(...args) : configured;
        if (policy.mutates) {
          if (peerSource) {
            return Promise.reject(new WorkbookPeerHydrationError('mutation-outside-replay',
              `Cannot call ${method} outside workbook edit-peer replay in retained hydration mode`));
          }
          return Promise.reject(new Error(`Cannot call ${method} while a workbook edit peer is attached`));
        }
      }
      const call = client.call[method] as (...args: unknown[]) => Promise<unknown>;
      try {
        if (method === 'renderPng') {
          const { onDiagnostic, ...options } = (args[1] ?? {}) as XlsxPngOptions;
          args = [...structuredClone([args[0], options])];
          if (onDiagnostic) args[1] = { ...args[1] as XlsxPngOptions, onDiagnostic };
        } else if (method === 'exportStructured' || method === 'exportMarkdown' || method === 'printDisplayList') {
          args = structuredClone(args);
        }
      } catch (error) { return Promise.reject(error); }
      if (method === 'renderPng') return runAfterEditsUntilPosted(edits, () => call(...args));
      return edits.runAfterEdits(() => call(...args));
    } });
  }
  const {
    version, listDefinedNames, readConditionalFormats, readDataValidations, readSheetLayout, readCells, findText, validateEdits, applyEdits, frame,
    sheetView, cellGeometry, selectionData, cellInputs, translateFormulas, captureFormat, sheets, calculationStatus, mediaBytes, saveWithWarnings,
    renderPng, renderPngFonts, exportStructured, exportMarkdown, printDisplayList,
    collaborationStateVector, collaborationStateAsUpdate,
  } = calls;
  const commandIdentity: CommandIdentity = Object.freeze(commandContext ? {
    session: commandContext.session, incarnation: commandContext.incarnation,
  } : { session: '', incarnation: '' });
  let commandMode = false;
  let selectionPublished = openedSelection !== undefined;
  const basis = commandContext?.basis ?? { epoch: 1, version: initialVersion ?? '' };
  let recoveryFailure: SessionFailure | undefined;
  const recoveryFailureListeners = new Set<(failure: SessionFailure) => void>();
  const recovery = recoverySource ? createWorkbookSessionRecovery(recoverySource,
    { ...options, calculation: input.calculation },
    async (allowed) => {
      const dispatched = await edits.runAfterEdits(() => Promise.resolve({
        reply: allowed() ? client.call.checkpoint(true) : undefined,
      }));
      return dispatched.reply;
    }, basis.epoch, options.calculation === undefined, initialVersion, (error) => {
      if (recoveryFailure || client.failure || edits.failure) return;
      recoveryFailure = error instanceof SessionFailure ? error : Object.assign(new SessionFailure('message',
        `Workbook recovery checkpoint failed: ${error instanceof Error ? error.message : String(error)}`), { cause: error });
      for (const listener of [...recoveryFailureListeners]) { try { listener(recoveryFailure); } catch {} }
    }) : undefined;
  recoverySource = undefined;
  function decodeAck(reply: WorkbookSharedWireAck): WorkbookSharedAck {
    const { frame: paint, compatibility, ...receipt } = reply;
    const decoded: WorkbookSharedAck = { ...receipt,
      ...(paint ? { frame: { ...paint, payload: { ...paint.payload, ...decodeFrame(paint.payload) } } } : {}) };
    if (compatibility) {
      const { frame, ...status } = compatibility;
      decoded.compatibility = { ...status,
        ...(frame ? { frame: { ...frame, ...decodeFrame(frame) } } : {}) };
    }
    return decoded;
  }
  const edits: WorkbookEditSession = createWorkbookEditSession({ identity: commandIdentity,
    onAdmit: recovery ? (input) => recovery.admit(input) : undefined,
    normalizePayload: recovery?.normalizePayload,
    connection: {
      initial: { session: commandIdentity.session, incarnation: 1, epoch: basis.epoch,
        throughSeq: 0, version: 0, engineVersion: basis.version, outcomes: [],
        ...(openedEditState ? { editState: openedEditState } : {}),
        ...(openedSelection ? { selection: openedSelection } : {}),
        ...(initialPaint ? { frame: { coversThroughSeq: 0, revision: initialPaint.frame.epoch,
          payload: initialPaint.frame } } : {}) },
      client: {
        call: { edit: async (input) => {
          const { compatibility, payload } = input.payload;
          const picture = input.kind === 'addPicture' ? copyPicturePayload(payload) : undefined;
          if (!compatibility || compatibility.kind === 'applyUpdate' || compatibility.kind === 'collabPipe') {
            if (picture) {
              const edit = { ...input, payload: { ...input.payload, payload: picture.payload } };
              return decodeAck(await client.callWithTransfer('edit', [edit], [picture.buffer]));
            }
            const transfer = input.kind === 'collabPipe' && 'ops' in payload ? pipeOpBuffers(payload.ops) : [];
            return decodeAck(await client.callWithTransfer('edit', [input], transfer));
          }
          const reply = picture ? await client.callWithTransfer('command',
            [{ ...compatibility, payload: picture.payload } as WorkbookCommand], [picture.buffer])
            : await client.call.command(compatibility);
          if (!reply.shared) throw new Error('Workbook command omitted shared acknowledgement');
          return decodeAck(reply.shared);
        },
          checkpoint: () => client.call.checkpoint() },
        get failure() { return client.failure ?? recoveryFailure; },
        onFailure: (listener) => {
          recoveryFailureListeners.add(listener);
          const off = client.onFailure(listener);
          return () => { recoveryFailureListeners.delete(listener); off(); };
        },
        dispose: () => client.dispose(),
      },
    },
    enqueue: (callback) => { callback(); },
    requestFullFrame: async () => {
      const paint = await client.call.commandFrame();
      return { session: commandIdentity.session, incarnation: 1, epoch: basis.epoch,
        throughSeq: edits.state.throughSeq, version: edits.state.version, engineVersion: edits.engineVersion,
        outcomes: [], ...(paint ? { frame: { ...paint, payload: { ...paint.payload, ...decodeFrame(paint.payload) } } } : {}) };
    },
  });
  edits.onFailure(() => { state = { ...state, stage: 'failed' }; losePipes('Collaboration worker failed'); });
  edits.onAck((ack) => {
    recovery?.acknowledge(ack);
    if (ack.selection && (selectionPublished ||
      ack.statuses.some((status) => status.status === 'applied' || status.status === 'noop'))) selectionPublished = true;
  });
  edits.subscribe((current) => {
    if (current.editState) state = { ...state,
      ...(current.editState.activeSheet === undefined ? {} : { activeSheet: current.editState.activeSheet }),
      ...(current.editState.sheets === undefined ? {} : { sheets: current.editState.sheets }) };
  });
  async function command(input: WorkbookCommand): Promise<WorkbookAck> {
    commandMode = true;
    if (peerSource || workbookSessionInternals.get(session)?.editPeerAttached) {
      throw new Error('Workbook commands require a session without an edit peer');
    }
    if (recovery && isWorkbookCalculationContextCommand(input.kind)) {
      input = { ...input, payload: recovery.stampCalculationClear(input.payload) } as WorkbookCommand;
    }
    return edits.command(input);
  }
  const session: WorkbookSession = {
    pngExport,
    get state() { return state; },
    initialPaint,
    commandIdentity,
    get confirmedBasis(): CommandBasis { return Object.freeze({ epoch: edits.state.epoch, version: edits.engineVersion }); },
    get throughSeq() { return edits.state.throughSeq; },
    get presentedThroughSeq() { return Math.max(0, edits.state.presentedThroughSeq); },
    get editState() { return edits.state.editState ?? {}; },
    get selection() { return selectionPublished ? edits.state.selection : undefined; },
    editSession: edits,
    submit: async (input) => {
      const ack = await command(input);
      const status = ack.statuses.find((entry) => entry.seq === input.seq);
      if (!status) throw new Error(`Workbook acknowledgement omitted sequence ${input.seq}`);
      return status;
    },
    onAck: (listener) => edits.onAck(listener),
    markPresented: (paint) => edits.markPresented(paint),
    whenPresented: async (seq) => {
      if (!Number.isSafeInteger(seq) || seq < 0) return Promise.reject(new RangeError('Invalid presentation sequence'));
      if (client.failure || edits.failure) throw client.failure ?? edits.failure;
      if (seq === 0 && !initialPaint) return;
      if (await edits.whenPresented(seq) !== 'presented') {
        throw client.failure ?? edits.failure ?? new SessionFailure('disposed', 'Presentation was dropped');
      }
    },
    call: {
      decodeFontFace: (bytes, options) => calls.decodeFontFace(bytes as ArrayBuffer, options),
      version, listDefinedNames, readConditionalFormats, readDataValidations, readSheetLayout, readCells, findText, validateEdits, applyEdits, sheetView,
      cellGeometry, selectionData, cellInputs, translateFormulas, captureFormat, sheets, calculationStatus, mediaBytes, command, exportStructured, exportMarkdown,
      save: async () => {
        const { bytes, warnings } = await saveWithWarnings();
        warnSaveWarnings(warnings);
        return bytes;
      },
      saveWithWarnings,
      collaborationStateVector, collaborationStateAsUpdate,
      renderPng: (target, options = {}) => {
        const { signal, onDiagnostic, ...wire } = options;
        if (signal?.aborted) return Promise.reject(signal.reason);
        return pngBytes(renderPng(target, wire), onDiagnostic).then((bytes) => { signal?.throwIfAborted(); return bytes; });
      },
      renderPngFonts: (target, options = {}) => {
        const { fonts: _fonts, ...wire } = options as XlsxPngOptions;
        delete (wire as XlsxPngOptions).signal;
        delete (wire as XlsxPngOptions).onDiagnostic;
        return renderPngFonts(target, wire);
      },
      printDisplayList: async (...args) => JSON.parse(new TextDecoder().decode(await printDisplayList(...args))),
      frame: async (viewport, options) => decodeFrame(await frame(viewport, options)),
    },
    save: async () => {
      const { bytes, warnings } = await saveWithWarnings();
      warnSaveWarnings(warnings);
      return new Uint8Array(bytes);
    },
    saveWithWarnings: async () => {
      const { bytes, warnings } = await saveWithWarnings();
      return { bytes: new Uint8Array(bytes), warnings };
    },
    on: (name, listener) => client.on(name, listener),
    onFailure: (listener) => edits.onFailure(listener),
    get failure() { return edits.failure ?? client.failure; },
    dispose: () => {
      if (peerSource) peerSource.disposed = true;
      losePipes(REPLICA_RETIRED);
      recovery?.dispose();
      return edits.dispose();
    },
  };
  if (paintFrames) {
    const fonts = recordXlsxPaintFont.retain();
    const paint: XlsxSessionPaint = {
      fonts,
      paint(list, request, transfer) {
        const frame = paintFrames.get(list);
        if (!frame) throw new Error('The XLSX session did not build this frame');
        return client.callWithTransfer('paintSessionFrame', [frame, request], transfer);
      },
    };
    const dispose = session.dispose;
    session.dispose = () => { fonts.dispose(); return dispose(); };
    session.onFailure(() => fonts.dispose());
    Object.defineProperty(session, xlsxSessionPaint, { value: paint });
  }
  if (clientId !== undefined && !peerSource) {
    const { attachCollaborationPipe, createAsyncCollaborationReplica } = collaboration!;
    let applyRemote: ((update: Uint8Array) => Promise<unknown>) | undefined;
    let applyRemoteChunks: ((updates: Uint8Array[]) => Promise<unknown>) | undefined;
    let applyRemotePipe: ((payload: PipeCommandPayload<AwarenessCursor>) => Promise<unknown>) | undefined;
    const submitUpdates = async (updates: Uint8Array[]) => {
      const [update, ...rest] = updates.map((chunk) => chunk.slice());
      const ticket = edits.submit('applyUpdate', { payload: { update: update!, ...rest.length ? { updates: rest } : {} } },
        { lane: 'collab', fence: true });
      const ack = await ticket.ack;
      if (ack.status !== 'applied' && ack.status !== 'noop') throw new Error(ack.reason ?? 'Remote update refused');
      const refused = (ack.workbook?.result as { refusedUpdate?: string } | undefined)?.refusedUpdate;
      if (refused) throw new Error(refused);
      return ack;
    };
    const replica = createAsyncCollaborationReplica({ clientId,
      encodeStateVector: () => collaborationStateVector(),
      encodeStateAsUpdate: (remoteStateVector) => collaborationStateAsUpdate(remoteStateVector?.slice()),
      applyUpdate: async (update) => {
        if (applyRemote) return applyRemote(update.slice());
        return submitUpdates([update]);
      },
      applyUpdateChunks: async (updates) => {
        if (updates.length === 0) throw new RangeError('applyUpdateChunks requires at least one update');
        if (applyRemoteChunks) return applyRemoteChunks(updates.map((update) => update.slice()));
        if (!applyRemote) return submitUpdates([...updates]);
        let last: unknown;
        for (const update of updates) last = await applyRemote(update.slice());
        return last;
      },
      onUpdate: (listener) => client.on('collaborationUpdate', ({ update, origin }) => listener(update.slice(), origin)),
    });
    const channel: CollaborationPipeChannel<AwarenessCursor, AwarenessPeer> = {
      open(receive, lost) {
        const provider = ++nextProvider;
        endpoints.set(provider, { receive, lost });
        return {
          async post(ops) {
            if (!endpoints.has(provider) || session.failure) throw new Error(REPLICA_RETIRED);
            const payload = { provider, ops };
            if (applyRemotePipe) return applyRemotePipe(payload);
            const outcome = await edits.submit('collabPipe', { payload }, { lane: 'collab', fence: true }).ack;
            if (outcome.status !== 'applied' && outcome.status !== 'noop') throw new Error(outcome.reason ?? 'Collaboration pipe refused');
            return outcome;
          },
          close: () => { endpoints.delete(provider); },
        };
      },
    };
    attachCollaborationPipe(replica, channel);
    Object.defineProperty(session, 'replica', { value: replica, enumerable: true });
    session.bindCollaboration = (apply, applyChunks, applyPipe) => {
      applyRemote = apply;
      applyRemoteChunks = applyChunks;
      applyRemotePipe = applyPipe;
      attachCollaborationPipe(replica, applyPipe ? channel : undefined);
      return () => {
        if (applyRemote !== apply) return;
        applyRemote = undefined;
        applyRemoteChunks = undefined;
        applyRemotePipe = undefined;
        attachCollaborationPipe(replica, channel);
      };
    };
  }
  const replay = async (envelope: WorkbookReplayEnvelope) => {
    const reply = await client.call.replay(envelope).catch((error: unknown) => {
      if (error instanceof Error && error.name === 'WorkbookPeerHydrationError') {
        throw new WorkbookPeerHydrationError('mutation-outside-replay', error.message);
      }
      throw error;
    });
    if (envelope.op.method === 'setActiveSheet') {
      state = { ...state, activeSheet: envelope.op.args[0] };
    } else if (reply.result !== null && typeof reply.result === 'object' && 'sheetInfo' in reply.result) {
      const info = reply.result.sheetInfo;
      state = {
        ...state, activeSheet: info.activeSheet,
        sheets: info.sheetIds.map((id, index) => ({ id, index, name: info.sheetNames[index] })),
      };
    }
    return reply;
  };
  const source = peerSource;
  if (source) source.snapshot = {
    beginPeerSnapshot: (...args) => client.call.beginPeerSnapshot(...args),
    pullPeerSnapshot: () => client.call.pullPeerSnapshot(),
    endPeerSnapshot: (discard) => client.call.endPeerSnapshot(discard),
  };
  const attachPeer = source ? async (peerVersion: string) => {
    try {
      await client.call.attachPeer(peerVersion, source.sequence!);
    } catch (error) {
      if (error instanceof Error && error.name === 'WorkbookPeerHydrationError') {
        throw new WorkbookPeerHydrationError('version-mismatch', error.message);
      }
      throw error;
    }
  } : undefined;
  workbookSessionInternals.set(session, {
    replay, initialVersion: peerSource?.version ?? initialVersion, attachPeer,
    detachPeer: source ? () => client.call.detachPeer() : undefined, editPeerAttached: false,
    cellInput: source ? async (sheet, row, col) => {
      let column = '';
      for (let at = col + 1; at > 0; at = Math.floor((at - 1) / 26)) {
        column = String.fromCharCode(65 + (at - 1) % 26) + column;
      }
      return (await client.call.cellInputs(sheet, `${column}${row + 1}`)).cells[0]?.[0]?.input ?? '';
    } : undefined,
    preview: source ? async (viewport, sheet, ops) => {
      if (ops.some((op) => op.method === 'addPicture')) throw new TypeError('A picture has no preview before it is inserted');
      return decodeFrame(await client.call.preview(viewport, sheet, ops.map(stampPictureOp)));
    } : undefined,
    readProposals: () => edits.runAfterEdits(() => client.call.readProposals()),
    get initialCalculation() { return source?.initialCalculation; },
  });
  if (peerSource) peerSources.set(session, peerSource);
  if (recovery) workbookSessionRecovery.set(session, recovery.recovery);
  return session;
}

