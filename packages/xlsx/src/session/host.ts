import type { CollaborationPipeHost } from '@betteroffice/shared/collaboration-pipe/worker';
import { ownedBuffer, type PipeCommandPayload, type PipeOutputBatch } from '@betteroffice/shared/collaboration-pipe/protocol';
import type { PngPictureUnavailableDiagnostic } from '@betteroffice/shared/office-session/pngExportError';
import type { AwarenessCursor, AwarenessPeer } from '../collaboration/types';
import { createSessionHost, type SessionHost } from '@betteroffice/shared/office-session/host';
import { engineStartError } from '@betteroffice/shared/office-session/engineSupport';
import { setFontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import { deferReply, isHostMessage, transferable } from '@betteroffice/shared/office-session/protocol';
import { canvasUnavailable } from '../render/png';
import { applySharedState } from '@betteroffice/shared/office-session/sharedState';
import type { SessionTransport } from '@betteroffice/shared/office-session/transport';
import { SessionFailure, type MethodHandlers, type MethodPolicies, type MethodPolicy } from '@betteroffice/shared/office-session/types';
import type { XlsxEditRefusal } from '../edits';
import type { XlsxExportOptions, XlsxExportResult, XlsxStructuredContent } from '../exports';
import { wasmAssetUrl } from '../wasm/asset';
import type { FormulaLanguageOptions } from '../wasm/formulaLanguage';
import {
  decodeFontFace, engineAllocationFailure, initWasm, isPngExportAvailable, openWorkbook, openWorkbookPeer, StaleProposalError, workbookDisplayListJson, workbookPeerHydration,
  workbookPeerSnapshot, workbookRecoveryCheckpoint,
  openWorkbookRecoveryCheckpoint, adoptWorkbookPeerVersion, translateFormulasOn,
  type SheetInfo, type WorkbookCalculationContext, type WorkbookHandle,
  type Viewport, type WasmInitOptions,
} from '../wasm/loader';
import type { XlsxPngTarget } from '../wasm/pngTarget';
import { workbookPngFonts } from '../wasm/pngDisplayList';
import { localNowSerial } from './calculationClock';
import { settledDisplayListJson } from './settledFrame';
import { createWorkbookCommandState, hasEngineBatchEdit, projectEditState, translateStructureEditResult, translateWorkbookSheetIds, withStructureEditTargets, type WorkbookCommandState } from './commandHandlers';
import { createWorkbookCommandHost } from './commandHost';
import { isWorkbookCommandFrameRequest, WorkbookCommandRefusal } from './commandProtocol';
import {
  WORKBOOK_SESSION_POLICIES,
  type WorkbookPngOptions,
  type WorkbookPngReply,
  type WorkbookCollaborationPipeReply,
  type WorkbookSessionEvents,
  type WorkbookSessionMethods,
  type WorkbookSheetSummary,
} from './methods';
import {
  applyWorkbookReplayOp,
  findStructureEdit,
  hasLayoutEdit,
  validateWorkbookReplayEnvelope,
  workbookReplayRefused,
  WORKBOOK_INTERNAL_SESSION_POLICIES,
  type WorkbookInternalSessionMethods,
  type WorkbookReplayEnvelope,
} from './replay';
import { WorkbookPeerHydrationError } from './peerHydrationError';
import { decodeWorkbookRecovery, isCollaborativeWorkbookRecovery, restoreWorkbookCommandState, type WorkbookRecovery } from './recovery';
import { isEngineTrap, nativeBudgetFailure } from '@betteroffice/shared/office-session/trap';
import type { WorkbookSessionPainter, WorkbookSessionPaintMethods } from './workerPaint';

type Events = { [K in keyof WorkbookSessionEvents]: WorkbookSessionEvents[K] } & {
  peerOpened: { version: string; initialCalculation?: WorkbookCalculationContext | null };
  collaborationPipe: PipeOutputBatch<AwarenessPeer>[];
};
type Methods = WorkbookSessionMethods & WorkbookInternalSessionMethods & WorkbookSessionPaintMethods;
export const workbookCollaborationHostLoader = { load: () => import('./collaborationHost') };

/** A worker preview the engine refused; the refusal and its failure code cross the session with it. */
class WorkbookPreviewRefusal extends Error {
  readonly code: string;

  constructor(readonly refusal: unknown) {
    super(`Preview refused: ${JSON.stringify(refusal)}`);
    this.name = 'WorkbookPreviewRefusal';
    const failure = (refusal as { failure?: { code?: unknown } }).failure;
    this.code = typeof failure?.code === 'string' ? failure.code : 'refused';
  }
}

function sheets(info: SheetInfo): WorkbookSheetSummary[] {
  return info.sheetIds.map((id, index) => ({ id, index, name: info.sheetNames[index] }));
}

function commandId(): string {
  const bytes = globalThis.crypto.getRandomValues(new Uint8Array(16));
  return Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
}

export function createWorkbookSessionHost(
  transport: SessionTransport,
  options: {
    initWasm?: (source?: ArrayBuffer | WebAssembly.Module, options?: WasmInitOptions) => Promise<void>;
    wasmModule?(): WebAssembly.Module | undefined;
    paintFonts?: Pick<FontFaceSet, 'add' | 'delete'>;
  } = {}
): SessionHost<Events> {
  let handle: WorkbookHandle | undefined;
  let disposed = false;
  let enginePng: boolean | undefined;
  let version = 0;
  let dirty = false;
  let epoch = 0;
  let sequence = 0;
  let revision = 0;
  let retainedHydration = false;
  let peerAttached = false;
  const commandIdentity = { session: commandId(), incarnation: commandId() };
  let commands: WorkbookCommandState | undefined;
  let commandHost: ReturnType<typeof createWorkbookCommandHost> | undefined;
  let painter: WorkbookSessionPainter | undefined;
  let collaborative = false;
  let offUpdates = () => {};
  let pipe: CollaborationPipeHost<AwarenessCursor, AwarenessPeer> | undefined;
  let pipeOutputTimer: ReturnType<typeof setTimeout> | undefined;
  let previewSource: { bytes: Uint8Array; hydration: string } | undefined;
  let peerSnapshot: {
    version: string; sequence: number; records: number; bytes: number; pending?: Uint8Array;
  } | undefined;
  const committed: WorkbookReplayEnvelope[] = [];
  const encoder = new TextEncoder();

  function schedulePipeOutput(): void {
    if (disposed || pipeOutputTimer !== undefined) return;
    pipeOutputTimer = setTimeout(() => {
      pipeOutputTimer = undefined;
      const output = pipe?.drain();
      if (output) host.emit('collaborationPipe', output.batches, output.transfer);
    }, 0);
  }

  function applyPipe(payload: PipeCommandPayload<AwarenessCursor>): void {
    if (!pipe) throw new WorkbookCommandRefusal('unsupported');
    pipe.run(payload);
  }

  function workbook(): WorkbookHandle {
    if (disposed) throw new Error('Workbook session is disposed');
    if (!handle) throw new Error('Workbook session is not open');
    return handle;
  }

  function dispose(): void {
    disposed = true;
    painter?.dispose();
    painter = undefined;
    if (pipeOutputTimer !== undefined) clearTimeout(pipeOutputTimer);
    pipeOutputTimer = undefined;
    pipe?.dispose();
    pipe = undefined;
    const opened = handle;
    handle = undefined;
    offUpdates();
    offUpdates = () => {};
    opened?.dispose();
    previewSource = undefined;
    peerSnapshot = undefined;
    committed.length = 0;
    commands = undefined;
    commandHost = undefined;
  }

  function checkSheet(opened: WorkbookHandle, sheet: number): void {
    if (!Number.isInteger(sheet) || sheet < 0 || sheet >= opened.sheetCount()) {
      throw new RangeError('Sheet index is out of range');
    }
  }

  function orderedRequest<T, R>(request: T, read: (request: T) => R): R | XlsxEditRefusal {
    const opened = workbook();
    if (!commands || !(commands.throughSeq || commands.sheetRevision)) return read(request);
    const positional = opened.sheetInfo().sheetIds;
    let resolved: T;
    try { resolved = translateWorkbookSheetIds(request, commands.sheetIds, positional, true); }
    catch (error) {
      if (!(error instanceof WorkbookCommandRefusal)) throw error;
      return { ok: false, version: opened.version(),
        failure: { code: 'missing-target', message: 'The command sheet no longer exists' } };
    }
    return translateWorkbookSheetIds(read(resolved), positional, commands.sheetIds);
  }

  function frame(viewport: Viewport, sheet: number) {
    const opened = workbook();
    checkSheet(opened, sheet);
    const buffer = encoder.encode(workbookDisplayListJson(opened, viewport, sheet)).buffer;
    epoch += 1;
    return { displayList: buffer, version: opened.version(), epoch,
      sequence: commands?.throughSeq || sequence, sheet, viewport,
      mergedRanges: opened.visibleMergedRanges(sheet, viewport) };
  }

  function renderPng(target: XlsxPngTarget, pngOptions: WorkbookPngOptions) {
    const opened = workbook();
    if (!isPngExportAvailable()) throw canvasUnavailable();
    let diagnostic: PngPictureUnavailableDiagnostic | undefined;
    const png = opened.renderPng(target, { ...pngOptions, onDiagnostic: (given) => { diagnostic = given; } });
    return deferReply(png.then((bytes) => {
      const buffer = ownedBuffer(bytes);
      return transferable<WorkbookPngReply>(diagnostic ? { png: buffer, diagnostic } : buffer, [buffer]);
    }));
  }

  function transferBytes(bytes: Uint8Array) {
    const buffer = bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 &&
      bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : new Uint8Array(bytes).buffer;
    return transferable(buffer, [buffer]);
  }

  function exported(options?: XlsxExportOptions): XlsxExportResult<XlsxStructuredContent> {
    const opened = workbook();
    const result = opened.exportStructured(options);
    if (!commands || !(commands.throughSeq || commands.sheetRevision)) return result;
    const requestedMaxBytes = options?.maxBytes;
    const maxBytes = requestedMaxBytes !== undefined && Number.isFinite(requestedMaxBytes)
      ? requestedMaxBytes : 8 * 1024 * 1024;
    const translated = translateWorkbookSheetIds(result, opened.sheetInfo().sheetIds, commands.sheetIds);
    if (translated.ok && encoder.encode(JSON.stringify(translated.content)).byteLength > maxBytes) {
      return { ok: false, version: translated.version,
        failure: { code: 'limit-exceeded', target: null, message: 'The exported content exceeds maxBytes' } };
    }
    return translated;
  }

  function sheetView(sheet: number) {
    const opened = workbook();
    checkSheet(opened, sheet);
    const { contentWidth, contentHeight, frozenRows, frozenCols, initialScrollX, initialScrollY } =
      opened.sheetInfoFor(sheet);
    const edge = opened.cellRect(sheet, Math.max(0, frozenRows - 1), Math.max(0, frozenCols - 1));
    return { sheet, version: opened.version(), contentWidth, contentHeight, frozenRows, frozenCols,
      initialScrollX, initialScrollY,
      frozenWidth: frozenCols === 0 ? 0 : edge.x + edge.w,
      frozenHeight: frozenRows === 0 ? 0 : edge.y + edge.h };
  }

  function installCommandHost(recovery?: WorkbookRecovery): void {
    commandHost = createWorkbookCommandHost({ handle: workbook(), state: commands!, applyPipe,
      ...(recovery ? { revision: recovery.revision, versions: recovery.versions, refusedSeqs: recovery.refusedSeqs,
        refusedRanges: recovery.refusedRanges, refusedOutcomes: recovery.refusedOutcomes } : {}),
      sessionState: () => ({ version, dirty }),
      frame: (request, coversThroughSeq) => ({ ...frame(request.viewport, request.sheet), ...commandIdentity,
        sequence: coversThroughSeq, coversThroughSeq, requestGeneration: request.requestGeneration ?? request.generation,
        zoom: request.zoom, dpr: request.dpr }),
      onCommit() {
        version += 1;
        dirty = true;
        host.emit('changed', { version, dirty });
      },
    });
  }

  const internalHandlers: MethodHandlers<WorkbookInternalSessionMethods, null> = {
    beginPeerSnapshot(_, records, bytes) {
      const opened = workbook();
      peerSnapshot = undefined;
      if (!retainedHydration || peerAttached) throw new Error('Worker peer snapshot requires pending retained hydration');
      try {
        workbookPeerSnapshot(opened).begin(records, bytes);
        peerSnapshot = { version: opened.version(), sequence, records, bytes };
        return { version: peerSnapshot.version, sequence };
      } catch (error) {
        try { workbookPeerSnapshot(opened).end(); } catch {}
        throw new Error(error instanceof Error ? error.message : String(error));
      }
    },
    pullPeerSnapshot() {
      const opened = workbook();
      try {
        const snapshot = checkPeerSnapshot(opened);
        const buffers: ArrayBuffer[] = [];
        let bytes = 0;
        while (buffers.length < snapshot.records && bytes < snapshot.bytes) {
          const chunk = snapshot.pending ?? workbookPeerSnapshot(opened).next();
          snapshot.pending = undefined;
          if (chunk === undefined) break;
          const buffer = chunk.buffer;
          if (!(buffer instanceof ArrayBuffer) || chunk.byteOffset !== 0 || chunk.byteLength !== buffer.byteLength) {
            throw new Error('Worker peer snapshot chunk is not transferable');
          }
          if (buffers.length > 0 && bytes + chunk.byteLength > snapshot.bytes) {
            snapshot.pending = chunk;
            break;
          }
          buffers.push(buffer);
          bytes += chunk.byteLength;
        }
        return buffers.length === 0 ? undefined : transferable(buffers, buffers);
      } catch (error) {
        peerSnapshot = undefined;
        try { workbookPeerSnapshot(opened).end(); } catch {}
        throw new Error(error instanceof Error ? error.message : String(error));
      }
    },
    endPeerSnapshot(_, discard) {
      const opened = workbook();
      try {
        if (!discard) checkPeerSnapshot(opened);
        workbookPeerSnapshot(opened).end();
      } catch (error) {
        try { workbookPeerSnapshot(opened).end(); } catch {}
        throw new Error(error instanceof Error ? error.message : String(error));
      } finally {
        peerSnapshot = undefined;
      }
    },
    preview(_, viewport, sheet, ops) {
      const opened = workbook();
      checkSheet(opened, sheet);
      if (!previewSource) throw new Error('Worker preview requires retained hydration');
      const speculative = openWorkbookPeer(previewSource.bytes, {}, previewSource.hydration);
      try {
        for (const envelope of committed) {
          speculative.setCalculationContext(envelope.calculation);
          try { applyWorkbookReplayOp(speculative, envelope.op); }
          catch (error) { if (!(error instanceof StaleProposalError) || !envelope.staleProposal) throw error; }
        }
        for (const op of ops) {
          validateWorkbookReplayEnvelope({ sequence: 1, calculation: { nowSerial: 0, randSeed: 0 }, op });
          if (op.calculation) speculative.setCalculationContext(op.calculation);
          const result = applyWorkbookReplayOp(speculative, op);
          if (workbookReplayRefused(result)) throw new WorkbookPreviewRefusal(result);
        }
        const buffer = encoder.encode(settledDisplayListJson(() => workbookDisplayListJson(speculative, viewport, sheet))).buffer;
        return transferable({ displayList: buffer, version: speculative.version(), epoch: 0,
          sequence, sheet, viewport, mergedRanges: speculative.visibleMergedRanges(sheet, viewport) }, [buffer]);
      } finally { speculative.dispose(); }
    },
    async readProposals() {
      const opened = workbook();
      const version = opened.version();
      const pending = opened.listProposals();
      if (pending.length === 0) return { ok: true as const, version, proposals: [] };
      const checkpoint = workbookRecoveryCheckpoint(opened, 0);
      const proposals: (typeof pending[number] & { stale: boolean })[] = [];
      for (const proposal of pending) {
        if (proposals.length > 0) {
          host.progress();
          await new Promise<void>((resolve) => setTimeout(resolve, 0));
          if (disposed) throw new Error('Workbook session is disposed');
        }
        const draft = openWorkbookRecoveryCheckpoint(checkpoint, 0);
        try {
          draft.acceptProposal(proposal.id);
          proposals.push({ ...proposal, stale: false });
        } catch (error) {
          if (!(error instanceof StaleProposalError)) throw error;
          proposals.push({ ...proposal, stale: true });
        } finally { draft.dispose(); }
      }
      return { ok: true as const, version, proposals };
    },
    attachPeer(_, peerVersion, peerSequence) {
      peerAttached = false;
      if (peerVersion !== workbook().version() || peerSequence !== sequence) {
        throw new WorkbookPeerHydrationError('version-mismatch',
          'Workbook worker state differs from retained peer hydration');
      }
      peerAttached = true;
      previewSource = undefined;
      committed.length = 0;
    },
    detachPeer() {
      peerAttached = false;
    },
    replay(_, envelope) {
      validateWorkbookReplayEnvelope(envelope);
      if (retainedHydration && !peerAttached) {
        throw new WorkbookPeerHydrationError('mutation-outside-replay',
          'Workbook replay requires an attached edit peer');
      }
      const opened = workbook();
      if (envelope.sequence !== sequence + 1) {
        const error = new Error(`Expected workbook replay sequence ${sequence + 1}, got ${envelope.sequence}`);
        error.name = 'WorkbookReplayOrderError';
        throw error;
      }
      const op = envelope.op;
      try {
        const before = opened.version();
        opened.setCalculationContext(envelope.calculation);
        let result: ReturnType<typeof applyWorkbookReplayOp> = undefined;
        try {
          result = applyWorkbookReplayOp(opened, !retainedHydration && op.method === 'applyEdits' ? {
            method: 'applyEdits', args: [{ ...op.args[0], expectVersion: before }],
          } : op);
          if (envelope.staleProposal) throw new Error('Expected a stale proposal refresh');
        } catch (error) {
          if (!(error instanceof StaleProposalError) || !envelope.staleProposal ||
            JSON.stringify({ cells: error.cells, targets: error.targets }) !== JSON.stringify(envelope.staleProposal)) {
            throw error;
          }
        }
        if (workbookReplayRefused(result)) throw new Error(`Engine refused replay: ${JSON.stringify(result)}`);
        const changed = opened.version() !== before;
        sequence = envelope.sequence;
        if (previewSource) committed.push(structuredClone(envelope));
        if (changed) {
          revision += 1;
          version += 1;
          dirty = true;
          host.emit('changed', { version, dirty });
        }
        return { sequence, revision, version, result };
      } catch (error) {
        const message = `Workbook replay diverged at sequence ${envelope.sequence} (${op.method})`;
        throw new SessionFailure(
          isEngineTrap(error) ? 'trap' : 'crash', message,
          `${message}: ${error instanceof Error ? error.message : String(error)}`
        );
      }
    },
  };

  function checkPeerSnapshot(opened: WorkbookHandle) {
    if (!peerSnapshot) throw new Error('Worker peer snapshot is not active');
    if (peerSnapshot.version !== opened.version() || peerSnapshot.sequence !== sequence) {
      throw new Error('Workbook changed during peer snapshot');
    }
    return peerSnapshot;
  }

  const handlers: MethodHandlers<WorkbookSessionMethods, null> = {
    async decodeFontFace(_, bytes, input, wasm) {
      if (disposed) throw new Error('Workbook session is disposed');
      await (options.initWasm ?? initWasm)(wasm, enginePng === undefined ? undefined : { png: enginePng });
      if (disposed) throw new Error('Workbook session is disposed');
      const face = await decodeFontFace(bytes, input);
      return transferable(face, face.payload === undefined ? [face.font] : [face.font, face.payload]);
    },
    async openRecovery(_, checkpoint, input = {}) {
      if (disposed) throw new Error('Workbook session is disposed');
      if (handle) throw new Error('Workbook session is already open');
      const recovery = decodeWorkbookRecovery(checkpoint.state);
      if (checkpoint.epoch !== recovery.epoch || checkpoint.version !== recovery.revision ||
        checkpoint.throughSeq !== recovery.throughSeq) throw new TypeError('Workbook recovery envelope mismatch');
      if (isCollaborativeWorkbookRecovery(recovery.engine)) throw new Error('Recovery is unavailable for collaborative workbooks');
      setFontCdnConfiguration(input.fontCdn);
      enginePng = input.png;
      await (options.initWasm ?? initWasm)(input.wasm, { png: input.png });
      if (disposed) throw new Error('Workbook session is disposed');
      const opened = openWorkbookRecoveryCheckpoint(recovery.engine, recovery.throughSeq);
      try {
        commandIdentity.session = recovery.session;
        commands = restoreWorkbookCommandState(opened, recovery, commandIdentity);
        version = recovery.hostVersion;
        dirty = recovery.dirty;
        handle = opened;
        installCommandHost(recovery);
        const info = opened.sheetInfo();
        return { format: 'xlsx' as const, stage: 'ready' as const, version, dirty,
          sheets: commands.sheetIds.map((id, index) => ({ id, index, name: info.sheetNames[index] })),
          activeSheet: info.activeSheet, commandContext: { ...commandIdentity,
            basis: { epoch: commands.epoch, version: opened.version() } },
          throughSeq: commands.throughSeq, revision: recovery.revision, historyReset: commands.historyReset === true, pngExport: isPngExportAvailable(),
          selection: commands.selection, editState: commands.editState };
      } catch (error) {
        handle = undefined;
        commands = undefined;
        commandHost = undefined;
        opened.dispose();
        throw error;
      }
    },
    async open(_, bytes, input = {}) {
      if (disposed) throw new Error('Workbook session is disposed');
      if (handle) throw new Error('Workbook session is already open');
      const initial = input.initialViewport;
      if (initial && !isWorkbookCommandFrameRequest({ sheet: initial.sheet ?? 0,
        viewport: { x: 0, y: 0, width: initial.width, height: initial.height },
        zoom: initial.zoom, dpr: initial.dpr, generation: initial.requestGeneration })) {
        throw new TypeError('Invalid workbook initial paint request');
      }
      const retainPeerHydration = 'retainPeerHydration' in input && input.retainPeerHydration === true;
      retainedHydration = retainPeerHydration;
      let wasm = input.wasm;
      if (retainPeerHydration && wasm instanceof ArrayBuffer) {
        wasm = await WebAssembly.compile(wasm).catch((error: unknown) => { throw engineStartError(error); });
      }
      setFontCdnConfiguration(input.fontCdn);
      enginePng = input.png;
      await (options.initWasm ?? initWasm)(wasm, { png: input.png });
      wasm ??= options.wasmModule?.();
      if (disposed) throw new Error('Workbook session is disposed');
      const collaboration = input.collaborative && !retainPeerHydration
        ? await workbookCollaborationHostLoader.load() : undefined;
      const paintFonts = 'sessionPaint' in input && input.sessionPaint === true ? options.paintFonts : undefined;
      const paintModule = paintFonts ? await import('./workerPaint') : undefined;
      if (disposed) throw new Error('Workbook session is disposed');
      const calculation = input.calculation ?? (retainPeerHydration && !input.collaborative ? {
        nowSerial: localNowSerial(Date.now()),
        randSeed: globalThis.crypto.getRandomValues(new Uint32Array(1))[0] >>> 0,
      } : undefined);
      // An edit peer on the page types and reads English alone, and so does the worker beside it.
      const asked: FormulaLanguageOptions = input;
      const formulaLocale = retainPeerHydration ? undefined : asked.formulaLocale ?? initial?.formatConventions?.formulaLocale;
      const openOptions: FormulaLanguageOptions = {
        collaborative: input.collaborative,
        clientId: input.clientId,
        calculation,
        recalculate: input.recalculate,
        ...formulaLocale && { formulaLocale },
      };
      const opened = openWorkbook(new Uint8Array(bytes), openOptions);
      collaborative = input.collaborative === true;
      try {
        if (input.initialUpdate) {
          if (!collaborative || retainPeerHydration) throw new Error('Initial updates require a collaborative worker replica');
          const state = input.initialUpdate;
          applySharedState(() => opened.applyUpdate(state));
        }
        if (input.recoveryVersion !== undefined) adoptWorkbookPeerVersion(opened, input.recoveryVersion);
        if (initial?.sheet !== undefined) {
          checkSheet(opened, initial.sheet);
          opened.setActiveSheet(initial.sheet);
        }
        let initialCalculation: WorkbookCalculationContext | null | undefined;
        if (retainPeerHydration) previewSource = {
          bytes: new Uint8Array(bytes).slice(), hydration: workbookPeerHydration(opened),
        };
        if (previewSource) {
          const hydration = JSON.parse(previewSource.hydration);
          initialCalculation = hydration.calculation_context === undefined ? undefined :
            hydration.calculation_context === null ? null : {
              nowSerial: hydration.calculation_context.now_serial, randSeed: hydration.workbook.rand_seed,
            };
        }
        if (retainPeerHydration && wasm instanceof WebAssembly.Module) {
          transport.post({
            protocol: 1, kind: 'wasm-module', url: wasmAssetUrl(input.png !== false).href, module: wasm,
            hydration: previewSource!.hydration, version: opened.version(), sequence,
          });
        }
        const info = opened.sheetInfo();
        const summaries = sheets(info);
        handle = opened;
        if (collaborative && !retainPeerHydration) offUpdates = opened.onUpdate((update, origin) => {
          host.emit('collaborationUpdate', { update, origin });
        });
        if (collaborative && !retainPeerHydration) {
          pipe = collaboration!.createWorkbookCollaborationHost(opened, schedulePipeOutput);
        }
        commands = createWorkbookCommandState(commandIdentity, { epoch: 1, version: opened.version() },
          { sheetId: info.sheetIds[info.activeSheet], range: { kind: 'a1', a1: 'A1' } }, info.sheetIds, calculation ?? null);
        commands.collaborative = collaborative && !retainPeerHydration;
        installCommandHost();
        if (retainPeerHydration) host.emit('peerOpened', { version: opened.version(), initialCalculation });
        const projection = { ...commands };
        if (initial || !retainPeerHydration && input.includeEditState) projectEditState(opened, projection);
        const state = { format: 'xlsx' as const, stage: 'ready' as const, version, dirty,
          ...(collaborative && !retainPeerHydration ? { clientId: opened.clientId } : {}),
          sheets: summaries, activeSheet: info.activeSheet, pngExport: isPngExportAvailable(),
          commandContext: { ...commandIdentity, basis: { epoch: commands.epoch, version: opened.version() } },
          ...(!retainPeerHydration && projection.editState ? { editState: projection.editState, selection: commands.selection } : {}) };
        if (paintFonts && paintModule) {
          const workerPainter = painter = new paintModule.WorkbookSessionPainter(paintFonts,
            (id) => workbook().mediaBytes(id), commandIdentity.session);
          sessionHandlers.paintSessionFrame = (_, frame, request) => deferReply(workerPainter.paint(frame, request)
            .then((pixels) => transferable(pixels, [pixels.data.buffer])));
          policies.paintSessionFrame = { lane: 'interactive', reorderable: true };
        }
        if (!initial) return state;
        const view = sheetView(info.activeSheet);
        const paint = { ...frame({ x: view.initialScrollX, y: view.initialScrollY,
          width: initial.width / initial.zoom, height: initial.height / initial.zoom,
          ...initial.formatConventions && { formatConventions: initial.formatConventions } }, info.activeSheet),
          ...commandIdentity, coversThroughSeq: 0, requestGeneration: initial.requestGeneration,
          zoom: initial.zoom, dpr: initial.dpr };
        commandHost!.rememberFrame({ sheet: info.activeSheet, viewport: paint.viewport,
          zoom: initial.zoom, dpr: initial.dpr, generation: initial.requestGeneration });
        return transferable({ ...state, initialPaint: {
          sheetView: view, frame: paint, editState: projection.editState!,
        } }, [paint.displayList]);
      } catch (error) {
        if (painter) {
          painter.dispose();
          painter = undefined;
          delete sessionHandlers.paintSessionFrame;
          delete policies.paintSessionFrame;
        }
        handle = undefined;
        commands = undefined;
        commandHost = undefined;
        previewSource = undefined;
        pipe?.dispose();
        pipe = undefined;
        offUpdates();
        offUpdates = () => {};
        opened.dispose();
        throw error;
      }
    },
    version: () => workbook().version(),
    collaborationStateVector() {
      checkCollaboration();
      return workbook().encodeStateVector();
    },
    collaborationStateAsUpdate(_, remoteStateVector) {
      checkCollaboration();
      return workbook().encodeStateAsUpdate(remoteStateVector);
    },
    listDefinedNames: (_, request) => workbook().listDefinedNames(request),
    readConditionalFormats(_, { sheetId }) {
      const opened = workbook();
      const sheetIds = commands && (commands.throughSeq || commands.sheetRevision)
        ? commands.sheetIds : opened.sheetInfo().sheetIds;
      const sheet = sheetIds.indexOf(sheetId);
      const version = opened.version();
      if (sheet < 0) return { ok: false, version, rules: [] };
      return { ok: true, version, rules: opened.conditionalFormats(sheet) };
    },
    readDataValidations(_, { sheetId, range }) {
      const opened = workbook();
      const sheetIds = commands && (commands.throughSeq || commands.sheetRevision)
        ? commands.sheetIds : opened.sheetInfo().sheetIds;
      const sheet = sheetIds.indexOf(sheetId);
      const version = opened.version();
      if (sheet < 0) return { ok: false, version, rules: [] };
      return { ok: true, version, rules: opened.dataValidations(sheet, range) };
    },
    readSheetLayout(_, { sheetId, columns, rows }) {
      const opened = workbook();
      const sheetIds = commands && (commands.throughSeq || commands.sheetRevision)
        ? commands.sheetIds : opened.sheetInfo().sheetIds;
      const sheet = sheetIds.indexOf(sheetId);
      const version = opened.version();
      const layout = sheet < 0 ? undefined : opened.sheetLayout?.(sheet, { columns, rows });
      return layout ? { ...layout, version } : { ok: false, version, columns: [], rows: [] };
    },
    readCells: (_, request) => orderedRequest(request, (resolved) => workbook().readCells(resolved)),
    findText: (_, request) => orderedRequest(request, (resolved) => workbook().findText(resolved)),
    validateEdits(_, request) {
      const opened = workbook();
      if (request.expectVersion !== opened.version()) return opened.validateEdits(request);
      if (commands && findStructureEdit(request)) {
        return withStructureEditTargets(request, commands.sheetIds, opened.sheetInfo().sheetIds,
          (resolved) => opened.validateEdits(resolved));
      }
      if (commands && ((commands.throughSeq || commands.sheetRevision) && hasLayoutEdit(request) ||
        hasEngineBatchEdit(request.steps))) {
        return translateWorkbookSheetIds(request, commands.sheetIds, opened.sheetInfo().sheetIds,
          (resolved) => opened.validateEdits(resolved));
      }
      return orderedRequest(request, (resolved) => opened.validateEdits(resolved));
    },
    applyEdits(_, request) {
      if (commands?.throughSeq) throw new Error('Workbook command sessions require command batches');
      commandHost?.validateDirectEdits();
      const opened = workbook();
      const step = findStructureEdit(request);
      const structure = step && commands ? { step, beforeSheetIds: [...commands.sheetIds],
        beforeEngineIds: opened.sheetInfo().sheetIds } : undefined;
      const engineBatch = commands && hasEngineBatchEdit(request.steps);
      const currentCatalog = (structure || commands?.sheetRevision || engineBatch) &&
        request.expectVersion === opened.version();
      const result = !currentCatalog ? opened.applyEdits(request)
        : structure ? withStructureEditTargets(request, structure.beforeSheetIds, structure.beforeEngineIds,
          (resolved) => opened.applyEdits(resolved))
        : commands && (engineBatch || hasLayoutEdit(request))
          ? translateWorkbookSheetIds(request, commands.sheetIds, opened.sheetInfo().sheetIds,
            (resolved) => opened.applyEdits(resolved))
          : orderedRequest(request, (resolved) => opened.applyEdits(resolved));
      if (result.ok && result.applied) {
        commandHost?.synchronizeDirectEdits(result.version, structure);
        version += 1;
        dirty = true;
        const sheetInfo = structure && commands?.info;
        host.emit('changed', { version, dirty, ...(sheetInfo && commands ? {
          sheets: sheets({ ...sheetInfo, sheetIds: commands.sheetIds }), activeSheet: sheetInfo.activeSheet,
        } : {}) });
      }
      if (structure && commands && result.ok) {
        return translateStructureEditResult(result, structure.beforeSheetIds, structure.beforeEngineIds,
          commands.sheetIds, opened.sheetInfo().sheetIds);
      }
      return result;
    },
    async command(_, command) {
      checkCommands();
      if (command.kind === 'applyUpdate' || command.kind === 'collabPipe') checkCollaboration();
      const before = workbook().version();
      const reply = await commandHost!.command(command);
      if (workbook().version() !== before) host.scheduler.bump({ version: true, generation: true });
      return reply;
    },
    edit(_, command) {
      checkCommands();
      if (command.kind === 'applyUpdate' || command.kind === 'collabPipe') checkCollaboration();
      return commandHost!.handler(null, command);
    },
    checkpoint(_, preserveHistory = false) {
      checkCommands();
      return commandHost!.checkpoint(null, preserveHistory);
    },
    commandFrame(_, request) {
      checkCommands();
      const rendered = request ? commandHost!.requestFrame(request) : commandHost!.frame();
      return deferReply(rendered.catch((error: unknown) => {
        if (error instanceof Error && !(error instanceof SessionFailure) &&
          error.message === 'No frame is available at the settled command boundary') return undefined;
        throw error;
      }));
    },
    frame(_, viewport, options = {}) {
      const paint = frame(viewport, options.sheet ?? workbook().sheetInfo().activeSheet);
      return transferable(paint, [paint.displayList]);
    },
    sheetView(_, sheet) {
      return sheetView(sheet);
    },
    cellGeometry(_, sheet, row, col) {
      const opened = workbook();
      checkSheet(opened, sheet);
      return {
        sheet, version: opened.version(), rect: opened.cellRect(sheet, row, col),
        scrollPosition: opened.cellPosition(sheet, row, col),
      };
    },
    selectionData(_, sheet, row, col, direction) {
      const opened = workbook();
      checkSheet(opened, sheet);
      return opened.selectionData(sheet, row, col, direction);
    },
    cellInputs(_, sheet, range, formatConventions) {
      const opened = workbook();
      checkSheet(opened, sheet);
      return { sheet, version: opened.version(), cells: opened.rangeCells(sheet, range, formatConventions) };
    },
    translateFormulas: (_, items) => translateFormulasOn(workbook(), items),
    captureFormat(_, sheet, range) {
      const opened = workbook();
      checkSheet(opened, sheet);
      return opened.captureFormat(sheet, range);
    },
    sheets: () => sheets({ ...workbook().sheetInfo(),
      ...(commands && (commands.throughSeq || commands.sheetRevision) ? { sheetIds: commands.sheetIds } : {}) }),
    calculationStatus: () => workbook().calculationStatus(),
    mediaBytes: (_, assetId) => transferBytes(workbook().mediaBytes(assetId)),
    renderPng: (_, target, pngOptions = {}) => renderPng(target, pngOptions),
    renderPngFonts: (_, target, pngOptions = {}) => workbookPngFonts(workbook(), target, { ...pngOptions, fonts: undefined }),
    exportStructured: (_, options) => exported(options),
    exportMarkdown(_, options, markdownOptions) {
      const opened = workbook();
      const result = opened.exportMarkdown(options, markdownOptions);
      if (!commands || !(commands.throughSeq || commands.sheetRevision)) return result;
      return translateWorkbookSheetIds(result, opened.sheetInfo().sheetIds, commands.sheetIds);
    },
    printDisplayList(_, sheet, range, metrics, gridlines) {
      const opened = workbook();
      checkSheet(opened, sheet);
      return transferBytes(encoder.encode(JSON.stringify(opened.printDisplayList(sheet, range, metrics, gridlines))));
    },
    save() {
      const bytes = workbook().save();
      const buffer = bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 &&
        bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : new Uint8Array(bytes).buffer;
      return transferable(buffer, [buffer]);
    },
    saveWithWarnings() {
      const { bytes, warnings } = workbook().saveWithWarnings();
      const buffer = bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 &&
        bytes.byteLength === bytes.buffer.byteLength ? bytes.buffer : new Uint8Array(bytes).buffer;
      return transferable({ bytes: buffer, warnings }, [buffer]);
    },
    dispose() {
      workbook();
      dispose();
    },
  };

  function checkCommands(): void {
    workbook();
    if (!commandHost) throw new Error('Workbook commands are not open');
    if (retainedHydration || peerAttached || sequence > 0) {
      throw new Error('Workbook commands require a session without an edit peer');
    }
  }

  function checkCollaboration(): void {
    checkCommands();
    if (!collaborative) throw new Error('Workbook session is not collaborative');
  }

  for (const method of Object.keys(handlers) as (keyof WorkbookSessionMethods)[]) {
    const configured = WORKBOOK_SESSION_POLICIES[method];
    const handler = handlers[method] as (...args: unknown[]) => unknown;
    Object.defineProperty(handlers, method, { enumerable: true, value: (...args: unknown[]) => {
      const policy = typeof configured === 'function'
        ? (configured as (...args: unknown[]) => MethodPolicy)(...args.slice(1)) : configured;
      if (retainedHydration && policy.mutates) {
        throw new WorkbookPeerHydrationError('mutation-outside-replay',
          `Cannot call ${method} outside workbook edit-peer replay in retained hydration mode`);
      }
      return handler(...args);
    } });
  }

  const replyTransport: SessionTransport = { ...transport, post(message, transfer) {
    const output = isHostMessage(message) && message.kind === 'reply' ? pipe?.drain() : undefined;
    const collaboration: WorkbookCollaborationPipeReply | undefined = output ? { collabPipe: output.batches } : undefined;
    transport.post(collaboration ? { ...(message as object), ...collaboration } : message,
      output ? [...(transfer ?? []), ...output.transfer] : transfer);
  } };
  const sessionHandlers: Omit<MethodHandlers<Methods, null>, 'paintSessionFrame'> &
    Partial<MethodHandlers<WorkbookSessionPaintMethods, null>> = { ...handlers, ...internalHandlers };
  const policies: Omit<MethodPolicies<Methods>, 'paintSessionFrame'> &
    Partial<MethodPolicies<WorkbookSessionPaintMethods>> = {
    ...WORKBOOK_SESSION_POLICIES, ...WORKBOOK_INTERNAL_SESSION_POLICIES,
    edit: (command) => commandHost?.policy(command) ?? { lane: 'input', reorderable: false },
    checkpoint: () => commandHost?.checkpointPolicy() ?? { lane: 'input', reorderable: false },
  };
  const host = createSessionHost<Methods, Events, null>(replyTransport, {
    handlers: sessionHandlers as MethodHandlers<Methods, null>,
    policies: policies as MethodPolicies<Methods>,
    context: null, onDispose: dispose, trapFailure: engineOutOfMemory,
  });
  return host;
}

/**
 * @internal A WebAssembly engine traps when an allocation fails past the wasm32 memory limit; a native
 * engine call fails with an error naming the allocation that crossed its budget. Either way the
 * workbook is too large.
 */
export function engineOutOfMemory(trap: SessionFailure): SessionFailure | undefined {
  const native = nativeBudgetFailure(trap.message) ?? nativeBudgetFailure(trap.diagnostics);
  const failed = native ? { bytes: native.bytes, memoryBytes: native.budgetBytes } : engineAllocationFailure();
  return failed ? new SessionFailure('out-of-memory', 'The workbook is too large: the spreadsheet engine ran out of memory',
    `An allocation of ${failed.bytes} bytes failed with ${Math.round(failed.memoryBytes / 2 ** 20)} MiB of engine memory; ` +
    `${trap.message}${trap.diagnostics ? `: ${trap.diagnostics}` : ''}`) : undefined;
}
