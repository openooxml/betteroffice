import { ResidentEngineWorkerClient, ResidentWorkerCutKeptError, ResidentWorkerFailureError, takePreloadedResidentEngineWorker,
  type ResidentEngineWorkerPort, type ResidentEngineWorkerFrame } from './residentEngineWorkerClient';
import { isCommandAck } from '@betteroffice/shared/office-session/commands/types';
import { validateResidentSource, type DocxSourceOpenRequest, type DocxSourcePreviewOptions } from './residentSource';
import type { DocxFontEnvironmentEvent } from './residentFontEnvironment';
import type { WasmModuleMemory } from '../wasm/loadWasmAsset';
import type { DocxEngineWorkerResponse } from './residentEngineWorkerProtocol';
import type { Document } from '../types/document';
import { retainEmbeddedFontFaces } from '../utils/embeddedFonts';
import { isFontPackRequest } from '@betteroffice/shared/office-session/optionalFontPacks';
import type { DocxSvgMedia } from './residentCommandProtocol';

export interface DocxEngineWorkerSourceOpened {
  document: Document;
  stateVector: Uint8Array;
  hostJson?: string;
  preview?: ResidentEngineWorkerFrame;
  /** The client id the opened replica writes with: a fresh one when the pinned id would reuse its clocks. */
  clientId?: number;
  /** The opened state's clock for `clientId`. */
  clientClock?: number;
  /** Pictures shown as SVG, which the host decodes for the worker's `commandInit`. */
  svgMedia?: DocxSvgMedia[];
}

export class DocxSourceWorkerClient extends ResidentEngineWorkerClient {
  private fontListeners = new Set<(event: DocxFontEnvironmentEvent) => void>();
  private memoryListeners = new Set<(samples: WasmModuleMemory[]) => void>();
  private requirementsListeners = new Set<(hint: { wholeFaces: boolean }) => void>();
  private presentedFontsRevision = 0;
  private cutReservation: { bytes?: number } | null = null;

  constructor(worker?: ResidentEngineWorkerPort) {
    super(worker);
    this.observe();
  }

  static adopt(client: ResidentEngineWorkerClient): DocxSourceWorkerClient {
    if (client instanceof DocxSourceWorkerClient) return client;
    Object.setPrototypeOf(client, DocxSourceWorkerClient.prototype);
    const source = client as DocxSourceWorkerClient;
    source.fontListeners = new Set();
    source.memoryListeners = new Set();
    source.requirementsListeners = new Set();
    source.presentedFontsRevision = 0;
    source.observe();
    return source;
  }

  private observe(): void {
    const receive = this.worker.onmessage!;
    this.worker.onmessage = event => {
      receive(event);
      if (this.terminalError || isFontPackRequest(event.data)) return;
      const response = event.data;
      if (response.ok && response.commandFrame) {
        const pushed = response.commandFrame;
        const identity = this.commandIdentity;
        if (!identity || pushed.session !== identity.session || pushed.incarnation !== identity.incarnation || pushed.epoch !== identity.epoch) return;
      }
      if (response.memory) {
        for (const listener of this.memoryListeners) { try { listener(structuredClone(response.memory)); } catch {} }
      }
      if (response.ok && response.fontEnvironmentEvent) {
        const event = response.fontEnvironmentEvent;
        const identity = this.commandIdentity;
        if (identity && event.session === identity.session && event.incarnation === identity.incarnation && event.epoch === identity.epoch) {
          for (const listener of this.fontListeners) { try { listener(structuredClone(event)); } catch {} }
        }
      }
      if (response.ok && response.fontRequirementsHint) {
        const hint = response.fontRequirementsHint;
        const identity = this.commandIdentity;
        if (identity && hint.session === identity.session && hint.incarnation === identity.incarnation && hint.epoch === identity.epoch) {
          for (const listener of this.requirementsListeners) { try { listener({ wholeFaces: hint.wholeFaces === true }); } catch {} }
        }
      }
      if (response.ok) {
        const ack = response.commandAck;
        const identity = this.commandIdentity;
        const valid = identity && ack && isCommandAck(ack) && ack.session === identity.session &&
          ack.incarnation === identity.incarnation && ack.epoch === identity.epoch;
        const frame = valid ? ack.frame : response.commandFrame?.frame;
        const fonts = frame?.payload.fontEnvironment;
        if (frame && fonts && fonts.revision > this.presentedFontsRevision) {
          this.presentedFontsRevision = fonts.revision;
          for (const listener of this.fontListeners) {
            try { listener(structuredClone({ ...fonts, phase: 'presentation', frameEpoch: frame.revision })); } catch {}
          }
        }
      }
    };
  }

  /** Opens a display-only cut of the first body blocks for a preview; null when the worker declines it. {@link openSource} replaces it. */
  async openSourceCut(source: DocxSourceOpenRequest & { bytes: Uint8Array; cut: NonNullable<DocxSourceOpenRequest['cut']> }): Promise<Document | null> {
    validateResidentSource(source);
    if (this.openedHeapLimit || this.bootstrapped) {
      throw new ResidentWorkerFailureError('Document worker already holds a document');
    }
    const reservation = { bytes: source.heapLimitBytes };
    this.openedHeapLimit = reservation;
    this.cutReservation = reservation;
    try {
      const owned = { ...source, bytes: source.bytes.slice() };
      const response = await this.request({ type: 'openSource', source: owned }, [owned.bytes.buffer]);
      if (response.previewRefused) {
        this.releaseCut(reservation);
        return null;
      }
      if (!response.sourceDocument) throw new ResidentWorkerFailureError('Document worker omitted the opened source');
      if (response.embeddedFontFaces) retainEmbeddedFontFaces(response.sourceDocument, response.embeddedFontFaces);
      return response.sourceDocument;
    } catch (error) {
      this.releaseCut(reservation);
      throw error;
    }
  }

  private releaseCut(reservation: { bytes?: number }): void {
    if (this.openedHeapLimit === reservation) this.openedHeapLimit = null;
    if (this.cutReservation === reservation) this.cutReservation = null;
  }

  async openSource(source: DocxSourceOpenRequest): Promise<DocxEngineWorkerSourceOpened> {
    validateResidentSource(source);
    if (source.cut) throw new TypeError('A source cut opens through openSourceCut');
    if ((this.openedHeapLimit && this.openedHeapLimit !== this.cutReservation) || this.bootstrapped) {
      throw new ResidentWorkerFailureError('Document worker already holds a document');
    }
    const cut = this.cutReservation;
    const reservation = { bytes: source.heapLimitBytes };
    this.openedHeapLimit = reservation;
    try {
      const owned: DocxSourceOpenRequest = source.bytes
        ? { ...source, bytes: source.bytes.slice(), ...(source.state ? { state: source.state.slice() } : {}) } : source;
      const initialUpdate = source.collaboration?.initialUpdate === undefined
        ? undefined : new Uint8Array(source.collaboration.initialUpdate);
      const requestSource = initialUpdate
        ? { ...owned, collaboration: { ...owned.collaboration!, initialUpdate } } : owned;
      const transfer: Transferable[] = owned.bytes ? [owned.bytes.buffer] : [];
      if (owned.state) transfer.push(owned.state.buffer);
      if (initialUpdate) transfer.push(initialUpdate.buffer);
      const response = await this.request({ type: 'openSource', source: requestSource }, transfer);
      if (!response.sourceDocument || !response.stateVector) {
        throw new ResidentWorkerFailureError('Document worker omitted the opened source');
      }
      if (response.embeddedFontFaces) retainEmbeddedFontFaces(response.sourceDocument, response.embeddedFontFaces);
      if (this.cutReservation === cut) this.cutReservation = null;
      if (response.layoutRevision !== undefined) this.revision = response.layoutRevision;
      return {
        document: response.sourceDocument, hostJson: response.hostJson, clientId: response.clientId, clientClock: response.clientClock,
        stateVector: new Uint8Array(response.stateVector),
        ...(response.frame ? { preview: sourcePreviewFrame(response) } : {}),
        ...(response.svgMedia ? { svgMedia: response.svgMedia } : {}),
      };
    } catch (error) {
      const kept = error instanceof ResidentWorkerCutKeptError && this.cutReservation === cut ? cut : null;
      if (this.openedHeapLimit === reservation) this.openedHeapLimit = kept;
      if (this.cutReservation === cut) this.cutReservation = kept;
      throw error;
    }
  }

  /** A preview frame of the opened source's first pages, laid out with the fonts its command session will use. */
  async previewSource(preview: DocxSourcePreviewOptions & { layoutInput: string }): Promise<ResidentEngineWorkerFrame> {
    const response = await this.request({ type: 'previewSource', preview });
    if (response.layoutRevision !== undefined) this.revision = response.layoutRevision;
    return sourcePreviewFrame(response);
  }

  async prewarm(): Promise<void> {
    await this.warm();
  }

  onFontEnvironment(listener: (event: DocxFontEnvironmentEvent) => void): () => void {
    this.fontListeners.add(listener);
    return () => { this.fontListeners.delete(listener); };
  }

  /**
   * @internal Called when an applied edit may need fonts the last `fontRequirements` answer lacked,
   * or with `wholeFaces` when the engine refused a sliced face's outlines and needs whole faces.
   */
  onFontRequirementsHint(listener: (hint: { wholeFaces: boolean }) => void): () => void {
    this.requirementsListeners.add(listener);
    return () => { this.requirementsListeners.delete(listener); };
  }

  onMemory(listener: (samples: WasmModuleMemory[]) => void): () => void {
    this.memoryListeners.add(listener);
    return () => { this.memoryListeners.delete(listener); };
  }

  override frameRequestPending(reads = true): boolean {
    return [...this.pending.values()].some(({ type }) => type === 'openSource' || type === 'previewSource') || super.frameRequestPending(reads);
  }

  protected override request(...args: Parameters<ResidentEngineWorkerClient['request']>) {
    if (args[0].type === 'openSource') this.documentSequence += 1;
    return super.request(...args);
  }

  protected override fenceCommands(): void {
    this.presentedFontsRevision = 0;
    super.fenceCommands();
  }

  protected override fail(error: Error, notify = true): void {
    this.fontListeners?.clear();
    this.memoryListeners?.clear();
    this.requirementsListeners?.clear();
    super.fail(error, notify);
  }
}

export function takePreloadedDocxSourceWorker(): DocxSourceWorkerClient | null {
  const client = takePreloadedResidentEngineWorker();
  return client ? DocxSourceWorkerClient.adopt(client) : null;
}

function sourcePreviewFrame(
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
