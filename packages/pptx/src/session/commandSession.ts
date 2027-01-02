import { randomId } from '../../../../shared/randomId';
import { getFontCdnConfiguration } from '../../../../shared/office-session/fontCdn';
import { shouldSlicePresentationFonts } from '../../../../shared/office-session/render/pptxSlicedFonts';
import { attachPptxWorkerRender, pptxWorkerRenderClients } from '../../../../shared/office-session/render/pptxWorkerRender';
import { presentationCollaborationPipes } from './commandCollaboration';
import { createWorkerTransport, type SessionTransport } from '../../../../shared/office-session/transport';
import { createSessionWorker } from './sessionWorker';
import { isHostMessage } from '../../../../shared/office-session/protocol';
import { SessionFailure } from '../../../../shared/office-session/types';
import { isWorkerEngineTrap } from '../../../../shared/office-session/trap';
import { isEngineLoadError, markEngineLoadError } from '../../../../shared/office-session/engineLoad';
import { requestWasmCompile, supplyWasmFetch } from '../../../../shared/office-session/client';
import { sessionWasmAssetUrl, shipsWasmAsset } from '../wasm/asset';
import { fontMode, takePreparedPresentationFontWorker } from './preparedFontWorkers';
import type { OpenPresentationSessionOptions } from './client';
import { createSharedPresentationCommandClient } from './commandClient';
import { presentationSharedInputs } from './commandSharedInput';
import { CommandOutcomeUnknown, PptxResourceLimitError } from './commandProtocol';
import type { DefaultFontInstallation, FontFaceLoading, FontPolicyOption } from '../../../../shared/pptxDefaultFonts';
import type { MissingFontPackReporting } from '../../../../shared/pptxMissingFontPack';
import type {
  PresentationCommandClient, PresentationCommandFailure, PresentationCommandOpenResult,
} from './commandProtocol';
import {
  PptxWorkerEditorDisposedError, PptxWorkerEditorFailedError,
} from './peerHydrationError';

const wasmModules = new Map<string, WebAssembly.Module>();

/** @internal */
export interface PptxWorkerSessionOptions extends OpenPresentationSessionOptions {
  readOnly?: boolean;
  observeChanges?: boolean;
  activeSlideIndex?: number;
  /** Loads bundled faces for document families `fonts` does not supply; false fetches none. Defaults to true. */
  defaultFonts?: boolean;
  /** Opens CJK coverage faces in slices that load as text needs them. Defaults to false. */
  slicedFonts?: boolean;
  collaboration?: { clientId: number; initialUpdate?: Uint8Array };
  signal?: AbortSignal;
  onError?(error: PptxWorkerEditorFailedError): void;
}

/** @internal */
export interface PptxWorkerSession {
  readonly ready: Promise<PresentationCommandClient>;
  readonly failure: PresentationCommandFailure | undefined;
  subscribeFailure(listener: (error: PresentationCommandFailure) => void): () => void;
  dispose(): Promise<void>;
}

/** @internal */
export class PptxWorkerUnsupportedError extends Error {
  readonly code = 'sync-api-unavailable';

  constructor(readonly operation: string, readonly alternative?: string) {
    super(`${operation} is unavailable in the worker presentation editor${alternative ? `; use ${alternative} instead` : ''}`);
    this.name = 'PptxWorkerUnsupportedError';
  }
}

/** The engine URL against this page: Turbopack asset hrefs are bare paths. @internal */
export function engineFetchUrl(href: string): URL {
  return new URL(href, globalThis.location?.href);
}

/** @internal */
export function createPptxWorkerSession(
  bytes: Uint8Array | ArrayBuffer, options: PptxWorkerSessionOptions = {},
): PptxWorkerSession {
  if (options.signal?.aborted) throw new PptxWorkerEditorDisposedError();
  const { fontPolicy, appFontFaces } = options as PptxWorkerSessionOptions & FontPolicyOption;
  const slicedFonts = !fontPolicy && shouldSlicePresentationFonts(options.slicedFonts);
  const cacheUrl = shipsWasmAsset && !options.worker && options.wasm === undefined ? sessionWasmAssetUrl().href : undefined;
  const wasm = options.wasm ?? (cacheUrl ? wasmModules.get(cacheUrl) : undefined);
  const preparedWorker = options.worker ? undefined
    : takePreparedPresentationFontWorker(bytes, fontMode(fontPolicy ? false : options.defaultFonts, slicedFonts));
  const transport = createWorkerTransport(options.worker ? options.worker() :
    preparedWorker ?? createSessionWorker());
  let stopEngineFetch = () => {};
  if (cacheUrl && !wasm && preparedWorker) requestWasmCompile(transport);
  else if (cacheUrl && !wasm) stopEngineFetch = supplyWasmFetch(transport, engineFetchUrl(cacheUrl));
  const fontCdn = fontPolicy?.kind === 'host' ? undefined : getFontCdnConfiguration();
  const input = {
    ...(fontCdn ? { fontCdn } : {}),
    ...(fontPolicy ? { fontPolicy } : {}),
    ...(appFontFaces ? { appFontFaces } : {}),
    session: randomId(), incarnation: randomId(),
    clientId: options.collaboration?.clientId ?? options.clientId, collaboration: options.collaboration != null,
    fonts: options.fonts, fallbackFonts: options.fallbackFonts,
    initialUpdate: options.collaboration?.initialUpdate ?? options.initialUpdate, wasm,
    observeChanges: options.observeChanges, readOnly: options.readOnly, activeSlideIndex: options.activeSlideIndex,
    defaultFonts: options.defaultFonts, ...(slicedFonts ? { slicedFonts } : {}),
  };
  const listeners = new Set<(error: PresentationCommandFailure) => void>();
  const connectionErrors = new Set<(error: unknown) => void>();
  let failure: PresentationCommandFailure | undefined;
  let disposed = false;
  let disposal: Promise<void> | undefined;
  let client: PresentationCommandClient | undefined;
  let renderFacade: PresentationCommandClient | undefined;
  let offClientFailure: (() => void) | undefined;
  let failedState: PresentationCommandOpenResult | undefined;
  let rejectEnded!: (error: Error) => void;
  const ended = new Promise<never>((_, reject) => { rejectEnded = reject; });
  void ended.catch(() => {});

  function fail(cause: unknown): void {
    if (disposed || failure) return;
    stopEngineFetch();
    const message = typeof cause === 'object' && cause !== null && 'message' in cause &&
      typeof cause.message === 'string' ? cause.message : String(cause);
    failure = cause instanceof SessionFailure || cause instanceof CommandOutcomeUnknown ||
      cause instanceof PptxResourceLimitError ? cause
      : cause instanceof Error && cause.name === 'PptxResourceLimitError' ? new PptxResourceLimitError(cause.message)
      : new SessionFailure(isWorkerEngineTrap(cause) ? 'trap' : 'crash', message);
    // Silence while opening, before the worker has shared its engine: the download stalled. A prepared worker shares it earlier.
    const stalled = !client && !preparedWorker && failure instanceof SessionFailure && failure.code === 'silence' &&
      cacheUrl && !wasm && !wasmModules.has(cacheUrl);
    if (stalled || isEngineLoadError(cause)) markEngineLoadError(failure);
    if (client) failedState = { ...client.state, editState: { ...client.state.editState, readOnly: true,
      toolbar: { ...client.state.editState.toolbar, canEditText: false } } };
    rejectEnded(failure);
    for (const listener of [...listeners]) {
      try { listener(failure); } catch {}
    }
    try { options.onError?.(new PptxWorkerEditorFailedError(failure)); } catch {}
    for (const listener of [...connectionErrors]) listener(failure);
    transport.close();
  }

  const inflight = new Set<{ promise?: Promise<unknown> }>();

  function current(): void {
    if (disposed) throw new PptxWorkerEditorDisposedError();
    if (failure) throw failure;
  }

  function perform<T>(operation: () => Promise<T>): Promise<T> {
    const entry: { promise?: Promise<unknown> } = {};
    inflight.add(entry);
    const pending = (async () => {
      try {
        current();
        const value = await operation();
        current();
        return value;
      } catch (error) {
        if (error instanceof SessionFailure || isWorkerEngineTrap(error) ||
          error instanceof Error && error.name === 'CommandOutcomeUnknown') fail(error);
        throw failure ?? error;
      } finally {
        inflight.delete(entry);
      }
    })();
    entry.promise = pending;
    if (disposed) void pending.catch(() => {});
    return pending;
  }

  const offError = transport.onError(fail);
  const monitored: SessionTransport = {
    post: (message, transfer) => transport.post(message, transfer),
    listen: (listener) => transport.listen((message) => {
      if (isHostMessage(message)) {
        if (message.kind === 'wasm-module' && cacheUrl && !disposed && !failure && message.url === cacheUrl && !wasmModules.has(cacheUrl)) {
          wasmModules.set(cacheUrl, message.module);
        }
        if (message.kind === 'failure') fail(new SessionFailure(message.code, message.message, message.diagnostics));
      }
      listener(message);
    }),
    onError(listener) {
      connectionErrors.add(listener);
      const off = transport.onError(listener);
      return () => { connectionErrors.delete(listener); off(); };
    },
    close() {
      if (client && !disposed && !failure) fail(new SessionFailure('crash', 'Presentation command connection closed'));
      transport.close();
    },
  };
  const { pptxDefaultFontInstaller, pptxFontFaceLoader, pptxMissingFontPack } =
    options as PptxWorkerSessionOptions & DefaultFontInstallation & FontFaceLoading & MissingFontPackReporting;
  Object.assign(input, { pptxDefaultFontInstaller, ...(pptxFontFaceLoader ? { pptxFontFaceLoader } : {}),
    ...(pptxMissingFontPack ? { pptxMissingFontPack } : {}) });
  const render = options.worker ? undefined : attachPptxWorkerRender(monitored);
  const opening = createSharedPresentationCommandClient(bytes, input, monitored).then((opened) => {
    client = opened;
    offClientFailure = opened.subscribeFailure(fail);
    if (disposed) offClientFailure();
    current();
    const facade = {
      get state() { return failedState ?? opened.state; },
      dispatch: (intent, basis) => perform(() => opened.dispatch(intent, basis)),
      flush: (seq) => perform(() => opened.flush(seq)),
      read: (request) => perform(() => opened.read(request)),
      save: (options) => perform(() => opened.save(options)),
      renderPng: (target, options) => perform(() => opened.renderPng!(target, options)),
      access: (method, ...args) => perform(() => opened.access!(method, ...args)),
      takeRecoveryUpdate: () => opened.takeRecoveryUpdate?.(),
      pendingIntents: () => opened.pendingIntents?.() ?? [],
      checkpoint: (options) => perform(() => opened.checkpoint!(options)),
      preparePicture: (bytes) => perform(() => opened.preparePicture!(bytes)),
      previewShapeRect: (frame, target, rect) => perform(() => opened.previewShapeRect(frame, target, rect)),
      thumbnail: (slideId, knownRevision) => perform(() => opened.thumbnail(slideId, knownRevision)),
      subscribe: (listener) => opened.subscribe(listener),
      subscribeFrame: (listener) => opened.subscribeFrame(listener),
      subscribeMedia: (listener) => opened.subscribeMedia(listener),
      readCoverageFont: (family, text, have) => perform(() => opened.readCoverageFont!(family, text, have)),
      wholeCoverageFonts: (have) => perform(() => opened.wholeCoverageFonts!(have)),
      subscribeUpdate: (listener) => opened.subscribeUpdate!(listener),
      subscribeFailure: (listener) => session.subscribeFailure(listener),
      dispose: () => session.dispose(),
    } satisfies PresentationCommandClient;
    if (render) { renderFacade = facade; pptxWorkerRenderClients.set(facade, render); }
    const pipe = presentationCollaborationPipes.get(opened);
    if (pipe) presentationCollaborationPipes.set(facade, pipe);
    const sharedInput = presentationSharedInputs.get(opened);
    if (sharedInput) presentationSharedInputs.set(facade, {
      cancel: (ticket) => sharedInput.cancel?.(ticket) ?? false,
      subscribeSent: (listener) => sharedInput.subscribeSent(listener),
      submit(intent, basis, after, waitForAfter) {
        current();
        const submission = sharedInput.submit(intent, basis, after, waitForAfter);
        return { ticket: submission.ticket, operation: perform(() => submission.operation) };
      },
    });
    return facade;
  }).catch((error: unknown) => { if (!disposed) fail(error); throw failure ?? error; });
  const ready = Promise.race([opening, ended]);
  void ready.catch(() => {});
  const session: PptxWorkerSession = {
    ready,
    get failure() { return failure; },
    subscribeFailure(listener) {
      if (failure) listener(failure);
      else if (!disposed) listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
    dispose() {
      if (disposal) return disposal;
      disposed = true;
      stopEngineFetch();
      rejectEnded(new PptxWorkerEditorDisposedError());
      options.signal?.removeEventListener('abort', abort);
      render?.dispose();
      pptxWorkerRenderClients.delete(session);
      if (renderFacade) pptxWorkerRenderClients.delete(renderFacade);
      offError();
      offClientFailure?.();
      listeners.clear();
      for (const entry of inflight) void entry.promise?.catch(() => {});
      for (const listener of [...connectionErrors]) listener(new SessionFailure('disposed', 'Session was disposed'));
      transport.close();
      disposal = client ? client.dispose() : opening.then(
        async () => { await client?.dispose(); }, async () => { await client?.dispose(); },
      );
      return disposal;
    },
  };
  if (render) pptxWorkerRenderClients.set(session, render);
  function abort(): void { void session.dispose(); }
  options.signal?.addEventListener('abort', abort, { once: true });
  if (options.signal?.aborted) abort();
  return session;
}
