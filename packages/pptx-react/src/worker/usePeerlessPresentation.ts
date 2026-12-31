import {
  createPptxWorkerSession, presentationSharedInputs, PRESENTATION_COMMAND_ADMISSION, PptxWorkerEditorDisposedError,
  PptxWorkerEditorFailedError,
} from '@betteroffice/pptx/worker';
import { sizeCanvasForSlide } from '@betteroffice/pptx';
import type { DeckSnapshot, PaintFontCoverage, PptxFontFace } from '@betteroffice/pptx';
import type {
  PptxWorkerSession, PresentationCommandClient, PresentationCommandFrame, PresentationCommandAck,
} from '@betteroffice/pptx/worker';
import { useLayoutEffect, useMemo, useRef, useState } from 'react';
import type { RefObject } from 'react';
import { flushSync } from 'react-dom';
import { pptxWorkerRenderClients } from '@betteroffice/shared/office-session/render/pptxWorkerRender';
import type { FontFaceLoading } from '@betteroffice/shared/pptxDefaultFonts';
import { missingFontPackReporter } from '@betteroffice/shared/pptxMissingFontPack';
import { useDocumentLayoutEffect } from '@betteroffice/shared/documentEffect';
import { createWorkerFramePainter, peerlessPrerenders } from './workerFramePainter';
import { useFontWarning } from '../fontFaces';
import type { PptxAsyncEditorInternalProps } from '../PptxEditor';
import type { SlideFit } from '../fitSlideScale';
import { createPptxPaintFontForwarder, installDefaultFonts, installFonts, useStableFonts } from './peerlessFonts';
import { peerlessRecoveryFactory, recoveryUpdateBatches } from './peerlessRecoveryJournal';
import { generateCollaborationClientId } from '../collaborationClientId';
import { createCommandFrameImages, createCommandFramePainter, type CommandFrameImages } from './commandFramePainter';
import { createLocalEchoPainter } from './localEchoPainter';
import {
  createPeerlessViewStore, installCoveringFrame, peerlessEchoStores, PptxCommandRefusedError,
  type PeerlessConfirmedFrame, type PeerlessViewSnapshot, type PeerlessViewStore,
} from './peerlessViewStore';

export const peerlessSessionOpener = { open: createPptxWorkerSession };
export const peerlessViewStoreFactory = {
  create: (...args: Parameters<typeof createPeerlessViewStore>) => createPeerlessViewStore(...args),
};
export const peerlessPainterFactories = {
  frame: createCommandFramePainter,
  echo: createLocalEchoPainter,
};
export const peerlessCheckpointTimer = {
  start(callback: () => void): () => void {
    const id = setTimeout(callback, 1000);
    return () => clearTimeout(id);
  },
};

const IDLE_TIMEOUT_MS = 500;

function idle(callback: () => void): () => void {
  if (typeof window.requestIdleCallback === 'function') {
    const id = window.requestIdleCallback(callback, { timeout: IDLE_TIMEOUT_MS });
    return () => window.cancelIdleCallback(id);
  }
  const id = window.setTimeout(callback, 0);
  return () => window.clearTimeout(id);
}

export type PeerlessVisualStore = Pick<PeerlessViewStore, 'getSnapshot' | 'subscribePresentation'>;
export interface PeerlessVisualSnapshot { view: PeerlessViewSnapshot; fit: SlideFit }

export interface PeerlessPresentation {
  readonly fileGeneration: object;
  readonly collaborationClientId?: number;
  readonly session: PptxWorkerSession;
  readonly client: PresentationCommandClient;
  /** The document version when the deck opened. */
  readonly openedVersion?: string;
  readonly store: PeerlessViewStore;
  readonly images: CommandFrameImages;
  readonly thumbnailImages?: CommandFrameImages;
  readonly visual: PeerlessVisualStore;
  readonly ready: Promise<void>;
  readonly current: boolean;
  readonly selectionEnabled: boolean;
  readonly inputEnabled: boolean;
  readonly hydrated: boolean;
  readonly failure: PptxWorkerEditorFailedError | undefined;
  getVisualSnapshot(): PeerlessVisualSnapshot | null;
  /** @internal */
  pluginVisual(): PeerlessVisualSnapshot | null;
  subscribeVisual(listener: () => void): () => void;
  require(): void;
  /** Resolves after a visible stage frame covers the command sequence. */
  whenPaintedThrough(throughSeq: number): Promise<void>;
  fit(value: SlideFit): void;
  /** Rasters a slide ahead of its expected activation, such as a press on its thumbnail; a later request replaces it. */
  prerenderSlide?(slideId: string): void;
  dropPrerender?(): void;
  /** Paints the prerendered slide on the stage at once if the deck and stage are unchanged since it was rastered. */
  presentPrerendered?(slideId: string): boolean;
  /** After the activation settles, shows the confirmed slide again if it is not the presented prerender. */
  settlePrerendered?(slideId: string): void;
  /** Prepares a main-thread paint's text in the worker's sliced faces. */
  readonly fontCoverage?: PaintFontCoverage & { readonly thumbnails: PaintFontCoverage };
  installFont(face: PptxFontFace): Promise<void>;
  setReadOnly(readOnly: boolean): void;
  setChangeObserver(enabled: boolean): void;
  recover(): Promise<PeerlessRecoveryResult>;
  /** The last whole file the page holds, without the changes since `at`. Throws once another presentation is open. */
  readonly lastFile: { bytes: Uint8Array; at: number } | undefined;
}

/** An edit sent just before the worker failed whose outcome never arrived, so recovery left it out. */
export interface PeerlessUnrecoveredIntent {
  seq: number;
  kind: string;
  reason: 'unknown-outcome';
}

export interface PeerlessRecoveryResult {
  bytes: Uint8Array;
  recovery: true;
  throughSeq: number;
  version: string;
  /** Document edits left out because their outcome is unknown; recovery does not replay them. */
  unrecoveredIntents?: PeerlessUnrecoveredIntent[];
}

/** Writes that change nothing a reader would miss when left out. */
const UNREPORTED_WRITES = new Set<string>(['registerFont', 'compositionStart']);

const THUMBNAIL_IMAGE_DIMENSION = 512;

export function usePeerlessPresentation(
  props: PptxAsyncEditorInternalProps, canvas: RefObject<HTMLCanvasElement | null>, allowsSelection: () => boolean,
): { presentation: PeerlessPresentation | null; pending: PeerlessPresentation | null; failure: Error | null } {
  const fonts = useStableFonts(props.fonts);
  const { fontPolicy, appFontFaces } = props;
  const collaboration = props.collaboration;
  const initialUpdate = useRef(collaboration?.initialUpdate);
  const update = collaboration?.initialUpdate;
  if (initialUpdate.current !== update && (!initialUpdate.current || !update ||
    initialUpdate.current.length !== update.length || !initialUpdate.current.every((byte, index) => byte === update[index]))) {
    initialUpdate.current = update;
  }
  const { loadHostFontFace } = props;
  const loadsFontFaces = Boolean(props.loadFontFace || loadHostFontFace);
  const fileGeneration = useMemo(() => ({}), [props.file, fonts, props.defaultFonts, props.experimentalSlicedFonts,
    loadsFontFaces, loadHostFontFace, appFontFaces, props.clientId, Boolean(collaboration), collaboration?.roomId, collaboration?.clientId, initialUpdate.current]);
  const defaultWarnFonts = useFontWarning(fileGeneration);
  const warnFonts = props.warnFontFaces ?? defaultWarnFonts;
  const latestFile = useRef(fileGeneration);
  latestFile.current = fileGeneration;
  const callbacks = useRef(props);
  callbacks.current = props;
  const [presentation, setPresentation] = useState<PeerlessPresentation | null>(null);
  const [pending, setPending] = useState<PeerlessPresentation | null>(null);
  const requestMode = useRef<((readOnly: boolean) => void) | null>(null);
  const [failure, setFailure] = useState<Error | null>(null);
  const mode = useRef(props.readOnly ?? false);
  useLayoutEffect(() => {
    mode.current = props.readOnly ?? false;
    requestMode.current?.(mode.current);
  }, [props.readOnly]);

  useDocumentLayoutEffect(() => {
    setPresentation(null);
    setPending(null);
    setFailure(null);
    if (!props.file || !canvas.current) return;
    const surface = canvas.current;
    let alive = true;
    let session: PptxWorkerSession | undefined;
    let observedChanges = Boolean(callbacks.current.onChange);
    const sessionCollaboration = props.collaboration && { ...props.collaboration,
      clientId: props.collaboration.clientId ?? generateCollaborationClientId() };
    let base: PeerlessViewStore | undefined;
    let run: PeerlessPresentation | undefined;
    let framePainter: ReturnType<typeof createCommandFramePainter> | undefined;
    let displayedPainter: ReturnType<typeof createCommandFramePainter> | undefined;
    let echoPainter: ReturnType<typeof createLocalEchoPainter> | undefined;
    const images = createCommandFrameImages();
    const thumbnailImages = createCommandFrameImages({ maxDimension: THUMBNAIL_IMAGE_DIMENSION, reuse: images });
    const paintFonts = createPptxPaintFontForwarder();
    let activeImages: ReturnType<typeof images.pin> | undefined;
    let fatal: PptxWorkerEditorFailedError | undefined;
    let failedView: PeerlessViewSnapshot | undefined;
    let fit: SlideFit | undefined;
    let queuedFrame: PeerlessConfirmedFrame | undefined;
    let visual: PeerlessVisualSnapshot | null = null;
    let prerenderPresented = false;
    let rolledBackThroughSeq = -1;
    let cancelIdle: (() => void) | undefined;
    let draining = false;
    let changeSeq: number | undefined;
    let changeEvent: PresentationCommandAck['change'];
    let notifiedVersion: string | undefined;
    const notifyDocumentVersion = (version: string) => {
      if (notifiedVersion === version) return;
      notifiedVersion = version;
      try { callbacks.current.onDocumentChange?.({ version }); }
      catch (error) { console.error('documentChange listener threw:', error); }
    };
    let cancelCheckpoint: (() => void) | undefined;
    const fileView = props.file instanceof Uint8Array ? props.file : new Uint8Array(props.file);
    let recoveryBase: Blob | undefined = new Blob([fileView.buffer instanceof ArrayBuffer &&
      !(fileView.buffer as ArrayBuffer & { resizable?: boolean }).resizable ? fileView as Uint8Array<ArrayBuffer> : new Uint8Array(fileView)]);
    const recovery = peerlessRecoveryFactory.create(recoveryBase);
    const readRecoveryBase = async () => {
      if (!recoveryBase?.size) throw new Error('Recovery baseline is unavailable');
      try { return new Uint8Array(await recoveryBase.arrayBuffer()); }
      catch { throw new Error('Recovery baseline is unavailable'); }
    };
    let firstPainted = false;
    let published = false;
    let paintedFrame: PresentationCommandFrame | undefined;
    let paintedView: PeerlessViewSnapshot | undefined;
    let modeSequence = 0;
    let acknowledgedMode = 0;
    let requestedMode = mode.current;
    let modeClient: PresentationCommandClient | undefined;
    const queuedModes: { sequence: number; readOnly: boolean }[] = [];
    const openingModes = new Set<Promise<unknown>>();
    const dirty = new Map<string, number>();
    const vanished = new Set<string>();
    const pendingMedia = new Map<string, ArrayBuffer>();
    const installedFonts: FontFace[] = [];
    const suppliedFamilies = new Set(fonts.map((font) => font.family.trim().toLowerCase()));
    const faceKey = (font: { family: string; bold?: boolean; italic?: boolean }) =>
      JSON.stringify([font.family.trim().toLowerCase(), Boolean(font.bold), Boolean(font.italic)]);
    const suppliedFaces = new Set(fonts.map(faceKey));
    const disposers: (() => void)[] = [];
    const failureListeners = new Set<() => void>();
    const visualListeners = new Set<() => void>();
    let wake!: () => void;
    let changed = new Promise<void>((resolve) => { wake = resolve; });
    const signal = () => { wake(); changed = new Promise<void>((resolve) => { wake = resolve; }); };
    const currentFile = () => alive && latestFile.current === fileGeneration;
    const current = () => currentFile() && !fatal;
    const notifyError = (error: Error) => {
      try {
        if (current()) callbacks.current.onError?.(error, { recoverable: true });
        else callbacks.current.onError?.(error);
      } catch {}
    };
    const require = () => {
      if (!currentFile()) throw new PptxWorkerEditorDisposedError();
      if (fatal) throw fatal;
    };
    const modeReady = () => acknowledgedMode === modeSequence;
    const hydrated = () => current() && modeReady() && Boolean(base) && (base!.getSnapshot().confirmed === null ||
      firstPainted && Boolean(fit?.scale) && visual?.fit === fit && paintedView?.confirmed === queuedFrame);
    const selectionEnabled = () => current() && published && Boolean(base?.getSnapshot().confirmed);
    const inputEnabled = () => selectionEnabled() && modeReady() && !mode.current &&
      !base?.getSnapshot().editState.readOnly;
    const notifyVisual = () => { for (const listener of visualListeners) listener(); };
    const report = (cause: unknown) => {
      if (!current()) return;
      fatal = cause instanceof PptxWorkerEditorFailedError ? cause : new PptxWorkerEditorFailedError(cause);
      const event = changeEvent;
      if (changeSeq !== undefined && modeClient && (!event || (event.throughSeq >= changeSeq &&
        event.throughSeq <= modeClient.state.throughSeq && event.version === modeClient.state.version))) {
        changeSeq = undefined;
        changeEvent = undefined;
        if (event) { try { callbacks.current.onChange?.(event.snapshot); } catch {} }
        notifyDocumentVersion(event?.version ?? modeClient.state.version);
      }
      cancelIdle?.(); cancelIdle = undefined;
      cancelCheckpoint?.(); cancelCheckpoint = undefined;
      framePainter?.freeze();
      if (framePainter !== displayedPainter) framePainter?.dispose();
      echoPainter?.dispose(); echoPainter = undefined;
      activeImages?.release(); activeImages = undefined;
      images.dispose();
      thumbnailImages.dispose();
      for (const face of installedFonts.splice(0)) document.fonts.delete(face);
      if (base) {
        const view = paintedView ?? base.getSnapshot();
        failedView = { ...view, focused: false, caret: null, selectionRects: [],
          composition: null, echo: null, pending: [], waitingInputCount: 0,
          editState: { ...view.editState, readOnly: true,
            toolbar: { ...view.editState.toolbar, canEditText: false } } };
        if (visual) visual = { ...visual, view: failedView };
      }
      signal(); notifyVisual();
      for (const listener of failureListeners) { try { listener(); } catch {} }
      setFailure(fatal);
      notifyError(fatal);
      void session?.dispose().catch(() => {});
    };
    const fontsReady = installFonts(fonts, installedFonts, current, warnFonts, paintFonts.installed);
    void fontsReady.catch(report);

    async function whenPainted(): Promise<void> {
      while (true) {
        require();
        const next = changed;
        if (hydrated()) return;
        await next;
      }
    }

    async function whenPaintedThrough(throughSeq: number): Promise<void> {
      while (true) {
        require();
        const next = changed;
        if (firstPainted && paintedView && paintedView.confirmed === queuedFrame &&
          paintedView.presentedThroughSeq >= throughSeq) return;
        if (rolledBackThroughSeq >= throughSeq) throw new Error('Slide paint was rolled back');
        await next;
      }
    }

    async function waitForMode(token: SlideFit, currentPaint: () => boolean): Promise<void> {
      while (current() && fit === token && currentPaint() && !modeReady()) await changed;
    }

    function paintLocal(view: PeerlessViewSnapshot, restore = false): void {
      if (!current() || !firstPainted || !visual || fit !== visual.fit || view.confirmed !== visual.view.confirmed) return;
      if (prerenderPresented) return;
      if (restore) echoPainter?.restoreLine(view); else echoPainter?.paintEcho(view);
      paintedView = view;
      visual = { ...visual, view };
      notifyVisual();
    }

    function paintFrame(frame: PeerlessConfirmedFrame, view: PeerlessViewSnapshot): void {
      if (!current()) return;
      const suppliedImages = [...pendingMedia].map(([assetId, bytes]) => ({ assetId, bytes }));
      const workerPaint = session && pptxWorkerRenderClients.get(session)?.supported && !peerlessEchoStores.has(base!);
      images.ingest([...suppliedImages, ...frame.frame.media]);
      const nextImages = workerPaint ? undefined : images.pin(frame, suppliedImages);
      activeImages?.release(); activeImages = nextImages;
      queuedFrame = frame;
      firstPainted = false;
      cancelIdle?.(); cancelIdle = undefined;
      signal();
      if (visual?.view.confirmed?.frame.slideId !== frame.frame.slideId) notifyVisual();
      if (!fit?.scale || !framePainter) return;
      const supplied = [...pendingMedia].map(([assetId, bytes]) => ({ assetId, bytes }));
      pendingMedia.clear();
      try { framePainter.paintFrame(frame, view, supplied); }
      catch (error) { if (modeClient && !presentationSharedInputs.get(modeClient)) report(error); throw error; }
      void framePainter.whenPainted().catch(report);
    }

    function sendModes(): void {
      const client = modeClient;
      if (!current() || !client) return;
      for (const { sequence, readOnly } of queuedModes.splice(0)) {
        const operation: Promise<void> = (base ?? client).dispatch({ kind: 'setReadOnly', payload: { readOnly,
          inputTime: performance.now(), undoGroup: 'mode' } }).then((ack) => {
          if (!current() || sequence !== modeSequence || ack.editState.readOnly !== requestedMode) return;
          acknowledgedMode = sequence;
          for (const listener of failureListeners) listener();
          schedule(client);
        }).catch(report).finally(() => { openingModes.delete(operation); signal(); });
        if (!base) openingModes.add(operation);
      }
    }

    function setReadOnly(readOnly: boolean): void {
      if (!current() || requestedMode === readOnly) return;
      requestedMode = readOnly;
      queuedModes.push({ sequence: ++modeSequence, readOnly });
      signal();
      for (const listener of failureListeners) listener();
      sendModes();
    }
    requestMode.current = setReadOnly;

    function schedule(client: PresentationCommandClient): void {
      if (!current() || !base || (base.getSnapshot().confirmed && !firstPainted) || cancelIdle || draining) return;
      cancelIdle = idle(() => {
        cancelIdle = undefined;
        if (!current() || !base) return;
        const view = base.getSnapshot();
        if (view.confirmed && (!firstPainted || !paintedFrame ||
          paintedView?.confirmed !== view.confirmed || view.presentedThroughSeq < client.state.throughSeq)) return;
        draining = true;
        void drain(client).catch(report).finally(() => {
          draining = false;
          if (current() && (dirty.size > 0 || changeSeq !== undefined)) schedule(client);
        });
      });
    }

    async function saveCheckpoint(client: PresentationCommandClient): Promise<void> {
      await base?.fence(); await whenPainted();
      if (!current()) return;
      const result = await client.checkpoint?.({ rebase: recovery.needsRebase() });
      if (current() && result) recovery.checkpoint(result);
    }

    function scheduleCheckpoint(client: PresentationCommandClient): void {
      if (cancelCheckpoint) return;
      cancelCheckpoint = peerlessCheckpointTimer.start(() => { cancelCheckpoint = undefined; void saveCheckpoint(client).catch(report); });
    }

    async function drain(client: PresentationCommandClient): Promise<void> {
      if (!base || !current()) return;
      await whenPainted();
      const pendingSeq = changeSeq;
      if (pendingSeq !== undefined) {
        if (callbacks.current.onChange) {
          await base.fence();
          if (!current()) return;
          await whenPainted();
          const event = changeEvent;
          if (event) {
            changeEvent = undefined;
            if (changeSeq !== undefined && changeSeq <= event.throughSeq) changeSeq = undefined;
            if (event.throughSeq <= client.state.throughSeq && event.version === client.state.version) {
              try { callbacks.current.onChange?.(event.snapshot); } catch {}
              notifyDocumentVersion(event.version);
            }
          } else {
          const reply = await client.read();
          if (!current()) return;
          await whenPainted();
          let snapshot: DeckSnapshot | undefined;
          if (reply.result.ok) {
            snapshot = client.access ? await client.access('snapshot') : { widthEmu: client.state.size.width,
              heightEmu: client.state.size.height, slides: reply.result.slides };
            if (!current()) return;
          }
          if (changeSeq !== undefined && changeSeq <= Math.max(pendingSeq, reply.throughSeq)) changeSeq = undefined;
          if (snapshot) {
            try { callbacks.current.onChange?.(snapshot); } catch {}
            notifyDocumentVersion(client.state.version);
          }
          }
        } else if (callbacks.current.onDocumentChange) {
          await base.fence();
          if (!current()) return;
          await whenPainted();
          changeSeq = undefined;
          changeEvent = undefined;
          notifyDocumentVersion(client.state.version);
        } else { changeSeq = undefined; changeEvent = undefined; }
      }
      if (!current()) return;
      await whenPainted();
      const activeId = base.getSnapshot().confirmed?.frame.slideId;
      if (activeId) dirty.delete(activeId);
      const entry = dirty.entries().next().value;
      if (!entry) return;
      const [slideId, generation] = entry;
      const cached = base.getSnapshot().thumbnails.get(slideId);
      const reply = await client.thumbnail(slideId, cached?.frame.slideRevision).catch((error: unknown) => {
        if (!client.state.slides.some((slide) => slide.id === slideId)) return null;
        throw error;
      });
      if (!reply) return;
      if (!current()) return;
      if (reply.session !== client.state.session || reply.incarnation !== client.state.incarnation ||
        reply.epoch !== client.state.epoch) return;
      if (reply.status === 'refused') { vanished.add(slideId); dirty.delete(slideId); return; }
      if (reply.status === 'frame') {
        for (const asset of reply.frame.media) {
          pendingMedia.set(asset.assetId, asset.bytes);
        }
        base.installMedia(reply.frame.media);
      }
      await whenPainted();
      if (dirty.get(slideId) !== generation) return;
      if (reply.status === 'frame') {
        base.installThumbnail(reply.frame);
      }
      if (dirty.get(slideId) === generation) dirty.delete(slideId);
    }

    const fontRequests = loadHostFontFace && new AbortController();
    const fontFaceLoading: FontFaceLoading = loadsFontFaces ? {
      pptxFontFaceLoader: async (request, retry) => {
        const face = fontRequests && await loadHostFontFace?.(request, (error) => { if (current()) warnFonts(error); },
          fontRequests.signal, retry);
        return face ?? (fontRequests?.signal.aborted || 'kind' in request ? null : await callbacks.current.loadFontFace?.(request) ?? null);
      },
    } : {};
    try {
      session = peerlessSessionOpener.open(props.file, Object.assign({
        fonts, defaultFonts: props.defaultFonts, slicedFonts: props.experimentalSlicedFonts, clientId: props.clientId, collaboration: sessionCollaboration,
        readOnly: mode.current, observeChanges: observedChanges,
        activeSlideIndex: Number.isInteger(props.initialSlide) ? Math.max(0, props.initialSlide! - 1) : 0,
      }, { pptxDefaultFontInstaller: (faces: Parameters<typeof installDefaultFonts>[0], allowed?: (family: string) => boolean) =>
        installDefaultFonts(loadsFontFaces
          ? faces.filter((face) => (fontPolicy?.kind === 'host' && face.kind === 'coverage') || !suppliedFaces.has(faceKey(face))) : faces,
          installedFonts, current, warnFonts, (family) => (loadsFontFaces || !suppliedFamilies.has(family.trim().toLowerCase())) &&
            (allowed?.(family) ?? true)),
      ...fontFaceLoading,
      ...(fontPolicy ? { fontPolicy } : {}),
      ...(fontPolicy?.kind === 'bundled' && fontPolicy.baseUrl !== undefined ? {
        [missingFontPackReporter]: (error: Error) => { if (current()) callbacks.current.reportMissingFontPack?.(error); },
      } : {}),
      ...(appFontFaces ? { appFontFaces } : {}) }));
      disposers.push(session.subscribeFailure(report));
      const owner = session;
      paintFonts.attach(owner);
      void owner.ready.then((client) => {
        if (!current()) return;
        recovery.open(client.takeRecoveryUpdate?.(), client.state.throughSeq, client.state.version,
          client.state.recoveryBaseline, client.state.recoveryEngine);
        disposers.push(client.subscribe((ack) => {
          if (current()) recovery.append(ack.throughSeq, ack.version, ack.updates ?? []);
        }));
        const cacheMedia = (assets: PresentationCommandFrame['media']) => {
          if (!current()) return;
          for (const asset of assets) pendingMedia.set(asset.assetId, asset.bytes);
        };
        disposers.push(client.subscribeMedia(cacheMedia));
        modeClient = client;
        if (!queuedModes.length) {
          requestedMode = client.state.editState.readOnly;
          setReadOnly(mode.current);
        }
        sendModes();
      }).catch(report);
      const slicedModule = props.experimentalSlicedFonts ? import('./peerlessFontCoverage') : undefined;
      void Promise.all([owner.ready, fontsReady, slicedModule]).then(async ([client, , sliced]) => {
        while (current() && openingModes.size) await Promise.all([...openingModes]);
        if (!current()) return;
        base = peerlessViewStoreFactory.create(client, {
          checkpoint(pixels) {
            const restoreFrame = framePainter?.checkpoint(pixels);
            const restoreEcho = echoPainter?.checkpoint();
            const savedImages = activeImages?.retain();
            const saved = { queuedFrame, paintedFrame, paintedView, firstPainted, fit, visual, prerenderPresented,
              pendingMedia: new Map(pendingMedia) };
            let settled = false;
            const finish = () => {
              if (settled) return;
              settled = true;
              restoreFrame?.commit?.(); restoreEcho?.commit?.(); savedImages?.release();
            };
            return Object.assign(() => {
              if (settled) return;
              if (current() && fit === saved.fit) {
                ({ queuedFrame, paintedFrame, paintedView, firstPainted, visual, prerenderPresented } = saved);
                activeImages?.release(); activeImages = savedImages?.retain();
                pendingMedia.clear();
                for (const [assetId, bytes] of saved.pendingMedia) pendingMedia.set(assetId, bytes);
              }
              try {
                restoreFrame?.(); restoreEcho?.();
                void framePainter?.whenPainted().catch(report);
                signal(); schedule(client);
              } finally { finish(); }
            }, { commit: finish });
          },
          paintFrame,
          onPaintRollback(throughSeq) {
            rolledBackThroughSeq = Math.max(rolledBackThroughSeq, throughSeq);
            signal();
          },
          paintEcho: (view) => paintLocal(view),
          restoreLine: (view) => paintLocal(view, true),
          resync: () => framePainter?.resync?.(),
        }, { onError: (error) => notifyError(error instanceof PptxCommandRefusedError ? error
          : new PptxWorkerEditorFailedError(error)) }, allowsSelection);
        const original = base;
        const getSnapshot = original.getSnapshot.bind(original);
        const subscribePresentation = original.subscribePresentation.bind(original);
        const subscribeEditState = original.subscribeEditState.bind(original);
        const dispatch = original.dispatch.bind(original);
        const fence = original.fence.bind(original);
        const setSelection = original.setSelection.bind(original);
        const setFocused = original.setFocused.bind(original);
        const beginComposition = original.beginComposition.bind(original);
        const updateComposition = original.updateComposition.bind(original);
        const installThumbnail = original.installThumbnail.bind(original);
        const subscribe = (listen: (listener: () => void) => () => void, listener: () => void) => {
          const off = listen(listener);
          failureListeners.add(listener);
          return () => { off(); failureListeners.delete(listener); };
        };
        let gatedSource: PeerlessViewSnapshot | undefined;
        let gatedView: PeerlessViewSnapshot | undefined;
        const guarded: Pick<PeerlessViewStore, 'getSnapshot' | 'subscribePresentation' | 'subscribeEditState' |
          'dispatch' | 'fence' | 'setSelection' | 'setFocused' | 'beginComposition' | 'updateComposition' | 'installThumbnail'> = {
          getSnapshot: () => {
            if (failedView) return failedView;
            const view = getSnapshot();
            if (!mode.current && modeReady()) return view;
            if (gatedSource !== view) {
              gatedSource = view;
              gatedView = { ...view, editState: { ...view.editState, readOnly: true } };
            }
            return gatedView!;
          },
          subscribePresentation: (listener) => subscribe(subscribePresentation, listener),
          subscribeEditState: (listener) => subscribe(subscribeEditState, listener),
          dispatch: (intent, options) => {
            try {
              require();
              const admission = PRESENTATION_COMMAND_ADMISSION[intent.kind];
              if (admission === 'local-write' && (mode.current || !modeReady() || getSnapshot().editState.readOnly)) {
                throw new Error('The editor is read-only');
              }
              if (admission !== 'mode' && intent.kind !== 'collabPipe' && !selectionEnabled() && !['undo', 'redo', 'applyEdits', 'registerFont', 'invoke', 'insertSlide', 'setChangeObserver'].includes(intent.kind)) {
                throw new Error('Slide input is unavailable');
              }
              return dispatch(intent, options);
            } catch (error) { return Promise.reject(error); }
          },
          fence: async () => { require(); await fence(); require(); },
          setSelection: (selection) => { require(); setSelection(selection); },
          setFocused: (focused) => { if (current()) setFocused(focused); },
          beginComposition: (id, time) => { require(); if (inputEnabled()) beginComposition(id, time); },
          updateComposition: (text) => { if (inputEnabled()) updateComposition(text); },
          installThumbnail: (frame) => current() && installThumbnail(frame),
        };
        const store = Object.assign(original, guarded);
        if (client.state.frame) installCoveringFrame(original, client.state.frame);
        for (const slide of client.state.slides) {
          if (slide.id !== client.state.activeSlideId) dirty.set(slide.id, 0);
        }
        disposers.push(client.subscribe((ack) => {
          if (!current()) return;
          if (ack.slides) {
            const restored = new Set(ack.slides.map((slide) => slide.id));
            for (const id of vanished) if (restored.has(id)) vanished.delete(id);
          }
          for (const id of ack.dirtySlideIds) if (!vanished.has(id)) dirty.set(id, (dirty.get(id) ?? 0) + 1);
          if (ack.slides) {
            const ids = new Set(ack.slides.map((slide) => slide.id));
            for (const id of dirty.keys()) if (!ids.has(id)) dirty.delete(id);
            if (ack.activeSlideId === null) {
              queuedFrame = undefined;
              paintedFrame = undefined;
              paintedView = getSnapshot();
              visual = null;
              firstPainted = false;
              framePainter?.freeze();
              notifyVisual(); signal();
            }
          }
          for (const id of base!.getSnapshot().dirtyThumbnailIds) {
            if (!vanished.has(id) && !dirty.has(id)) dirty.set(id, 0);
          }
          if (ack.outcomes.some((outcome) => outcome.committed)) scheduleCheckpoint(client);
          if ((callbacks.current.onChange || callbacks.current.onDocumentChange) && ack.outcomes.some((outcome) => outcome.committed)) { changeSeq = ack.throughSeq; changeEvent = ack.change; }
          schedule(client);
        }));
        const subscribeVisual = (listener: () => void) => {
          visualListeners.add(listener);
          return () => { visualListeners.delete(listener); };
        };
        const fontCoverage = sliced?.createPeerlessFontCoverage(client, current);
        if (fontCoverage) disposers.push(() => fontCoverage.dispose());
        run = {
          fontCoverage,
          fileGeneration, session: owner, client, store, images, thumbnailImages, collaborationClientId: sessionCollaboration?.clientId,
          openedVersion: client.state.version,
          visual: { subscribePresentation: subscribeVisual, getSnapshot: () => failedView ?? paintedView ?? getSnapshot() },
          getVisualSnapshot: () => visual,
          pluginVisual: () => prerenderPresented ||
            visual?.view.confirmed?.frame.slideId !== getSnapshot().confirmed?.frame.slideId ? null : visual,
          subscribeVisual,
          get ready() { return whenPainted(); },
          get current() { return current(); },
          get selectionEnabled() { return selectionEnabled(); },
          get inputEnabled() { return inputEnabled(); },
          get hydrated() { return hydrated(); },
          get failure() { return fatal; },
          require, whenPaintedThrough, setReadOnly,
          setChangeObserver(enabled) {
            if (!current() || observedChanges === enabled) return;
            observedChanges = enabled;
            void store.dispatch({ kind: 'setChangeObserver', payload: { enabled, inputTime: performance.now(), undoGroup: 'observer' } }).catch(report);
          },
          get lastFile() {
            if (!currentFile()) throw new PptxWorkerEditorDisposedError();
            return recovery.lastFile;
          },
          async recover() {
            if (!currentFile()) throw new PptxWorkerEditorDisposedError();
            if (!fatal) await saveCheckpoint(client);
            if (!currentFile()) throw new PptxWorkerEditorDisposedError();
            const baseline = recovery.baseline && recovery.validate();
            if (baseline?.kind === 'source' && !recoveryBase?.size) throw new Error('Recovery baseline is unavailable');
            const unrecoveredIntents: PeerlessUnrecoveredIntent[] = (client.pendingIntents?.() ?? [])
              .filter(({ intent }) => PRESENTATION_COMMAND_ADMISSION[intent.kind] === 'local-write' && !UNREPORTED_WRITES.has(intent.kind))
              .map(({ seq, intent }) => ({ seq, kind: intent.kind, reason: 'unknown-outcome' }));
            const reported = <T extends object>(result: T): T & { unrecoveredIntents?: PeerlessUnrecoveredIntent[] } => {
              if (!unrecoveredIntents.length) return result;
              notifyError(new Error(`Recovery left out ${unrecoveredIntents.length} edit(s) made just before the failure, `
                + 'because whether they were applied is unknown'));
              return { ...result, unrecoveredIntents };
            };
            if (!recovery.hasUncheckpointedUpdates()) {
              const saved = recovery.saved;
              const bytes = saved.bytes?.slice() ?? await readRecoveryBase();
              if (!currentFile()) throw new PptxWorkerEditorDisposedError();
              return reported({ ...saved, bytes, recovery: true as const });
            }
            if (!baseline) throw new Error('Recovery baseline is unavailable');
            const journal = recovery.journal.slice();
            let source: Uint8Array | undefined = await readRecoveryBase();
            if (!currentFile()) throw new PptxWorkerEditorDisposedError();
            const recovering = peerlessSessionOpener.open(source, Object.assign({ fonts, defaultFonts: props.defaultFonts,
              slicedFonts: props.experimentalSlicedFonts,
              ...(baseline.kind === 'update' ? { initialUpdate: baseline.update } : {}) },
            fontPolicy ? { fontPolicy } : {}, appFontFaces ? { appFontFaces } : {}, loadHostFontFace ? fontFaceLoading : {}));
            source = undefined;
            try {
              const replay = await recovering.ready;
              if (baseline.kind === 'source' && replay.state.recoveryEngine !== baseline.engine) {
                throw new Error('Recovery baseline is unavailable');
              }
              const updates = journal.filter((entry) => entry.throughSeq > baseline.throughSeq).flatMap((entry) => entry.updates);
              for (const batch of recoveryUpdateBatches(updates)) {
                if (!currentFile()) throw new PptxWorkerEditorDisposedError();
                const ack = await replay.dispatch({ kind: 'applyRemoteUpdate', payload: Object.assign({ bytes: batch,
                  inputTime: 0, undoGroup: 'recovery' }, { journal: true }) });
                if (ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled')) {
                  throw new Error('Recovery update refused');
                }
              }
              const bytes = await replay.save();
              if (!currentFile()) throw new PptxWorkerEditorDisposedError();
              const latest = journal[journal.length - 1]!;
              return reported({ bytes, throughSeq: latest.throughSeq, version: latest.version, recovery: true as const });
            } finally { await recovering.dispose(); }
          },
          async installFont(face) {
            require();
            suppliedFamilies.add(face.family.trim().toLowerCase());
            await installFonts([face], installedFonts, current, warnFonts, paintFonts.installed);
            require();
          },
          prerenderSlide(slideId) {
            if (current() && framePainter) peerlessPrerenders.get(framePainter)?.request(slideId);
          },
          dropPrerender() {
            if (framePainter) peerlessPrerenders.get(framePainter)?.drop();
          },
          presentPrerendered(slideId) {
            const presented = Boolean(current() && framePainter && peerlessPrerenders.get(framePainter)?.present(slideId, client.state.version));
            if (presented) { prerenderPresented = true; notifyVisual(); }
            return presented;
          },
          settlePrerendered(slideId) {
            const prerender = framePainter && peerlessPrerenders.get(framePainter);
            if (!current() || !prerender?.presented() || getSnapshot().confirmed?.frame.slideId === slideId) return;
            if (prerender.restore()) {
              prerenderPresented = false;
              paintLocal(getSnapshot());
              notifyVisual();
            }
          },
          fit(token) {
            if (!current() || !getSnapshot().confirmed || fit === token) return;
            fit = token;
            firstPainted = false;
            echoPainter?.dispose(); echoPainter = undefined;
            framePainter?.freeze();
            if (framePainter !== displayedPainter) framePainter?.dispose();
            framePainter = undefined;
            signal();
            if (!token.scale) return;
            let preparedEcho: ReturnType<typeof createLocalEchoPainter> | undefined;
            const render = pptxWorkerRenderClients.get(owner);
            const factory: typeof createCommandFramePainter = render?.supported && !peerlessEchoStores.has(original)
              ? (target, options) => createWorkerFramePainter(target, render, { ...options, mainFirstFrame: true })
              : peerlessPainterFactories.frame;
            framePainter = factory(surface, {
              ...token, images, fontCoverage, current: (frame) => current() && fit === token && (!frame || frame === queuedFrame),
              beforeCommit: (currentPaint) => waitForMode(token, currentPaint),
              compose(raster, frame) {
                if (!current() || fit !== token || getSnapshot().confirmed !== frame) return;
                const view = getSnapshot();
                if (!view.echo && view.selection?.anchor === view.selection?.focus) return;
                const pixels = surface.ownerDocument.createElement('canvas');
                sizeCanvasForSlide(pixels, frame.displayList, token.dpr, token.scale);
                const ctx = pixels.getContext('2d');
                if (!ctx) { pixels.width = pixels.height = 0; throw new Error('Slide canvas is unavailable'); }
                let preparingEcho = true;
                let echo: ReturnType<typeof createLocalEchoPainter> | undefined;
                try {
                  ctx.drawImage(raster.canvas, 0, 0);
                  echo = peerlessPainterFactories.echo(pixels, { ...token,
                    current: () => current() && fit === token && (preparingEcho || firstPainted) });
                  echo.paintEcho(view);
                } catch (error) { echo?.dispose(); pixels.width = pixels.height = 0; throw error; }
                preparedEcho = echo;
                return { canvas: pixels, release() {
                  preparingEcho = false;
                  if (echo !== echoPainter) echo?.dispose();
                  pixels.width = pixels.height = 0;
                } };
              },
              onAdopt(frame) {
                if (!current() || fit !== token || !firstPainted || frame !== queuedFrame || getSnapshot().confirmed !== frame) return;
                echoPainter?.dispose();
                echoPainter = peerlessPainterFactories.echo(surface, { ...token,
                  current: () => current() && firstPainted && fit === token });
                echoPainter.paintEcho(getSnapshot());
              },
              onCommit(frame) {
                if (!current() || fit !== token || frame !== queuedFrame || getSnapshot().confirmed !== frame) return;
                const view = getSnapshot();
                echoPainter?.dispose();
                const previous = displayedPainter;
                displayedPainter = framePainter;
                if (previous !== displayedPainter) previous?.dispose();
                paintedFrame = frame.frame;
                paintedView = view;
                firstPainted = true;
                visual = { view, fit: token };
                prerenderPresented = false;
                echoPainter = preparedEcho ?? peerlessPainterFactories.echo(surface, { ...token,
                  current: () => current() && firstPainted && fit === token });
                if (preparedEcho) { preparedEcho.attach(surface); preparedEcho = undefined; }
                else echoPainter.paintEcho(view);
                flushSync(() => {
                  if (!published) { published = true; setPresentation(run!); }
                  notifyVisual();
                });
                signal(); schedule(client);
              },
            });
            const view = getSnapshot();
            try { if (view.confirmed) paintFrame(view.confirmed, view); } catch (error) { report(error); }
          },
        };
        setReadOnly(mode.current);
        setPending(run);
        if (getSnapshot().confirmed === null) { published = true; setPresentation(run); signal(); }
      }).catch(report);
    } catch (error) { report(error); }
    return () => {
      alive = false;
      fontRequests?.abort();
      recoveryBase = undefined;
      if (requestMode.current === setReadOnly) requestMode.current = null;
      signal();
      cancelIdle?.();
      for (const dispose of disposers) dispose();
      base?.dispose();
      echoPainter?.dispose();
      framePainter?.dispose();
      if (displayedPainter !== framePainter) displayedPainter?.dispose();
      const ctx = surface.getContext('2d');
      ctx?.setTransform(1, 0, 0, 1, 0, 0);
      ctx?.clearRect(0, 0, surface.width, surface.height);
      activeImages?.release();
      images.dispose();
      thumbnailImages.dispose();
      paintFonts.dispose();
      pendingMedia.clear();
      for (const face of installedFonts) document.fonts.delete(face);
      cancelCheckpoint?.();
      visualListeners.clear(); failureListeners.clear();
      if (!fatal) void session?.dispose().catch(() => {});
    };
  }, [fileGeneration, canvas, warnFonts, allowsSelection]);

  useLayoutEffect(() => {
    const run = presentation?.fileGeneration === fileGeneration ? presentation : null;
    if (!run?.current) return;
    run.setChangeObserver(Boolean(props.onChange));
  }, [presentation, fileGeneration, Boolean(props.onChange)]);

  return { presentation: presentation?.fileGeneration === fileGeneration ? presentation : null,
    pending: pending?.fileGeneration === fileGeneration ? pending : null, failure };
}
