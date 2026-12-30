import { useCallback, useEffect, useMemo, useRef, useState } from "react";

import Editor, { prepareFile, type EditorApi, type EditorTranslations, type EditorView, type PreparedFile } from "../../../../shared/editor-host/Editor";
import { SessionEndedError, StructureError, type SessionApi, type JoinResponse } from "./api";
import { displayUserName, randomClientId, type WopiPageConfig } from "./config";
import type { XlsxPosition, XlsxStructuralOp } from "@betteroffice/xlsx-react";
import type { CopyState } from "../../src/baseline";
import type { PostMessageBridge, SaveOptions, WopiView } from "./postMessage";
import { closeDocument, finishClose, flushDocumentInput, recoverDocument, saveDocument } from "./documentActions";
import { FailurePage } from "./failure";
import { movedPosition } from "./position";
import { editorErrorText, numberLocale, pageStrings, type PageStrings } from "./translations";
import { createWopiTransport, type WopiTransport } from "./transport";

type SaveState = "idle" | "saving" | "saved" | "failed";
const MAX_TIMER_MS = 2_147_483_647;
/** Someone who pressed a key more recently than this is still typing. */
const TYPING_PAUSE_MS = 1500;

function sessionEndedMessage(text: PageStrings, tokenExpiresAt: number | null, withDownload = false, tokenExpiring = false): string {
  if (tokenExpiring || (tokenExpiresAt !== null && tokenExpiresAt <= Date.now())) {
    return withDownload ? text.accessEndedDownload : text.accessEnded;
  }
  return withDownload ? text.sessionEndedDownload : text.sessionEnded;
}

function downloadFile(bytes: Uint8Array, name: string): void {
  const url = URL.createObjectURL(new Blob([bytes.slice().buffer], { type: "application/octet-stream" }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = name;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 0);
}

/** Records page progress for diagnostics. */
export function wopiDebug(patch: Record<string, unknown>): void {
  const holder = window as unknown as { __wopiDebug?: Record<string, unknown> };
  holder.__wopiDebug = { ...(holder.__wopiDebug ?? {}), ...patch };
}

export interface Loaded {
  config: WopiPageConfig;
  api: SessionApi;
  bridge: PostMessageBridge;
  file: PreparedFile;
  join: JoinResponse;
  clientId: number;
  i18n?: EditorTranslations;
  actions: {
    save?: (options?: SaveOptions) => Promise<void>;
    close?: () => Promise<void>;
    grabFocus?: () => void;
    views: WopiView[];
  };
}

export async function loadBaseline(api: SessionApi, signal?: AbortSignal): Promise<Pick<Loaded, "file" | "join" | "clientId">> {
  for (;;) {
    signal?.throwIfAborted();
    const source = await api.source(signal);
    signal?.throwIfAborted();
    wopiDebug({ step: "source", sourceBytes: source.bytes.byteLength });
    const join = await api.join(signal);
    signal?.throwIfAborted();
    if (source.baselineGeneration !== join.baselineGeneration) continue;
    wopiDebug({ step: "join", joinFormat: join.format, initialUpdateBytes: join.initialUpdate.byteLength });
    const file = await prepareFile(source.bytes, join.format, { fontBaseUrl: "/fonts/" });
    signal?.throwIfAborted();
    wopiDebug({ step: "prepared", preparedFormat: file.format });
    return { file, join, clientId: randomClientId() };
  }
}

export default function WopiApp({ loaded }: { loaded: Loaded }) {
  const [current, setCurrent] = useState<Loaded | null>(loaded);
  const [error, setError] = useState<string | null>(null);
  const [recoveryName, setRecoveryName] = useState<string | null>(null);
  const position = useRef<XlsxPosition | null>(null);
  const [notice, setNotice] = useState<string | null>(null);
  const rejoin = useCallback((copyName?: string) => { setRecoveryName(copyName ?? null); setCurrent(null); }, []);

  useEffect(() => {
    if (current) return;
    const controller = new AbortController();
    loaded.bridge.start();
    loaded.bridge.frameReady();
    void loadBaseline(loaded.api, controller.signal).then((baseline) => {
      if (controller.signal.aborted) return;
      loaded.actions.views = [{ ViewId: baseline.clientId, UserName: displayUserName(loaded.config.userFriendlyName) }];
      setCurrent({ ...loaded, ...baseline, config: { ...loaded.config, unsavedEdits: baseline.join.unsavedEdits } });
    }).catch((failure: unknown) => {
      if (controller.signal.aborted) return;
      const message = failure instanceof Error ? failure.message : "Could not reopen the document.";
      wopiDebug({ step: "rejoinError", rejoinError: message });
      loaded.bridge.bootFailed();
      setError(message);
    });
    return () => controller.abort();
  }, [current, loaded]);

  if (current) return <WopiEditor loaded={current} onRejoin={rejoin} onNotice={setNotice} notice={notice} recoveryName={recoveryName} position={position} />;
  if (error) return <FailurePage config={loaded.config} bridge={loaded.bridge} message={pageStrings(loaded.config.locale).openFailed} detail={error}
    actions={loaded.actions} release={() => loaded.api.close(AbortSignal.timeout(10_000))} />;
  return (
    <div className="wopi-shell">
      <header className="wopi-bar">
        <span className="wopi-name">{loaded.config.fileName}</span>
        <span className="wopi-status" role="status">{pageStrings(loaded.config.locale).reopening}</span>
      </header>
    </div>
  );
}

function toWopiViews(views: EditorView[], self: EditorView, friendlyName: string): WopiView[] {
  const all = new Map<number, WopiView>();
  all.set(self.clientId, { ViewId: self.clientId, UserName: friendlyName });
  for (const view of views) {
    if (!all.has(view.clientId)) all.set(view.clientId, { ViewId: view.clientId, ...(view.name ? { UserName: view.name } : {}) });
  }
  return [...all.values()];
}

function WopiEditor({ loaded, onRejoin, onNotice, notice, recoveryName, position }: {
  loaded: Loaded;
  onRejoin(copyName?: string): void;
  /** Shows a message in the editor that opens next. */
  onNotice(message: string | null): void;
  notice: string | null;
  recoveryName: string | null;
  position: { current: XlsxPosition | null };
}) {
  const reopened = useRef(position.current !== null).current;
  const { config, api, bridge } = loaded;
  const text = pageStrings(config.locale);
  const [saveState, setSaveState] = useState<SaveState>("idle");
  const [conflictName, setConflictName] = useState<string | null>(null);
  const [banner, setBanner] = useState<string | null>(
    recoveryName ? text.savedAsCopy(recoveryName) : config.viewOnlyReason === "lockedElsewhere" ? text.lockedElsewhere : notice,
  );
  useEffect(() => onNotice(null), [onNotice]);
  const [closed, setClosed] = useState(false);
  const [readOnly, setReadOnly] = useState(!loaded.join.canWrite);
  const writable = useRef(loaded.join.canWrite);
  const [localRecovery, setLocalRecovery] = useState<{ bytes: Uint8Array; name: string } | null>(null);
  const closeRecovery = useRef<"pending" | "downloaded" | null>(null);
  const recoveryVersion = useRef(0);
  /** What the document offered for download contains. */
  const recoveryState = useRef<CopyState | null>(null);
  const downloadedVersion = useRef(0);
  const [recoveryFailed, setRecoveryFailed] = useState(false);
  const [saveProblem, setSaveProblem] = useState<"refused" | "failing" | null>(null);
  const failedSaves = useRef(0);
  const changedOutside = useRef(false);
  const editorApi = useRef<EditorApi | null>(null);
  const transportRef = useRef<WopiTransport | null>(null);
  const editorContainer = useRef<HTMLElement | null>(null);
  const compositionActive = useRef(false);
  const readOnlyPending = useRef(false);
  const permissionController = useRef<AbortController | null>(null);
  const permissionFlush = useRef<Promise<void> | null>(null);
  const loadedSent = useRef(false);
  const modified = useRef(false);
  /** The editor stopped and can no longer save. */
  const editorFailed = useRef(false);
  const changeVersion = useRef(0);
  const localVersion = useRef(0);
  const savedLocalVersion = useRef(0);
  const closing = useRef<Promise<void> | null>(null);
  const finalSaved = useRef(false);
  const closeCompleted = useRef(false);
  const sessionEnded = useRef(false);
  const tokenExpiring = useRef(false);
  const rejoining = useRef(false);
  /** The local version the server had in full when input was blocked. */
  const settled = useRef<number | null>(null);
  const hostChanged = useRef<"changed" | "offered" | null>(null);
  const lastKeyAt = useRef(-Infinity);
  /** The editor may hold input that it has not turned into an edit yet. */
  const inputPending = useRef(false);
  const inputLossShown = useRef(false);
  const othersEdit = useRef<readonly XlsxStructuralOp[] | null>(null);
  const recoveryController = useRef<AbortController | null>(null);
  const handleClosed = useMemo(() => {
    let resolve!: () => void;
    const promise = new Promise<void>((done) => { resolve = done; });
    return { promise, resolve };
  }, []);
  const mounted = useRef(true);
  const lifetime = useRef(new AbortController()).current;
  const userName = displayUserName(config.userFriendlyName);
  const room = useMemo(() => ({ id: "wopi", name: userName }), [userName]);
  const views = useRef<WopiView[]>([{ ViewId: loaded.clientId, UserName: userName }]);
  const applyReadOnly = useCallback((): Promise<void> => {
    if (permissionFlush.current) return permissionFlush.current;
    if (!readOnlyPending.current) {
      setReadOnly(true);
      return Promise.resolve();
    }
    const controller = new AbortController();
    permissionController.current = controller;
    const pending = flushDocumentInput(editorApi.current, {
      signal: controller.signal,
      hasActiveComposition: () => compositionActive.current,
      blockInput: () => { if (editorContainer.current) editorContainer.current.inert = true; },
    }).then(() => {
      if (controller.signal.aborted || !mounted.current) return;
      readOnlyPending.current = false;
      setReadOnly(true);
      if (editorContainer.current && !closing.current && !recoveryController.current && !sessionEnded.current) editorContainer.current.inert = false;
      setBanner((message) => message === text.compositionActive ? null : message);
    }).catch((error: unknown) => {
      if (controller.signal.aborted || !mounted.current) return;
      if (editorContainer.current && compositionActive.current) editorContainer.current.inert = false;
      setBanner(error instanceof Error && error.message === "compositionActive"
        ? text.compositionActive
        : text.inputNotFinished);
      throw error;
    }).finally(() => {
      if (permissionController.current === controller) {
        permissionController.current = null;
        permissionFlush.current = null;
      }
    });
    permissionFlush.current = pending;
    return pending;
  }, []);

  const setWritable = useCallback((canWrite: boolean) => {
    const next = canWrite && (config.tokenExpiresAt === null || config.tokenExpiresAt > Date.now());
    writable.current = next;
    if (next) {
      permissionController.current?.abort();
      permissionController.current = null;
      permissionFlush.current = null;
      readOnlyPending.current = false;
      if (editorContainer.current && !closing.current && !recoveryController.current && !closeRecovery.current) editorContainer.current.inert = false;
      setReadOnly(false);
    } else {
      if (localVersion.current <= savedLocalVersion.current) setSaveProblem((problem) => problem === "failing" ? null : problem);
      if (compositionActive.current) {
        readOnlyPending.current = true;
        if (editorContainer.current) editorContainer.current.inert = false;
      }
      void applyReadOnly().catch(() => {});
    }
  }, [applyReadOnly, config.tokenExpiresAt]);

  useEffect(() => {
    const container = editorContainer.current;
    compositionActive.current = false;
    if (!container) return;
    const start = () => { compositionActive.current = true; };
    const end = () => {
      compositionActive.current = false;
      queueMicrotask(() => {
        if (mounted.current && readOnlyPending.current && !writable.current && !sessionEnded.current && !rejoining.current) void applyReadOnly().catch(() => {});
      });
    };
    const input = () => { if (writable.current) inputPending.current = true; };
    const key = () => { lastKeyAt.current = performance.now(); input(); };
    const inputs = ["pointerdown", "paste", "cut", "drop", "compositionstart"] as const;
    for (const type of inputs) container.addEventListener(type, input, true);
    container.addEventListener("keydown", key, true);
    container.addEventListener("compositionstart", start, true);
    container.addEventListener("compositionend", end, true);
    return () => {
      for (const type of inputs) container.removeEventListener(type, input, true);
      container.removeEventListener("keydown", key, true);
      container.removeEventListener("compositionstart", start, true);
      container.removeEventListener("compositionend", end, true);
      compositionActive.current = false;
    };
  }, [applyReadOnly, closed]);

  /** Whether closing loses no edit the editor made. A stopped editor makes no more, and `close` warns about its input. */
  const localWorkKept = useCallback((): boolean =>
    localVersion.current <= Math.max(savedLocalVersion.current, downloadedVersion.current)
      || (editorFailed.current && transportRef.current?.hasUnacknowledgedUpdates() === false), []);

  const completeClose = useCallback(() => {
    if (closeCompleted.current) return;
    if (!localWorkKept() || compositionActive.current || readOnlyPending.current) {
      setBanner(text.closeRefused);
      throw new Error("localRecoveryRequired");
    }
    closeCompleted.current = true;
    transportRef.current?.disconnect();
    setClosed(true);
    finishClose(config, bridge, window, () => setClosed(true));
  }, [bridge, config, localWorkKept]);

  const offerLocalRecovery = useCallback((bytes: Uint8Array, message?: string) => {
    const suffix = ` (recovered ${new Date().toISOString().replace(/[:.]/g, "-")})`;
    const dot = config.fileName.lastIndexOf(".");
    const name = dot > 0 ? `${config.fileName.slice(0, dot)}${suffix}${config.fileName.slice(dot)}` : `${config.fileName}${suffix}.${config.format}`;
    setLocalRecovery({ bytes, name });
    setBanner(message ?? sessionEndedMessage(text, config.tokenExpiresAt, true, tokenExpiring.current));
  }, [config.fileName, config.format, config.tokenExpiresAt]);

  /** Offers a download when the file went to another application and the host takes no copy. */
  const offerUnsavable = useCallback(async (): Promise<void> => {
    if (hostChanged.current !== "changed") return;
    hostChanged.current = "offered";
    try {
      const result = await recoverDocument(editorApi.current, {
        signal: lifetime.signal,
        hasActiveComposition: () => compositionActive.current,
        hasUnsavedLocalChanges: () => true,
        hasUnacknowledgedUpdates: () => false,
      });
      if (closing.current || closeRecovery.current) return;
      recoveryVersion.current = localVersion.current;
      recoveryState.current = result!.state;
      offerLocalRecovery(result!.bytes, text.unsavable);
    } catch {
      hostChanged.current = "changed";
    }
  }, [lifetime, offerLocalRecovery, text]);

  const recover = useCallback((kind: "baseline" | "local") => {
    if (recoveryController.current) return;
    const controller = new AbortController();
    recoveryController.current = controller;
    if (compositionActive.current && editorContainer.current) editorContainer.current.inert = false;
    let serialized: Uint8Array | null = null;
    const downloaded = () => downloadedVersion.current > 0 && downloadedVersion.current >= localVersion.current;
    setRecoveryFailed(false);
    setBanner(kind === "baseline" ? text.preservingEdits : text.checkingEdits);
    void recoverDocument(editorApi.current, {
      signal: controller.signal,
      hasActiveComposition: () => compositionActive.current,
      blockInput: () => { if (editorContainer.current) editorContainer.current.inert = true; },
      onFlushed: () => {
        readOnlyPending.current = false;
        setReadOnly(true);
      },
      hasUnsavedLocalChanges: () => localVersion.current > savedLocalVersion.current && !downloaded(),
      hasUnacknowledgedUpdates: () => !downloaded() && (transportRef.current?.hasUnacknowledgedUpdates() ?? false),
      ...(kind === "baseline" ? { upload: (bytes: Uint8Array, signal: AbortSignal) => {
        serialized = bytes;
        recoveryVersion.current = localVersion.current;
        return api.recover(bytes, signal);
      } } : {}),
    }).then((result) => {
      if (!mounted.current || controller.signal.aborted) return;
      if (kind === "baseline") {
        onRejoin(result?.copyName);
      } else if (result) {
        offerLocalRecovery(result.bytes);
      } else {
        setBanner(sessionEndedMessage(text, config.tokenExpiresAt, false, tokenExpiring.current));
      }
    }).catch((failure: unknown) => {
      if (!mounted.current || controller.signal.aborted) return;
      if (failure instanceof SessionEndedError && serialized) {
        sessionEnded.current = true;
        handleClosed.resolve();
        offerLocalRecovery(serialized);
        return;
      }
      setRecoveryFailed(true);
      if (!compositionActive.current) setReadOnly(true);
      const message = failure instanceof Error ? failure.message : "Could not preserve local edits.";
      if (serialized) {
        offerLocalRecovery(serialized);
        setBanner(`${message} ${text.downloadUnsaved}`);
        return;
      }
      setBanner(`${message} ${text.retryRecovery}`);
    }).finally(() => {
      if (recoveryController.current === controller) recoveryController.current = null;
    });
  }, [api, config.tokenExpiresAt, handleClosed, offerLocalRecovery, onRejoin]);

  const endSession = useCallback(() => {
    if (lifetime.signal.aborted || sessionEnded.current) return;
    sessionEnded.current = true;
    setSaveProblem((problem) => problem === "failing" ? null : problem);
    permissionController.current?.abort();
    handleClosed.resolve();
    transportRef.current?.disconnect();
    if (finalSaved.current && localVersion.current <= Math.max(savedLocalVersion.current, downloadedVersion.current) && !compositionActive.current && !readOnlyPending.current) completeClose();
    else recover("local");
  }, [completeClose, handleClosed, lifetime, recover]);

  const rejoin = useCallback(() => {
    if (lifetime.signal.aborted || rejoining.current || sessionEnded.current) return;
    rejoining.current = true;
    permissionController.current?.abort();
    lifetime.abort(new Error("rejoinRequired"));
    const kept = settled.current === localVersion.current
      && !editorApi.current?.hasPendingUpdates() && !transportRef.current?.hasUnacknowledgedUpdates();
    transportRef.current?.disconnect();
    if (kept) {
      if (othersEdit.current && position.current) position.current = movedPosition(position.current, othersEdit.current);
      if (modified.current) bridge.modified(false);
      onRejoin();
    } else recover("baseline");
  }, [bridge, lifetime, onRejoin, position, recover]);

  /** Blocks input and waits until the server has every local edit. A rejoin then needs no recovered copy. */
  const settle = useCallback(async (flush: boolean): Promise<void> => {
    const block = () => { if (editorContainer.current) editorContainer.current.inert = true; };
    if (flush) {
      await flushDocumentInput(editorApi.current, {
        signal: lifetime.signal, hasActiveComposition: () => compositionActive.current, blockInput: block,
      });
    } else block();
    const deadline = Date.now() + 3000;
    while (editorApi.current?.hasPendingUpdates() || transportRef.current?.hasUnacknowledgedUpdates()) {
      if (Date.now() > deadline) throw new StructureError("notApplied");
      await new Promise((resolve) => setTimeout(resolve, 20));
      lifetime.signal.throwIfAborted();
    }
    settled.current = localVersion.current;
  }, [lifetime]);

  const unsettle = useCallback(() => {
    settled.current = null;
    if (lifetime.signal.aborted || closing.current || sessionEnded.current) return;
    if (editorContainer.current) editorContainer.current.inert = false;
  }, [lifetime]);

  /** Lets someone else's structural edit through once typing pauses. The server refuses the edit if that takes too long. */
  const yieldTo = useCallback(async (ops: readonly XlsxStructuralOp[], attempt: number): Promise<void> => {
    othersEdit.current = ops;
    const over = () => othersEdit.current !== ops;
    try {
      for (let wait; (wait = lastKeyAt.current + TYPING_PAUSE_MS - performance.now()) > 0;) {
        await new Promise((resolve) => setTimeout(resolve, wait));
        if (over() || lifetime.signal.aborted) return;
      }
      await settle(true);
      if (over()) unsettle();
      else await api.structureReady(attempt);
    } catch {
      unsettle();
    }
  }, [api, lifetime, settle, unsettle]);

  const onStructuralEdit = useCallback(async (ops: readonly XlsxStructuralOp[]): Promise<void> => {
    if (lifetime.signal.aborted) throw new Error(text.stale);
    const previous = position.current;
    const [op] = ops;
    if (op?.type === "addSheet") {
      const cell = { row: 0, col: 0 };
      position.current = { sheet: op.name, index: op.index, selection: { anchor: cell, focus: cell } };
    } else if (op?.type === "renameSheet" && previous) position.current = { ...previous, sheet: op.name };
    try {
      await settle(false);
      await api.structure(loaded.join.baselineGeneration, ops);
    } catch (error) {
      const failure = error instanceof StructureError ? new Error(text[error.kind]) : error;
      if (rejoining.current) {
        if (error instanceof StructureError) onNotice(text[error.kind]);
      } else {
        position.current = previous;
        unsettle();
      }
      throw failure;
    }
  }, [api, lifetime, loaded.join.baselineGeneration, onNotice, position, settle, text, unsettle]);

  const requestSave = useCallback(async (options: SaveOptions = {}): Promise<void> => {
    if (sessionEnded.current || finalSaved.current) throw new Error("sessionEnded");
    if (rejoining.current) throw new Error("rejoinRequired: Recovery must finish before saving or closing.");
    lifetime.signal.throwIfAborted();
    setSaveState("saving");
    try {
      let version = changeVersion.current;
      let local = localVersion.current;
      await saveDocument(editorApi.current, api, {
        ...options,
        signal: lifetime.signal,
        canWrite: () => writable.current,
        hasActiveComposition: () => compositionActive.current,
        hasPendingResync: () => writable.current && (transportRef.current?.hasPendingResync() ?? true),
        captureBarrier: () => {
          const barrier = transportRef.current?.captureSaveBarrier() ?? null;
          version = changeVersion.current;
          local = localVersion.current;
          if (!options.DontTerminateEdit) inputPending.current = false;
          return barrier;
        },
        onProgress: wopiDebug,
      });
      lifetime.signal.throwIfAborted();
      savedLocalVersion.current = Math.max(savedLocalVersion.current, local);
      setSaveState(localVersion.current <= savedLocalVersion.current ? "saved" : "idle");
      failedSaves.current = 0;
      setSaveProblem(null);
      setBanner((message) => message === text.compositionActive || (message === text.notSynced && localVersion.current <= savedLocalVersion.current) ? null : message);
      if (modified.current && changeVersion.current === version && localVersion.current <= savedLocalVersion.current) {
        modified.current = false;
        bridge.modified(false);
      }
    } catch (error) {
      if (error instanceof SessionEndedError) endSession();
      if (!lifetime.signal.aborted) {
        setSaveState("failed");
        if (error instanceof Error && error.message === "compositionActive") setBanner(text.compositionActive);
      }
      throw error;
    }
  }, [api, bridge, lifetime, endSession]);

  const onSaveRequest = useCallback(async (): Promise<boolean> => {
    await requestSave();
    return false;
  }, [requestSave]);

  const close = useCallback((): Promise<void> => {
    if (closeCompleted.current) return Promise.resolve();
    if (sessionEnded.current && !finalSaved.current) return Promise.reject(new Error("sessionEnded"));
    if (rejoining.current) {
      if (recoveryController.current || closeRecovery.current !== "downloaded" || downloadedVersion.current < localVersion.current) {
        return Promise.reject(new Error("rejoinRequired: Recovery must finish before saving or closing."));
      }
      return api.close(AbortSignal.timeout(10_000)).catch(() => {}).then(completeClose);
    }
    if (lifetime.signal.aborted) return Promise.reject(lifetime.signal.reason);
    if (closing.current) return closing.current;
    if (editorFailed.current && inputPending.current && !inputLossShown.current && localWorkKept()) {
      inputLossShown.current = true;
      setBanner(text.inputMayBeLost);
      return Promise.reject(new Error("inputMayBeLost"));
    }
    setSaveState("saving");
    let local = localVersion.current;
    let saveCaptured = false;
    const closeApi = {
      save: (...args: Parameters<typeof api.save>) => api.save(...args),
      close: (signal?: AbortSignal) => api.close(signal, closeRecovery.current === "downloaded" && recoveryVersion.current === localVersion.current ? recoveryState.current : null),
    };
    const pending = closeDocument(editorApi.current, closeApi, {
      signal: lifetime.signal,
      whenClosed: handleClosed.promise,
      finalSaved: (finalSaved.current || !loadedSent.current || editorFailed.current) && localWorkKept() && !compositionActive.current && !readOnlyPending.current,
      onFinalSaved: () => {
        if (saveCaptured) savedLocalVersion.current = Math.max(savedLocalVersion.current, local);
        finalSaved.current = true;
      },
      canWrite: () => writable.current,
      preserveLocalWork: async () => {
        if (permissionFlush.current) await permissionFlush.current;
        if (closeRecovery.current && recoveryVersion.current === localVersion.current && !compositionActive.current && !readOnlyPending.current) return closeRecovery.current === "downloaded";
        if (localVersion.current <= savedLocalVersion.current && !compositionActive.current && !readOnlyPending.current && !editorApi.current?.hasPendingUpdates() && !transportRef.current?.hasUnacknowledgedUpdates()) return true;
        const result = await recoverDocument(editorApi.current, {
          signal: lifetime.signal,
          hasActiveComposition: () => compositionActive.current,
          blockInput: () => { if (editorContainer.current) editorContainer.current.inert = true; },
          onFlushed: () => {
            readOnlyPending.current = false;
            if (!writable.current) setReadOnly(true);
          },
          hasUnsavedLocalChanges: () => localVersion.current > savedLocalVersion.current,
          hasUnacknowledgedUpdates: () => transportRef.current?.hasUnacknowledgedUpdates() ?? false,
        });
        lifetime.signal.throwIfAborted();
        if (!result) return true;
        recoveryVersion.current = localVersion.current;
        recoveryState.current = result.state;
        closeRecovery.current = "pending";
        offerLocalRecovery(result.bytes, text.downloadToClose);
        setSaveState("idle");
        return false;
      },
      hasActiveComposition: () => compositionActive.current,
      hasPendingResync: () => writable.current && (transportRef.current?.hasPendingResync() ?? true),
      captureBarrier: () => {
        const barrier = transportRef.current?.captureSaveBarrier() ?? null;
        local = localVersion.current;
        saveCaptured = barrier !== null;
        return barrier;
      },
      onProgress: wopiDebug,
      setInputBlocked: (blocked) => {
        if (lifetime.signal.aborted) return;
        if (editorContainer.current) editorContainer.current.inert = (blocked && (writable.current || !compositionActive.current)) || sessionEnded.current || (readOnlyPending.current && !compositionActive.current);
      },
      onFailure: (error) => {
        if (lifetime.signal.aborted) return;
        if (error instanceof SessionEndedError) {
          endSession();
          return;
        }
        setSaveState("failed");
        if (sessionEnded.current && !finalSaved.current) return;
        const message = error instanceof Error ? error.message : "Could not close the document.";
        if (!sessionEnded.current && transportRef.current?.hasStopped()) setBanner(text.cutOff);
        else if (message === "saveFailed" || message === "saveTimeout") setSaveProblem((problem) => problem ?? "failing");
        else if (message === "compositionActive") setBanner(text.compositionActive);
        else setBanner(message === "notSynced" ? text.notSynced : message);
      },
    }, completeClose).catch(() => {}).finally(() => { closing.current = null; });
    closing.current = pending;
    return pending;
  }, [api, completeClose, handleClosed, lifetime, endSession, localWorkKept, offerLocalRecovery]);

  const downloadCopy = useCallback(async () => {
    const editor = editorApi.current;
    if (!editor) return;
    await editor.flushPendingInput();
    downloadFile(await editor.serialize(), config.fileName);
  }, [config.fileName]);

  const downloadRecovery = useCallback(() => {
    if (!localRecovery) return;
    downloadFile(localRecovery.bytes, localRecovery.name);
    if (closeRecovery.current === "pending") {
      closeRecovery.current = "downloaded";
      downloadedVersion.current = recoveryVersion.current;
      void close().catch(() => {});
    } else if (hostChanged.current || rejoining.current) {
      closeRecovery.current = "downloaded";
      downloadedVersion.current = recoveryVersion.current;
    }
  }, [close, localRecovery]);

  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      permissionController.current?.abort();
      recoveryController.current?.abort();
      lifetime.abort(new Error("editorDisposed"));
    };
  }, [lifetime]);

  useEffect(() => {
    loaded.actions.save = requestSave;
    loaded.actions.close = close;
    loaded.actions.grabFocus = () => editorApi.current?.focus();
    loaded.actions.views = views.current;
  }, [loaded, requestSave, close]);

  useEffect(() => {
    if (closed) return;
    wopiDebug({ editorMounted: true, bridgeStarted: true, bridgeOrigin: config.postMessageOrigin, bridgeEnabled: bridge.enabled });
    bridge.start();
    return () => bridge.dispose();
  }, [bridge, config.postMessageOrigin, closed]);

  useEffect(() => {
    if (closed) return;
    const controller = new AbortController();
    const abort = () => controller.abort();
    lifetime.signal.addEventListener("abort", abort, { once: true });
    if (lifetime.signal.aborted) controller.abort();
    void api.events(controller.signal, (event) => {
      if (lifetime.signal.aborted) return;
      if (event.type === "closed") {
        endSession();
      } else if (event.type === "rejoinRequired") {
        rejoin();
      } else if (event.type === "structurePending") {
        if (!event.own) void yieldTo(event.ops, event.attempt);
      } else if (event.type === "structureEnded") {
        othersEdit.current = null;
        unsettle();
      } else if (event.type === "saved") {
        failedSaves.current = 0;
        setSaveProblem(null);
        if (localVersion.current <= savedLocalVersion.current) setSaveState("saved");
      } else if (event.type === "saveFailed") {
        setSaveState("failed");
        failedSaves.current += 1;
        if (writable.current || localVersion.current > savedLocalVersion.current) {
          if (event.kind === "refused") setSaveProblem("refused");
          else if (failedSaves.current > 1) setSaveProblem((problem) => problem ?? "failing");
        }
        void offerUnsavable();
      } else if (event.type === "conflict") {
        if (changedOutside.current) setSaveProblem(null);
        setConflictName(event.copyName || text.aCopy);
        setBanner(text.conflict(event.copyName || text.aCopy));
      } else if (event.type === "tokenExpiring") {
        tokenExpiring.current = true;
        setBanner(text.accessExpiring);
      } else if (event.type === "viewOnly") {
        if (event.reason === "externalChange" && loaded.join.canWrite) hostChanged.current ??= "changed";
        setWritable(false);
        if (event.reason === "externalChange") changedOutside.current = true;
        if (event.reason === "lockedElsewhere") {
          setBanner(text.lockedElsewhere);
        }
      } else if (event.type === "snapshot") {
        // The end of someone else's edit may have been missed while disconnected.
        if (othersEdit.current) {
          othersEdit.current = null;
          unsettle();
        }
        if (event.viewOnlyReason === "externalChange" && loaded.join.canWrite) hostChanged.current ??= "changed";
        setWritable(event.canWrite);
        setSaveProblem(null);
        if (event.viewOnlyReason === "externalChange") changedOutside.current = true;
        setBanner((message) => event.viewOnlyReason === "lockedElsewhere"
          ? text.lockedElsewhere
          : message === text.lockedElsewhere ? null : message);
      } else if (event.type === "writable") {
        setWritable(event.canWrite);
        setBanner((message) => message === text.lockedElsewhere ? null : message);
      }
    }, { baselineGeneration: loaded.join.baselineGeneration }).catch(() => undefined);
    return () => {
      lifetime.signal.removeEventListener("abort", abort);
      controller.abort();
    };
  }, [api, closed, lifetime, loaded.join.baselineGeneration, loaded.join.canWrite, offerUnsavable, rejoin, endSession, setWritable, unsettle, yieldTo]);

  useEffect(() => {
    const target = config.tokenExpiresAt;
    if (target === null) return;
    let timer: ReturnType<typeof setTimeout> | null = null;
    const schedule = () => {
      const delay = target - Date.now();
      if (delay <= 0) {
        setWritable(false);
        return;
      }
      timer = setTimeout(schedule, Math.min(delay, MAX_TIMER_MS));
    };
    schedule();
    return () => { if (timer !== null) clearTimeout(timer); };
  }, [config.tokenExpiresAt, setWritable]);

  const createTransport = useCallback(
    (_roomId: string) => {
      wopiDebug({ transportCreated: true });
      const transport = createWopiTransport({ handle: config.sessionHandle, baselineGeneration: loaded.join.baselineGeneration, origin: window.location.origin, checkSession: (signal) => api.isActive(signal) });
      transportRef.current = transport;
      return {
        ...transport,
        connect: () => { if (!lifetime.signal.aborted) transport.connect(); },
        send: (data: Uint8Array) => !lifetime.signal.aborted && transport.send(data),
        onEvent: (listener: Parameters<typeof transport.onEvent>[0]) =>
          transport.onEvent((event) => {
            if (lifetime.signal.aborted) return;
            if (event.type === "close" && event.code === 4401) {
              endSession();
            }
            if (event.type === "close" && event.code === 4409) {
              rejoin();
              return;
            }
            if (event.type === "open") wopiDebug({ socketOpen: true });
            listener(event);
          }),
      };
    },
    [api, config.sessionHandle, loaded.join.baselineGeneration, lifetime, rejoin, endSession],
  );

  const onViewsChange = useCallback(
    (next: EditorView[]) => {
      if (lifetime.signal.aborted) return;
      const previous = new Map(views.current.map((view) => [view.ViewId, view]));
      const merged = toWopiViews(next, { clientId: loaded.clientId }, userName);
      const current = new Map(merged.map((view) => [view.ViewId, view]));
      for (const view of merged) if (!previous.has(view.ViewId)) bridge.viewAdded(view);
      for (const view of views.current) if (!current.has(view.ViewId)) bridge.viewRemoved(view);
      views.current = merged;
      loaded.actions.views = merged;
    },
    [bridge, userName, loaded, lifetime],
  );

  if (closed) return <div className="wopi-shell" role="status">{text.closed}</div>;

  return (
    <div className="wopi-shell">
      <header className="wopi-bar">
        <span className="wopi-name">{config.fileName}</span>
        <span className="wopi-status" role="status">
          {saveState === "saving" ? text.saving : saveState === "failed" ? text.saveFailed : readOnly ? text.readOnly : saveState === "saved" ? text.saved : ""}
        </span>
        <button type="button" className="wopi-close" onClick={() => void close().catch(() => {})}>
          {text.close}
        </button>
      </header>
      {banner ? <div className="wopi-banner" role="alert">
        {banner}
        {localRecovery ? <button type="button" onClick={downloadRecovery}>{text.download}</button> : null}
        {recoveryFailed ? <button type="button" onClick={() => recover(rejoining.current ? "baseline" : "local")}>{text.retry}</button> : null}
      </div> : null}
      {saveProblem && !localRecovery ? <div className="wopi-banner" role="alert">
        {saveProblem === "refused" ? text.saveRefused : readOnly ? text.saveFailingReadOnly : text.saveFailing}
        {saveProblem === "failing" && !readOnly ? <button type="button" onClick={() => void requestSave().catch(() => {})}>{text.saveNow}</button> : null}
        <button type="button" onClick={() => void downloadCopy().catch(() => setBanner(text.downloadCopyFailed))}>{text.downloadCopy}</button>
      </div> : null}
      {conflictName ? <div className="wopi-banner" role="alert">{text.conflictCopy(conflictName)}</div> : null}
      <main className="wopi-editor" ref={editorContainer}>
        <Editor
          file={loaded.file}
          name={config.fileName}
          room={room}
          createTransport={createTransport}
          initialUpdate={loaded.join.initialUpdate}
          collaborationClientId={loaded.clientId}
          readOnly={readOnly}
          downloadOnSave={false}
          remoteFonts="off"
          i18n={loaded.i18n}
          formatLocale={numberLocale(config.locale)}
          showSheetHeaders
          onSaveRequest={onSaveRequest}
          onSave={() => undefined}
          onLocalUpdate={() => {
            if (!mounted.current) return;
            localVersion.current += 1;
            setSaveState((state) => state === "saved" ? "idle" : state);
            transportRef.current?.noteLocalUpdate();
          }}
          onChange={() => {
            if (lifetime.signal.aborted) return;
            changeVersion.current += 1;
            if (!modified.current) {
              modified.current = true;
              bridge.modified(true);
            }
          }}
          onError={(error) => {
            if (lifetime.signal.aborted) return;
            if (!loadedSent.current) bridge.bootFailed();
            if ((error as { code?: unknown }).code === "worker-session-failed") editorFailed.current = true;
            const message = "code" in error && error.code === "backpressure" ? text.cutOff : editorErrorText(text, error);
            // A command refused after another says less than the first refusal.
            setBanner((current) => message === text.slideNotApplied && current === text.notEditable ? current : message);
          }}
          onReady={(ready) => {
            if (!ready) compositionActive.current = false;
            else {
              editorFailed.current = false;
              inputLossShown.current = false;
            }
            if (lifetime.signal.aborted) return;
            wopiDebug({ onReadyCalled: true, onReadyHasApi: ready !== null });
            editorApi.current = ready;
            if (ready && !loadedSent.current) {
              void ready.whenReady().then(() => {
                if (!mounted.current || editorApi.current !== ready || loadedSent.current) return;
                loadedSent.current = true;
                bridge.documentLoaded();
                if (reopened && document.hasFocus()) ready.focus();
                if (config.unsavedEdits) {
                  hostChanged.current ??= "changed";
                  void offerUnsavable();
                }
              }).catch((error: unknown) => {
                if (!mounted.current || editorApi.current !== ready) return;
                bridge.bootFailed();
                setBanner(error instanceof Error ? error.message : "Could not open the document.");
              });
            }
          }}
          onOpen={async () => undefined}
          onStatus={() => undefined}
          onViewsChange={onViewsChange}
          onStructuralEdit={onStructuralEdit}
          workbookPosition={position}
        />
      </main>
    </div>
  );
}
