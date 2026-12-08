import { workbookSessionRecovery, WorkbookRecoveryReplayError } from '@betteroffice/xlsx';
import type { DisplayList, OpenWorkbookSessionOptions, WorkbookSession } from '@betteroffice/xlsx';
import { normalizeFontOptions, type FontEnvironment, type FontOptions } from '@betteroffice/fonts';
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { XlsxEditorCollaborationOptions } from '../XlsxEditor';
import type { XlsxAsyncEditorProps } from '../XlsxEditor.types';
import { defaultFontPainterModule, editorExportFaces } from '../useDefaultFonts';
import { XlsxCommandAdmissionError } from '../commands/createXlsxCommandStore';
import type { XlsxCommandStore } from '../commands/types';
import type { PeerlessWorkerInputCoordinator } from '../commands/peerlessWorkerInputCoordinator';
import { createAsyncEditorApi, type XlsxAsyncEditorApi } from './createAsyncEditorApi';
import { XlsxAsyncApiSyncAccessError } from './asyncApiErrors';
import type { WorkerEditorApiBridge } from './createWorkerEditorApi';
import type { WorkerDraftController } from './WorkerDraftController';
import { asError } from './asError';
import { XlsxWorkerSessionFailedError } from './workerEditorErrors';
import { editableWorkbookSessionBackend } from './workbookSessionBackend';
import type { EditableSessionWorkbookProps, EditableWorkbookSessionOptions } from './useEditableSessionWorkbook';

interface SessionWorkbookOptions {
  backend: 'legacy' | 'peerless';
  initialViewport?: () => OpenWorkbookSessionOptions['initialViewport'];
}

interface CheckpointScheduler {
  now(): number;
  schedule(callback: () => void, delay: number): () => void;
}

export class PeerlessWorkbookSession {
  alive = true;
  retiring = false;
  failure: XlsxWorkerSessionFailedError | null = null;
  beforeRetire: (() => void) | null = null;
  readonly session: WorkbookSession;
  private painted = false;
  private cleanup: void | (() => void) = undefined;
  private readonly listeners = new Set<() => void>();
  private readonly pending = new Set<{ reject(error: unknown): void }>();
  private readonly readiness: Promise<void>;
  private resolveReady!: () => void;
  private rejectReady!: (error: unknown) => void;
  private offFailure = () => {};
  private offAck = () => {};
  private offDraft = () => {};
  private offInput = () => {};
  private recoveryInput: (Pick<PeerlessWorkerInputCoordinator, 'draft' | 'pending'> &
    Partial<Pick<PeerlessWorkerInputCoordinator, 'recoveryCommands' | 'fail'>>) | null = null;
  private recoveryDrafts: Pick<WorkerDraftController, 'compositionId' | 'subscribe'> | null = null;
  private checkpointTimer: (() => void) | undefined;
  private readonly checkpointScheduler: CheckpointScheduler;
  private checkpointRevision = 0;
  private checkpointBusy = false;
  private disposal: Promise<void> = Promise.resolve();
  private readonly disposeSession = () => this.dispose();

  constructor(
    private readonly workerSession: WorkbookSession,
    readonly generation: number,
    private readonly options: EditableWorkbookSessionOptions & { checkpointScheduler?: CheckpointScheduler }
  ) {
    this.checkpointScheduler = options.checkpointScheduler ?? {
      now: () => performance.now(),
      schedule(callback, delay) {
        const timer = setTimeout(callback, delay);
        return () => clearTimeout(timer);
      },
    };
    this.readiness = new Promise((resolve, reject) => {
      this.resolveReady = resolve;
      this.rejectReady = reject;
    });
    void this.readiness.catch(() => {});
    const methods = (target: object) => {
      const wrappers = new WeakMap<(...args: unknown[]) => Promise<unknown>, (...args: unknown[]) => Promise<unknown>>();
      return (key: PropertyKey) => {
        const method = Reflect.get(target, key, target);
        if (typeof method !== 'function') return method;
        let wrapper = wrappers.get(method);
        if (!wrapper) {
          wrapper = (...args: unknown[]) => this.track(() => Reflect.apply(method, target, args),
            key === 'submit' || key === 'command' || key === 'applyEdits');
          wrappers.set(method, wrapper);
        }
        return wrapper;
      };
    };
    const callMethod = methods(workerSession.call);
    const sessionMethod = methods(workerSession);
    const calls = new Proxy(workerSession.call, { get: (_, key) => callMethod(key) });
    this.session = new Proxy(workerSession, {
      get: (target, key) => {
        if (key === 'call') return calls;
        if (key === 'dispose') return this.disposeSession;
        if (key === 'submit' || key === 'save' || key === 'whenPresented') return sessionMethod(key);
        return Reflect.get(target, key, target);
      },
    });
    this.offFailure = workerSession.onFailure((error) => this.fail(error));
    this.offAck = workerSession.onAck(() => { this.notify(); this.scheduleCheckpoint(true); });
    if (workerSession.failure) this.fail(workerSession.failure);
  }

  get current(): boolean { return this.alive && this.options.isCurrent(); }
  get commandsAccepted(): boolean {
    const identity = this.workerSession.commandIdentity;
    return this.current && !this.retiring && !this.failure && this.workerSession.state.stage === 'ready' &&
      Boolean(identity.session && identity.incarnation);
  }
  get ready(): boolean { return this.commandsAccepted && this.painted; }
  get readOnly(): boolean { return !this.ready || this.workerSession.editState.readOnly === true; }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener); };
  }

  whenReady(): Promise<void> {
    if (!this.current || this.retiring) return Promise.reject(new XlsxCommandAdmissionError('document-replaced'));
    if (this.failure) return Promise.reject(this.failure);
    return this.readiness;
  }

  connectRecoveryInput(
    input: Pick<PeerlessWorkerInputCoordinator, 'draft' | 'pending'> & Partial<Pick<PeerlessWorkerInputCoordinator, 'subscribe' | 'recoveryCommands' | 'fail'>>,
    drafts: Pick<WorkerDraftController, 'compositionId' | 'subscribe'>
  ): void {
    this.offDraft();
    this.offInput();
    this.recoveryInput = input;
    if (this.failure) input.fail?.(this.failure);
    this.recoveryDrafts = drafts;
    this.offDraft = drafts.subscribe(() => this.scheduleCheckpoint());
    this.offInput = input.subscribe?.(() => this.scheduleCheckpoint()) ?? (() => {});
    this.scheduleCheckpoint();
  }

  recoverySave(): Promise<{ bytes: Uint8Array; recovery: true }> {
    const assertCurrent = () => {
      if (!this.current || this.retiring) throw new XlsxCommandAdmissionError('document-replaced');
    };
    return this.track(async () => {
      assertCurrent();
      if (this.workerSession.replica) throw new Error('Recovery is unavailable for collaborative workbooks');
      if (!this.failure) throw new Error('Recovery requires a failed workbook edit peer');
      try {
        const recovery = workbookSessionRecovery.get(this.workerSession);
        if (!recovery) throw new Error('Workbook recovery state is unavailable');
        const bytes = await recovery.save(assertCurrent, this.recoveryInput?.recoveryCommands);
        assertCurrent();
        return { bytes, recovery: true as const };
      } catch (error) {
        assertCurrent();
        if (error instanceof XlsxCommandAdmissionError) throw error;
        this.failure = error instanceof XlsxWorkerSessionFailedError ? error : new XlsxWorkerSessionFailedError(error);
        this.changed();
        try { this.options.onError(this.failure); } catch {}
        throw this.failure;
      }
    }, false, true);
  }

  firstPaint(): void {
    if (!this.commandsAccepted || this.painted) return;
    this.painted = true;
    try {
      const cleanup = this.options.onReady();
      if (!this.current && typeof cleanup === 'function') cleanup();
      else this.cleanup = cleanup;
    } catch (error) { this.fail(error); }
    if (this.ready) this.resolveReady();
    this.changed();
    this.scheduleCheckpoint();
  }

  fail(cause: unknown): void {
    if (!this.current || this.failure) return;
    this.failure = cause instanceof XlsxWorkerSessionFailedError ? cause : new XlsxWorkerSessionFailedError(cause);
    this.checkpointTimer?.();
    this.checkpointTimer = undefined;
    this.checkpointRevision += 1;
    this.recoveryInput?.fail?.(this.failure);
    this.rejectReady(this.failure);
    this.rejectPending(this.failure);
    this.changed();
    try { this.options.onError(this.failure); } catch {}
  }

  dispose(): Promise<void> {
    if (!this.alive || this.retiring) return this.disposal;
    this.retiring = true;
    try { this.beforeRetire?.(); }
    catch (error) { try { this.options.onError(asError(error)); } catch {} }
    this.alive = false;
    const error = new XlsxCommandAdmissionError('document-replaced');
    this.rejectReady(error);
    this.rejectPending(error);
    this.offFailure();
    this.offAck();
    this.offDraft();
    this.offInput();
    this.checkpointTimer?.();
    this.checkpointTimer = undefined;
    this.checkpointRevision += 1;
    this.recoveryInput = null;
    this.recoveryDrafts = null;
    this.changed();
    this.listeners.clear();
    try { if (typeof this.cleanup === 'function') this.cleanup(); }
    catch (error) { try { this.options.onError(asError(error)); } catch {} }
    finally {
      this.disposal = this.workerSession.dispose();
      void this.disposal.catch(() => {});
    }
    return this.disposal;
  }

  private changed(): void {
    this.options.changed();
    this.notify();
  }

  private notify(): void {
    for (const listener of this.listeners) { try { listener(); } catch {} }
  }

  private rejectPending(error: unknown): void {
    for (const request of this.pending) request.reject(error);
    this.pending.clear();
  }

  private scheduleCheckpoint(acknowledged = false): void {
    const revision = ++this.checkpointRevision;
    this.checkpointTimer?.();
    this.checkpointTimer = undefined;
    const recovery = workbookSessionRecovery.get(this.workerSession);
    const highWater = (recovery?.retainedCommands ?? 0) >= 192;
    const allowed = () => this.ready && Boolean(this.recoveryInput) &&
      !this.recoveryInput?.draft && !this.recoveryDrafts?.compositionId &&
      (highWater || revision === this.checkpointRevision && !this.recoveryInput?.pending);
    if (!recovery || recovery.retainedCommands < 64 || this.checkpointBusy || !allowed()) return;
    const capture = () => {
      this.checkpointTimer = undefined;
      if (!allowed()) return;
      this.checkpointBusy = true;
      const throughSeq = recovery.throughSeq;
      void recovery.capture(allowed).then((captured) => {
        this.checkpointBusy = false;
        if (captured && recovery.throughSeq > throughSeq || revision !== this.checkpointRevision) this.scheduleCheckpoint();
      }, (error) => {
        this.checkpointBusy = false;
        if (this.current && !this.retiring) this.fail(error);
      });
    };
    if (highWater) {
      if (acknowledged || !this.recoveryInput?.pending) capture();
      return;
    }
    const started = this.checkpointScheduler.now();
    const idleMs = recovery.checkpointIdleMs ?? 150;
    const idle = () => {
      this.checkpointTimer = undefined;
      if (!allowed()) return;
      const remaining = idleMs - (this.checkpointScheduler.now() - started);
      if (remaining > 0) this.checkpointTimer = this.checkpointScheduler.schedule(idle, remaining);
      else capture();
    };
    this.checkpointTimer = this.checkpointScheduler.schedule(idle, idleMs);
  }

  private track<T>(operation: () => Promise<T>, requiresReady = false, recovery = false): Promise<T> {
    if (!this.current || this.retiring) return Promise.reject(new XlsxCommandAdmissionError('document-replaced'));
    if (this.failure && !recovery) return Promise.reject(this.failure);
    if (requiresReady && !this.ready) return Promise.reject(new XlsxCommandAdmissionError('editor-unavailable'));
    return new Promise<T>((resolve, reject) => {
      const request = { reject };
      this.pending.add(request);
      try {
        void operation().then(resolve, (error) => {
          if (error instanceof WorkbookRecoveryReplayError) this.fail(error);
          reject(recovery ? error : this.failure ?? error);
        }).finally(() => this.pending.delete(request));
      } catch (error) {
        this.pending.delete(request);
        if (error instanceof WorkbookRecoveryReplayError) this.fail(error);
        reject(this.failure ?? error);
      }
    });
  }
}

export type PeerlessSessionWorkbookProps = Omit<EditableSessionWorkbookProps, 'onReady'>
  & Pick<XlsxAsyncEditorProps, 'fontSource' | 'fontLoading' | 'fonts'> & {
  collaboration?: XlsxEditorCollaborationOptions;
  onReady?: (api: XlsxAsyncEditorApi) => void | (() => void);
};

const warnedFontAliases = new Set<string>();

function warnFontAlias(alias: 'remoteFonts' | 'loadFontFace', replacement: 'fontSource' | 'fonts'): void {
  if (typeof process === 'undefined' || process.env?.NODE_ENV === 'production' || warnedFontAliases.has(alias)) return;
  warnedFontAliases.add(alias);
  console.warn(`${alias} is deprecated; use ${replacement}`);
}

type FontProps = Pick<PeerlessSessionWorkbookProps, 'fontSource' | 'fontLoading' | 'fonts' | 'defaultFonts' | 'remoteFonts' | 'loadFontFace'>;
type WorkerFonts = NonNullable<Parameters<typeof editorExportFaces>[4]>;
type FontSelection = {
  key: string;
  environment?: FontEnvironment;
  defaultFonts?: boolean;
  error?: Error;
};
type PreparedRun = {
  run: PeerlessWorkbookSession;
  selection?: FontSelection;
  fonts?: WorkerFonts;
  controller?: AbortController;
};

const identities = new WeakMap<object, number>();
let nextIdentity = 0;
function identity(value: object) {
  let id = identities.get(value);
  if (id === undefined) identities.set(value, id = ++nextIdentity);
  return id;
}

function fontSelection({ fontSource, fontLoading, fonts, defaultFonts, remoteFonts, loadFontFace }: FontProps): FontSelection {
  try {
    const configured = normalizeFontOptions({});
    const source = configured.source;
    const legacy = fontSource === undefined && fontLoading === undefined && fonts === undefined
      && configured.loading === 'on-demand' && !configured.faces.length
      && source.kind === 'bundled' && source.baseUrl === undefined && source.packs.length === 3;
    if (legacy) return { key: defaultFonts === false ? 'legacy-off' : 'legacy', defaultFonts };

    const environment = normalizeFontOptions({
      options: { fontSource, fontLoading, fonts: fonts as FontOptions['fonts'] },
      aliases: { fontSource: defaultFonts === false ? 'backstop' : defaultFonts === true ? 'bundled' : undefined },
      aliasNames: { fontSource: 'defaultFonts' },
      browser: typeof document !== 'undefined',
    });
    const selected = environment.source;
    const key = JSON.stringify([
      selected.kind === 'provider' ? [selected.kind, identity(selected.provider)]
        : selected.kind === 'bundled' ? [selected.kind, [...selected.packs].sort(), selected.baseUrl] : selected.kind,
      environment.loading, remoteFonts, fonts === undefined && Boolean(loadFontFace),
      environment.faces.map(({ data, ...face }) => [
        face, data instanceof Uint8Array ? [identity(data.buffer), data.byteOffset, data.byteLength] : data && identity(data),
      ]),
    ]);
    return { key, environment };
  } catch (value) {
    const error = asError(value);
    return { key: JSON.stringify(['error', error.name, error.message]), error };
  }
}

export function usePeerlessSessionWorkbook(
  props: PeerlessSessionWorkbookProps, commands: XlsxCommandStore,
  bridge: WorkerEditorApiBridge, options: SessionWorkbookOptions,
  exportFonts?: Parameters<typeof createAsyncEditorApi>[3],
  paintedFrame?: () => DisplayList | undefined,
) {
  const latest = useRef({ props, bridge, options, exportFonts, paintedFrame });
  latest.current = { props, bridge, options, exportFonts, paintedFrame };
  const selection = fontSelection(props);
  const selected = useRef(selection);
  const refresh = useRef<((selection: FontSelection) => void) | null>(null);
  const generation = useRef(0);
  const [candidate, setRun] = useState<PreparedRun | null>(null);
  const committed = useRef<PreparedRun | null>(null);
  const openedRun = candidate?.run.current && !candidate.controller?.signal.aborted
      && (!candidate.selection || candidate.selection.key === selection.key)
    ? candidate : committed.current?.run.current ? committed.current : null;
  const run = openedRun?.run ?? null;
  const [, setRevision] = useState(0);
  const [error, setError] = useState<Error | null>(null);
  const [fontError, setFontError] = useState<Error | null>(null);
  const [loading, setLoading] = useState(false);
  const collaboration = props.collaboration;
  const collaborationKey = collaboration !== undefined;
  const collaborationClientId = collaboration?.clientId;
  const collaborationInitialUpdate = collaboration?.initialUpdate;
  const remoteConflict = props.fontSource !== undefined && props.remoteFonts !== undefined;
  const hostConflict = props.fonts !== undefined && props.loadFontFace !== undefined;
  useEffect(() => {
    if (remoteConflict) warnFontAlias('remoteFonts', 'fontSource');
    if (hostConflict) warnFontAlias('loadFontFace', 'fonts');
  }, [remoteConflict, hostConflict]);
  const reportError = useCallback((value: unknown) => {
    const error = asError(value);
    setError(error);
    try { latest.current.props.onError?.(error); } catch {}
  }, []);

  async function prepareWorkerFonts(
    environment: FontEnvironment, decoder: WorkbookSession['call']['decodeFontFace'], signal: AbortSignal,
  ): Promise<WorkerFonts> {
    const { remoteFonts, fonts, loadFontFace } = latest.current.props;
    const { createDefaultFontPainter, xlsxDefaultFontManager } = await defaultFontPainterModule.load();
    signal.throwIfAborted();
    const { source } = environment;
    const decode: typeof decoder = decoder && ((...args) => {
      signal.throwIfAborted();
      return decoder(...args);
    });
    const prepared = environment.faces.length || (environment.loading === 'preload' && source.kind === 'bundled' && source.packs.length)
      ? await xlsxDefaultFontManager.prepare(environment, decode, signal) : undefined;
    signal.throwIfAborted();
    const worker: WorkerFonts = { painter: createDefaultFontPainter(decode, () => worker.repaint?.(), {
      source, prepared, remoteFonts, onSettled: () => worker.settled?.(),
      ...(fonts === undefined && loadFontFace ? {
        loadFontFace: (request) => latest.current.props.loadFontFace?.(request) ?? Promise.resolve(null),
      } : {}),
    }) };
    signal.addEventListener('abort', () => worker.painter.dispose(true), { once: true });
    let frame = latest.current.paintedFrame?.();
    while (frame) {
      await worker.painter.load(frame, true);
      signal.throwIfAborted();
      const current = latest.current.paintedFrame?.();
      if (current === frame) break;
      frame = current;
    }
    return worker;
  }

  useLayoutEffect(() => {
    committed.current = openedRun;
    if (candidate !== openedRun) candidate?.controller?.abort();
    const previousKey = selected.current.key;
    selected.current = selection;
    if (previousKey !== selection.key) refresh.current?.(selection);
  });

  useEffect(() => {
    const token = ++generation.current;
    const openController = new AbortController();
    const fontControllers = new Set<AbortController>();
    let disposed = false;
    let opening: 'idle' | 'pending' | 'finished' = 'idle';
    let opened: PeerlessWorkbookSession | undefined;
    let pending: AbortController | undefined;
    const current = () => {
      const currentProps = latest.current.props;
      return !disposed && token === generation.current && currentProps.file === props.file
        && (currentProps.collaboration !== undefined) === collaborationKey
        && currentProps.collaboration?.clientId === collaborationClientId
        && currentProps.collaboration?.initialUpdate === collaborationInitialUpdate;
    };
    const active = () => committed.current?.run === opened ? committed.current : null;
    const changed = () => { if (current()) setRevision((revision) => revision + 1); };
    const reportFontError = (value: unknown) => {
      if (opened?.failure) return;
      const error = asError(value);
      setFontError(error);
      try { latest.current.props.onError?.(error); } catch {}
    };
    setRun(null);
    setError(null);
    setFontError(null);
    setLoading(Boolean(props.file));

    async function prepare(selection: FontSelection) {
      if (!opened?.current || opened.failure) return;
      const run = opened;
      const controller = pending = new AbortController();
      fontControllers.add(controller);
      controller.signal.addEventListener('abort', () => fontControllers.delete(controller), { once: true });
      const { environment } = selection;
      let published = false;
      try {
        const preparing = environment && prepareWorkerFonts(environment, run.session.call.decodeFontFace, controller.signal);
        const fonts = preparing && await preparing;
        if (!run.current || run.failure || controller.signal.aborted || selected.current.key !== selection.key) return;
        published = true;
        setRun({ run, selection, fonts, controller });
        setFontError(null);
        setLoading(false);
      } catch (error) {
        if (run.current && !controller.signal.aborted && selected.current.key === selection.key) {
          reportFontError(error);
          setLoading(false);
        }
      } finally {
        if (!published) controller.abort();
        if (pending === controller) pending = undefined;
      }
    }

    async function open(file: NonNullable<PeerlessSessionWorkbookProps['file']>) {
      opening = 'pending';
      try {
        const session = await editableWorkbookSessionBackend.open(file, {
          signal: openController.signal, png: false, includeEditState: true,
          ...(collaboration ? { collaborative: true,
            clientId: collaborationClientId, initialUpdate: collaborationInitialUpdate?.slice() } : {}),
          ...(latest.current.options.initialViewport
            ? { initialViewport: latest.current.options.initialViewport() } : {}),
        });
        if (!current()) { void session.dispose().catch(() => {}); return; }
        const lifecycle = {
          changed, isCurrent: current,
          onError: (error: Error) => {
            if (current()) {
              pending?.abort();
              if (!active() && opened) setRun({ run: opened });
              setLoading(false);
              reportError(error);
            } else { try { latest.current.props.onError?.(error); } catch {} }
          },
        };
        const peerless = new PeerlessWorkbookSession(session, token, {
          ...lifecycle, onReady: () => current() ? latest.current.props.onReady?.(api) : undefined,
        });
        const api = createAsyncEditorApi(peerless, commands, () => latest.current.bridge, latest.current.exportFonts ??
          ((requests, signal) => editorExportFaces(requests, peerless.session.call.decodeFontFace,
            active()?.selection?.defaultFonts, undefined, active()?.fonts, signal)));
        opened = peerless;
        if (peerless.failure) setRun({ run: peerless });
        else if (!selected.current.error) void prepare(selected.current);
      } catch (error) {
        if (!current()) return;
        reportError(new XlsxWorkerSessionFailedError(error));
        setLoading(false);
      } finally {
        opening = 'finished';
      }
    }

    const update = (selection: FontSelection) => {
      if (!current() || !props.file) return;
      pending?.abort();
      const previous = active();
      if (selection.error) {
        reportFontError(selection.error);
        setLoading(false);
      } else if (previous?.selection?.key === selection.key) {
        setFontError(null);
      } else if (opened) {
        if (!previous && !opened.failure) setLoading(true);
        void prepare(selection);
      } else if (opening === 'idle') {
        setLoading(true);
        void open(props.file);
      } else if (opening === 'pending') {
        setFontError(null);
        setLoading(true);
      }
    };
    refresh.current = update;
    update(selected.current);
    return () => {
      disposed = true;
      generation.current += 1;
      refresh.current = null;
      openController.abort();
      for (const controller of fontControllers) controller.abort();
      opened?.dispose();
    };
  }, [props.file, collaborationKey, collaborationClientId, collaborationInitialUpdate, commands, reportError]);

  useLayoutEffect(() => () => { run?.dispose(); }, [run, props.file, collaborationKey, collaborationClientId, collaborationInitialUpdate]);
  const fontController = openedRun?.controller;
  useLayoutEffect(() => () => fontController?.abort(), [fontController]);

  const onReplica = collaboration?.onReplica;
  const replicaReady = run instanceof PeerlessWorkbookSession && run.ready;
  useEffect(() => {
    if (!replicaReady || !(run instanceof PeerlessWorkbookSession) || !onReplica) return;
    const replica = run.session.replica;
    if (replica) {
      for (const method of ['encodeStateVector', 'encodeStateAsUpdate'] as const) {
        replica[method] = () => { throw new XlsxAsyncApiSyncAccessError(`replica.${method}()`, `await api.collaboration.${method}()`); };
      }
    }
    onReplica(replica ?? null);
    return () => onReplica(null);
  }, [run, replicaReady, onReplica]);

  return {
    run: run?.current ? run : null, error: run?.failure ?? error ?? fontError, loading, reportError,
    fonts: run?.current ? openedRun?.fonts : undefined,
    defaultFonts: openedRun?.selection ? openedRun.selection.defaultFonts : props.defaultFonts,
  };
}
