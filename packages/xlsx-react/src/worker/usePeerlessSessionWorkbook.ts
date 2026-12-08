import { workbookSessionRecovery, WorkbookRecoveryReplayError } from '@betteroffice/xlsx';
import type { OpenWorkbookSessionOptions, WorkbookSession } from '@betteroffice/xlsx';
import { normalizeFontOptions, toFontWorkerOptions, type FontEnvironment, type FontOptions, type FontWorkerOptions } from '@betteroffice/fonts';
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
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

const identities = new WeakMap<object, number>();
let nextIdentity = 0;
function identity(value: object) {
  let id = identities.get(value);
  if (id === undefined) identities.set(value, id = ++nextIdentity);
  return id;
}

function hasFontOptions({ fontSource, fontLoading, fonts }: FontProps) {
  return fontSource !== undefined || fontLoading !== undefined || fonts !== undefined;
}

function structuralValue(value: unknown, parents: Set<object>): unknown {
  if (value instanceof URL) return ['string', value.href];
  if (typeof value === 'function' || value instanceof ArrayBuffer || value instanceof Uint8Array) return ['identity', identity(value)];
  if (!value || typeof value !== 'object') return [typeof value, String(value)];
  if (parents.has(value)) return ['identity', identity(value)];
  parents.add(value);
  const result = Array.isArray(value) ? value.map((item) => structuralValue(item, parents))
    : Object.keys(value).sort().map((key) => [key, structuralValue(Reflect.get(value, key), parents)]);
  parents.delete(value);
  return [Array.isArray(value) ? 'array' : 'object', result];
}

function fontPropsKey({ fontSource, fontLoading, fonts, defaultFonts, remoteFonts, loadFontFace }: FontProps) {
  const source = typeof fontSource === 'object' && fontSource && 'resolve' in fontSource && typeof fontSource.resolve === 'function'
    ? ['provider', identity(fontSource)] : structuralValue(fontSource, new Set());
  return JSON.stringify([
    source, structuralValue([fontLoading, fonts], new Set()), defaultFonts,
    JSON.stringify(remoteFonts), loadFontFace && identity(loadFontFace),
  ]);
}

function openFontEnvironment(props: FontProps): FontEnvironment | undefined {
  const { fontSource, fontLoading, fonts, defaultFonts, remoteFonts, loadFontFace } = props;
  const browser = typeof document !== 'undefined';
  if (!hasFontOptions(props)) {
    const configured = normalizeFontOptions({ browser: defaultFonts !== undefined || browser });
    const { source } = configured;
    if (configured.loading === 'on-demand' && !configured.faces.length
      && source.kind === 'bundled' && source.baseUrl === undefined && source.packs.length === 3) return;
    if (defaultFonts === undefined) return configured;
  }
  if (fontSource !== undefined && remoteFonts !== undefined) warnFontAlias('remoteFonts', 'fontSource');
  if (fonts !== undefined && loadFontFace !== undefined) warnFontAlias('loadFontFace', 'fonts');
  return normalizeFontOptions({
    options: { fontSource, fontLoading, fonts: fonts as FontOptions['fonts'] },
    aliases: { fontSource: defaultFonts === false ? 'backstop' : defaultFonts === true ? 'bundled' : undefined },
    aliasNames: { fontSource: 'defaultFonts' }, browser,
  });
}

async function prepareWorkerFonts(
  source: FontEnvironment['source'], options: FontWorkerOptions, props: Pick<FontProps, 'remoteFonts' | 'loadFontFace'>,
  decoder: WorkbookSession['call']['decodeFontFace'], signal: AbortSignal,
): Promise<WorkerFonts> {
  const { createDefaultFontPainter, xlsxDefaultFontManager } = await defaultFontPainterModule.load();
  signal.throwIfAborted();
  const prepared = options.faces.length || (options.loading === 'preload' && source.kind === 'bundled' && source.packs.length)
    ? await xlsxDefaultFontManager.prepare(options, decoder, signal) : undefined;
  signal.throwIfAborted();
  const worker: WorkerFonts = { source, prepared, painter: createDefaultFontPainter(decoder, () => worker.repaint?.(), {
    ...props, source, prepared, onSettled: () => worker.settled?.(),
  }) };
  signal.addEventListener('abort', () => worker.painter.dispose(), { once: true });
  return worker;
}

export function usePeerlessSessionWorkbook(
  props: PeerlessSessionWorkbookProps, commands: XlsxCommandStore,
  bridge: WorkerEditorApiBridge, options: SessionWorkbookOptions,
) {
  const collaboration = props.collaboration;
  const collaborationKey = collaboration !== undefined;
  const collaborationClientId = collaboration?.clientId;
  const collaborationInitialUpdate = collaboration?.initialUpdate;
  const documentKey = useMemo(() => ({}), [props.file, collaborationKey, collaborationClientId, collaborationInitialUpdate, commands]);
  const key = fontPropsKey(props);
  const attempt = useRef<{ documentKey: object; key: string; legacy?: boolean; published?: boolean; warned?: boolean }>(undefined);
  const active = attempt.current?.documentKey === documentKey ? attempt.current : undefined;
  const legacyProps = !hasFontOptions(props);
  const openKey = active && (active.published || (active.legacy && legacyProps)) ? active.key : key;
  const latest = useRef({ props, bridge, options, documentKey, openKey });
  latest.current = { props, bridge, options, documentKey, openKey };
  const generation = useRef(0);
  const [openedRun, setRun] = useState<{ run: PeerlessWorkbookSession; fonts?: WorkerFonts } | null>(null);
  const run = openedRun?.run ?? null;
  const [, setRevision] = useState(0);
  const [error, setError] = useState<Error | null>(null);
  const [loading, setLoading] = useState(false);
  const reportError = useCallback((value: unknown) => {
    const error = asError(value);
    setError(error);
    try { latest.current.props.onError?.(error); } catch {}
  }, []);

  useEffect(() => {
    if (!run?.current || !active?.published || active.warned || (active.legacy && legacyProps) || key === active.key) return;
    if (typeof process === 'undefined' || process.env?.NODE_ENV === 'production') return;
    active.warned = true;
    console.warn('font props are read when the workbook opens; reopen to change them');
  }, [run, active, key, legacyProps]);

  useEffect(() => {
    const token = ++generation.current;
    const controller = new AbortController();
    const snapshot: NonNullable<typeof attempt.current> = { documentKey, key: openKey };
    attempt.current = snapshot;
    let disposed = false;
    let opened: PeerlessWorkbookSession | undefined;
    const current = () => !disposed && latest.current.documentKey === documentKey
      && (snapshot.published || latest.current.openKey === openKey);
    const changed = () => { if (current()) setRevision((revision) => revision + 1); };
    setRun(null);
    setError(null);
    setLoading(Boolean(props.file));
    if (props.file) void (async () => {
      let opening = false;
      try {
        const environment = openFontEnvironment(props);
        snapshot.legacy = environment === undefined;
        const fontOptions = environment && toFontWorkerOptions(environment);
        const { remoteFonts, loadFontFace } = props;
        const aliases = environment && {
          remoteFonts: typeof remoteFonts === 'object' && remoteFonts ? { cssUrl: String(remoteFonts.cssUrl) } : remoteFonts,
          loadFontFace: props.fonts === undefined ? loadFontFace : undefined,
        };
        opening = true;
        const session = await editableWorkbookSessionBackend.open(props.file!, {
          signal: controller.signal, png: false, includeEditState: true,
          ...(collaboration ? { collaborative: true,
            clientId: collaborationClientId, initialUpdate: collaborationInitialUpdate?.slice() } : {}),
          ...(latest.current.options.initialViewport
            ? { initialViewport: latest.current.options.initialViewport() } : {}),
        });
        if (!current()) { void session.dispose().catch(() => {}); return; }
        const peerless: PeerlessWorkbookSession = new PeerlessWorkbookSession(session, token, {
          changed, isCurrent: current,
          onError: (error) => {
            if (current()) {
              if (!snapshot.published && !snapshot.legacy) {
                controller.abort();
                void opened?.dispose();
                setLoading(false);
              }
              reportError(error);
            } else { try { latest.current.props.onError?.(error); } catch {} }
          },
          onReady: () => current() ? latest.current.props.onReady?.(api) : undefined,
        });
        opened = peerless;
        if (environment && peerless.failure) { void opened.dispose(); return; }
        const fonts = environment && fontOptions && aliases
          ? await prepareWorkerFonts(environment.source, fontOptions, aliases, session.call.decodeFontFace, controller.signal) : undefined;
        if (!current() || controller.signal.aborted) return;
        const api = createAsyncEditorApi(peerless, commands, () => latest.current.bridge, fonts &&
          ((requests) => editorExportFaces(requests, session.call.decodeFontFace, undefined, undefined, fonts)));
        snapshot.published = true;
        setRun({ run: peerless, fonts });
      } catch (error) {
        if (!current() || controller.signal.aborted) return;
        controller.abort();
        void opened?.dispose();
        reportError(opening && !opened ? new XlsxWorkerSessionFailedError(error) : error);
      } finally {
        if (current()) setLoading(false);
      }
    })();
    return () => {
      disposed = true;
      generation.current += 1;
      controller.abort();
      void opened?.dispose();
    };
  }, [documentKey, openKey, commands, reportError]);

  useLayoutEffect(() => () => { run?.dispose(); }, [run, props.file, collaborationKey, collaborationClientId, collaborationInitialUpdate]);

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
    run: run?.current ? run : null, error, loading, reportError,
    fonts: run?.current ? openedRun?.fonts : undefined,
  };
}
