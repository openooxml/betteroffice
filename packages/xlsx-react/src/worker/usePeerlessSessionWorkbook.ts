import { workbookSessionRecovery, WorkbookRecoveryReplayError } from '@betteroffice/xlsx';
import type { OpenWorkbookSessionOptions, WorkbookSession } from '@betteroffice/xlsx';
import { workbookSessionInternals } from '@betteroffice/xlsx/worker';
import {
  fontOptionsKey, fontPropsKey, hasConfiguredFontDefaults, normalizeFontOptions, toFontWorkerOptions,
  type FontEnvironment, type FontOptions, type FontWorkerOptions,
} from '@betteroffice/fonts/options';
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { useEditorRef } from '../../../../shared/editorRef';
import type { XlsxEditorCollaborationOptions } from '../XlsxEditor';
import type { XlsxAsyncEditorProps } from '../XlsxEditor.types';
import { defaultFontPainterModule, editorExportFaces } from '../useDefaultFonts';
import { XlsxCommandAdmissionError } from '../commands/createXlsxCommandStore';
import type { XlsxCommandStore } from '../commands/types';
import type { PeerlessWorkerInputCoordinator } from '../commands/peerlessWorkerInputCoordinator';
import { createAsyncEditorApi, type XlsxAsyncEditorApi } from './createAsyncEditorApi';
import type { WorkerEditorApiBridge } from './createWorkerEditorApi';
import type { WorkerDraftController } from './WorkerDraftController';
import { asError } from './asError';
import { XlsxAsyncApiSyncAccessError, XlsxWorkerSessionFailedError } from './workerEditorErrors';
import { editableWorkbookSessionBackend } from './workbookSessionBackend';
import type { EditableSessionWorkbookProps, EditableWorkbookSessionOptions } from './useEditableSessionWorkbook';
import { xlsxSessionPaint, xlsxSessionPaintEnabled, xlsxSessionPaintOf,
  type XlsxSessionPaint } from '@betteroffice/shared/office-session/xlsxSessionPaint';

interface SessionWorkbookOptions {
  backend: 'legacy' | 'peerless';
  /** The language formulas are shown in when the workbook opens. */
  formulaLocale?: () => string | undefined;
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
  readonly openedVersion: string | undefined;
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
    Partial<Pick<PeerlessWorkerInputCoordinator, 'recoveryCommands' | 'unsentInput' | 'fail'>>) | null = null;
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
    this.openedVersion = workerSession.confirmedBasis?.version;
    this.session = new Proxy(workerSession, {
      get: (target, key) => {
        if (key === 'call') return calls;
        if (key === 'dispose') return this.disposeSession;
        if (key === 'submit' || key === 'save' || key === 'saveWithWarnings' || key === 'whenPresented') return sessionMethod(key);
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

  readProposals(): ReturnType<XlsxAsyncEditorApi['readProposals']> {
    return this.track(() => {
      const internal = workbookSessionInternals.get(this.workerSession);
      if (!internal?.readProposals) throw new XlsxCommandAdmissionError('editor-unavailable');
      return internal.readProposals();
    });
  }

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
    input: Pick<PeerlessWorkerInputCoordinator, 'draft' | 'pending'> & Partial<Pick<PeerlessWorkerInputCoordinator, 'subscribe' | 'recoveryCommands' | 'unsentInput' | 'fail'>>,
    drafts: Pick<WorkerDraftController, 'compositionId' | 'subscribe'>
  ): void {
    this.offDraft();
    this.offInput();
    this.recoveryInput = input;
    if (this.failure) input.fail?.(this.failure);
    this.recoveryDrafts = drafts;
    this.offDraft = drafts.subscribe(() => this.scheduleCheckpoint());
    this.offInput = input.subscribe?.((event) => {
      if (event.type !== 'drained') this.scheduleCheckpoint();
    }) ?? (() => {});
    this.scheduleCheckpoint();
  }

  /** Whether the workbook stopped with edits of this page in it: made since it was opened, or not entered yet. */
  get rescuable(): boolean {
    return this.failure !== null && workbookSessionRecovery.has(this.workerSession) &&
      (this.workerSession.confirmedBasis?.version !== this.openedVersion || this.recoveryInput?.unsentInput?.edits === true);
  }
  get unsentInputIncomplete(): boolean { return this.recoveryInput?.unsentInput?.incomplete === true; }

  /** The recovered workbook for a person to download. A failure is theirs to see: it leaves `failure` and `onError` alone. */
  rescue(): Promise<{ bytes: Uint8Array; incomplete: boolean }> {
    return this.track(() => this.recover(), false, true);
  }

  private assertRecoverable(): void {
    if (!this.current || this.retiring) throw new XlsxCommandAdmissionError('document-replaced');
  }

  private async recover(): Promise<{ bytes: Uint8Array; incomplete: boolean }> {
    const assertCurrent = () => this.assertRecoverable();
    assertCurrent();
    const recovery = workbookSessionRecovery.get(this.workerSession);
    if (!recovery) throw new Error('Workbook recovery state is unavailable');
    const commands = this.recoveryInput?.recoveryCommands;
    const { draft = null, incomplete = false } = this.recoveryInput?.unsentInput ?? {};
    try {
      const bytes = await recovery.save(assertCurrent, draft ? [...commands ?? [], draft] : commands);
      assertCurrent();
      return { bytes, incomplete };
    } catch (error) {
      if (!draft || error instanceof XlsxCommandAdmissionError) throw error;
      const bytes = await recovery.save(assertCurrent, commands);
      assertCurrent();
      return { bytes, incomplete: true };
    }
  }

  recoverySave(): Promise<{ bytes: Uint8Array; recovery: true }> {
    const assertCurrent = () => this.assertRecoverable();
    return this.track(async () => {
      assertCurrent();
      if (this.workerSession.replica) throw new Error('Recovery is unavailable for collaborative workbooks');
      if (!this.failure) throw new Error('Recovery requires a failed workbook edit peer');
      try {
        return { bytes: (await this.recover()).bytes, recovery: true as const };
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
  & Pick<XlsxAsyncEditorProps, 'fontSource' | 'fontLoading' | 'fonts' | 'autosave' | 'onSaveState' | 'formatLocale' | 'formulaLocale'> & {
  collaboration?: XlsxEditorCollaborationOptions;
  editorRef?: XlsxAsyncEditorProps['ref'];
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

function openFontEnvironment({ fontSource, fontLoading, fonts, defaultFonts, remoteFonts, loadFontFace }: FontProps, warnAliases: boolean) {
  const aliases = { defaultFonts, remoteFonts, loadFontFace };
  const browser = typeof document !== 'undefined';
  if (fontSource === undefined && fontLoading === undefined && fonts === undefined) {
    const environment = normalizeFontOptions({ browser: defaultFonts !== undefined || browser });
    const legacy = !hasConfiguredFontDefaults();
    if (legacy || defaultFonts === undefined) return { environment, aliases, legacy };
  }
  if (warnAliases) {
    if (fontSource !== undefined && remoteFonts !== undefined) warnFontAlias('remoteFonts', 'fontSource');
    if (fonts !== undefined && loadFontFace !== undefined) warnFontAlias('loadFontFace', 'fonts');
  }
  const aliasSource = defaultFonts === false ? 'backstop' : defaultFonts === true ? 'bundled' : undefined;
  const optionSource = warnAliases || fontSource !== undefined ? fontSource : aliasSource;
  const environment = normalizeFontOptions({
    options: { fontSource: optionSource, fontLoading, fonts: fonts as FontOptions['fonts'] },
    aliases: warnAliases ? { fontSource: aliasSource } : undefined,
    aliasNames: { fontSource: 'defaultFonts' }, browser,
  });
  return { environment, aliases, legacy: false };
}

async function prepareWorkerFonts(
  source: FontEnvironment['source'], options: FontWorkerOptions, props: Pick<FontProps, 'remoteFonts' | 'loadFontFace'>,
  decoder: WorkbookSession['call']['decodeFontFace'], signal: AbortSignal, onMissing: (error: Error) => void,
  sessionPaint?: XlsxSessionPaint,
): Promise<WorkerFonts> {
  const { createDefaultFontPainter, xlsxDefaultFontManager } = await defaultFontPainterModule.load();
  signal.throwIfAborted();
  const prepared = options.faces.length || (options.loading === 'preload' && source.kind === 'bundled' && source.packs.length)
    ? await xlsxDefaultFontManager.prepare(options, decoder, signal, sessionPaint) : undefined;
  signal.throwIfAborted();
  const worker: WorkerFonts = { source, prepared, painter: createDefaultFontPainter(decoder, () => worker.repaint?.(), {
    ...props, source, prepared, onSettled: () => worker.settled?.(), ...(sessionPaint ? { sessionPaint } : {}),
    onMissing: options.loading === 'on-demand' ? onMissing : undefined,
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
  const openInputs = [props.file, collaborationKey, collaborationClientId, collaborationInitialUpdate, commands];
  const { onError, onReady, fontSource, fontLoading, fonts } = props;
  const publish = useEditorRef(props.editorRef, props.file);
  const latest = useRef({ onError, onReady, bridge, options, openInputs });
  latest.current = { onError, onReady, bridge, options, openInputs };
  const generation = useRef(0);
  const warnedFontProps = useRef(false);
  const [openedRun, setRun] = useState<{
    run: PeerlessWorkbookSession; fonts?: WorkerFonts; fontKey: string; fontPropsKey: string;
  } | null>(null);
  const run = openedRun?.run ?? null;
  const [, setRevision] = useState(0);
  const [error, setError] = useState<Error | null>(null);
  const [loading, setLoading] = useState(false);
  const reportError = useCallback((value: unknown) => {
    const error = asError(value);
    setError(error);
    try { latest.current.onError?.(error); } catch {}
  }, []);

  useEffect(() => {
    if (typeof process === 'undefined' || process.env?.NODE_ENV === 'production'
      || !openedRun?.run.current || warnedFontProps.current) return;
    try {
      if (fontPropsKey({ fontSource, fontLoading, fonts }) === openedRun.fontPropsKey) return;
    } catch { return; }
    warnedFontProps.current = true;
    console.warn('font props are read when the workbook opens; reopen to change them');
  }, [openedRun, fontSource, fontLoading, fonts]);

  useEffect(() => {
    const token = ++generation.current;
    const controller = new AbortController();
    let disposed = false;
    let published = false;
    let opened: PeerlessWorkbookSession | undefined;
    const current = () => !disposed && latest.current.openInputs.every((value, index) => Object.is(value, openInputs[index]));
    const changed = () => { if (current()) setRevision((revision) => revision + 1); };
    setRun(null);
    setError(null);
    setLoading(Boolean(props.file));
    if (props.file) void (async () => {
      let opening = false;
      try {
        const { environment, aliases, legacy } = openFontEnvironment(props, true);
        const fontKey = fontOptionsKey({ environment, aliases });
        const openingFontPropsKey = fontPropsKey({ fontSource, fontLoading, fonts });
        const { remoteFonts, loadFontFace } = aliases;
        const preparation = legacy ? undefined : {
          options: toFontWorkerOptions(environment),
          aliases: {
            remoteFonts: typeof remoteFonts === 'object' && remoteFonts ? { cssUrl: String(remoteFonts.cssUrl) } : remoteFonts,
            loadFontFace: props.fonts === undefined ? loadFontFace : undefined,
          },
        };
        opening = true;
        const formulaLocale = latest.current.options.formulaLocale?.();
        const session = await editableWorkbookSessionBackend.open(props.file!, {
          signal: controller.signal, png: false, includeEditState: true,
          ...formulaLocale && { formulaLocale },
          ...(xlsxSessionPaintEnabled() ? { [xlsxSessionPaint]: true } : {}),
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
              if (!published && !legacy) {
                controller.abort();
                void opened?.dispose();
                setLoading(false);
              }
              reportError(error);
            } else { try { latest.current.onError?.(error); } catch {} }
          },
          onReady: () => current()
            ? publish(createApi, latest.current.onReady, () => current() && !peerless.failure) : undefined,
        });
        opened = peerless;
        if (!legacy && peerless.failure) { void opened.dispose(); return; }
        let reportedMissingFontPack = false;
        const onMissing = (error: Error) => {
          if (reportedMissingFontPack || !peerless.current || peerless.retiring || controller.signal.aborted) return;
          reportedMissingFontPack = true;
          try {
            if (peerless.failure) latest.current.onError?.(error);
            else latest.current.onError?.(error, { recoverable: true });
          } catch {}
        };
        const workerFonts = preparation
          ? await prepareWorkerFonts(environment.source, preparation.options, preparation.aliases,
            session.call.decodeFontFace, controller.signal, onMissing, xlsxSessionPaintOf(session))
          : undefined;
        if (!current() || controller.signal.aborted) return;
        const createApi = () => createAsyncEditorApi(peerless, commands, () => latest.current.bridge, workerFonts &&
          ((requests) => editorExportFaces(requests, session.call.decodeFontFace, undefined, undefined, workerFonts)));
        published = true;
        setRun({ run: peerless, fonts: workerFonts, fontKey, fontPropsKey: openingFontPropsKey });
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
  }, [props.file, collaborationKey, collaborationClientId, collaborationInitialUpdate, commands, reportError, publish]);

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
