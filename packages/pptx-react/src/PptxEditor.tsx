import type {
  CollaborationReplica, DeckSnapshot, HitTestResult, PptxEditRequest, PptxEditResult, PptxFindRequest, PptxFindResult,
  PptxPresence, PptxReadRequest, PptxReadResult, PptxValidationResult, PresentationHandle,
} from '@betteroffice/pptx';
import type { FontDefinition, FontLoading, FontSource } from '@betteroffice/fonts/options';
import type { Translations } from '@betteroffice/pptx-i18n';
import { Component, lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState, type CSSProperties, type JSX, type ReactNode } from 'react';
import { LocaleProvider, useTranslation } from './i18n';
import { useAutosave, type AutosaveProps } from '../../../shared/autosave/useAutosave';
import type { PptxCommandId, PptxCommandStore } from './commands/types';
import type { PptxShortcuts } from './commands/shortcuts';
import type { ShortcutIssue } from '../../../shared/keyboard/resolve';
import { shouldSlicePresentationFonts } from '../../../shared/office-session/render/pptxSlicedFonts';
import { missingWorkerRenderCapabilities } from '../../../shared/office-session/render/workerCapabilities';
import type { PptxEditorPluginProps, PptxPlugin } from './plugins/types';
import type { PptxWorkerEditorProps } from './worker/PptxWorkerEditor';
import type { PptxWorkerEditorApi } from './worker/createWorkerEditorApi';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import { LEGACY_SYNC_API } from './runtimeOptions';
import { warnPptxEngine } from './engineWarnings';
import { PeerlessPptxEditorLoader } from './PeerlessPptxEditorLoader';
import { PresentationFailure } from './components/PresentationFailure';
import type { ResolvedFontProps } from './bundledFonts';
import { useFontRoute, type FontOptionsOpen, type LegacyFont } from './fontOptionsRoute';
import type { FontFaceRequest } from '../../../shared/fontFaceRequest';
import type { FontPolicyOption } from '../../../shared/pptxDefaultFonts';
import type { FontOptionsFaceLoader } from './fontOptionsProvider';

export const pptxBundledFontsLoader = {
  load: () => {
    void import('./bundledFontsLoad').catch(() => {});
    return import('./bundledFonts');
  },
};
export const pptxFontOptionsLoader = { load: () => import('./FontOptionsHost') };
type BundledFontsModule = Awaited<ReturnType<typeof pptxBundledFontsLoader.load>>;
type BundledFontsChunk = { module?: BundledFontsModule; error?: Error };

export const pptxPeerlessEditorLoader = { load: () => import('./worker/PeerlessPptxSurface') };
export const pptxLegacyEditorLoader = { load: () => import('./PptxLegacyEditorSession') };
// Browsers cache a failed module fetch for the page's lifetime, so only a reload fetches the chunk again.
const reloadPage = () => globalThis.location?.reload();

export class PptxWorkerEditorChunkLoadError extends Error {
  readonly code = 'chunk-load-failed';
  constructor(readonly cause: unknown) {
    super('Failed to load the editor code. Reload the page to retry.');
    this.name = 'PptxWorkerEditorChunkLoadError';
  }
}

type PeerlessEditorBoundaryProps = Pick<PptxAsyncEditorProps, 'onError' | 'className' | 'style'> & {
  children: ReactNode;
};

function PeerlessEditorError({ error, className, style }: { error: Error; className?: string; style?: CSSProperties }) {
  const chunk = error instanceof PptxWorkerEditorChunkLoadError;
  return <div dir="ltr" className={className} style={{ position: 'relative', width: '100%', height: '100%', ...style }}>
    <PresentationFailure kind={chunk ? 'load' : 'open'} details={error.message} onReload={chunk ? reloadPage : undefined} />
  </div>;
}

class PeerlessEditorBoundary extends Component<PeerlessEditorBoundaryProps, { error: Error | null }> {
  state = { error: null as Error | null };
  private reported: Error | null = null;

  static getDerivedStateFromError(error: unknown) {
    return { error: error instanceof Error ? error : new Error(String(error)) };
  }

  componentDidCatch() {
    const error = this.state.error;
    if (!error || this.reported === error) return;
    this.reported = error;
    try { this.props.onError?.(error); } catch {}
  }

  render() {
    return this.state.error ? <PeerlessEditorError error={this.state.error} className={this.props.className}
      style={this.props.style} /> : this.props.children;
  }
}

export interface PptxTextSelection {
  shapeId: string;
  storyId: string;
  anchor: number;
  focus: number;
  focusLine?: number;
}

export interface PptxTextSelectionTarget {
  /** 1-based slide number. */
  slide: number;
  shapeId: string;
  storyId: string;
  start: number;
  end: number;
}

export type PptxPointPosition = HitTestResult & { slide: number; slideId: string };

export interface PptxEditorApi {
  /** Waits for accepted input; rejects during unfinished pointer gestures. */
  flushPendingInput: () => Promise<void>;
  /** Client coordinates; returns null outside slide content. */
  getPositionAtPoint: (clientX: number, clientY: number) => PptxPointPosition | null;
  clearSelection: () => void;
  focus: () => void;
  /** Accepts a 1-based slide number. */
  goToSlide: (slide: number) => boolean;
  handle: PresentationHandle;
  /**
   * The editor's commands, shared by built-in and host chrome; `api.handle` edits bypass them.
   * @experimental
   */
  readonly commands: PptxCommandStore;
  refresh: () => void;
  refreshProposals: () => void;
  /** Serialize the presentation back to .pptx bytes, edits included. */
  save: () => Uint8Array;
  /** Also navigates to the slide. */
  selectText: (target: PptxTextSelectionTarget) => boolean;
  /** Flushes pending input, then returns the session version. */
  version: () => Promise<string>;
  /** Flushes pending input, then reads slides and story text with the version they were read at. */
  readContent: (request?: PptxReadRequest) => Promise<PptxReadResult>;
  /** Flushes pending input, then searches exactly and case-sensitively. */
  findText: (request: PptxFindRequest) => Promise<PptxFindResult>;
  /** Flushes pending input, then checks a batch without changing anything. */
  validateEdits: (request: PptxEditRequest) => Promise<PptxValidationResult>;
  /**
   * Flushes pending input, then applies every step or none against `expectVersion` and refreshes
   * the editor once. A refusal is data and never rolls back the flushed input. Read-only editors
   * refuse with `read-only`. Rejects when the presentation is replaced while input flushes.
   */
  applyEdits: (request: PptxEditRequest) => Promise<PptxEditResult>;
}

/** @experimental */
export interface PptxWorkerViewerApi extends Omit<
  PptxEditorApi, 'handle' | 'save' | 'getPositionAtPoint' | 'selectText' |
  'version' | 'readContent' | 'findText' | 'validateEdits' | 'applyEdits'
> {
  handle: null;
  save: () => null;
  getPositionAtPoint: (clientX: number, clientY: number) => null;
  selectText: (target: PptxTextSelectionTarget) => false;
  saveAsync: () => Promise<Uint8Array | null>;
  version: () => Promise<string | null>;
  readContent: (request?: PptxReadRequest) => Promise<PptxReadResult | null>;
  findText: (request: PptxFindRequest) => Promise<PptxFindResult | null>;
  validateEdits: (request: PptxEditRequest) => Promise<PptxValidationResult | null>;
  applyEdits: (request: PptxEditRequest) => Promise<PptxEditResult | null>;
  /** Accepts a 1-based slide number; resolves after painting. */
  goToSlideAsync: (slide: number) => Promise<boolean>;
}

export interface PptxAsyncCollaborationOptions extends Omit<PptxEditorCollaborationOptions, 'clientId' | 'onReplica'> {
  /** Generated for each opened session when omitted. */
  clientId?: number;
  /** Change to open a different collaboration room. */
  roomId?: string;
  onReplica?: (replica: import('@betteroffice/pptx').AsyncCollaborationReplica | null) => void;
}

/** @internal */
export type PptxContentCollaborationOptions = Omit<PptxEditorCollaborationOptions, 'clientId'> & { clientId?: number };

export interface PptxEditorCollaborationOptions {
  clientId: number;
  initialUpdate?: Uint8Array;
  onReplica?: (replica: CollaborationReplica | null) => void;
  presence?: PptxPresence;
}

export interface PptxInThreadEditorProps extends PptxEditorPluginProps {
  file?: Uint8Array;
  /** Font faces. Use FontDefinition entries in place of deprecated byte faces and bundled descriptors. */
  fonts?: readonly (FontDefinition | LegacyFont)[];
  /** The font menu's families; absent, the menu lists the default families. */
  fontFamilies?: readonly string[];
  clientId?: number;
  /** Uses the deprecated in-thread engine when set. */
  collaboration?: PptxEditorCollaborationOptions;
  /** @deprecated Omit this prop to use the default worker-owned editor. */
  experimentalWorkerOpen?: false;
  i18n?: Translations;
  className?: string;
  /** Download name for the save button; falls back to `presentation.pptx`. */
  fileName?: string;
  /** 1-based; clamped to the deck. */
  initialSlide?: number;
  /** Called once an opened deck's first slide is painted. */
  onReady?: (api: PptxEditorApi) => void;
  onChange?: (snapshot: DeckSnapshot) => void;
  onError?: (error: Error) => void;
  /** Receives the saved bytes; without it, saving downloads the file. */
  onSave?: (bytes: Uint8Array) => void;
  /** Return true for built-in saving; false or void handles/cancels the request. */
  onSaveRequest?: () => boolean | void | Promise<boolean | void>;
  /** Blocks user edits; navigation and selection remain available. */
  readOnly?: boolean;
  /** Whether users can select text and shapes while `readOnly`; defaults to true. */
  readOnlySelection?: boolean;
  /**
   * Replaces the toolbar: omit it for the default controls, pass `null` for
   * none, or pass chrome composed from the toolbar parts, which also renders
   * while `readOnly`. `showToolbar={false}` hides the whole region.
   * @experimental
   */
  toolbar?: ReactNode;
  /** Shows the toolbar region; defaults to true. */
  showToolbar?: boolean;
  /**
   * Hides the built-in commands wherever the built-in controls render, including a host replacement that renders the built-in toolbar; a host that wants everything does not pass it. Shortcuts still run them.
   * @experimental
   */
  hiddenToolbarCommands?: readonly PptxCommandId[];
  /**
   * Remaps or disables keyboard shortcuts; menus and tooltips follow.
   * @experimental
   */
  shortcuts?: PptxShortcuts;
  /**
   * Reports each entry of `shortcuts` that was refused, and each default a host chord displaced.
   * Without it, refusals are logged in development builds.
   * @experimental
   */
  onShortcutIssue?: (issue: ShortcutIssue) => void;
}

/** @deprecated Removed in 0.7.0. Use PptxAsyncEditorProps. */
export type PptxWorkerViewerProps = Omit<
  PptxInThreadEditorProps, 'onReady' | 'readOnly' | 'experimentalWorkerOpen' | 'collaboration' | 'plugins' | 'onChange'
> & {
  /** @deprecated Removed in 0.7.0. Omit for the async editor. */
  [LEGACY_SYNC_API]: true;
  collaboration?: undefined;
  plugins?: readonly [];
  onChange?: undefined;
  readOnly: true;
  /** Opens in the worker; without it the legacy runtime runs in-thread. */
  experimentalWorkerOpen: true;
  /** Without `Worker`, falls back to the in-thread engine and passes `PptxEditorApi`. */
  onReady?: (api: PptxWorkerViewerApi) => void;
};

export interface PptxDocumentChange {
  version: string;
}

export interface PptxAsyncPresentationProps {
  fontSource?: FontSource;
  fontLoading?: FontLoading;
  /** Receives the version after a committed edit changes the presentation. */
  onDocumentChange?: (change: PptxDocumentChange) => void;
  /**
   * Saves the deck after the host's quiet period, through the editor's own
   * `save()`: `onSave` receives the bytes and nothing downloads. This is not a
   * user-initiated save, so `onSaveRequest` does not run; hold saves back with
   * `autosavePaused` instead. Off unless set, so an editor without it behaves as
   * before; `true` enables the defaults and an object chooses them. The library
   * stores no preference and renders no chrome: listen to `onSaveState` for those.
   */
  autosave?: AutosaveProps['autosave'];
  /** The host's autosave lock: while true, changes only mark the deck dirty. */
  autosavePaused?: AutosaveProps['autosavePaused'];
  /** Receives every autosave transition, for host chrome such as a status chip. */
  onSaveState?: AutosaveProps['onSaveState'];
  /** Whether Save also downloads a copy. Defaults to true without onSave, false with it. */
  downloadOnSave?: boolean;
  /** Initial zoom scale, clamped to 0.1 to 5; omit to fit the slide. */
  initialZoom?: number;
  /** Rendered while the presentation opens. */
  loadingIndicator?: ReactNode;
  /** Inline styles for the editor root. */
  style?: CSSProperties;
  /**
   * Loads bundled faces before the first paint for document families that
   * `fonts` does not supply; supplied families keep the app's faces. Pass
   * false to fetch no default fonts. Defaults to true.
   * @deprecated Use fontSource instead.
   */
  defaultFonts?: boolean;
  /**
   * Called when text needs a face that `fonts` does not supply. The bytes are used for that family,
   * before bundled or remote faces; null falls back to them. Not called when `defaultFonts`
   * is false; changing the function does not reopen.
   * @deprecated Use a fontSource provider instead.
   */
  loadFontFace?: (request: FontFaceRequest) => Promise<ArrayBuffer | null>;
  /**
   * Loads bundled Chinese, Japanese and Korean faces in slices as text needs them.
   * On by default in Chromium and Firefox with worker rendering. Pass false to load whole faces.
   * @experimental
   */
  experimentalSlicedFonts?: boolean;
}

export type PptxAsyncEditorProps = Omit<PptxInThreadEditorProps,
  'file' | 'onReady' | 'collaboration' | 'experimentalWorkerOpen'> & PptxAsyncPresentationProps & {
  file?: Uint8Array | ArrayBuffer;
  /** @deprecated Removed in 0.7.0. Omit for the async editor. */
  [LEGACY_SYNC_API]?: false;
  /** @deprecated False selects the in-thread engine. */
  experimentalWorkerOpen?: boolean;
  collaboration?: PptxAsyncCollaborationOptions;
  onReady?: (api: PptxAsyncEditorApi) => void | (() => void);
};

type FontSessionOptions = FontPolicyOption & {
  loadHostFontFace?: FontOptionsFaceLoader;
  warnFontFaces?: (error?: Error) => void;
  reportMissingFontPack?: (error: Error) => void;
};
export type PptxAsyncEditorInternalProps = ResolvedFontProps<Omit<PptxAsyncEditorProps, 'file'>> & FontSessionOptions & { file?: Uint8Array };

/** @deprecated Removed in 0.7.0. Use PptxAsyncEditorProps. */
export type PptxLegacyEditorProps = PptxInThreadEditorProps & {
  /** @deprecated Removed in 0.7.0. Omit for the async editor. */
  [LEGACY_SYNC_API]: true;
};

type WorkerSessionProps = Omit<PptxWorkerEditorProps, 'readOnly' | 'onReady' | 'experimentalWorkerOpen'> & {
  experimentalWorkerOpen: true;
  readOnly?: boolean;
  onReady?: (api: PptxWorkerEditorApi | PptxWorkerViewerApi) => void;
};

type WorkerEditorSessionProps = Omit<PptxWorkerEditorProps, 'readOnly'> & { readOnly?: boolean };
type CollaborationSessionProps = Omit<PptxLegacyEditorProps, 'experimentalWorkerOpen'> & {
  collaboration: PptxEditorCollaborationOptions;
  experimentalWorkerOpen?: boolean;
};
type GeneralEditorSessionProps = Omit<PptxLegacyEditorProps, 'experimentalWorkerOpen' | 'onReady'> & {
  experimentalWorkerOpen?: boolean;
  onReady?: (api: PptxEditorApi | PptxWorkerEditorApi | PptxWorkerViewerApi) => void;
};

export type PptxEditorProps = PptxAsyncEditorProps | GeneralEditorSessionProps;

type PptxEditorRuntimeProps =
  PptxAsyncEditorProps | WorkerEditorSessionProps | PptxWorkerViewerProps | WorkerSessionProps |
  CollaborationSessionProps | PptxLegacyEditorProps | GeneralEditorSessionProps;

/**
 * The save the autosave timer runs: the deck's own save, which hands its bytes
 * to `onSave` and never downloads. `saveAsync` comes first because a viewer
 * route's `save()` only exists to answer `null`.
 */
type PptxAutosaveApi = {
  save?: () => Uint8Array | null | Promise<Uint8Array | null>;
  saveAsync?: () => Promise<Uint8Array | null>;
};

async function savedBytesOf(api: PptxAutosaveApi | null): Promise<number | null> {
  if (!api) return null;
  const bytes = api.saveAsync ? await api.saveAsync() : api.save ? await api.save() : null;
  return bytes ? bytes.byteLength : null;
}

/** The autosave props, on top of whichever engine route the host chose. */
type PptxAutosaveEditorProps = Partial<AutosaveProps> & {
  onDocumentChange?: (change: PptxDocumentChange) => void;
  onReady?: (api: unknown) => void | (() => void);
};

export function PptxEditor(props: PptxAsyncEditorProps): JSX.Element;
export function PptxEditor(props: PptxLegacyEditorProps): JSX.Element;
export function PptxEditor(props: CollaborationSessionProps): JSX.Element;
export function PptxEditor(props: PptxWorkerEditorProps): JSX.Element;
export function PptxEditor(props: WorkerEditorSessionProps & { onChange: NonNullable<PptxInThreadEditorProps['onChange']> }): JSX.Element;
export function PptxEditor(props: WorkerEditorSessionProps & { plugins: readonly [PptxPlugin, ...PptxPlugin[]] }): JSX.Element;
export function PptxEditor(props: PptxWorkerViewerProps): JSX.Element;
export function PptxEditor(props: WorkerSessionProps): JSX.Element;
export function PptxEditor(props: PptxEditorProps): JSX.Element;
export function PptxEditor(props: PptxEditorRuntimeProps): JSX.Element {
  const host = props as PptxEditorRuntimeProps & PptxAutosaveEditorProps;
  const api = useRef<PptxAutosaveApi | null>(null);
  const autosave = useAutosave({
    autosave: host.autosave,
    autosavePaused: host.autosavePaused,
    onSaveState: host.onSaveState,
    save: () => savedBytesOf(api.current),
  });
  const onChangeRef = useRef(host.onDocumentChange);
  onChangeRef.current = host.onDocumentChange;
  const onReadyRef = useRef(host.onReady);
  onReadyRef.current = host.onReady;
  const changed = useCallback((change: PptxDocumentChange) => {
    autosave.changed(change.version);
    onChangeRef.current?.(change);
  }, [autosave]);
  const ready = useCallback((value: unknown) => {
    api.current = value as PptxAutosaveApi;
    const cleanup = onReadyRef.current?.(value);
    return () => {
      if (api.current === (value as unknown as PptxAutosaveApi)) api.current = null;
      if (typeof cleanup === 'function') cleanup();
    };
  }, []);
  // With autosave off the host's own callbacks pass through untouched; the
  // wrappers fit every route's callback shape and each still receives its own API.
  const autosaveHandlers = Boolean(host.autosave) ? { onDocumentChange: changed, onReady: ready } : {};
  return (
    <LocaleProvider i18n={props.i18n}>
      <PptxEditorInner editorProps={{ ...props, ...autosaveHandlers } as unknown as PptxEditorRuntimeProps} />
    </LocaleProvider>
  );
}

function PptxEditorInner({ editorProps: props }: { editorProps: PptxEditorRuntimeProps }) {
  const legacy = props[LEGACY_SYNC_API] === true;
  const { host, legacy: fontProps, warned } = useFontRoute(props, !legacy && props.experimentalWorkerOpen !== false,
    pptxFontOptionsLoader.load);
  return host ? <FontOptionsEditor open={host} editorProps={props as PptxAsyncEditorProps} warned={warned} />
    : PptxEditorRoute((fontProps ? { ...props, ...fontProps } : props) as LegacyRouteProps, legacy);
}

function FontOptionsEditor({ open, editorProps, warned }: {
  open: FontOptionsOpen; editorProps: PptxAsyncEditorProps; warned: { current: boolean };
}) {
  const [Host] = useState(() => lazy(() => pptxFontOptionsLoader.load().then(
    (module) => ({ default: module.FontOptionsHost }),
    (cause: unknown) => { throw new PptxWorkerEditorChunkLoadError(cause); })));
  const fallback = <PptxEditorFallback {...editorProps} />;
  return <PeerlessEditorBoundary {...editorProps}>
    <Suspense fallback={fallback}>
      <Host open={open} editorProps={editorProps} warned={warned} render={PptxEditorRoute} Failure={PeerlessEditorError} fallback={fallback} />
    </Suspense>
  </PeerlessEditorBoundary>;
}

type LegacyRouteProps = PptxEditorProps & FontSessionOptions & { fonts: readonly LegacyFont[] };

function PptxEditorRoute(props: LegacyRouteProps, legacy: boolean,
  experimentalSlicedFonts = !legacy && props.experimentalWorkerOpen !== false &&
    shouldSlicePresentationFonts((props as PptxAsyncEditorProps).experimentalSlicedFonts)) {
  const descriptors = props.fonts.some((font) => 'face' in font);
  const editorProps = { ...props, experimentalSlicedFonts };
  return descriptors ? <PptxBundledFontsEditor {...editorProps} legacy={legacy} /> : legacy ? (
    <PptxLegacySessionLoader editorProps={props as ResolvedFontProps<GeneralEditorSessionProps>} />
  ) : (
    <PptxAsyncEditorRoot {...editorProps as ResolvedFontProps<PptxAsyncEditorProps> & FontSessionOptions} />
  );
}

function PptxAsyncEditorRoot(props: ResolvedFontProps<PptxAsyncEditorProps> & FontSessionOptions) {
  const file = useMemo(() => props.file instanceof ArrayBuffer ? new Uint8Array(props.file) : props.file, [props.file]);
  return <PptxAsyncEditorSession {...props} file={file} />;
}

function useBundledFontsChunk(): BundledFontsChunk | undefined {
  const [chunk, setChunk] = useState<BundledFontsChunk>();
  useEffect(() => {
    pptxBundledFontsLoader.load().then(
      (module) => setChunk({ module }),
      (cause: unknown) => setChunk({ error: new PptxWorkerEditorChunkLoadError(cause) }),
    );
  }, []);
  return chunk;
}

function ChunkError({ error }: { error: Error }): never {
  throw error;
}

function PptxBundledFontsEditor({ legacy, ...props }: LegacyRouteProps & { legacy: boolean }) {
  const chunk = useBundledFontsChunk();
  const file = useMemo(() => props.file instanceof ArrayBuffer ? new Uint8Array(props.file) : props.file, [props.file]);
  const fallback = <PptxEditorFallback {...props} file={file} />;
  return (
    <PeerlessEditorBoundary onError={props.onError} className={props.className}
      style={(props as { style?: CSSProperties }).style}>
      {chunk?.error ? <ChunkError error={chunk.error} /> : chunk?.module ? (
        <chunk.module.BundledFontsResolver file={file} fonts={props.fonts} fallback={fallback} session={props}
          onReady={props.onReady as ((api: never) => unknown) | undefined} onError={props.onError}>
          {(fonts, onReady, onError) => {
            const resolved = { ...props, file, fonts, onReady, onError };
            return legacy ? <PptxLegacySessionLoader editorProps={resolved as ResolvedFontProps<GeneralEditorSessionProps>} />
              : <PptxAsyncEditorSession {...resolved as PptxAsyncEditorInternalProps} />;
          }}
        </chunk.module.BundledFontsResolver>
      ) : fallback}
    </PeerlessEditorBoundary>
  );
}

function PptxInThreadSessionLoader({ fallback, editorProps }: { fallback: ReactNode; editorProps: PptxAsyncEditorInternalProps }) {
  const [Session] = useState(() => lazy(() => import('./PptxAsyncInThreadSession').then(
    (module) => ({ default: module.PptxAsyncInThreadSession }),
    (cause: unknown) => { throw new PptxWorkerEditorChunkLoadError(cause); })));
  return <Suspense fallback={fallback}><Session {...editorProps} /></Suspense>;
}

function PptxAsyncEditorSession(props: PptxAsyncEditorInternalProps) {
  const inThread = props.experimentalWorkerOpen === false;
  const identity = useMemo(() => ({}), [props.file, inThread]);
  const start = () => {
    if (inThread) return { identity, reason: 'deprecated' as const };
    const [missing] = missingWorkerRenderCapabilities(['Worker', 'OffscreenCanvas'], { firstOnly: true });
    return { identity, reason: missing === 'Worker' ? 'no-worker' as const
      : missing === 'OffscreenCanvas' ? 'no-offscreen-canvas' as const : undefined };
  };
  const [choice, setChoice] = useState(start);
  const engine = choice.identity === identity ? choice : start();
  if (choice !== engine) setChoice(engine);
  useEffect(() => { if (engine.reason) warnPptxEngine(engine.reason); }, [engine.reason]);
  const fallback = <PptxEditorFallback {...props} />;
  return <PeerlessEditorBoundary onError={props.onError} className={props.className} style={props.style}>
    {engine.reason ? <PptxInThreadSessionLoader fallback={fallback} editorProps={props} />
      : <PeerlessPptxEditorLoader load={pptxPeerlessEditorLoader.load} identity={identity}
        ErrorType={PptxWorkerEditorChunkLoadError} fallback={fallback} editorProps={props} />}
  </PeerlessEditorBoundary>;
}

function PptxEditorFallback(props: Pick<PptxAsyncEditorProps, 'file' | 'loadingIndicator' | 'className' | 'style'>) {
  const { t } = useTranslation();
  return <div dir="ltr" className={props.className} style={props.style} role="status">
    {props.file && props.loadingIndicator !== undefined ? props.loadingIndicator : t('worker.preparing')}
  </div>;
}

function PptxLegacySessionLoader({ editorProps }: { editorProps: ResolvedFontProps<GeneralEditorSessionProps> }) {
  const [Session] = useState(() => lazy(() => pptxLegacyEditorLoader.load().then(
    (module) => ({ default: module.PptxEditorSession }),
    (cause: unknown) => { throw new PptxWorkerEditorChunkLoadError(cause); })));
  return <PeerlessEditorBoundary onError={editorProps.onError} className={editorProps.className}>
    <Suspense fallback={<PptxEditorFallback {...editorProps} />}><Session {...editorProps} /></Suspense>
  </PeerlessEditorBoundary>;
}
