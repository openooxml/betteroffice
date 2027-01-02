import type {
  CollaborationReplica, DeckSnapshot, HitTestResult, PptxEditRequest, PptxEditResult, PptxFindRequest, PptxFindResult,
  PptxPresence, PptxReadRequest, PptxReadResult, PptxValidationResult, PresentationHandle,
} from '@betteroffice/pptx';
import type { FontDefinition, FontLoading, FontSource } from '@betteroffice/fonts/options';
import type { Translations } from '@betteroffice/pptx-i18n';
import { Component, forwardRef, lazy, Suspense, useEffect, useMemo, useState, type CSSProperties, type JSX, type MouseEvent, type ReactNode } from 'react';
import { LocaleProvider, useTranslation } from './i18n';
import { editorFile } from '@betteroffice/shared/editorFile';
import type { AutosaveInfo, AutosavePolicy, AutosaveState } from '@betteroffice/shared/autosave/autosave';
import type { PptxCommandId, PptxCommandStore } from './commands/types';
import type { PptxShortcuts } from './commands/shortcuts';
import type { ShortcutIssue } from '@betteroffice/shared/keyboard/resolve';
import { shouldSlicePresentationFonts } from '@betteroffice/shared/office-session/render/pptxSlicedFonts';
import { missingWorkerRenderCapabilities } from '@betteroffice/shared/office-session/render/workerCapabilities';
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
import type { FontFaceRequest } from '@betteroffice/shared/fontFaceRequest';
import type { FontPolicyOption } from '@betteroffice/shared/pptxDefaultFonts';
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

/** Where a followed link leads; `slide` is 1-based. */
export type PptxLink = { kind: 'url'; href: string } | { kind: 'slide'; slide: number };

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
  /** Presentation bytes, Blob or File to open. */
  file?: Uint8Array | ArrayBuffer | Blob | File | null | undefined;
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
  /** `info.recoverable` is true when the editor keeps working; fatal reports and `legacySyncApi` omit `info`. */
  onError?: (error: Error, info?: { recoverable: boolean }) => void;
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
  /** Shows the slide panel; defaults to true, and it still appears while a proposal is previewed. */
  showSlidePanel?: boolean;
  /** Shows the speaker notes field; defaults to true. Read-only slides without notes never show it. */
  showNotes?: boolean;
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

/** @deprecated Available through 0.x, planned for removal in 1.0.0. Use PptxAsyncEditorProps. */
export type PptxWorkerViewerProps = Omit<
  PptxInThreadEditorProps, 'onReady' | 'readOnly' | 'experimentalWorkerOpen' | 'collaboration' | 'plugins' | 'onChange'
> & {
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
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
   * `save()`: `onSave` receives the bytes and nothing is downloaded, and
   * `onSaveRequest` does not run. Omitted, the editor behaves as before; `true`
   * takes the defaults and an object chooses them. `false` pauses: changes stay
   * dirty and are saved once it is truthy again. Unmounting drops unsaved
   * changes; call `save()` first to keep them. Autosave runs on the default
   * worker editor only, never saves while read-only or without `onSave`, and
   * stays off during collaboration. The library stores no preference and
   * renders no chrome: host chrome reads `onSaveState`.
   */
  autosave?: boolean | AutosavePolicy;
  /**
   * Called before a link in slide text is followed; `event.preventDefault()` keeps the editor from
   * opening it. Runs on the default worker editor only.
   */
  onLinkClick?: (link: PptxLink, event: MouseEvent<HTMLElement>) => void;
  /** Receives every autosave transition, for host chrome such as a status chip. */
  onSaveState?: (state: AutosaveState, info: AutosaveInfo) => void;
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
  'onReady' | 'collaboration' | 'experimentalWorkerOpen'> & PptxAsyncPresentationProps & {
  /** Receives the ready presentation API until the presentation closes. */
  ref?: React.Ref<PptxAsyncEditorApi>;
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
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
type EditorRefProps = { editorRef?: PptxAsyncEditorProps['ref'] };
type AsyncSessionProps = Omit<PptxAsyncEditorProps, 'ref'> & EditorRefProps;
export type PptxAsyncEditorInternalProps = ResolvedFontProps<AsyncSessionProps> & FontSessionOptions;

/** @deprecated Available through 0.x, planned for removal in 1.0.0. Use PptxAsyncEditorProps. */
export type PptxLegacyEditorProps = PptxInThreadEditorProps & {
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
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
  AsyncSessionProps | WorkerEditorSessionProps | PptxWorkerViewerProps | WorkerSessionProps |
  CollaborationSessionProps | PptxLegacyEditorProps | GeneralEditorSessionProps;

export function renderPptxEditor(props: PptxAsyncEditorProps): JSX.Element;
export function renderPptxEditor(props: PptxLegacyEditorProps): JSX.Element;
export function renderPptxEditor(props: CollaborationSessionProps): JSX.Element;
export function renderPptxEditor(props: PptxWorkerEditorProps): JSX.Element;
export function renderPptxEditor(props: WorkerEditorSessionProps & { onChange: NonNullable<PptxInThreadEditorProps['onChange']> }): JSX.Element;
export function renderPptxEditor(props: WorkerEditorSessionProps & { plugins: readonly [PptxPlugin, ...PptxPlugin[]] }): JSX.Element;
export function renderPptxEditor(props: PptxWorkerViewerProps): JSX.Element;
export function renderPptxEditor(props: WorkerSessionProps): JSX.Element;
export function renderPptxEditor(props: PptxEditorProps): JSX.Element;
export function renderPptxEditor(props: PptxEditorRuntimeProps, editorRef?: React.ForwardedRef<PptxAsyncEditorApi>): JSX.Element {
  return (
    <LocaleProvider i18n={props.i18n}>
      <PptxEditorInput {...props} editorRef={editorRef} />
    </LocaleProvider>
  );
}

export const PptxEditor = forwardRef<PptxAsyncEditorApi, PptxEditorProps>(renderPptxEditor) as typeof renderPptxEditor;

function PptxEditorInput(props: PptxEditorRuntimeProps & EditorRefProps) {
  const input = useMemo(() => editorFile(props.file), [props.file]);
  const render = (file?: Uint8Array) => <PptxEditorInner editorProps={{ ...props, file }} />;
  return (input as Blob | undefined)?.arrayBuffer ? <BlobPptxEditor {...props} file={input as Blob}>{render}</BlobPptxEditor>
    : render(input as Uint8Array | undefined);
}

function chunkFailed(cause: unknown): never { throw new PptxWorkerEditorChunkLoadError(cause); }

function BlobPptxEditor(props: PptxEditorRuntimeProps & { file: Blob; children: (file: Uint8Array) => ReactNode }) {
  const [Reader] = useState(() => lazy(() => import('../../../shared/BlobFile').catch(chunkFailed)));
  const fallback = <PptxEditorFallback {...props} />;
  return <PeerlessEditorBoundary {...props}>
    <Suspense fallback={fallback}>
      <Reader {...props} fallback={fallback} Failure={PresentationFailure} load={pptxPeerlessEditorLoader.load} />
    </Suspense>
  </PeerlessEditorBoundary>;
}

function PptxEditorInner({ editorProps: props }: { editorProps: PptxEditorRuntimeProps & { file?: Uint8Array } }) {
  const legacy = props[LEGACY_SYNC_API] === true;
  const { host, legacy: fontProps, warned } = useFontRoute(props, !legacy && props.experimentalWorkerOpen !== false,
    pptxFontOptionsLoader.load);
  return host ? <FontOptionsEditor open={host} editorProps={props as AsyncSessionProps & { file?: Uint8Array }} warned={warned} />
    : PptxEditorRoute((fontProps ? { ...props, ...fontProps } : props) as LegacyRouteProps, legacy);
}

function FontOptionsEditor({ open, editorProps, warned }: {
  open: FontOptionsOpen; editorProps: AsyncSessionProps & { file?: Uint8Array }; warned: { current: boolean };
}) {
  const [Host] = useState(() => lazy(() => pptxFontOptionsLoader.load().then(
    (module) => ({ default: module.FontOptionsHost }),
    chunkFailed)));
  const fallback = <PptxEditorFallback {...editorProps} />;
  return <PeerlessEditorBoundary {...editorProps}>
    <Suspense fallback={fallback}>
      <Host open={open} editorProps={editorProps} warned={warned} render={PptxEditorRoute} Failure={PeerlessEditorError} fallback={fallback} />
    </Suspense>
  </PeerlessEditorBoundary>;
}

export type LegacyRouteProps = (AsyncSessionProps | GeneralEditorSessionProps) & FontSessionOptions & {
  file?: Uint8Array; fonts: readonly LegacyFont[];
};

function PptxEditorRoute(props: LegacyRouteProps, legacy: boolean,
  experimentalSlicedFonts = !legacy && props.experimentalWorkerOpen !== false &&
    shouldSlicePresentationFonts((props as PptxAsyncEditorProps).experimentalSlicedFonts)) {
  const editorProps = { ...props, experimentalSlicedFonts };
  return props.fonts.some((font) => 'face' in font)
    ? <PeerlessEditorBoundary {...props}><PptxBundledFontsEditor {...editorProps} /></PeerlessEditorBoundary>
    : renderSession(legacy ? props : editorProps);
}

function renderSession(props: LegacyRouteProps) {
  return props[LEGACY_SYNC_API] === true
    ? <PptxLegacySessionLoader editorProps={props as ResolvedFontProps<GeneralEditorSessionProps>} />
    : <PptxAsyncEditorSession {...props as PptxAsyncEditorInternalProps} />;
}

function PptxBundledFontsEditor(props: LegacyRouteProps) {
  const [chunk, setChunk] = useState<BundledFontsChunk>();
  useEffect(() => {
    pptxBundledFontsLoader.load().then(
      (module) => setChunk({ module }),
      (cause: unknown) => setChunk({ error: new PptxWorkerEditorChunkLoadError(cause) }),
    );
  }, []);
  if (chunk?.error) throw chunk.error;
  const fallback = <PptxEditorFallback {...props} />;
  return chunk?.module ? chunk.module.renderBundledFonts(props, fallback, renderSession) : fallback;
}

function PptxInThreadSessionLoader({ fallback, editorProps }: { fallback: ReactNode; editorProps: PptxAsyncEditorInternalProps }) {
  const [Session] = useState(() => lazy(() => import('./PptxAsyncInThreadSession').then(
    (module) => ({ default: module.PptxAsyncInThreadSession }),
    chunkFailed)));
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
    chunkFailed)));
  return <PeerlessEditorBoundary onError={editorProps.onError} className={editorProps.className}>
    <Suspense fallback={<PptxEditorFallback {...editorProps} />}><Session {...editorProps} /></Suspense>
  </PeerlessEditorBoundary>;
}
