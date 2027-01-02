import { validPipePayload, type PipeCommandPayload } from '@betteroffice/shared/collaboration-pipe/protocol';
import { sessionFontDecoder } from './sessionFontDecoder';
import { DEFAULT_MAX_FRAME_BYTES } from '../collaboration/protocol';
import { validPresenceCursor } from '../collaboration/presence';
import type { PptxPresenceCursor } from '../collaboration/types';
import { createPresentationCollaboration } from './collaboration';
import { createMetafileSvg, isMetafileSource } from './metafileSvg';
import type { createCommandSvgDecoder } from './commandSvgDecoding';
import { presentationContexts } from '../wasm/presentationContext';
import { beforePictureDeadline } from '../render/png';
import { pngExportReply } from './pngExportReply';
import type { AnchoredRange, StoryUnits } from '../wasm/anchors';
import {
  PptxDocument, anchorRange, anchorUnits, engineKind, publishChange, resolveRange, resolveUnits, slideSnapshot as readSlide,
} from '../wasm/engine';
import { deferReply, transferable, type TransferResult } from '@betteroffice/shared/office-session/protocol';
import { isCommandEnvelope } from '@betteroffice/shared/office-session/commands/types';
import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import { isDirectMutation } from '@betteroffice/shared/pptxCommandArguments';
import { hitEditable } from '@betteroffice/shared/pptxEditableHit';
import { setFontCdnConfiguration, type FontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import { fontCdnCacheKey } from '@betteroffice/shared/office-session/fontCdnRuntime';
import { slicedFacesSupported } from '@betteroffice/shared/office-session/render/pptxSlicedFonts';
import { letterUnder, staysAtLetter } from '@betteroffice/shared/pptxLineLetters';
import { extendTextRange, graphemeBoundaries, textRangeAt } from '@betteroffice/shared/textSelection';
import { SessionFailure, type MethodHandlers, type MethodPolicies, type SessionScheduler } from '@betteroffice/shared/office-session/types';
import type { PptxEditRequest, PptxEditResult, PptxStoryTarget, PptxStoryText, PptxTextField } from '../edits';
import { StaleProposalError, type ProposalDiffSlide } from '../proposals';
import { DEFAULT_EDITOR_TEXT_STYLE, insertionEchoRun, insertionStyle, typingStyle } from '../textFormatting';
import type { DeckSnapshot, ParagraphAlignment, ParagraphBullet, PptxCaretAnchor, SlideDisplayList, SlidePrimitive, ShapeRect, ShapeDraft, PresetShapeDraft, PictureDraft, ShapeReceipt, ShapeSnapshot, StorySnapshot, TextStyle, TextStyleSnapshot } from '../types';
import {
  canMoveShape, canResizeShape, effectiveShapeRect, findDrawnShape, findShape, findTopLevelShape, hasValidShapeSize,
  isConnectorGeometry, MIN_SHAPE_SIZE_EMU, resizedShapeRect,
} from './commandShapes';
import {
  decodeTiffImage, decodeFontFace, initWasm, inspectPresentationLayouts, openPresentation, presentationMetadata, presentationStoryFormatting,
  presentationDeleteTextJoiningParagraphs, presentationReplaceText, type PresentationCommandReadResult,
  type PresentationHandle, type PresentationHistoryReceipt,
} from '../wasm/loader';
import {
  buildCommandFrame, commandFrameMedia, commandFrameMediaBytes, parseCommandDisplayList,
  parseCommandShapeRectPreview,
} from './commandFrame';
import type { WorkerSlideFrame, WorkerSlideRender } from './workerRender';
import { prepareCommandOperation } from './commandOperations';
import type { createCommandDefaultFonts } from './commandDefaultFonts';
import type { createSlicedFontFaces } from './commandSlicedFonts';
import type { PaintFontCoverage } from '../render/canvas';
import { presentationEnableBrowserCoverageFallback, presentationRequestedFontFaces } from '../wasm/fontRequests';
import { presentationApplyUpdates } from '../wasm/recoveryUpdates';
import type {
  DefaultFontFace, DefaultFontLanding, DefaultFontPayload, FontFaceLookup, FontPolicy, FontPolicyOption,
  HostFontFaceLoader, RequestedFontFace,
} from '@betteroffice/shared/pptxDefaultFonts';
import { changeParts, type WireChange } from './commandChange';
import { createPresentationCommandProjection,
  type PresentationSharedAck, type PresentationSharedMethods, type PresentationSharedOpenResult } from './commandSharedAdapter';
import { findLine, hitGeometry, indexHitGeometry, navigateGeometry, transformedRect,
  type CommandHitGeometryIndex } from './commandGeometry';
import {
  CommandOutcomeUnknown, PptxResourceLimitError, PRESENTATION_COMMAND_ACCESS_METHODS, PRESENTATION_COMMAND_ADMISSION,
  type PresentationCommandAccessResult,
  type PresentationCommandAck,
  type PresentationCommandEditState,
  type PresentationCommandEnvelope,
  type PresentationCommandFence,
  type PresentationCommandFrame,
  type PresentationCommandFrameTag,
  type PresentationCommandIdentity,
  type PresentationCommandMethods,
  type PresentationCommandMotion,
  type PresentationCommandOutcome,
  type PresentationCommandRefusalReason,
  type PresentationCommandSelection,
  type PresentationCommandObjectSelection,
  type PresentationCommandObjectTarget,
} from './commandProtocol';

type FontModule = typeof import('./commandDefaultFonts');

/** @internal */
const DEFAULT_FONT_MAX_ATTEMPTS = 3;
/** @internal */
const DEFAULT_FONT_RETRY_DELAYS_MS = [2000, 8000];

const MIN_FONT_SIZE_PT = 1;
const MAX_FONT_SIZE_PT = 4000;
/** How many of the last pictures of a changed slide are kept: a press may still mean one of them. */
const SEEN_FRAMES = 16;
const MAX_FONT_BYTES = 64 * 1024 * 1024;
/** The renderer draws no text with more paragraphs, and finds out only after an edit was written. */
const MAX_TEXT_PARAGRAPHS = 20_000;
const PIPE_OPTION_KEYS = new Set(['maxFrameBytes', 'maxMessagesPerFrame', 'user']);

export const commandDefaultFontModule = { load: (): Promise<FontModule> => import('./commandDefaultFonts') };
const sessionDecodeFontFace = sessionFontDecoder((bytes, options) => decodeFontFace(bytes, options));
const COVERAGE_SCRIPTS = new Set<unknown>(['cjk-jp', 'cjk-kr', 'cjk-sc', 'cjk-tc']);

function ownedBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
    ? bytes.buffer : bytes.slice().buffer;
}

async function decodeWoff2FontFace(bytes: ArrayBuffer): Promise<ArrayBuffer> {
  if (!(bytes instanceof ArrayBuffer)) return bytes;
  const view = new Uint8Array(bytes);
  if (view[0] !== 0x77 || view[1] !== 0x4f || view[2] !== 0x46 || view[3] !== 0x32) return bytes;
  if (bytes.byteLength > MAX_FONT_BYTES) {
    throw new PptxResourceLimitError(`render resource limit exceeded: font exceeds ${MAX_FONT_BYTES} bytes`);
  }
  return (await decodeFontFace(bytes, { codec: 'woff2' })).font;
}

function normalizeFontSize(size: number): number {
  return Math.round(size * 100) / 100;
}

export interface PresentationCommandHostOptions {
  onActiveFrame?(frame: WorkerSlideFrame): void;
  activeFrameWanted?(): boolean;
  onResetMedia?(): void;
  initWasm?: (source?: ArrayBuffer | WebAssembly.Module) => Promise<void>;
  onPipeOutput?(): void;
  onDefaultFonts?(result: TransferResult<PresentationCommandAck & DefaultFontPayload>): void;
  /** Sliced faces registered without an install, so paints already made may be stale. */
  onSlicedFaces?(): void;
  installDefaultFonts?(faces: readonly DefaultFontFace[]): Promise<readonly DefaultFontFace[]>;
  /** Asks the main thread for a face; used only when the session opened with `hostFontFaces`. */
  loadFontFace?(request: FontFaceLookup, retry?: () => void): Promise<DefaultFontFace | null>;
  /** A face missing under an explicit bundled root; called at most once per session. */
  onMissingFontPack?(error: Error): void;
  svgDecoder?: Pick<ReturnType<typeof createCommandSvgDecoder>, 'decodeCanvas' | 'signal'>;
  pictureProgress?(): void;
}

export interface PresentationCommandRegistration {
  handlers: MethodHandlers<PresentationCommandMethods & PresentationSharedMethods, null>;
  policies: MethodPolicies<PresentationCommandMethods & PresentationSharedMethods>;
  drainPipe(): ReturnType<ReturnType<typeof createPresentationCollaboration>['drain']>;
  /** Lays out a slide for an ahead-of-time raster without activating it. */
  renderSlide(slideId: string): WorkerSlideRender | undefined;
  fontCoverage(): PaintFontCoverage | undefined;
  dispose(): void;
}

function engineVersion(): string | undefined {
  try { return PptxDocument.version(); } catch { return undefined; }
}

export function registerPresentationCommandHandlers(
  options: PresentationCommandHostOptions = {}
): PresentationCommandRegistration {
  type AnchoredSelection = {
    selection: PresentationCommandSelection;
    anchor: PptxCaretAnchor;
    focus: PptxCaretAnchor;
    /** A range by its first and its last letter, and the state of the document it was chosen in, which tells what others have put there since. */
    letters?: AnchoredRange;
    /** A caret where others have taken out all that was selected: the first key that would delete it finds nothing. */
    spent?: boolean;
    /** A program of the person has written since the letters were chosen: its text is no letter of the choice, and goes with it while it stands right beside it. */
    beside?: boolean;
  };
  type DirectMutationError = { name: string; message: string; type?: 'type' | 'range' | 'syntax'; cause?: string };
  type Admission =
    | { kind: 'observer'; enabled: boolean }
    | { kind: 'invoke'; run(): unknown; result?: unknown; method: string; receipt?: PresentationHistoryReceipt;
      error?: DirectMutationError }
    | { kind: 'remote'; bytes?: readonly ArrayBuffer[]; journal?: boolean; pipe?: PipeCommandPayload<PptxPresenceCursor>; receipt?: PresentationHistoryReceipt }
    | { kind: 'batch'; request: PptxEditRequest; result?: PptxEditResult; receipt?: PresentationHistoryReceipt }
    | { kind: 'font'; font: { family: string; bytes: ArrayBuffer; bold?: boolean; italic?: boolean }; fallback: boolean; fontId?: number }
    | { kind: 'insertSlide'; index: number; layoutPartPath?: string; receipt?: PresentationHistoryReceipt }
    | { kind: 'insertion'; slideId: string; draft: ShapeDraft | PresetShapeDraft | PictureDraft; receipt?: ShapeReceipt }
    | { kind: 'object'; object: PresentationCommandObjectSelection; part: boolean }
    | { kind: 'transform'; object: PresentationCommandObjectSelection; rect: ShapeRect; move: boolean }
    | { kind: 'history'; direction: 'undo' | 'redo'; receipt?: PresentationHistoryReceipt; takenBack?: boolean }
    | { kind: 'activation'; slideId: string }
    | { kind: 'mode'; readOnly: boolean }
    | { kind: 'selection'; selection: PresentationCommandSelection | null }
    | { kind: 'compositionStart'; id: string; selection: PresentationCommandSelection }
    | { kind: 'compositionEnd' }
    | { kind: 'noop' }
    | { kind: 'format'; selection: PresentationCommandSelection; patch: TextStyle }
    | { kind: 'alignment'; selection: PresentationCommandSelection; alignment: ParagraphAlignment | null }
    | { kind: 'bullet'; selection: PresentationCommandSelection; bullet: ParagraphBullet | null }
    | { kind: 'text'; selection: PresentationCommandSelection; start: number; end: number;
      text: string; style?: TextStyle };
  type Mutation = { seq: number; story: string; start: number; deleted: number; inserted: number;
    version: string; beforeText: string };
  /** The letters of a text by their ids, and the person's own changes up to then: a press on an older picture finds its place by them. */
  type LeftText = { units: StoryUnits; mutations: Pick<Mutation, 'seq' | 'start' | 'deleted' | 'inserted'>[] };
  type FormattingProjection = { formatting: TextStyleSnapshot; alignment: ParagraphAlignment | null };
  type CachedStory = { text: PptxStoryText; snapshot: StorySnapshot; echoRanges: { start: number; end: number }[];
    canResize: boolean;
    table: PresentationCommandEditState['toolbar']['table'];
    formatting?: StorySnapshot;
    toolbar?: { story: StorySnapshot; selection: PresentationCommandSelection; marks: TextStyle;
      result: FormattingProjection };
    source: Map<string, { text: string; fields: PptxTextField[]; editable: boolean }> };
  let pipe: ReturnType<typeof createPresentationCollaboration> | undefined;
  let offUpdates: (() => void) | undefined;
  const pendingUpdates: NonNullable<PresentationCommandAck['updates']> = [];
  let handle: PresentationHandle | undefined;
  type SourceLayouts = { layouts: ReturnType<PresentationHandle['layouts']> } | { error: unknown };
  let sourceLayouts: ReturnType<typeof prepareSourceLayouts> | undefined;
  let identity: PresentationCommandIdentity | undefined;
  let metadata: ReturnType<typeof presentationMetadata> | undefined;
  let metadataVersion = '';
  const slideIndices = new Map<string, number>();
  let disposed = false;
  let opening = false;
  let slicedFonts: ReturnType<typeof createSlicedFontFaces> | undefined;
  let defaultFonts: ReturnType<typeof createCommandDefaultFonts> | undefined;
  const defaultPaintFamilies = new Map<number, Map<string, string>>();
  /** Whether the session has taken in its recovery journal and nothing else. */
  let recovering = true;
  let creatingDefaultFonts: Promise<ReturnType<typeof createCommandDefaultFonts> | undefined> | undefined;
  let cancelDefaultFontImport: (() => void) | undefined;
  let defaultFontImportAttempts = 0;
  let defaultFontImportRetryAt = 0;
  let gatingFonts = false;
  const gatedDefaultFonts: DefaultFontLanding[] = [];
  let fontProvider: ReturnType<FontModule['commandFontProvider']['load']> | undefined;
  let fontCdn: FontCdnConfiguration | undefined;
  let fontPolicy: FontPolicy | undefined;
  function useFontCdn(configuration: FontCdnConfiguration | undefined): void {
    if (fontCdnCacheKey(fontCdn ?? null) !== fontCdnCacheKey(configuration ?? null)) fontProvider = undefined;
    fontCdn = configuration;
    setFontCdnConfiguration(configuration);
  }
  let missingFontPackReported = false;
  const reportMissingFontPack = (error: Error) => {
    if (missingFontPackReported || disposed) return;
    missingFontPackReported = true;
    try { options.onMissingFontPack?.(error); } catch {}
  };
  const sessionFontProvider = (fonts: FontModule) => () => {
    if (!fontProvider) {
      const loading = fontPolicy?.kind === 'bundled'
        ? fonts.commandFontProvider.load(fontCdn, fontPolicy, reportMissingFontPack) : fonts.commandFontProvider.load(fontCdn);
      fontProvider = loading;
      void loading.catch(() => { if (fontProvider === loading) fontProvider = undefined; });
    }
    return fontProvider;
  };
  let requestedFonts: ((slideId?: string) => RequestedFontFace[]) | undefined;
  const suppliedFonts: { family: string; bold?: boolean; italic?: boolean }[] = [];
  let hostFontFaces = false;
  let openingFontLookupSent = false;
  const prefetchedCoverage = new Map<string, Promise<DefaultFontFace | null>>();
  const loadHostFontFace = (request: Parameters<HostFontFaceLoader>[0], retry?: () => void) => {
    if (!hostFontFaces || disposed) return Promise.resolve(null);
    if (request.kind === 'coverage' && !request.family && !request.bold && !request.italic) {
      const prefetched = prefetchedCoverage.get(request.script);
      if (prefetched) {
        prefetchedCoverage.delete(request.script);
        return prefetched;
      }
    }
    if (opening) openingFontLookupSent = true;
    return options.loadFontFace?.(request, retry) ?? Promise.resolve(null);
  };
  let fontTimer: ReturnType<typeof setTimeout> | undefined;
  const fontSlides = new Set<string>();
  let collectDeckFonts = false;
  let throughSeq = 0;
  let version = '';
  const documentEpoch = 1;
  let frameEpoch = 0;
  let activeSlideId: string | null = null;
  let selection: PresentationCommandSelection | null = null;
  let objectSelection: PresentationCommandObjectSelection | null = null;
  /** The SmartArt frame selected through its artwork, which does not follow a new frame size. */
  let artworkFrame: string | null = null;
  let nextObjectToken = 0;
  const objectTokens = new Map<string, { signature: string; token: string }>();
  let pointerRange: { group: string; selection: AnchoredSelection } | undefined;
  let readOnly = false;
  let observeChanges = false;
  let partialChanges = false;
  let wholeChanges = false;
  let failedSeq: number | undefined;
  const storedMarks: TextStyle = {};
  const draftStyles = new Map<string, TextStyleSnapshot>();
  let lastEditState: PresentationCommandEditState | undefined;
  let composition: { id: string; selection: PresentationCommandSelection; committed: boolean; kept: AnchoredSelection } | undefined;
  /** What is kept of the present selection: a range stays as it was chosen, whatever others change. */
  let kept: AnchoredSelection | null = null;
  /** What is kept of the selection that the command at hand names. */
  let named: AnchoredSelection | null = null;
  let typing: { target: string; group: string; time: number; kind: string; position: number } | undefined;
  let initialUpdate = false;
  let historyThroughSeq = 0;
  /** The last command that changed a text by itself. */
  let typedSeq = 0;
  const versions = new Map<string, number>();
  const projection = createPresentationCommandProjection();
  let retainedBasis: { version: string; seq: number } | undefined;
  const outcomes = new Map<number, PresentationCommandOutcome>();
  const mutationErrors = new WeakMap<PresentationCommandOutcome, DirectMutationError>();
  const sharedReasons = new Map<number, string>();
  const mutations = new Map<number, Mutation>();
  const storyMutations = new Map<string, Map<number, Mutation>>();
  const stories = new Map<string, CachedStory>();
  const notes = new Map<string, string>();
  const slideStoryKeys = new Map<string, Set<string>>();
  const selections = new Map<number, AnchoredSelection | null>();
  const revisions = new Map<string, number>();
  const sentMedia = new Set<string>();
  const pendingMetafiles = new Set<string>();
  const nativeMetafile = (assetId: string) => presentation().metafileSvg(assetId);
  const wasmMetafiles = engineKind === 'native' ? undefined : createMetafileSvg();
  const metafileConverter = wasmMetafiles ?? {
    start: async () => {}, ready: () => true, retryIn: () => undefined,
    convert: (assetId: string, _bytes: Uint8Array) => nativeMetafile(assetId),
  };
  const metafiles = engineKind === 'native' ? metafileConverter : {
    ...metafileConverter,
    convert(assetId: string, bytes: Uint8Array) {
      try { return metafileConverter.convert(assetId, bytes); } catch { return undefined; }
    },
  };
  let metafileLoad: Promise<void> | undefined;
  let metafileTimer: ReturnType<typeof setTimeout> | undefined;

  function applyMetafileRepaint(): boolean {
    if (disposed || opening || !metafiles.ready() || !pendingMetafiles.size) return false;
    for (const assetId of pendingMetafiles) sentMedia.delete(assetId);
    pendingMetafiles.clear();
    for (const [id, revision] of revisions) revisions.set(id, revision + 1);
    layouts.clear();
    options.onResetMedia?.();
    return true;
  }

  function repaintMetafiles(): void {
    if (gatingFonts || !applyMetafileRepaint()) return;
    if (options.onDefaultFonts) {
      const result = ack([], [...revisions.keys()]);
      options.onDefaultFonts(transferable({ ...result.value, defaultFonts: [] }, result.transfer));
    }
  }

  function loadMetafiles(): Promise<void> {
    if (metafileLoad) return metafileLoad;
    metafileLoad = metafiles.start().catch((error: unknown) => {
      if (isEngineTrap(error)) throw error;
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`Could not load the metafile converter (${message})`);
    }).then(() => {
      repaintMetafiles();
    }).finally(() => {
      metafileLoad = undefined;
      if (!opening) idleMetafiles();
    });
    return metafileLoad;
  }

  async function convertExportMetafile(assetId: string, source: Uint8Array, deadline: number): Promise<Uint8Array | undefined> {
    if (disposed || Date.now() >= deadline || !isMetafileSource(source)) return undefined;
    if (!wasmMetafiles) return nativeMetafile(assetId);
    if (!metafiles.ready() && !(await beforePictureDeadline(deadline, loadMetafiles().then(() => true)))) return undefined;
    if (disposed || Date.now() >= deadline) return undefined;
    return wasmMetafiles.convertForExport(source);
  }

  async function readMetafileSvg(opened: PresentationHandle, partPath: string) {
    let source: Uint8Array;
    try { source = opened.mediaBytes(partPath); } catch (error) {
      if (isEngineTrap(error)) throw error;
      return undefined;
    }
    if (!isMetafileSource(source)) return undefined;
    if (!metafiles.ready()) await loadMetafiles();
    if (disposed) return undefined;
    try {
      const svg = metafileConverter.convert(partPath, source);
      if (!svg) return undefined;
      const bytes = new Uint8Array(svg);
      return transferable(bytes, [bytes.buffer]);
    } catch (error) {
      if (isEngineTrap(error)) throw error;
      return undefined;
    }
  }

  function idleMetafiles(): void {
    if (disposed || metafileTimer !== undefined) return;
    const delay = metafiles.retryIn();
    if (delay === undefined) return;
    metafileTimer = setTimeout(() => {
      metafileTimer = undefined;
      if (!disposed) void loadMetafiles().catch(() => {});
    }, delay);
  }

  const frames = new Map<string, {
    tag: PresentationCommandFrameTag; geometry: CommandHitGeometryIndex; version: string;
    /** Once others, an undo or a program have changed the slide since this picture. */
    left?: ReadonlyMap<string, LeftText>;
  }>();
  const storyUnits = new WeakMap<PptxStoryText, StoryUnits | null>();

  const layouts = new Map<string, { slideIndex: number; revision: number;
    list: SlideDisplayList; geometry: CommandHitGeometryIndex }>();

  function hasDefaultFonts(slideId?: string): boolean {
    if (disposed || !requestedFonts) return false;
    if (defaultFonts) return defaultFonts.hasPending(slideId);
    if (!creatingDefaultFonts && (defaultFontImportAttempts >= DEFAULT_FONT_MAX_ATTEMPTS ||
      Date.now() < defaultFontImportRetryAt)) return false;
    try {
      return requestedFonts(slideId).some((face) => face.scripts?.length || !suppliedFonts.some((font) =>
        font.family.trim().toLowerCase() === face.family.trim().toLowerCase() &&
        (!hostFontFaces || (Boolean(font.bold) === face.bold && Boolean(font.italic) === face.italic))));
    } catch { return false; }
  }

  function requestDefaultFonts(slideId?: string): DefaultFontLanding[] | Promise<DefaultFontLanding[]> {
    if (!hasDefaultFonts(slideId)) return [];
    if (defaultFonts) return defaultFonts.load(slideId);
    creatingDefaultFonts ??= new Promise<ReturnType<typeof createCommandDefaultFonts> | undefined>((resolve) => {
      defaultFontImportAttempts++;
      let finished = false;
      const finish = (fonts?: ReturnType<typeof createCommandDefaultFonts>) => {
        if (finished) return;
        finished = true;
        clearTimeout(timer);
        cancelDefaultFontImport = undefined;
        resolve(fonts);
      };
      const timer = setTimeout(() => finish(), 5000);
      cancelDefaultFontImport = () => finish();
      void Promise.resolve().then(() => commandDefaultFontModule.load()).then((fonts) => {
        if (disposed || !requestedFonts) { finish(); return; }
        const late = finished;
        const loadFontFace = hostFontFaces ? options.loadFontFace : undefined;
        defaultFonts = fonts.createCommandDefaultFonts(suppliedFonts, requestedFonts,
          (face, fromHost) => {
            const font = { ...face, bytes: new Uint8Array(face.bytes) };
            const opened = presentation();
            const id = face.kind === 'coverage' ? opened.registerFallbackFont(font) : opened.registerFont(font);
            if (fromHost) slicedFonts?.plain(face.family, face.bold, face.italic);
            if (face.paintFamily !== undefined) {
              let aliases = defaultPaintFamilies.get(id);
              if (!aliases) defaultPaintFamilies.set(id, aliases = new Map());
              aliases.set(face.family.trim().toLowerCase(), face.paintFamily);
            }
            slicedFonts?.upgradeRegistered(opened, font.family);
          },
          (faces) => {
            if (!faces.length || disposed) return;
            if (slicedFonts) options.onSlicedFaces?.();
            slicedFonts?.scheduleFill(() => {
              const content = handle?.readCommandContent();
              return content?.ok ? content.stories.map((story) => story.text).join('\n') : undefined;
            });
            layouts.clear();
            for (const story of stories.values()) { story.formatting = undefined; story.toolbar = undefined; }
            for (const [id, revision] of revisions) revisions.set(id, revision + 1);
            if (gatingFonts) { gatedDefaultFonts.push(...faces); return; }
            if (!opening && options.onDefaultFonts) {
              const result = ack([], [...revisions.keys()]);
              options.onDefaultFonts(transferable({ ...result.value, defaultFonts: faces }, result.transfer));
            }
          }, options.installDefaultFonts, () => presentationEnableBrowserCoverageFallback(presentation()),
          sessionFontProvider(fonts), slicedFonts,
          loadFontFace && fontPolicy?.kind !== 'host' ? async (request, retry) => {
            const bytes = (await loadFontFace(request, retry))?.bytes ?? null;
            return bytes && decodeWoff2FontFace(bytes).catch(() => null);
          } : undefined,
          fontPolicy?.kind === 'host' ? loadHostFontFace : undefined);
        finish(defaultFonts);
        creatingDefaultFonts = undefined;
        if (late) loadDefaultFonts();
      }).catch(() => {
        defaultFontImportRetryAt = Date.now() + (DEFAULT_FONT_RETRY_DELAYS_MS[defaultFontImportAttempts - 1] ?? Infinity);
        creatingDefaultFonts = undefined;
        finish();
      });
    });
    return creatingDefaultFonts.then((fonts) => fonts?.load(slideId) ?? []);
  }

  function loadDefaultFonts(slideIds?: readonly string[]): void {
    if (!requestedFonts || disposed) return;
    if (slideIds) {
      for (const id of slideIds) if (hasDefaultFonts(id)) fontSlides.add(id);
    } else if (hasDefaultFonts()) collectDeckFonts = true;
    if (!collectDeckFonts && !fontSlides.size) return;
    if (fontTimer !== undefined) return;
    fontTimer = setTimeout(() => {
      fontTimer = undefined;
      const slides = collectDeckFonts ? [undefined] : [...fontSlides];
      collectDeckFonts = false;
      fontSlides.clear();
      for (const slide of slides) {
        const loading = requestDefaultFonts(slide);
        if (loading instanceof Promise) void loading.catch(() => {});
      }
    }, 0);
  }

  /** Which slides may need other fonts after an undo or redo, and the one in view, whose font may be due for another try.
   *  None named asks for the whole deck in one question: when slides came, went or moved, and when the engine names every
   *  slide, as it does for a change to what they all share. */
  function historyFontSlides(receipt: PresentationHistoryReceipt | undefined): readonly string[] | undefined {
    if (!receipt || receipt.slideOrderChanged || receipt.changedSlideIds.length >= revisions.size) return undefined;
    return activeSlideId === null ? receipt.changedSlideIds : [...new Set([...receipt.changedSlideIds, activeSlideId])];
  }

  function clearMarks(): void {
    for (const key of Object.keys(storedMarks) as (keyof TextStyle)[]) delete storedMarks[key];
  }

  function closeTyping(): void {
    if (typing) presentation().addUndoBoundary();
    typing = undefined;
  }

  function cacheStories(content: Extract<PresentationCommandReadResult, { ok: true }>): void {
    let slides: NonNullable<typeof metadata>['slides'] | undefined;
    for (const slide of content.slides) {
      notes.set(slide.id, slide.notes ?? '');
      const index = slideIndices.get(slide.id);
      if (!metadata || index === undefined) continue;
      const row = (slides ?? metadata.slides)[index];
      if (row && (row.layoutPartPath !== slide.layoutPartPath || (row.hidden === true) !== (slide.hidden === true))) {
        slides ??= metadata.slides.slice();
        const next: typeof row = { ...row, layoutPartPath: slide.layoutPartPath, hidden: true };
        if (slide.hidden !== true) delete next.hidden;
        slides[index] = next;
      }
    }
    if (metadata && slides) metadata = { ...metadata, slides };
    const tables = new Map<string, NonNullable<PresentationCommandEditState['toolbar']['table']>>();
    const resize = new Map<string, boolean>();
    const snapshots = new Map<string, StorySnapshot>();
    const visit = (shapes: readonly ShapeSnapshot[], topLevel: boolean) => {
      for (const shape of shapes) {
        const graphic = shape.graphic as { type?: string; grid?: unknown[] } | null;
        for (const story of shape.textStories) {
          resize.set(story.id, graphic?.type !== 'table' && topLevel && canResizeShape(shape));
          snapshots.set(story.id, story);
        }
        if (graphic?.type === 'table' && Array.isArray(graphic.grid) && graphic.grid.length) {
          const columns = graphic.grid.length;
          (shape.textStories ?? []).forEach((story, index) => tables.set(story.id, {
            shapeId: shape.id, row: Math.floor(index / columns), column: index % columns,
          }));
        }
        visit(shape.children ?? [], false);
      }
    };
    for (const slide of content.slides) visit(slide.shapes ?? [], true);
    const sources = new Map(content.sources.map((source) => [source.storyId, source.paragraphs]));
    for (const story of content.stories) {
      const key = storyKey(story);
      const keys = slideStoryKeys.get(story.slideId) ?? new Set<string>();
      keys.add(key);
      slideStoryKeys.set(story.slideId, keys);
      stories.set(key, { text: story, snapshot: snapshots.get(story.storyId) ?? presentation().story(story.storyId), echoRanges: [],
        canResize: resize.get(story.storyId) ?? false,
        table: tables.get(story.storyId) ?? null,
        source: new Map((sources.get(story.storyId) ?? []).map((paragraph) => {
          const live = story.paragraphs.find((value) => value.paragraphId === paragraph.paragraphId)!;
          const text = story.text.slice(live.start, live.end);
          const [prefix, suffix] = commonEnds(paragraph.text, text);
          const fields = paragraph.fields.filter((field) => {
            const shift = field.end <= prefix ? 0
              : field.start >= paragraph.text.length - suffix ? text.length - paragraph.text.length : undefined;
            return shift !== undefined && live.fields.some((current) =>
              current.start === live.start + field.start + shift && current.end === live.start + field.end + shift &&
              current.fieldType === field.fieldType);
          });
          return [paragraph.paragraphId, { text: paragraph.text, fields,
            editable: paragraph.editable && live.editable && !initialUpdate }];
        })) });
    }
  }

  /** What `shownTexts` read right before the step at hand, for the pictures of that state. */
  let leaving: { slideId: string; texts: ReadonlyMap<string, LeftText> } | undefined;

  /** The texts of the slide that is shown, to be read before a change by others, an undo or a program. */
  function shownTexts(): typeof leaving {
    const context = presentationContexts.get(presentation()), slideId = activeSlideId, texts = new Map<string, LeftText>();
    if (!context || slideId === null || ![...frames.values()].some(({ left, tag }) => !left && tag.slideId === slideId)) return undefined;
    for (const key of slideStoryKeys.get(slideId) ?? []) {
      const text = stories.get(key)?.text;
      if (!text) continue;
      let units = storyUnits.get(text);
      if (units === undefined) {
        units = context.wasmCall(() => anchorUnits(context.doc, text.storyId));
        storyUnits.set(text, units);
      }
      if (units) texts.set(key, { units,
        mutations: [...storyMutations.get(key)?.values() ?? []].map(({ seq, start, deleted, inserted }) => ({ seq, start, deleted, inserted })) });
    }
    return { slideId, texts };
  }

  /** Where the two letters beside a place of an older picture stand now, and null for one that is gone. */
  function besidePlace({ units, mutations }: LeftText, place: number, seenSeq: number): [before: number | null, behind: number | null] {
    // A letter that the person took out themselves since is not among them: an undo brings it back as a new one.
    const letter = (index: number): number | null => {
      for (const { seq, start, deleted, inserted } of mutations) {
        if (seq <= seenSeq || index < start) continue;
        if (index < start + deleted) return null;
        index += inserted - deleted;
      }
      return index;
    };
    const context = presentationContexts.get(presentation()), places = [place > 0 ? letter(place - 1) : null, letter(place)];
    return context ? context.wasmCall(() => resolveUnits(context.doc, units, places)) as [number | null, number | null] : [null, null];
  }

  function refreshHistory(seq: number, receipt: PresentationHistoryReceipt, selectAppeared = false): string[] {
    const opened = presentation();
    const dirty = new Set(receipt.changedSlideIds);
    if (receipt.deckSizeChanged || receipt.slideOrderChanged) {
      const index = metadata!.slides.findIndex((slide) => slide.id === activeSlideId);
      const previous = new Map(metadata!.slides.map((slide) => [slide.id, slide.index]));
      metadata = presentationMetadata(opened);
      metadataVersion = opened.version();
      slideIndices.clear();
      const ids = new Set(metadata.slides.map((slide) => slide.id));
      for (const slide of metadata.slides) {
        slideIndices.set(slide.id, slide.index);
        if (receipt.deckSizeChanged || previous.get(slide.id) !== slide.index) dirty.add(slide.id);
        if (!revisions.has(slide.id)) revisions.set(slide.id, 0);
      }
      for (const id of previous.keys()) if (!ids.has(id)) dirty.add(id);
      for (const id of revisions.keys()) {
        if (!ids.has(id)) { revisions.delete(id); layouts.delete(id); }
      }
      if (activeSlideId === null || !ids.has(activeSlideId)) {
        activeSlideId = metadata.slides[Math.max(0, Math.min(index, metadata.slides.length - 1))]?.id ?? null;
      }
      const appeared = selectAppeared ? metadata.slides.find((slide) => !previous.has(slide.id)) : undefined;
      if (appeared) activeSlideId = appeared.id;
    }
    const content = opened.readCommandContent({ slideIds: [...dirty].filter((id) => revisions.has(id)) });
    if (!content.ok) throw new Error(`Presentation history read refused: ${content.failure.message}`);
    for (const id of dirty) {
      for (const key of slideStoryKeys.get(id) ?? []) stories.delete(key);
      slideStoryKeys.delete(id);
    }
    cacheStories(content);
    versions.clear();
    retainedBasis = undefined;
    mutations.clear();
    storyMutations.clear();
    selections.clear();
    for (const [key, frame] of [...frames].slice(0, -SEEN_FRAMES)) {
      if (dirty.has(frame.tag.slideId)) frames.delete(key);
    }
    // Only to the pictures of that state: one of another slide, or from before an earlier change, showed other letters.
    for (const frame of frames.values()) {
      if (leaving && frame.tag.slideId === leaving.slideId && frame.tag.coversThroughSeq >= historyThroughSeq) frame.left ??= leaving.texts;
    }
    historyThroughSeq = seq;
    objectTokens.clear();
    return [...dirty];
  }

  function objectToken(slideId: string, shape: ShapeSnapshot): string {
    const key = JSON.stringify([slideId, shape.id]);
    const signature = JSON.stringify([shape.sourceId, shape.kind, shape.textStories.map((story) => story.id)]);
    let retained = objectTokens.get(key);
    if (!retained || retained.signature !== signature) {
      retained = { signature, token: `${identity!.incarnation}:${++nextObjectToken}` };
      objectTokens.set(key, retained);
    }
    return retained.token;
  }

  function resolveSelectedObject(slideId: string, shapeId: string): {
    object: PresentationCommandObjectSelection;
    allowZeroAxis: boolean;
  } | null {
    const deck = slideSnapshot(slideId);
    const slide = deck.slides.find((slide) => slide.id === slideId);
    const shape = slide && findShape(slide.shapes, shapeId);
    const geometry = authoritativeGeometry(slideId);
    if (!shape || shape.id !== shapeId || !geometry) return null;
    const ids = new Set<string>();
    const artwork: string[] = [];
    function collect(shape: ShapeSnapshot): void {
      ids.add(shape.id);
      // A frame in a group is placed by the group, so only its drawn parts tell where it is.
      if (shape.kind === 'graphicFrame' && !slide!.shapes.includes(shape)) artwork.push(`${shape.id}:`);
      for (const child of shape.children) collect(child);
    }
    collect(shape);
    const rectangles = geometry.hits.filter(({ primitive: { shapeId } }) => shapeId &&
      (ids.has(shapeId) || artwork.some((prefix) => shapeId.startsWith(prefix))))
      .map((entry) => transformedRect(entry.transforms, { x: entry.primitive.x, y: entry.primitive.y,
        width: entry.primitive.w, height: entry.primitive.h }));
    const rect = effectiveShapeRect(shape);
    const listSize = geometry.size;
    if (!listSize) return null;
    const units = { x: deck.widthEmu / listSize.width, y: deck.heightEmu / listSize.height };
    if (![units.x, units.y].every((value) => Number.isFinite(value) && value > 0)) return null;
    let bounds: ShapeRect | null = null;
    if (rectangles.length) {
      const x = Math.min(...rectangles.map((rect) => rect.x));
      const y = Math.min(...rectangles.map((rect) => rect.y));
      bounds = { x, y, width: Math.max(...rectangles.map((rect) => rect.x + rect.width)) - x,
        height: Math.max(...rectangles.map((rect) => rect.y + rect.height)) - y };
    } else if (rect) bounds = { x: rect.x / units.x, y: rect.y / units.y,
      width: rect.width / units.x, height: rect.height / units.y };
    if (!bounds) return null;
    const story = shape.textStories[0];
    return {
      object: { kind: 'object', slideId, shapeId, storyId: story?.id ?? '',
        anchor: 0, focus: 0, affinity: 'downstream', token: objectToken(slideId, shape), bounds, rect,
        canMove: slide!.shapes.includes(shape) && canMoveShape(shape),
        canResize: slide!.shapes.includes(shape) && shape.id !== artworkFrame && canResizeShape(shape),
        aspectRatioLocked: shape.aspectRatioLocked ?? false, units },
      allowZeroAxis: isConnectorGeometry(shape.geometry),
    };
  }

  function selectedObject(slideId: string, shapeId: string): PresentationCommandObjectSelection | null {
    return resolveSelectedObject(slideId, shapeId)?.object ?? null;
  }

  function objectStory(object: PresentationCommandObjectSelection): PresentationCommandSelection | null {
    const story = stories.get(storyKey(object))?.text;
    return story ? { slideId: object.slideId, shapeId: object.shapeId, storyId: object.storyId,
      kind: 'shape', anchor: 0, focus: story.text.length, affinity: 'downstream' } : null;
  }

  function objectFrame(tag: PresentationCommandFrameTag): boolean {
    return Boolean(tag && tag.slideId === activeSlideId && tag.incarnation === identity!.incarnation &&
      tag.documentEpoch === documentEpoch && tag.slideRevision === revisions.get(tag.slideId) &&
      tag.coversThroughSeq <= throughSeq && tag.coversThroughSeq >= historyThroughSeq && frames.has(frameKey(tag)));
  }

  function resolveTransformTarget(value: PresentationCommandObjectTarget): {
    object: PresentationCommandObjectSelection;
    allowZeroAxis: boolean;
  } | null {
    if (!value || typeof value.slideId !== 'string' || typeof value.shapeId !== 'string' ||
      typeof value.token !== 'string') return null;
    const resolved = resolveSelectedObject(value.slideId, value.shapeId);
    return resolved && resolved.object.token === value.token && objectSelection?.token === value.token &&
      objectSelection.slideId === value.slideId && objectSelection.shapeId === value.shapeId ? resolved : null;
  }

  function transformTarget(value: PresentationCommandObjectTarget): PresentationCommandObjectSelection | null {
    return resolveTransformTarget(value)?.object ?? null;
  }

  function marksAt(at: PresentationCommandSelection): TextStyle {
    return selection && storyKey(selection) === storyKey(at) && selection.anchor === at.anchor &&
      selection.focus === at.focus && selection.affinity === at.affinity && selection.kind === at.kind ? storedMarks : {};
  }

  function retainVersions(): void {
    projection.retain([...versions.keys(), ...[...frames.values()].map((entry) => entry.version),
      ...(retainedBasis ? [retainedBasis.version] : []), version]);
    for (const seq of sharedReasons.keys()) {
      if (!outcomes.has(seq)) sharedReasons.delete(seq);
    }
  }

  function sharedAck(result: TransferResult<PresentationCommandAck>): TransferResult<PresentationSharedAck> {
    const value = projection.ack(result.value, retainedBasis?.version);
    const faces = (result.value as DefaultFontPayload).defaultFonts;
    if (faces?.length) Object.assign(value, { defaultFonts: faces });
    value.outcomes = value.outcomes.map((outcome) => outcome.reason === 'stale-basis' && sharedReasons.has(outcome.seq)
      ? { ...outcome, reason: sharedReasons.get(outcome.seq) } : outcome);
    return transferable(value, result.transfer);
  }

  function frameKey(value: PresentationCommandFrameTag): string {
    return JSON.stringify([value.slideId, value.slideRevision, value.coversThroughSeq,
      value.documentEpoch, value.incarnation]);
  }

  /** How the engine stopped while nobody waited: whoever asks next hears of it. */
  let stopped: unknown;

  function presentation(): PresentationHandle {
    if (failedSeq !== undefined) throw new CommandOutcomeUnknown(failedSeq, 'Presentation command session has failed');
    if (disposed) throw new Error('Presentation command session is disposed');
    if (!handle || !identity || !metadata) throw new Error('Presentation command session is not open');
    if (stopped) throw stopped;
    return handle;
  }

  /** The deck with at least this slide, when it shows it; new pictures may come without their data. */
  function slideSnapshot(slideId: string): DeckSnapshot {
    const opened = presentation(), context = presentationContexts.get(opened);
    return context ? context.wasmCall(() => readSlide(context.doc, slideId)) : opened.snapshot();
  }

  /** Applies in one step what a session before took in update by update. False when that is refused. */
  function applyJournal(opened: PresentationHandle, updates: readonly Uint8Array[]): boolean {
    try { presentationApplyUpdates(opened, updates); return true; } catch (error) {
      if (isEngineTrap(error)) throw error;
      return false;
    }
  }

  function change(): WireChange {
    const opened = presentation(), context = presentationContexts.get(opened);
    const parts = partialChanges && context ? context.wasmCall(() => publishChange(context.doc)) : undefined;
    return { ...identity!, throughSeq, version,
      ...(wholeChanges || !parts ? { snapshot: opened.snapshot() } : { parts }) };
  }

  function matches(value: PresentationCommandIdentity): boolean {
    return value?.session === identity?.session && value?.incarnation === identity?.incarnation;
  }

  function fence(value: PresentationCommandFence): void {
    presentation();
    if (!matches(value) || !Number.isSafeInteger(value.seq) || value.seq < 0 || value.seq > throughSeq) {
      throw new Error('Presentation command fence differs');
    }
  }

  function anchor(value: PresentationCommandSelection): AnchoredSelection {
    const opened = presentation();
    return { selection: { ...value }, anchor: opened.anchorCaret(value.storyId, value.anchor),
      focus: opened.anchorCaret(value.storyId, value.focus) };
  }

  /**
   * Keeps the present selection, which is where `was` stands now: a range by its own letters, without what others have put beside them
   * since it was chosen. Once others have taken them all out, it is a caret like any other that is `spent`.
   */
  function keep(value: PresentationCommandSelection, was: AnchoredSelection | null): AnchoredSelection {
    const kept = anchor(value), context = presentationContexts.get(presentation());
    if (value.kind !== undefined || !context) return kept;
    if (value.anchor === value.focus) return was?.letters || was?.spent ? { ...kept, spent: true } : kept;
    const [index, to] = was?.beside && chosenLeft(was) || [Math.min(value.anchor, value.focus), Math.max(value.anchor, value.focus)];
    const letters = context.wasmCall(() => anchorRange(context.doc, value.storyId, index, to, was?.letters?.seen));
    return was?.letters ? { ...was, selection: kept.selection, letters } : { ...kept, letters };
  }

  /** Where the chosen letters themselves stand, and null once none is left. */
  function chosenLeft({ letters }: AnchoredSelection): [from: number, to: number] | null {
    const context = presentationContexts.get(presentation());
    const range = letters && context ? context.wasmCall(() => resolveRange(context.doc, letters)) : null;
    return range && range[0] < range[1] ? range : null;
  }

  /** The earlier choices whose letters all stand in this stretch of a story. Since the last change of a text a choice stands where it was made. */
  function choicesWithin(at: PresentationCommandSelection, start: number, end: number): number[] {
    const changed = Math.max(historyThroughSeq, typedSeq);
    return [...selections].flatMap(([seq, value]) => {
      if (!value?.letters || storyKey(value.selection) !== storyKey(at)) return [];
      const { anchor, focus } = value.selection, left = seq < changed || value.beside ? chosenLeft(value) : [Math.min(anchor, focus), Math.max(anchor, focus)];
      return left && left[0]! >= start && left[1]! <= end ? [seq] : [];
    });
  }

  function resolve(value: AnchoredSelection): PresentationCommandSelection | null {
    const opened = presentation(), context = presentationContexts.get(opened), { letters } = value;
    let anchor = opened.resolveCaretAnchor(value.anchor), focus = opened.resolveCaretAnchor(value.focus);
    if (anchor === null || focus === null) return null;
    if (letters && context) {
      const within = [Math.min(anchor, focus), Math.max(anchor, focus)] as const;
      const range = context.wasmCall(() => resolveRange(context.doc, letters, within));
      if (!range) return null;
      if (range[0] === range[1] || value.beside && !chosenLeft(value)) anchor = focus;
      else [anchor, focus] = value.selection.anchor < value.selection.focus ? range : [range[1], range[0]];
    }
    const result = { ...value.selection, anchor, focus };
    if (anchor !== value.selection.anchor || focus !== value.selection.focus) delete result.goalX;
    return result;
  }

  function target(value: PresentationCommandSelection): PptxStoryText | undefined {
    if (!value || typeof value.slideId !== 'string' ||
      typeof value.shapeId !== 'string' || typeof value.storyId !== 'string') return undefined;
    const story = stories.get(storyKey(value))?.text;
    return story && liveStory(value.storyId) ? story : undefined;
  }

  function liveStory(storyId: string): boolean {
    const opened = presentation();
    try { return opened.resolveCaretAnchor(opened.anchorCaret(storyId, 0)) !== null; }
    catch (error) {
      if (isEngineTrap(error)) throw error;
      return false;
    }
  }

  function refreshStory(value: PresentationCommandSelection, start: number, end: number): void {
    const cached = stories.get(storyKey(value))!;
    for (const paragraph of cached.text.paragraphs) {
      const source = cached.source.get(paragraph.paragraphId);
      if (source) source.fields = source.fields.filter((_, index) => {
        const field = paragraph.fields[index]!;
        return field.end <= start || field.start >= end;
      });
    }
    const snapshot = presentationStoryFormatting(presentation(), value);
    let text = '';
    const paragraphs = snapshot.paragraphs.map((paragraph, index) => {
      if (index > 0) text += '\n';
      const start = text.length;
      const live = paragraph.runs.map((run) => run.text).join('');
      text += live;
      const source = cached.source.get(paragraph.id);
      const fields: PptxTextField[] = [];
      let editable = source?.editable ?? true;
      if (source && source.fields.length > 0) {
        const [prefix, suffix] = commonEnds(source.text, live);
        for (const field of source.fields) {
          const shift = field.end <= prefix ? 0
            : field.start >= source.text.length - suffix ? live.length - source.text.length : undefined;
          if (shift === undefined) {
            editable = false;
            fields.length = 0;
            break;
          }
          fields.push({ ...field, start: start + field.start + shift, end: start + field.end + shift });
        }
      }
      const lineBreaks: number[] = [];
      for (let offset = start; offset < text.length; offset += 1) {
        if (text[offset] === '\n') lineBreaks.push(offset);
      }
      return { paragraphId: paragraph.id, start, end: text.length, lineBreaks, fields, editable };
    });
    if (text.length + 1 !== snapshot.length) throw new Error('Story text projection differs');
    const inserted = text.length - cached.text.text.length + end - start;
    if (start !== end) cached.echoRanges = [];
    else cached.echoRanges = cached.echoRanges.map((range) => ({
      start: range.start >= start ? range.start + inserted : range.start,
      end: range.end >= start ? range.end + inserted : range.end,
    }));
    if (inserted > 0) {
      cached.echoRanges.push({ start, end: start + inserted });
      cached.echoRanges.sort((a, b) => a.start - b.start);
      cached.echoRanges = cached.echoRanges.reduce<typeof cached.echoRanges>((ranges, range) => {
        const last = ranges[ranges.length - 1];
        if (last && last.end >= range.start) last.end = Math.max(last.end, range.end);
        else ranges.push({ ...range });
        return ranges;
      }, []);
    }
    cached.snapshot = cached.formatting = snapshot;
    cached.text = { ...cached.text, text, paragraphs };
  }

  /** Asks, once nobody waits, for what the first key in a text of the shown slide needs. */
  function prepareShownTexts(): void {
    setTimeout(() => {
      if (disposed || readOnly || activeSlideId === null) return;
      for (const key of [...slideStoryKeys.get(activeSlideId) ?? []].slice(0, 8)) {
        const story = stories.get(key)!;
        try {
          story.formatting ??= presentationStoryFormatting(presentation(), story.text);
        } catch (error) {
          if (isEngineTrap(error)) stopped = error;
          return;
        }
      }
    });
  }

  function formattingAt(at: PresentationCommandSelection): FormattingProjection {
    const cached = stories.get(storyKey(at))!;
    const story = cached.formatting ??= presentationStoryFormatting(presentation(), at);
    const marks = marksAt(at);
    // Boxes inserted here type at their draft style, not the inherited cascade of their empty paragraphs.
    const draft = draftStyles.get(storyKey(at));
    const previous = cached.toolbar;
    if (previous?.story === story && previous.selection.anchor === at.anchor && previous.selection.focus === at.focus &&
      previous.selection.affinity === at.affinity && previous.selection.kind === at.kind &&
      Object.keys(previous.marks).length === Object.keys(marks).length &&
      (Object.keys(marks) as (keyof TextStyle)[]).every((key) => previous.marks[key] === marks[key])) return previous.result;
    const start = at.kind === 'shape' ? 0 : Math.min(at.anchor, at.focus);
    const end = at.kind === 'shape' ? story.length : Math.max(at.anchor, at.focus);
    let offset = 0;
    let caretStyle: TextStyleSnapshot | undefined;
    let precedingStyle: TextStyleSnapshot | undefined;
    let firstStyle: TextStyleSnapshot | undefined;
    const styles: TextStyleSnapshot[] = [];
    const emptyStyles: TextStyleSnapshot[] = [];
    const alignments = new Set<string | null>();
    for (const paragraph of story.paragraphs) {
      const paragraphStart = offset;
      for (const run of paragraph.runs) {
        if (draft && run.text.length === 0) continue;
        const runEnd = offset + run.text.length;
        const style: TextStyleSnapshot = { ...run.style,
          bold: run.style.bold ?? DEFAULT_EDITOR_TEXT_STYLE.bold,
          italic: run.style.italic ?? DEFAULT_EDITOR_TEXT_STYLE.italic,
          underline: run.style.underline ?? 'none',
          ...(run.style.strike ?? DEFAULT_EDITOR_TEXT_STYLE.strike) === undefined
            ? {} : { strike: run.style.strike ?? DEFAULT_EDITOR_TEXT_STYLE.strike },
          fontFamily: run.style.fontFamily ?? DEFAULT_EDITOR_TEXT_STYLE.fontFamily,
          fontSizePt: normalizeFontSize(run.style.fontSizePt ?? DEFAULT_EDITOR_TEXT_STYLE.fontSizePt),
          color: run.style.color ?? DEFAULT_EDITOR_TEXT_STYLE.color };
        firstStyle ??= style;
        if (start >= offset && start < runEnd || start === offset && runEnd === offset) caretStyle ??= style;
        if (runEnd <= start && runEnd > offset) precedingStyle = style;
        if (runEnd > offset && start < runEnd && end > offset) styles.push(style);
        if (runEnd === offset && start <= offset && end > offset) emptyStyles.push(style);
        offset = runEnd;
      }
      if (start === end ? start >= paragraphStart && start <= offset
        : start <= offset && end > paragraphStart) alignments.add(paragraph.alignment ?? 'l');
      offset += 1;
    }
    styles.push(...emptyStyles);
    if (draft && styles.length === 0) styles.push(draft);
    let formatting: TextStyleSnapshot = { ...DEFAULT_EDITOR_TEXT_STYLE };
    if (start === end && at.kind !== 'shape') {
      formatting = { ...formatting, ...(caretStyle ?? precedingStyle ??
        (draft ? firstStyle ?? draft : story.paragraphs[0]?.runs[0]?.style)), ...marks };
      if (formatting.fontSizePt !== null && formatting.fontSizePt !== undefined) {
        formatting.fontSizePt = normalizeFontSize(formatting.fontSizePt);
      }
    } else if (styles.length > 0) {
      formatting = { ...styles[0]! };
      const keys = new Set(styles.flatMap((style) => Object.keys(style))) as Set<keyof TextStyleSnapshot>;
      for (const key of keys) {
        if (styles.some((style) => key === 'strike'
          ? (style.strike ?? 'noStrike') !== (styles[0]!.strike ?? 'noStrike')
          : style[key] !== styles[0]![key])) formatting[key] = null;
      }
    }
    const value = alignments.size === 1 ? [...alignments][0] : null;
    const result: FormattingProjection = { formatting,
      alignment: value === 'l' || value === 'ctr' || value === 'r' || value === 'just' ? value : null };
    cached.toolbar = { story, selection: { ...at }, marks: { ...marks }, result };
    return result;
  }

  function editState(): PresentationCommandEditState {
    const opened = presentation();
    const { formatting, alignment } = selection ? formattingAt(selection) : { formatting: null, alignment: null };
    let echoRun: 'before' | 'after' | null = null;
    if (selection && selection.kind !== 'shape') {
      const cached = stories.get(storyKey(selection))!;
      const neighbour = insertionEchoRun(cached.formatting ??= presentationStoryFormatting(opened, selection),
        selection.anchor, selection.focus, storedMarks);
      if (!readOnly && neighbour && cached.echoRanges.some((range) => range.start <= neighbour.start && range.end >= neighbour.end)
        && cached.text.paragraphs.some((paragraph) => paragraph.paragraphId === neighbour.paragraphId
          && paragraph.editable && paragraph.fields.length === 0)) echoRun = neighbour.neighbour;
    }
    const slide = objectSelection ? slideSnapshot(objectSelection.slideId).slides.find((slide) => slide.id === objectSelection!.slideId) : null;
    const shape = slide && slide.shapes.find((shape) => shape.id === objectSelection!.shapeId);
    const color = (value: string | null | undefined) => value && /^[#]?[0-9a-f]{6}$/i.test(value) ? `#${value.replace(/^#/, '')}` : null;
    lastEditState = { readOnly, ...(opened.isProposalsAvailable() ? { proposals: opened.listProposals() } : {}), notes: activeSlideId ? { slideId: activeSlideId, text: notes.get(activeSlideId) ?? '' } : null,
      object: shape && slide ? { formattable: shape.kind === 'shape', geometry: shape.geometry ?? null,
        fill: shape.fill?.type === 'none' ? null : color(shape.resolvedFillColor), stroke: color(shape.resolvedOutlineColor),
        strokeWidth: shape.resolvedOutlineColor ? (shape.outline?.width ?? 12700) / 12700 : null,
        adjustments: shape.adjustValues, order: { index: slide.shapes.findIndex((value) => value.id === shape.id), count: slide.shapes.length } } : null, canUndo: opened.canUndo(), canRedo: opened.canRedo(),
      toolbar: { target: selection ? { slideId: selection.slideId, shapeId: selection.shapeId,
        storyId: selection.storyId } : null,
      textContext: selection ? selection.kind === 'shape' ? 'shape'
        : selection.anchor === selection.focus ? 'caret' : 'range' : null,
      storedMarks: Object.fromEntries(Object.entries(storedMarks).filter(([, value]) => value !== undefined)), formatting, alignment,
      hyperlink: null, table: selection && selection.kind !== 'shape' ? stories.get(storyKey(selection))?.table ?? null : null,
      canEditText: selection !== null && !readOnly, echoRun } };
    return lastEditState;
  }

  function refreshMetadata(): ReturnType<typeof presentationMetadata> {
    metadata = presentationMetadata(handle!);
    metadataVersion = handle!.version();
    slideIndices.clear();
    for (const [index, slide] of metadata.slides.entries()) slideIndices.set(slide.id, index);
    return metadata;
  }

  function refreshTopology(): void {
    if (presentation().version() !== metadataVersion) refreshMetadata();
  }

  function withDefaultPaintFonts(list: SlideDisplayList): SlideDisplayList {
    if (!defaultPaintFamilies.size) return list;
    const visit = (primitives: readonly SlidePrimitive[]) => {
      for (const primitive of primitives) {
        if (primitive.kind === 'table' || primitive.kind === 'chart') visit(primitive.primitives);
        if (primitive.kind !== 'textBox') continue;
        for (const line of primitive.lines) {
          for (const run of line.runs) {
            const paintFontFamily = defaultPaintFamilies.get(run.fontId)?.get(run.fontFamily.trim().toLowerCase());
            if (paintFontFamily !== undefined) Object.assign(run, { paintFontFamily });
          }
        }
      }
    };
    visit(list.primitives);
    return list;
  }

  function frame(slideId: string, retain = true, extracted?: Map<string, Uint8Array>): TransferResult<PresentationCommandFrame> {
    const opened = presentation();
    refreshTopology();
    const slideIndex = slideIndices.get(slideId);
    if (slideIndex === undefined) throw new RangeError('Slide is not in the command session');
    const revision = revisions.get(slideId)!;
    const cached = layouts.get(slideId);
    const layout = cached?.revision === revision && cached.slideIndex === slideIndex ? cached : undefined;
    let geometry = layout?.geometry;
    const result = buildCommandFrame(opened, { slideId, slideIndex,
      slideRevision: revision, coversThroughSeq: throughSeq,
      documentEpoch, incarnation: identity!.incarnation, version, epoch: ++frameEpoch }, sentMedia,
    layout ? undefined : (list) => {
      withDefaultPaintFonts(list);
      geometry = indexHitGeometry(list);
      layouts.set(slideId, { slideIndex, revision, list, geometry });
    }, layout?.list, metafiles, pendingMetafiles, extracted);
    if (pendingMetafiles.size && !metafiles.ready()) idleMetafiles();
    if (!geometry || !retain) return result;
    const { slideId: id, slideRevision, coversThroughSeq, documentEpoch: epoch, incarnation } = result.value;
    const key = frameKey(result.value);
    frames.delete(key);
    frames.set(key, { tag: { slideId: id, slideRevision, coversThroughSeq, documentEpoch: epoch, incarnation },
      geometry, version });
    while (frames.size > 257) frames.delete(frames.keys().next().value!);
    return result;
  }

  function renderSlide(slideId: string): WorkerSlideRender | undefined {
    if (!identity) return undefined;
    let opened: PresentationHandle;
    try { opened = presentation(); refreshTopology(); } catch { return undefined; }
    const slideIndex = slideIndices.get(slideId);
    const revision = revisions.get(slideId);
    if (slideIndex === undefined || revision === undefined) return undefined;
    const cached = layouts.get(slideId);
    let list = cached?.revision === revision && cached.slideIndex === slideIndex ? cached.list : undefined;
    if (!list) {
      list = withDefaultPaintFonts(parseCommandDisplayList(opened, slideIndex));
      layouts.set(slideId, { slideIndex, revision, list, geometry: indexHitGeometry(list) });
    }
    return { slideId, version, displayList: list, mediaBytes(assetId) {
      const pending = new Set<string>();
      const bytes = commandFrameMediaBytes(opened, assetId, metafiles, pending);
      if (pending.size) throw new Error('Slide media is not converted yet');
      return bytes;
    } };
  }

  async function proposalFrame(diff: ProposalDiffSlide): Promise<TransferResult<ProposalDiffSlide>> {
    withDefaultPaintFonts(diff.frame);
    const pending = new Set<string>();
    const sent = new Set<string>();
    let media = commandFrameMedia(presentation(), diff.frame, sent, metafiles, pending);
    if (pending.size) {
      await loadMetafiles().catch(() => {});
      media = commandFrameMedia(presentation(), diff.frame, sent, metafiles);
    }
    return transferable({ ...diff, media }, media.map(({ bytes }) => bytes));
  }

  function authoritativeGeometry(slideId: string): CommandHitGeometryIndex | undefined {
    let geometry = [...frames.values()].find((entry) => entry.tag.slideId === slideId &&
      entry.tag.coversThroughSeq === throughSeq && entry.tag.slideRevision === revisions.get(slideId))?.geometry;
    if (!geometry) {
      refreshTopology();
      const slideIndex = slideIndices.get(slideId);
      if (slideIndex === undefined) return undefined;
      frame(slideId);
      geometry = layouts.get(slideId)?.geometry;
    }
    return geometry;
  }

  function ack(
    commandOutcomes: PresentationCommandOutcome[] = [], dirtySlideIds: string[] = [], history = false, creation?: ShapeReceipt, editResult?: PptxEditResult, fontId?: number
  ): TransferResult<PresentationCommandAck> {
    if (objectSelection) {
      const object = selectedObject(objectSelection.slideId, objectSelection.shapeId);
      objectSelection = object?.token === objectSelection.token ? object : null;
      selection = objectSelection ? objectStory(objectSelection) : null;
    }
    const edit = editState();
    refreshTopology();
    const extracted = options.onActiveFrame && (options.activeFrameWanted?.() ?? true) ? new Map<string, Uint8Array>() : undefined;
    const result = activeSlideId === null || !slideIndices.has(activeSlideId) ? null : frame(activeSlideId, true, extracted);
    if (result && extracted) {
      const opened = presentation();
      options.onActiveFrame!({ slideId: result.value.slideId, frameEpoch: result.value.epoch,
        displayList: layouts.get(result.value.slideId)!.list,
        mediaBytes(assetId) {
          const bytes = extracted.get(assetId);
          extracted.delete(assetId);
          return bytes ?? commandFrameMediaBytes(opened, assetId, metafiles);
        } });
    }
    retainVersions();
    const updates = pendingUpdates.splice(0);
    const reply = transferable<PresentationCommandAck>({ ...identity!, epoch: documentEpoch, throughSeq, version,
      ...(updates.length ? { updates } : {}),
      ...(observeChanges && commandOutcomes.some((outcome) => outcome.committed)
        ? { change: change() as PresentationCommandAck['change'] } : {}),
      selection: objectSelection ?? (selection
        ? { ...selection, canResize: stories.get(storyKey(selection))?.canResize ?? false } : null),
      editState: edit, outcomes: commandOutcomes,
      dirtySlideIds, activeSlideId, historyThroughSeq, ...slicedFonts?.ack(),
      ...(creation ? { creation } : {}), ...(editResult ? { editResult } : {}), ...(fontId !== undefined ? { fontId } : {}),
      ...(history ? { slides: metadata!.slides, size: metadata!.size } : {}),
      frame: result?.value ?? null }, [...(result?.transfer ?? []), ...updates.map((update) => update.bytes)]);
    for (const { assetId } of reply.value.frame?.media ?? []) sentMedia.add(assetId);
    return reply;
  }

  function admit(command: PresentationCommandEnvelope): Admission | PresentationCommandRefusalReason {
    named = null;
    const remote = command.kind === 'collabPipe' || command.kind === 'applyRemoteUpdate';
    if (!command.basis || command.basis.epoch !== documentEpoch ||
      !remote && (typeof command.basis.version !== 'string' || command.basis.version.length === 0)) return 'stale-basis';
    const payload = command.payload;
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) return 'invalid-payload';
    if (command.kind !== 'activateSlide' && (!Number.isFinite(command.payload.inputTime) ||
      typeof command.payload.undoGroup !== 'string' || command.payload.undoGroup.length === 0)) return 'invalid-payload';
    const admission = PRESENTATION_COMMAND_ADMISSION[command.kind];
    if (!admission) return 'invalid-payload';
    if (command.afterSeq !== undefined && (!Number.isSafeInteger(command.afterSeq) ||
      command.afterSeq < 1 || command.afterSeq >= command.seq)) return 'invalid-payload';
    if (command.kind === 'selectAtPoint') {
      const { frame: tag, x, y, extend, granularity, drag } = command.payload;
      if (!tag || typeof tag !== 'object' || Array.isArray(tag) ||
        typeof tag.slideId !== 'string' || tag.slideId.length === 0 ||
        typeof tag.incarnation !== 'string' || tag.incarnation.length === 0 ||
        !Number.isSafeInteger(tag.slideRevision) || tag.slideRevision < 0 ||
        !Number.isSafeInteger(tag.coversThroughSeq) || tag.coversThroughSeq < 0 ||
        !Number.isSafeInteger(tag.documentEpoch) || tag.documentEpoch < 1 ||
        !Number.isFinite(x) || !Number.isFinite(y) || typeof extend !== 'boolean' ||
        granularity !== undefined && !['character', 'word', 'paragraph'].includes(granularity) ||
        drag !== undefined && typeof drag !== 'boolean') return 'invalid-payload';
    }
    const reference = 'at' in payload ? payload.at : undefined;
    if ('at' in payload && (!reference || typeof reference !== 'object' || Array.isArray(reference) ||
      reference.source !== 'confirmed' && reference.source !== 'afterSeq')) return 'invalid-payload';
    if (reference?.source === 'confirmed') {
      const at = reference.selection;
      if (!at || typeof at !== 'object' || Array.isArray(at) || typeof at.slideId !== 'string' ||
        typeof at.shapeId !== 'string' || typeof at.storyId !== 'string' ||
        typeof at.anchor !== 'number' || typeof at.focus !== 'number' ||
        at.affinity !== 'upstream' && at.affinity !== 'downstream') return 'invalid-payload';
      if (!Number.isSafeInteger(at.anchor) || !Number.isSafeInteger(at.focus) ||
        at.anchor < 0 || at.focus < 0) return 'invalid-offset';
    }
    if (reference?.source === 'afterSeq' && (!Number.isSafeInteger(reference.seq) || reference.seq < 1)) return 'invalid-payload';
    if (reference?.source === 'afterSeq' ? command.afterSeq !== reference.seq
      : command.afterSeq !== undefined) return 'invalid-payload';
    if (command.kind === 'collabPipe') {
      return pipe && validPipePayload(command.payload, DEFAULT_MAX_FRAME_BYTES, {
        validCursor: validPresenceCursor, optionKeys: PIPE_OPTION_KEYS,
      }) ? { kind: 'remote', pipe: command.payload } : 'invalid-payload';
    }
    if (command.kind === 'applyRemoteUpdate') {
      const bytes: readonly unknown[] = Array.isArray(command.payload.bytes) ? command.payload.bytes : [command.payload.bytes];
      let total = 0;
      for (const update of bytes) {
        if (!(update instanceof ArrayBuffer) || update.byteLength === 0) return 'invalid-payload';
        total += update.byteLength;
      }
      return bytes.length > 0 && total <= 16 * 1024 * 1024 ? { kind: 'remote', bytes: bytes as ArrayBuffer[],
        journal: (command.payload as { journal?: boolean }).journal === true } : 'invalid-payload';
    }
    if (command.afterSeq !== undefined) {
      if (!outcomes.has(command.afterSeq)) return 'stale-basis';
      const dependency = outcomes.get(command.afterSeq)!;
      if (dependency.status === 'refused' || dependency.status === 'cancelled') return 'dependency-refused';
    }
    if (readOnly && admission === 'local-write') return 'read-only';
    const retainedSeq = retainedBasis && command.basis.version === retainedBasis.version
      ? retainedBasis.seq : versions.get(command.basis.version);
    const predecessorRelative = reference?.source === 'afterSeq' &&
      (command.kind !== 'setSelection' || command.payload.selection === null);
    const basisSeq = retainedSeq ?? (predecessorRelative || command.kind === 'selectAtPoint' ? throughSeq : undefined);
    if (basisSeq === undefined) return 'stale-basis';
    if (command.kind === 'activateSlide') {
      refreshMetadata();
      const { slideId } = command.payload;
      return typeof slideId === 'string' && revisions.has(slideId) && slideIndices.has(slideId)
        ? { kind: 'activation', slideId } : 'bad-target';
    }
    if (command.kind === 'setChangeObserver') return typeof command.payload.enabled === 'boolean' ? { kind: 'observer', enabled: command.payload.enabled } : 'invalid-payload';
    if (command.kind === 'invoke') {
      if (composition) return 'invalid-composition';
      if (command.basis.version !== version) return 'stale-basis';
      const run = prepareCommandOperation(presentation(), command.payload);
      return run ? { kind: 'invoke', run, method: command.payload.method } : 'invalid-payload';
    }
    if (command.kind === 'applyEdits') {
      if (composition) return 'invalid-composition';
      try { presentation().validateEdits(command.payload.request); }
      catch { return 'invalid-payload'; }
      return { kind: 'batch', request: command.payload.request };
    }
    if (command.kind === 'registerFont') {
      const { font, fallback } = command.payload;
      if (!font || !validText(font.family) || !/[^\s\u0085]/u.test(font.family) || !(font.bytes instanceof ArrayBuffer) ||
        font.bytes.byteLength === 0 || font.bytes.byteLength > MAX_FONT_BYTES ||
        font.bold !== undefined && typeof font.bold !== 'boolean' || font.italic !== undefined && typeof font.italic !== 'boolean' ||
        fallback !== undefined && typeof fallback !== 'boolean') return 'invalid-payload';
      return { kind: 'font', font, fallback: fallback ?? false };
    }
    if (command.kind === 'insertSlide') {
      if (composition) return 'invalid-composition';
      if (command.basis.version !== version || presentation().version() !== version) return 'stale-basis';
      const { index, layoutPartPath } = command.payload;
      const current = refreshMetadata();
      if (!Number.isSafeInteger(index) || index < 0 || index > current.slides.length) return 'invalid-payload';
      if (layoutPartPath !== undefined) {
        if (typeof layoutPartPath !== 'string') return 'invalid-payload';
        const known = current.layouts
          ? current.layouts.some((layout) => layout.partPath === layoutPartPath)
          : presentation().snapshot().slides.some((slide) => slide.layoutPartPath === layoutPartPath);
        if (!known) return 'invalid-payload';
      }
      return { kind: 'insertSlide', index, layoutPartPath };
    }
    if (command.kind === 'insertTextBox' || command.kind === 'insertShape' || command.kind === 'insertPicture') {
      if (composition) return 'invalid-composition';
      const { slideId } = command.payload;
      if (typeof slideId !== 'string' || !slideIndices.has(slideId) || slideId !== activeSlideId) return 'bad-target';
      if (command.basis.version !== version || presentation().version() !== version) return 'stale-basis';
      const draft = command.kind === 'insertPicture' ? command.payload : command.payload.draft;
      if (!draft || !validText(draft.name) || !validShapeRectBase(draft.rect)) return 'invalid-payload';
      if (command.kind === 'insertTextBox') {
        const textDraft = command.payload.draft;
        if (!validText(textDraft.text) || !validStyle(textDraft.style) || !validTextAnchor(textDraft.textAnchor)) {
          return 'invalid-payload';
        }
        if (textDraft.autofit != null && textDraft.autofit !== 'normal' && textDraft.autofit !== 'none') {
          return 'invalid-payload';
        }
        const insets = textDraft.textInsets;
        if (insets != null) {
          if (typeof insets !== 'object' || Array.isArray(insets)) return 'invalid-payload';
          const prototype = Object.getPrototypeOf(insets);
          if (prototype !== Object.prototype && prototype !== null) return 'invalid-payload';
          for (const [side, value] of Object.entries(insets)) {
            if (side !== 'left' && side !== 'top' && side !== 'right' && side !== 'bottom') {
              return 'invalid-payload';
            }
            if (value != null && (!Number.isSafeInteger(value) || value < 0 || value > 2_147_483_647)) {
              return 'invalid-payload';
            }
          }
        }
        return { kind: 'insertion', slideId, draft: textDraft };
      }
      if (command.kind === 'insertShape') {
        const draft = command.payload.draft;
        if (!['rect', 'roundRect', 'ellipse', 'triangle', 'rtTriangle', 'diamond', 'parallelogram', 'trapezoid',
          'pentagon', 'hexagon', 'octagon', 'star5', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'chevron'].includes(draft.geometry) ||
          draft.fill !== undefined && draft.fill !== null && !/^#[0-9a-f]{6}$/i.test(draft.fill)) return 'invalid-payload';
        const { text, style, textAnchor } = draft;
        if (text == null ? style != null || textAnchor != null
          : !validText(text) || style != null && !validStyle(style) || !validTextAnchor(textAnchor)) return 'invalid-payload';
        return { kind: 'insertion', slideId, draft };
      }
      const { bytes, contentType } = command.payload;
      if (!(bytes instanceof ArrayBuffer) || bytes.byteLength === 0 || bytes.byteLength > 8 * 1024 * 1024 ||
        !['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp', 'image/svg+xml'].includes(contentType)) return 'invalid-payload';
      let binary = '';
      const data = new Uint8Array(bytes);
      for (let offset = 0; offset < data.length; offset += 8192) binary += String.fromCharCode(...data.subarray(offset, offset + 8192));
      return { kind: 'insertion', slideId, draft: { name: draft.name, rect: draft.rect, contentType, mediaBase64: btoa(binary) } };
    }
    if (reference?.source === 'confirmed') {
      const at = reference.selection;
      const story = target(at);
      if (!story) return 'bad-target';
      let text = story.text;
      for (const mutation of storyMutations.get(storyKey(at))?.values() ?? []) {
        if (mutation.seq > basisSeq) { text = mutation.beforeText; break; }
      }
      if (!boundary(text, at.anchor) || !boundary(text, at.focus)) return 'invalid-offset';
    }
    if (retainedSeq !== undefined) {
      prune(basisSeq, command.basis.version, command.afterSeq);
    }
    if (command.kind === 'undo' || command.kind === 'redo') {
      return { kind: 'history', direction: command.kind };
    }
    if (command.kind === 'selectObject') {
      const { frame: tag } = command.payload;
      if (!objectFrame(tag) || command.basis.version !== version || presentation().version() !== version) return 'stale-basis';
      if (composition) return 'invalid-composition';
      if ('shapeId' in command.payload) {
        if (typeof command.payload.shapeId !== 'string') return 'invalid-payload';
        const { shapeId } = command.payload;
        const slide = slideSnapshot(tag.slideId).slides.find((slide) => slide.id === tag.slideId);
        const shape = slide && findDrawnShape(slide.shapes, shapeId);
        const part = shape?.id !== shapeId;
        // Only a press, which sends its point too, reaches a frame through its SmartArt.
        const object = shape && (!part || 'x' in command.payload) ? selectedObject(tag.slideId, shape.id) : null;
        return object ? { kind: 'object', object, part } : 'bad-target';
      }
      const { x, y, scale } = command.payload;
      if (!Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(scale) || scale <= 0) return 'invalid-payload';
      const geometry = frames.get(frameKey(tag))!.geometry;
      const hit = hitEditable(geometry, (index) => hitGeometry(index, { x, y }, undefined, scale));
      if (hit?.kind !== 'shape') return 'bad-target';
      const slide = slideSnapshot(tag.slideId).slides.find((slide) => slide.id === tag.slideId);
      const shape = slide && findTopLevelShape(slide, hit.shapeId);
      const object = shape ? selectedObject(tag.slideId, shape.id) : null;
      return object ? { kind: 'object', object, part: shape!.kind === 'graphicFrame' && shape!.id !== hit.shapeId } : 'bad-target';
    }
    if (command.kind === 'moveShape' || command.kind === 'setShapeRect') {
      const relativeMove = command.kind === 'moveShape' && 'delta' in command.payload ? command.payload : null;
      const relativeResize = command.kind === 'setShapeRect' && 'delta' in command.payload ? command.payload : null;
      const relative = relativeMove ?? relativeResize;
      if (relative && (relative.at.source !== 'afterSeq' || relative.at.seq !== throughSeq &&
        !(relativeResize?.frame && relativeResize.frame.coversThroughSeq <= relative.at.seq) ||
        !relative.delta || !Number.isFinite(relative.delta.x) || !Number.isFinite(relative.delta.y) ||
        relativeResize &&
        !['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].includes(relativeResize.handle))) return 'invalid-payload';
      const slide = relative && objectSelection
        && slideSnapshot(objectSelection.slideId).slides.find((slide) => slide.id === objectSelection!.slideId);
      const resolvedTarget = relative ? objectSelection && (objectSelection.shapeId === relative.shapeId ||
        slide && findTopLevelShape(slide, relative.shapeId)?.id === objectSelection.shapeId)
        ? resolveTransformTarget(objectSelection) : null : 'target' in command.payload ? resolveTransformTarget(command.payload.target) : null;
      if (!resolvedTarget) return 'bad-target';
      const { object, allowZeroAxis } = resolvedTarget;
      if (!objectFrame(command.payload.frame) || command.payload.frame.slideId !== object.slideId ||
        command.basis.version !== version || presentation().version() !== version) return 'stale-basis';
      if (composition) return 'invalid-composition';
      const move = command.kind === 'moveShape';
      if (!object.rect || !object.canMove || !move && !object.canResize) return 'unsupported';
      const rect = command.kind === 'moveShape' ? relative
        ? { ...object.rect, x: object.rect.x + Math.round(relative.delta.x * object.units.x),
          y: object.rect.y + Math.round(relative.delta.y * object.units.y) }
        : 'x' in command.payload ? { ...object.rect, x: command.payload.x, y: command.payload.y } : null
        : relativeResize ? resizedShapeRect(object.rect, relativeResize.handle, {
          x: Math.round(relativeResize.delta.x * object.units.x),
          y: Math.round(relativeResize.delta.y * object.units.y),
        }, MIN_SHAPE_SIZE_EMU, object.aspectRatioLocked) : 'rect' in command.payload ? command.payload.rect : null;
      if (!rect || ![rect.x, rect.y, rect.width, rect.height].every(Number.isSafeInteger) ||
        !hasValidShapeSize(rect.width, rect.height, allowZeroAxis) || !move &&
        (rect.width !== object.rect.width && rect.width < MIN_SHAPE_SIZE_EMU && !(allowZeroAxis && rect.width === 0) ||
          rect.height !== object.rect.height && rect.height < MIN_SHAPE_SIZE_EMU && !(allowZeroAxis && rect.height === 0))) return 'invalid-payload';
      return { kind: 'transform', object, rect: { ...rect }, move };
    }
    let pointBasis: number | undefined;
    let point: PresentationCommandSelection | undefined;
    // How far behind the start of the letter it is on the point's position lies.
    let intoLetter = 0;
    // Whether the point lies in a picture from before a change by others, an undo or a program.
    let ontoOlder = false;
    if (command.kind === 'selectAtPoint') {
      if (!reference && command.payload.extend) return 'invalid-payload';
      const { frame: tag, x, y } = command.payload;
      if (tag.slideId !== activeSlideId || tag.incarnation !== identity!.incarnation ||
        tag.documentEpoch !== documentEpoch || !revisions.has(tag.slideId) ||
        tag.slideRevision > revisions.get(tag.slideId)! || tag.coversThroughSeq > throughSeq) return 'stale-basis';
      const retained = frames.get(frameKey(tag)), left = tag.coversThroughSeq < historyThroughSeq ? retained?.left : undefined;
      if (tag.coversThroughSeq < historyThroughSeq && !left) return 'stale-basis';
      const geometry = retained?.geometry ?? authoritativeGeometry(tag.slideId);
      if (!geometry) return 'stale-basis';
      const previous = reference?.source === 'afterSeq' ? selections.get(reference.seq) : undefined;
      const dragTarget = command.payload.drag ? reference?.source === 'confirmed' ? reference.selection
        : previous ? resolve(previous) : null : undefined;
      // The other end of a longer selection has to be carried as well, or it would take letters that nobody chose.
      if ((command.payload.extend || command.payload.drag) && (reference?.source === 'confirmed' ? retainedSeq === undefined
        : command.payload.drag ? !dragTarget : left && previous && !resolve(previous))) return 'stale-basis';
      const hit = hitEditable(geometry, (index) => hitGeometry(index, { x, y }, dragTarget));
      if (hit?.kind !== 'text') return { kind: 'noop' };
      point = { slideId: tag.slideId, shapeId: hit.shapeId, storyId: hit.storyId,
        anchor: hit.position, focus: hit.position, affinity: hit.affinity ?? 'downstream' };
      intoLetter = hit.position - (letterUnder.get(hit) ?? hit.position);
      pointBasis = retained && !left ? tag.coversThroughSeq : throughSeq;
      if (left) {
        const seen = left.get(storyKey(point));
        const [before, behind] = seen && stories.has(storyKey(point)) ? besidePlace(seen, hit.position, tag.coversThroughSeq) : [null, null];
        if (before === null && behind === null) return 'stale-basis';
        point.anchor = point.focus = behind ?? before! + 1;
        if ((command.payload.granularity ?? 'character') !== 'character') {
          // Which letter was under the pointer is known in lines of both directions only; otherwise the two have to be neighbours still.
          const under = letterUnder.has(hit) ? intoLetter > 0 ? before : behind : behind === (before ?? -1) + 1 ? behind : null;
          if (under === null) return 'stale-basis';
          intoLetter = point.focus - under + (intoLetter > 0 ? intoLetter - 1 : 0);
        }
        ontoOlder = true;
      }
    }
    if (command.kind === 'setReadOnly') {
      return typeof command.payload.readOnly === 'boolean'
        ? { kind: 'mode', readOnly: command.payload.readOnly } : 'invalid-payload';
    }
    if (command.kind === 'compositionEnd') {
      const { compositionId, cancelled } = command.payload;
      if (typeof compositionId !== 'string' ||
        (cancelled !== undefined && typeof cancelled !== 'boolean')) return 'invalid-payload';
      return composition?.id === compositionId ? { kind: 'compositionEnd' } : 'invalid-composition';
    }
    let at: PresentationCommandSelection | null;
    if (command.kind === 'setSelection') {
      at = command.payload.selection;
      if (at === null) return { kind: 'selection', selection: null };
    } else if (point && !reference) {
      at = null;
    } else {
      if (!('at' in payload) || !payload.at) return 'invalid-payload';
      const reference = payload.at;
      if (reference.source === 'confirmed') at = reference.selection;
      else if (reference.source === 'afterSeq') {
        if (reference.seq !== command.afterSeq) return 'invalid-payload';
        if (!selections.has(reference.seq)) return 'stale-basis';
        named = selections.get(reference.seq) ?? null;
        at = named && resolve(named);
      } else return 'invalid-payload';
    }
    const extension = at;
    if (point) at = point;
    if (!at) return 'bad-target';
    const story = target(at);
    if (!story) return 'bad-target';
    if (!Number.isSafeInteger(at.anchor) || !Number.isSafeInteger(at.focus) ||
      at.anchor < 0 || at.focus < 0) return 'invalid-offset';
    if (point || command.kind === 'setSelection' || reference?.source === 'confirmed') {
      const fromSeq = pointBasis ?? basisSeq;
      const records = storyMutations.get(storyKey(at));
      let basisText = story.text;
      for (const mutation of records?.values() ?? []) {
        if (mutation.seq > fromSeq) { basisText = mutation.beforeText; break; }
      }
      if (!boundary(basisText, at.anchor) || !boundary(basisText, at.focus)) return 'invalid-offset';
      at = { ...at };
      for (const mutation of records?.values() ?? []) {
        if (mutation.seq <= fromSeq) continue;
        delete at.goalX;
        const start = Math.min(at.anchor, at.focus);
        const end = Math.max(at.anchor, at.focus);
        if (start !== end && mutation.deleted > 0 &&
          start < mutation.start + mutation.deleted && end > mutation.start) return 'stale-basis';
        const map = (position: number): number => {
          if (position < mutation.start) return position;
          if (mutation.deleted === 0 && position === mutation.start) {
            return position + (start === end || position === start ? mutation.inserted : 0);
          }
          return position >= mutation.start + mutation.deleted
            ? position - mutation.deleted + mutation.inserted
            : mutation.start + (start === end ? mutation.inserted : 0);
        };
        at.anchor = map(at.anchor);
        at.focus = map(at.focus);
      }
    }
    if (!boundary(story.text, at.anchor) || !boundary(story.text, at.focus)) return 'invalid-offset';
    if (at.kind !== undefined && at.kind !== 'shape') return 'invalid-payload';
    if (at.kind === 'shape') at = { ...at, anchor: 0, focus: story.text.length };
    if (!point && reference?.source === 'confirmed' && selection && at.kind === selection.kind && storyKey(at) === storyKey(selection) &&
      at.anchor === selection.anchor && at.focus === selection.focus) named = kept;
    if (at.affinity !== 'upstream' && at.affinity !== 'downstream') return 'invalid-payload';
    if (at.goalX !== undefined && !Number.isFinite(at.goalX)) return 'invalid-payload';
    if (command.kind === 'setSelection') return { kind: 'selection', selection: { ...at } };
    if (command.kind === 'selectAtPoint') {
      const boundaries = [...graphemeBoundaries(story.text)];
      const focus = at.focus;
      if (ontoOlder && !boundaries.includes(focus)) return 'stale-basis';
      at.focus = boundaries.reduce((best, offset) =>
        Math.abs(offset - focus) < Math.abs(best - focus) ? offset : best, 0);
      at.anchor = at.focus;
      const granularity = command.payload.granularity ?? 'character';
      if (granularity !== 'character') {
        const range = textRangeAt(story.text, at.focus - intoLetter, granularity);
        if (command.payload.drag) {
          const initial = pointerRange?.group === command.payload.undoGroup ? resolve(pointerRange.selection) : null;
          if (!initial || storyKey(initial) !== storyKey(at)) return 'bad-target';
          at = { ...at, ...extendTextRange({ start: Math.min(initial.anchor, initial.focus),
            end: Math.max(initial.anchor, initial.focus) }, range) };
        } else at = { ...at, anchor: range.start, focus: range.end };
        const geometry = authoritativeGeometry(at.slideId);
        const entry = geometry && findLine(geometry, { ...at,
          affinity: at.focus > at.anchor ? 'upstream' : 'downstream' });
        if (entry) at.affinity = at.focus === entry.line.end ? 'upstream' : 'downstream';
      } else if (command.payload.extend && extension && extension.kind !== 'shape' && storyKey(extension) === storyKey(at)) {
        let text = story.text;
        if (reference?.source === 'confirmed') {
          for (const mutation of storyMutations.get(storyKey(extension))?.values() ?? []) {
            if (mutation.seq > basisSeq) { text = mutation.beforeText; break; }
          }
        }
        if (!Number.isSafeInteger(extension.anchor) || !boundary(text, extension.anchor)) return 'invalid-offset';
        const anchor = reference?.source === 'confirmed'
          ? mapConfirmedPoint(extension, basisSeq) : extension;
        at.anchor = anchor.anchor;
      }
      return { kind: 'selection', selection: at };
    }
    if (command.kind === 'moveSelection') {
      if (!['left', 'right', 'wordLeft', 'wordRight', 'lineStart', 'lineEnd', 'storyStart', 'storyEnd', 'up', 'down',
        'nextCell', 'previousCell'].includes(command.payload.motion) ||
        typeof command.payload.extend !== 'boolean') return 'invalid-payload';
      const geometry = authoritativeGeometry(at.slideId);
      if (!geometry) return 'bad-target';
      const { motion, extend } = command.payload;
      const moved = navigateGeometry(geometry, at, motion, extend, story.text);
      return moved ? { kind: 'selection', selection: withinText(geometry, target(moved) ?? story, at, moved, motion, extend) } : 'bad-target';
    }
    if (command.kind === 'formatText' || command.kind === 'setParagraphAlignment' || command.kind === 'setParagraphBullet') {
      const start = Math.min(at.anchor, at.focus);
      const end = Math.max(at.anchor, at.focus);
      if (story.paragraphs.some((paragraph) => start <= paragraph.end && end >= paragraph.start &&
        (!paragraph.editable || paragraph.fields.some((field) =>
          start > field.start && start < field.end || end > field.start && end < field.end)))) return 'unsupported';
      if (composition) return 'invalid-composition';
      if (command.kind === 'setParagraphAlignment') {
        const alignment = command.payload.alignment;
        return alignment === null || ['l', 'ctr', 'r', 'just'].includes(alignment)
          ? { kind: 'alignment', selection: { ...at }, alignment } : 'invalid-payload';
      }
      if (command.kind === 'setParagraphBullet') {
        const bullet = command.payload.bullet;
        return bullet === null || validBullet(bullet)
          ? { kind: 'bullet', selection: { ...at }, bullet } : 'invalid-payload';
      }
      const { patch, toggle, fontSizeStep } = command.payload;
      if (patch === undefined || !validStyle(patch) || toggle !== undefined &&
        !['bold', 'italic', 'underline', 'strikethrough'].includes(toggle)) return 'invalid-payload';
      const resolved: TextStyle = Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined));
      if (fontSizeStep !== undefined) {
        if (!fontSizeStep || typeof fontSizeStep !== 'object' || Array.isArray(fontSizeStep) || toggle !== undefined ||
          !['increase', 'decrease'].includes(fontSizeStep.direction) || !Array.isArray(fontSizeStep.sizes) ||
          fontSizeStep.sizes.length > 256 || fontSizeStep.sizes.some((size, index, sizes) =>
            typeof size !== 'number' || !Number.isFinite(size) || size < MIN_FONT_SIZE_PT || size > MAX_FONT_SIZE_PT ||
            index > 0 && size <= sizes[index - 1]!)) return 'invalid-payload';
        const size = formattingAt(at).formatting.fontSizePt ?? DEFAULT_EDITOR_TEXT_STYLE.fontSizePt;
        const sizes = fontSizeStep.sizes.map(normalizeFontSize);
        resolved.fontSizePt = fontSizeStep.direction === 'increase'
          ? sizes.find((value) => value > size) ?? Math.max(size, Math.min(MAX_FONT_SIZE_PT, size + 1))
          : sizes.reverse().find((value) => value < size) ?? Math.min(size, Math.max(MIN_FONT_SIZE_PT, size - 1));
      }
      if (toggle) {
        const current = formattingAt(at).formatting;
        if (toggle === 'underline') resolved.underline = current.underline !== null && current.underline !== 'none' ? 'none' : 'sng';
        else if (toggle === 'strikethrough') resolved.strike = current.strike === 'sngStrike' || current.strike === 'dblStrike' ? 'noStrike' : 'sngStrike';
        else resolved[toggle] = current[toggle] !== true;
      }
      return { kind: 'format', selection: { ...at }, patch: resolved };
    }
    if (at.kind === 'shape') return 'unsupported';
    if (command.kind === 'compositionStart' || command.kind === 'compositionCommit') {
      if (typeof command.payload.compositionId !== 'string' || command.payload.compositionId.length === 0) {
        return 'invalid-payload';
      }
      if (command.kind === 'compositionStart') {
        return composition ? 'invalid-composition'
          : { kind: 'compositionStart', id: command.payload.compositionId, selection: { ...at } };
      }
      if (composition?.id !== command.payload.compositionId || composition.committed) return 'invalid-composition';
      const captured = composition.selection;
      if (at.storyId !== captured.storyId || at.slideId !== captured.slideId || at.shapeId !== captured.shapeId) {
        return 'bad-target';
      }
    }
    let start = Math.min(at.anchor, at.focus);
    let end = Math.max(at.anchor, at.focus);
    let text = '';
    let style: TextStyle | undefined;
    switch (command.kind) {
      case 'insertText':
      case 'replaceText':
      case 'compositionCommit':
        text = command.payload.text;
        style = command.payload.style;
        if (!validStyle(style)) return 'invalid-payload';
        if (style) style = Object.fromEntries(Object.entries(style).filter(([, value]) => value !== undefined));
        break;
      case 'paragraphBreak':
        text = '\n';
        break;
      case 'deleteBackward':
      case 'deleteForward': {
        let count = command.payload.count ?? 1;
        if (command.payload.unit !== 'codePoint' || !Number.isSafeInteger(count) || count < 1) {
          return 'invalid-payload';
        }
        // Others have taken out all that was selected: nothing is left for the first key, and a caret stays.
        if (start === end && (named?.letters || named?.spent) && --count === 0) return { kind: 'selection', selection: { ...at } };
        if (start === end) {
          for (let index = 0; index < count; index += 1) {
            if (command.kind === 'deleteBackward') {
              if (start === 0) break;
              start -= 1;
              if (!boundary(story.text, start)) start -= 1;
            } else {
              if (end === story.text.length) break;
              end += 1;
              if (!boundary(story.text, end)) end += 1;
            }
          }
        }
        break;
      }
      default:
        return 'invalid-payload';
    }
    if (!validText(text) || story.text.length - (end - start) + text.length > 0xfffffffe) {
      return 'invalid-payload';
    }
    text = text.replace(/\r\n?/g, '\n');
    if (command.kind === 'compositionCommit' && text === '') {
      return { kind: 'text', selection: { ...at }, start, end, text };
    }
    const breaks = text.split('\n').length - 1;
    if (breaks > 0 && breaks + story.paragraphs.filter((paragraph) => paragraph.end < start || paragraph.end >= end).length >
      MAX_TEXT_PARAGRAPHS) return 'unsupported';
    const cached = stories.get(storyKey(at))!;
    const joinsParagraphs = story.paragraphs.some((paragraph) => start <= paragraph.end && paragraph.end < end);
    for (const paragraph of story.paragraphs) {
      if (start <= paragraph.end && end >= paragraph.start &&
        (!paragraph.editable || joinsParagraphs && paragraph.fields.length > 0)) return 'unsupported';
      if (paragraph.fields.some((field) =>
        (start > field.start && start < field.end) || (end > field.start && end < field.end))) return 'unsupported';
      if (text.includes('\n') && paragraph.start <= start && start <= paragraph.end &&
        paragraph.fields.some((field) => field.end <= start)) return 'unsupported';
      const source = cached.source.get(paragraph.paragraphId);
      if (start > paragraph.end || end < paragraph.start || !source || source.fields.length === 0) continue;
      if (!source.editable) return 'unsupported';
      const live = story.text.slice(paragraph.start, paragraph.end);
      const split = text.lastIndexOf('\n');
      const projected = (split < 0 ? live.slice(0, start - paragraph.start) + text : text.slice(split + 1)) +
        live.slice(end - paragraph.start);
      const projectedStart = split < 0 ? paragraph.start : start + split + 1;
      const [prefix, suffix] = commonEnds(source.text, projected);
      for (const [index, field] of source.fields.entries()) {
        const current = paragraph.fields[index];
        if (!current) return 'unsupported';
        if (start <= current.start && current.end <= end) continue;
        const shift = field.end <= prefix ? 0
          : field.start >= source.text.length - suffix ? projected.length - source.text.length : undefined;
        const moved = (current.start >= end ? text.length - (end - start) : 0) - projectedStart;
        if (shift === undefined || field.start + shift !== current.start + moved ||
          field.end + shift !== current.end + moved || source.text.slice(field.start, field.end).includes('\n')) {
          return 'unsupported';
        }
      }
    }
    let inheritMarks = false;
    if (style === undefined && (command.kind === 'insertText' || command.kind === 'replaceText' ||
      command.kind === 'compositionCommit')) {
      inheritMarks = true;
      style = { ...DEFAULT_EDITOR_TEXT_STYLE,
        ...Object.fromEntries(Object.entries(formattingAt(at).formatting)
          .filter(([key, value]) => key !== 'caps' && value !== null && value !== undefined)),
        ...marksAt(at) };
    }
    if (style) {
      style = typingStyle(style);
      if (inheritMarks && Object.prototype.hasOwnProperty.call(marksAt(at), 'strike') && marksAt(at).strike === undefined) {
        style = { ...style, strike: undefined };
      }
    }
    return { kind: 'text', selection: { ...at }, start, end, text, style };
  }

  function mapConfirmedPoint(at: PresentationCommandSelection, basisSeq: number): PresentationCommandSelection {
    let position = at.anchor;
    for (const mutation of storyMutations.get(storyKey(at))?.values() ?? []) {
      if (mutation.seq <= basisSeq || position < mutation.start) continue;
      position = position >= mutation.start + mutation.deleted
        ? position - mutation.deleted + mutation.inserted : mutation.start + mutation.inserted;
    }
    return { ...at, anchor: position, focus: position };
  }

  function prune(seq: number, basisVersion: string, dependencySeq?: number): void {
    retainedBasis = { seq, version: basisVersion };
    for (const [key, position] of versions) {
      if (position > seq) break;
      versions.delete(key);
    }
    for (const position of outcomes.keys()) {
      if (position > seq) break;
      if (position === dependencySeq) continue;
      outcomes.delete(position);
    }
    for (const position of selections.keys()) {
      if (position > seq) break;
      if (position === dependencySeq) continue;
      selections.delete(position);
    }
    const mutationFloor = Math.min(seq, ...[...frames.values()].filter(({ left }) => !left).map((entry) => entry.tag.coversThroughSeq));
    for (const [position, mutation] of mutations) {
      if (position > mutationFloor) break;
      mutations.delete(position);
      const story = storyMutations.get(mutation.story)!;
      story.delete(position);
      if (story.size === 0) storyMutations.delete(mutation.story);
    }
  }

  function trim(): void {
    while (versions.size > 256) {
      const [key, seq] = versions.entries().next().value!;
      prune(seq, key);
    }
    while (mutations.size > 512) {
      const mutation = mutations.values().next().value!;
      for (const [key, retained] of frames) {
        if (retained.tag.coversThroughSeq < mutation.seq) frames.delete(key);
      }
      prune(mutation.seq, mutation.version);
    }
    while (outcomes.size > 256) outcomes.delete(outcomes.keys().next().value!);
    while (selections.size > 256) selections.delete(selections.keys().next().value!);
  }

  function apply(command: PresentationCommandEnvelope, admitted: Admission): boolean {
    const opened = presentation();
    recovering &&= admitted.kind === 'remote' && admitted.journal === true;
    if (admitted.kind === 'noop') return false;
    leaving = admitted.kind === 'remote' || admitted.kind === 'history' || admitted.kind === 'batch' || admitted.kind === 'invoke' ? shownTexts() : undefined;
    if (admitted.kind === 'remote') {
      const selected = kept = selection && keep(selection, kept);
      const composed = composition && keep(composition.selection, composition.kept);
      const retained = new Map(selections);
      if (!admitted.pipe) { pointerRange = undefined; closeTyping(); }
      const before = opened.version();
      if (admitted.pipe) pipe!.run(admitted.pipe);
      else {
        const updates = admitted.bytes!.map((update) => new Uint8Array(update));
        if (!recovering || !applyJournal(opened, updates)) for (const update of updates) opened.applyUpdate(update);
      }
      if (before === opened.version()) return false;
      if (admitted.pipe) { pointerRange = undefined; closeTyping(); }
      admitted.receipt = { applied: true, changedSlideIds: [...revisions.keys()], deckSizeChanged: true, slideOrderChanged: true };
      refreshHistory(command.seq, admitted.receipt);
      for (const [seq, value] of retained) selections.set(seq, value);
      selection = selected ? resolve(selected) : null;
      if (selection && (!target(selection) || selection.slideId !== activeSlideId)) selection = null;
      if (composition && composed) {
        const next = resolve(composed);
        if (next && target(next)) composition = { ...composition, selection: next, kept: composed }; else composition = undefined;
      }
      objectSelection = null;
      clearMarks();
      return true;
    }
    if (command.kind !== 'selectAtPoint') pointerRange = undefined;
    if (admitted.kind === 'history') {
      if (!(admitted.direction === 'undo' ? opened.canUndo() : opened.canRedo())) return false;
      opened.addUndoBoundary();
      const before = opened.version();
      const result = opened.historyStep(admitted.direction);
      if (!result.applied && opened.version() === before) return false;
      admitted.receipt = result;
      admitted.takenBack = !result.applied;
      if (admitted.takenBack) return true;
      typing = undefined;
      composition = undefined;
      selection = null;
      objectSelection = null;
      clearMarks();
      return true;
    }
    if (admitted.kind !== 'text') closeTyping();
    if (admitted.kind === 'activation') {
      clearMarks();
      activeSlideId = admitted.slideId;
      selection = null;
      objectSelection = null;
      composition = undefined;
      return false;
    }
    if (admitted.kind === 'mode') {
      readOnly = admitted.readOnly;
      return false;
    }
    if (admitted.kind === 'observer') { observeChanges = admitted.enabled; return false; }
    if (admitted.kind === 'invoke') {
      const selected = selection ? anchor(selection) : null;
      const object = objectSelection;
      const before = opened.version();
      opened.addUndoBoundary();
      try {
        admitted.result = admitted.run();
      } catch (error) {
        if (!isDirectMutation(admitted.method) || !(error instanceof Error) || isEngineTrap(error) || before !== opened.version()) throw error;
        const type = error instanceof TypeError ? 'type' : error instanceof RangeError ? 'range'
          : error instanceof SyntaxError ? 'syntax' : undefined;
        admitted.error = { name: error.name, message: error.message, type,
          ...('cause' in error && typeof error.cause === 'string' ? { cause: error.cause } : {}) };
      }
      opened.addUndoBoundary();
      if (admitted.error) return false;
      const after = opened.version();
      if (before === after) return false;
      const layoutSlideId = command.kind === 'invoke' && command.payload.method === 'setSlideLayout'
        ? command.payload.args[0] : undefined;
      admitted.receipt = { applied: true, changedSlideIds: layoutSlideId === undefined ? [...revisions.keys()] : [layoutSlideId],
        deckSizeChanged: admitted.method === 'setSlideSize',
        slideOrderChanged: ['insertSlide', 'duplicateSlide', 'deleteSlide', 'moveSlide', 'acceptProposal'].includes(admitted.method) };
      refreshHistory(command.seq, admitted.receipt);
      if (layoutSlideId !== undefined) metadataVersion = after;
      if (admitted.method === 'insertSlide' || admitted.method === 'duplicateSlide') activeSlideId = (admitted.result as { slideId: string }).slideId;
      selection = selected ? resolve(selected) : null;
      if (!kept?.spent) kept = selection && kept && chosenLeft(kept) && { ...kept, ...anchor(selection), beside: true };
      if (selection && (!target(selection) || selection.slideId !== activeSlideId)) selection = null;
      objectSelection = object && object.slideId === activeSlideId ? selectedObject(object.slideId, object.shapeId) : null;
      clearMarks();
      return true;
    }
    if (admitted.kind === 'insertSlide') {
      const before = opened.version();
      opened.addUndoBoundary();
      const slideReceipt = opened.insertSlide(admitted.index, admitted.layoutPartPath, {
        instantiatePlaceholders: true,
      });
      opened.addUndoBoundary();
      if (before === opened.version()) return false;
      admitted.receipt = { applied: true, changedSlideIds: [...revisions.keys()], deckSizeChanged: false, slideOrderChanged: true };
      refreshHistory(command.seq, admitted.receipt);
      activeSlideId = slideReceipt.slideId;
      selection = null;
      objectSelection = null;
      clearMarks();
      return true;
    }
    if (admitted.kind === 'batch') {
      const anchored = selection ? anchor(selection) : null;
      admitted.result = opened.applyEdits(admitted.request);
      if (!admitted.result.ok || !admitted.result.applied) return false;
      admitted.receipt = { applied: true, changedSlideIds: admitted.result.changedSlides,
        deckSizeChanged: admitted.result.receipts.some(({ target, changed }) => changed && target.kind === 'deck'),
        slideOrderChanged: false };
      refreshHistory(command.seq, admitted.receipt);
      selection = anchored ? resolve(anchored) : null;
      if (!kept?.spent) kept = selection && kept && chosenLeft(kept) && { ...kept, ...anchor(selection), beside: true };
      objectSelection = null;
      clearMarks();
      return true;
    }
    if (admitted.kind === 'font') {
      const font = { ...admitted.font, bytes: new Uint8Array(admitted.font.bytes) };
      admitted.fontId = admitted.fallback ? opened.registerFallbackFont(font) : opened.registerFont(font);
      slicedFonts?.forget(font.family, admitted.fontId);
      if (requestedFonts) suppliedFonts.push({ family: font.family, bold: font.bold, italic: font.italic });
      defaultFonts?.supply(font.family, font.bold, font.italic);
      layouts.clear();
      for (const story of stories.values()) { story.formatting = undefined; story.toolbar = undefined; }
      return false;
    }
    if (admitted.kind === 'insertion') {
      opened.addUndoBoundary();
      admitted.receipt = command.kind === 'insertTextBox' ? opened.addTextBox(admitted.slideId, admitted.draft as ShapeDraft)
        : command.kind === 'insertShape' ? opened.addShape(admitted.slideId, admitted.draft as PresetShapeDraft)
        : opened.addPicture(admitted.slideId, admitted.draft as PictureDraft);
      opened.addUndoBoundary();
      refreshMetadata();
      const content = opened.readCommandContent();
      if (!content.ok) throw new Error(content.failure.message);
      cacheStories(content);
      layouts.delete(admitted.slideId);
      activeSlideId = admitted.slideId;
      const object = selectedObject(admitted.slideId, admitted.receipt.shapeId);
      objectSelection = command.kind === 'insertTextBox' ? null : object;
      selection = command.kind === 'insertTextBox' && object?.storyId ? { slideId: object.slideId, shapeId: object.shapeId,
        storyId: object.storyId, anchor: 0, focus: 0, affinity: 'downstream' } : object ? objectStory(object) : null;
      const { text, style } = admitted.draft as Partial<ShapeDraft>;
      if (selection && style && (command.kind === 'insertTextBox' || text === '')) {
        draftStyles.set(storyKey(selection), { ...DEFAULT_EDITOR_TEXT_STYLE,
          ...Object.fromEntries(Object.entries(style).filter(([, value]) => value !== undefined && value !== null)),
          fontSizePt: normalizeFontSize(style.fontSizePt ?? DEFAULT_EDITOR_TEXT_STYLE.fontSizePt) });
      }
      clearMarks();
      return true;
    }
    if (admitted.kind === 'compositionEnd') {
      composition = undefined;
      return false;
    }
    if (admitted.kind === 'selection') {
      objectSelection = null;
      if (!admitted.selection || marksAt(admitted.selection) !== storedMarks) clearMarks();
      selection = admitted.selection;
      if (command.kind === 'selectAtPoint' && !command.payload.drag && selection) {
        pointerRange = { group: command.payload.undoGroup, selection: anchor(selection) };
      }
      if (selection) activeSlideId = selection.slideId;
      return false;
    }
    if (admitted.kind === 'object' || admitted.kind === 'transform') {
      const object = admitted.object;
      if (admitted.kind === 'object' && !(admitted.part && objectSelection?.shapeId === object.shapeId)) {
        artworkFrame = admitted.part ? object.shapeId : null;
      }
      clearMarks();
      selection = objectStory(object);
      objectSelection = object;
      activeSlideId = object.slideId;
      if (admitted.kind === 'object') return false;
      if (object.rect && Object.keys(admitted.rect).every((key) =>
        admitted.rect[key as keyof ShapeRect] === object.rect![key as keyof ShapeRect])) return false;
      opened.addUndoBoundary();
      if (admitted.move) opened.moveShape(object.slideId, object.shapeId, admitted.rect.x, admitted.rect.y);
      else opened.setShapeRect(object.slideId, object.shapeId, admitted.rect);
      opened.addUndoBoundary();
      return true;
    }
    if (admitted.kind === 'compositionStart') {
      objectSelection = null;
      if (marksAt(admitted.selection) !== storedMarks) clearMarks();
      selection = admitted.selection;
      activeSlideId = selection.slideId;
      composition = { id: admitted.id, selection: { ...selection }, committed: false, kept: named ?? anchor(selection) };
      return false;
    }
    if (admitted.kind === 'format' || admitted.kind === 'alignment' || admitted.kind === 'bullet') {
      const at = admitted.selection;
      if (at.kind !== 'shape' || !objectSelection || storyKey(at) !== storyKey(objectSelection)) objectSelection = null;
      if (marksAt(at) !== storedMarks) clearMarks();
      selection = at;
      activeSlideId = at.slideId;
      const start = Math.min(at.anchor, at.focus);
      const end = at.kind === 'shape' ? stories.get(storyKey(at))!.snapshot.length : Math.max(at.anchor, at.focus);
      if (admitted.kind === 'format' && start === end && at.kind !== 'shape') {
        Object.assign(storedMarks, typingStyle(admitted.patch));
        return false;
      }
      opened.addUndoBoundary();
      if (admitted.kind === 'format') opened.formatText(at.storyId, start, end, admitted.patch);
      else if (admitted.kind === 'bullet') opened.setParagraphBullet(at.storyId, start, end, admitted.bullet);
      else opened.setParagraphAlignment(at.storyId, start, end, admitted.alignment);
      opened.addUndoBoundary();
      return true;
    }
    const { start, end, text, style } = admitted;
    const at = admitted.selection;
    objectSelection = null;
    if (marksAt(at) !== storedMarks) clearMarks();
    if (command.kind === 'compositionCommit' && text === '') {
      composition!.committed = true;
      return false;
    }
    if (start !== end || text.length > 0) {
      const joinsParagraphs = stories.get(storyKey(at))!.text.paragraphs
        .some((paragraph) => start <= paragraph.end && paragraph.end < end);
      const grouped = !joinsParagraphs &&
        (command.kind === 'insertText' || command.kind === 'deleteBackward' || command.kind === 'deleteForward');
      const time = command.payload.inputTime!;
      const group = command.payload.undoGroup!;
      if (!grouped || !typing || typing.target !== storyKey(at) || typing.group !== group ||
        typing.kind !== command.kind || time < typing.time || time - typing.time >= 500 ||
        at.anchor !== typing.position || at.focus !== typing.position) opened.addUndoBoundary();
      const colorChosen = (command.kind === 'insertText' || command.kind === 'replaceText' ||
        command.kind === 'compositionCommit') && (command.payload.style ?? storedMarks).color !== undefined;
      if (text && (end > start || text.includes('\n') || colorChosen)) {
        presentationReplaceText(opened, at.storyId, start, end, text, style && insertionStyle(style), colorChosen);
      } else if (end > start) {
        if (joinsParagraphs) presentationDeleteTextJoiningParagraphs(opened, at.storyId, start, end);
        else opened.deleteText(at.storyId, start, end);
      } else if (text) {
        opened.insertText(at.storyId, start, text, style && insertionStyle(style));
      }
      if (grouped) typing = { target: storyKey(at), group, time, kind: command.kind, position: start + text.length };
      else { opened.addUndoBoundary(); typing = undefined; }
    }
    // Between two writing directions the caret stays at the letter just written.
    const beside = stories.get(storyKey(at))!.text;
    const paragraph = beside.paragraphs.find((value) => start >= value.start && start <= value.end);
    selection = { ...at, anchor: start + text.length, focus: start + text.length,
      affinity: staysAtLetter(text, beside.text.slice(paragraph?.start, paragraph?.end)) ? 'upstream' : 'downstream' };
    delete selection.goalX;
    activeSlideId = at.slideId;
    if (command.kind === 'compositionCommit') composition!.committed = true;
    return start !== end || text.length > 0;
  }

  function unchanged(admitted: Admission, before: string, proposalCount?: number): boolean {
    if (admitted.kind === 'font' || admitted.kind === 'history') return false;
    // A pipe or earlier chunk can retain pending updates without advancing the document clock.
    if (admitted.kind === 'remote' && admitted.bytes?.length !== 1) return false;
    if (admitted.kind === 'invoke') {
      if (isDirectMutation(admitted.method)) return false;
      // These operations can reserve an id before a fallible step outside the transaction.
      if (['duplicateSlide', 'insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn']
        .includes(admitted.method)) return false;
    }
    try {
      const opened = presentation();
      return opened.version() === before &&
        (proposalCount === undefined || opened.listProposals().length === proposalCount);
    } catch { return false; }
  }

  function runCommand(command: PresentationCommandEnvelope): TransferResult<PresentationCommandAck> | Promise<TransferResult<PresentationCommandAck>> {
    presentation();
    if (command.kind !== 'activateSlide') refreshTopology();
    if (!matches(command) || !Number.isSafeInteger(command.seq) || command.seq < 1) return ack();
    function reply(outcome: PresentationCommandOutcome): TransferResult<PresentationCommandAck> {
      const result = ack([{ ...outcome }]);
      const error = mutationErrors.get(outcome);
      if (error) result.value.mutationResult = { seq: outcome.seq, error };
      return result;
    }
    const cached = outcomes.get(command.seq);
    if (cached) return reply(cached);
    if (command.seq <= throughSeq) return ack([{ seq: command.seq, status: 'refused',
      reason: 'stale-basis', committed: false }]);
    if (command.seq !== throughSeq + 1) return ack();
    const refuse = (reason: PresentationCommandRefusalReason, staleProposalTargets?: string[], error?: DirectMutationError) => {
      if (command.kind === 'compositionCommit' && composition &&
        composition.id === command.payload?.compositionId) composition = undefined;
      const outcome: PresentationCommandOutcome = { seq: command.seq,
        status: reason === 'dependency-refused' ? 'cancelled' : 'refused',
        reason, committed: false, ...(staleProposalTargets ? { staleProposalTargets } : {}) };
      throughSeq = command.seq;
      outcomes.set(command.seq, outcome);
      if (error) mutationErrors.set(outcome, error);
      trim();
      return error ? reply(outcome) : ack([outcome]);
    };
    const admitted = admit(command);
    if (typeof admitted === 'string') return refuse(admitted);
    if (admitted.kind === 'selection' && admitted.selection) {
      const next = admitted.selection;
      const text = stories.get(storyKey(next))?.text.text;
      if (text === undefined) return refuse('bad-target');
      if (!boundary(text, next.anchor) || !boundary(text, next.focus)) return refuse('invalid-offset');
    }
    const previous = { version, selection, kept, objectSelection, artworkFrame, activeSlideId, editState: lastEditState,
      pointerRange, marks: { ...storedMarks },
      proposalCount: admitted.kind === 'invoke' && ['propose', 'acceptProposal', 'rejectProposal'].includes(admitted.method)
        ? presentation().listProposals().length : undefined };
    const changedSlideId = 'selection' in admitted ? admitted.selection?.slideId
      : 'object' in admitted ? admitted.object.slideId : undefined;
    const previousRevision = changedSlideId === undefined ? undefined : revisions.get(changedSlideId);
    let committed = false;
    try {
      const beforeText = admitted.kind === 'text' ? target(admitted.selection)!.text : '';
      const taken = admitted.kind === 'text' && admitted.end > admitted.start ? choicesWithin(admitted.selection, admitted.start, admitted.end) : [];
      committed = apply(command, admitted);
      // A choice that the person takes out themselves is a caret like any other for a later key that names it.
      if (committed) for (const seq of taken) {
        const { selection, anchor, focus } = selections.get(seq)!;
        selections.set(seq, { selection, anchor, focus });
      }
      if (admitted.kind === 'invoke' && admitted.error) return refuse('invalid-payload', undefined, admitted.error);
      // A 'noop' that moved the version: the shared command host of the other editors throws on one.
      const takenBack = admitted.kind === 'history' && admitted.takenBack;
      const historyDirtySlideIds = committed && admitted.kind === 'history' && !takenBack
        ? refreshHistory(command.seq, admitted.receipt!, true)
        : admitted.kind === 'remote' || admitted.kind === 'invoke' || admitted.kind === 'insertSlide'
          ? admitted.receipt?.changedSlideIds : undefined;
      if (committed && admitted.kind === 'text') refreshStory(admitted.selection, admitted.start, admitted.end);
      if (committed && (admitted.kind === 'format' || admitted.kind === 'alignment' || admitted.kind === 'bullet')) {
        const cached = stories.get(storyKey(admitted.selection))!;
        cached.snapshot = presentation().story(admitted.selection.storyId);
        cached.formatting = undefined;
        cached.echoRanges = [];
      }
      throughSeq = command.seq;
      version = presentation().version();
      metadataVersion = version;
      if (committed) projection.commit(version);
      if (!versions.has(version) && version !== retainedBasis?.version) versions.set(version, throughSeq);
      const outcome: PresentationCommandOutcome = takenBack
        ? { seq: command.seq, status: 'noop', reason: 'stale-basis', committed } : { seq: command.seq,
        status: command.kind === 'compositionCommit' && command.payload.text === '' ? 'cancelled'
          : committed || admitted.kind === 'invoke' && admitted.method === 'propose' ||
          admitted.kind === 'format' || admitted.kind === 'alignment' || admitted.kind === 'bullet' ||
          admitted.kind === 'font' || admitted.kind === 'activation' || admitted.kind === 'selection' || admitted.kind === 'object' || command.kind === 'setReadOnly' ||
          command.kind === 'compositionStart' || command.kind === 'compositionEnd' ? 'applied' : 'noop',
        committed };
      outcomes.set(command.seq, outcome);
      if (committed && admitted.kind === 'text') {
        const story = storyKey(admitted.selection);
        const mutation: Mutation = { seq: command.seq, story, start: admitted.start,
          deleted: admitted.end - admitted.start, inserted: admitted.text.length, version, beforeText };
        mutations.set(command.seq, mutation);
        typedSeq = command.seq;
        const records = storyMutations.get(story) ?? new Map<number, Mutation>();
        records.set(command.seq, mutation);
        storyMutations.set(story, records);
      }
      if (['format', 'alignment', 'bullet', 'compositionStart'].includes(admitted.kind)) kept = named;
      else if (!['remote', 'invoke', 'batch', 'noop', 'observer', 'mode', 'font', 'compositionEnd'].includes(admitted.kind) &&
        !(command.kind === 'compositionCommit' && command.payload.text === '')) kept = null;
      kept = selection && keep(selection, kept);
      selections.set(command.seq, kept);
      trim();
      const dirtySlideIds = admitted.kind === 'font' ? [...revisions.keys()] : admitted.kind === 'batch' && admitted.result?.ok
        ? admitted.result.changedSlides : historyDirtySlideIds ?? (committed && activeSlideId !== null ? [activeSlideId] : []);
      for (const slideId of dirtySlideIds) {
        const revision = revisions.get(slideId);
        if (revision !== undefined) revisions.set(slideId, revision + 1);
      }
      if (committed && requestedFonts) loadDefaultFonts(admitted.kind === 'history' ? historyFontSlides(admitted.receipt)
        : admitted.kind === 'remote' || admitted.kind === 'insertSlide' || admitted.kind === 'invoke' && admitted.method !== 'setSlideLayout'
          ? undefined : dirtySlideIds);
      const publish = () => {
        gatingFonts = false;
        const faces = gatedDefaultFonts.splice(0);
        const repainted = applyMetafileRepaint();
        const result = ack([outcome], faces.length || repainted ? [...new Set([...dirtySlideIds, ...revisions.keys()])] : dirtySlideIds,
          admitted.kind === 'history' || admitted.kind === 'remote' || admitted.kind === 'invoke' || admitted.kind === 'insertSlide' ||
            admitted.kind === 'batch' && (Boolean(admitted.receipt?.deckSizeChanged) ||
              admitted.result?.ok === true && admitted.request.steps.some((step) => step.op === 'setSlideHidden')),
          admitted.kind === 'insertion' ? admitted.receipt : undefined,
          admitted.kind === 'batch' ? admitted.result : undefined, admitted.kind === 'font' ? admitted.fontId : undefined);
        if (admitted.kind === 'invoke') result.value.mutationResult = admitted.result;
        return faces.length ? transferable({ ...result.value, defaultFonts: faces }, result.transfer) : result;
      };
      if (activeSlideId !== previous.activeSlideId && activeSlideId !== null && hasDefaultFonts(activeSlideId)) {
        gatingFonts = true;
        const loading = requestDefaultFonts(activeSlideId);
        if (loading instanceof Promise) return loading.then(publish);
      }
      return publish();
    } catch (error) {
      if (admitted.kind === 'invoke' && admitted.method === 'acceptProposal' && error instanceof StaleProposalError) {
        return refuse('bad-target', error.targets);
      }
      if (version !== previous.version) versions.delete(version);
      version = previous.version;
      selection = previous.selection;
      kept = previous.kept;
      objectSelection = previous.objectSelection;
      artworkFrame = previous.artworkFrame;
      activeSlideId = previous.activeSlideId;
      lastEditState = previous.editState;
      if (changedSlideId !== undefined && previousRevision !== undefined) revisions.set(changedSlideId, previousRevision);
      if (!committed && throughSeq < command.seq && error instanceof Error && !isEngineTrap(error) &&
        unchanged(admitted, previous.version, previous.proposalCount)) {
        pointerRange = previous.pointerRange;
        typing = undefined;
        clearMarks();
        Object.assign(storedMarks, previous.marks);
        return refuse('invalid-payload');
      }
      failedSeq = command.seq;
      throughSeq = command.seq;
      readOnly = true;
      outcomes.set(command.seq, { seq: command.seq, status: 'refused',
        reason: 'unknown-outcome', committed: false });
      throw new CommandOutcomeUnknown(command.seq,
        `Command ${command.seq} has an unknown outcome: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  function prepareSourceLayouts(pendingSource: Uint8Array | undefined, scheduler: SessionScheduler) {
    let settle!: (result: SourceLayouts) => void;
    const result = new Promise<SourceLayouts>((resolve) => { settle = resolve; });
    const cancel = () => {
      if (!pendingSource) return;
      pendingSource = undefined;
      settle({ error: new Error('Presentation command session is disposed') });
    };
    let started = false;
    return {
      result, cancel,
      start() {
        if (started || !pendingSource) return;
        started = true;
        scheduler.schedule({
          kind: 'source-layouts', version: scheduler.version, generation: scheduler.generation,
          onStale: () => 'continue', cancel,
          run() {
            const bytes = pendingSource;
            pendingSource = undefined;
            if (!bytes) return 'done';
            try { settle({ layouts: inspectPresentationLayouts(bytes) }); }
            catch (error) {
              settle({ error });
              if (isEngineTrap(error)) throw error;
            }
            return 'done';
          },
        });
      },
    };
  }

  const handlers = {
    async decodeFontFace(_, bytes, input, wasm) {
      if (disposed) throw new Error('Presentation command session is disposed');
      await (options.initWasm ?? initWasm)(wasm);
      if (disposed) throw new Error('Presentation command session is disposed');
      const face = await sessionDecodeFontFace(bytes, input);
      return transferable(face, face.payload === undefined ? [face.font] : [face.font, face.payload]);
    },
    prefetchCoverageFonts(_, scripts, sliced, configuration) {
      const current = () => !disposed && !handle && !opening;
      if (!current() || !Array.isArray(scripts)) return;
      const coverage = scripts.filter((script): script is string => COVERAGE_SCRIPTS.has(script));
      if (!coverage.length) return;
      useFontCdn(configuration);
      const useSlices = sliced === true && slicedFacesSupported();
      void commandDefaultFontModule.load().then((fonts) => {
        if (current()) {
          fonts.prefetchCoverageFaces(coverage, (options.initWasm ?? initWasm)(), sessionFontProvider(fonts), useSlices, current);
        }
      }).catch(() => {});
    },
    readCoverageFont(_, family, text, have) {
      if (!slicedFonts || disposed || typeof family !== 'string' || typeof text !== 'string') return null;
      return deferReply(slicedFonts.read(family, text, typeof have === 'number' ? have : null).then((read) =>
        transferable(read ?? null, read?.bytes ? [read.bytes] : [])));
    },
    wholeCoverageFonts(_, have) {
      if (!slicedFonts) return [];
      return deferReply(slicedFonts.wholeFonts(have).then((faces) => transferable(faces, faces.map((face) => face.bytes))));
    },
    async openCommandEditor(this: { scheduler: SessionScheduler }, _, bytes, input) {
      if (disposed) throw new Error('Presentation command session is disposed');
      if (handle || opening) throw new Error('Presentation command session is already open');
      if (!input || typeof input.session !== 'string' || !input.session ||
        typeof input.incarnation !== 'string' || !input.incarnation ||
        (input.readOnly !== undefined && typeof input.readOnly !== 'boolean') ||
        (input.defaultFonts !== undefined && typeof input.defaultFonts !== 'boolean') ||
        (input.slicedFonts !== undefined && typeof input.slicedFonts !== 'boolean') ||
        (input.hostFontFaces !== undefined && typeof input.hostFontFaces !== 'boolean')) {
        throw new TypeError('Invalid presentation command open options');
      }
      const { fontPolicy: policy, appFontFaces } = input as FontPolicyOption;
      if (policy) {
        fontPolicy = structuredClone(policy);
        fontProvider = undefined;
        missingFontPackReported = false;
      }
      if (fontPolicy?.kind !== 'host') useFontCdn(input.fontCdn);
      hostFontFaces = input.hostFontFaces === true;
      opening = true;
      const useSlices = !fontPolicy && input.slicedFonts === true && slicedFacesSupported();
      const slicing = useSlices
        ? import('./commandSlicedFonts').then((sliced) => sliced.createSlicedFontFaces(), () => undefined) : undefined;
      try {
        const wasmReady = (options.initWasm ?? initWasm)(input.wasm);
        let openingMetafiles: Promise<void> | undefined;
        let scanned: { openingSlideMetafile: boolean; packageMetafile: boolean } | undefined;
        const scanning = import('./coverageScan').then(async (scan) => {
          const result = await scan.scanOpeningSlide(bytes, input.activeSlideIndex ?? 0);
          if (disposed) return;
          scanned = result;
          if (result.openingSlideMetafile) openingMetafiles = loadMetafiles().catch(() => {});
          else if (result.packageMetafile && !opening && !metafiles.ready()) idleMetafiles();
          if (fontPolicy?.kind === 'host') {
            if (!opening || openingFontLookupSent) return;
            for (const script of result.scripts) {
              const loading = loadHostFontFace({ kind: 'coverage', script, family: '', bold: false, italic: false }).catch(() => null);
              prefetchedCoverage.set(script, loading);
            }
          } else if (input.defaultFonts !== false && result.scripts.length) {
            void commandDefaultFontModule.load().then((fonts) => {
              if (!disposed) fonts.prefetchCoverageFaces(result.scripts, wasmReady, sessionFontProvider(fonts), useSlices, () => !disposed);
            }).catch(() => {});
          }
        }).catch(() => {});
        await wasmReady;
        if (slicing) slicedFonts = await slicing;
        if (disposed) throw new Error('Presentation command session is disposed');
        const appFonts = input.fonts && await Promise.all(input.fonts.map(async (face) => {
          const bytes = await decodeWoff2FontFace(face.bytes);
          return { ...face, bytes: bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes };
        }));
        if (disposed) throw new Error('Presentation command session is disposed');
        const source = new Uint8Array(bytes);
        handle = openPresentation(source, { clientId: input.clientId, fonts: appFonts,
          fallbackFonts: input.fallbackFonts?.map((face) => ({ ...face, bytes: new Uint8Array(face.bytes) })),
          initialUpdate: input.initialUpdate, retainSource: false });
        const context = presentationContexts.get(handle);
        if (context) {
          if (fontPolicy) context.fontPolicy = fontPolicy;
          if (appFontFaces === true) context.appFontFaces = true;
          if (fontPolicy?.kind === 'host' || context.appFontFaces) context.loadHostFontFace = loadHostFontFace;
          context.pngPictures = {
            decodeSvg: options.svgDecoder?.decodeCanvas,
            signal: options.svgDecoder?.signal,
            progress: options.pictureProgress,
            convertMetafile: convertExportMetafile,
          };
        }
        if (input.defaultFonts !== false || fontPolicy?.kind === 'host') {
          for (const face of input.fonts ?? []) suppliedFonts.push({ family: face.family, bold: face.bold, italic: face.italic });
          requestedFonts = (slideId) => presentationRequestedFontFaces(handle!, slideId);
        }
        offUpdates = handle.onUpdate((update, origin) => {
          pendingUpdates.push({ bytes: update.slice().buffer, origin });
        });
        if (input.collaboration) pipe = createPresentationCollaboration(handle, options.onPipeOutput);
        const openedMetadata = refreshMetadata();
        const index = input.activeSlideIndex ?? 0;
        if (!Number.isSafeInteger(index)) {
          throw new RangeError('Active slide index is out of range');
        }
        identity = { session: input.session, incarnation: input.incarnation };
        readOnly = input.readOnly ?? false;
        observeChanges = input.observeChanges ?? false;
        partialChanges = 'changeParts' in input && input.changeParts === true;
        initialUpdate = input.initialUpdate !== undefined;
        activeSlideId = openedMetadata.slides[Math.max(0, Math.min(index, openedMetadata.slides.length - 1))]?.id ?? null;
        handle.setUndoCaptureMode('manual');
        version = handle.version();
        projection.initialize(version);
        versions.set(version, 0);
        const content = handle.readCommandContent();
        if (!content.ok) throw new SessionFailure('message',
          `Presentation command open refused: ${content.failure.message}`, content.failure.code);
        cacheStories(content);
        for (const slide of openedMetadata.slides) revisions.set(slide.id, 0);
        const loading = !requestedFonts || activeSlideId === null ? [] : requestDefaultFonts(activeSlideId);
        const fonts = loading instanceof Promise ? await loading : undefined;
        if (disposed) throw new Error('Presentation command session is disposed');
        if (!scanned) {
          await new Promise<void>((resolve) => {
            const timer = setTimeout(resolve, 300);
            void scanning.finally(() => { clearTimeout(timer); resolve(); });
          });
          if (disposed) throw new Error('Presentation command session is disposed');
        }
        if (openingMetafiles && !metafiles.ready()) {
          await new Promise<void>((resolve) => {
            const timer = setTimeout(resolve, 3000);
            void (openingMetafiles ?? Promise.resolve()).finally(() => { clearTimeout(timer); resolve(); });
          });
        }
        if (disposed) throw new Error('Presentation command session is disposed');
        const result = ack();
        if ((scanned?.packageMetafile && !metafiles.ready()) || pendingMetafiles.size) idleMetafiles();
        const sourceBaseline = input.initialUpdate === undefined && !input.collaboration && !result.value.updates?.length;
        const recoveryUpdate = sourceBaseline ? undefined : ownedBuffer(handle.encodeStateAsUpdate());
        if (requestedFonts) loadDefaultFonts();
        const reply = transferable<PresentationSharedOpenResult>({ ...result.value, shared: projection.ack(result.value),
          slides: openedMetadata.slides, ...(openedMetadata.layouts ? { layouts: openedMetadata.layouts } : {}), size: openedMetadata.size,
          activeSlideId, frame: result.value.frame ?? null, recoveryBaseline: sourceBaseline ? 'source' : 'update',
          recoveryEngine: engineVersion(), ...(recoveryUpdate ? { recoveryUpdate } : {}),
          ...(fonts ? { defaultFonts: fonts } : {}) },
          [...result.transfer, ...(recoveryUpdate ? [recoveryUpdate] : [])]);
        sourceLayouts = prepareSourceLayouts(source, this.scheduler);
        sourceLayouts.start();
        prepareShownTexts();
        return reply;
      } catch (error) {
        dispose();
        throw error;
      } finally {
        opening = false;
        prefetchedCoverage.clear();
        if (!disposed && metafiles.ready() && pendingMetafiles.size) {
          metafileTimer = setTimeout(() => { metafileTimer = undefined; repaintMetafiles(); }, 0);
        }
      }
    },
    command(_: null, command: PresentationCommandEnvelope):
      TransferResult<PresentationCommandAck> | Promise<TransferResult<PresentationCommandAck>> {
      wholeChanges ||= asksForWholeChanges(command);
      return runCommand(command);
    },
    previewShapeRect(_, request) {
      const opened = presentation();
      if (!matches(request)) throw new Error('Presentation shape preview identity differs');
      const { basis, frame: tag, target, rect } = request;
      if (!basis || basis.epoch !== documentEpoch || basis.version !== version ||
        opened.version() !== version || !objectFrame(tag) || tag.slideId !== target?.slideId) {
        throw new Error('stale-basis');
      }
      const object = transformTarget(target);
      if (!object || object.slideId !== tag.slideId || object.shapeId !== target.shapeId) {
        throw new Error('bad-target');
      }
      if (!rect || ![rect.x, rect.y, rect.width, rect.height].every(Number.isSafeInteger) ||
        rect.width <= 0 || rect.height <= 0) throw new Error('invalid-payload');
      if (!object.rect || !object.canResize) throw new Error('unsupported');
      const displayList = new TextEncoder().encode(JSON.stringify(
        withDefaultPaintFonts(parseCommandShapeRectPreview(opened, target.slideId, target.shapeId, rect)),
      )).buffer;
      return transferable(displayList, [displayList]);
    },
    edit(_, command): TransferResult<PresentationSharedAck> | Promise<TransferResult<PresentationSharedAck>> {
      presentation();
      if (!isCommandEnvelope(command as unknown)) {
        if (!Number.isSafeInteger(command?.seq) || command.seq < 1) {
          throw new TypeError('Invalid presentation edit envelope');
        }
        return sharedAck(ack([{ seq: command.seq, status: 'refused',
          reason: 'invalid-payload', committed: false }]));
      }
      if (command.session !== identity!.session || command.incarnation !== 0) {
        const result = sharedAck(ack());
        result.value.outcomes = [{ seq: command.seq, status: 'refused', committed: false,
          reason: command.session !== identity!.session ? 'wrong-session' : 'stale-incarnation' }];
        return result;
      }
      wholeChanges ||= asksForWholeChanges(command);
      const envelope = projection.envelope(command, identity!);
      if (command.seq === throughSeq + 1) {
        if (command.basis.epoch !== documentEpoch) sharedReasons.set(command.seq, 'stale-epoch');
        else if (command.expectVersion === true && command.basis.version !== projection.version) {
          sharedReasons.set(command.seq, 'stale-version');
          envelope.basis.version = '';
        }
      }
      const result = handlers.command(null, envelope);
      return result instanceof Promise ? result.then(sharedAck) : sharedAck(result);
    },
    checkpoint() {
      throw new Error('Presentation command checkpoints are unavailable');
    },
    thumbnailFrame(_, request) {
      presentation();
      if (!matches(request)) throw new Error('Presentation command thumbnail identity differs');
      refreshTopology();
      const slideRevision = revisions.get(request.slideId);
      const base = { ...identity!, epoch: documentEpoch, slideId: request.slideId, slideRevision: slideRevision ?? 0 };
      if (slideRevision === undefined || !slideIndices.has(request.slideId)) {
        return { ...base, status: 'refused' as const, reason: 'bad-target' as const };
      }
      if (request.knownRevision === slideRevision) return { ...base, status: 'unchanged' as const };
      const result = frame(request.slideId, false);
      for (const { assetId } of result.value.media) sentMedia.add(assetId);
      return transferable({ ...base, status: 'frame' as const, frame: result.value }, result.transfer);
    },
    flushCommandEditor(_, request) {
      fence(request);
      return ack();
    },
    saveCommandEditor(_, request, options) {
      fence(request);
      const bytes = new Uint8Array(presentation().save(options)).buffer;
      const updates = pendingUpdates.splice(0);
    return transferable({ ...identity!, epoch: documentEpoch, throughSeq, version,
      ...(updates.length ? { updates } : {}), bytes }, [bytes]);
    },
    renderCommandPng(_, request, target, pngOptions) {
      fence(request);
      const opened = presentation();
      const rendered = slicedFonts ? slicedFonts.completeExport(opened).then((byFamily) =>
        opened.renderPng(target, { ...pngOptions, fonts: [...(pngOptions?.fonts ?? []), ...byFamily] }))
        : opened.renderPng(target, pngOptions ?? {});
      return pngExportReply(rendered);
    },
    accessCommandEditor(_, request, method, args) {
      fence(request);
      if (!Array.isArray(args)) throw new TypeError('Invalid access arguments');
      if (!PRESENTATION_COMMAND_ACCESS_METHODS.includes(method)) throw new TypeError('Unsupported access method');
      const opened = presentation();
      switch (method) {
        case 'replaceExportFace': {
          const family = args[0] as string;
          const bytes = args[1] as Uint8Array;
          return slicedFonts ? slicedFonts.replaceExportFace(opened, family, bytes) : opened.replaceExportFace(family, bytes);
        }
        case 'validateEdits': return readOnly ? { ok: false as const, version,
          failure: { code: 'read-only' as const, message: 'The editor is read-only' } } : opened.validateEdits(args[0] as PptxEditRequest);
        case 'layouts': {
          const inspection = sourceLayouts!;
          inspection.start();
          return deferReply(inspection.result.then((result) => {
            if ('error' in result) throw result.error;
            return result.layouts;
          }));
        }
        case 'metafileSvg':
          if (engineKind !== 'native') return deferReply(readMetafileSvg(opened, args[0] as string));
          break;
        case 'layoutSlide': return withDefaultPaintFonts(opened.layoutSlide(args[0] as number));
        case 'layoutProposalSlide': return withDefaultPaintFonts(opened.layoutProposalSlide(args[0] as string, args[1] as number));
        case 'layoutProposalDiffSlideById':
        case 'layoutProposalDiffSlide': {
          const diff = method === 'layoutProposalDiffSlideById'
            ? opened.layoutProposalDiffSlideById(args[0] as string, args[1] as string)
            : opened.layoutProposalDiffSlide(args[0] as string, args[1] as number);
          return proposalFrame(diff);
        }
      }
      const result = Reflect.apply(opened[method], opened, args) as PresentationCommandAccessResult;
      if (!(result instanceof Uint8Array)) return result;
      const bytes = new Uint8Array(result);
      return transferable(bytes, [bytes.buffer]);
    },
    checkpointCommandEditor(_, request, options) {
      fence(request);
      const bytes = ownedBuffer(presentation().save());
      const recoveryUpdate = options?.rebase ? ownedBuffer(presentation().encodeStateAsUpdate()) : undefined;
      return transferable({ ...identity!, epoch: documentEpoch, throughSeq, version,
        bytes, ...(recoveryUpdate ? { recoveryUpdate } : {}) }, recoveryUpdate ? [bytes, recoveryUpdate] : [bytes]);
    },
    prepareCommandPicture(_, request, bytes) {
      fence(request);
      if (!(bytes instanceof ArrayBuffer) || bytes.byteLength === 0 || bytes.byteLength > 8 * 1024 * 1024) throw new Error('Invalid picture bytes');
      const result = decodeTiffImage(new Uint8Array(bytes)).slice().buffer;
      return transferable(result, [result]);
    },
    readEditor(_, request, read) {
      fence(request);
      const result = presentation().readContent(read);
      const reply = ack();
      return transferable({ ...reply.value, result }, reply.transfer);
    },
  } satisfies MethodHandlers<PresentationCommandMethods & PresentationSharedMethods, null>;

  function dispose(): void {
    slicedFonts?.dispose();
    if (disposed) return;
    disposed = true;
    sourceLayouts?.cancel();
    sourceLayouts = undefined;
    if (fontTimer !== undefined) clearTimeout(fontTimer);
    if (metafileTimer !== undefined) clearTimeout(metafileTimer);
    pendingMetafiles.clear();
    cancelDefaultFontImport?.();
    defaultFonts?.dispose(); defaultFonts = undefined;
    defaultPaintFamilies.clear();
    requestedFonts = undefined;
    suppliedFonts.length = 0;
    hostFontFaces = false;
    prefetchedCoverage.clear();
    fontSlides.clear();
    const opened = handle;
    pipe?.dispose(); pipe = undefined;
    offUpdates?.(); offUpdates = undefined; pendingUpdates.length = 0;
    handle = undefined;
    metadata = undefined;
    slideIndices.clear();
    composition = undefined;
    typing = undefined;
    lastEditState = undefined;
    versions.clear();
    projection.dispose();
    outcomes.clear();
    sharedReasons.clear();
    retainedBasis = undefined;
    mutations.clear();
    storyMutations.clear();
    stories.clear();
    draftStyles.clear();
    slideStoryKeys.clear();
    objectTokens.clear();
    selections.clear();
    revisions.clear();
    sentMedia.clear();
    options.onResetMedia?.();
    frames.clear();
    layouts.clear();
    opened?.dispose();
  }

  return { handlers, policies: {
    decodeFontFace: { lane: 'interactive' },
    prefetchCoverageFonts: { lane: 'interactive' },
    readCoverageFont: { lane: 'interactive' },
    wholeCoverageFonts: { lane: 'interactive' },
    openCommandEditor: { lane: 'interactive' },
    command: (command) => ({ lane: command.kind === 'collabPipe' ? 'collab' : 'input',
      mutates: true, userInput: command.kind !== 'collabPipe' }),
    previewShapeRect: { lane: 'interactive' },
    edit: (command) => ({ lane: command.kind === 'collabPipe' ? 'collab' : 'input',
      mutates: true, userInput: command.kind !== 'collabPipe' }),
    checkpoint: { lane: 'interactive' },
    thumbnailFrame: { lane: 'interactive' },
    flushCommandEditor: { lane: 'interactive' },
    saveCommandEditor: { lane: 'interactive' },
    renderCommandPng: { lane: 'interactive' },
    readEditor: { lane: 'interactive' },
    prepareCommandPicture: { lane: 'interactive' },
    accessCommandEditor: { lane: 'interactive' },
    checkpointCommandEditor: { lane: 'interactive' },
  }, drainPipe: () => pipe?.drain(), renderSlide, fontCoverage: () => slicedFonts?.coverage, dispose };
}

/** Whether the page could not continue the deck it holds, and wants every further change whole. */
function asksForWholeChanges(command: unknown): boolean {
  return (command as { wholeChanges?: unknown } | undefined)?.wholeChanges === true;
}

function storyKey(value: PptxStoryTarget): string {
  return JSON.stringify([value.slideId, value.shapeId, value.storyId]);
}

function commonEnds(source: string, target: string): [number, number] {
  let prefix = 0;
  const length = Math.min(source.length, target.length);
  while (prefix < length && source[prefix] === target[prefix]) prefix += 1;
  if (!boundary(source, prefix) || !boundary(target, prefix)) prefix -= 1;
  let suffix = 0;
  while (suffix < length - prefix && source[source.length - suffix - 1] === target[target.length - suffix - 1]) {
    suffix += 1;
  }
  if (!boundary(source, source.length - suffix) || !boundary(target, target.length - suffix)) suffix -= 1;
  return [prefix, suffix];
}

/** A slide number can be shown with more digits than the text holds: then no key passes the end of that text, and End,
 *  Up and Down stay in their paragraph. */
function withinText(geometry: CommandHitGeometryIndex, { text, paragraphs }: PptxStoryText, from: PresentationCommandSelection,
  moved: PresentationCommandSelection, motion: PresentationCommandMotion, extend: boolean): PresentationCommandSelection {
  if ((motion === 'nextCell' || motion === 'previousCell') && moved.storyId !== from.storyId) {
    return { ...moved, focus: text.length, affinity: text.length ? 'upstream' : 'downstream' };
  }
  let limit = text.length;
  if ((motion === 'lineEnd' || motion === 'up' || motion === 'down') && moved.focus !== from.focus) {
    const entry = findLine(geometry, moved);
    const lines = [...geometry.lines.values()].find((story) => entry && story.includes(entry));
    if (entry && lines && lines[lines.length - 1]!.line.end > text.length) {
      // Paragraphs are one offset apart; the lines of one paragraph follow each other without a gap.
      const paragraph = motion === 'lineEnd' ? paragraphs.findIndex(({ end }) => from.focus <= end)
        : lines.slice(1, lines.indexOf(entry) + 1).filter(({ line }, at) => line.start > lines[at]!.line.end).length;
      limit = paragraphs[paragraph]?.end ?? limit;
    }
  }
  let focus = Math.min(moved.focus, limit);
  if (!boundary(text, focus)) focus -= 1;
  if (focus === moved.focus) return moved;
  return { ...moved, anchor: extend || moved.anchor !== moved.focus ? moved.anchor : focus, focus, affinity: 'downstream' };
}

function boundary(text: string, offset: number): boolean {
  return Number.isSafeInteger(offset) && offset >= 0 && offset <= text.length &&
    !(offset > 0 && offset < text.length && text.charCodeAt(offset - 1) >= 0xd800 &&
      text.charCodeAt(offset - 1) <= 0xdbff && text.charCodeAt(offset) >= 0xdc00 &&
      text.charCodeAt(offset) <= 0xdfff);
}

function validText(value: unknown): value is string {
  if (typeof value !== 'string') return false;
  for (const character of value) {
    const point = character.codePointAt(0)!;
    if (!(point === 9 || point === 10 || point === 13 || (point >= 0x20 && point <= 0xd7ff) ||
      (point >= 0xe000 && point <= 0xfffd) || point >= 0x10000)) return false;
  }
  return true;
}

function validBullet(value: unknown): value is ParagraphBullet {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const bullet = value as Record<string, unknown>;
  switch (bullet.type) {
    case 'none': return true;
    case 'character': return typeof bullet.value === 'string' && bullet.value.trim() !== '' && [...bullet.value].length <= 8;
    case 'autoNumber': return /^(?:(?:alpha|roman)(?:Lc|Uc)(?:ParenBoth|ParenR|Period)|arabic(?:ParenBoth|ParenR|Period|Plain))$/.test(String(bullet.scheme)) &&
      (bullet.startAt === undefined || Number.isInteger(bullet.startAt) && Number(bullet.startAt) >= 1 && Number(bullet.startAt) <= 32_767);
    default: return false;
  }
}

function validStyle(value: unknown): value is TextStyle | undefined {
  if (value === undefined) return true;
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const underlines = ['none', 'words', 'sng', 'dbl', 'heavy', 'dotted', 'dottedHeavy',
    'dash', 'dashHeavy', 'dashLong', 'dashLongHeavy', 'dotDash', 'dotDashHeavy',
    'dotDotDash', 'dotDotDashHeavy', 'wavy', 'wavyHeavy', 'wavyDbl'];
  return Object.entries(value as Record<string, unknown>).every(([key, entry]) => {
    if (!['bold', 'italic', 'fontFamily', 'underline', 'strike', 'color', 'fontSizePt', 'spacingPt', 'baselinePct'].includes(key)) return false;
    if (entry === undefined) return true;
    switch (key) {
      case 'bold':
      case 'italic': return typeof entry === 'boolean';
      case 'fontFamily': return validText(entry);
      case 'strike': return typeof entry === 'string' && ['noStrike', 'sngStrike', 'dblStrike'].includes(entry);
      case 'underline': return typeof entry === 'string' && underlines.includes(entry);
      case 'color': return typeof entry === 'string' && /^#?[0-9a-f]{6}$/i.test(entry);
      case 'fontSizePt': return typeof entry === 'number' && Number.isFinite(entry) && entry >= MIN_FONT_SIZE_PT && entry <= MAX_FONT_SIZE_PT;
      case 'spacingPt': return typeof entry === 'number' && Number.isFinite(entry) && Math.abs(entry) <= 4000;
      case 'baselinePct': return typeof entry === 'number' && Number.isFinite(entry) &&
        entry * 1000 >= -2147483648 && entry * 1000 <= 2147483647;
      default: return false;
    }
  });
}

function validTextAnchor(value: unknown): boolean {
  return value == null || value === 't' || value === 'ctr' || value === 'b';
}

function validShapeRectBase(rect: unknown): rect is ShapeRect {
  if (!rect || typeof rect !== 'object' || Array.isArray(rect)) return false;
  const candidate = rect as ShapeRect;
  return [candidate.x, candidate.y, candidate.width, candidate.height].every(Number.isSafeInteger) &&
    candidate.width > 0 && candidate.height > 0;
}
