/// <reference lib="webworker" />

import { docxInputText } from '../../../../shared/docxText';
import { isEngineTrap, nativeBudgetFailure } from '../../../../shared/office-session/trap';
import { isCellHasNoStoryRefusal } from './cellRefusal';
import { isLockedContentRefusal } from './lockedControls';
import { resolveReservations, validReservationsPayload, type DocxResolvedReservations } from './reservations';
import { readParsedToolbarMetadata, readResidentToolbarMetadata, type DocxToolbarMetadata } from './residentToolbarMetadata';
import { readResidentRangeHighlights } from './residentRangeHighlights';
import {
  releaseResidentCaretQueries, releaseResidentDisplayListQueries, residentCaretQueries, residentDisplayListQueries,
} from './residentDisplayListQueries';
import { readResidentCommentLiveness, readResidentReviewComments, readResidentReviewSnapshot, readReviewTarget } from './residentReview';
import { rememberReviewCards, rememberReviewList } from './residentReviewLists';
import { createResidentCollaboration, readResidentCollaborationState, readResidentPresence } from './residentCollaboration';
import { stateVectorClock } from '../collaboration/protocol';
import { LAYOUT_META_VERSION, type LayoutMetaV1, type RetainedLayoutMeta } from './layoutMeta';
import { isCommandOutcomeUnknownError } from '../../../../shared/office-session/commands/types';
import { isTransferResult, type TransferResult } from '../../../../shared/office-session/protocol';
import { SessionFailure } from '../../../../shared/office-session/types';
import { buildCommandFrame, exactFrameBuffer, packResidentFrame } from './residentCommandFrame';
import { createResidentCommandHost, isSelectionStepCommand } from './residentCommandHost';
import { createResidentDocxCommandHooks, holdsWords } from './residentCommandActions';
import { readDocxSelectionFocus, releaseResidentSelectionReads } from './residentCommandSelection';
import { currentSelectionRange, readCommandStickyPosition, readCommandStickyRange } from './residentCommandAnchors';
import { selectedShape, shapeRefusal } from './shapeDraft';
import { projectCommandEchoContext } from './residentCommandViewProjection';
import { EchoGlyphSources, type EchoGlyphEngine } from './residentEchoGlyphSource';
import { echoBackgroundPage, stageCommandPresentation } from './residentCommandPresentation';
import { StagedEchoPages } from './residentStagedEcho';
import { registerCommandFonts } from './residentCommandFonts';
import { residentSourceMetadata, validateResidentSource, type DocxSourceOpenRequest, type DocxSourcePreviewOptions } from './residentSource';
import { decodeDocxHostJson } from './yrsSessionFacade';
import { extractEmbeddedFontFaces, getEmbeddedFontFaces, type EmbeddedFontFace } from '../utils/embeddedFonts';
import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { fetchStoredBitmap, residentMediaImages } from './residentMediaImages';
import { commandMayNeedNewFonts, ResidentSessionFonts, type DocxFontEnvironment } from './residentFontEnvironment';
import type {
  DocxCommandApplyContext,
  DocxCommandAck,
  DocxCommandEnvelope,
  DocxCommandFramePayload,
  DocxCommandPageIdentity,
  DocxCommandReply,
  DocxCommandSelection,
  DocxFrameReservations,
  DocxNavigationIntent,
  DocxSelectionPointIntent,
  DocxCommandHooksFactory,
  DocxCommandHost,
  DocxCommandInitRequest,
  DocxCommandViewportRequest,
  DocxHostImage,
  DocxSvgMedia,
  PreparedDocxCommand,
  DocxWorkerCommandEngine,
} from './residentCommandProtocol';
import type { CollaborationCursor } from '../collaboration/types';
import type { Comment } from '../types/content';
import type { YrsLoc, YrsRegionLayoutProgress, YrsRenderEnv, YrsResidentCaretRect, YrsResidentWorkerSnapshot, YrsSelectionContext } from './index';
import { caretAtEdge } from '../layout/render/caretEdge';
import { createDisplayListQueries, onDisplayListQuerySourceFailure } from '../layout/render/displayListQueries';
import { canvasPageStack } from '../layout/render/canvasPageMetrics';
import {
  createResidentEngineSession,
  type ResidentEngineSession,
} from './residentEngineSession';
import { finalPreviewDisplayWindow, finalPreviewPageCount } from './previewDisplayWindow';
import { decodePackedFontFace, preloadEditWasm, preloadEditWasmFrom } from './wasm/index';
import { shipsWasmAsset } from '../wasm/assetEdit';
import { engineKind } from '../wasm/engineEdit';
import { copyDecodedFace, fontBytes } from '../../../../shared/office-session/fontDecoder';
import {
  glyphsByFont, ResidentProgressiveFonts, type ProgressiveFontSpec, type SharedOutlineFaces,
} from './residentProgressiveFonts';
import {
  createProposalRegistry,
  proposalRevisionPreview,
  type DocxProposalRegistry,
  type DocxProposalRequest,
  type DocxProposalResult,
} from './proposals';
import {
  computeAnchorTargetGeometry,
  computeProposalGeometryMirror,
  hiddenRanges,
  resolveAnchorTarget,
  resolveNavigationTarget,
} from './proposalGeometry';
import { findBodyMatches } from './findMatches';
import { readResidentSearch, residentBodyPositions } from './residentSearch';
import type { ResidentSaveRecord } from './residentSave';
import { proposalProjectionStories } from './dirtyProjectionStories';
import { findParagraphs } from './findParagraphs';
import { DisplayPositionIndex } from './displayPositionIndex';
import { resolveYrsPointPosition } from './pointPosition';
import { readResidentPointer } from './residentPointerRead';
import { readCommentInsertionRange } from './residentCommentProjection';
import { partMetadata } from './residentParts';
import { readControlHandles } from './residentControls';
import { readResidentProperties } from './residentProperties';
import { readResidentFrameGeometry, readResidentCellSelectionRects, selectsImage } from './residentObjectGeometry';
import { cellSelectionContainsCaret } from './cellSelectionFormatting';
import { cellSelectionHeadPosition, readCellSelection, rootOf, shownStory } from './residentCommandTableSelection';
import {
  resolveBookmarkPosition,
  resolveBookmarkTarget,
  resolveCommentTarget,
  resolveParagraphTarget,
  resolveRevisionTarget,
  resolveSelectionInfo,
  resolveSelectionText,
  resolveSelectionUnit,
} from './viewerSelection';
import { readAdjacentRevision, readSidebar, readOutlineHeadings } from './sidebarReads';
import { clipboardTablePayload, readClipboardSlice } from './clipboardFragment';
import { isTableUnavailableRefusal, isUnavailableTablePayload, tableUnavailableError } from './tableUnavailable';
import { storyOffsetForLoc, tableAnchors } from './storyPlainText';
import { createResidentScheduler, type SchedulerMessage } from './residentScheduler';
import { hasCachedYrsSidebarProjection } from '../layout/render/yrsSidebarProjection';
import {
  presentOffscreenPageBackBuffer,
  presentOffscreenPageBackBufferWithCaret,
  rasterizeDisplayPageToBackBuffer,
  releaseOffscreenPageCanvas,
} from '../layout/render/canvasBackend';
import {
  applyFrameDelta,
  applyFrameDeltaOwned,
  decodeFrameDelta,
  retainedFramePageById,
  type RetainedFrame,
} from '../layout/render/frameDelta';
import { GlyphCache } from '../../../../shared/glyphCache';
import { wasmModuleMemories } from '../wasm/loadWasmAsset';
import { saveWarmupPolicy, type SaveWarmupPolicy } from './saveWarmupPolicy';
import {
  encodeDisplayListFrameExtras,
  loadRustDisplayListQueryEngine,
  loadedRustDisplayListQueryEngine,
  type DisplayListBuildInputs,
} from '../layout/render/rustDisplayList';
import {
  RESIDENT_HOST_MODULE_WAIT_MS,
  type DocxEngineWorkerHostModule,
  type DocxEngineWorkerRequest,
  type DocxEngineWorkerResponse,
} from './residentEngineWorkerProtocol';
import {
  residentCaretDeviceRect,
  residentCaretSnapshotForFrame,
  type ResidentCaretPaintStyle,
} from './residentCaret';


let scope: DedicatedWorkerGlobalScope;
let resolveHostEditModule: (module: WebAssembly.Module | null) => void;
let hostEditModule = nextHostEditModule();
let session: ResidentEngineSession | null = null;
let collaboration: ReturnType<typeof createResidentCollaboration> | null = null;
let commandHost: DocxCommandHost | null = null;
/** The saves that wrote into the document, marking paragraph ids as saved. */
let writingSaves = 0;
const deferredSelectionFrames = new WeakSet<DocxCommandAck>();
let releaseCommandHost: (() => void) | null = null;
let commandQueries: ((frame: RetainedFrame, version: string) => ReturnType<typeof createDisplayListQueries>) | null = null;
let commandInit: DocxCommandInitRequest | null = null;
/** Pictures the host decoded because this worker cannot (SVG), by media token and by data URL. */
const hostImages = new Map<string, ImageBitmap>();
/** The opened document's SVG pictures: data URL by media token. */
let svgMediaUrls = new Map<string, string>();

function adoptHostImages(images: readonly DocxHostImage[] | undefined): void {
  const displaced = new Set<ImageBitmap>();
  // A document opened without media tokens names its pictures by data URL.
  for (const { source, image } of images ?? []) {
    for (const key of [source, svgMediaUrls.get(source)]) {
      if (key === undefined) continue;
      const previous = hostImages.get(key);
      if (previous && previous !== image) displaced.add(previous);
      hostImages.set(key, image);
    }
  }
  const kept = new Set(hostImages.values());
  for (const image of displaced) if (!kept.has(image)) image.close();
}

function closeHostImages(): void {
  for (const image of new Set(hostImages.values())) image.close();
  hostImages.clear();
  svgMediaUrls = new Map();
}
/** The bound command session's layout owner, through which every command layout runs. */
interface CommandLayout {
  /** Pages of the certified prefix the whole layout has not replaced yet, or null. */
  certifiedPages(): number | null;
  /** The document version the certified prefix lays out, or null. */
  certifiedVersion(): string | null;
  begin(): YrsRegionLayoutProgress;
  resume(blocks: number): YrsRegionLayoutProgress;
  /** Finishes a certified prefix's layout now; false when there is none. */
  complete(): boolean;
}
let commandLayout: CommandLayout | null = null;
let sessionFonts: ResidentSessionFonts | null = null;
let commandHooksFactory: DocxCommandHooksFactory | null = null;
let commandFrameChanges: {
  pages: Set<number>; updates: Uint8Array[];
  /** Host-decoded pictures arrived: every displayed page rasterizes again. */
  repaintPictures?: boolean;
  causes?: Set<'selection' | 'other'>;
  selectionFrames?: Uint8Array[];
  publishedGeometry?: {
    frameEpoch: number; docEpoch: number; layoutEpoch: number; documentVersion: string;
    layoutRevision: number; layoutInput: string; extras: string; pixelRatio: number;
    provisional: boolean; parts: ReturnType<ResidentEngineSession['partGeometry']>;
    /** Main holds object geometry for this frame; `selectedImage` when a picture in it is selected. */
    objects: boolean; selectedImage: boolean;
  };
  selectionContext?: boolean;
  /** The document changed outside a command and its layout has not followed yet. */
  layoutStale?: boolean;
  viewport?: DocxCommandViewportRequest;
  window?: [number, number];
  reviewFrame?: { frameEpoch: number; previewVersion: number };
  echoRaster?: { pageId: string; pixelRatio: number };
  layoutPreviewVersion?: number;
} | null = null;

export function setResidentCommandHooksFactory(factory: DocxCommandHooksFactory): void {
  commandHooksFactory = factory;
}

let queryParseFailures = 0;
const queryParseFailureVersions = new WeakMap<RetainedFrame, string>();

function reportQueryParseFailure(frame: RetainedFrame, version: string, error: unknown): void {
  const key = `${frame.docEpoch}:${frame.layoutEpoch}:${frame.frameEpoch}:${layoutRevision}:${version}`;
  if (queryParseFailureVersions.get(frame) === key) return;
  queryParseFailureVersions.set(frame, key);
  console.error('[docx] display-list query parse failure', {
    error: error instanceof Error ? error.message : String(error), queryParseFailures: ++queryParseFailures,
  });
}

function buildPreviewLayoutInput(
  source: string, layoutWithRegions: boolean, preview: ReturnType<typeof proposalRevisionPreview>,
): string {
  const input = JSON.parse(source);
  const owner = layoutWithRegions ? input : input.workerOwned;
  if (preview !== undefined || owner.renderEnv?.revisionPreview !== undefined) {
    owner.renderEnv = { ...owner.renderEnv };
    if (preview) owner.renderEnv.revisionPreview = preview;
    else delete owner.renderEnv.revisionPreview;
  }
  return JSON.stringify(input);
}

function bindResidentCommands(init: DocxCommandInitRequest): DocxCommandHost {
  if (!session) throw new Error('Document worker is not initialized');
  if (!commandHooksFactory) throw new Error('Worker command hooks are not installed');
  releaseCommandHost?.();
  releaseCommandHost = null;
  writingSaves = 0;
  const engine = session;
  if (init.rasterScale !== undefined) setCommandRasterScale(init.rasterScale);
  init.layoutInput = resolveLayoutReservationInput(engine, init.layoutInput, true);
  const input = JSON.parse(init.layoutInput || '{}');
  const recoveredReservations = init.recoveryState?.layoutReservations;
  if (recoveredReservations) {
    input.renderEnv = { ...input.renderEnv, reservations: recoveredReservations.values };
    init.layoutInput = JSON.stringify(input);
  }
  let layoutInput = init.layoutWithRegions ? init.layoutInput : JSON.stringify({
    ...input, measured: [], retainOnly: true,
    workerOwned: { bodyStory: 'body', renderEnv: input.renderEnv, measurement: input.measurement },
    workerHeadersFooters: JSON.parse(init.extras).headersFooters,
  });
  if (!init.layoutWithRegions) engine.layoutDocumentJson(layoutInput);
  let layoutDirty = !init.layoutWithRegions;
  let appliedReservations: DocxFrameReservations | undefined = recoveredReservations?.set;
  let laidOutReservations: DocxFrameReservations | undefined;
  sessionFonts?.dispose();
  const fonts = new ResidentSessionFonts(engine, scope.fonts);
  sessionFonts = fonts;
  const preparedFonts = new WeakMap<PreparedDocxCommand, Awaited<ReturnType<ResidentSessionFonts['prepare']>>>();
  const registry = proposals ??= createProposalRegistry(engine.proposalEngine);
  let layoutPreviewVersion = registry.snapshot().previewVersion;
  let prefix: { pages: number; documentWidth?: number; version: string } | null = null;
  let certify = false;
  const dropPrefix = () => {
    prefix = null;
    incompleteLayout = null;
    clearProvisionalFinalPages();
    selectionLayout = undefined;
  };
  let previewInput: { key: readonly [source: string, layoutWithRegions: boolean, preview: string]; input: string } | undefined;
  const layoutWithPreview = () => {
    laidOutReservations = appliedReservations;
    const { layoutWithRegions } = init;
    const source = layoutWithRegions ? init.layoutInput : layoutInput;
    const snapshot = registry.snapshot();
    const preview = proposalRevisionPreview(snapshot);
    const previewKey = preview === undefined ? '' : JSON.stringify(preview);
    if (previewInput?.key[0] !== source || previewInput.key[1] !== layoutWithRegions || previewInput.key[2] !== previewKey) {
      previewInput = {
        key: [source, layoutWithRegions, previewKey],
        input: buildPreviewLayoutInput(source, layoutWithRegions, preview),
      };
    }
    if (layoutWithRegions) engine.layoutDocumentWithRegionsAfterEdit(previewInput.input);
    else engine.layoutDocumentJson(previewInput.input);
    layoutPreviewVersion = snapshot.previewVersion;
    if (commandFrameChanges) {
      commandFrameChanges.layoutPreviewVersion = layoutPreviewVersion;
      commandFrameChanges.layoutStale = false;
    }
  };
  const relayout = (step?: 'initial' | 'complete' | 'begin' | 'resume', blocks = ALL_BLOCKS) => {
    if (step === 'begin' || step === 'resume') {
      if (step === 'begin') laidOutReservations = appliedReservations;
      const progress = step === 'begin'
        ? engine.beginRegionLayout(init.layoutInput) : engine.resumeRegionLayout(blocks);
      if (progress.layoutJson !== undefined) {
        dropPrefix();
        certify = true;
        layoutDirty = true;
      }
      return progress;
    }
    if (step === 'initial') {
      laidOutReservations = appliedReservations;
      const laid = engine.layoutDocumentWithRegionsExactPrefixRetained(init.layoutInput,
        Math.max(init.provisionalPages ?? 0, init.displayWindow?.[1] ?? 0));
      if (laid.provisional) {
        prefix = { pages: laid.pages, documentWidth: laid.documentWidth, version: engine.proposalEngine.version() };
        provisionalFinalPages = laid.pages;
        incompleteLayout = { layoutInput: init.layoutInput, workerAuthoritative: true, extras: init.extras };
      }
      retainedLayoutVersion = prefix ? null : engine.proposalEngine.version();
      layoutReady = true;
      layoutDirty = true;
      return;
    }
    if (prefix) supersedeSlicedCompletion();
    if (step === 'complete') {
      laidOutReservations = appliedReservations;
      if (init.layoutWithRegions) engine.layoutDocumentWithRegionsRetained(init.layoutInput);
      else engine.layoutDocumentJson(layoutInput);
      certify = true;
    } else {
      layoutWithPreview();
      retainedLayoutVersion = engine.proposalEngine.version();
    }
    if (prefix) dropPrefix();
    layoutDirty = true;
  };
  const presentLayout = (): Pick<DocxCommandFramePayload, 'layoutProvisional' | 'finalizedPages' | 'documentWidth'> => {
    if (prefix) {
      return { layoutProvisional: true, finalizedPages: prefix.pages,
        ...(prefix.documentWidth === undefined ? {} : { documentWidth: prefix.documentWidth }) };
    }
    if (certify) {
      retainedLayoutVersion = engine.proposalEngine.version();
      certify = false;
    }
    return {};
  };
  let selectionLayout: { version: string; frame: RetainedFrame } | undefined;
  let selectionPage: DocxCommandPageIdentity | undefined;
  let selectionNavigation: {
    focus: YrsLoc; direction: 'up' | 'down'; distance?: number; queryFrame?: { frame: RetainedFrame; version: string };
  } | undefined;
  let selectionQueries: {
    frame: RetainedFrame; frameEpoch: number; layoutRevision: number; version: string;
    queries: ReturnType<typeof createDisplayListQueries>;
  } | undefined;
  const queriesFor = (frame: RetainedFrame, version: string) => {
    if (selectionQueries?.frame !== frame || selectionQueries.frameEpoch !== frame.frameEpoch ||
      selectionQueries.layoutRevision !== layoutRevision || selectionQueries.version !== version) {
      selectionQueries = {
        frame, frameEpoch: frame.frameEpoch, layoutRevision, version,
        queries: residentCaretQueries(engine, frame),
      };
    }
    return selectionQueries.queries;
  };
  const readSelectionFrame = () => {
    const version = engine.proposalEngine.version();
    if (layoutDirty || !retainedFrame) {
      if (!selectionLayout || selectionLayout.version !== version) {
        const extras = JSON.stringify({
          ...JSON.parse(init.extras), headersFooters: JSON.parse(engine.retainedHeadersFootersJson() ?? 'null'),
        });
        selectionLayout = { version, frame: applyFrameDelta(null, decodeFrameDelta(engine.buildDisplayListFrame(extras, 0))) };
      }
      return selectionLayout;
    }
    return { frame: retainedFrame, version };
  };
  const selectionPageOf = (selected: DocxCommandSelection['focus'], limit = Infinity): number | undefined => {
    const at = selected.sticky
      ? engine.resolveStickyPosition({ story: selected.story, encoded: selected.sticky }) : selected;
    if (!at || (at.story !== 'body' && !at.story.startsWith('body:'))) return undefined;
    const position = displayPositionIndex(engine).positionOf(at, 'body');
    if (position === null) return undefined;
    const { frame: selectedFrame, version } = readSelectionFrame();
    let frame = selectedFrame;
    if (prefix && limit === prefix.pages) {
      const pages = frame.pages.filter(({ page, pageIndex }) => pageIndex < limit && page.unbuilt &&
        page.positionSpan && position >= page.positionSpan[0] && position <= page.positionSpan[1])
        .map(({ pageIndex }) => pageIndex);
      if (pages.length) {
        frame = applyFrameDelta(frame, decodeFrameDelta(engine.buildDisplayPagesFrame(pages, frame.frameEpoch)));
        if (layoutDirty || !retainedFrame) selectionLayout = { version, frame };
        else retainedFrame = frame;
        for (const page of pages) commandFrameChanges?.pages.add(page);
      }
    }
    const queries = queriesFor(frame, version);
    const forward = queries.rangeRects(position, position + 1).find((rect) =>
      rect.height > 0 && rect.pageIndex < limit && frame.pages[rect.pageIndex] && !frame.pages[rect.pageIndex]!.page.unbuilt);
    if (forward) return forward.pageIndex;
    const paragraph = engine.geometryReader.locateParagraph(at.story, at.paraId);
    if (at.offset !== paragraph.end - paragraph.start) return undefined;
    const caret = queries.caretRect(position);
    return caret && caret.height > 0 && caret.pageIndex < limit && frame.pages[caret.pageIndex] &&
      !frame.pages[caret.pageIndex]!.page.unbuilt ? caret.pageIndex : undefined;
  };
  const baseHooks = commandHooksFactory(engine, init, {
    getLayoutReservations() {
      return (JSON.parse(init.layoutInput) as { renderEnv?: YrsRenderEnv }).renderEnv?.reservations ?? null;
    },
    setRenderEnvironment(environment, set) {
      if (set !== undefined) appliedReservations = set ?? (appliedReservations && { version: appliedReservations.version, key: null });
      const input = JSON.parse(init.layoutInput);
      input.renderEnv = { ...input.renderEnv, ...environment };
      init.layoutInput = JSON.stringify(input);
      if (!init.layoutWithRegions) {
        const layout = JSON.parse(layoutInput);
        layout.workerOwned.renderEnv = { ...layout.workerOwned.renderEnv, ...environment };
        layoutInput = JSON.stringify(layout);
      }
    },
    supportsFontEnvironment: true,
    proposals: registry,
    collaboration: collaboration !== null,
    readSelectionLayout() {
      const { version, frame: selectedFrame } = readSelectionFrame();
      let frame = selectedFrame;
      const target = selectionPage;
      const pages = new Set<number>();
      const installSelectionFrame = (bytes: Uint8Array) => {
        frame = applyFrameDelta(frame, decodeFrameDelta(bytes));
        if (layoutDirty || !retainedFrame) selectionLayout = { version, frame };
        else {
          retainedFrame = frame;
          if (commandFrameChanges) (commandFrameChanges.selectionFrames ??= []).push(bytes);
          if (commandFrameChanges) commandFrameChanges.reviewFrame = { frameEpoch: frame.frameEpoch, previewVersion: layoutPreviewVersion };
        }
      };
      const buildPages = () => {
        if (!pages.size) return;
        installSelectionFrame(engine.buildDisplayPagesFrame([...pages].sort((a, b) => a - b), frame.frameEpoch));
        for (const page of pages) commandFrameChanges?.pages.add(page);
        pages.clear();
      };
      if (target) {
        const page = retainedPageByKey(frame, target.pageId)
          ?? frame.pages[Math.max(0, Math.min(frame.pages.length - 1, Math.trunc(target.pageIndex)))];
        if (page?.page.unbuilt) pages.add(page.pageIndex);
      }
      if (selectionNavigation) {
        const { focus, direction, distance } = selectionNavigation;
        const root = focus.story === 'body' || focus.story.startsWith('body:') ? 'body'
          : focus.story.split(':').slice(0, 2).join(':');
        const position = displayPositionIndex(engine).positionOf(focus, root);
        if (position !== null && root === 'body') {
          const queryFailed = () => {
            const state = queriesFor(frame, version).sourceState?.();
            if (state?.status !== 'error') return false;
            reportQueryParseFailure(frame, version, state.error);
            return true;
          };
          let atTextEnd: boolean | undefined;
          const trailingCaretOnPage = (pageIndex: number) => {
            if (atTextEnd === undefined) {
              const paragraph = engine.geometryReader.locateParagraph(focus.story, focus.paraId);
              atTextEnd = focus.offset === paragraph.end - paragraph.start;
            }
            const queries = queriesFor(frame, version);
            let rect = atTextEnd && position > 0
              ? queries.rangeRectsOnPages?.(position - 1, position, pageIndex, pageIndex).at(-1)
              : undefined;
            if (!rect && atTextEnd && queryFailed()) {
              rect = queries.visualLinesOnPage(pageIndex).filter((line) =>
                line.paraId === focus.paraId && line.from < position && line.to === position).at(-1);
            }
            return rect && rect.height > 0 ? caretAtEdge(rect, 'end') : null;
          };
          let caret = queriesFor(frame, version).caretRect(position);
          let failed = queryFailed();
          if (!caret || caret.height <= 0 || frame.pages[caret.pageIndex]?.page.unbuilt) {
            for (const { page, pageIndex } of frame.pages) {
              if (page.unbuilt) continue;
              const trailing = trailingCaretOnPage(pageIndex);
              if (trailing) { caret = trailing; break; }
            }
          }
          if (!caret || caret.height <= 0 || frame.pages[caret.pageIndex]?.page.unbuilt) {
            const candidates = new Set<number>();
            if (caret && frame.pages[caret.pageIndex]?.page.unbuilt) candidates.add(caret.pageIndex);
            for (const { page, pageIndex } of frame.pages) {
              if (page.unbuilt && page.positionSpan &&
                position >= page.positionSpan[0] && position <= page.positionSpan[1]) candidates.add(pageIndex);
            }
            const probePage = candidates.values().next().value ?? -1;
            failed = queryFailed() || failed;
            let probes = 0;
            for (const pageIndex of candidates) {
              if (failed && probes >= 2) break;
              if (failed && probes > 0 && pageIndex !== probePage + 1) continue;
              probes += 1;
              installSelectionFrame(engine.buildDisplayPagesFrame([pageIndex], frame.frameEpoch));
              caret = queriesFor(frame, version).caretRect(position);
              if (!caret || caret.height <= 0 || frame.pages[caret.pageIndex]?.page.unbuilt) {
                caret = trailingCaretOnPage(pageIndex) ?? caret;
              }
              failed = queryFailed() || failed;
              if (caret && caret.height > 0 && !frame.pages[caret.pageIndex]?.page.unbuilt && caret.pageIndex === pageIndex) {
                commandFrameChanges?.pages.add(pageIndex);
                break;
              }
              const released = engine.releaseDisplayPagesFrame([pageIndex], frame.frameEpoch);
              if (released === null) throw new Error('Caret probe page could not be released');
              installSelectionFrame(released);
              if (caret && caret.height > 0 && !frame.pages[caret.pageIndex]?.page.unbuilt) break;
            }
          }
          if (caret && caret.height > 0 && !frame.pages[caret.pageIndex]?.page.unbuilt) {
            if (distance !== undefined) {
              const rasterScale = offscreenDpr * offscreenZoom;
              const boxes = canvasPageStack(frame.pages.map(({ page }) => page), { scale: { rasterScale, unitScale: rasterScale } });
              const entries = frame.pages.map(({ pageIndex }, index) => {
                const { top, height } = boxes[index]!;
                return { pageIndex, top, bottom: top + height };
              });
              const origin = entries[caret.pageIndex]!.top + caret.y + caret.height / 2;
              const target = origin + (direction === 'down' ? distance : -distance);
              const gap = (entry: typeof entries[number]) => Math.max(entry.top - target, 0, target - entry.bottom);
              const targetPage = entries.reduce((nearest, entry) => gap(entry) < gap(nearest) ? entry : nearest);
              const lookahead = targetPage.pageIndex + (direction === 'down' ? 1 : -1);
              for (const pageIndex of [targetPage.pageIndex, lookahead]) {
                if (frame.pages[pageIndex]?.page.unbuilt) pages.add(pageIndex);
              }
            } else {
              const neighbour = caret.pageIndex + (direction === 'up' ? -1 : 1);
              if (frame.pages[neighbour]?.page.unbuilt) pages.add(neighbour);
            }
          }
        }
      }
      buildPages();
      if (selectionNavigation) selectionNavigation.queryFrame = { frame, version };
      return { frame, layoutRevision, rasterScale: offscreenDpr * offscreenZoom };
    },
  });
  const changes: NonNullable<typeof commandFrameChanges> = {
    causes: new Set(['other']), pages: new Set<number>(), updates: [], layoutPreviewVersion, layoutStale: init.recoveryState !== undefined,
  };
  const wrapped = collaboration?.wrap(baseHooks) ?? baseHooks;
  const hooks = { ...wrapped, ...(wrapped.end ? { end: () => ({ ...wrapped.end!(), saves: writingSaves }) } : {}), ...(wrapped.recoveryState ? {
    recoveryState: () => ({
      ...wrapped.recoveryState!(),
      comments: engine.commentRecoveryState?.(),
      layoutReservations: {
        values: (JSON.parse(init.layoutInput) as { renderEnv?: YrsRenderEnv }).renderEnv?.reservations ?? {},
        set: appliedReservations,
      },
    }),
  } : {}) };
  const applyCommand = hooks.apply;
  const shownTextSettings = () => {
    const env = JSON.parse(init.layoutInput).renderEnv;
    return [env?.showHiddenText === true, env?.trackedChangeAppearance === 'word'].join(',');
  };
  /** Whether text in the style at the caret is measured without its own face, by a stand-in or not at all. */
  const lacksFace = ({ bold, italic, fontFamily }: Pick<YrsSelectionContext, 'bold' | 'italic' | 'fontFamily'>) => {
    const { fontChains = {}, standInFonts = [] } = (JSON.parse(init.layoutInput) as {
      measurement?: { fontChains?: Record<string, unknown>; standInFonts?: string[] };
    }).measurement ?? {};
    const style = `|${bold === true ? 1 : 0}|${italic === true ? 1 : 0}`;
    const standIns = new Set(standInFonts);
    const own = Object.keys(fontChains).filter(key => /\|[01]\|[01]$/.test(key) && !standIns.has(key));
    if (!fontFamily && !own.length) return style !== '|0|0';
    // Text without a family of its own takes one from its styles, which the caret does not name.
    const families = fontFamily ? [fontFamily.toLowerCase()] : own.map(key => key.slice(0, -style.length));
    return families.some(family => !own.includes(family + style));
  };
  let typedStyle: string | undefined;
  hooks.apply = async (prepared, context) => {
    const { kind, payload } = prepared.command;
    const shownBefore = kind === 'setRenderEnvironment' ? shownTextSettings() : undefined;
    if (kind === 'insertFootnote' || kind === 'deleteFootnote') await engine.loadFootnotes();
    const result = await applyCommand(prepared, context);
    const applied = result.status === 'applied';
    const toolbar = result.editState?.toolbar;
    const types = applied && toolbar && (kind === 'insertText' || kind === 'replaceSelection') && (payload as { text?: string }).text !== '';
    const style = types ? JSON.stringify([toolbar.bold, toolbar.italic, toolbar.fontFamily]) : undefined;
    const typesNewStyle = types && style !== typedStyle && lacksFace(toolbar);
    if (style || (kind !== 'setFontEnvironment' && result.status !== 'refused')) typedStyle = style;
    if (!fontRequirementsHinted && (typesNewStyle || (applied && commandMayNeedNewFonts(kind, payload)) ||
      (shownBefore !== undefined && result.status !== 'refused' && shownTextSettings() !== shownBefore))) {
      fontRequirementsHinted = true;
      reply({ id: 0, ok: true, fontRequirementsHint: { session: init.session, incarnation: init.incarnation, epoch: init.epoch } });
    }
    return result;
  };
  commandFrameChanges = changes;
  const prefixNavigation = {
    character: { backward: 'result', forward: 'result', up: 'complete', down: 'complete' },
    word: { backward: 'result', forward: 'result', up: 'complete', down: 'complete' },
    line: { backward: 'result', forward: 'result', up: 'interior', down: 'interior' },
    page: { backward: 'complete', forward: 'complete', up: 'complete', down: 'complete' },
    paragraph: { backward: 'interior', forward: 'interior', up: 'complete', down: 'complete' },
    'document-boundary': { backward: 'result', forward: 'complete', up: 'complete', down: 'complete' },
    'story-boundary': { backward: 'result', forward: 'complete', up: 'complete', down: 'complete' },
  } satisfies Record<DocxNavigationIntent['unit'], Record<DocxNavigationIntent['direction'], 'result' | 'interior' | 'complete'>>;
  const geometryIndependent = new Set<DocxCommandEnvelope['kind']>(['propose', 'setProposalStates', 'withdrawProposals']);
  const canUsePrefix = (
    command: DocxCommandEnvelope, context: DocxCommandApplyContext, result?: DocxCommandSelection | null
  ): boolean => {
    if (!prefix || changes.layoutStale) return false;
    if (geometryIndependent.has(command.kind)) return true;
    if (result !== undefined) {
      if (!result || result.anchor.story !== result.focus.story || result.anchor.paraId !== result.focus.paraId ||
        result.anchor.offset !== result.focus.offset || result.focus.story !== 'body') return false;
      const pageIndex = selectionPageOf(result.focus, prefix.pages);
      if (pageIndex === undefined) return false;
      const { frame, version } = readSelectionFrame();
      const position = displayPositionIndex(engine).positionOf(result.focus, 'body');
      if (position === null) return false;
      const queries = queriesFor(frame, version);
      const caret = queries.caretRect(position);
      if (!caret || caret.height <= 0 || caret.pageIndex !== pageIndex || queries.imageByPos(position)) return false;
      if (!frame.pages[pageIndex]!.page.primitives.some(primitive =>
        (primitive.kind === 'glyphRun' || primitive.kind === 'text') && primitive.docStart !== undefined &&
        primitive.docEnd !== undefined && primitive.docStart <= position && position <= primitive.docEnd)) return false;
      if (command.kind === 'selectPoint' || command.kind === 'extendSelection') {
        const point = command.payload as DocxSelectionPointIntent;
        const hit = queries.hitTestRegions(point.page.pageIndex, point.x, point.y);
        if (hit?.region !== 'body' || hit.target !== 'text') return false;
      }
    }
    const base = context.predecessorSelection ?? hooks.selection();
    switch (command.kind) {
      case 'selectPoint': case 'extendSelection': {
        const point = command.payload as DocxSelectionPointIntent | null;
        const index = point?.page?.pageIndex;
        if (index === undefined || !Number.isSafeInteger(index) || index < 0 || index >= prefix.pages ||
          typeof point?.page?.pageId !== 'string') return false;
        const page = retainedPageByKey(readSelectionFrame().frame, point.page.pageId);
        if (!page || page.pageIndex !== index) return false;
        return (command.kind !== 'extendSelection' && !point.modifiers?.shift) ||
          (!!base && selectionPageOf(base.anchor, prefix.pages) !== undefined);
      }
      case 'navigate': {
        const navigation = command.payload as DocxNavigationIntent | null;
        const policy = navigation && prefixNavigation[navigation.unit]?.[navigation.direction];
        if (!policy || policy === 'complete' || !base) return false;
        const focus = selectionPageOf(base.focus, prefix.pages);
        if (focus === undefined || selectionPageOf(base.anchor, prefix.pages) === undefined) return false;
        return policy === 'result' || focus < prefix.pages - 1;
      }
      default: return false;
    }
  };
  let revision = 0;
  const stagedEcho = new StagedEchoPages();
  const host = createResidentCommandHost({
    init,
    registry: { handlers: {}, policies: {} },
    selectionAck: {
      echoContext() {
        if (layoutDirty || !retainedFrame || retainedFrame.frameEpoch !== revision ||
          retainedLayoutVersion !== engine.proposalEngine.version() || hooks.editState().storedMarks ||
          !echoGlyphState || echoGlyphState.engine !== engine || echoGlyphState.cache !== glyphCache) return undefined;
        const projected = projectCommandEchoContext({
          engine: engine as DocxWorkerCommandEngine, selection: hooks.selection(),
          layout: { frame: retainedFrame, layoutRevision },
          glyphs: echoGlyphState.sources.provider(offscreenDpr * offscreenZoom, true),
        });
        return projected?.glyphs
          ? stagedEcho.reuse(projected, retainedFrame, layoutRevision, offscreenDpr * offscreenZoom) : undefined;
      },
      deferFrame(ack) { deferredSelectionFrames.add(ack); },
    },
    hooks: {
      ...hooks,
      async preflight(command, context) {
        (changes.causes ??= new Set()).add(
          ['select', 'selectPoint', 'extendSelection', 'navigate', 'selectTableCells'].includes(command.kind) ? 'selection' : 'other');
        if (command.kind === 'selectPoint' || command.kind === 'extendSelection' || command.kind === 'navigate' || command.kind === 'moveEmbed') {
          await loadRustDisplayListQueryEngine();
        }
        if (prefix && !(await host.withFrameWork(async () => canUsePrefix(command, context)))) await completeCommandPrefix(host);
        if (command.kind === 'refreshPageNumbers' && (changes.layoutStale || layoutDirty)) relayout();
        selectionPage = command.kind === 'moveEmbed'
          ? (command.payload as { drop?: { page?: DocxCommandPageIdentity } } | null)?.drop?.page
          : command.kind === 'selectPoint' || command.kind === 'extendSelection'
            ? (command.payload as { page?: DocxCommandPageIdentity } | null)?.page : undefined;
        const navigation = command.kind === 'navigate' ? command.payload as DocxNavigationIntent : undefined;
        if ((navigation?.unit === 'line' || navigation?.unit === 'page') && (navigation.direction === 'up' || navigation.direction === 'down')) {
          const selected = context.predecessorSelection?.focus;
          const focus = selected?.sticky
            ? engine.resolveStickyPosition({ story: selected.story, encoded: selected.sticky })
            : selected ?? engine.selection()?.head;
          if (focus) selectionNavigation = {
            focus: navigation.unit === 'page' ? cellSelectionHeadPosition(engine, focus) ?? focus : focus,
            direction: navigation.direction,
            ...(navigation.unit === 'page' ? { distance: navigation.distance } : {}) };
        }
        const queryEngine = selectionNavigation ? loadedRustDisplayListQueryEngine() : null;
        const verticalMove = queryEngine?.verticalMoveJson;
        if (queryEngine && verticalMove) {
          queryEngine.verticalMoveJson = (...args) => {
            try {
              return verticalMove.apply(queryEngine, args);
            } catch (error) {
              const queryFrame = selectionNavigation?.queryFrame;
              if (queryFrame) reportQueryParseFailure(queryFrame.frame, queryFrame.version, error);
              throw error;
            }
          };
        }
        try {
          let checked = await hooks.preflight(command, context);
          if (prefix && (checked.status !== 'ready' || !canUsePrefix(command, context, checked.prepared.selection))) {
            await completeCommandPrefix(host);
            checked = await hooks.preflight(command, context);
          }
          if (checked.status === 'ready' && checked.prepared.selection &&
            (command.kind === 'selectPoint' || command.kind === 'extendSelection' || command.kind === 'navigate')) {
            changes.selectionContext = true;
          }
          if (command.kind === 'setFontEnvironment' && checked.status === 'ready') {
            try {
              preparedFonts.set(checked.prepared, await fonts.prepare(command.payload as DocxFontEnvironment));
            } catch (error) {
              if (isEngineTrap(error)) throw error;
              return { status: 'refused' as const, reason: 'invalid-font-environment', selection: hooks.selection(), editState: hooks.editState() };
            }
          }
          if (checked.status !== 'ready') (changes.causes ??= new Set()).add('other');
          return checked;
        } finally {
          if (queryEngine && verticalMove) queryEngine.verticalMoveJson = verticalMove;
          selectionPage = undefined;
          selectionNavigation = undefined;
        }
      },
      async apply(command, context) {
        engine.takeBaseLatinMiss?.();
        if (command.command.kind === 'setFontEnvironment') {
          const prepared = preparedFonts.get(command);
          if (!prepared) throw new Error('Worker font environment was not prepared');
          const snapshot = fonts.commit(prepared, (faces, chains, progressive) => {
            engine.clearFonts();
            glyphCache = null;
            setProgressiveFonts(null);
            const registered = registerCommandFonts(engine, faces);
            if (registered.ids.some(id => id === null)) throw new Error('Worker font registration failed');
            commandFontSlots = {
              ids: registered.ids,
              substituteOf: faces.map((font) => font instanceof Uint8Array ? undefined : font.substituteOf),
            };
            setProgressiveFonts(openProgressiveFonts(progressive, init));
            const input = JSON.parse(init.layoutInput);
            input.measurement = { ...input.measurement, fontChains: chains };
            init.layoutInput = registered.remap(JSON.stringify(input));
            init.extras = registered.remap(JSON.stringify({ ...JSON.parse(init.extras), fontChains: chains }));
            if (!init.layoutWithRegions) {
              const layout = JSON.parse(layoutInput);
              layout.workerOwned.measurement = JSON.parse(init.layoutInput).measurement;
              layoutInput = JSON.stringify(layout);
            }
          });
          preparedFonts.delete(command);
          reply({ id: 0, ok: true, fontEnvironmentEvent: {
            ...snapshot, phase: 'ready', session: init.session, incarnation: init.incarnation, epoch: init.epoch,
          } });
          fontsRevision += 1;
          layoutRevision += 1;
          retainedLayoutVersion = null;
          for (const pageId of activeOffscreenPageIds) pendingOffscreenPageIds.add(pageId);
          intactBackBuffers.clear();
          fontRequirements = null;
          forgetRequirementsCache();
        }
        const result = await hooks.apply(command, context);
        if (result.status === 'applied' || (result.status === 'noop' && ['setRenderEnvironment', 'setFontEnvironment'].includes(command.command.kind))) {
          try { relayout(); } catch (error) {
            if (isEngineTrap(error)) throw error;
            throw projectionFailure = new SessionFailure('message', `Projection failed after ${command.command.kind}: ${error instanceof Error ? error.message : String(error)}`);
          }
        }
        const coverageMiss = engine.takeBaseLatinMiss?.();
        if (result.status === 'applied' && coverageMiss && !fontRequirementsHinted) {
          fontRequirementsHinted = true;
          reply({ id: 0, ok: true, fontRequirementsHint: { session: init.session, incarnation: init.incarnation, epoch: init.epoch } });
        }
        return result;
      },
      async frame({ coversThroughSeq, full }) {
        const causes = changes.causes;
        changes.causes = new Set();
        const publishedGeometry = changes.publishedGeometry;
        const selectionFrames = changes.selectionFrames?.splice(0) ?? [];
        const selectionDeltas = selectionFrames.map(bytes => decodeFrameDelta(bytes));
        let selectionEpoch = publishedGeometry?.frameEpoch;
        for (const delta of selectionDeltas) {
          selectionEpoch = !delta.full && delta.baseFrameEpoch === selectionEpoch &&
            delta.docEpoch === publishedGeometry?.docEpoch && delta.layoutEpoch === publishedGeometry?.layoutEpoch
            ? delta.frameEpoch : undefined;
        }
        let documentVersion = engine.proposalEngine.version();
        const frameExtras = () => JSON.stringify({
          ...JSON.parse(init.extras), headersFooters: JSON.parse(engine.retainedHeadersFootersJson() ?? 'null'),
        });
        let extras = frameExtras();
        const selectionOnly = !full && causes?.size === 1 && causes.has('selection') &&
          !layoutDirty && !changes.layoutStale && !changes.viewport && !changes.updates.length &&
          publishedGeometry !== undefined && !publishedGeometry.provisional &&
          retainedFrame !== null && selectionEpoch === retainedFrame.frameEpoch &&
          publishedGeometry.docEpoch === retainedFrame.docEpoch && publishedGeometry.layoutEpoch === retainedFrame.layoutEpoch &&
          publishedGeometry.documentVersion === documentVersion && publishedGeometry.layoutRevision === layoutRevision &&
          publishedGeometry.layoutInput === init.layoutInput && publishedGeometry.extras === extras &&
          publishedGeometry.pixelRatio === offscreenDpr * offscreenZoom;
        const viewport = changes.viewport;
        const selectionContext = changes.selectionContext;
        changes.selectionContext = undefined;
        const previousWindow = changes.window ?? commandDisplayWindow ?? init.displayWindow;
        const frameWindow = changes.window ?? (selectionOnly || selectionContext ? previousWindow ?? [0, 0] : undefined);
        changes.viewport = undefined;
        const pages = [...changes.pages];
        changes.pages.clear();
        const repaintPictures = changes.repaintPictures === true;
        changes.repaintPictures = false;
        if (viewport) {
          changes.window = [viewport.start, viewport.end];
          commandDisplayWindow = changes.window;
          engine.setDisplayWindow(...changes.window);
          engine.setDisplayRetainBuiltPages(false);
        } else if (pages.length && !changes.window && !selectionOnly) {
          commandDisplayWindow = [Math.min(...pages), Math.max(...pages) + 1];
          engine.setDisplayWindow(...commandDisplayWindow);
        }
        const updates = changes.updates.splice(0);
        if (updates.length) {
          const held = hooks.beforeRemoteMerge?.();
          for (const update of updates) engine.applyUpdate(update);
          hooks.afterRemoteMerge?.(null, held);
        }
        if (updates.length || changes.layoutStale) relayout();
        documentVersion = engine.proposalEngine.version();
        const framePreviewVersion = layoutPreviewVersion;
        const relaid = layoutDirty;
        if (relaid) extras = frameExtras();
        layoutDirty = false;
        const selectionStep = selectionOnly ||
          (!!selectionContext && !full && !relaid && !updates.length && !pages.length && !viewport);
        let enteredPages: readonly number[] = [];
        const preceding: Uint8Array[] = selectionOnly ? selectionFrames : [];
        let reuseGeometry = selectionOnly;
        const geometryPages = new Set<number>();
        const residency = changes as typeof changes & {
          builtPages?: Map<string, number>; caretPage?: number; caretPageId?: string;
          caretFocus?: Pick<YrsLoc, 'story' | 'paraId'>;
        };
        const builtPages = (frameWindow || previousWindow || viewport) ? residency.builtPages ??= new Map(retainedFrame?.pages
          .filter(({ page }) => !page.unbuilt).map(({ pageId, pageIndex }) => [pageId.toString(), pageIndex])) : undefined;
        const trackBuilt = (delta: ReturnType<typeof decodeFrameDelta>) => {
          if (delta.full) reuseGeometry = false;
          for (const operation of delta.operations) {
            if (operation.kind === 'upsert') geometryPages.add(operation.pageIndex);
            else reuseGeometry = false;
          }
          if (!builtPages) return;
          if (delta.full) builtPages.clear();
          for (const operation of delta.operations) {
            if (operation.kind === 'remove' || (operation.kind === 'upsert' && operation.page.unbuilt)) {
              builtPages.delete(operation.pageId.toString());
            } else if (operation.kind === 'upsert' || (operation.kind === 'move' && builtPages.has(operation.pageId.toString()))) {
              builtPages.set(operation.pageId.toString(), operation.pageIndex);
            }
          }
        };
        if (selectionOnly) {
          for (const delta of selectionDeltas) trackBuilt(delta);
        }
        for (const index of pages) {
          const page = retainedFrame?.pages[index];
          if (page && !page.page.unbuilt) builtPages?.set(page.pageId.toString(), page.pageIndex);
        }
        const requestedBuilds = new Set(pages);
        if (viewport && retainedFrame) {
          for (let index = viewport.start; index < Math.min(viewport.end, retainedFrame.pages.length); index += 1) {
            if (retainedFrame.pages[index]?.page.unbuilt) requestedBuilds.add(index);
          }
        }
        let bytes = (selectionOnly || pages.length || viewport) && !relaid
          ? engine.buildDisplayPagesFrame([...requestedBuilds], selectionOnly ? retainedFrame!.frameEpoch : full ? 0 : revision)
          : engine.buildDisplayListFrame(extras, full ? 0 : revision);
        let first: ReturnType<typeof decodeFrameDelta> | undefined = selectionOnly ? selectionDeltas[0] : undefined;
        if (pages.length && relaid) {
          first = applyWorkerFrame(bytes, framePreviewVersion);
          trackBuilt(first);
          preceding.push(bytes);
          bytes = engine.buildDisplayPagesFrame(pages, first.frameEpoch);
        }
        let finalized = await finalizeResidentFrame(bytes, false, true, true, framePreviewVersion);
        trackBuilt(finalized.delta);
        if (!retainedFrame) throw new Error('Command frame is unavailable');
        let caretPage = finalized.caret.caretRect?.pageIndex;
        let modelCaret: YrsResidentCaretRect | undefined;
        let probed = false;
        if (frameWindow || viewport) {
          const [start, end] = changes.window ?? frameWindow!;
          const keep = new Set(pages);
          const selection = hooks.selection();
          const selected = selection?.focus;
          const focus = selected?.sticky
            ? engine.resolveStickyPosition({ story: selected.story, encoded: selected.sticky }) : selected;
          const nativeCaret = finalized.caret.caretRect;
          if (focus && (focus.story === 'body' || focus.story.startsWith('body:')) &&
            (!nativeCaret || nativeCaret.height <= 0 || retainedFrame.pages[nativeCaret.pageIndex]?.page.unbuilt)) {
            const paragraph = engine.geometryReader.locateParagraph(focus.story, focus.paraId);
            const length = paragraph.end - paragraph.start;
            const previousPage = residency.caretPage === undefined ? undefined : retainedFrame.pages[residency.caretPage];
            let position: number | null = null;
            if (residency.caretFocus?.story === focus.story && residency.caretFocus.paraId === focus.paraId &&
              previousPage && previousPage.pageId.toString() === residency.caretPageId && !previousPage.page.unbuilt) {
              for (const primitive of previousPage.page.primitives) {
                if (primitive.paraId !== focus.paraId || primitive.fragmentDocStart === undefined ||
                  primitive.fragmentDocEnd === undefined) continue;
                const inlineLength = primitive.fragmentDocEnd - primitive.fragmentDocStart - 2;
                const leading = length - inlineLength;
                if (inlineLength < 0 || leading < 0) continue;
                const candidate = primitive.fragmentDocStart + 1 + Math.min(Math.max(0, focus.offset - leading), inlineLength);
                if (position !== null && position !== candidate) { position = null; break; }
                position = candidate;
              }
            }
            const caretPosition = position ?? displayPositionIndex(engine).positionOf(focus, 'body');
            if (caretPosition !== null) {
              const trailingCaretOnPage = (pageIndex: number) => {
                const rect = focus.offset === length && caretPosition > 0
                  ? residentDisplayListQueries(engine, retainedFrame!).rangeRectsOnPages?.(caretPosition - 1, caretPosition, pageIndex, pageIndex).at(-1)
                  : undefined;
                return rect && rect.height > 0 ? caretAtEdge(rect, 'end') : null;
              };
              const install = async (bytes: Uint8Array) => {
                first ??= finalized.delta;
                preceding.push(finalized.bytes);
                finalized = await finalizeResidentFrame(bytes, false, true, true, framePreviewVersion);
                trackBuilt(finalized.delta);
                probed = true;
              };
              let caret = residentDisplayListQueries(engine, retainedFrame).caretRect(caretPosition);
              if (!caret || caret.height <= 0 || retainedFrame.pages[caret.pageIndex]?.page.unbuilt) {
                for (const [pageId, pageIndex] of builtPages!) {
                  const page = retainedFrame.pages[pageIndex];
                  if (page?.pageId.toString() !== pageId || page.page.unbuilt) continue;
                  const trailing = trailingCaretOnPage(pageIndex);
                  if (trailing) { caret = trailing; break; }
                }
              }
              if (!caret || caret.height <= 0 || retainedFrame.pages[caret.pageIndex]?.page.unbuilt) {
                const candidates = new Set<number>();
                for (const { page, pageIndex } of retainedFrame.pages) {
                  if (page.unbuilt && page.positionSpan && caretPosition >= page.positionSpan[0] &&
                    caretPosition <= page.positionSpan[1]) candidates.add(pageIndex);
                }
                if (caret && retainedFrame.pages[caret.pageIndex]?.page.unbuilt) candidates.add(caret.pageIndex);
                for (const index of candidates) {
                  await install(engine.buildDisplayPagesFrame([index], retainedFrame!.frameEpoch));
                  caret = residentDisplayListQueries(engine, retainedFrame!).caretRect(caretPosition);
                  if (!caret || caret.height <= 0 || retainedFrame!.pages[caret.pageIndex]?.page.unbuilt) {
                    caret = trailingCaretOnPage(index) ?? caret;
                  }
                  if (caret && caret.height > 0 && !retainedFrame!.pages[caret.pageIndex]?.page.unbuilt && caret.pageIndex === index) break;
                  const released = engine.releaseDisplayPagesFrame([index], retainedFrame!.frameEpoch);
                  if (released === null) throw new Error('Caret probe page could not be released');
                  await install(released);
                  if (caret && caret.height > 0 && !retainedFrame!.pages[caret.pageIndex]?.page.unbuilt) break;
                }
              }
              const page = caret && retainedFrame!.pages[caret.pageIndex];
              if (caret && caret.height > 0 && page && !page.page.unbuilt) {
                caretPage = caret.pageIndex;
                const selectedAnchor = selection?.anchor;
                const anchor = selectedAnchor?.sticky
                  ? engine.resolveStickyPosition({ story: selectedAnchor.story, encoded: selectedAnchor.sticky }) : selectedAnchor;
                if (anchor?.story === focus.story && anchor.paraId === focus.paraId && anchor.offset === focus.offset) {
                  modelCaret = { pageId: page.pageId.toString(), pageIndex: caret.pageIndex,
                    x: caret.x, y: caret.y, height: caret.height, ...(caret.width ? { width: caret.width } : {}) };
                }
              }
            }
          }
          if (caretPage !== undefined) keep.add(caretPage);
          for (let index = start; index < Math.min(end, retainedFrame.pages.length); index += 1) keep.add(index);
          const entering = [...keep].filter((index) => retainedFrame!.pages[index]?.page.unbuilt);
          enteredPages = entering;
          if (entering.length) {
            first ??= finalized.delta;
            preceding.push(finalized.bytes);
            finalized = await finalizeResidentFrame(engine.buildDisplayPagesFrame(entering, retainedFrame!.frameEpoch), false, true, true, framePreviewVersion);
            trackBuilt(finalized.delta);
          }
          const distant = changes.window ? [...builtPages!].flatMap(([pageId, index]) => {
            const page = retainedFrame!.pages[index];
            return page?.pageId.toString() === pageId && !page.page.unbuilt && !keep.has(index) ? [index] : [];
          }) : [];
          if (distant.length) {
            const released = engine.releaseDisplayPagesFrame(distant, retainedFrame!.frameEpoch);
            if (released === null) throw new Error('Viewport display pages could not be released');
            first ??= finalized.delta;
            preceding.push(finalized.bytes);
            finalized = await finalizeResidentFrame(released, false, true, true, framePreviewVersion);
            trackBuilt(finalized.delta);
          }
          residency.caretPage = caretPage;
          residency.caretPageId = caretPage === undefined ? undefined : retainedFrame!.pages[caretPage]?.pageId.toString();
          residency.caretFocus = focus ? { story: focus.story, paraId: focus.paraId } : undefined;
          if (modelCaret) finalized.caret = { frameEpoch: retainedFrame!.frameEpoch, caretRect: modelCaret };
          if (probed || entering.length || distant.length) {
            releaseResidentCaretQueries(engine);
            selectionQueries = undefined;
          }
        }
        const layout = { frame: retainedFrame!, layoutRevision };
        const scaleOnlyViewport = viewport?.rasterScale !== undefined && !pages.length && !updates.length && !relaid &&
          previousWindow?.[0] === viewport.start && previousWindow?.[1] === viewport.end;
        if (viewport?.rasterScale !== undefined) {
          const indices = new Set<number>();
          for (let index = viewport.start; index < Math.min(viewport.end, layout.frame.pages.length); index += 1) indices.add(index);
          if (caretPage !== undefined) indices.add(caretPage);
          setCommandRasterScale(viewport.rasterScale, indices);
          init.rasterScale = viewport.rasterScale;
        }
        const requestedPages = new Set(pages);
        if (viewport && !scaleOnlyViewport) {
          for (let index = viewport.start; index < Math.min(viewport.end, layout.frame.pages.length); index += 1) requestedPages.add(index);
        }
        const caretPageId = caretPage === undefined ? undefined : layout.frame.pages[caretPage]?.pageId.toString();
        if ((frameWindow || viewport) && caretPage !== undefined && !scaleOnlyViewport && (!selectionStep || probed ||
          enteredPages.includes(caretPage) || (caretPageId !== undefined && pendingOffscreenPageIds.has(caretPageId)))) {
          requestedPages.add(caretPage);
        }
        if (!glyphCache) glyphCache = new GlyphCache({ provider: (fontId, glyphId, syntheticBold) => engine.outlineGlyphJson(fontId, glyphId, syntheticBold) });
        const pixelRatio = offscreenDpr * offscreenZoom;
        const echoRaster = changes.echoRaster;
        if (echoRaster && echoRaster.pixelRatio !== pixelRatio) pendingOffscreenPageIds.add(echoRaster.pageId);
        const echoGlyphs = commandEchoGlyphs(glyphCache, engine, full);
        const projectedEcho = hooks.editState().storedMarks ? undefined : projectCommandEchoContext({
          engine: engine as DocxWorkerCommandEngine, selection: hooks.selection(), layout,
          glyphs: echoGlyphs.provider(pixelRatio),
        });
        const heldEcho = projectedEcho?.glyphs && !full && !requestedPages.has(projectedEcho.page.pageIndex) &&
          !pendingOffscreenPageIds.has(projectedEcho.page.pageId)
          ? stagedEcho.reuse(projectedEcho, layout.frame, layoutRevision, pixelRatio) : undefined;
        if (selectionContext && projectedEcho?.glyphs && !heldEcho) requestedPages.add(projectedEcho.page.pageIndex);
        const stagedEchoContext = projectedEcho?.glyphs && (full || requestedPages.has(projectedEcho.page.pageIndex) ||
          pendingOffscreenPageIds.has(projectedEcho.page.pageId))
          ? projectedEcho : undefined;
        const echoContext = stagedEchoContext ?? heldEcho;
        const echoGlyphSets = echoGlyphs.unsent(echoContext);
        const images = new Map<string, ImageBitmap>();
        const failedImages = new Set<string>();
        const rasterOptions = {
          glyphCache,
          async resolveImage(source: string) {
            const hosted = hostImages.get(source);
            if (hosted) return hosted;
            if (failedImages.has(source)) return null;
            let image = images.get(source);
            if (!image) {
              try {
                const resolved = /^media:(0|[1-9]\d*)$/.test(source) ? engine.mediaDataUrl(source) : source;
                if (!resolved || (!resolved.startsWith('data:') && !resolved.startsWith('blob:'))) return null;
                image = await fetchStoredBitmap(resolved);
                images.set(source, image);
              } catch {
                failedImages.add(source);
                return null;
              }
            }
            return image;
          },
        };
        const visiblePages = new Set<number>();
        const center = caretPage ?? 0;
        if (caretPage !== undefined) visiblePages.add(center);
        if (echoContext) visiblePages.add(echoContext.page.pageIndex);
        if (echoRaster && pendingOffscreenPageIds.has(echoRaster.pageId)) {
          const retained = retainedPageByKey(layout.frame, echoRaster.pageId);
          if (retained) visiblePages.add(retained.pageIndex);
        }
        for (const index of pages) visiblePages.add(index);
        if (changes.window || frameWindow) {
          const [start, end] = changes.window ?? frameWindow!;
          for (let index = start; index < Math.min(end, layout.frame.pages.length); index += 1) visiblePages.add(index);
        } else if (activeOffscreenPageIds.size) {
          for (const pageId of activeOffscreenPageIds) {
            const retained = retainedPageByKey(layout.frame, pageId);
            if (retained) visiblePages.add(retained.pageIndex);
          }
        } else {
          const start = Math.max(0, center - 1);
          const window = commandDisplayWindow ?? [start, start + 3];
          for (let index = window[0]; index < window[1]; index += 1) visiblePages.add(index);
        }
        const stagedPages = [...visiblePages].flatMap((index) => {
          const retained = layout.frame.pages[index];
          if (!retained || retained.page.unbuilt) return [];
          const pageId = retained.pageId.toString();
          if (!full && !repaintPictures && !requestedPages.has(index) && !pendingOffscreenPageIds.has(pageId)) return [];
          return [{ pageId, pageIndex: retained.pageIndex }];
        });
        const presentation = await stageCommandPresentation({
          layout, pixelRatio, echoContext: stagedEchoContext,
          pages: stagedPages,
          async rasterizePage(page) {
            const retained = retainedPageByKey(layout.frame, page.pageId);
            if (!retained) throw new Error('Command page is unavailable');
            const buffer = new OffscreenCanvas(1, 1);
            await rasterizePage(buffer, retained.page, rasterOptions, pixelRatio);
            return buffer.transferToImageBitmap();
          },
          async rasterizeBackground(dependency) {
            const retained = retainedPageByKey(layout.frame, dependency.page.pageId);
            if (!retained) throw new Error('Command background is unavailable');
            const { rect } = dependency;
            const device = [rect.x, rect.y, rect.width, rect.height].map((value) => Math.round(value * pixelRatio)) as
              [number, number, number, number];
            const buffer = new OffscreenCanvas(device[2], device[3]);
            await rasterizePage(buffer, echoBackgroundPage(retained, dependency), rasterOptions,
              pixelRatio, 1, { x: device[0], y: device[1], width: device[2], height: device[3] });
            return buffer.transferToImageBitmap();
          },
        }).finally(() => { for (const image of images.values()) image.close(); });
        stagedEcho.record(presentation.value, layout.frame, layoutRevision, pixelRatio, stagedEchoContext, full);
        if (echoContext) changes.echoRaster = { pageId: echoContext.page.pageId, pixelRatio };
        else if (stagedPages.some((page) => page.pageId === echoRaster?.pageId)) changes.echoRaster = undefined;
        for (const page of stagedPages) pendingOffscreenPageIds.delete(page.pageId);
        const shown: ReturnType<typeof presentLayout> = init.provisionalPages === undefined ? {} : presentLayout();
        const selected = hooks.selection();
        const held = readCellSelection(engine);
        // Rows that somebody else sorts can leave the caret outside the cells: the commands then take its cell alone.
        const cells = held && selected && !cellSelectionContainsCaret(engine, held, selected.focus.story) ? null : held;
        const cellsShown = !shown.layoutProvisional && (!cells || !selected ||
          (rootOf(cells.anchor.story) === 'body' && rootOf(selected.focus.story) === 'body') ||
          hooks.editState().tableContext?.hasMultiCellSelection);
        const cellRects = cellsShown ? readResidentCellSelectionRects(engine, layout.frame, cells) : null;
        const selectionRects = cellRects ?? (!shown.layoutProvisional && selected && (selected.anchor.story !== selected.focus.story ||
          selected.anchor.paraId !== selected.focus.paraId || selected.anchor.offset !== selected.focus.offset)
          ? (await readResidentRangeHighlights(engine, layout.frame, [{
            story: selected.anchor.story, start: selected.anchor, end: selected.focus,
          }], layoutRevision)).rects[0] ?? [] : []);
        let parts = shown.layoutProvisional ? [] : reuseGeometry ? publishedGeometry!.parts : engine.partGeometry(retainedFrame!);
        if (!shown.layoutProvisional && reuseGeometry && geometryPages.size) {
          parts = [...parts.filter(part => !geometryPages.has(part.pageIndex)), ...engine.partGeometry({
            ...retainedFrame!, pages: [...geometryPages].map(index => retainedFrame!.pages[index]!),
          })].sort((a, b) => a.pageIndex - b.pageIndex);
        }
        const readOnly = hooks.editState().readOnly;
        const geometryKept = selectionOnly && reuseGeometry && !geometryPages.size && !shown.layoutProvisional && !readOnly &&
          publishedGeometry!.objects && !publishedGeometry!.selectedImage && !selectsImage(engine, selected);
        const geometry = geometryKept || readOnly || shown.layoutProvisional ? undefined
          : await readResidentFrameGeometry(engine, retainedFrame!, selected, layoutRevision);
        const built = buildCommandFrame({
          frame: finalized.bytes,
          metadata: first
            ? { ...finalized.delta, full: first.full, baseFrameEpoch: first.baseFrameEpoch }
            : finalized.delta,
          pageFrames: preceding, coversThroughSeq, caret: finalized.caret,
          layoutRevision, documentVersion: engine.proposalEngine.version(),
          selectionRects,
          selectionFocus: selected && !shown.layoutProvisional && (!cellRects || rootOf(selected.focus.story) !== 'body') && !finalized.caret.caretRect
            ? readDocxSelectionFocus(engine, selected, layout) ?? undefined : undefined,
          ...(fonts.snapshot ? { fontEnvironment: fonts.snapshot } : {}),
          parts,
          ...(geometry ? { geometry } : {}), ...(geometryKept ? { geometryKept: true as const } : {}),
          ...shown, echoContext, ...(echoGlyphSets.length ? { echoGlyphSets } : {}), stagedPresentation: presentation.value,
          ...(laidOutReservations ? { reservations: laidOutReservations } : {}),
        });
        echoGlyphs.sent(echoGlyphSets);
        revision = built.value.revision;
        changes.publishedGeometry = {
          frameEpoch: retainedFrame!.frameEpoch, docEpoch: retainedFrame!.docEpoch, layoutEpoch: retainedFrame!.layoutEpoch,
          documentVersion, layoutRevision, layoutInput: init.layoutInput, extras, pixelRatio,
          provisional: prefix !== null, parts,
          objects: geometryKept || geometry !== undefined,
          selectedImage: !geometryKept && !!geometry?.objects.some((object) => object.kind === 'image' && object.selected === true),
        };
        changes.reviewFrame = { frameEpoch: retainedFrame!.frameEpoch, previewVersion: framePreviewVersion };
        pendingUpdates = [];
        return built;
      },
      snapshot: () => engine.encodeState(),
    },
  });
  commandInit = init;
  commandQueries = (frame) => residentDisplayListQueries(engine, frame);
  commandShownText = () => {
    const input = JSON.parse(init.layoutWithRegions ? init.layoutInput : layoutInput);
    const renderEnv = (init.layoutWithRegions ? input : input.workerOwned).renderEnv ?? {};
    return {
      showHiddenText: renderEnv.showHiddenText,
      trackedChangeAppearance: renderEnv.trackedChangeAppearance,
      revisionPreview: proposalRevisionPreview(registry.snapshot()),
    };
  };
  releaseCommandHost = () => {
    commandQueries = null;
    commandShownText = null;
    releaseResidentCaretQueries(engine);
    selectionQueries = undefined;
    releaseResidentDisplayListQueries(engine);
    releaseResidentSelectionReads(engine);
  };
  commandHost = host;
  if (!viewportFirst(init)) return host;
  commandLayout = {
    certifiedPages: () => prefix?.pages ?? null,
    certifiedVersion: () => prefix?.version ?? null,
    begin: () => relayout('begin')!,
    resume: (blocks) => relayout('resume', blocks)!,
    complete() {
      if (!prefix) return false;
      const waiting = slicedCompletion;
      slicedCompletion = null;
      if (waiting?.begun) {
        try {
          if (relayout('resume', ALL_BLOCKS)?.layoutJson !== undefined) return true;
        } catch (error) {
          if (!abandonedRegionLayout(error)) throw error;
        }
      }
      relayout('complete');
      return true;
    },
  };
  relayout('initial');
  return host;
}

type EchoGlyphState = { cache: GlyphCache; engine: EchoGlyphEngine; sources: EchoGlyphSources };

/** Echo glyph sets live as long as the glyph cache of the font store they were shaped from. */
function commandEchoGlyphs(cache: GlyphCache, engine: EchoGlyphEngine, full: boolean): EchoGlyphSources {
  let state = echoGlyphState;
  if (!state || state.cache !== cache || state.engine !== engine) {
    state = { cache, engine, sources: new EchoGlyphSources(engine, ++echoGlyphGeneration) };
    echoGlyphState = state;
  }
  if (full) state.sources.resend();
  return state.sources;
}

/** Whether `init` opens on a certified prefix that completes in the background. */
function viewportFirst(init: DocxCommandInitRequest): boolean {
  return init.layoutWithRegions && init.provisionalPages !== undefined;
}

/**
 * Finishes a certified prefix's layout after the frames already in flight; false when there is none.
 * Only for requests `runRequest` does not run inside the frame work, which complete directly.
 */
function completeCommandPrefix(host: DocxCommandHost): Promise<boolean> {
  if (commandLayout?.certifiedPages() == null) return Promise.resolve(false);
  return host.withFrameWork(async () => commandLayout?.complete() ?? false);
}

/** A sliced region layout that a change in between abandoned. */
function abandonedRegionLayout(error: unknown): boolean {
  if (isEngineTrap(error)) return false;
  const message = error instanceof Error ? error.message : String(error);
  return message === 'no region layout to resume' ||
    message === 'the document or its fonts changed since the region layout began';
}

function replacementCommandInit(): DocxCommandInitRequest | null {
  if (!commandInit) return null;
  return {
    ...commandInit, epoch: commandInit.epoch + 1,
    version: 0, throughSeq: 0, refusedSeqs: [], replayAppliedSeqs: [], selection: null,
  };
}

function requireCommandHost(): DocxCommandHost {
  if (!commandHost) throw new Error('Worker commands are not initialized');
  return commandHost;
}

function replyCommand<K extends 'commandInitial' | 'commandAck' | 'checkpoint', T>(
  id: number,
  key: K,
  result: T | TransferResult<T>
): void {
  const value = isTransferResult(result) ? result.value : result;
  reply({ id, ok: true, [key]: value }, isTransferResult(result) ? result.transfer : []);
}

/** Answers `id` with the next command frame, carrying `answer` (and its `transfer`) along. */
function postCommandFrame(
  id: number,
  answer: Omit<DocxEngineWorkerResponse & { ok: true }, 'id' | 'ok'> = {},
  transfer: Transferable[] = []
): void {
  const host = requireCommandHost();
  const init = commandInit!;
  void host.frame().then((result) => {
    if (commandHost !== host) {
      replyFailure(id, new SessionFailure('disposed', 'Worker command document was replaced'));
      return;
    }
    const frame = isTransferResult(result) ? result.value : result;
    reply({
      ...answer, id, ok: true, ...frame.payload, selection: session?.selection() ?? null,
      ...(frame.payload.pageFrames ? { pageFrames: [...frame.payload.pageFrames, frame.payload.frame] } : {}),
      commandFrame: { session: init.session, incarnation: init.incarnation, epoch: init.epoch, frame },
    }, [...transfer, ...(isTransferResult(result) ? result.transfer : [])]);
  }).catch((error: unknown) => commandFrameFailed(id, host, error));
}

/** Answers `id` with the ack in `result` and the next command frame on it, in one message. */
function replyCommandWithFrame(id: number, result: DocxCommandReply): void {
  const host = requireCommandHost();
  const ack = isTransferResult(result) ? result.value : result;
  void host.frame().then((rendered) => {
    if (commandHost !== host) {
      replyFailure(id, new SessionFailure('disposed', 'Worker command document was replaced'));
      return;
    }
    const frame = isTransferResult(rendered) ? rendered.value : rendered;
    const { echoContext: _early, ...withoutContext } = ack;
    reply({ id, ok: true, commandAck: { ...(frame.payload.echoContext ? withoutContext : ack), frame } },
      [...(isTransferResult(result) ? result.transfer : []), ...(isTransferResult(rendered) ? rendered.transfer : [])]);
  }).catch((error: unknown) => commandFrameFailed(id, host, error));
}

function commandFrameFailed(id: number, host: DocxCommandHost, error: unknown): void {
  if (commandHost !== host) {
    replyFailure(id, new SessionFailure('disposed', 'Worker command document was replaced'));
    return;
  }
  if (isEngineTrap(error)) {
    trapped(id, error as Error);
    return;
  }
  if (isCommandOutcomeUnknownError(error) && isEngineTrap(error.cause)) commandEnginePoisoned = true;
  reply({ id, ok: false, terminal: true, error: error instanceof Error ? error.message : String(error),
    failureCode: error instanceof SessionFailure ? error.code : 'message' });
}
let positionIndex: { session: ResidentEngineSession; index: DisplayPositionIndex } | null = null;

function displayPositionIndex(current: ResidentEngineSession): DisplayPositionIndex {
  if (positionIndex?.session !== current) {
    positionIndex = {
      session: current,
      index: new DisplayPositionIndex({
        ...current.geometryReader,
        selectionText: current.selectionText,
        resolveComment: current.resolveComment,
      }),
    };
  }
  return positionIndex.index;
}
let proposals: DocxProposalRegistry | null = null;
let lastProposalMirrorVersion: string | null = null;
let fontRequirements: {
  version: string;
  layoutInput: string;
  requirementsJson: string;
} | null = null;
/** Font requirements by layout input, for one session at one document version. */
let requirementsCache: {
  owner: ResidentEngineSession;
  version: string;
  byInput: Map<string, string>;
  release: () => void;
} | null = null;
/** The layout input of the host's last font requirements request. */
let requestedRequirements: { owner: ResidentEngineSession; layoutInput: string } | null = null;
/** Whether the host heard, since its last font requirements request, that an edit may need new fonts. */
let fontRequirementsHinted = false;
/** The command session's hidden-text setting and proposal preview, which decide which text its layout shows. */
type ShownTextSettings = { showHiddenText?: unknown; trackedChangeAppearance?: unknown; revisionPreview?: unknown };
let commandShownText: (() => ShownTextSettings) | null = null;
const REQUIREMENTS_CACHE_INPUTS = 8;
/** Set while the session holds the document `open` seeded, with the heap limit it used. */
let openedDocument: { heapLimitBytes?: number } | null = null;
let openedSource: { bytes: ArrayBuffer; hostJson: string; localizedNormalName?: string } | null = null;
let openedViaSource = false;
let openedParsed = false;
let saveWasmPreloadTimer: ReturnType<typeof setTimeout> | null = null;
let saveWasmPreload: Promise<void> | null = null;
let saveWarmupTimer: ReturnType<typeof setTimeout> | null = null;
let saveWarmupOwner: ResidentEngineSession | null = null;
let saveWarmupAttempts = 0;
let saveWarmupFinished = false;
let saveWarmupRequestAt = Number.NEGATIVE_INFINITY;
let saveWarmupInputAt = Number.NEGATIVE_INFINITY;
let saveWarmupSaveReceivedAt: number | null = null;
const saveWarmupStats: { saveDelayMs: number | null } = { saveDelayMs: null };
interface SaveWarmup {
  owner: ResidentEngineSession;
  cancelled: boolean;
  reject?: (error: unknown) => void;
}
let saveWarmup: SaveWarmup | null = null;
const SAVE_WARMUP_IDLE_MS = 300;
const SAVE_WARMUP_INPUT_IDLE_MS = 600;
const SAVE_SEED_MAX_PARAGRAPHS = 4096;
const SAVE_SEED_MAX_INFLATED_BYTES = 16 * 1024 * 1024;
export const SAVE_SEED_SLICE_BYTES = 16 * 1024;
export const SAVE_SEED_MIN_SLICE_BYTES = 2 * 1024;
export const SAVE_SEED_MAX_SLICE_BYTES = 1024 * 1024;
const SAVE_SEED_SLICE_TARGET_MS = 10;
export const SAVE_SEED_MAX_GROWTH = 2;

/**
 * The budget of the next save seed prime slice: `targetMs` at the rate the last slice charged
 * its cost, at most `maxGrowth` times `current`, between the floor and the cap; a slice that
 * charged nothing keeps `current`.
 */
export function nextPrimeByteBudget(
  current: number, charged: number, elapsedMs: number, targetMs: number, maxGrowth: number,
): number {
  if (charged <= 0) return current;
  const measured = Math.round((targetMs * charged) / Math.max(elapsedMs, 1));
  return Math.min(SAVE_SEED_MAX_SLICE_BYTES, Math.max(SAVE_SEED_MIN_SLICE_BYTES,
    Math.min(measured, current * maxGrowth)));
}
/** Toolbar metadata of the parsed document a source open seeded, read once. */
let openedParsedToolbar: (() => DocxToolbarMetadata) | null = null;
let sourcePreviewing = false;
let editorSaves: ResidentSaveRecord = { full: false };
let saveSeedStatesPrimed = false;
class SaveUnavailableError extends Error {}
class SourceCutKeptError extends Error {}

function documentComments<T extends Comment[] | undefined>(
  session: ResidentEngineSession,
  comments: T,
  commentsSource?: 'host',
) {
  const projection = commandHost ? session.commentProjection(commentsSource !== 'host') : null;
  return {
    comments: commentsSource === 'host' ? comments : projection?.comments ?? comments,
    commentIds: projection?.sessionIds,
  };
}
class InvalidSelectionError extends Error {}
let openedVersion: string | null | undefined;
/** A change before the whole document's first frame leaves no frame as opened. */
function noteDocumentChange(): void {
  if (openedVersion === undefined) openedVersion = null;
}
// The opened document is a display-only preview that an `open` of the whole package replaces.
let previewing = false;
/** Whether the opened source is a cut that stops before the end of its body. */
let cutPartial = false;
/** The request that opened the current cut, re-opened when the whole source that replaces it fails. */
let openedCut: DocxSourceOpenRequest | null = null;
/** Pages of a cut preview's layout that match the whole document's; null for a whole document. */
let previewFinalPages: number | null = null;
let provisionalFinalPages: number | null = null;
let provisionalDisplayWindow: {
  window: [number, number];
  retainBuiltPages: boolean;
} | null = null;
let unsubscribe: (() => void) | null = null;
let layoutReady = false;
let pendingUpdates: Uint8Array[] = [];
let layoutRevision = 0;
let retainedRegions = false;
let retainedLayoutVersion: string | null = null;
let headersFootersPayload: string | undefined;
let headersFootersEpoch = 0;
let sentHeadersFootersEpoch = 0;
// -1 = no fonts applied yet (fresh session); hydrate skips re-registration
// when the snapshot's revision matches what this session already holds.
let fontsRevision = -1;
let retainedFrame: RetainedFrame | null = null;
let glyphCache: GlyphCache | null = null;
let echoGlyphState: EchoGlyphState | null = null;
let progressiveFonts: ResidentProgressiveFonts | null = null;
const sharedOutlineFaces: SharedOutlineFaces = new Map();
/** Set while `commandInit` builds and sends its reply: whole-face requests wait until the host knows the session. */
let holdWholeFaceRequests = false;
let heldWholeFaceRequest: { session: string; incarnation: number; epoch: number } | null = null;

/** Replaces the sliced faces of the registered fonts; the old ones stop installing outlines. */
function setProgressiveFonts(next: ResidentProgressiveFonts | null): void {
  if (progressiveFonts !== next) progressiveFonts?.dispose();
  progressiveFonts = next;
}

function requestWholeFaces(identity: { session: string; incarnation: number; epoch: number }): void {
  if (holdWholeFaceRequests) {
    heldWholeFaceRequest = identity;
    return;
  }
  reply({ id: 0, ok: true, fontRequirementsHint: { ...identity, wholeFaces: true } });
}

function releaseWholeFaceRequests(): void {
  holdWholeFaceRequests = false;
  const held = heldWholeFaceRequest;
  heldWholeFaceRequest = null;
  if (held) requestWholeFaces(held);
}
let commandFontSlots: { ids: (number | null)[]; substituteOf: (number | undefined)[] } | null = null;
let echoGlyphGeneration = 0;
const offscreenCanvases = new Map<string, OffscreenCanvas>();
const offscreenBackBuffers = new Map<string, OffscreenCanvas>();
const pendingOffscreenPageIds = new Set<string>();
let activeOffscreenPageIds = new Set<string>();
let commandDisplayWindow: [number, number] | undefined;
let offscreenDpr = 1;
let offscreenZoom = 1;
// Present-time caret painting. `caretPaintRect` is what the current frame
// wants painted, `paintedCaretPageId/Key` what is on screen. Caret-composited
// pages keep their back-buffer raster (`intactBackBuffers`) so the line can be
// dropped by re-presenting without raster or engine work; plain presents
// detach their bitmap and stay zero-copy.
let caretStyle: ResidentCaretPaintStyle = { color: '#000', width: 2 };
let caretPaintRect: YrsResidentCaretRect | null = null;
let paintedCaretPageId: string | null = null;
let paintedCaretKey: string | null = null;
let caretStage: OffscreenCanvas | null = null;
const intactBackBuffers = new Set<string>();
let trap: Error | null = null;
let commandEnginePoisoned = false;
let projectionFailure: SessionFailure | null = null;
// A bootstrap laid out only the body's first pages: the request to finish
// it, then the finished layout until `completeLayout` hands it over.
interface LayoutRequest {
  extras: string;
  layoutExtras?: string;
}
let incompleteLayout:
  | (LayoutRequest & { layoutInput: string; workerAuthoritative?: boolean })
  | null = null;
let completedLayout:
  | (LayoutRequest & { layoutJson: string; headersFootersJson: string | undefined })
  | null = null;
// A `completeLayout` measured a few blocks at a time, as operations queued
// behind the requests that arrive meanwhile.
interface SlicedCompletion {
  id: number;
  expectedFrameEpoch: number;
  paintCaret: boolean;
  /** Body blocks per step. */
  blocks: number;
  begun: boolean;
  /** Times a change in between abandoned the pass. */
  restarts: number;
  /** The command session whose certified prefix this completes; its frames publish the result. */
  commandOwner?: DocxCommandHost;
}
let slicedCompletion: SlicedCompletion | null = null;
const COMPLETION_RESTARTS = 3;
const COMMAND_COMPLETION_BLOCKS = 64;
const COMPLETION_IDLE_MS = 300;
const ALL_BLOCKS = 2 ** 32 - 1;

interface BackgroundPageBuild {
  request: Extract<DocxEngineWorkerRequest, { type: 'buildPages' }>;
  owner: ResidentEngineSession;
  frameEpoch: number;
  frames: Uint8Array[];
  offset: number;
  started: number;
  engineMs: number;
  pagesPerSlice: number;
}
let backgroundPageBuild: BackgroundPageBuild | null = null;
const BACKGROUND_SLICE_PAGES = 4;

// The request being handled, and the requests answered with a trap.
let handlingId = 0;
const trappedIds = new Set<number>();

onDisplayListQuerySourceFailure((error) => {
  if (isEngineTrap(error)) trapped(handlingId, error as Error);
});

/** Least time between two progress notices. */
const PROGRESS_INTERVAL_MS = 1_000;
const runningIds = new Set<number>();
let progressReported = 0;

/** Tells the client a running request is still working; engine loops call it through `__betterofficeEngineProgress`. */
function reportProgress(): void {
  if (runningIds.size === 0) return;
  const now = performance.now();
  if (now - progressReported < PROGRESS_INTERVAL_MS) return;
  progressReported = now;
  scope.postMessage({ id: 0, ok: true, progress: [...runningIds].at(-1)! } satisfies DocxEngineWorkerResponse);
}
Object.assign(globalThis, { __betterofficeEngineProgress: reportProgress });

const WORKER_STARTED = Symbol.for('betteroffice.docx.worker.started');

export function startWorker(workerScope: DedicatedWorkerGlobalScope): void {
  const flags = workerScope as unknown as Record<symbol, unknown>;
  if (flags[WORKER_STARTED]) return;
  flags[WORKER_STARTED] = true;
  scope = workerScope;
  scope.onmessage = (
    event: MessageEvent<DocxEngineWorkerRequest | DocxEngineWorkerHostModule>
  ) => {
    const message = event.data;
    interruptSaveWarmup(message.type);
    if (message.type === 'editModule') {
      resolveHostEditModule(shipsWasmAsset && message.module instanceof WebAssembly.Module ? message.module : null);
      scheduleSaveWarmup();
      return;
    }
    if (message.type === 'prepare-save') {
      scheduleSaveWasmPreload();
      return;
    }
    scheduler.submit(classify(message));
    scheduleSaveWarmup();
  };
  scope.onmessageerror = () => resolveHostEditModule(null);
}


function nextHostEditModule(): Promise<WebAssembly.Module | null> {
  if (!shipsWasmAsset) return Promise.resolve(null);
  return new Promise((resolve) => {
    resolveHostEditModule = resolve;
  });
}

type ScheduledRequest = Exclude<DocxEngineWorkerRequest, { type: 'prepare-save' }>;

function classify(request: ScheduledRequest): SchedulerMessage {
  const run = () => runRequest(request);
  switch (request.type) {
    case 'edit': {
      const admittedHost = commandHost;
      const policy = admittedHost?.policy(request.command) ?? {
        lane: 'input' as const, reorderable: false, mutates: true, reframes: true,
      };
      return {
        ...policy,
        ...(isUserInputCommand(request.command.kind) ? { userInput: true, holdsIdleTasks: true } : {}),
        run: () => {
          if (commandHost && commandHost !== admittedHost) commandHost.policy(request.command);
          return runRequest(request);
        },
      };
    }
    case 'checkpoint':
      return { ...(commandHost?.checkpointPolicy() ?? { lane: 'input', reorderable: false }), run };
    case 'commandInit':
      return { lane: 'input', reorderable: false, reframes: true, run };
    case 'requestFullFrame':
      return { lane: 'input', reorderable: false, reframes: true, run };
    case 'applyInput':
    case 'applyDelete':
      return { lane: 'input', userInput: true, holdsIdleTasks: true, mutates: true, run };
    case 'applyUpdate':
    case 'syncUpdate':
    case 'commandUpdate':
      return { lane: 'collab', userInput: true, mutates: true, run };
    case 'proposal':
      if (request.operation.kind === 'snapshot') return { lane: 'interactive', run };
      return {
        lane: 'input', mutates: true,
        ...(request.operation.kind === 'setStates' ? { userInput: true, holdsIdleTasks: true } : {}), run,
      };
    case 'open':
    case 'openSource':
    case 'previewSource':
    case 'bootstrap':
    case 'sync':
    case 'destroy':
      return { lane: 'input', mutates: true, run };
    case 'warm':
    case 'decodeFontFace':
      return { lane: 'input', run };
    case 'documentRead':
      return {
        lane: 'interactive',
        ...(request.expectVersion !== undefined ? { reorderable: true } : {}), run,
      };
    case 'fontRequirements':
    case 'encodeState':
    case 'revisionCount':
    case 'layoutJson':
    case 'save':
      return { lane: 'interactive', run };
    case 'buildPages':
      return {
        lane: 'interactive', reframes: true, key: 'pages', run,
        ...(request.background ? {
          replaceableBy: 'pages',
          supersede: () => replyDropped({ id: request.id, ok: true, pageBuildSuperseded: true }),
        } : {}),
      };
    case 'buildFrame':
    case 'commandViewport':
    case 'releasePages':
    case 'completeLayout':
    case 'attachCanvases':
    case 'eraseCaret':
      return { lane: 'interactive', reframes: true, run };
  }
}

function isUserInputCommand(kind: string): boolean {
  return kind === 'refreshPageNumbers' || kind === 'moveEmbed' || kind === 'resizeObject' || kind === 'moveObject' || kind === 'setSectionMargins' || kind === 'setTabStops' || kind === 'removeTabStop' || kind === 'setHyperlink' || kind === 'setObjectProperties' || kind === 'setSectionProperties' || kind === 'setNoteProperties' || kind === 'setWatermark' || kind === 'setContentControlValue' || kind === 'addRepeatingItem' || kind === 'removeRepeatingItem' || kind === 'openPart' || kind === 'ensurePart' || kind === 'removePart' || kind === 'replaceMatches' || kind === 'undo' || kind === 'redo' || kind === 'select' || kind === 'insertText' || kind === 'replaceSelection' ||
    kind === 'deleteBackward' || kind === 'deleteForward' || kind === 'paragraphBreak' || kind === 'lineBreak' ||
    kind === 'toggleMark' || kind === 'formatRange' || kind === 'clearFormatting' ||
    kind === 'setParagraphAttrs' || kind === 'applyParagraphStyle' || kind === 'formatSelection' || kind === 'toggleStrike' ||
    kind === 'toggleList' || kind === 'changeIndent' || kind === 'insertImage' || kind === 'insertEquation' || kind === 'insertShape' || kind === 'setShape' || kind === 'insertFootnote' || kind === 'deleteFootnote' || kind === 'insertTable' ||
    kind === 'pasteFragment' ||
    kind === 'replacePasteFragment' ||
    kind === 'insertPageBreak' || kind === 'insertSectionBreak' ||
    kind === 'autoFitTable' ||
    kind === 'setTableBorders' || kind === 'setTableProperties' || kind === 'setTableHeaderRows';
}

function isLegacyMutation(request: DocxEngineWorkerRequest): boolean {
  return request.type === 'applyInput' || request.type === 'applyDelete' ||
    request.type === 'applyUpdate' || request.type === 'syncUpdate' || request.type === 'sync' ||
    (request.type === 'bootstrap' && request.opened === true) ||
    (request.type === 'proposal' && request.operation.kind !== 'snapshot');
}

async function runRequest(request: ScheduledRequest): Promise<void> {
  runningIds.add(request.id);
  progressReported = performance.now();
  try {
    if (trap || projectionFailure) throw trap ?? projectionFailure;
    handlingId = request.id;
    if ((commandHost || openedViaSource) && isLegacyMutation(request)) {
      throw new Error('Legacy mutations are unavailable in a worker command session');
    }
    if (commandHost && request.type !== 'edit' && request.type !== 'checkpoint' &&
      request.type !== 'commandInit' && request.type !== 'requestFullFrame' &&
      request.type !== 'commandUpdate' && request.type !== 'buildPages' && request.type !== 'commandViewport' &&
      request.type !== 'decodeFontFace') {
      await commandHost.withFrameWork(() => handle(request));
    } else await handle(request);
    primeSaveSeedStatesOnce();
  } catch (error) {
    replyFailure(request.id, error);
  } finally {
    runningIds.delete(request.id);
  }
}

/** Answers a request that will not run; after a trap, as the trap's failure. */
function replyDropped(response: DocxEngineWorkerResponse & { ok: true }): void {
  if (trap) replyFailure(response.id, trap);
  else reply(response);
}

function replyFailure(id: number, error: unknown): void {
  // Once trapped, every failure is the trap's, answered once per request.
  const failure = trap ?? error;
  if (isEngineTrap(failure)) {
    trapped(id, failure as Error);
    return;
  }
  const unknownOutcome = isCommandOutcomeUnknownError(failure);
  if (unknownOutcome && isEngineTrap(failure.cause)) commandEnginePoisoned = true;
  if (projectionFailure) {
    reply({ id, ok: false, terminal: true, error: projectionFailure.message, failureCode: projectionFailure.code });
    return;
  }
  if (unknownOutcome || failure instanceof SessionFailure) {
    const message = collaboration && unknownOutcome
      ? `Command ${failure.refusal.seq} has an unknown outcome` : failure.message;
    reply({
      id, ok: false, error: message,
      commandError: {
        name: failure.name, message,
        ...(unknownOutcome ? { refusal: failure.refusal } : {}),
      },
      ...(failure instanceof SessionFailure ? { failureCode: failure.code } : {}),
    });
    return;
  }
  reply({
    id,
    ok: false,
    error: error instanceof Error ? error.message : String(error),
    ...(failure instanceof SaveUnavailableError ? { code: 'save-unavailable' as const } : {}),
    ...(failure instanceof SourceCutKeptError ? { code: 'cut-kept' as const } : {}),
    ...(failure instanceof InvalidSelectionError ? { code: 'invalid-selection' as const } : {}),
    ...(isTableUnavailableRefusal(failure) ? { code: 'table-unavailable' as const } : {}),
  });
}

/** A trap leaves the module unusable: `id` is answered as terminal, and nothing succeeds after. */
function trapped(id: number, error: Error): void {
  if (trappedIds.has(id)) return;
  trappedIds.add(id);
  trap = error;
  let memory: ReturnType<typeof wasmModuleMemories> = [];
  try { memory = wasmModuleMemories(); } catch {}
  const failed = outOfMemoryBytes(error, memory);
  reply({
    id,
    ok: false,
    error:
      failed > 0
        ? `Document worker ran out of memory allocating ${failed} bytes: ${error.message}`
        : `Document worker trapped: ${error.message}`,
    terminal: true,
    ...(failed > 0 ? { outOfMemory: true } : {}),
  }, [], memory);
}

async function handle(request: ScheduledRequest): Promise<void> {
  if (request.type === 'decodeFontFace') {
    try {
      await preloadEditWasm();
      const face = copyDecodedFace(decodePackedFontFace(fontBytes(request.bytes), request.codec,
        request.dict === undefined ? undefined : fontBytes(request.dict), request.maxOutput));
      reply({ id: request.id, ok: true, decodedFontFace: face },
        face.payload === undefined ? [face.font] : [face.font, face.payload]);
    } catch (error) {
      if (isEngineTrap(error)) throw error;
      const message = error instanceof Error ? error.message : String(error);
      reply({ id: request.id, ok: false, error: message, commandError: { name: 'Error', message } });
    }
    return;
  }
  if (!['edit', 'checkpoint', 'documentRead', 'fontRequirements', 'encodeState', 'revisionCount', 'layoutJson'].includes(request.type) &&
    !(request.type === 'proposal' && request.operation.kind === 'snapshot')) commandFrameChanges?.causes?.add('other');
  if (session && request.type === 'sync') validateFontsBaseRevision(request.snapshot);
  if (
    request.type !== 'documentRead' && request.type !== 'fontRequirements' &&
    request.type !== 'encodeState' && request.type !== 'revisionCount' &&
    request.type !== 'save' &&
    request.type !== 'warm' &&
    !(request.type === 'proposal' && request.operation.kind === 'snapshot')
  ) supersedeBackgroundPageBuild();
  if (request.type === 'warm') {
    try {
      if (request.hostModule && shipsWasmAsset) {
        const timer = setTimeout(() => resolveHostEditModule(null), RESIDENT_HOST_MODULE_WAIT_MS);
        await preloadEditWasmFrom(
          hostEditModule.then((module) => {
            clearTimeout(timer);
            return module;
          })
        );
      } else {
        await preloadEditWasm();
      }
      reply({ id: request.id, ok: true });
    } catch (error) {
      // No session exists yet, so a failed load is retried by the next request.
      if (request.hostModule) hostEditModule = nextHostEditModule();
      reply({
        id: request.id,
        ok: false,
        error: error instanceof Error ? error.message : String(error),
      });
    }
    return;
  }
  if (request.type === 'destroy') {
    destroySession();
    return;
  }
  if (request.type === 'previewSource') {
    if (!session || !openedViaSource || commandHost) throw new Error('A source preview requires an opened source before commands');
    await replySourcePreview(request.id, session, request.preview, () => request.preview.layoutInput, performance.now());
    return;
  }
  if (request.type === 'commandInit') {
    if (typeof OffscreenCanvas !== 'function') {
      throw new Error('DOCX worker editing paints frames and needs OffscreenCanvas, which this runtime lacks; edit documents headless with the in-thread edit session');
    }
    if (!session || !openedDocument || previewing) {
      throw new Error('Worker commands require a whole opened document');
    }
    if (commandHost) throw new Error('Worker commands are already initialized');
    session.initializeComments(request.request.recoveryState?.comments);
    if (!commandHooksFactory) setResidentCommandHooksFactory(createResidentDocxCommandHooks);
    const { hostImages: decoded, ...init } = request.request;
    adoptHostImages(decoded);
    if (init.provisionalPages !== undefined &&
      (!Number.isSafeInteger(init.provisionalPages) || init.provisionalPages < 1)) {
      throw new TypeError('Invalid provisional pages');
    }
    if (openedViaSource) fontsRevision = -1;
    setFrameDisplayWindow(session, init.displayWindow, init.retainBuiltPages);
    hydrate({
      workerAuthoritative: true, clientId: 0, state: new Uint8Array(0), selection: null,
      fonts: init.fonts, fontsRevision: 0, renderInputs: [], measureInputs: [],
      layoutInput: init.layoutInput, layoutWithRegions: init.layoutWithRegions,
      layoutRevision: init.layoutRevision,
    }, undefined, false, false, undefined, undefined, init.fontRegistrationSlots ? init : undefined,
    !init.layoutWithRegions || init.provisionalPages === undefined);
    sourcePreviewing = false;
    if (init.selection) session.setSelection(init.selection.anchor, init.selection.focus);
    unsubscribe?.();
    unsubscribe = null;
    pendingUpdates = [];
    setProgressiveFonts(openProgressiveFonts(init.progressiveFonts, init));
    holdWholeFaceRequests = true;
    try {
      replyCommand(request.id, 'commandInitial', await bindResidentCommands(init).initial());
    } finally {
      releaseWholeFaceRequests();
    }
    return;
  }
  if (request.type === 'edit') {
    if (!commandLayout) await completeProvisionalLayout();
    if (!isSelectionStepCommand(request.command.kind)) {
      noteDocumentChange();
      fontRequirements = null;
      completedLayout = null;
    }
    const result = await requireCommandHost().handler(undefined, request.command);
    const ack = isTransferResult(result) ? result.value : result;
    if (!deferredSelectionFrames.delete(ack)) replyCommand(request.id, 'commandAck', result);
    else if (scheduler.pending().foreground === 0) replyCommandWithFrame(request.id, result);
    else {
      replyCommand(request.id, 'commandAck', result);
      postCommandFrame(0);
    }
    return;
  }
  if (request.type === 'checkpoint') {
    replyCommand(request.id, 'checkpoint', await requireCommandHost().checkpoint(undefined));
    return;
  }
  if (request.type === 'requestFullFrame') {
    replyCommand(request.id, 'commandAck', await requireCommandHost().requestFullFrame());
    return;
  }
  if (request.type === 'commandUpdate') {
    requireCommandHost();
    if (!session) throw new Error('Document worker is not initialized');
    if (collaboration) throw new Error('Collaboration merges use the ordered applyRemoteUpdate command');
    noteDocumentChange();
    fontRequirements = null;
    completedLayout = null;
    commandFrameChanges!.updates.push(request.update);
    postCommandFrame(request.id);
    return;
  }
  if (request.type === 'commandViewport') {
    const { start, end, frameEpoch } = request.request;
    if (!Number.isSafeInteger(start) || start < 0 || !Number.isSafeInteger(end) || end <= start ||
      !Number.isSafeInteger(frameEpoch) || frameEpoch < 0) throw new TypeError('Invalid command viewport');
    const host = requireCommandHost();
    if (end > (commandLayout?.certifiedPages() ?? end)) await completeCommandPrefix(host);
    commandFrameChanges!.viewport = request.request;
    postCommandFrame(request.id);
    if (frameEpoch > 0 && commandLayout?.certifiedPages() != null && !slicedCompletion) {
      slicedCompletion = {
        id: 0, expectedFrameEpoch: frameEpoch, paintCaret: false, blocks: COMMAND_COMPLETION_BLOCKS,
        begun: false, restarts: 0, commandOwner: host,
      };
      scheduleCompletion(slicedCompletion);
    }
    return;
  }
  if (request.type === 'openSource') {
    validateResidentSource(request.source);
    const source = request.source;
    if (session && (!previewing || commandHost || source.cut)) throw new Error('Document worker already holds a document');
    const replaced = previewing ? openedCut : null;
    if (session) destroySession(true);
    const started = performance.now();
    let opening: ResidentEngineSession | undefined;
    try {
      const pinned = source.collaboration;
      const reseeded = pinned?.clientClock !== undefined && pinned.initialUpdate === undefined;
      opening = await createResidentEngineSession(source.heapLimitBytes, reseeded ? undefined : pinned?.clientId ?? source.clientId, source.localizedNormalName);
      let opened = adoptResidentSource(opening, source);
      if (opened && !reseeded && pinned?.clientClock !== undefined &&
        stateVectorClock(opening.encodeStateVector(), opening.clientId) < pinned.clientClock) {
        destroySession(true);
        opening = await createResidentEngineSession(source.heapLimitBytes, undefined, source.localizedNormalName);
        opened = adoptResidentSource(opening, source);
      }
      if (!opened) {
        opening.destroy();
        reply({ id: request.id, ok: true, previewRefused: true });
        return;
      }
      const { document, hostJson } = opened;
      const embeddedFontFaces = opened.embeddedFontFaces ?? await extractEmbeddedFontFaces(document);
      if (source.collaboration) collaboration = createResidentCollaboration(opening, { onPipeOutput: schedulePipeOutput });
      const metadata = residentSourceMetadata(document);
      const identity = { clientId: opening.clientId, clientClock: stateVectorClock(opening.encodeStateVector(), opening.clientId) };
      const svgMedia = opening.svgMedia?.();
      svgMediaUrls = new Map(svgMedia?.map(({ source, url }) => [source, url]));
      const listed = svgMedia?.length ? { svgMedia } : {};
      if (source.preview) {
        await replySourcePreview(request.id, opening, typeof source.preview === 'object' ? source.preview : {},
          () => JSON.stringify(buildResidentRegionLayoutRequest(metadata, 24, {})), started, { sourceDocument: metadata, embeddedFontFaces, hostJson, ...identity, ...listed });
      } else {
        const stateVector = exactBuffer(opening.encodeStateVector());
        reply({ id: request.id, ok: true, sourceDocument: metadata, embeddedFontFaces, hostJson, stateVector, ...identity, ...listed },
          [stateVector, ...embeddedFontFaces.map(face => face.data)]);
      }
    } catch (error) {
      if (isEngineTrap(error)) throw error;
      if (opening && session === opening) destroySession(true);
      else opening?.destroy();
      if (replaced && await reopenSourceCut(replaced)) throw new SourceCutKeptError(error instanceof Error ? error.message : String(error));
      throw error;
    }
    return;
  }
  if (request.type === 'open') {
    // One document per worker, so every queued request addresses the one it was sent for;
    // only a preview gives way, to the whole document.
    if (session && (!previewing || request.previewBlocks !== undefined)) {
      throw new Error('Document worker already holds a document');
    }
    // The preview's memory goes before the whole package seeds; its pages stay painted.
    if (session) destroySession(true);
    openedSource = null;
    editorSaves = { full: false };
    saveSeedStatesPrimed = false;
    const opening = await createResidentEngineSession(request.heapLimitBytes, undefined, request.localizedNormalName);
    let hostJson: string | null;
    try {
      if (request.previewBlocks === undefined) opening.setDirectBatches(true);
      hostJson =
        request.previewBlocks === undefined
          ? opening.openDocx(new Uint8Array(request.bytes), request.digest, request.generation)
          : opening.openDocxPreview(
              new Uint8Array(request.bytes),
              request.previewBlocks,
              request.previewParagraphBudget
            );
    } catch (error) {
      if (!(isEngineTrap(error))) opening.destroy();
      throw error;
    }
    if (hostJson === null) {
      opening.destroy();
      reply({ id: request.id, ok: true, previewRefused: true });
      return;
    }
    proposals?.destroy();
    proposals = null;
    session = opening;
    if (request.previewBlocks === undefined) openedVersion = undefined;
    openedDocument = { heapLimitBytes: request.heapLimitBytes };
    previewing = request.previewBlocks !== undefined;
    if (!previewing) {
      openedSource = { bytes: request.bytes, hostJson, localizedNormalName: request.localizedNormalName };
    }
    const stateVector = exactBuffer(session.encodeStateVector());
    reply({ id: request.id, ok: true, hostJson, stateVector }, [stateVector]);
    return;
  }
  if (request.type === 'bootstrap') {
    const replacement = !request.opened ? replacementCommandInit() : null;
    const source = replacement ? openedSource : null;
    if (!request.opened) {
      // Reopening the same source keeps its media tokens, so its decoded pictures stay valid.
      const pictures = source ? { images: new Map(hostImages), urls: svgMediaUrls } : null;
      if (pictures) hostImages.clear();
      destroySession(request.keepSurfaces === true);
      if (pictures) {
        for (const [key, image] of pictures.images) hostImages.set(key, image);
        svgMediaUrls = pictures.urls;
      }
      openedVersion = null;
      // The worker is a genuine yrs peer. Reusing the main replica's client id
      // makes a fast structural input race overlap one client's clock range and
      // corrupt the update; a fresh id lets yrs merge queued/local operations
      // safely while the main replica applies worker updates with local origin.
      session = await createResidentEngineSession(request.heapLimitBytes, undefined, source?.localizedNormalName);
      if (source) session.openDocx(new Uint8Array(source.bytes), undefined, undefined, false);
    } else if (!session || !openedDocument) {
      throw new Error('Document worker has no opened document');
    } else if (
      request.heapLimitBytes !== undefined &&
      request.heapLimitBytes !== openedDocument.heapLimitBytes
    ) {
      throw new Error('Document worker opened its document under another heap limit');
    }
    unsubscribe?.();
    unsubscribe = null;
    previewFinalPages = null;
    clearProvisionalFinalPages();
    setFrameDisplayWindow(session, request.displayWindow, request.retainBuiltPages);
    const { layoutJson, layoutMeta, provisional } = hydrate(
      request.snapshot,
      request.provisionalPages,
      request.layoutExtras !== undefined,
      request.opened !== true,
      request.layoutReply,
      request.headersFootersEpoch,
      undefined,
      !replacement || !viewportFirst({ ...replacement, layoutWithRegions: request.snapshot.layoutWithRegions })
    );
    if (previewFinalPages !== null || provisionalFinalPages !== null) {
      setFrameDisplayWindow(session, request.displayWindow, request.retainBuiltPages);
    }
    if (provisional) {
      incompleteLayout = {
        layoutInput: request.snapshot.layoutInput,
        workerAuthoritative: request.snapshot.workerAuthoritative,
        extras: request.extras,
        layoutExtras: request.layoutExtras,
      };
    }
    if (replacement) {
      if (source) session.markProjectionStories(session.geometryReader.storyIds());
      openedSource = source;
      const host = bindResidentCommands({
        ...replacement,
        fonts: request.snapshot.fonts,
        layoutInput: request.snapshot.layoutInput,
        layoutWithRegions: request.snapshot.layoutWithRegions,
        layoutRevision: request.snapshot.layoutRevision,
        extras: frameExtras(request.extras, request.layoutExtras, layoutMeta ? headersFootersPayload : undefined),
        displayWindow: request.displayWindow,
        retainBuiltPages: request.retainBuiltPages,
      });
      const initial = await host.initial();
      const ack = isTransferResult(initial) ? initial.value : initial;
      reply({
        id: request.id, ok: true, commandInitial: ack,
        ...ack.frame.payload,
        selection: ack.selection ? { anchor: ack.selection.anchor, head: ack.selection.focus } : null,
        ...(layoutMeta ? { layoutMeta } : {}),
        ...(layoutJson ? { layoutJson } : {}),
        ...(provisional ? { layoutProvisional: true } : {}),
      }, [...(isTransferResult(initial) ? initial.transfer : []),
        ...(layoutMeta ? [layoutMeta.pageSizes.buffer as ArrayBuffer] : [])]);
      return;
    }
    subscribe();
    const started = performance.now();
    const frame = session.buildDisplayListFrame(
      frameExtras(request.extras, request.layoutExtras, layoutMeta ? headersFootersPayload : undefined),
      request.expectedFrameEpoch
    );
    await replyFrame(
      request.id,
      frame,
      performance.now() - started,
      pendingUpdates,
      undefined,
      started,
      false,
      false,
      request.layoutExtras === undefined ? undefined : (layoutMeta ?? layoutJson ?? undefined),
      provisional
    );
    return;
  }
  if (request.type === 'fontRequirements') {
    if (!session) throw new Error('Document worker is not initialized');
    const requirementsJson = layoutFontRequirements(session, commandShownText
      ? withShownText(request.layoutInput, commandShownText()) : request.layoutInput);
    requestedRequirements = { owner: session, layoutInput: request.layoutInput };
    fontRequirementsHinted = false;
    fontRequirements = {
      version: session.proposalEngine.version(),
      layoutInput: request.layoutInput,
      requirementsJson,
    };
    reply({ id: request.id, ok: true, requirementsJson });
    return;
  }
  if (request.type === 'encodeState') {
    if (!session) throw new Error('Document worker is not initialized');
    const state = exactBuffer(session.encodeState());
    let peerMetadata: ArrayBuffer | undefined;
    let peerMetadataReason: string | undefined;
    if (request.peerMetadata) {
      if (!session.encodePeerMetadata) {
        peerMetadataReason = 'missing-capability: Worker cannot encode peer metadata';
      } else {
        try {
          peerMetadata = exactBuffer(session.encodePeerMetadata());
        } catch (error) {
          if (!(error instanceof Error) || error.name !== 'PeerMetadataError') throw error;
          const code = (error as Error & { code?: string }).code;
          peerMetadataReason = `${code ?? 'metadata-error'}: ${error.message}`;
        }
      }
    }
    reply(
      {
        id: request.id,
        ok: true,
        state,
        ...(request.peerMetadata ? { peerMetadata, peerMetadataReason } : {}),
        version: session.proposalEngine.version(),
        proposals: proposals?.exportState() ?? { previewVersion: 0, entries: [] },
      },
      peerMetadata ? [state, peerMetadata] : [state]
    );
    return;
  }
  if (request.type === 'save') {
    if (saveWarmupSaveReceivedAt !== null) {
      saveWarmupStats.saveDelayMs = performance.now() - saveWarmupSaveReceivedAt;
      saveWarmupSaveReceivedAt = null;
    }
    if (previewing) throw new SaveUnavailableError('Document worker is still opening');
    if (!session || (!openedSource && !openedParsed)) {
      throw new SaveUnavailableError('Document worker has no opened document to save');
    }
    const held = pendingUpdates;
    pendingUpdates = [];
    const before = session.proposalEngine.version();
    try {
      await preloadSaveWasm();
      const { comments: projected, commentIds } = documentComments(session, request.comments, request.commentsSource);
      const comments = projected ?? request.comments;
      editorSaves.commentIds = commentIds;
      const saved = openedParsed ? await session.saveDocument(request.host, comments, editorSaves) : await session.save(
        new Uint8Array(openedSource!.bytes),
        openedSource!.hostJson,
        request.host,
        comments,
        editorSaves,
        request.stories
      );
      const bytes = saved.slice(0);
      // What the editor copy lacks: the paragraph IDs this save recorded and repairs its updates caused.
      const updates = request.stateVector
        ? [exactBuffer(session.encodeStateAsUpdate(request.stateVector))]
        : [];
      const stateVector = exactBuffer(session.encodeStateVector());
      const { keptUnchanged, structureDropped } = editorSaves;
      const answer = {
        saved: bytes, updates, stateVector, version: session.proposalEngine.version(),
        ...(keptUnchanged || structureDropped ? { saveReport: { keptUnchanged, structureDropped } } : {}),
      };
      if (commandHost && answer.version !== before) {
        writingSaves += 1;
        // Identities the save assigned change the document as a remote update would; the answer waits for their frame.
        noteDocumentChange();
        fontRequirements = null;
        completedLayout = null;
        commandFrameChanges!.layoutStale = true;
        postCommandFrame(request.id, answer, [bytes, ...updates, stateVector]);
      } else reply({ id: request.id, ok: true, ...answer }, [bytes, ...updates, stateVector]);
    } finally {
      pendingUpdates = held;
    }
    return;
  }
  if (request.type === 'revisionCount') {
    if (!session) throw new Error('Document worker is not initialized');
    // Host proposals' revisions are not the document's own.
    const proposed = new Set(proposals?.snapshot().proposals.flatMap((p) => p.revisionIds));
    reply({ id: request.id, ok: true, revisionCount: session.revisionCount(proposed) });
    return;
  }
  if (request.type === 'eraseCaret') {
    caretPaintRect = null;
    if (paintedCaretPageId !== null) await replayOffscreen(false);
    reply({ id: request.id, ok: true });
    return;
  }
  if (!session) throw new Error('Document worker is not initialized');
  if (request.type === 'proposal') {
    if (!(commandHost ? layoutReady : unsubscribe)) {
      throw new Error('Document worker has not laid out its document');
    }
    pendingUpdates = [];
    let committed = false;
    try {
      const registry = proposals ??= createProposalRegistry(session.proposalEngine);
      const previousVersion = session.proposalEngine.version();
      const known = new Set(registry.snapshot().proposals.map((proposal) => proposal.id));
      const since = session.storiesChangedSince(Number.MAX_SAFE_INTEGER).revision;
      let result: DocxProposalResult | undefined;
      let projectionStories: string[] = [];
      switch (request.operation.kind) {
        case 'propose':
          result = registry.propose(request.operation.peerStateVector
            ? { ...request.operation.request, expectVersion: session.proposalEngine.version() }
            : request.operation.request);
          break;
        case 'setStates':
          result = registry.setStates(request.operation.peerStateVector
            ? { ...request.operation.request, expectVersion: session.proposalEngine.version() }
            : request.operation.request);
          break;
        case 'withdraw':
          result = registry.withdraw(request.operation.peerStateVector
            ? { ...request.operation.request, expectVersion: session.proposalEngine.version() }
            : request.operation.request);
          break;
        case 'removeComment':
          try {
            const story = session.selection()?.head.story ?? 'body';
            session.applyRawOps(story, [{ op: 'removeComment', id: request.operation.id }]);
            projectionStories = [story];
          } catch {}
          break;
      }
      committed = request.operation.kind !== 'snapshot';
      const changedStories = session.storiesChangedSince(since).stories;
      if (result?.ok) {
        projectionStories = [...proposalProjectionStories(known, result, changedStories)];
      }
      session.markProjectionStories(projectionStories);
      if (changedStories.length > 0) completedLayout = null;
      const updates = pendingUpdates.map(exactBuffer);
      const peerDiff = 'peerStateVector' in request.operation && request.operation.peerStateVector
        ? exactBuffer(session.encodeStateAsUpdate(request.operation.peerStateVector))
        : undefined;
      const stateVector = exactBuffer(session.encodeStateVector());
      const snapshot = registry.snapshot();
      const version = snapshot.version;
      const geometry = computeProposalGeometryMirror(
        session.geometryReader,
        snapshot,
        version === previousVersion && (
          version === lastProposalMirrorVersion || hasCachedYrsSidebarProjection(session.geometryReader)
        )
      );
      lastProposalMirrorVersion = geometry.version;
      const unchangedFonts =
        fontRequirements?.version === previousVersion &&
        request.operation.kind === 'propose' &&
        result?.ok === true &&
        proposalRevisionPreview(snapshot) === undefined &&
        asciiProposalFontsUnchanged(session, request.operation.request, result);
      fontRequirements =
        fontRequirements && (unchangedFonts ||
          (request.operation.kind === 'snapshot' && fontRequirements.version === snapshot.version))
          ? { ...fontRequirements, version: snapshot.version }
          : null;
      if (unchangedFonts && fontRequirements) {
        const requirements = JSON.parse(fontRequirements.requirementsJson) as { characterBits?: string; characters?: string[] }[];
        if (requirements.some(requirement => requirement.characterBits || requirement.characters?.length)) {
          fontRequirements = previewFontRequirements(session, fontRequirements.layoutInput, undefined, snapshot.version);
        }
      }
      // A decision changes only the preview: the host's next input is its last one previewing it.
      const preview = proposalRevisionPreview(snapshot);
      if (
        request.operation.kind === 'setStates' &&
        result?.ok === true &&
        changedStories.length === 0 &&
        requestedRequirements?.owner === session
      ) {
        fontRequirements = previewFontRequirements(
          session,
          requestedRequirements.layoutInput,
          preview,
          snapshot.version
        );
      }
      reply(
        {
          id: request.id,
          ok: true,
          proposal: {
            ...(result === undefined ? {} : { result }),
            mirror: { version, proposals: registry.exportState() },
            changedStories,
            projectionStories,
            updates,
            ...(peerDiff === undefined ? {} : { peerDiff }),
            stateVector,
            geometry,
            ...(fontRequirements
              ? { fontRequirements: {
                  layoutInput: fontRequirements.layoutInput,
                  requirementsJson: fontRequirements.requirementsJson,
                } }
              : {}),
          },
        },
        [...updates, stateVector, ...(peerDiff === undefined ? [] : [peerDiff])]
      );
    } catch (error) {
      if (trap) throw trap;
      if (isEngineTrap(error)) throw error;
      reply({
        id: request.id,
        ok: false,
        error: error instanceof Error ? error.message : String(error),
        ...(committed || pendingUpdates.length > 0 ? { terminal: true } : {}),
      });
    } finally {
      pendingUpdates = [];
    }
    return;
  }
  if (request.type === 'documentRead') {
    const engine = session.proposalEngine;
    if (request.expectVersion !== undefined && engine.version() !== request.expectVersion) {
      reply({ id: request.id, ok: true, superseded: true });
      return;
    }
    let value: unknown;
    let transfer: Transferable[] = [];
    switch (request.read.kind) {
      case 'commentInsertionRange':
        value = readCommentInsertionRange(session, request.read.paraId, request.read.search);
        break;
      case 'commentSelectionRange':
        value = currentSelectionRange(session, request.read.selection);
        break;
      case 'collabStateVector':
        value = session.encodeStateVector();
        break;
      case 'collabDiff':
        value = readResidentCollaborationState(session, request.read.stateVector);
        break;
      case 'collabDiffChunks': {
        const chunks = session.encodeStateAsUpdateChunks(request.read.stateVector, request.read.maxChunkBytes);
        transfer = chunks.map(chunk => chunk.buffer as ArrayBuffer);
        value = chunks;
        break;
      }
      case 'collabPresence':
        value = !retainedFrame || engine.version() !== request.read.expectVersion || retainedLayoutVersion !== engine.version() ||
          request.read.expectFrameEpoch !== retainedFrame.frameEpoch || request.read.expectLayoutRevision !== layoutRevision
          ? null : await readResidentPresence(session, retainedFrame, request.read.peers, request.read.pages, layoutRevision);
        break;
      case 'rawSelectionInfo': {
        const { anchor, focus } = request.read.selection;
        if (anchor.story !== focus.story) throw new Error('Cross-story selection is unavailable');
        value = session.selectionText({ story: anchor.story, start: anchor, end: focus });
        break;
      }
      case 'clipboardSlice': {
        const resident = session;
        const reader = {
          storySegments: (story: string) => resident.storySegments(story),
          tablePayload: (story: string, index: number) => resident.tablePayload(story, index),
          mediaDataUrl: (source: string) => resident.mediaDataUrl(source),
        };
        const { anchor, focus } = request.read.selection;
        const cells = request.read.cells === undefined ? session.cellSelection() : request.read.cells;
        const multiCell = !!cells && (cells.anchor.story !== cells.head.story ||
          cells.anchor.tableIndex !== cells.head.tableIndex ||
          cells.anchor.row !== cells.head.row || cells.anchor.column !== cells.head.column);
        if (multiCell && cells) {
          const raw = session.tablePayload(cells.anchor.story, cells.anchor.tableIndex);
          if (raw && isUnavailableTablePayload(raw)) throw tableUnavailableError();
          const payload = clipboardTablePayload(raw);
          const anchors = payload ? tableAnchors(payload).anchors : [];
          const holds = anchors.some((cell) => focus.story === cell.story) ||
            (anchors.some((cell) => focus.story.startsWith(`${cell.story}:`)) &&
              shownStory(session, rootOf(focus.story), null, focus.story));
          if (holds) {
            value = readClipboardSlice(reader, { cells });
            break;
          }
        }
        if (anchor.story !== focus.story) throw new InvalidSelectionError('Cross-story selection is unavailable');
        value = readClipboardSlice(reader, {
          story: anchor.story,
          from: storyOffsetForLoc(session.geometryReader, anchor),
          to: storyOffsetForLoc(session.geometryReader, focus),
        }, commandInit ? (JSON.parse(commandInit.layoutInput) as { renderEnv?: YrsRenderEnv }).renderEnv?.themeColors : undefined);
        break;
      }
      case 'validateEdits':
        value = engine.validateEdits(request.read.request);
        break;
      case 'isInContents':
        value = session.isInContents(request.read.story, request.read.paraId);
        break;
      case 'contentControlHandles': {
        const frame = retainedFrame && retainedLayoutVersion === engine.version() ? retainedFrame : undefined;
        value = readControlHandles(session, frame, layoutRevision,
          frame && (() => residentDisplayListQueries(session!, frame)));
        break;
      }
      case 'fontOutlinesInstalled':
        await progressiveFonts?.whenInstalled();
        value = { lateInstalls: progressiveFonts?.lateInstalls ?? 0 };
        break;
      case 'partSnapshot':
        value = { metadata: partMetadata(session.partDocument()), geometry: retainedFrame && retainedLayoutVersion === engine.version() ? session.partGeometry(retainedFrame) : [],
          frameEpoch: retainedFrame && retainedLayoutVersion === engine.version() ? retainedFrame.frameEpoch : null, layoutRevision };
        break;
      case 'properties':
        value = readResidentProperties(session, request.read.target);
        break;
      case 'sectionProperties':
        value = session.sectionProperties(request.read.paragraphs);
        break;
      case 'exportStructuredWithPages': {
        if (commandLayout?.complete()) postCommandFrame(0);
        let currentRequest = request.read.currentRequest;
        if (request.read.workerFonts === true && commandInit?.layoutWithRegions) {
          try {
            const input = JSON.parse(currentRequest);
            const owned = JSON.parse(commandInit.layoutInput);
            if (input?.measurement && typeof input.measurement === 'object' && !Array.isArray(input.measurement) && owned.measurement?.fontChains) {
              const { fontChains, standInFonts } = owned.measurement;
              input.measurement = { ...input.measurement, fontChains, standInFonts };
              currentRequest = JSON.stringify(input);
            }
          } catch {}
        }
        value = session.exportStructuredWithPagesJson(
          request.read.options,
          resolveLayoutReservationInput(session, currentRequest)
        );
        break;
      }
      case 'listContentControls':
        value = session.listContentControls(request.read.options);
        break;
      case 'findContentControls':
        value = session.findContentControls(request.read.query, request.read.options);
        break;
      case 'shape': {
        const { id, selection } = request.read;
        try {
          const range = id === undefined && selection ? currentSelectionRange(session, selection) : null;
          value = session.shapeProperties(id !== undefined ? { id }
            : selectedShape(range ? { story: range.story, ...range.start } : undefined, range ? { story: range.story, ...range.end } : undefined));
        } catch (error) {
          if (shapeRefusal(error) === null) throw error;
          value = null;
        }
        break;
      }
      case 'rangeHighlights':
        value = !retainedFrame || engine.version() !== request.read.expectVersion || retainedLayoutVersion !== engine.version() ||
          (request.read.expectFrameEpoch !== undefined && request.read.expectFrameEpoch !== retainedFrame.frameEpoch) ||
          (request.read.expectLayoutRevision !== undefined && request.read.expectLayoutRevision !== layoutRevision)
          ? null : await readResidentRangeHighlights(session, retainedFrame, request.read.ranges, layoutRevision);
        break;
      case 'reviewSnapshot': {
        const registry = proposals ??= createProposalRegistry(engine);
        const frame = retainedFrame;
        const layoutVersion = retainedLayoutVersion ?? commandLayout?.certifiedVersion() ?? null;
        const previewVersion = registry.snapshot().previewVersion;
        const published = commandFrameChanges?.reviewFrame;
        const review = !frame || layoutVersion !== engine.version() ||
          (commandHost && (published?.frameEpoch !== frame.frameEpoch || published?.previewVersion !== previewVersion)) ||
          (request.read.expectPreviewVersion !== undefined && request.read.expectPreviewVersion !== previewVersion)
          ? null : await readResidentReviewSnapshot(session, registry, frame, layoutRevision, {
            queries: (at, version) => commandQueries?.(at, version), index: displayPositionIndex(session),
          });
        value = commandHost && review && (review.previewVersion !== previewVersion || review.version !== layoutVersion ||
          registry.snapshot().previewVersion !== previewVersion || engine.version() !== layoutVersion || retainedFrame?.frameEpoch !== frame?.frameEpoch)
          ? null : review;
        if (value) rememberReviewList(session);
        break;
      }
      case 'toolbarMetadata':
        value = openedSource ? readResidentToolbarMetadata(openedSource.hostJson)
          : openedParsedToolbar ? openedParsedToolbar() : { styles: [], fontFamilies: [] };
        break;
      case 'paragraphIdentities':
        value = session.paragraphIdentities();
        break;
      case 'resolveParagraphAnchors':
        value = {
          results: request.read.anchors.map((anchor) => engine.resolveParagraphAnchor(anchor)),
        };
        break;
      case 'document': {
        if (previewing || (!openedSource && !openedParsed)) throw new Error('The document worker holds no full document');
        await preloadSaveWasm();
        const { host, comments, commentsSource } = request.read;
        value = await session.readDocument(editorSaves, openedSource, { host, ...documentComments(session, comments, commentsSource) });
        break;
      }
      case 'readParagraphs':
        value = engine.readParagraphs(request.read.request);
        break;
      case 'commentLiveness':
        value = readResidentCommentLiveness(session, request.read.includeComments);
        break;
      case 'readRevisions':
      case 'readReview': {
        const owned = new Set(proposals?.snapshot().proposals.flatMap((proposal) => proposal.revisionIds));
        const revisions = session.geometryReader.listRevisions()
          .filter((revision) => !owned.has(revision.revisionId));
        value = request.read.kind === 'readReview' ? { revisions, comments: readResidentReviewComments(session) } : revisions;
        rememberReviewList(session);
        break;
      }
      case 'listStories':
        value = session.listStories();
        break;
      case 'readStories':
        value = session.readStories(request.read.request);
        break;
      case 'findText':
        value = engine.findText(request.read.request);
        break;
      case 'findMatches':
        value = engine.version() !== request.read.expectVersion ? null : findBodyMatches(
          session.geometryReader,
          residentBodyPositions(session.geometryReader),
          request.read.searchText,
          request.read.options
        );
        break;
      case 'navigationTarget':
        value = resolveNavigationTarget(
          session.geometryReader,
          request.read.story,
          request.read.paraId
        );
        break;
      case 'reviewTarget':
        value = readReviewTarget(session, request.read.target);
        break;
      case 'textRangeTarget': {
        const reader = session.geometryReader;
        const version = reader.version();
        const resolved = resolveAnchorTarget(reader, { kind: 'range', version, range: request.read.range }, version);
        value = resolved.ok ? { start: resolved.ranges[0]!.start, end: resolved.ranges.at(-1)!.end } : null;
        break;
      }
      case 'anchorTargets': {
        const reader = session.geometryReader;
        value = computeAnchorTargetGeometry(reader, request.read.targets, () =>
          hiddenRanges(reader, reader.version(), proposals?.snapshot() ?? null)
        );
        break;
      }
      case 'searchText':
        value = readResidentSearch(
          {
            ...session.geometryReader,
            searchText: session.searchText,
            resolveStickyPosition: session.resolveStickyPosition,
          },
          request.read.query,
          request.read.caseSensitive,
          request.read.carry
        );
        break;
      case 'pointPosition':
        value = request.read.nativePoint ? retainedFrame && retainedLayoutVersion === engine.version()
          ? await readResidentPointer(session, retainedFrame, layoutRevision, request.read.nativePoint, request.read.expectVersion) : null : resolveYrsPointPosition(
          displayPositionIndex(session),
          request.read.hit,
          request.read.expectVersion
        );
        break;
      case 'findParagraphs':
        value = findParagraphs(session.geometryReader, request.read.query, request.read);
        break;
      case 'selectionUnit':
        value = resolveSelectionUnit(
          displayPositionIndex(session),
          request.read.story,
          request.read.position,
          request.read.unit,
          request.read.expectVersion
        );
        break;
      case 'selectionText':
        value = resolveSelectionText(
          displayPositionIndex(session),
          request.read.story,
          request.read.anchor,
          request.read.head,
          request.read.expectVersion
        );
        break;
      case 'bookmarkTarget':
        value = resolveBookmarkTarget(displayPositionIndex(session), request.read.story, request.read.name, engine.version());
        break;
      case 'bookmarkPosition':
        value = resolveBookmarkPosition(
          displayPositionIndex(session),
          request.read.story,
          request.read.name,
          request.read.expectVersion
        );
        break;
      case 'selectionInfo':
        value = resolveSelectionInfo(
          displayPositionIndex(session),
          request.read.story,
          request.read.anchor,
          request.read.head,
          request.read.expectVersion
        );
        break;
      case 'paragraphTarget':
        value = resolveParagraphTarget(
          displayPositionIndex(session),
          request.read.story,
          request.read.paraId,
          request.read.expectVersion
        );
        break;
      case 'commentTarget':
        value = resolveCommentTarget(
          displayPositionIndex(session),
          request.read.story,
          request.read.commentId,
          request.read.expectVersion
        );
        break;
      case 'revisionTarget':
        value = resolveRevisionTarget(
          displayPositionIndex(session),
          request.read.story,
          request.read.revisionId,
          request.read.expectVersion
        );
        break;
      case 'sidebar': {
        const sidebar = readSidebar(session.geometryReader, request.read.commentIds, request.read.expectVersion);
        if (sidebar) rememberReviewCards(session, sidebar.trackedChanges.entries);
        value = sidebar;
        break;
      }
      case 'headings':
        value = readOutlineHeadings(session.geometryReader, request.read.expectVersion,
          new Set(proposals?.snapshot().proposals.flatMap((proposal) => proposal.revisionIds)));
        break;
      case 'pageTexts':
        value = !retainedFrame || retainedLayoutVersion !== engine.version() ||
          (request.read.expectFrameEpoch !== undefined && request.read.expectFrameEpoch !== retainedFrame.frameEpoch) ||
          (request.read.expectLayoutRevision !== undefined && request.read.expectLayoutRevision !== layoutRevision)
          ? null : { pages: JSON.parse(session.pageTextsJson(Uint32Array.from(request.read.pages))),
            frameEpoch: retainedFrame.frameEpoch, layoutRevision };
        break;
      case 'adjacentRevision': {
        const { selection, direction } = request.read;
        // Others may have edited in front of the selection since the page saw it.
        const now = selection && currentSelectionRange(session, selection);
        value = readAdjacentRevision(session.geometryReader,
          now ? { anchor: { story: now.story, ...now.start }, focus: { story: now.story, ...now.end } } : selection, direction,
          new Set(proposals?.snapshot().proposals.flatMap((proposal) => proposal.revisionIds)));
        break;
      }
      case 'stickyAnchors': {
        const currentSession = session;
        const { locs, words } = request.read;
        const held = locs.map((loc, index) => {
          try {
            const said = words?.[index];
            return said && !holdsWords(currentSession, loc, said) ? null : readCommandStickyPosition(currentSession, loc);
          } catch {
            return null;
          }
        });
        if (held[0] && held[1]) readCommandStickyRange(currentSession, held[0], held[1]);
        value = held;
        break;
      }
    }
    reply({ id: request.id, ok: true, read: { version: engine.version(), value } }, transfer);
    return;
  }
  if (request.type === 'layoutJson') {
    if (!retainedRegions || request.layoutRevision !== layoutRevision ||
      retainedLayoutVersion !== session.proposalEngine.version()) {
      reply({ id: request.id, ok: true, layoutJsonStatus: 'stale' });
    } else {
      reply({ id: request.id, ok: true, layoutJsonStatus: 'ok',
        layoutRevision, layoutJson: session.retainedLayoutJson() });
    }
    return;
  }
  if (request.type === 'sync') {
    unsubscribe?.();
    unsubscribe = null;
    previewFinalPages = null;
    clearProvisionalFinalPages();
    setFrameDisplayWindow(session, request.displayWindow, request.retainBuiltPages);
    const { layoutJson, layoutMeta, provisional } = hydrate(
      request.snapshot,
      request.provisionalPages,
      request.layoutExtras !== undefined,
      true,
      request.layoutReply,
      request.headersFootersEpoch
    );
    if (previewFinalPages !== null || provisionalFinalPages !== null) {
      setFrameDisplayWindow(session, request.displayWindow, request.retainBuiltPages);
    }
    if (provisional) {
      incompleteLayout = {
        layoutInput: request.snapshot.layoutInput,
        workerAuthoritative: request.snapshot.workerAuthoritative,
        extras: request.extras,
        layoutExtras: request.layoutExtras,
      };
    }
    subscribe();
    const started = performance.now();
    const frame = session.buildDisplayListFrame(
      frameExtras(request.extras, request.layoutExtras, layoutMeta ? headersFootersPayload : undefined),
      request.expectedFrameEpoch
    );
    await replyFrame(
      request.id,
      frame,
      performance.now() - started,
      pendingUpdates,
      undefined,
      started,
      false,
      request.paintCaret,
      request.layoutExtras === undefined ? undefined : (layoutMeta ?? layoutJson ?? undefined),
      provisional
    );
    return;
  }
  if (request.type === 'buildPages') {
    const limit = previewFinalPages === null
      ? provisionalFinalPages
      : Math.min(previewFinalPages, provisionalFinalPages ?? previewFinalPages);
    const pages = limit === null ? request.pages : request.pages.filter((index) => index < limit);
    if (request.hostImages) {
      const owner = request.hostImagesFor;
      if (!commandHost || !commandInit || !owner || owner.session !== commandInit.session ||
        owner.incarnation !== commandInit.incarnation || owner.epoch !== commandInit.epoch) {
        // Pictures decoded for a command session this worker no longer holds.
        for (const { image } of request.hostImages) image.close();
        reply({ id: request.id, ok: true });
        return;
      }
      adoptHostImages(request.hostImages);
      commandFrameChanges!.repaintPictures = true;
    }
    if (commandHost) {
      for (const page of pages) commandFrameChanges!.pages.add(page);
      postCommandFrame(request.id);
      return;
    }
    if (request.background && pages.length > BACKGROUND_SLICE_PAGES) {
      const build: BackgroundPageBuild = {
        request: pages === request.pages ? request : { ...request, pages },
        owner: session, frameEpoch: request.expectedFrameEpoch,
        frames: [], offset: 0, started: performance.now(), engineMs: 0,
        pagesPerSlice: BACKGROUND_SLICE_PAGES,
      };
      backgroundPageBuild = build;
      scheduler.schedule({
        kind: 'pageBuild', version: scheduler.version, generation: scheduler.generation,
        onStale: () => 'cancel',
        cancel: () => {
          if (backgroundPageBuild === build) supersedeBackgroundPageBuild();
        },
        fail: (error) => {
          if (backgroundPageBuild === build) backgroundPageBuild = null;
          replyFailure(build.request.id, error);
        },
        run: async (budgetMs) => {
          if (backgroundPageBuild !== build) return 'done';
          if (trap) throw trap;
          handlingId = build.request.id;
          return (await backgroundPageSlice(build, budgetMs)) ? 'done' : 'yield';
        },
      });
      return;
    }
    setFrameDisplayWindow(session);
    // Pages of the provisional frame build between steps, as before a completion.
    pendingUpdates = [];
    const started = performance.now();
    const frame = session.buildDisplayPagesFrame(pages, request.expectedFrameEpoch);
    await replyFrame(
      request.id,
      frame,
      performance.now() - started,
      pendingUpdates,
      undefined,
      started,
      false,
      request.paintCaret
    );
    return;
  }
  if (request.type === 'releasePages') {
    if (
      !retainedFrame ||
      retainedFrame.frameEpoch !== request.expectedFrameEpoch ||
      request.pages.some(
        ({ index, pageId }) => retainedFrame!.pages[index]?.pageId.toString() !== pageId
      )
    ) {
      reply({ id: request.id, ok: true, superseded: true });
      return;
    }
    const started = performance.now();
    const frame = session.releaseDisplayPagesFrame(
      request.pages.map(({ index }) => index),
      request.expectedFrameEpoch
    );
    if (frame === null) {
      reply({ id: request.id, ok: true, superseded: true });
      return;
    }
    await replyFrame(
      request.id,
      frame,
      performance.now() - started,
      [],
      undefined,
      started,
      false,
      request.paintCaret
    );
    return;
  }
  if (request.type === 'completeLayout') {
    if (!commandLayout) setFrameDisplayWindow(session);
    if (incompleteLayout && request.sliceBlocks && !commandLayout) {
      supersedeSlicedCompletion();
      slicedCompletion = {
        id: request.id,
        expectedFrameEpoch: request.expectedFrameEpoch,
        paintCaret: request.paintCaret,
        blocks: request.sliceBlocks,
        begun: false,
        restarts: 0,
      };
      scheduleCompletion(slicedCompletion);
      return;
    }
    await completeProvisionalLayout();
    await replyCompletedLayout(request.id, request.expectedFrameEpoch, request.paintCaret);
    return;
  }
  if (request.type === 'buildFrame') {
    if (!incompleteLayout?.workerAuthoritative) await completeProvisionalLayout();
    setFrameDisplayWindow(session, request.displayWindow, request.retainBuiltPages);
    pendingUpdates = [];
    const started = performance.now();
    const frame = session.buildDisplayListFrame(request.extras, request.expectedFrameEpoch);
    await replyFrame(
      request.id,
      frame,
      performance.now() - started,
      pendingUpdates,
      undefined,
      started,
      false,
      request.paintCaret
    );
    return;
  }
  if (request.type === 'applyUpdate' || request.type === 'syncUpdate') {
    noteDocumentChange();
    fontRequirements = null;
    if (request.update.length > 0 || request.type === 'applyUpdate') session.applyUpdate(request.update);
    if (request.type === 'applyUpdate') {
      if (request.selection) session.setSelection(request.selection.anchor, request.selection.head);
    } else {
      const repair = exactBuffer(session.encodeStateAsUpdate(request.stateVector));
      const stateVector = exactBuffer(session.encodeStateVector());
      reply({
        id: request.id,
        ok: true,
        version: session.proposalEngine.version(),
        stateVector,
        repair,
      }, [stateVector, repair]);
    }
    return;
  }
  if (request.type === 'attachCanvases') {
    const environmentChanged =
      offscreenCanvases.size > 0 &&
      (offscreenDpr !== request.devicePixelRatio || offscreenZoom !== request.zoom);
    // Pages needing pixels: freshly transferred canvases plus retained
    // canvases re-entering the active window (their buffers were zeroed when
    // they left it).
    const forcedPageIds = new Set(request.pages.map((page) => page.pageId));
    for (const pageId of request.activePageIds) {
      if (!activeOffscreenPageIds.has(pageId)) forcedPageIds.add(pageId);
    }
    for (const { pageId, canvas } of request.pages) offscreenCanvases.set(pageId, canvas);
    activeOffscreenPageIds = new Set(request.activePageIds);
    offscreenDpr = request.devicePixelRatio;
    offscreenZoom = request.zoom;
    caretStyle = request.caretStyle;
    for (const [pageId, canvas] of offscreenCanvases) {
      if (!activeOffscreenPageIds.has(pageId)) {
        // out of the page window: release the bitmap but KEEP the canvas —
        // a transferred surface can never be re-transferred, so the element
        // must stay usable for re-entry
        releaseOffscreenPageCanvas(canvas);
        offscreenBackBuffers.delete(pageId);
        forgetOffscreenPagePixels(pageId);
      }
    }
    // A dpr/zoom change repaints every active page; otherwise only the forced
    // set needs pixels — surviving active pages keep their bitmaps.
    await replayOffscreen(environmentChanged ? true : forcedPageIds);
    reply({ id: request.id, ok: true });
    return;
  }
  await completeProvisionalLayout();
  noteDocumentChange();
  fontRequirements = null;
  // The edit replaces the pagination a cached completion's frame would paint.
  completedLayout = null;
  setFrameDisplayWindow(session, request.displayWindow, request.retainBuiltPages);
  session.setSelection(request.selection.anchor, request.selection.head);
  pendingUpdates = [];
  const started = performance.now();
  try {
    const applied =
      request.type === 'applyDelete'
        ? request.profile
          ? session.applyDeleteProfiled(
              request.direction,
              request.expectedFrameEpoch,
              request.count
            )
          : {
              frame: session.applyDelete(
                request.direction,
                request.expectedFrameEpoch,
                request.count
              ),
              profile: undefined,
            }
        : request.profile
          ? session.applyInputProfiled(request.text, request.expectedFrameEpoch)
          : {
              frame: session.applyInput(request.text, request.expectedFrameEpoch),
              profile: undefined,
            };
    // Typing inside a surrogate pair lands before it and settles the caret after the text; the
    // host's sticky caret stays inside the pair, so it takes this one.
    let settled: CollaborationCursor | null = null;
    if (request.type === 'applyInput') {
      const sent = request.selection.head;
      const head = session.selection()?.head;
      const expected = sent.offset + docxInputText(request.text).length;
      if (head && (head.paraId !== sent.paraId || head.offset !== expected)) {
        settled = session.encodeSelection();
      }
    }
    await replyFrame(
      request.id,
      applied.frame,
      performance.now() - started,
      pendingUpdates,
      applied.profile,
      started,
      request.selection.head.story === 'body',
      request.paintCaret,
      undefined,
      false,
      request.type === 'applyDelete' ? session.residentDeletedUnits() : undefined,
      [],
      settled
    );
  } catch (error) {
    if (trap) throw trap;
    if (isEngineTrap(error)) throw error;
    const message = error instanceof Error ? error.message : String(error);
    reply({
      id: request.id,
      ok: false,
      error: message,
      // A write into a table cell with no story or into locked contents is refused before the engine changes anything.
      residentUnavailable: message.includes('resident input state is not ready') ||
        (pendingUpdates.length === 0 && (isCellHasNoStoryRefusal(error) || isLockedContentRefusal(error))),
      // The edit committed here but never reached the host: this replica is
      // no longer the host's, so the host must replace it.
      ...(pendingUpdates.length > 0 ? { terminal: true } : {}),
    });
  } finally {
    pendingUpdates = [];
  }
}

function validateFontsBaseRevision(snapshot: YrsResidentWorkerSnapshot): void {
  if (snapshot.fontsBaseRevision !== undefined && snapshot.fontsBaseRevision !== fontsRevision) {
    throw new Error('Document worker font base revision mismatch');
  }
}

const appliedLayoutReservations = new WeakMap<ResidentEngineSession, {
  version: string;
  key: string;
  reservations: DocxResolvedReservations;
}>();

function resolveLayoutReservationInput(
  engine: ResidentEngineSession,
  layoutInput: string,
  apply = false
): string {
  if (!layoutInput.includes('"reservationSets"')) {
    if (apply) appliedLayoutReservations.delete(engine);
    return layoutInput;
  }
  const input = JSON.parse(layoutInput) as { renderEnv?: YrsRenderEnv };
  const payload = input.renderEnv?.reservationSets;
  if (payload === undefined) {
    if (apply) appliedLayoutReservations.delete(engine);
    return layoutInput;
  }
  const version = engine.proposalEngine.version();
  const previous = appliedLayoutReservations.get(engine);
  const key = JSON.stringify(payload);
  let reservations = previous?.reservations ?? {};
  if (validReservationsPayload(payload) && payload.version === version) {
    reservations = previous?.version === version && previous.key === key
      ? previous.reservations
      : resolveReservations(engine.geometryReader, payload, version, previous?.reservations ?? null);
    if (apply) appliedLayoutReservations.set(engine, { version, key, reservations });
  }
  delete input.renderEnv!.reservationSets;
  input.renderEnv!.reservations = reservations;
  return JSON.stringify(input);
}

/**
 * Loads a snapshot and runs its layout, over the first `provisionalPages`
 * pages only when given; returns the region layout reply, which a full pass
 * serializes only when `reply` asks for it. Without `layout` the command
 * session it binds lays the document out.
 */
function hydrate(
  snapshot: YrsResidentWorkerSnapshot,
  provisionalPages?: number,
  reply = true,
  loadState = true,
  replyMode?: 'meta',
  knownHeadersFootersEpoch?: number,
  commandFonts?: DocxCommandInitRequest,
  layout = true
): { layoutJson: string | null; layoutMeta?: LayoutMetaV1; provisional: boolean } {
  if (!session) throw new Error('Document worker is not initialized');
  validateFontsBaseRevision(snapshot);
  layoutReady = false;
  supersedeSlicedCompletion();
  incompleteLayout = null;
  clearProvisionalFinalPages();
  completedLayout = null;
  if (loadState && !snapshot.workerAuthoritative) {
    noteDocumentChange();
    fontRequirements = null;
    session.loadState(snapshot.state);
  }
  session.setPartialDocument(snapshot.partialDocument === true);
  previewFinalPages = snapshot.partialDocument === true ? 0 : null;
  if (!snapshot.workerAuthoritative) {
    session.loadMediaSources(snapshot.mediaSources ?? '');
    session.loadNoteSeparators(snapshot.noteSeparators ?? new Uint8Array(0));
  }
  if (snapshot.fontsRevision !== fontsRevision) {
    if (snapshot.fontsBaseRevision === undefined) {
      session.clearFonts();
      glyphCache = null;
      setProgressiveFonts(null);
      for (const pageId of activeOffscreenPageIds) pendingOffscreenPageIds.add(pageId);
      intactBackBuffers.clear();
    }
    fontsRevision = -1;
    if (commandFonts) {
      const registered = registerCommandFonts(session, snapshot.fonts);
      commandFontSlots = {
        ids: registered.ids,
        substituteOf: snapshot.fonts.map((font) => font instanceof Uint8Array ? undefined : font.substituteOf),
      };
      const chains = typeof commandFonts.fontRegistrationSlots === 'object'
        ? commandFonts.fontRegistrationSlots.fontChains : undefined;
      snapshot.layoutInput = registered.remap(snapshot.layoutInput, chains);
      commandFonts.layoutInput = snapshot.layoutInput;
      commandFonts.extras = registered.remap(commandFonts.extras, chains);
      commandFonts.fontRegistrationSlots = undefined;
      commandFonts.fonts = [];
    } else {
      for (const font of snapshot.fonts) {
        if (font instanceof Uint8Array) session.registerFont(font);
        else session.registerSubstituteFont(font.substituteOf, font.family);
      }
    }
    fontsRevision = snapshot.fontsRevision;
  }
  snapshot.layoutInput = resolveLayoutReservationInput(session, snapshot.layoutInput, true);
  for (const { story, env } of snapshot.renderInputs) session.yrsBlocksForStory(story, env);
  for (const input of snapshot.measureInputs) session.measureParagraphJson(input);
  if (!layout) {
    layoutRevision = snapshot.layoutRevision;
    retainedRegions = snapshot.layoutWithRegions;
    retainedLayoutVersion = null;
    pendingUpdates = [];
    return { layoutJson: null, provisional: false };
  }
  let layoutJson: string | null = null;
  let metadata: RetainedLayoutMeta | undefined;
  let provisional = false;
  let pageCount: number | null = null;
  if (snapshot.layoutWithRegions && provisionalPages !== undefined) {
    layoutJson = session.layoutDocumentWithRegionsPrefixRetainedJson(
      snapshot.layoutInput,
      provisionalPages
    );
    const layout = JSON.parse(layoutJson) as {
      provisional?: boolean;
      layout: { pages: unknown[] };
    };
    provisional = layout.provisional === true;
    pageCount = layout.layout.pages.length;
  } else if (snapshot.layoutWithRegions && !reply) {
    session.layoutDocumentWithRegionsRetained(snapshot.layoutInput);
  } else if (snapshot.layoutWithRegions && replyMode === 'meta') {
    metadata = session.layoutDocumentWithRegionsRetainedMeta(snapshot.layoutInput);
    provisional = metadata.provisional;
    pageCount = metadata.pageCount;
  } else if (snapshot.layoutWithRegions) {
    // the retained reply leaves out the tens-of-MB measured arena
    layoutJson = session.layoutDocumentWithRegionsRetainedJson(snapshot.layoutInput);
    if (snapshot.partialDocument === true) {
      pageCount = (JSON.parse(layoutJson) as { layout: { pages: unknown[] } }).layout.pages.length;
    }
  } else {
    session.layoutDocumentJson(snapshot.layoutInput);
  }
  if (!snapshot.workerAuthoritative && snapshot.selection) {
    session.setSelection(snapshot.selection.anchor, snapshot.selection.head);
  }
  layoutRevision = snapshot.layoutRevision;
  retainedRegions = snapshot.layoutWithRegions;
  retainedLayoutVersion = session.proposalEngine.version();
  layoutReady = true;
  pendingUpdates = [];
  previewFinalPages = finalPreviewPageCount(
    snapshot.partialDocument,
    provisional,
    provisionalPages,
    pageCount
  );
  provisionalFinalPages = provisional && snapshot.partialDocument !== true
    ? provisionalPages ?? null
    : null;
  return {
    layoutJson,
    ...(metadata ? { layoutMeta: layoutMetaReply(metadata, knownHeadersFootersEpoch) } : {}),
    provisional,
  };
}

function retainedHeadersFootersPayload(): string {
  const payload = session?.retainedHeadersFootersJson() ?? 'null';
  if (payload !== headersFootersPayload) {
    headersFootersPayload = payload;
    headersFootersEpoch += 1;
  }
  return payload;
}

function layoutMetaReply(meta: RetainedLayoutMeta, knownEpoch = sentHeadersFootersEpoch): LayoutMetaV1 {
  const payload = retainedHeadersFootersPayload();
  const changed = knownEpoch !== headersFootersEpoch;
  return {
    v: LAYOUT_META_VERSION,
    layoutRevision,
    ...meta,
    headersFootersEpoch,
    ...(changed ? { headersFooters: payload } : {}),
  };
}

function forgetRequirementsCache(): void {
  requirementsCache?.release();
  requirementsCache = null;
}

/** `layoutInput` laid out with the given hidden-text setting and proposal preview, as the command session lays out. */
function withShownText(layoutInput: string, shown: ShownTextSettings): string {
  const input = JSON.parse(layoutInput) as { renderEnv?: Record<string, unknown> };
  const renderEnv = { ...input.renderEnv };
  for (const key of ['showHiddenText', 'trackedChangeAppearance', 'revisionPreview'] as const) {
    if (shown[key] === undefined) delete renderEnv[key];
    else renderEnv[key] = shown[key];
  }
  return JSON.stringify({ ...input, renderEnv });
}

function layoutFontRequirements(engine: ResidentEngineSession, layoutInput: string): string {
  const version = engine.proposalEngine.version();
  if (requirementsCache?.owner !== engine || requirementsCache.version !== version) {
    forgetRequirementsCache();
    requirementsCache = {
      owner: engine,
      version,
      byInput: new Map(),
      release: engine.onUpdate(forgetRequirementsCache),
    };
  }
  const cached = requirementsCache.byInput.get(layoutInput);
  if (cached !== undefined) return cached;
  const requirementsJson = engine.layoutFontRequirementsJson(resolveLayoutReservationInput(engine, layoutInput));
  if (requirementsCache.byInput.size >= REQUIREMENTS_CACHE_INPUTS) {
    requirementsCache.byInput.delete(requirementsCache.byInput.keys().next().value as string);
  }
  requirementsCache.byInput.set(layoutInput, requirementsJson);
  return requirementsJson;
}

/**
 * The font requirements of `layoutInput` previewing `preview`, keyed by the input the host builds
 * for it (its render environment with `revisionPreview` replaced), or null when they cannot be read.
 */
function previewFontRequirements(
  engine: ResidentEngineSession,
  layoutInput: string,
  preview: ReturnType<typeof proposalRevisionPreview>,
  version: string
): NonNullable<typeof fontRequirements> | null {
  try {
    if (engine.proposalEngine.version() !== version) return null;
    const request = JSON.parse(layoutInput) as { renderEnv?: Record<string, unknown> | null };
    if (!request.renderEnv || typeof request.renderEnv !== 'object') return null;
    if (preview === undefined) delete request.renderEnv.revisionPreview;
    else request.renderEnv.revisionPreview = preview;
    const next = JSON.stringify(request);
    return { version, layoutInput: next, requirementsJson: layoutFontRequirements(engine, next) };
  } catch (error) {
    // The host reads them itself and meets the failure there.
    if (trap) throw trap;
    if (isEngineTrap(error)) throw error;
    return null;
  }
}

function setFrameDisplayWindow(
  engine: ResidentEngineSession,
  window?: [number, number],
  retainBuiltPages?: boolean
): void {
  if (window) commandDisplayWindow = window;
  if (previewFinalPages !== null) {
    engine.setDisplayWindow(...finalPreviewDisplayWindow(window, previewFinalPages));
    engine.setDisplayRetainBuiltPages(window !== undefined && retainBuiltPages === true);
    engine.setWindowedIncrementalBuilds(true);
    return;
  }
  if (window) {
    if (provisionalFinalPages !== null) {
      provisionalDisplayWindow = { window, retainBuiltPages: retainBuiltPages === true };
      engine.setDisplayWindow(...finalPreviewDisplayWindow(window, provisionalFinalPages));
      engine.setDisplayRetainBuiltPages(false);
    } else {
      engine.setDisplayWindow(...window);
      engine.setDisplayRetainBuiltPages(retainBuiltPages === true);
    }
  }
  engine.setWindowedIncrementalBuilds(window !== undefined);
}

function clearProvisionalFinalPages(): void {
  provisionalFinalPages = null;
  if (session && provisionalDisplayWindow) {
    session.setDisplayWindow(...provisionalDisplayWindow.window);
    session.setDisplayRetainBuiltPages(provisionalDisplayWindow.retainBuiltPages);
  }
  provisionalDisplayWindow = null;
}

/**
 * Replaces a provisional layout with the full one before anything reads it,
 * finishing a sliced completion at once and answering its request first. A
 * command session's certified prefix completes inside the request's frame work
 * and publishes its completed frame instead.
 */
async function completeProvisionalLayout(): Promise<void> {
  if (commandLayout?.complete()) {
    postCommandFrame(0);
    return;
  }
  if (!session || !incompleteLayout) return;
  const waiting = slicedCompletion;
  slicedCompletion = null;
  const { layoutInput, ...request } = incompleteLayout;
  incompleteLayout = null;
  try {
    let layoutJson: string | undefined;
    if (waiting?.begun) {
      try {
        layoutJson = session.resumeRegionLayout(ALL_BLOCKS).layoutJson;
      } catch (error) {
        if (isEngineTrap(error)) throw error;
      }
    }
    completedLayout = {
      ...request,
      layoutJson: layoutJson ?? session.layoutDocumentWithRegionsRetainedJson(layoutInput),
      headersFootersJson: session.retainedHeadersFootersJson(),
    };
    clearProvisionalFinalPages();
    if (waiting) {
      await replyCompletedLayout(waiting.id, waiting.expectedFrameEpoch, waiting.paintCaret);
    }
  } catch (error) {
    // The waiting completion is answered too, and the request that finished it fails.
    if (waiting) replyFailure(waiting.id, error);
    throw error;
  }
}

/** Answers a `completeLayout` with the completed layout and its frame, or with none. */
async function replyCompletedLayout(
  id: number,
  expectedFrameEpoch: number,
  paintCaret: boolean
): Promise<void> {
  const completed = completedLayout;
  completedLayout = null;
  if (!session || !completed) {
    reply({ id, ok: true });
    return;
  }
  setFrameDisplayWindow(session);
  pendingUpdates = [];
  const started = performance.now();
  const frame = session.buildDisplayListFrame(
    frameExtras(completed.extras, completed.layoutExtras, completed.headersFootersJson),
    expectedFrameEpoch
  );
  await replyFrame(
    id,
    frame,
    performance.now() - started,
    pendingUpdates,
    undefined,
    started,
    false,
    paintCaret,
    completed.layoutJson
  );
}

// A zero-delay turn of the event loop, so requests that arrived meanwhile
// queue ahead of the next step.
const completionTurns = typeof MessageChannel === 'function' ? new MessageChannel() : null;
const turnCallbacks: Array<() => void> = [];
if (completionTurns) completionTurns.port1.onmessage = () => turnCallbacks.shift()?.();

function nextTurn(callback: () => void): void {
  if (!completionTurns) {
    setTimeout(callback, 0);
    return;
  }
  turnCallbacks.push(callback);
  completionTurns.port2.postMessage(null);
}

const scheduler = createResidentScheduler({
  now: () => performance.now(),
  turn: (callback) => nextTurn(callback),
  timer: (callback, ms) => {
    const handle = setTimeout(callback, ms);
    return () => clearTimeout(handle);
  },
  failed: () => {},
});

/**
 * The sliced font slots of the fonts just registered; null without any. A face
 * whose outlines the engine refuses asks the host, which owns `identity`, for
 * its whole faces.
 */
function openProgressiveFonts(
  specs: readonly ProgressiveFontSpec[] | undefined,
  identity: { session: string; incarnation: number; epoch: number } | null,
): ResidentProgressiveFonts | null {
  const owner = session;
  const slots = commandFontSlots;
  if (!owner || !slots || !specs?.length) {
    sharedOutlineFaces.clear();
    return null;
  }
  const fonts = new ResidentProgressiveFonts(
    specs, slots.ids, slots.substituteOf,
    { updateFontOutlines: (fontId, bytes) => owner.updateFontOutlines(fontId, bytes) },
    async (encoded, maxOutput) => {
      if (trap) throw trap;
      try {
        return copyDecodedFace(decodePackedFontFace(new Uint8Array(encoded), 'zstd', undefined, maxOutput)).font;
      } catch (error) {
        if (isEngineTrap(error)) trapped(0, error as Error);
        throw error;
      }
    },
    undefined, undefined, sharedOutlineFaces,
  );
  if (fonts.size === 0) return null;
  fonts.onFilled((owners) => {
    if (session !== owner || progressiveFonts !== fonts) return;
    glyphCache?.invalidateFonts(fonts.fontIdsOf(new Set(owners)));
    echoGlyphState = null;
  });
  fonts.onLateInstall(() => {
    if (session !== owner || progressiveFonts !== fonts) return;
    glyphCache = null;
    echoGlyphState = null;
    if (commandFrameChanges) commandFrameChanges.repaintPictures = true;
    if (commandHost) postCommandFrame(0);
  });
  if (identity) {
    fonts.onRefused(() => {
      if (session !== owner || progressiveFonts !== fonts) return;
      requestWholeFaces(identity);
    });
    fonts.onTrapped((error) => trapped(0, error));
    // A preview is about to be replaced; only an editing session fills its faces.
    fonts.scheduleFill();
  }
  return fonts;
}

/** Rasterizes a page once the outlines it draws from sliced faces are installed, or their wait runs out. */
async function rasterizePage(...args: Parameters<typeof rasterizeDisplayPageToBackBuffer>): Promise<void> {
  await ensureProgressiveOutlines([args[1]]);
  await rasterizeDisplayPageToBackBuffer(...args);
}

/** Installs the outlines `pages` draw from sliced faces, then drops their stale cached outlines. */
async function ensureProgressiveOutlines(pages: Iterable<unknown>): Promise<void> {
  const fonts = progressiveFonts;
  if (!fonts) return;
  const glyphs = new Map<number, Set<number>>();
  for (const page of pages) glyphsByFont(page, glyphs);
  const changed = await fonts.ensure(glyphs);
  if (changed.size === 0 || fonts !== progressiveFonts) return;
  glyphCache?.invalidateFonts(fonts.fontIdsOf(changed));
  echoGlyphState = null;
}

function supersedeBackgroundPageBuild(): void {
  const build = backgroundPageBuild;
  if (!build) return;
  backgroundPageBuild = null;
  replyDropped({ id: build.request.id, ok: true, pageBuildSuperseded: true });
}

async function backgroundPageSlice(build: BackgroundPageBuild, budgetMs: number): Promise<boolean> {
  if (session !== build.owner || (build.offset > 0 && retainedFrame?.frameEpoch !== build.frameEpoch)) {
    supersedeBackgroundPageBuild();
    return true;
  }
  setFrameDisplayWindow(build.owner);
  const started = performance.now();
  const pages = build.request.pages.slice(build.offset, build.offset + build.pagesPerSlice);
  const bytes = build.owner.buildDisplayPagesFrame(pages, build.frameEpoch);
  const elapsed = performance.now() - started;
  build.engineMs += elapsed;
  build.pagesPerSlice = Math.min(
    32,
    Math.max(BACKGROUND_SLICE_PAGES, Math.round((pages.length * budgetMs) / Math.max(1, elapsed)))
  );
  build.offset += pages.length;
  if (build.offset === build.request.pages.length) {
    backgroundPageBuild = null;
    await replyFrame(
      build.request.id, bytes, build.engineMs, [], undefined, build.started,
      false, build.request.paintCaret, undefined, false, undefined, build.frames
    );
    return true;
  }
  applyWorkerFrame(bytes);
  build.frameEpoch = retainedFrame!.frameEpoch;
  build.frames.push(bytes);
  return false;
}

function scheduleCompletion(completion: SlicedCompletion): void {
  scheduler.schedule({
    kind: 'completion', version: scheduler.version, generation: scheduler.generation,
    idleAfterInputMs: COMPLETION_IDLE_MS,
    onStale: () => 'continue',
    fail: (error) => {
      if (slicedCompletion === completion) slicedCompletion = null;
      if (!completion.commandOwner) replyFailure(completion.id, error);
      else if (completion.commandOwner === commandHost) {
        if (isEngineTrap(error)) replyFailure(0, error);
        else reply({ id: 0, ok: false, terminal: true, failureCode: 'message',
          error: error instanceof Error ? error.message : String(error) });
      }
    },
    run: async (budgetMs) => {
      if (slicedCompletion !== completion) return 'done';
      if (trap) throw trap;
      handlingId = completion.id;
      const owner = completion.commandOwner;
      if (owner) await owner.withFrameWork(() => completionSlice(completion, budgetMs));
      else await completionSlice(completion, budgetMs);
      if (slicedCompletion === completion) return 'yield';
      primeSaveSeedStatesOnce();
      return 'done';
    },
  });
}

async function completionSlice(completion: SlicedCompletion, budgetMs: number): Promise<void> {
  if (!session || slicedCompletion !== completion || !incompleteLayout) return;
  const owner = completion.commandOwner ? commandLayout : null;
  if (completion.commandOwner && (!owner || commandHost !== completion.commandOwner)) return;
  let progress;
  if (!completion.begun) {
    progress = owner ? owner.begin() : session.beginRegionLayout(incompleteLayout.layoutInput);
    completion.begun = true;
  } else {
    const started = performance.now();
    try {
      progress = owner ? owner.resume(completion.blocks) : session.resumeRegionLayout(completion.blocks);
    } catch (error) {
      if (isEngineTrap(error)) throw error;
      const message = error instanceof Error ? error.message : String(error);
      if (
        message !== 'no region layout to resume' &&
        message !== 'the document or its fonts changed since the region layout began'
      ) throw error;
      // A change in between abandoned the pass: begin again on the new state. Host
      // proposals the worker holds keep yielding to user requests; other changes
      // finish in one step once they keep coming.
      completion.begun = false;
      completion.restarts += 1;
      if (
        completion.restarts > COMPLETION_RESTARTS &&
        !incompleteLayout.workerAuthoritative &&
        !proposals
      ) {
        try {
          await completeProvisionalLayout();
        } catch {
          // Answered as the completion's failure.
        }
        return;
      }
      return;
    }
    const elapsed = Math.max(1, performance.now() - started);
    completion.blocks = Math.min(
      8192,
      Math.max(8, Math.round((completion.blocks * budgetMs) / elapsed))
    );
  }
  if (progress.layoutJson === undefined) {
    return;
  }
  if (owner) {
    slicedCompletion = null;
    postCommandFrame(0);
    return;
  }
  const { layoutInput: _input, ...request } = incompleteLayout;
  incompleteLayout = null;
  clearProvisionalFinalPages();
  slicedCompletion = null;
  completedLayout = {
    ...request,
    layoutJson: progress.layoutJson,
    headersFootersJson: session.retainedHeadersFootersJson(),
  };
  await replyCompletedLayout(completion.id, completion.expectedFrameEpoch, completion.paintCaret);
}

/** A snapshot or a new session replaces the layout a sliced completion was finishing. */
function supersedeSlicedCompletion(): void {
  const completion = slicedCompletion;
  slicedCompletion = null;
  if (completion && !completion.commandOwner) replyDropped({ id: completion.id, ok: true });
}

/**
 * The extras a frame is built with. For a layout this worker owns, the host
 * sends them without the header/footer payload, which only this layout has:
 * the session retains it after a region layout,
 * or a completed layout captured it.
 */
function frameExtras(
  extras: string,
  layoutExtras: string | undefined,
  headersFootersJson?: string
): string {
  if (layoutExtras === undefined) return extras;
  const retained =
    headersFootersJson ??
    (retainedRegions ? retainedHeadersFootersPayload() : undefined);
  const headersFooters =
    retained === undefined
      ? undefined
      : (JSON.parse(retained) as DisplayListBuildInputs['headersFooters']);
  return encodeDisplayListFrameExtras({
    ...(JSON.parse(layoutExtras) as DisplayListBuildInputs),
    ...(headersFooters ? { headersFooters } : {}),
  });
}

function subscribe(): void {
  if (!session) return;
  unsubscribe = session.onUpdate((update) => pendingUpdates.push(update.slice()));
}

function asciiProposalFontsUnchanged(
  engine: ResidentEngineSession,
  request: DocxProposalRequest,
  result: DocxProposalResult
): boolean {
  if (!result.ok || !fontRequirements) return false;
  const requirements = JSON.parse(fontRequirements.requirementsJson) as { scripts?: string[] }[];
  const input = JSON.parse(fontRequirements.layoutInput) as {
    renderEnv?: { revisionPreview?: Record<string, unknown> };
  };
  if (requirements.some(({ scripts }) => scripts && scripts.length > 0) ||
    Object.keys(input.renderEnv?.revisionPreview ?? {}).length > 0) return false;
  const stories = new Map<string, Set<string>>();
  for (const proposal of request.proposals) {
    const text = proposal.op === 'replaceText' ? proposal.replaceWith : proposal.text;
    if (!/^[\x20-\x7e]*$/.test(text)) return false;
    const record = result.snapshot.proposals.find(({ id }) => id === proposal.id);
    if (!record?.changed) continue;
    const { story, paraId } = record.paragraph;
    const paragraphs = stories.get(story) ?? new Set<string>();
    paragraphs.add(paraId);
    stories.set(story, paragraphs);
  }
  for (const [story, targets] of stories) {
    const found = new Map<string, number>();
    const spans = engine.geometryReader.paragraphSpans(story);
    for (let index = 0; index < spans.length; index += 1) {
      const { paraId } = spans[index]!;
      if (!targets.has(paraId)) continue;
      if (found.has(paraId)) return false;
      found.set(paraId, index);
    }
    if (found.size !== targets.size) return false;
    const indices = [...found.values()];
    for (const unit of engine.paragraphSegments(story, indices)) {
      let ascii = true;
      let existingText = false;
      for (const segment of unit) {
        if (segment.kind === 'text') {
          ascii &&= /^[\x20-\x7e]*$/.test(segment.text);
          existingText ||= segment.text.length > 0 && segment.attributes.ins == null;
        } else if (segment.kind !== 'pilcrow') {
          ascii = false;
        }
      }
      if (!ascii || !existingText) return false;
    }
  }
  return true;
}

/**
 * Drops the document. `keepSurfaces` keeps the attached page canvases, still
 * showing the old pages, for a document that replaces it page for page.
 */
function destroySession(keepSurfaces = false): void {
  cancelSaveWasmPreload();
  cancelSaveWarmup();
  scheduler.cancel((task) => task.kind === 'saveSeedPrime');
  saveWarmupOwner = null;
  collaboration?.dispose(); collaboration = null;
  commandEnginePoisoned = false;
  supersedeBackgroundPageBuild();
  fontRequirements = null;
  fontRequirementsHinted = false;
  forgetRequirementsCache();
  requestedRequirements = null;
  unsubscribe?.();
  unsubscribe = null;
  proposals?.destroy();
  layoutReady = false;
  proposals = null;
  releaseCommandHost?.();
  releaseCommandHost = null;
  if (session) releaseResidentDisplayListQueries(session);
  session?.destroy();
  closeHostImages();
  lastProposalMirrorVersion = null;
  session = null;
  commandHost = null;
  commandInit = null;
  commandLayout = null;
  sessionFonts?.dispose();
  sessionFonts = null;
  commandFrameChanges = null;
  positionIndex = null;
  commandDisplayWindow = undefined;
  openedDocument = null;
  openedSource = null;
  openedViaSource = false;
  openedParsed = false;
  openedParsedToolbar = null;
  sourcePreviewing = false;
  editorSaves = { full: false };
  saveSeedStatesPrimed = false;
  openedVersion = undefined;
  previewing = false;
  cutPartial = false;
  openedCut = null;
  previewFinalPages = null;
  clearProvisionalFinalPages();
  pendingUpdates = [];
  layoutRevision = 0;
  retainedRegions = false;
  retainedLayoutVersion = null;
  sentHeadersFootersEpoch = 0;
  fontsRevision = -1;
  supersedeSlicedCompletion();
  incompleteLayout = null;
  completedLayout = null;
  retainedFrame = null;
  glyphCache = null;
  sharedOutlineFaces.clear();
  setProgressiveFonts(null);
  commandFontSlots = null;
  offscreenBackBuffers.clear();
  pendingOffscreenPageIds.clear();
  if (!keepSurfaces) {
    offscreenCanvases.clear();
    activeOffscreenPageIds.clear();
  }
  caretPaintRect = null;
  paintedCaretPageId = null;
  paintedCaretKey = null;
  caretStage = null;
  intactBackBuffers.clear();
}

function forgetOffscreenPagePixels(pageId: string): void {
  intactBackBuffers.delete(pageId);
  if (paintedCaretPageId === pageId) {
    paintedCaretPageId = null;
    paintedCaretKey = null;
  }
}

function retainedPageByKey(frame: RetainedFrame, pageId: string) {
  return /^\d+$/.test(pageId) ? retainedFramePageById(frame, BigInt(pageId)) : undefined;
}

function setCommandRasterScale(scale: number, indices?: ReadonlySet<number>): void {
  if (!Number.isFinite(scale) || scale <= 0) throw new Error('Invalid pixel ratio');
  const previous = offscreenDpr * offscreenZoom;
  if (previous === scale) return;
  const pages = retainedFrame?.pages.filter(({ page, pageIndex }) => !page.unbuilt &&
    (indices === undefined || indices.has(pageIndex))) ?? [];
  const resized = pages.some(({ page }) => Math.ceil(page.width * previous) !== Math.ceil(page.width * scale) ||
    Math.ceil(page.height * previous) !== Math.ceil(page.height * scale));
  offscreenDpr = scale;
  offscreenZoom = 1;
  offscreenBackBuffers.clear();
  intactBackBuffers.clear();
  caretStage = null;
  paintedCaretPageId = null;
  paintedCaretKey = null;
  if (resized) for (const { pageId } of pages) pendingOffscreenPageIds.add(pageId.toString());
}

function applyWorkerFrame(bytes: Uint8Array, previewVersion?: number) {
  const delta = decodeFrameDelta(bytes);
  const published = commandFrameChanges?.reviewFrame;
  const inherited = published?.frameEpoch === retainedFrame?.frameEpoch && delta.baseFrameEpoch === retainedFrame?.frameEpoch
    ? published?.previewVersion : commandFrameChanges?.layoutPreviewVersion;
  retainedFrame = applyFrameDeltaOwned(retainedFrame, delta);
  if (commandHost && commandFrameChanges && (previewVersion ?? inherited) !== undefined) {
    commandFrameChanges.reviewFrame = { frameEpoch: retainedFrame.frameEpoch, previewVersion: (previewVersion ?? inherited)! };
  }
  for (const pageId of retainedFrame.damagedPageIds) pendingOffscreenPageIds.add(pageId.toString());
  return delta;
}

async function finalizeResidentFrame(
  bytes: Uint8Array,
  requireCaret = false,
  paintCaret = false,
  stageCommand = false,
  previewVersion?: number
) {
  let delta = applyWorkerFrame(bytes, previewVersion);
  const limit = provisionalFinalPages;
  if (session && limit !== null && retainedFrame) {
    const pages = retainedFrame.displayList.pages
      .filter((page) => page.pageIndex >= limit && !page.unbuilt)
      .map((page) => page.pageIndex);
    if (pages.length > 0) {
      const released = session.releaseDisplayPagesFrame(pages, retainedFrame.frameEpoch);
      if (released === null) throw new Error('Provisional display pages could not be released');
      bytes = session.buildDisplayPagesFrame([], 0);
      delta = applyWorkerFrame(bytes, previewVersion);
    }
  }
  const caret = session?.residentCaretSnapshot();
  if (!caret || !retainedFrame || !residentCaretSnapshotForFrame(caret, retainedFrame)) {
    throw new Error('Worker caret snapshot does not match the produced frame');
  }
  if (requireCaret && !caret.caretRect) {
    throw new Error('Worker input frame omitted collapsed caret geometry');
  }
  for (const pageId of pendingOffscreenPageIds) {
    const page = retainedPageByKey(retainedFrame, pageId);
    if (!page || page.page.unbuilt === true) pendingOffscreenPageIds.delete(pageId);
  }
  if (stageCommand) return { bytes, delta, caret };
  caretPaintRect = paintCaret ? (caret.caretRect ?? null) : null;
  for (const pageId of new Set([...offscreenCanvases.keys(), ...offscreenBackBuffers.keys()])) {
    const page = retainedPageByKey(retainedFrame, pageId);
    const unbuilt = page ? page.page.unbuilt === true : undefined;
    if (unbuilt === false) continue;
    const canvas = offscreenCanvases.get(pageId);
    if (unbuilt === undefined) offscreenCanvases.delete(pageId);
    else if (canvas) releaseOffscreenPageCanvas(canvas);
    offscreenBackBuffers.delete(pageId);
    forgetOffscreenPagePixels(pageId);
  }
  await replayOffscreen(false);
  return { bytes, delta, caret };
}

function parsedToolbar(document: import('../types/document').Document): () => DocxToolbarMetadata {
  let metadata: DocxToolbarMetadata | undefined;
  return () => (metadata ??= readParsedToolbarMetadata(document));
}

/** Parses `source` into `opening` and makes it the worker's document; null when the worker declines a cut. */
function adoptResidentSource(
  opening: ResidentEngineSession,
  source: DocxSourceOpenRequest
): { document: import('../types/document').Document; hostJson?: string; embeddedFontFaces?: EmbeddedFontFace[] } | null {
  let hostJson: string | undefined;
  let embeddedFontFaces: EmbeddedFontFace[] | undefined;
  let document: import('../types/document').Document;
  let partial = false;
  const options = { ...source, initialUpdate: source.collaboration?.initialUpdate };
  if (source.document) {
    opening.openDocument(source.document, options);
    document = source.document;
  } else if (source.cut) {
    const cut = opening.openDocxPreview(source.bytes!, source.cut.blocks, source.cut.paragraphBudget);
    if (cut === null) return null;
    hostJson = cut;
    const host = decodeDocxHostJson(hostJson, source.bytes!);
    document = host.document;
    embeddedFontFaces = getEmbeddedFontFaces(document.package.fontTable, host.embeddedFonts, host.fontTableRelationshipsXml);
    partial = host.wholeBody !== true;
  } else {
    hostJson = opening.openSourceDocx(source.bytes!, options);
    reportProgress();
    const host = decodeDocxHostJson(hostJson, source.bytes!);
    document = host.document;
    embeddedFontFaces = getEmbeddedFontFaces(document.package.fontTable, host.embeddedFonts, host.fontTableRelationshipsXml);
    reportProgress();
  }
  if (!source.cut) opening.setDirectBatches(true);
  session = opening;
  openedDocument = { heapLimitBytes: source.heapLimitBytes };
  openedViaSource = true;
  previewing = source.cut !== undefined;
  cutPartial = partial;
  openedCut = source.cut ? source : null;
  openedParsed = source.document !== undefined;
  openedParsedToolbar = source.document ? parsedToolbar(source.document) : null;
  openedSource = source.bytes && hostJson && !source.cut ? { bytes: exactBuffer(source.bytes), hostJson, localizedNormalName: source.localizedNormalName } : null;
  editorSaves = { full: false };
  saveSeedStatesPrimed = false;
  return { document, hostJson, embeddedFontFaces };
}

/** Restores a cut whose whole source failed to open, so the worker still holds the document its preview shows. */
async function reopenSourceCut(source: DocxSourceOpenRequest): Promise<boolean> {
  const opening = await createResidentEngineSession(source.heapLimitBytes, undefined, source.localizedNormalName);
  try {
    if (adoptResidentSource(opening, source)) return true;
    opening.destroy();
  } catch (error) {
    if (isEngineTrap(error)) throw error;
    if (session === opening) destroySession(true);
    else opening.destroy();
  }
  return false;
}

async function replySourcePreview(
  id: number,
  opening: ResidentEngineSession,
  preview: DocxSourcePreviewOptions,
  defaultLayoutInput: () => string,
  started: number,
  sourceOpened?: { sourceDocument: import('../types/document').Document; embeddedFontFaces?: EmbeddedFontFace[]; hostJson?: string; clientId: number; clientClock: number; svgMedia?: DocxSvgMedia[] }
): Promise<void> {
  sourcePreviewing = true;
  const pages = preview.pages ?? 1;
  const init: DocxCommandInitRequest = {
    session: '', incarnation: 0, epoch: 0, readOnly: true,
    fonts: preview.fonts ?? [], fontRegistrationSlots: preview.fontRegistrationSlots,
    layoutInput: preview.layoutInput ?? defaultLayoutInput(),
    layoutWithRegions: true, layoutRevision: 1, extras: preview.extras ?? '{}',
    displayWindow: preview.displayWindow ?? [0, pages],
  };
  setFrameDisplayWindow(opening, init.displayWindow, false);
  const layout = hydrate({
    workerAuthoritative: true, clientId: 0, state: new Uint8Array(0), selection: null,
    fonts: init.fonts, fontsRevision: 0, renderInputs: [], measureInputs: [],
    layoutInput: init.layoutInput, layoutWithRegions: true, layoutRevision: 1, partialDocument: cutPartial,
  }, pages, true, false, undefined, undefined, init.fontRegistrationSlots ? init : undefined);
  setProgressiveFonts(openProgressiveFonts(preview.progressiveFonts, null));
  if (layout.provisional) incompleteLayout = {
    layoutInput: init.layoutInput, workerAuthoritative: true, extras: init.extras,
  };
  setFrameDisplayWindow(opening, init.displayWindow, false);
  const extras = JSON.stringify({ ...JSON.parse(init.extras), headersFooters: JSON.parse(opening.retainedHeadersFootersJson() ?? 'null') });
  const bytes = opening.buildDisplayListFrame(extras, 0);
  await replyFrame(id, bytes, performance.now() - started, [], undefined, started,
    false, false, layout.layoutJson ?? undefined, layout.provisional, undefined, [], null, sourceOpened);
}

async function replyFrame(
  id: number,
  bytes: Uint8Array,
  engineMs: number,
  updates = pendingUpdates,
  engineProfile?: import('./index').YrsEngineApplyProfile,
  requestStarted = performance.now(),
  requireCaret = false,
  paintCaret = false,
  layoutReply?: string | LayoutMetaV1,
  layoutProvisional = false,
  deletedUnits?: number,
  precedingPageFrames: Uint8Array[] = [],
  selectionCursor: CollaborationCursor | null = null,
  sourceOpened?: { sourceDocument: import('../types/document').Document; embeddedFontFaces?: EmbeddedFontFace[]; hostJson?: string; clientId: number; clientClock: number; svgMedia?: DocxSvgMedia[] }
): Promise<void> {
  const layoutJson = typeof layoutReply === 'string' ? layoutReply : undefined;
  const layoutMeta = typeof layoutReply === 'object' ? layoutReply : undefined;
  const documentVersion = session?.proposalEngine.version();
  if (layoutReply !== undefined) retainedLayoutVersion = documentVersion ?? null;
  const documentPreview = previewing || sourcePreviewing;
  if (!previewing && openedVersion === undefined && documentVersion !== undefined) {
    openedVersion = documentVersion;
  }
  const documentAsOpened =
    !previewing && documentVersion !== undefined && documentVersion === openedVersion;
  applyWorkerFrame(bytes);
  const limit = provisionalFinalPages;
  if (session && limit !== null && retainedFrame) {
    const pages = retainedFrame.displayList.pages
      .filter((page) => page.pageIndex >= limit && !page.unbuilt)
      .map((page) => page.pageIndex);
    if (pages.length > 0) {
      const released = session.releaseDisplayPagesFrame(pages, retainedFrame.frameEpoch);
      if (released === null) throw new Error('Provisional display pages could not be released');
      bytes = session.buildDisplayPagesFrame([], 0);
      applyWorkerFrame(bytes);
    }
  }
  const caret = session?.residentCaretSnapshot();
  if (!caret || !retainedFrame || !residentCaretSnapshotForFrame(caret, retainedFrame)) {
    throw new Error('Worker caret snapshot does not match the produced frame');
  }
  if (requireCaret && !caret.caretRect) {
    throw new Error('Worker input frame omitted collapsed caret geometry');
  }
  const selection = session?.selection() ?? null;
  caretPaintRect = paintCaret ? (caret.caretRect ?? null) : null;
  // Pages no longer in the document drop their surfaces (their elements
  // unmounted main-side). An unbuilt page keeps its transferred canvas, which
  // can never be transferred again, and only loses its pixels.
  for (const pageId of pendingOffscreenPageIds) {
    const page = retainedPageByKey(retainedFrame, pageId);
    if (!page || page.page.unbuilt === true) pendingOffscreenPageIds.delete(pageId);
  }
  for (const pageId of new Set([...offscreenCanvases.keys(), ...offscreenBackBuffers.keys()])) {
    const page = retainedPageByKey(retainedFrame, pageId);
    const unbuilt = page ? page.page.unbuilt === true : undefined;
    if (unbuilt === false) continue;
    const canvas = offscreenCanvases.get(pageId);
    if (unbuilt === undefined) offscreenCanvases.delete(pageId);
    else if (canvas) releaseOffscreenPageCanvas(canvas);
    offscreenBackBuffers.delete(pageId);
    forgetOffscreenPagePixels(pageId);
  }
  const replayStarted = performance.now();
  const { replayedPages, caretPainted } = await replayOffscreen(false);
  const replayMs = performance.now() - replayStarted;
  const packed = packResidentFrame(bytes, precedingPageFrames);
  const { frame } = packed.value;
  const pageFrames = packed.value.pageFrames ?? [];
  const updateBuffers = updates.map(exactBuffer);
  const stateVector = session ? exactBuffer(session.encodeStateVector()) : undefined;
  if (layoutMeta) sentHeadersFootersEpoch = layoutMeta.headersFootersEpoch;
  reply(
    {
      id,
      ok: true,
      ...sourceOpened,
      frame,
      ...(pageFrames.length > 0 ? { pageFrames: [...pageFrames, frame] } : {}),
      updates: updateBuffers,
      engineMs,
      workerTotalMs: performance.now() - requestStarted,
      engineProfile,
      caret,
      selection,
      ...(selectionCursor ? { selectionCursor } : {}),
      caretPainted,
      replayMs,
      replayedPages,
      layoutRevision,
      ...(documentVersion === undefined ? {} : { documentVersion }),
      ...(documentPreview ? { documentPreview: true } : {}),
      ...(documentAsOpened ? { documentAsOpened: true } : {}),
      ...(deletedUnits === undefined ? {} : { deletedUnits }),
      ...(stateVector ? { stateVector } : {}),
      ...(layoutJson !== undefined ? { layoutJson } : {}),
      ...(layoutMeta ? { layoutMeta } : {}),
      ...(layoutProvisional ? { layoutProvisional } : {}),
    },
    [...packed.transfer, ...updateBuffers, ...(stateVector ? [stateVector] : []),
      ...(sourceOpened?.embeddedFontFaces?.map(face => face.data) ?? []),
      ...(layoutMeta ? [layoutMeta.pageSizes.buffer as ArrayBuffer] : [])]
  );
}

async function replayOffscreen(
  force: boolean | Set<string>
): Promise<{ replayedPages: number; caretPainted: boolean }> {
  const forcedPageIds = force === true ? activeOffscreenPageIds : force;
  if (forcedPageIds) {
    for (const { pageId, page } of retainedFrame?.pages ?? []) {
      const key = pageId.toString();
      if (!page.unbuilt && forcedPageIds.has(key)) pendingOffscreenPageIds.add(key);
    }
  }
  if (!retainedFrame || offscreenCanvases.size === 0) {
    return { replayedPages: 0, caretPainted: false };
  }
  if (!glyphCache && session) {
    glyphCache = new GlyphCache({
      provider: (fontId, glyphId, syntheticBold) => {
        try {
          return session!.outlineGlyphJson(fontId, glyphId, syntheticBold);
        } catch (error) {
          // The raster paints on with browser text, so running out of memory is answered here.
          if (isEngineTrap(error) && outOfMemoryBytes(error as Error, wasmModuleMemories()) > 0) {
            trapped(handlingId, error as Error);
          }
          throw error;
        }
      },
    });
  }
  const caretTarget =
    caretPaintRect && activeOffscreenPageIds.has(caretPaintRect.pageId) ? caretPaintRect : null;
  const caretDevice = caretTarget
    ? residentCaretDeviceRect(caretTarget, caretStyle, offscreenDpr, offscreenZoom)
    : null;
  const caretKey =
    caretTarget && caretDevice
      ? `${caretTarget.pageId}|${caretDevice.x}|${caretDevice.y}|${caretDevice.width}|${caretDevice.height}|${caretStyle.color}`
      : null;
  const preparations: Array<
    Promise<{
      canvas: OffscreenCanvas;
      buffer: OffscreenCanvas;
      pageId: string;
    }>
  > = [];
  const images = openedViaSource && session ? residentMediaImages(session, hostImages) : undefined;
  for (let index = 0; index < retainedFrame.pages.length; index += 1) {
    const retainedPage = retainedFrame.pages[index];
    const pageIdString = retainedPage.pageId.toString();
    // Off-window pages hold no pixels; they re-raster through the forced set
    // when they re-enter the window.
    if (!activeOffscreenPageIds.has(pageIdString)) continue;
    const damaged = pendingOffscreenPageIds.has(pageIdString);
    // Beyond damage, a page presents only for caret compositing: the page
    // gaining the painted line and the page losing it.
    const gainsCaret =
      pageIdString === caretTarget?.pageId &&
      !(paintedCaretPageId === pageIdString && paintedCaretKey === caretKey);
    const losesCaret =
      pageIdString === paintedCaretPageId && pageIdString !== caretTarget?.pageId;
    if (!damaged && !gainsCaret && !losesCaret) continue;
    const canvas = offscreenCanvases.get(pageIdString);
    const page = retainedFrame.displayList.pages[index];
    if (!canvas || !page || page.unbuilt) continue;
    const pageId = pageIdString;
    let buffer = offscreenBackBuffers.get(pageId);
    if (!buffer) {
      buffer = new OffscreenCanvas(1, 1);
      offscreenBackBuffers.set(pageId, buffer);
    }
    const resolvedBuffer = buffer;
    if (!damaged && intactBackBuffers.has(pageId)) {
      preparations.push(Promise.resolve({ canvas, buffer: resolvedBuffer, pageId }));
      continue;
    }
    preparations.push(
      rasterizePage(
        resolvedBuffer,
        page,
        { glyphCache: glyphCache ?? undefined, ...(images ? { resolveImage: images.resolve } : {}) },
        offscreenDpr,
        offscreenZoom
      ).then(() => ({ canvas, buffer: resolvedBuffer, pageId }))
    );
  }
  const prepared = await Promise.all(preparations).catch(async (error) => {
    await Promise.allSettled(preparations);
    throw error;
  }).finally(() => images?.close());
  let caretPainted =
    caretTarget !== null && paintedCaretPageId === caretTarget.pageId && paintedCaretKey === caretKey;
  // Present only after the entire damaged frame is ready. This loop is
  // synchronous, so the compositor can never observe the renderer's clears.
  for (const { canvas, buffer, pageId } of prepared) {
    if (caretTarget && caretDevice && pageId === caretTarget.pageId) {
      if (!caretStage) caretStage = new OffscreenCanvas(1, 1);
      presentOffscreenPageBackBufferWithCaret(canvas, buffer, caretStage, {
        ...caretDevice,
        color: caretStyle.color,
      });
      intactBackBuffers.add(pageId);
      paintedCaretPageId = pageId;
      paintedCaretKey = caretKey;
      caretPainted = true;
    } else {
      presentOffscreenPageBackBuffer(canvas, buffer);
      intactBackBuffers.delete(pageId);
      if (paintedCaretPageId === pageId) {
        paintedCaretPageId = null;
        paintedCaretKey = null;
      }
    }
    pendingOffscreenPageIds.delete(pageId);
  }
  return { replayedPages: prepared.length, caretPainted };
}

function exactBuffer(bytes: Uint8Array): ArrayBuffer {
  return exactFrameBuffer(bytes);
}

/**
 * The size of the allocation a trap ran out of memory on, or 0 for any other trap. A native call
 * past its heap limit names the allocation in its own error, while the native failed-bytes
 * counter outlives the call; a wasm module that trapped is dead, so its counter is this trap's.
 */
function outOfMemoryBytes(error: Error, memory: ReturnType<typeof wasmModuleMemories>): number {
  const budget = nativeBudgetFailure(error.message);
  if (budget) return budget.bytes;
  const edit = memory.find((module) => module.label === 'docx-edit');
  return edit && !edit.native ? edit.failedAllocationBytes ?? 0 : 0;
}

let pipeOutputTimer: ReturnType<typeof setTimeout> | null = null;

/** Posts what the worker's collaboration providers produced outside a request, from their timers. */
function schedulePipeOutput(): void {
  if (pipeOutputTimer !== null) return;
  pipeOutputTimer = setTimeout(() => {
    pipeOutputTimer = null;
    if (!collaboration) return;
    try { reply({ id: 0, ok: true }); } catch {}
  }, 0);
}

function cancelSaveWasmPreload(): void {
  if (saveWasmPreloadTimer !== null) clearTimeout(saveWasmPreloadTimer);
  saveWasmPreloadTimer = null;
}

function preloadSaveWasm(): Promise<void> {
  cancelSaveWasmPreload();
  if (!saveWasmPreload) {
    saveWasmPreload = Promise.all([
      import('../docx/wasm').then((wasm) => wasm.preloadOpcWasm()),
      import('../docx/parseWasm').then((wasm) => wasm.preloadParseWasm()),
    ]).then(() => {}, (error: unknown) => {
      saveWasmPreload = null;
      throw error;
    });
  }
  return saveWasmPreload;
}

function canPreloadSaveWasm(): boolean {
  return !!session && !previewing && !sourcePreviewing && commandInit?.readOnly !== true &&
    (!!openedSource || openedParsed) && !trap && !commandEnginePoisoned && !projectionFailure;
}

/**
 * Records save seed states once per editable command document once its layout
 * is complete, so the first save after an edit need not reseed: idle slices of
 * the background scheduler, each sized to its budget, that yield to every
 * request and wait out input.
 */
function primeSaveSeedStatesOnce(): void {
  if (saveSeedStatesPrimed || !session || !commandHost || !canPreloadSaveWasm() || slicedCompletion ||
    incompleteLayout || commandLayout?.certifiedPages() != null) return;
  saveSeedStatesPrimed = true;
  if (!currentSaveWarmupPolicy().primeSeeds) return;
  const owner = session;
  let maxBytes = SAVE_SEED_SLICE_BYTES;
  scheduler.schedule({
    kind: 'saveSeedPrime', version: scheduler.version, generation: scheduler.generation,
    idleAfterInputMs: COMPLETION_IDLE_MS,
    onStale: () => 'continue',
    fail: (error) => {
      if (isEngineTrap(error)) trapped(0, error as Error);
    },
    run: (budgetMs) => {
      if (session !== owner || trap) return 'done';
      const started = performance.now();
      const state = owner.primeSaveSeedStatesSlice(SAVE_SEED_MAX_PARAGRAPHS, SAVE_SEED_MAX_INFLATED_BYTES, maxBytes);
      const elapsed = performance.now() - started;
      maxBytes = nextPrimeByteBudget(maxBytes, owner.primeLastSliceCost(), elapsed,
        Math.min(budgetMs, SAVE_SEED_SLICE_TARGET_MS), SAVE_SEED_MAX_GROWTH);
      return state === 1 ? 'yield' : 'done';
    },
  });
}

function scheduleSaveWasmPreload(): void {
  if (!canPreloadSaveWasm()) return;
  const owner = session;
  if (saveWasmPreload) {
    void saveWasmPreload.then(() => prepareSaveWarmup(owner)).catch(() => {});
    return;
  }
  if (saveWasmPreloadTimer !== null) return;
  saveWasmPreloadTimer = setTimeout(() => {
    saveWasmPreloadTimer = null;
    if (session !== owner || !canPreloadSaveWasm()) return;
    void preloadSaveWasm().then(() => prepareSaveWarmup(owner)).catch(() => {});
  }, 0);
}

function prepareSaveWarmup(owner: ResidentEngineSession | null): void {
  if (!owner || session !== owner || !canPreloadSaveWasm()) return;
  saveWarmupOwner = owner;
  scheduleSaveWarmup();
}

function cancelSaveWarmup(): void {
  if (saveWarmupTimer !== null) clearTimeout(saveWarmupTimer);
  saveWarmupTimer = null;
  if (!saveWarmup) return;
  saveWarmup.cancelled = true;
  saveWarmup.reject?.(trap ?? new Error('Save warmup cancelled'));
}

function interruptSaveWarmup(type: string): void {
  saveWarmupRequestAt = performance.now();
  if (type === 'edit' || type.startsWith('command') || type === 'applyInput' || type === 'applyDelete') {
    saveWarmupInputAt = saveWarmupRequestAt;
  }
  if (type === 'save') {
    if (saveWarmup && !saveWarmup.cancelled) saveWarmupSaveReceivedAt = saveWarmupRequestAt;
    saveWarmupFinished = true;
  }
  cancelSaveWarmup();
}

function saveWarmupCurrent(attempt: SaveWarmup): boolean {
  return !attempt.cancelled && session === attempt.owner && saveWarmupOwner === attempt.owner &&
    canPreloadSaveWasm() && currentSaveWarmupPolicy().warm;
}

function currentSaveWarmupPolicy(): SaveWarmupPolicy {
  const configured = openedDocument?.heapLimitBytes;
  const unread = saveWarmupPolicy(engineKind, configured, undefined);
  if (unread.reason === 'no-limit') return unread;
  let memory: ReturnType<typeof wasmModuleMemories>[number] | undefined;
  try {
    memory = wasmModuleMemories().find((module) => module.label === 'docx-edit');
  } catch (error) {
    if (isEngineTrap(error)) trapped(0, error as Error);
    return unread;
  }
  return saveWarmupPolicy(engineKind, configured, memory);
}

function yieldSaveWarmup(attempt: SaveWarmup): Promise<void> {
  return new Promise((resolve, reject) => {
    if (!saveWarmupCurrent(attempt)) {
      reject(trap ?? new Error('Save warmup cancelled'));
      return;
    }
    attempt.reject = reject;
    scheduler.schedule({
      kind: 'saveWarmup', version: scheduler.version, generation: scheduler.generation,
      onStale: () => 'continue',
      run: () => {
        attempt.reject = undefined;
        if (saveWarmupCurrent(attempt)) resolve();
        else reject(trap ?? new Error('Save warmup cancelled'));
        return 'done';
      },
      cancel: () => reject(trap ?? new Error('Save warmup cancelled')),
      fail: reject,
    });
  });
}

function scheduleSaveWarmup(): void {
  if (saveWarmupTimer !== null || saveWarmup || !saveWarmupOwner || session !== saveWarmupOwner ||
    saveWarmupFinished || saveWarmupAttempts >= 2 || !canPreloadSaveWasm() || !currentSaveWarmupPolicy().warm) return;
  const owner = saveWarmupOwner;
  const delay = Math.max(0, saveWarmupRequestAt + SAVE_WARMUP_IDLE_MS - performance.now(),
    saveWarmupInputAt + SAVE_WARMUP_INPUT_IDLE_MS - performance.now());
  saveWarmupTimer = setTimeout(() => {
    saveWarmupTimer = null;
    if (session !== owner || !canPreloadSaveWasm() || saveWarmupFinished || !currentSaveWarmupPolicy().warm) return;
    const attempt: SaveWarmup = { owner, cancelled: false };
    saveWarmup = attempt;
    void yieldSaveWarmup(attempt).then(async () => {
      if (!saveWarmupCurrent(attempt)) return;
      saveWarmupAttempts += 1;
      const { warmResidentSave } = await import('./residentSaveWarmup');
      if (!saveWarmupCurrent(attempt)) return;
      await warmResidentSave(() => yieldSaveWarmup(attempt));
      if (!attempt.cancelled) saveWarmupFinished = true;
    }).catch((error: unknown) => {
      if (isEngineTrap(error)) {
        trapped(0, error as Error);
        return;
      }
      if (!attempt.cancelled && session === owner) saveWarmupFinished = true;
    }).finally(() => {
      if (saveWarmup !== attempt) return;
      saveWarmup = null;
      scheduleSaveWarmup();
    });
  }, delay);
}

function reply(
  response: DocxEngineWorkerResponse,
  transfer: Transferable[] = [],
  memory?: ReturnType<typeof wasmModuleMemories>
): void {
  // A trap the raster painted past fails the request that would succeed, and
  // every request waiting on it, through the paths that answer failures.
  if (trap && response.ok) throw trap;
  if (!response.ok && response.failureCode === 'trap') commandEnginePoisoned = true;
  const canReadEngine = trap === null && !commandEnginePoisoned;
  let drained;
  try {
    drained = collaboration?.drain(canReadEngine);
  } catch (error) {
    if (trap || !isEngineTrap(error)) throw error;
    trapped(response.id, error as Error);
    return;
  }
  const { transfer: piped = [], ...collabUpdates } = drained ?? {};
  const memories = memory ?? (canReadEngine ? wasmModuleMemories() : undefined);
  scope.postMessage({ ...response, ...(drained ? { collabUpdates: { ...collabUpdates,
    ...(commandInit ? { session: commandInit.session, incarnation: commandInit.incarnation, epoch: commandInit.epoch } : {}) } } : {}),
    ...(memories && { memory: memories }) }, [...transfer, ...(drained?.updates ?? []), ...piped]);
}
