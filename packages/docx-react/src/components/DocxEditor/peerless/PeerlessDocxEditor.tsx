import { DocxSourceWorkerClient as ResidentEngineWorkerClient, takePreloadedDocxSourceWorker as takePreloadedResidentEngineWorker } from '@betteroffice/docx/worker';
import { useWorkerHeaderFooterEditing } from '../hooks/useHeaderFooterEditing';
import { InlineHeaderFooterEditor } from '../../InlineHeaderFooterEditor';
import { WorkerContentControls } from './WorkerContentControls';
import { useWorkerRulerControls } from './workerPropertyControls';
import { useWorkerPropertyDialogs } from './useWorkerPropertyDialogs';
import { useWorkerQuery } from './useWorkerQuery';
import { bodyEdgeY } from './pagePoint';
import { popupWithLink } from './linkPopup';
import { useCommentSidebarItems } from '../../../hooks/useCommentSidebarItems';
import { forwardRef, useCallback, useEffect, useImperativeHandle, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type CSSProperties } from 'react';
import {
  applyFrameDelta,
  decodeFrameDelta,
  findDisplayListHyperlinkAtPoint,
  yrsIdToNumericId,
  type RetainedFrame,
} from '@betteroffice/docx/layout/render';
import { buildResidentRegionLayoutRequest } from '@betteroffice/docx/editor';
import { createRustMeasureSource, hasConfiguredFontSource, resolveDefaultFontProvider, type ResidentFontRequirement } from '@betteroffice/docx/layout';
import { extractEmbeddedFontFaces, sanitizeHref, toArrayBuffer, type DocxInput } from '@betteroffice/docx/utils';
import { HyperlinkPopup, type HyperlinkPopupData } from '../../ui/HyperlinkPopup';
import { Toaster, toast } from 'sonner';
import {
  ResidentWorkerOutOfMemoryError,
  residentCaretSnapshotForFrame,
  type DocxCommandFrame,
  type DocxCommandPageIdentity,
  type DocxCommandConnection,
  type YrsResidentFontRegistration,
} from '@betteroffice/docx/yrs';
import { createDocxCommandConnection, discardCommandPresentation, SessionFailure, type DocxCommandCheckpoint } from '@betteroffice/docx/worker';
import type { DocxEditorProps, DocxEditorRef, DocxEditorSaveInfo } from '../../DocxEditor';
import { createPeerlessShellController } from './shellController';
import { registerTableActionExecutor } from './browserHarness';
import { frameGeometry, keptFrameObjects, type PreparedFrameGeometry } from './commandPageGeometry';
import { createDocxPluginHost, type DocxPluginHost } from '../../../plugins/createDocxPluginHost';
import { usePluginReservations } from '../../../plugins/reservations';
import { DocxCommandProvider } from '../../../commands/DocxCommandProvider';
import { DocxEditorShell } from '../DocxEditorShell';
import { tellOutcome } from '../../commandNotice';
import { tellRefusedReview } from '../../reviewNotice';
import { DocxEditorToolbar } from '../DocxEditorToolbar';
import { EditorChromeContext } from '../../EditorToolbarContext';
import { DefaultLoadingIndicator, DefaultPlaceholder, ParseError } from '../../DocxEditorHelpers';
import { clampZoom, refusalNotice } from '../../../commands/evaluate';
import type { DocxCommandResult } from '../../../commands/types';
import { PluginOverlays } from '../../../plugins/PluginOverlays';
import { managedSidebarItems, mergeSidebarItems } from '../../../plugins/PluginSidebarItems';
import { UnifiedSidebar } from '../../UnifiedSidebar';
import { keepFocusAtPress, returnFocusAtPress, trackPresses } from '../../toolbar/activation';
import { createWorkerPluginGeometry, workerDocumentVersion, workerReadRefusal } from './workerPluginGeometry';
import { sameShellValue } from './shellSnapshot';
import { workerProposalSidebarItems } from './workerProposalSidebar';
import { workerReviewRects } from './workerReviewRects';
import { reviewPlacementMatches } from './workerReview';
import { workerRevisionCallbacks, workerRevisionRequest } from './workerRevisions';
import { PluginDock } from '../../../plugins/PluginPanels';
import { useIsDark } from '../hooks/useIsDark';
import { clipboardAnswer, copyWorkerSelection, createClipboardPrefetch, holdsClipboardCapture, writeClipboardCapture, type ClipboardCapture, isPasteFragmentAllowed } from './clipboard';
import { hasOversizedPicture } from '../internals/pictureSize';
import { submitInputIntent, submitPasteFragment, type PeerlessAdmissionResult, type PeerlessQueuedCut } from './inputAdmission';
import { DocxCutRefusedError } from '../internals/cutRefused';
import type { DocxClipboardFragment, DocxCommandSelection, DocxReservationsPayload } from '@betteroffice/docx/yrs';
import { useWorkerFileIO } from './useWorkerFileIO';
import { useKeyboardShortcuts } from '../hooks/useKeyboardShortcuts';
import { yrsSelectionState } from '../hooks/useSelectionTracker';
import type { PagedEditorRef } from '../PagedEditor';
import { openPrintWindow } from '@betteroffice/docx';
import { createWorkerPrintCapture, printBitmap } from './printPages';
import { openReportIssue } from '../../reportIssue';
import { decodeCommandFrameDeltas } from './frameDeltas';
import { decodeSvgMedia, type SvgMediaDecode } from './svgMedia';
import { useWorkerContextMenu } from './useWorkerContextMenu';
import { useWorkerComments, WorkerCommentButton } from './useWorkerComments';
import { useControllableBoolean } from '../hooks/useControllableBoolean';
import { useInitialPageFit } from '../hooks/useInitialPageFit';
import { useWorkerNavigation } from './useWorkerNavigation';
import { MirrorLinkRouteContext, useMirrorLinkRoute } from '../mirrorLinkRoute';
import { createWorkerSearch } from './workerSearch';
import { createDeferredRelease } from './deferredRelease';
import { FindReplaceDialog } from '../../dialogs/FindReplaceDialog';
import { WorkerDocumentReader } from './WorkerDocumentReader';
import { DEFAULT_PAGE_WIDTH, pluginOverlaysStyles } from '../internals/styles';
import { OUTLINE_BUTTON_RESERVED_SPACE, OUTLINE_RESERVED_SPACE } from '../../DocumentOutline';
import { REVIEW_CARD_WIDTH, SIDEBAR_PAGE_GAP, SIDEBAR_WIDTH } from '../../sidebar/constants';
import { TrackedChangesReview } from '../../sidebar/TrackedChangesReview';
import type { TrackedChangeEntry } from '../../sidebar/cardUtils';
import { reviewRevisionIds, type ReviewSidebarItem } from '../../sidebar/trackedChanges';
import type { PeerlessDocumentSource, PeerlessEditSessionBinding, UsePeerlessEditSessionOptions } from '../hooks/usePeerlessEditSession';
import { peerlessPreviewPaint, releaseWorkerPreview, WorkerDocumentPreview, workerPreviewPages, type WorkerPreviewJob } from './WorkerDocumentPreview';
import { fontEnvironmentForRegistrations, prepareWorkerFontEnvironment, uncoveredFontRequirements } from './workerFonts';
import type { Document } from '@betteroffice/docx/types/document';
import type { DocxFontEnvironment } from '@betteroffice/docx/yrs';
import { PeerlessPagedEditor } from './PeerlessPagedEditor';
import type { PeerlessInputProps, PeerlessPasteRecorder } from './PeerlessInput';
import type { PeerlessPropertyIntent } from './inputEvents';
import { useWorkerCollaboration } from './useWorkerCollaboration';
import { geometryMatchesDocument, type PeerlessFrameGeometry, type PeerlessViewIdentity } from './viewStore';
import { useTranslation } from '../../../i18n';
import { resolvedLocale } from '../../../i18n/LocaleContext';
import { visibleViewport } from '../../../plugins/geometry';
import { createSelectionSettle } from '../../../../../../shared/plugin-host/selectionSettle';
import { useAutosave } from '../../../../../../shared/autosave/useAutosave';
import { EditorLoadError } from '../../DocxEditorHelpers';
import { isEngineLoadError, markEngineLoadError, withEngineLoadReason } from '../../../../../../shared/office-session/engineLoad';
import { trackFocus } from '../../../../../../shared/plugin-host/focusTracker';
import { useDocumentLayoutEffect } from '../../../../../../shared/documentEffect';
import { subscribeSelectionActivity } from '../../../plugins/selectionIdentity';

const reloadPage = () => globalThis.location?.reload();
const PREVIEW_CUT = { blocks: 200, paragraphBudget: 256 };
const SIDEBAR_EDGE = 16;
/** Quiet time after an edit that may need new fonts before the requirements are read again. */
const FONT_REFRESH_DELAY_MS = 200;
/** Least time between two such reads, which walk the whole document in the worker. */
const FONT_REFRESH_INTERVAL_MS = 1000;
const EMPTY_COMMENTS: NonNullable<DocxEditorProps['comments']> = [];
const EMPTY_CHANGES: TrackedChangeEntry[] = [];
const EMPTY_PAGES: NonNullable<PeerlessFrameGeometry['pages']> = [];
type ResidentResume = Parameters<NonNullable<UsePeerlessEditSessionOptions['recovery']>['reopen']>[0];

/** @internal */
/** Events that would type into the document; while it opens they are answered with the typing-paused notice. */
const typingEvents = ['paste', 'beforeinput', 'compositionstart'] as const;
const isDocumentInput = (target: EventTarget | null) => target instanceof HTMLTextAreaElement && target.classList.contains('paged-editor__input');
/** Keys that type or edit text, AltGr and Option characters included; other shortcuts, navigation and Tab keep working. */
function typingKey({ key, ctrlKey, metaKey, altKey }: React.KeyboardEvent): boolean {
  if ((ctrlKey || metaKey) && !(ctrlKey && altKey)) return /^[vx]$/i.test(key);
  return key.length === 1 || key === 'Enter' || key === 'Backspace' || key === 'Delete' || key === 'Process' || key === 'Dead';
}

function fontEnvironmentSignature(fonts: DocxEditorProps['fonts'], fill: DocxEditorProps['preloadFontScripts']): string {
  return JSON.stringify([fonts ?? [], [...new Set(fill)].sort()]);
}

export const PeerlessDocxEditor = forwardRef<DocxEditorRef, DocxEditorProps>(function PeerlessDocxEditor(props, ref) {
  const errorHandler = useRef(props.onError);
  errorHandler.current = props.onError;
  const reportRecoverableError = useCallback((error: Error) => { errorHandler.current?.(error, { recoverable: true }); }, []);
  const recoverableProps = { ...props, onError: reportRecoverableError };
  const {
  initialZoom,
  readOnly = false,
  className,
  style,
  placeholder,
  loadingIndicator,
  memoryBudget,
  measurementFontProvider,
  } = props;
  type ParsedDocument = NonNullable<DocxEditorProps['document']>;
  const [replacement, setReplacement] = useState<{ input: DocxInput | null; parsed: ParsedDocument | null; prop: DocxEditorProps['documentBuffer']; document: DocxEditorProps['document'] } | null>(null);
  const replaced = replacement && replacement.prop === props.documentBuffer && replacement.document === props.document;
  const documentBuffer = replaced ? replacement.input : props.documentBuffer;
  const parsedDocument = documentBuffer ? null : replaced ? replacement.parsed : props.document;
  const hasSource = !!(documentBuffer || parsedDocument);
  const workerCollaboration = useWorkerCollaboration(props.collaboration, documentBuffer ?? parsedDocument);
  const sourceKey = useMemo(() => crypto.randomUUID(), [documentBuffer, parsedDocument]);
  const openedSource = useRef(sourceKey);
  const loadRequest = useRef<{ input: DocxInput | ParsedDocument; resolve(): void; reject(error: Error): void } | null>(null);
  const load = useCallback((input: DocxInput | null, parsed: ParsedDocument | null) => {
    loadRequest.current?.reject(new Error('Document was replaced'));
    return new Promise<void>((resolve, reject) => {
      loadRequest.current = { input: (input ?? parsed)!, resolve, reject };
      setReplacement({ input, parsed, prop: props.documentBuffer, document: props.document });
    });
  }, [props.documentBuffer, props.document]);
  const loadBuffer = useCallback((input: DocxInput) => load(input, null), [load]);
  const loadDocument = useCallback((document: ParsedDocument) => load(null, document), [load]);
  const host = useRef<HTMLDivElement>(null);
  const container = useRef<HTMLDivElement>(null);
  const documentInput = useRef<HTMLTextAreaElement>(null);
  const scroller = useRef<HTMLDivElement>(null);
  const [hostWidth, setHostWidth] = useState(0);
  const hostObserver = useRef<ResizeObserver | null>(null);
  const attachHost = useCallback((element: HTMLDivElement | null) => {
    host.current = element;
    hostObserver.current?.disconnect();
    hostObserver.current = null;
    if (!element) return;
    setHostWidth(element.clientWidth);
    hostObserver.current = new ResizeObserver(() => setHostWidth(element.clientWidth));
    hostObserver.current.observe(element);
  }, []);
  const content = useRef<HTMLDivElement>(null);
  const isDark = useIsDark(props.colorMode ?? 'light');
  const worker = useRef<ResidentEngineWorkerClient | null>(null);
  const releaseResident = useRef<(() => void) | null>(null);
  const openContext = useRef<{ signal: AbortSignal; getRasterScale?: () => number } | null>(null);
  /** What names all that a worker makes in the document: the worker that takes over from a lost one names it the same. */
  const openedAs = useRef<{ generation: string; clientId?: number }>({ generation: '' });
  const sourceComments = useRef<NonNullable<DocxEditorProps['comments']>>([]);
  const [zoom, setZoom] = useState(() => clampZoom(initialZoom ?? 1));
  const { t } = useTranslation();
  const [tableGridlines, setTableGridlines] = useState(props.showTableGridlines === true);
  const [dragSelecting, setDragSelecting] = useState(false);
  const pointerSelecting = useRef(false);
  const [gridlinesProp, setGridlinesProp] = useState(props.showTableGridlines);
  if (gridlinesProp !== props.showTableGridlines) {
    setGridlinesProp(props.showTableGridlines);
    setTableGridlines(props.showTableGridlines === true);
  }
  const [hyperlinkPopup, setHyperlinkPopup] = useState<HyperlinkPopupData | null>(null);
  const linkGesture = useRef(0);
  // Until the document input exists, the scroll container takes focus so keys reach the editor's typing-paused notice.
  const focus = useCallback(() => (host.current?.querySelector<HTMLTextAreaElement>('.paged-editor__input') ?? scroller.current)?.focus({ preventScroll: true }), []);
  const blur = useCallback(() => {
    const input = documentInput.current;
    const scrollContainer = scroller.current;
    const focused = (element: HTMLElement | null) => {
      const root = element?.getRootNode();
      return !!root && 'activeElement' in root && root.activeElement === element;
    };
    if (focused(input)) input!.blur();
    else if (focused(scrollContainer)) scrollContainer!.blur();
  }, []);
  const documentProjection = useCallback(() => ({
    comments: [...(props.comments ?? sourceComments.current)],
    commentsSource: props.comments ? 'host' as const : undefined,
  }), [props.comments]);
  const read = useCallback<ResidentEngineWorkerClient['documentRead']>((request) => {
    if (!worker.current) return Promise.reject(new Error('The document worker is not ready'));
    return worker.current.documentRead(request.kind === 'document' ? { ...request, ...documentProjection() } : request);
  }, [documentProjection]);
  const mirrorReadBlocked = useCallback(() => !worker.current || worker.current.frameRequestPending(false), []);
  const readPageTexts = useCallback<import('./UnbuiltPageMirrors').ReadPageTexts>((pages, stamp) => {
    if (mirrorReadBlocked()) return Promise.resolve(null);
    return read({ kind: 'pageTexts', pages, expectFrameEpoch: stamp.frameEpoch, expectLayoutRevision: stamp.layoutRevision }).then((reply) => reply.value);
  }, [read, mirrorReadBlocked]);
  const readAt = useCallback<ResidentEngineWorkerClient['documentReadAt']>((request, token) => {
    if (!worker.current) return Promise.reject(new Error('The document worker is not ready'));
    return worker.current.documentReadAt(request, token);
  }, []);
  const save = useCallback(async (onSaveReport: (info: DocxEditorSaveInfo | undefined) => void) => {
    if (!worker.current) throw new Error('The document worker is not ready');
    const request = { ...documentProjection(), onSaveReport };
    return (await worker.current.save(request)).bytes;
  }, [documentProjection]);
  const printCaptures = useRef(new Set<ReturnType<typeof createWorkerPrintCapture>>());
  const print = useCallback(async (preview = false) => {
    const popup = openPrintWindow('Print', '');
    let capture: ReturnType<typeof createWorkerPrintCapture> | null = null;
    try {
      if (!popup) throw new Error('Print window was blocked');
      const current = active.current;
      const client = worker.current;
      if (!current || !client) throw new Error('The document worker is not ready');
      capture = createWorkerPrintCapture(current.binding, printBitmap, () => active.current === current && !popup.closed);
      printCaptures.current.add(capture);
      const pages = await capture.collect(
        (indices, epoch) => client.buildPages(indices, epoch), (epoch) => client.completeLayout(epoch),
        async () => (await client.documentRead({ kind: 'fontOutlinesInstalled' })).value.lateInstalls);
      const css = popup.document.createElement('style');
      css.textContent = 'body { margin: 0; } img { display: block; width: 100%; break-after: page; } img:last-child { break-after: auto; } @page { margin: 0; size: auto; } @media print { button { display: none; } }';
      popup.document.head.appendChild(css);
      const images = pages.map((src) => { const image = popup.document.createElement('img'); image.src = src;
        popup.document.body.appendChild(image); return image; });
      await Promise.all(images.map((image) => image.decode?.().catch(() => {}) ?? Promise.resolve()));
      capture.assertCurrent();
      const perform = () => { popup.focus(); popup.print(); props.onPrint?.(); popup.close(); };
      if (preview) {
        const button = popup.document.createElement('button'); button.textContent = 'Print'; button.onclick = perform;
        popup.document.body.prepend(button);
      } else perform();
    } catch (error) {
      popup?.close();
      reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
      throw error;
    } finally { if (capture) printCaptures.current.delete(capture); }
  }, [props.onPrint, reportRecoverableError]);
  const prepareFontFamily = useRef<(family: string) => Promise<DocxFontEnvironment>>(async () => { throw new Error('Worker fonts are unavailable'); });
  const pickedFonts = useRef(new WeakMap<DocxFontEnvironment, { source: object; requirements: ResidentFontRequirement[];
    signature: string; provider: DocxEditorProps['measurementFontProvider']; whole: boolean;
    covers?: (requirements: ResidentFontRequirement[]) => boolean }>());
  const [commentsOpen, setCommentsOpen] = useControllableBoolean(props.commentsSidebarOpen, props.onCommentsSidebarOpenChange);
  const [expandedSidebarItem, setExpandedSidebarItem] = useState<string | null>(null);
  const controllerOptions = { ...recoverableProps, zoom, focus, blur, read, readAt, save, loadBuffer, loadDocument, print, onZoom: setZoom, isDark,
    comments: () => sourceComments.current, hostComments: props.comments,
    commentsSidebar: { open: commentsOpen, control: props.commentsSidebarOpen === undefined ? 'internal' as const : props.onCommentsSidebarOpenChange ? 'host' as const : 'fixed' as const,
      toggle: () => { setCommentsOpen(open => !open); setExpandedSidebarItem(null); } },
    tableGridlines, onTableGridlines: setTableGridlines,
    onTableChangeRefused: () => { toast(t('editor.tableChangeFailed')); },
    onSectionEndRefused: () => { toast(t('commands.reasons.unsupportedCommand')); },
    layoutRequest: () => {
      const opened = fontSource.current;
      const current = active.current;
      if (!opened || !current) return null;
      const layout = JSON.parse(opened.layoutInput);
      return JSON.stringify({ ...layout, renderEnv: { ...layout.renderEnv, ...JSON.parse(current.requestedRenderEnvironment || '{}') } });
    },
    prepareFontFamily: (family: string) => prepareFontFamily.current(family),
    fontEnvironmentApplied: (environment: DocxFontEnvironment) => {
      const picked = pickedFonts.current.get(environment);
      const opened = fontSource.current;
      if (picked && opened === picked.source) {
        opened.requirements = picked.requirements;
        opened.covers = picked.covers;
        opened.signature = picked.signature;
        opened.provider = picked.provider;
        if (picked.whole) opened.wholeFaces = 'sent';
        updateFontEnvironment();
      }
    } };
  const revealParagraph = useRef<ReturnType<typeof useWorkerNavigation>['revealParagraph']>(async () => false);
  const createOwned = () => {
    const controller = createPeerlessShellController(controllerOptions);
    const search = createWorkerSearch(controller, (rect) => {
      const element = scroller.current;
      if (element) element.scrollTop += (host.current?.getBoundingClientRect().top ?? 0) - element.getBoundingClientRect().top + rect.y * controller.ref.getZoom() - element.clientHeight / 2;
    });
    const pluginGeometry = createWorkerPluginGeometry(controller, () => host.current, () => overlayRef.current, () => redrawGeometry(value => value + 1),
      (target, focus, expectVersion, alignment) => revealParagraph.current(target.paraId, target.story, focus, expectVersion, alignment), () => sentReservationsRef.current(),
      (overlay) => visibleViewport(scroller.current ?? overlay, container.current ?? overlay, overlay), () => pluginHost.flushSelection());
    const pluginHost: DocxPluginHost = createDocxPluginHost({
      readSelection: () => {
        const view = controller.getSnapshot().view;
        const toolbar = view?.workerSelection ? view.editState?.toolbar : null;
        pluginHost.layoutChanged(pluginGeometry.layout());
        return { selection: {
          formatting: toolbar ? yrsSelectionState({ context: toolbar, startParagraphIndex: -1, endParagraphIndex: -1 }) : null,
          displayRange: view?.workerSelection ? pluginGeometry.displaySelection() : null,
        }, identity: pluginGeometry.selectionIdentity(), owner: active.current?.binding.session ?? controller,
        ready: pluginGeometry.selectionMapped() };
      },
      selectionCause: () => controller.getSnapshot().view?.selectionCause,
      selectionPublished: (key) => settleRef.current?.notifySelectionChange(key),
      pagedEditorRef: { current: null }, writeMode: () => controller.environment().readOnly ? 'viewing' : controller.environment().mode,
      commands: () => controller.commands, layout: () => ({ queries: null, complete: false, failed: false }),
      subscribeLayout: controller.subscribe, geometry: pluginGeometry.geometry,
      subscribeGeometry: listener => pluginGeometry.subscribe(() => {
        pluginHost.markSelectionDirty('refresh');
        listener();
      }), translate: (key) => controller.environment().translate(key),
      workerRead: {
        version: async () => { const result = await controller.ref.readParagraphs({ view: 'accepted', paraIds: [] });
          return 'version' in result ? { ok: true, version: result.version } : result; },
        readParagraphs: controller.ref.readParagraphs, findText: controller.ref.findText, validateEdits: controller.ref.validateEdits,
        listStories: () => controller.read({ kind: 'listStories' }),
        readStories: (request) => controller.read({ kind: 'readStories', request }),
      },
      workerEdits: { applyEdits: (request, authorize, commit) => controller.applyEdits(request, authorize,
        (view) => commit(() => pluginHost.workerChanged(workerDocumentVersion(view)))) },
      workerNavigation: pluginGeometry.navigation,
      workerRefusal: (error) => workerReadRefusal(controller, error),
      documentInput: () => documentInput.current, editorRoot: () => container.current,
    });
    const lifetime = createDeferredRelease(() => {
      loadRequest.current?.reject(new Error('Editor was closed')); loadRequest.current = null;
      pluginHost.close('unmounted'); pluginGeometry.dispose(); search.dispose(); controller.dispose();
    });
    return { controller, search, pluginGeometry, pluginHost, lifetime };
  };
  const [owned, renewOwned] = useState(createOwned);
  const { controller, search, pluginGeometry, pluginHost } = owned;
  const searchState = useSyncExternalStore(search.subscribe, search.getSnapshot, search.getSnapshot);
  const fileIO = useWorkerFileIO(recoverableProps, controller.ref, loadBuffer, () => active.current?.binding ?? null);
  const { recovered: saveInterrupted, clearFailedSave } = fileIO;
  const getBinding = useCallback(() => active.current?.binding ?? null, []);
  const navigation = useWorkerNavigation(controller, getBinding, scroller, host, zoom, recoverableProps);
  const { paragraphFlash } = navigation;
  const findRequest = useRef(0);
  revealParagraph.current = navigation.revealParagraph;
  const mirrorLinkRoute = useMirrorLinkRoute();
  mirrorLinkRoute.followBookmark = (name) => {
    navigation.scrollToBookmark(name).then(() => focus(), error => reportRecoverableError(error instanceof Error ? error : new Error(String(error))));
  };
  const inputCommand = useRef<ReturnType<typeof useWorkerContextMenu>['input']>(async () => ({ ok: false, failure: { code: 'editor-unavailable', message: '' } }));
  useLayoutEffect(() => controller.update({ ...controllerOptions, imagePropertiesAvailable: propertyDialogs.imagePropertiesAvailable, image: propertyDialogs.imageState, onImageWrap: propertyDialogs.applyImageWrap, onImageTransform: propertyDialogs.applyImageTransform, search: search.host, pickImage: fileIO.pickImage, openSplitCell: propertyDialogs.openSplitCell, openTableProperties: propertyDialogs.openTableProperties, openTableSort: propertyDialogs.openTableSort, pasteMerged: () => inputCommand.current('paste', undefined, true), perform: async (id, _args, clipboardText) => {
    if (id === 'cut' || id === 'copy' || id === 'paste' || id === 'pasteAsPlainText' || id === 'selectAll') return inputCommand.current(id, clipboardText);
    if (id === 'pageSetup') return propertyDialogs.openPageSetup();
    if (id === 'paragraphSpacingDialog') return propertyDialogs.openParagraphSpacing();
    if (id === 'watermark') return propertyDialogs.openWatermark();
    if (id === 'insertLink') return propertyDialogs.openLink();
    if (id === 'imageProperties') return propertyDialogs.openImage();
    if (id === 'find' || id === 'replace') {
      const ticket = ++findRequest.current;
      const current = active.current;
      const { status, view } = controller.getSnapshot();
      const selection = view?.workerSelection;
      let selectedText: string | undefined;
      if (current && status === 'ready' && selection) {
        const { anchor, focus } = selection;
        if (anchor.story === focus.story && (anchor.paraId !== focus.paraId || anchor.offset !== focus.offset)) {
          try {
            const info = await controller.read({ kind: 'rawSelectionInfo', selection });
            selectedText = info.selectedText.includes('\uFFFC') ? '' : info.selectedText || undefined;
          } catch {}
        }
      }
      const latest = controller.getSnapshot();
      if (ticket === findRequest.current && current && active.current === current && latest.status === 'ready' && sameShellValue(latest.view?.identity, view?.identity)) {
        search.open(id === 'replace', selectedText);
      }
      return { ok: true, status: 'opened' };
    }
    if (id === 'print') { await print(); return { ok: true, status: 'executed' }; }
    if (id === 'reportIssue') { openReportIssue(); return { ok: true, status: 'opened' }; }
    return fileIO.perform(id);
  }, readPositionAtPoint: async (x, y) => { await pluginGeometry.update(); return pluginGeometry.geometry()?.readPositionAtPoint(x, y) ?? null; },
    currentPage: navigation.readCurrentPage, scrollToPage: navigation.scrollToPage, scrollToParagraph: navigation.scrollToParagraph,
    scrollToReviewTarget: navigation.scrollToReviewTarget, scrollToRange: navigation.scrollToRange }));
  const pluginFrames = !!(props.plugins?.length || props.pluginSidebarItems?.length || props.onRenderedDomContextReady || props.showHostProposalsInSidebar);
  const getShellState = pluginFrames ? controller.getSnapshot : controller.getShellSnapshot;
  const shellState = useSyncExternalStore(pluginFrames ? controller.subscribe : controller.subscribeShell, getShellState, getShellState);
  useEffect(() => registerTableActionExecutor((action) =>
    controller.commands.store.execute('tableAction', action as never)), [controller]);
  const documentReady = shellState.status === 'ready' && openedSource.current === sourceKey;
  useEffect(() => {
    let current = true;
    if (shellState.status === 'ready' && (props.plugins?.length || props.showHostProposalsInSidebar) && shellState.view?.geometry && shellState.view.editState?.review) {
      void controller.review().catch(error => {
        // The view of the worker that takes over reads it again.
        const given = error instanceof Error ? error : new Error(String(error));
        if (current && (given as { code?: unknown }).code !== 'disposed') reportRecoverableError(given);
      });
    }
    return () => { current = false; };
  }, [controller, shellState.status, shellState.view, props.plugins?.length, props.showHostProposalsInSidebar, reportRecoverableError]);
  const effectiveReadOnly = readOnly || (props.mode ?? shellState.mode) === 'viewing';
  const opening = hasSource && !shellState.error && shellState.status !== 'ready';
  const [typingPaused, setTypingPaused] = useState(false);
  useEffect(() => { if (!opening) setTypingPaused(false); }, [opening]);
  useEffect(() => {
    const active = scroller.current?.ownerDocument.activeElement;
    if (opening && !effectiveReadOnly && (!active || active === scroller.current?.ownerDocument.body)) scroller.current?.focus({ preventScroll: true });
  }, [opening, sourceKey, effectiveReadOnly]);
  useEffect(() => {
    const element = scroller.current;
    if (!opening || effectiveReadOnly || !element) return;
    const pause = (event: Event) => {
      if (isDocumentInput(event.target)) return;
      event.preventDefault();
      setTypingPaused(true);
    };
    for (const type of typingEvents) element.addEventListener(type, pause);
    return () => { for (const type of typingEvents) element.removeEventListener(type, pause); };
  }, [opening, effectiveReadOnly]);
  const parts = useWorkerHeaderFooterEditing(controller, reportRecoverableError);
  const propertyDialogs = useWorkerPropertyDialogs(controller, recoverableProps, dragSelecting);
  const rulers = useWorkerRulerControls(controller, reportRecoverableError, props.showRuler === true, dragSelecting);
  const legacyRef = useRef<PagedEditorRef | null>(null);
  useKeyboardShortcuts({ commands: controller.commands, pagedEditorRef: legacyRef, containerRef: container,
    disableFindReplaceShortcuts: props.disableFindReplaceShortcuts ?? false, shortcuts: props.shortcuts, onShortcutIssue: props.onShortcutIssue, onError: reportRecoverableError });
  const [overlayLayer, setOverlayLayer] = useState<HTMLDivElement | null>(null);
  const overlayRef = useRef<HTMLDivElement | null>(null);
  const [geometryRevision, redrawGeometry] = useState(0);
  const sentReservationsRef = useRef<() => DocxReservationsPayload | null>(() => null);
  const [displayWindow, setDisplayWindow] = useState<readonly [number, number]>([0, 3]);
  const showWindow = useCallback((next: readonly [number, number]) =>
    setDisplayWindow((current) => current[0] === next[0] && current[1] === next[1] ? current : next), []);
  useLayoutEffect(() => { pluginGeometry.setDisplayWindow(displayWindow); }, [pluginGeometry, displayWindow]);
  const setPluginLayer = useCallback((element: HTMLDivElement | null) => { overlayRef.current = element; setOverlayLayer(element); }, []);
  const locale = resolvedLocale(props.i18n?._lang);
  useLayoutEffect(() => { pluginHost.localeChanged(locale); }, [pluginHost, locale]);
  const managedPlugins = Boolean(props.plugins?.length);
  const settleRef = useRef<ReturnType<typeof createSelectionSettle> | null>(null);
  const publishPluginSelection = useCallback(() => {
    pluginHost.markSelectionDirty('refresh');
  }, [pluginHost]);
  useEffect(() => {
    if (!managedPlugins || !documentReady) return;
    let generation = pluginHost.generation();
    const settled = (source: 'pointer' | 'touch' | 'keyboard') => pluginHost.selectionSettled(source, generation);
    const machine = createSelectionSettle({
      root: () => host.current?.querySelector('[data-docx-worker-editor]') ?? null,
      restartOnTyping: false,
      canSettle: () => {
        const work = active.current?.binding.admission.getSnapshot();
        if (!work || work.originalUnackedIntents || work.pendingInputs || work.heldIntents || work.compositionSlot !== null ||
          !pluginGeometry.selectionMapped()) return false;
        return true;
      },
      onUnsettle: () => { generation = pluginHost.generation(); pluginHost.selectionUnsettled(generation); },
      onSettle: settled,
      onResettle: settled,
    });
    settleRef.current = machine;
    const session = active.current?.binding.session;
    const unsubscribe = session ? subscribeSelectionActivity(session, () => publishPluginSelection()) : undefined;
    let resolved = pluginGeometry.selectionIdentity().resolvedKey;
    const unsubscribeView = controller.subscribe(() => {
      const next = pluginGeometry.selectionIdentity().resolvedKey;
      const moved = next !== resolved;
      resolved = next;
      pluginHost.markSelectionDirty(moved ? controller.getSnapshot().view?.selectionCause : 'refresh');
    });
    return () => { unsubscribe?.(); unsubscribeView(); machine.dispose(); settleRef.current = null; };
  }, [controller, pluginHost, pluginGeometry, publishPluginSelection, managedPlugins, documentReady, shellState.view?.identity.session,
    shellState.view?.identity.incarnation, shellState.view?.identity.epoch]);
  useLayoutEffect(() => {
    if (!managedPlugins) return;
    const tracker = trackFocus(() => {
      const surface = host.current?.querySelector('[data-docx-worker-editor]');
      return surface ? [surface] : [];
    }, (focused) => pluginHost.focusChanged(focused));
    const input = trackFocus(() => documentInput.current ? [documentInput.current] : [], (focused) => pluginHost.inputFocusChanged(focused));
    pluginHost.setFocusCheck(() => { tracker.recheck(); input.recheck(); });
    return () => {
      pluginHost.setFocusCheck(null);
      tracker();
      input();
    };
  }, [pluginHost, managedPlugins]);
  const activations = useSyncExternalStore(pluginHost.subscribe, pluginHost.activations, pluginHost.activations);
  const reservations = usePluginReservations(pluginHost, activations);
  const reservationsRef = useRef<{ payload: DocxReservationsPayload | null; sent: boolean; source: DocxReservationsPayload | string | null;
    keyed: DocxReservationsPayload | null; serial: number }>({ payload: reservations, sent: false, source: null, keyed: null, serial: 0 });
  reservationsRef.current.payload = reservations;
  /** The set the editor sends, keyed so a frame names the set it was laid out with; once sent, none is an empty set. */
  const sentReservations = useCallback((): DocxReservationsPayload | null => {
    const reserved = reservationsRef.current;
    const source = reserved.payload ?? (reserved.sent ? pluginHost.version() : null);
    if (source === null) return null;
    if (reserved.source !== source) {
      reserved.source = source;
      reserved.keyed = { ...(typeof source === 'string' ? { version: source, sets: [] } : source), key: String(++reserved.serial) };
    }
    return reserved.keyed;
  }, [pluginHost]);
  sentReservationsRef.current = sentReservations;
  const shortcutsKey = props.shortcuts === undefined ? undefined : JSON.stringify(props.shortcuts);
  useEffect(() => { pluginHost.syncCommands(); }, [pluginHost, shortcutsKey]);
  useEffect(() => {
    pluginHost.setReporter(props.onPluginError);
    pluginHost.setGrants(props.pluginGrants);
    pluginHost.setPlugins(props.plugins);
    return pluginHost.subscribe(() => pluginHost.syncCommands());
  }, [pluginHost, props.plugins, props.pluginGrants, props.onPluginError]);
  useEffect(() => {
    if (documentReady) {
      pluginHost.modeChanged(shellState.mode, effectiveReadOnly);
      if (pluginHost.generation() === null) pluginHost.openWorker(workerDocumentVersion(shellState.view));
      else pluginHost.workerChanged(workerDocumentVersion(shellState.view));
      const review = controller.reviewSnapshot();
      if (review) pluginHost.workerProposalsChanged(review.proposals);
      const layout = pluginGeometry.layout();
      pluginHost.layoutChanged(layout);
      if (layout && pluginGeometry.geometry()) props.onRenderedDomContextReady?.(pluginGeometry.geometry()!.dom);
      publishPluginSelection();
      if (layout) pluginHost.geometryPresented(layout);
      pluginHost.geometryChanged();
      pluginHost.syncCommands();
    } else { pluginHost.close('document-replaced'); setExpandedSidebarItem(null); }
  }, [shellState, documentReady, pluginHost, props.mode, effectiveReadOnly, pluginGeometry, publishPluginSelection, overlayLayer, geometryRevision, displayWindow]);
  const pluginSidebarItemCount = props.pluginSidebarItems?.length ?? 0;
  useLayoutEffect(() => { if (activations.length || pluginSidebarItemCount || props.onRenderedDomContextReady || props.showHostProposalsInSidebar) void pluginGeometry.update().catch(() => {}); },
    [shellState.view, zoom, overlayLayer, pluginGeometry, activations.length, pluginSidebarItemCount, props.onRenderedDomContextReady, props.showHostProposalsInSidebar]);
  useLayoutEffect(() => {
    const scrollerElement = scroller.current;
    const refresh = () => pluginHost.geometryChanged();
    let frame: number | null = null;
    const scroll = () => { if (frame === null) frame = requestAnimationFrame(() => { frame = null; refresh(); }); };
    scrollerElement?.addEventListener('scroll', scroll, { passive: true });
    window.addEventListener('resize', refresh);
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(refresh);
    for (const element of [scrollerElement, host.current, overlayRef.current]) if (element) observer?.observe(element);
    return () => {
      observer?.disconnect(); if (frame !== null) cancelAnimationFrame(frame);
      scrollerElement?.removeEventListener('scroll', scroll); window.removeEventListener('resize', refresh);
    };
  }, [pluginHost, overlayLayer]);
  useEffect(() => {
    if (!owned.lifetime.acquire()) renewOwned(createOwned());
    return owned.lifetime.release;
  }, [owned]);
  const readyFor = shellState.readyFor;
  useEffect(() => { if (readyFor) controller.announceReady(readyFor); }, [controller, readyFor]);
  const identity = useRef<PeerlessViewIdentity | null>(null);
  const retained = useRef<RetainedFrame | null>(null);
  const retainedObjects = useRef<PeerlessFrameGeometry['objects']>(undefined);
  const pageIndexes = useRef(new Map<string, number>());
  const prepared = useRef(new WeakMap<DocxCommandFrame, PreparedFrameGeometry>());
  const geometrySources = useRef(new WeakMap<PeerlessFrameGeometry, PreparedFrameGeometry>());
  const renderEnvironment = useRef({ theme: null as DocxEditorProps['theme'], requested: '', sentWordAppearance: false });
  const fontSource = useRef<{ document: Document; layoutInput: string; families: string[]; initial: DocxFontEnvironment;
    requirements: ResidentFontRequirement[]; signature: string | null; provider: DocxEditorProps['measurementFontProvider'];
    covers?: (requirements: ResidentFontRequirement[]) => boolean;
    initialRequirements: ResidentFontRequirement[]; initialCovers?: (requirements: ResidentFontRequirement[]) => boolean;
    initialSignature: string;
    /** Set once the engine refused a sliced face: later environments carry whole faces, the next one even if covered. */
    wholeFaces: false | 'pending' | 'sent' } | null>(null);
  const fontAbort = useRef<AbortController | null>(null);
  const fontJob = useRef<{ signature: string; provider: DocxEditorProps['measurementFontProvider'] } | null>(null);
  const fontRefresh = useRef<{ timer?: ReturnType<typeof setTimeout>; pending: boolean; pick: AbortSignal | null; read: number }>(
    { pending: false, pick: null, read: -Infinity });
  const refreshFonts = useRef(() => {});
  const revisionAppearance = props.trackedChanges?.appearance ?? 'default';
  const settings = useRef({ readOnly: effectiveReadOnly, workerLimitBytes: memoryBudget?.workerLimitBytes, measurementFontProvider,
    theme: props.theme, showHiddenText: props.showHiddenText ?? false, revisionAppearance, showTableGridlines: tableGridlines, previewFirstPage: props.previewFirstPage, mediaTokens: props.mediaTokens, localizedNormalName: props.localizedNormalName, fonts: props.fonts, reportFonts: !!props.onFontsLoaded,
    preloadFontScripts: props.preloadFontScripts });
  useLayoutEffect(() => {
    settings.current = { readOnly: effectiveReadOnly, workerLimitBytes: memoryBudget?.workerLimitBytes, measurementFontProvider,
      theme: props.theme, showHiddenText: props.showHiddenText ?? false, revisionAppearance, showTableGridlines: tableGridlines, previewFirstPage: props.previewFirstPage, mediaTokens: props.mediaTokens, localizedNormalName: props.localizedNormalName, fonts: props.fonts, reportFonts: !!props.onFontsLoaded,
      preloadFontScripts: props.preloadFontScripts };
  }, [effectiveReadOnly, memoryBudget?.workerLimitBytes, measurementFontProvider, props.theme, props.showHiddenText, revisionAppearance, tableGridlines, props.previewFirstPage, props.mediaTokens, props.localizedNormalName, props.fonts, props.onFontsLoaded, props.preloadFontScripts]);
  type Ticket = ReturnType<PeerlessEditSessionBinding['session']['submit']>;
  const active = useRef<{
    binding: PeerlessEditSessionBinding;
    requestedReadOnly: boolean;
    requestedRenderEnvironment: string;
    barrier?: Ticket;
    clipboard?: ReturnType<typeof createClipboardPrefetch>;
  } | null>(null);
  const preparedSaveWorker = useRef<ResidentEngineWorkerClient | null>(null);
  const prepareSave = useCallback(() => {
    const client = worker.current;
    const current = controller.getSnapshot();
    if (!client || preparedSaveWorker.current === client || settings.current.readOnly ||
      openedSource.current !== sourceKey || current.status !== 'ready' || current.view?.editState?.readOnly !== false) return;
    preparedSaveWorker.current = client;
    client.prepareSave();
  }, [controller, sourceKey]);
  useEffect(() => controller.ref.onDocumentChange(prepareSave), [controller, prepareSave]);
  useEffect(() => {
    const keydown = (event: KeyboardEvent) => {
      if (event.ctrlKey || event.metaKey) prepareSave();
    };
    document.addEventListener('keydown', keydown, true);
    return () => document.removeEventListener('keydown', keydown, true);
  }, [prepareSave]);
  const sourceGeneration = useMemo(() => ({}), [documentBuffer, parsedDocument, replaced ? replacement : null]);
  const [loaded, setLoaded] = useState<{ generation: object; source: Uint8Array } | null>(null);
  const reportError = useCallback((error: Error, recoveryFailed?: boolean) => { workerCollaboration.retire(); controller.fail(error, recoveryFailed); errorHandler.current?.(withEngineLoadReason(error)); }, [controller, workerCollaboration.retire]);
  const reportShellError = useCallback((error: Error) => { pluginHost.checkFocus(); reportError(error); }, [reportError, pluginHost]);
  const [previewJob, setPreviewJob] = useState<WorkerPreviewJob | null>(null);
  const onPreviewPresented = useCallback((frame: WorkerPreviewJob['frame']) => {
    controller.previewPresented(frame);
    if (applyFrameDelta(null, decodeFrameDelta(frame.frame)).pages.some(({ page }) => !page.unbuilt)) controller.painted();
  }, [controller]);
  const source = useMemo(() => {
    if (parsedDocument) return { ...parsedDocument };
    if (documentBuffer instanceof Uint8Array) return new Uint8Array(documentBuffer);
    if (documentBuffer instanceof ArrayBuffer) return new Uint8Array(documentBuffer.slice(0));
    return loaded?.generation === sourceGeneration ? new Uint8Array(loaded.source) : null;
  }, [documentBuffer, parsedDocument, sourceGeneration, loaded, workerCollaboration.reopenKey, owned]);

  useEffect(() => {
    if (!documentBuffer || documentBuffer instanceof Uint8Array || documentBuffer instanceof ArrayBuffer) return;
    let current = true;
    void toArrayBuffer(documentBuffer).then((buffer) => {
      if (current) setLoaded({ generation: sourceGeneration, source: new Uint8Array(buffer) });
    }, (error: unknown) => {
      if (current) reportError(error instanceof Error ? error : new Error(String(error)));
    });
    return () => { current = false; };
  }, [documentBuffer, sourceGeneration, reportError]);

  const openResident = useCallback(async (input: PeerlessDocumentSource, signal: AbortSignal, getRasterScale?: () => number,
    resume?: ResidentResume): Promise<DocxCommandConnection> => {
    signal.throwIfAborted();
    let sentWordAppearance = resume !== undefined && renderEnvironment.current.sentWordAppearance;
    const checkpoint = resume?.checkpoint as DocxCommandCheckpoint | undefined;
    if (checkpoint && !checkpoint.recoveryState) {
      throw new SessionFailure('message', 'Cannot restore DOCX checkpoint command-local state and proposals');
    }
    releaseResident.current?.();
    const client = (resume ? null : takePreloadedResidentEngineWorker()) ?? new ResidentEngineWorkerClient();
    if (!resume) openedAs.current = { generation: crypto.randomUUID() };
    const collaboration = workerCollaboration.begin(client);
    worker.current = client;
    const stopFonts = client.onFontEnvironment(event => {
      if (worker.current === client && !signal.aborted) controller.fontEnvironment(event);
    });
    const stopMemory = client.onMemory(samples => {
      if (worker.current === client && !signal.aborted) controller.memory(samples);
    });
    let wholeFacesRequested = false;
    let openedSource: typeof fontSource.current = null;
    const stopRequirements = client.onFontRequirementsHint((hint) => {
      if (worker.current !== client || signal.aborted) return;
      if (hint.wholeFaces) {
        wholeFacesRequested = true;
        if (openedSource?.wholeFaces === false) openedSource.wholeFaces = 'pending';
      }
      refreshFonts.current();
    });
    const fonts: YrsResidentFontRegistration[] = [];
    const fontIds: number[] = [];
    const fontStyles = new Map<number, Pick<ResidentFontRequirement, 'family' | 'bold' | 'italic'>>();
    let nextFontId = 0;
    let measurement: ReturnType<typeof createRustMeasureSource> | undefined;
    let initialFill: DocxEditorProps['preloadFontScripts'];
    let initialFrame: DocxCommandFrame | undefined;
    let svgImages: SvgMediaDecode | undefined;
    let disposed = false;
    const disposeFonts = () => {
      if (disposed) return;
      disposed = true;
      fonts.length = 0;
      fontIds.length = 0;
      fontStyles.clear();
      measurement?.setEmbeddedFaces([]);
      measurement?.clear();
    };
    const appendFont = (font: YrsResidentFontRegistration) => {
      signal.throwIfAborted();
      if (disposed) throw new Error('DOCX command fonts are disposed');
      return fonts.push(font) - 1;
    };
    let released = false;
    const abort = () => {
      if (released) return;
      released = true;
      signal.removeEventListener('abort', abort);
      if (releaseResident.current === abort) releaseResident.current = null;
      svgImages?.close();
      stopFonts(); stopMemory(); stopRequirements(); disposeFonts(); client.destroy();
      if (worker.current === client) { worker.current = null; fontAbort.current?.abort(); fontJob.current = null; fontSource.current = null; }
    };
    signal.addEventListener('abort', abort, { once: true });
    try {
      // Loads the font module, not a face, while the worker opens the file.
      if (!settings.current.measurementFontProvider && !hasConfiguredFontSource()) void resolveDefaultFontProvider(client.fontRuntime, true);
      await client.prewarm().catch((error: unknown) => {
        throw error instanceof ResidentWorkerOutOfMemoryError ? error : markEngineLoadError(error);
      });
      signal.throwIfAborted();
      const measure = async (metadata: Document, cut: boolean) => {
        const theme = settings.current.theme ?? metadata.package.theme;
        const themeColors = Object.fromEntries(Object.entries(theme?.colorScheme ?? {}).filter((entry): entry is [string, string] => typeof entry[1] === 'string'));
        const appearance: 'word' | 'default' | undefined = settings.current.revisionAppearance === 'word' ? 'word' :
          (sentWordAppearance ? 'default' : undefined);
        sentWordAppearance ||= appearance === 'word';
        const environment = { themeColors, showHiddenText: settings.current.showHiddenText, showTableGridlines: settings.current.showTableGridlines,
          ...(appearance ? { trackedChangeAppearance: appearance } : {}) };
        const layout = buildResidentRegionLayoutRequest(metadata, 24, { ...environment,
          defaultTabStopTwips: metadata.package.settings?.defaultTabStop ?? null, mediaTokens: settings.current.mediaTokens === true });
        const requirements = JSON.parse(await client.fontRequirements(JSON.stringify(layout))) as ResidentFontRequirement[];
        signal.throwIfAborted();
        if (!measurement) initialFill = settings.current.preloadFontScripts;
        measurement ??= createRustMeasureSource({
          runtime: client.fontRuntime,
          engine: {
            registerFont: (data, face) => {
              const slot = appendFont(data);
              if (face) fontStyles.set(slot, face);
              fontIds[slot] = nextFontId++;
              return slot;
            },
            registerSubstituteFont: (substituteOf, family) => {
              const slot = appendFont({ substituteOf, family });
              fontIds[slot] = fontIds[substituteOf];
              return slot;
            },
            clearFonts: disposeFonts,
          },
          bundled: settings.current.measurementFontProvider,
          progressive: true,
          fill: initialFill,
        });
        measurement.setCompat(metadata.package.settings?.compatibilityFlags);
        const embeddedFaces = await extractEmbeddedFontFaces(metadata);
        signal.throwIfAborted();
        measurement.setEmbeddedFaces(embeddedFaces);
        await measurement.prepareFontRequirements(requirements);
        signal.throwIfAborted();
        const config = measurement.measurementConfigForRequirements(requirements, cut ? [] : requirements);
        if (!config) throw new Error('DOCX command fonts are not ready');
        layout.measurement = {
          ...config,
          fontChains: Object.fromEntries(Object.entries(config.fontChains).map(([key, ids]) =>
            [key, [...new Set(ids.map((id) => fontIds[id]))]])),
        };
        const progressive = await measurement.progressiveFonts?.() ?? [];
        signal.throwIfAborted();
        return { environment, layout, requirements, config, progressive };
      };
      let measuring: Promise<unknown> = Promise.resolve();
      const measured = (metadata: Document, cut = false) => {
        const turn = measuring.then(() => measure(metadata, cut));
        measuring = turn.catch(() => {});
        return turn;
      };
      let painted = false;
      let dropPreview = () => {};
      const showPreview = async ({ layout, config, progressive }: Awaited<ReturnType<typeof measure>>, live: () => boolean) => {
        if (!live()) return false;
        const preview = await client.previewSource({ fonts: fonts.slice(), fontRegistrationSlots: { fontChains: config.fontChains },
          ...(progressive.length ? { progressiveFonts: progressive } : {}),
          layoutInput: JSON.stringify({ ...layout, cachedPageTotals: true }), extras: JSON.stringify({ fontChains: config.fontChains }) });
        signal.throwIfAborted();
        const pages = workerPreviewPages(preview);
        if (!live() || pages.presented.length === 0) return false;
        controller.preview(preview);
        return await new Promise<boolean>((resolve, reject) => {
          const settle = (operation: () => void) => { signal.removeEventListener('abort', cancel); operation(); };
          const cancel = () => settle(() => reject(signal.reason));
          signal.addEventListener('abort', cancel, { once: true });
          const job: WorkerPreviewJob = { client, frame: preview, pages, live: () => live() && !signal.aborted,
            resolve: () => settle(() => { painted = true; resolve(true); }), reject: (error) => settle(() => reject(error)) };
          dropPreview = () => settle(() => {
            setPreviewJob(current => current === job ? null : current);
            releaseWorkerPreview(client);
            resolve(false);
          });
          setPreviewJob(job);
        });
      };
      const withinPreviewBudget = async (attempt: (live: () => boolean) => Promise<boolean>): Promise<boolean | null> => {
        let live = true;
        let timer: ReturnType<typeof setTimeout> | undefined;
        try {
          return await Promise.race([attempt(() => live),
            new Promise<null>((resolve) => { timer = setTimeout(() => resolve(null), peerlessPreviewPaint.timeoutMs); })]);
        } finally {
          live = false;
          clearTimeout(timer);
          if (!painted) dropPreview();
        }
      };
      const previewFailed = (error: unknown) => {
        signal.throwIfAborted();
        reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
      };
      let previewed = false;
      if (!resume && settings.current.previewFirstPage === true && input instanceof Uint8Array && settings.current.mediaTokens !== true &&
        !workerCollaboration.openOptions?.initialUpdate) {
        try {
          previewed = await withinPreviewBudget(async (live) => {
            const cut = await client.openSourceCut({ bytes: input, cut: PREVIEW_CUT, heapLimitBytes: settings.current.workerLimitBytes,
              localizedNormalName: settings.current.localizedNormalName });
            signal.throwIfAborted();
            return cut !== null && live() && await showPreview(await measured(cut, true), live);
          }) !== false;
        } catch (error) { previewed = true; previewFailed(error); }
      }
      let opened: Awaited<ReturnType<typeof client.openSource>>;
      try {
        opened = await client.openSource({ ...(input instanceof Uint8Array
          ? { bytes: input, fieldsInChanges: !collaboration, ...(resume?.checkpoint ? { state: resume.checkpoint.state } : {}) } : { document: input }),
          ...(collaboration ? {} : { generation: openedAs.current.generation, clientId: openedAs.current.clientId }),
          heapLimitBytes: settings.current.workerLimitBytes, mediaTokens: settings.current.mediaTokens === true,
          localizedNormalName: settings.current.localizedNormalName,
          collaboration });
      } catch (error) {
        if (!painted) throw error;
        signal.throwIfAborted();
        const failure = error instanceof Error ? error : new Error(String(error));
        controller.failOpening(failure);
        errorHandler.current?.(failure);
        return await new Promise<never>((_, reject) => signal.addEventListener('abort', () => reject(signal.reason), { once: true }));
      }
      signal.throwIfAborted();
      svgImages = decodeSvgMedia(opened.svgMedia);
      if (collaboration) workerCollaboration.opened(client, opened);
      openedAs.current.clientId = opened.clientId;
      const metadata = opened.document;
      sourceComments.current = metadata.package.document.comments ?? [];
      const opening = await measured(metadata);
      const { environment, layout, requirements, config, progressive } = opening;
      renderEnvironment.current = {
        theme: metadata.package.theme, requested: JSON.stringify(environment), sentWordAppearance,
      };
      if (!resume && settings.current.previewFirstPage === true && !previewed) {
        try { await withinPreviewBudget((live) => showPreview(opening, live)); } catch (error) { previewFailed(error); }
      }
      // Pictures still decoding follow the first frame, so they never hold the document back.
      const hostImages = svgImages.take();
      const initial = await client.commandInit({
        session: resume?.session ?? crypto.randomUUID(), incarnation: resume?.incarnation ?? 1, epoch: resume?.epoch ?? 1,
        ...(resume ? { version: resume.checkpoint?.version ?? 0, throughSeq: resume.checkpoint?.throughSeq ?? 0,
          refusedSeqs: resume.refusedSeqs, replayAppliedSeqs: resume.replayAppliedSeqs, replayNoopSeqs: resume.replayNoopSeqs,
          lostVersion: resume.lostVersion,
          recoveryState: checkpoint?.recoveryState } : {}),
        readOnly: settings.current.readOnly,
        fonts: fonts.slice(),
        rasterScale: getRasterScale?.() ?? 1,
        fontRegistrationSlots: { fontChains: config.fontChains },
        layoutInput: JSON.stringify(layout),
        layoutWithRegions: true, layoutRevision: 1, extras: JSON.stringify({ fontChains: config.fontChains }),
        displayWindow: [0, 3], provisionalPages: 3,
        ...(hostImages.length ? { hostImages } : {}),
        ...(progressive.length ? { progressiveFonts: progressive } : {}),
      });
      initialFrame = initial.frame;
      const connection = await createDocxCommandConnection(client, initial);
      signal.throwIfAborted();
      const decoding = svgImages;
      svgImages = undefined;
      signal.addEventListener('abort', () => decoding.close(), { once: true });
      decoding.flushTo((late) => {
        if (signal.aborted) {
          for (const { image } of late) image.close();
          return;
        }
        client.provideHostImages(late).catch(() => {
          for (const { image } of late) image.close();
        });
      });
      const families = [...new Set([...requirements.map(item => item.family),
        ...(metadata.package.fontTable?.fonts ?? []).map(font => font.name)])];
      const covers = measurement?.coverageCheck(requirements);
      const initialSignature = fontEnvironmentSignature(undefined, initialFill);
      fontSource.current = { document: metadata, layoutInput: JSON.stringify(layout), families, requirements,
        initial: fontEnvironmentForRegistrations(fonts, config.fontChains, requirements, families, fontStyles, progressive),
        signature: settings.current.fonts === undefined && !settings.current.reportFonts ? initialSignature : null,
        provider: settings.current.measurementFontProvider,
        covers, initialRequirements: requirements, initialCovers: covers, initialSignature, wholeFaces: wholeFacesRequested ? 'pending' : false };
      openedSource = fontSource.current;
      if (wholeFacesRequested) refreshFonts.current();
      controller.fontChoices(families);
      identity.current = {
        session: connection.initial.session,
        incarnation: connection.initial.incarnation,
        epoch: connection.initial.epoch,
      };
      retained.current = null;
      retainedObjects.current = undefined;
      pageIndexes.current = new Map();
      prepared.current = new WeakMap();
      geometrySources.current = new WeakMap();
      releaseResident.current = abort;
      return connection;
    } catch (error) {
      discardCommandPresentation(initialFrame);
      abort();
      throw error;
    } finally {
      svgImages?.close();
      disposeFonts();
    }
  }, [controller, workerCollaboration.openOptions, workerCollaboration.begin, workerCollaboration.opened]);
  const openConnection = useCallback((input: PeerlessDocumentSource, signal: AbortSignal, getRasterScale?: () => number) => {
    signal.throwIfAborted();
    active.current = null;
    openContext.current = { signal, getRasterScale };
    return openResident(input, signal, getRasterScale);
  }, [openResident]);

  const updateReadOnly = useCallback((): void => {
    const current = active.current;
    if (!current || current.requestedReadOnly === settings.current.readOnly) return;
    const value = settings.current.readOnly;
    const ticket = current.binding.admission.setReadOnly(value);
    current.requestedReadOnly = value;
    current.barrier = ticket;
    void ticket.ack.then((outcome) => {
      if (active.current !== current || current.barrier !== ticket) return;
      current.barrier = undefined;
      if (outcome.status === 'refused' || outcome.status === 'cancelled') {
        current.requestedReadOnly = current.binding.session.state.editState?.readOnly ?? !value;
        reportRecoverableError(new Error('DOCX read-only transition was rejected'));
      }
    }, (error: unknown) => {
      if (active.current !== current || current.barrier !== ticket) return;
      current.barrier = undefined;
      current.requestedReadOnly = current.binding.session.state.editState?.readOnly ?? !value;
      reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
    });
  }, [reportRecoverableError]);
  const updateRenderEnvironment = useCallback(() => {
    const current = active.current;
    if (!current) return;
    const theme = settings.current.theme ?? renderEnvironment.current.theme;
    const themeColors = Object.fromEntries(Object.entries(theme?.colorScheme ?? {}).filter((entry): entry is [string, string] => typeof entry[1] === 'string'));
    const reserved = reservationsRef.current;
    const reservations = sentReservations();
    const appearance = settings.current.revisionAppearance === 'word' ? 'word' :
      (renderEnvironment.current.sentWordAppearance ? 'default' : undefined);
    const payload = {
      themeColors, showHiddenText: settings.current.showHiddenText, showTableGridlines: settings.current.showTableGridlines,
      ...(appearance ? { trackedChangeAppearance: appearance } : {}),
      ...(reservations ? { reservations } : {}),
    };
    const requested = JSON.stringify(payload);
    if (current.requestedRenderEnvironment === requested) return;
    const result = current.binding.commands.submit({ kind: 'setRenderEnvironment', payload }, { fence: true, onSubmitted: (ticket) => {
      void ticket.ack.then((outcome) => {
        if (active.current !== current || current.requestedRenderEnvironment !== requested) return;
        if (outcome.status === 'refused' || outcome.status === 'cancelled') {
          current.requestedRenderEnvironment = '';
          reportRecoverableError(new Error(`DOCX render environment was rejected: ${outcome.reason}`));
        }
      }, (error: unknown) => {
        if (active.current !== current) return;
        current.requestedRenderEnvironment = '';
        reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
      });
    } });
    if (result.status !== 'ignored') {
      if (appearance === 'word') renderEnvironment.current.sentWordAppearance = true;
      current.requestedRenderEnvironment = requested;
      reserved.sent = reserved.payload !== null;
    }
  }, [sentReservations, reportRecoverableError]);
  const updateFontEnvironment = useCallback((requirementsChanged = false) => {
    const current = active.current;
    const client = worker.current;
    const opened = fontSource.current;
    if (!current || !client || !opened || (requirementsChanged && (fontJob.current || fontRefresh.current.pick?.aborted === false))) {
      if (requirementsChanged) fontRefresh.current.pending = true;
      return;
    }
    const { fonts, measurementFontProvider: provider, preloadFontScripts: fill } = settings.current;
    const signature = fontEnvironmentSignature(fonts, opened.wholeFaces ? undefined : fill);
    if (requirementsChanged) fontRefresh.current.pending = false;
    else {
      if (fontJob.current?.signature === signature && fontJob.current.provider === provider) return;
      if (!fontJob.current && opened.signature === signature && opened.provider === provider) return;
    }
    fontAbort.current?.abort();
    const abort = new AbortController();
    fontAbort.current = abort;
    const job = { signature, provider };
    fontJob.current = job;
    const isCurrent = () => !abort.signal.aborted && active.current === current && fontSource.current === opened && worker.current === client;
    const settle = () => {
      if (fontJob.current !== job) return;
      fontJob.current = null;
      if (fontRefresh.current.pending) { fontRefresh.current.pending = false; refreshFonts.current(); }
    };
    void (async () => {
      await current.binding.admission.whenCompositionSettled?.();
      await current.binding.session.flush();
      if (!isCurrent()) return;
      let payload: DocxFontEnvironment;
      let requirements = opened.requirements;
      const whole = opened.wholeFaces;
      let covers = opened.covers;
      if (!requirementsChanged && !whole && opened.signature === null && provider === opened.provider &&
        signature === opened.initialSignature) {
        payload = structuredClone(opened.initial);
        requirements = opened.initialRequirements;
        covers = opened.initialCovers;
      }
      else {
        if (requirementsChanged) fontRefresh.current.read = performance.now();
        const next = JSON.parse(await client.fontRequirements(opened.layoutInput)) as ResidentFontRequirement[];
        if (!isCurrent()) return;
        const uncovered = requirementsChanged ? uncoveredFontRequirements(opened.requirements, next,
          opened.signature === signature && opened.provider === provider ? opened.covers : undefined)
          ?? (whole === 'pending' ? [...opened.requirements] : null) : next;
        if (!uncovered) { settle(); return; }
        requirements = uncovered;
        const embedded = await extractEmbeddedFontFaces(opened.document);
        payload = await prepareWorkerFontEnvironment({ fonts, provider, runtime: client.fontRuntime, embedded, requirements, own: next, families: opened.families,
          progressive: !whole, fill: whole ? undefined : fill,
          compat: opened.document.package.settings?.compatibilityFlags, signal: abort.signal, onCoverage: check => { covers = check; } });
      }
      if (!isCurrent()) return;
      const result = current.binding.commands.submit({ kind: 'setFontEnvironment', payload }, { fence: true, onSubmitted: ticket => {
        void ticket.ack.then(outcome => {
          payload.faces.length = 0;
          const accepted = outcome.status !== 'refused' && outcome.status !== 'cancelled';
          if (accepted && active.current === current && fontSource.current === opened && worker.current === client) {
            opened.signature = whole ? fontEnvironmentSignature(fonts, undefined) : signature;
            opened.provider = provider; opened.requirements = requirements; opened.covers = covers; opened.initial.faces.length = 0;
            if (whole) opened.wholeFaces = 'sent';
          }
          if (!isCurrent()) return;
          if (outcome.status === 'refused' || outcome.status === 'cancelled') {
            reportRecoverableError(new Error(`DOCX font environment was rejected: ${outcome.reason}`));
          }
          settle();
        }, (error: unknown) => {
          payload.faces.length = 0;
          if (isCurrent()) reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
          settle();
        });
      } });
      if (result.status === 'ignored') throw new Error('DOCX font environment was not admitted');
    })().catch((error: unknown) => {
      if (isCurrent()) reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
      settle();
    });
  }, [reportRecoverableError]);
  refreshFonts.current = () => {
    const state = fontRefresh.current;
    clearTimeout(state.timer);
    const delay = Math.max(FONT_REFRESH_DELAY_MS, state.read + FONT_REFRESH_INTERVAL_MS - performance.now());
    state.timer = setTimeout(() => { state.timer = undefined; updateFontEnvironment(true); }, delay);
  };
  prepareFontFamily.current = async family => {
    const current = active.current;
    const client = worker.current;
    const opened = fontSource.current;
    if (!current || !client || !opened) throw new Error('Worker fonts are unavailable');
    fontAbort.current?.abort();
    fontJob.current = null;
    const abort = new AbortController();
    fontAbort.current = abort;
    const refresh = fontRefresh.current;
    refresh.pick = abort.signal;
    let prepared = false;
    try {
      await current.binding.admission.whenCompositionSettled?.();
      await current.binding.session.flush();
      abort.signal.throwIfAborted();
      const requirements = JSON.parse(await client.fontRequirements(opened.layoutInput)) as ResidentFontRequirement[];
      const own = [...requirements];
      for (const bold of [false, true]) for (const italic of [false, true]) {
        const key = `${family.toLowerCase()}|${bold ? 1 : 0}|${italic ? 1 : 0}`;
        if (!requirements.some(entry => entry.key === key)) requirements.push({ key, family, bold, italic });
      }
      const embedded = await extractEmbeddedFontFaces(opened.document);
      let covers: ((requirements: ResidentFontRequirement[]) => boolean) | undefined;
      const { fonts, measurementFontProvider: provider, preloadFontScripts } = settings.current;
      const whole = opened.wholeFaces !== false;
      const fill = whole ? undefined : preloadFontScripts;
      const payload = await prepareWorkerFontEnvironment({ fonts,
        runtime: client.fontRuntime, progressive: !whole, fill,
        provider, embedded, requirements, own, families: [...opened.families, family],
        compat: opened.document.package.settings?.compatibilityFlags, signal: abort.signal, onCoverage: check => { covers = check; } });
      if (active.current !== current || fontSource.current !== opened || worker.current !== client) throw new Error('Document was replaced');
      abort.signal.throwIfAborted();
      pickedFonts.current.set(payload, { source: opened, requirements, covers, signature: fontEnvironmentSignature(fonts, fill), provider, whole });
      prepared = true;
      return payload;
    } finally {
      if (refresh.pick === abort.signal) {
        refresh.pick = null;
        if (!prepared && !fontJob.current && active.current === current && fontSource.current === opened && worker.current === client) {
          updateFontEnvironment();
        }
        if (refresh.pending && !fontJob.current) { refresh.pending = false; refreshFonts.current(); }
      }
    }
  };
  const onReady = useCallback((binding: PeerlessEditSessionBinding) => {
    controller.attach(binding);
    workerCollaboration.ready(worker.current, binding);
    if (active.current?.binding !== binding) {
      active.current?.clipboard?.dispose();
      active.current = {
        binding, requestedReadOnly: binding.session.state.editState?.readOnly ?? settings.current.readOnly,
        requestedRenderEnvironment: renderEnvironment.current.requested,
      };
      active.current.clipboard = createClipboardPrefetch({ binding, isCurrent: () => active.current?.binding === binding, held: () => pointerSelecting.current,
        readSelection: (selection) => controller.read({ kind: 'rawSelectionInfo', selection }),
        readClipboardSlice: (selection, cells) => controller.read({ kind: 'clipboardSlice', selection, cells }) });
    }
    updateReadOnly();
    updateRenderEnvironment();
    updateFontEnvironment();
    if (fontRefresh.current.pending && !fontJob.current) { fontRefresh.current.pending = false; refreshFonts.current(); }
  }, [updateReadOnly, updateRenderEnvironment, updateFontEnvironment, controller, workerCollaboration.ready]);
  const dragSelection = useCallback((dragging: boolean) => {
    pointerSelecting.current = dragging;
    setDragSelecting(dragging);
    if (!dragging) active.current?.clipboard?.resume();
  }, []);
  useLayoutEffect(updateReadOnly, [effectiveReadOnly, updateReadOnly]);
  useLayoutEffect(updateRenderEnvironment, [props.theme, props.showHiddenText, revisionAppearance, tableGridlines, reservations, updateRenderEnvironment]);
  useLayoutEffect(updateFontEnvironment, [props.fonts, measurementFontProvider, props.onFontsLoaded, props.preloadFontScripts, updateFontEnvironment]);
  useDocumentLayoutEffect(() => () => {
    active.current?.clipboard?.dispose(); active.current = null; fontAbort.current?.abort(); fontJob.current = null; fontSource.current = null;
    clearTimeout(fontRefresh.current.timer); fontRefresh.current.pending = false;
  }, []);

  const canvasForPage = useCallback((page: DocxCommandPageIdentity) => {
    if (!/^[1-9]\d*$/.test(page.pageId) || !Number.isSafeInteger(page.pageIndex) || page.pageIndex < 0) return null;
    const selector = `[data-page-id="${page.pageId}"] canvas, canvas[data-page-id="${page.pageId}"], ` +
      `[data-page-key="${page.pageId}"] canvas, canvas[data-page-key="${page.pageId}"]`;
    const canvas = host.current?.querySelector<HTMLCanvasElement>(selector);
    if (canvas) return canvas;
    const index = pageIndexes.current.get(page.pageId);
    if (index === undefined) return null;
    return host.current?.querySelector<HTMLCanvasElement>(
      `[data-page-index="${index}"]:not([data-page-id]):not([data-page-key]) canvas:not([data-preview-page-id])`
    ) ?? null;
  }, []);

  const prepareGeometry = useCallback((frame: DocxCommandFrame, rasterScale = 1): PeerlessFrameGeometry | undefined => {
    for (const capture of printCaptures.current) capture.accept(frame);
    if (!identity.current) return undefined;
    const cached = prepared.current.get(frame);
    if (cached) {
      if (cached.geometry.rasterScale === rasterScale) return cached.geometry;
      const geometry = frameGeometry(cached, rasterScale);
      geometrySources.current.set(geometry, { ...cached, geometry });
      return geometry;
    }
    try {
      let next = retained.current;
      for (const delta of decodeCommandFrameDeltas(frame)) next = applyFrameDelta(next, delta);
      if (!next) return undefined;
      const caret = residentCaretSnapshotForFrame(frame.payload.caret, next);
      if (!caret) return undefined;
      const keptObjects = keptFrameObjects(retainedObjects.current, frame, next);
      const geometry = frameGeometry({ frame, retained: next, caret, identity: identity.current, keptObjects }, rasterScale);
      retained.current = next;
      retainedObjects.current = geometry.objects;
      pageIndexes.current = new Map(next.pages.map(({ pageId, pageIndex }) => [pageId.toString(), pageIndex]));
      const source = { frame, retained: next, caret, identity: identity.current, keptObjects, geometry };
      prepared.current.set(frame, source);
      geometrySources.current.set(geometry, source);
      return geometry;
    } catch {
      return undefined;
    }
  }, []);
  const rescaleGeometry = useCallback((geometry: PeerlessFrameGeometry, rasterScale: number) => {
    const source = geometrySources.current.get(geometry);
    if (!source) return undefined;
    const rescaled = frameGeometry(source, rasterScale);
    geometrySources.current.set(rescaled, { ...source, geometry: rescaled });
    return rescaled;
  }, []);

  const recovery = useMemo<UsePeerlessEditSessionOptions['recovery']>(() => ({
    checkpoint: source instanceof Uint8Array ? (resident) => resident.client.call.checkpoint() : undefined,
    reopen: async (resume) => {
      const context = openContext.current;
      if (!context) throw new Error('Editor was closed');
      return await openResident(resume.source, context.signal, context.getRasterScale, resume);
    },
    onRecovery: (event) => {
      if (event.phase === 'recovered') {
        updateReadOnly(); updateRenderEnvironment(); updateFontEnvironment(); saveInterrupted();
      }
    },
  }), [source, openResident, updateReadOnly, updateRenderEnvironment, updateFontEnvironment, saveInterrupted]);
  const sessionOptions = useMemo<UsePeerlessEditSessionOptions | null>(() => source ? {
    source, openConnection, recovery: workerCollaboration.openOptions ? undefined : recovery, canvasForPage, prepareGeometry, rescaleGeometry, onError: reportError,
    onRecoverableError: error => { controller.stalled(error); reportRecoverableError(error); },
    onLeftOut: () => { toast(t('errors.changesNotRestored')); },
    onOutcome: (kind, outcome) => tellOutcome(kind, outcome, t),
  } : null, [source, openConnection, recovery, workerCollaboration.openOptions, canvasForPage, prepareGeometry, rescaleGeometry, reportError, reportRecoverableError, controller, t]);
  useEffect(() => {
    if (shellState.status !== 'ready' || !previewJob) return;
    setPreviewJob(null);
    releaseWorkerPreview(previewJob.client);
  }, [shellState.status, previewJob]);
  const clipboardReplay = useRef<{ capture: ClipboardCapture; written: boolean } | null>(null);
  const onClipboard = useCallback(async (cut: boolean, data?: DataTransfer | null, queuedCut?: PeerlessQueuedCut) => {
    const current = active.current;
    if (!current) return;
    if (data && clipboardReplay.current) {
      try { clipboardReplay.current.written = writeClipboardCapture(data, clipboardReplay.current.capture); } catch {}
      return;
    }
    try {
      const copied = await copyWorkerSelection({ binding: current.binding, cut, data, prefetched: current.clipboard?.take(), queuedCut,
        isCurrent: () => active.current === current && (!queuedCut || queuedCut.isCurrent()),
        readCapture: () => current.clipboard!.read(),
        writeNative: (capture) => {
          const input = host.current?.querySelector('.paged-editor__input');
          if (active.current !== current || document.activeElement !== input || !navigator.userActivation?.isActive ||
            (!queuedCut && (!data || current.clipboard?.take() !== capture))) return false;
          const replay = { capture, written: false };
          clipboardReplay.current = replay;
          // A copy handler of the page may put other words there, and a cut deletes only what the clipboard has.
          let intact = !cut;
          const check = (event: ClipboardEvent) => { intact = holdsClipboardCapture(event.clipboardData, capture); };
          if (cut) window.addEventListener('copy', check);
          let completed = false;
          try { completed = document.execCommand('copy'); } catch {} finally {
            clipboardReplay.current = null;
            window.removeEventListener('copy', check);
          }
          return completed && replay.written && intact;
        },
        readSelection: (selection) => controller.read({ kind: 'rawSelectionInfo', selection }),
        readClipboardSlice: async (selection, cells) => {
          const request = { kind: 'clipboardSlice' as const, selection, cells };
          return queuedCut ? (await read<'clipboardSlice'>(request)).value : controller.read(request);
        },
        write: (text) => clipboardAnswer(navigator.clipboard.writeText(text)),
        writeSlice: async (text, html) => {
          if (typeof ClipboardItem === 'undefined' || !navigator.clipboard.write) throw new Error('ClipboardItem unavailable');
          await clipboardAnswer(navigator.clipboard.write([new ClipboardItem({
            'text/plain': new Blob([text], { type: 'text/plain' }),
            'text/html': new Blob([html], { type: 'text/html' }),
          })]));
        } });
      if (copied) { if (cut) props.onCut?.(); else props.onCopy?.(); }
    } catch (error) {
      if (error instanceof DocxCutRefusedError) toast(t('editor.cutRefused'));
      reportRecoverableError(error instanceof Error ? error : new Error(String(error)));
    }
  }, [controller, props.onCopy, props.onCut, read, reportRecoverableError, t]);
  const clipboardReady = useCallback(() => !!active.current?.clipboard?.take(), []);
  const notifyPasteRefused = useCallback((message?: string) => { toast(message ?? t('editor.pasteFailed')); }, [t]);
  const refuseOversizedPaste = useCallback((fragment: DocxClipboardFragment) => {
    if (!props.collaboration || !hasOversizedPicture(fragment)) return false;
    notifyPasteRefused();
    return true;
  }, [props.collaboration, notifyPasteRefused]);
  const pasteRecorder = useRef<PeerlessPasteRecorder | null>(null);
  const onPasteFragment = useCallback<NonNullable<PeerlessInputProps['onPasteFragment']>>((fragment, inputTime, queuedPaste, onSuggestionRefused) => {
    const current = active.current;
    if (!current) return false;
    if (!isPasteFragmentAllowed(controller.commands.store, fragment, onSuggestionRefused)) return false;
    if (refuseOversizedPaste(fragment)) return true;
    const submission = queuedPaste
      ? queuedPaste.pasteFragment(fragment, notifyPasteRefused)
      : submitPasteFragment(current.binding.admission, fragment, { inputTime, source: 'paste', fence: true }, notifyPasteRefused);
    if (queuedPaste && submission.status === 'ignored') return false;
    pasteRecorder.current?.(fragment, submission);
    props.onPaste?.();
    return true;
  }, [controller, notifyPasteRefused, props.onPaste, refuseOversizedPaste]);
  const onReplacePasteFragment = useCallback((fragment: DocxClipboardFragment, selection: DocxCommandSelection, variant?: 'plain' | 'merge'): PeerlessAdmissionResult | false => {
    const current = active.current;
    if (!current) return false;
    if (!isPasteFragmentAllowed(controller.commands.store, fragment)) return false;
    if (refuseOversizedPaste(fragment)) return false;
    return submitInputIntent(current.binding.admission, { kind: 'replacePasteFragment', payload: {
      fragment, selection, ...(variant === 'plain' ? { plain: true as const } : variant === 'merge' ? { merge: true as const } : {}),
    } },
      { inputTime: performance.now(), source: 'paste', fence: true });
  }, [controller, refuseOversizedPaste]);
  const selectionAnchor = useCallback(() => {
    const frame = controller.getSnapshot().view?.geometry;
    const rect = frame?.selectionRects[0];
    const page = rect && frame.pages.find(({ bounds }) => rect.y >= bounds.y && rect.y < bounds.y + bounds.height);
    if (!rect || !page) return null;
    const bounds = pluginGeometry.geometry()?.dom.getPageBounds(page.page.pageIndex);
    return { y: (bounds?.y ?? page.bounds.y + 48 / zoom) + rect.y - page.bounds.y, right: bounds ? bounds.x + bounds.width : page.bounds.x + page.bounds.width };
  }, [controller, pluginGeometry, zoom]);
  // A refused answer stays readable in its notice while its document is open: its card may be gone, and the box with it.
  const answers = useRef(new Set<string | number>());
  const notifyComment = useCallback((result: DocxCommandResult, answer?: string) => {
    if (result.ok) return;
    const notice = toast(refusalNotice(result.failure, t), answer === undefined ? undefined : { description: answer, duration: Infinity, closeButton: true });
    if (answer !== undefined) answers.current.add(notice);
  }, [t]);
  useLayoutEffect(() => {
    const told = answers.current;
    return () => { told.forEach(notice => toast.dismiss(notice)); told.clear(); };
  }, [shellState.view?.identity.session]);
  useEffect(trackPresses, []);
  const returnFocus = useCallback(() => returnFocusAtPress(controller.commands.store), [controller]);
  const workerComments = useWorkerComments({ controller, pressed: returnFocus, documentKey: shellState.view?.identity.session, readOnly: effectiveReadOnly, setOpen: setCommentsOpen,
    setExpanded: setExpandedSidebarItem, selectionAnchor, focus, onError: reportRecoverableError, notify: notifyComment });
  const composerVisible = commentsOpen && workerComments.adding && !workerComments.composerHidden;
  useLayoutEffect(() => controller.commentComposer(composerVisible), [controller, composerVisible]);
  const pictureMoves = useMemo(() => ({
    canMove: () => { const environment = controller.environment(); return !environment.readOnly && environment.mode === 'editing'; },
    canMoveInline: () => { const environment = controller.environment(); return !props.collaboration && !environment.readOnly && environment.mode === 'editing'; },
    move: (intent: PeerlessPropertyIntent) => {
      const environment = controller.environment();
      if (environment.readOnly || environment.mode !== 'editing' || intent.kind === 'moveEmbed' && props.collaboration) return;
      void controller.submit(intent).then(result => { if (!result.ok) reportRecoverableError(new Error(result.failure.message)); },
        error => reportRecoverableError(error instanceof Error ? error : new Error(String(error))));
    },
    resize: (intent: PeerlessPropertyIntent) => {
      const environment = controller.environment();
      if (environment.readOnly || environment.mode !== 'editing') return;
      void controller.submit(intent).then(result => { if (!result.ok) reportRecoverableError(new Error(result.failure.message)); },
        error => reportRecoverableError(error instanceof Error ? error : new Error(String(error))));
    },
  }), [controller, reportRecoverableError, props.collaboration]);
  const tableResize = useMemo(() => ({ canResize: pictureMoves.canMove, resize: pictureMoves.resize }), [pictureMoves]);
  const contextMenu = useWorkerContextMenu({ binding: () => active.current?.binding ?? null,
    shared: !!props.collaboration,
    environment: controller.environment, commands: controller.commands.store, clipboard: onClipboard,
    submit: controller.submit, onWrapImage: (handle, wrap) => propertyDialogs.applyImageWrap(wrap, handle),
    onPaste: props.onPaste, onPasteRefused: notifyPasteRefused, recordPaste: (...paste) => pasteRecorder.current?.(...paste), onError: reportRecoverableError, beginAddComment: workerComments.beginAddComment, focusEditor: focus,
    read: controller.read, updatePageNumbers: controller.ref.refreshPageNumbers });
  inputCommand.current = contextMenu.input;
  useDocumentLayoutEffect(() => {
    active.current?.clipboard?.dispose();
    active.current = null;
    setPreviewJob(null);
    setHyperlinkPopup(null);
    linkGesture.current += 1;
    openedSource.current = sourceKey;
    pluginGeometry.clear();
    clearFailedSave();
    if (hasSource) controller.opening(sourceGeneration); else controller.empty();
  }, [controller, sourceGeneration, source, sourceKey, hasSource, pluginGeometry, clearFailedSave]);
  useEffect(() => {
    const request = loadRequest.current;
    if (!request) return;
    if (request.input !== (documentBuffer ?? parsedDocument)) { request.reject(new Error('Document was replaced')); loadRequest.current = null; }
    else if (shellState.error && controller.getSnapshot().error === shellState.error) { request.reject(shellState.error); loadRequest.current = null; }
    else if (shellState.status === 'ready' && controller.getSnapshot().status === 'ready') { request.resolve(); loadRequest.current = null; }
  }, [shellState, documentBuffer, parsedDocument, controller]);
  useImperativeHandle(ref, () => controller.ref, [controller]);

  const onPartPoint: NonNullable<React.ComponentProps<typeof PeerlessPagedEditor>['onPartPoint']> = ({ page: targetPage, x, y, clickCount, intent }) => {
    const gesture = ++linkGesture.current;
    setHyperlinkPopup(null);
    const geometry = controller.getSnapshot().view?.geometry;
    const page = geometry?.pages.find(page => page.page.pageId === targetPage.page.pageId && page.page.pageIndex === targetPage.page.pageIndex);
    if (!page) return false;
    const section = 'final';
    const targets = geometry?.parts?.filter(part => part.pageId === page.page.pageId &&
      x >= part.x && x <= part.x + part.width && y >= part.y && y <= part.y + part.height) ?? [];
    if (targets.some(part => part.kind === 'footnote' || part.kind === 'endnote')) return false;
    const body = page.displayPage?.contentBounds;
    const band = targets.find(part => part.kind === 'header' || part.kind === 'footer')?.kind ?? (body &&
      (y < body.y ? 'header' : y > body.y + body.height ? 'footer' : null));
    if (band === 'header' || band === 'footer') {
      const activePart = controller.getSnapshot().view?.editState?.activePart;
      if (activePart?.kind !== band || activePart.page !== page.page.pageIndex) {
        if (clickCount === 2) {
          const target = { kind: band, section, page: page.page.pageIndex };
          void (effectiveReadOnly ? parts.open(target, page.displayPage?.sectionIndex) : parts.ensure(target, page.displayPage?.sectionIndex));
        }
        const bodyY = clickCount === 1 && !activePart && page.displayPage ? bodyEdgeY(page.displayPage, band) : null;
        if (bodyY !== null) return { bodyY };
        return true;
      }
    }
    const region = band === 'header' || band === 'footer' ? { kind: band } : { kind: 'body' as const };
    const hit = clickCount === 1 && page.displayPage ? findDisplayListHyperlinkAtPoint({ pages: [page.displayPage] }, 0, x, y, region) : null;
    const href = sanitizeHref(hit?.href ?? '');
    const bounds = host.current?.querySelector('[data-docx-pages-host]')?.getBoundingClientRect();
    const hostBounds = host.current?.getBoundingClientRect();
    if (!hit || !href || !bounds || !hostBounds) return false;
    const data = { href, displayText: hit.displayText, tooltip: hit.tooltip, position: {
      left: bounds.left - hostBounds.left + (page.bounds.x + hit.rect.x) * zoom,
      top: bounds.top - hostBounds.top + (page.bounds.y + hit.rect.y + hit.rect.h) * zoom + 4,
    } };
    void controller.submit({ kind: 'selectPoint', payload: intent }).then(async result => {
      if (!result.ok || gesture !== linkGesture.current) return;
      const selection = controller.getSnapshot().view?.workerSelection;
      if (!selection || selection.anchor.story !== selection.focus.story || selection.anchor.paraId !== selection.focus.paraId || selection.anchor.offset !== selection.focus.offset) return;
      focus();
      if (href.startsWith('#')) {
        const story = region.kind === 'body' ? 'body' : selection.focus.story;
        await navigation.scrollToBookmark(href.slice(1), story);
      } else {
        const link = await propertyDialogs.readLinkAtCaret().catch(() => null);
        if (gesture === linkGesture.current) setHyperlinkPopup(popupWithLink(data, link));
      }
    }).catch(error => reportRecoverableError(error instanceof Error ? error : new Error(String(error))));
    return true;
  };
  const activeBox = shellState.view?.geometry && parts.activePart && geometryMatchesDocument(shellState.view) ?
    shellState.view.geometry.parts?.find(part => part.story === parts.activePart?.story && part.pageIndex === parts.activePart.page) : undefined;
  const activePage = activeBox && shellState.view?.geometry?.pages.find(page => page.page.pageId === activeBox.pageId);
  const partChrome = activeBox && activePage && (activeBox.kind === 'header' || activeBox.kind === 'footer') ?
    <InlineHeaderFooterEditor position={activeBox.kind} targetRect={{ top: activePage.bounds.y + activeBox.y,
      left: activePage.bounds.x + activeBox.x, width: activeBox.width, height: activeBox.height }}
      onClose={() => { void parts.close(); }} onRemove={effectiveReadOnly ? undefined : () => { void parts.remove(); }} /> :
    activeBox && activePage ? <div data-docx-escape-layer style={{ position: 'absolute', left: activePage.bounds.x + activeBox.x,
      top: activePage.bounds.y + activeBox.y - 24, zIndex: 10 }}><button type="button" onClick={() => { void parts.close(); }}>{t('editor.closeNote')}</button>{!effectiveReadOnly && <button type="button" onClick={() => { void propertyDialogs.openNotes(); }}>{t('editor.noteProperties')}</button>}</div> : null;
  const ignore = () => {};
  const horizontalRulerProps = {
    sectionProps: rulers.sectionProps, zoom, unit: props.rulerUnit ?? 'inch', editable: rulers.editable,
    paragraphEditable: rulers.paragraphEditable,
    onLeftMarginChange: rulers.handleLeftMarginChange, onRightMarginChange: rulers.handleRightMarginChange,
    indentLeft: rulers.indentLeft, indentRight: rulers.indentRight,
    onIndentLeftChange: rulers.handleIndentLeftChange, onIndentRightChange: rulers.handleIndentRightChange,
    showFirstLineIndent: true, firstLineIndent: rulers.firstLineIndent, hangingIndent: rulers.hangingIndent,
    onFirstLineIndentChange: rulers.handleFirstLineIndentChange, tabStops: rulers.tabStops,
    onTabStopRemove: rulers.handleTabStopRemove, onTabStopsChange: rulers.handleTabStopsChange,
    onDragStart: rulers.startDrag, onDragEnd: () => { void rulers.endDrag(); },
  };
  const chrome = useMemo(() => props.showToolbar === false ? null : props.toolbar !== undefined ? props.toolbar : readOnly ? null :
    <DocxEditorToolbar renderLogo={props.renderLogo} documentName={props.documentName}
      onDocumentNameChange={props.onDocumentNameChange} documentNameEditable={props.documentNameEditable}
      renderTitleBarRight={props.renderTitleBarRight} />,
    [props.showToolbar, props.toolbar, readOnly, props.renderLogo, props.documentName, props.onDocumentNameChange, props.documentNameEditable, props.renderTitleBarRight]);
  const { currentProps: pageProps, readCurrent: readPageProps, onApply: applyPageProps } = propertyDialogs.pageLayout;
  const chromeConfig = useMemo(() => ({ showZoomControl: props.showZoomControl ?? true, toolbarExtra: props.toolbarExtra, prepareSave,
    pageLayout: { currentProps: pageProps, readCurrent: readPageProps, onApply: applyPageProps, unit: props.rulerUnit ?? 'inch' as const } }),
    [props.showZoomControl, props.toolbarExtra, prepareSave, pageProps, readPageProps, applyPageProps, props.rulerUnit]);
  const geometry = documentReady && pluginGeometry.layout() ? pluginGeometry.geometry() : null;
  const managedItems = useMemo(() => managedSidebarItems(pluginHost, activations, anchor => {
    const at = { paraId: anchor.paraId, offset: 0 };
    const target = { kind: 'range' as const, version: anchor.version, range: { story: anchor.story, start: at, end: at, view: 'accepted' as const } };
    if (!geometry || anchor.version !== pluginHost.version()) return null;
    pluginGeometry.requestTarget(target);
    const placed = geometry?.getAnchorGeometry(target);
    if (!placed?.ok) return null;
    const origin = overlayRef.current?.getBoundingClientRect();
    const parent = host.current?.getBoundingClientRect();
    return { position: 0, y: placed.anchor.y / zoom + ((origin?.top ?? 0) - (parent?.top ?? 0)) / zoom };
  }), [pluginHost, activations, geometry, pluginGeometry, zoom, shellState, geometryRevision, activations.length ? displayWindow : null]);
  const commentReview = useWorkerQuery<'reviewSnapshot'>(controller, { kind: 'reviewSnapshot' });
  const currentReview = controller.reviewSnapshot();
  const review = currentReview ?? commentReview?.value;
  const toolbarMetadata = useWorkerQuery<'toolbarMetadata'>(controller, { kind: 'toolbarMetadata' });
  useLayoutEffect(() => controller.toolbarMetadata(toolbarMetadata), [controller, toolbarMetadata]);
  const revisionRead = useWorkerQuery<'sidebar'>(controller, workerRevisionRequest(commentReview));
  useLayoutEffect(() => controller.revisions(commentReview, revisionRead), [controller, commentReview, revisionRead]);
  const trackedChanges = controller.trackedChanges();
  const revisionCallbacks = useMemo(() => workerRevisionCallbacks(controller, result => tellRefusedReview(result, t), returnFocus), [controller, returnFocus, t]);
  const pressCard = useCallback((id: string | null) => {
    setExpandedSidebarItem(id);
    keepFocusAtPress(controller.commands.store);
  }, [controller]);
  const documentKey = shellState.view?.identity.session;
  const commentPlacement = useMemo(() => ({ positions: new Map<string, number>() }),
    [sourceKey, documentKey, shellState.view?.identity.incarnation, shellState.view?.identity.epoch]);
  const comments = props.comments ?? controller.displayComments();
  const dotsMode = props.trackedChanges?.display === 'dots';
  const hasComments = comments.some(comment => comment.parentId == null);
  const hasCards = (dotsMode ? hasComments : comments.length > 0) || (!dotsMode && !!trackedChanges?.entries.length);
  const autoOpened = useRef<string | undefined>(undefined);
  useLayoutEffect(() => {
    if (!hasCards || documentKey === undefined || autoOpened.current === documentKey) return;
    autoOpened.current = documentKey;
    setCommentsOpen(true);
  }, [hasCards, documentKey, setCommentsOpen]);
  const commentCallbacks = useMemo(() => ({ ...revisionCallbacks, ...workerComments.callbacks }), [revisionCallbacks, workerComments.callbacks]);
  const visibleComments = useMemo(() => commentsOpen ? comments : dotsMode ? comments.filter(comment => comment.parentId != null) : EMPTY_COMMENTS,
    [comments, commentsOpen, dotsMode]);
  const commentItems = useCommentSidebarItems({ comments: visibleComments, trackedChanges: commentsOpen || dotsMode ? trackedChanges?.entries ?? EMPTY_CHANGES : EMPTY_CHANGES,
    callbacks: commentCallbacks, showResolved: commentsOpen, isAddingComment: commentsOpen && workerComments.adding, addCommentYPosition: workerComments.addCommentY });
  const commentGeometryCurrent = !!(documentReady && shellState.view && review && reviewPlacementMatches(shellState.view, review));
  const positionedComments = useMemo(() => commentItems.map(item => {
    if (item.isTemporary) return workerComments.composerHidden ? { ...item, hidden: true } : item;
    const previousY = commentPlacement.positions.get(item.id);
    if (!commentGeometryCurrent && previousY !== undefined) return { ...item, fixedY: previousY };
    const nativeId = Object.entries(review?.commentIds ?? {}).find(([, id]) => item.id === `comment-${id}`)?.[0];
    const firstPage = shellState.view?.geometry?.pages[0]?.page.pageIndex;
    const rect = !documentReady ? undefined : (nativeId ? review?.commentGeometry[nativeId]?.[0] : item.anchorKey ? trackedChanges?.anchors.get(item.anchorKey) : undefined) ??
      (review && item.anchorKey?.startsWith('comment-') && firstPage !== undefined ? { pageIndex: firstPage, y: 0 } : undefined);
    const page = rect && shellState.view?.geometry?.pages.find(page => page.page.pageIndex === rect.pageIndex);
    const bounds = rect && (geometry?.dom.getPageBounds(rect.pageIndex) ?? (page ? { y: page.bounds.y + 48 / zoom } : null));
    if (bounds && rect) return { ...item, fixedY: bounds.y + rect.y };
    return previousY !== undefined ? { ...item, fixedY: previousY } : { ...item, hidden: true };
  }), [commentItems, commentPlacement, workerComments.composerHidden, review?.commentIds, review?.commentGeometry, commentGeometryCurrent, documentReady, shellState.view?.geometry, trackedChanges, geometry, zoom]);
  useLayoutEffect(() => {
    commentPlacement.positions = new Map(positionedComments.flatMap(item =>
      !item.hidden && !item.isTemporary && item.fixedY != null ? [[item.id, item.fixedY] as const] : []));
  }, [commentPlacement, positionedComments]);
  const selected = shellState.view?.workerSelection;
  const floating = documentReady && !effectiveReadOnly && !workerComments.adding && !dragSelecting && !!selected &&
    (selected.focus.story === 'body' || selected.focus.story.startsWith('body:')) && selected.anchor.story === selected.focus.story &&
    (selected.anchor.paraId !== selected.focus.paraId || selected.anchor.offset !== selected.focus.offset) &&
    !!shellState.view && geometryMatchesDocument(shellState.view) ? selectionAnchor() : null;
  const hostProposalsEnabled = documentReady && props.allowHostProposals === true && props.showHostProposalsInSidebar === true && (commentsOpen || dotsMode);
  const hostProposalItems = useMemo(() => workerProposalSidebarItems(controller, currentReview, geometry, hostProposalsEnabled, reportRecoverableError),
    [controller, currentReview, geometry, hostProposalsEnabled, reportRecoverableError, shellState.view?.geometry, zoom, geometryRevision, hostProposalsEnabled ? displayWindow : null]);
  const allCommentItems = useMemo(() => [...positionedComments, ...hostProposalItems], [positionedComments, hostProposalItems]);
  const reviewItems = useMemo(() => allCommentItems.filter(item => item.review).sort((first, second) => first.review!.change.from - second.review!.change.from), [allCommentItems]);
  const sidebarItems = useMemo(() => mergeSidebarItems(allCommentItems.filter(item => !dotsMode || !item.review), props.pluginSidebarItems ?? [], managedItems),
    [allCommentItems, dotsMode, props.pluginSidebarItems, managedItems]);
  const sidebarOpen = (commentsOpen && (!dotsMode || hasComments || workerComments.adding)) || sidebarItems.some((item) => !item.hidden);
  const anchorPositions = useMemo(() => new Map(allCommentItems.flatMap(item =>
    !item.hidden && item.anchorKey && item.fixedY != null ? [[item.anchorKey, item.fixedY] as const] : [])), [allCommentItems]);
  const columnWidth = useMemo(() => sidebarItems.every(item => item.hidden || reviewItems.some(review => review.id === item.id)) ? REVIEW_CARD_WIDTH : SIDEBAR_WIDTH,
    [sidebarItems, reviewItems]);
  const sidebarWidth = sidebarOpen ? SIDEBAR_PAGE_GAP + columnWidth : 0;
  const pages = shellState.view?.geometry?.pages ?? EMPTY_PAGES;
  const pageWidth = useMemo(() => shellState.view?.geometry?.documentWidth ??
    (pages.length ? pages.reduce((maximum, { bounds }) => Math.max(maximum, bounds.x + bounds.width), 0) : DEFAULT_PAGE_WIDTH), [shellState.view?.geometry?.documentWidth, pages]);
  const documentShift = sidebarOpen ? Math.min(sidebarWidth / 2,
    Math.max(0, Math.ceil((pageWidth * zoom) / 2 + sidebarWidth + SIDEBAR_EDGE - hostWidth / 2))) : 0;
  const reviewRects = useMemo(() => workerReviewRects(reviewItems, review), [reviewItems, review?.revisionGeometry, review?.proposalHighlights]);
  const reviewCollaboration = useMemo(() => props.collaboration && { ...props.collaboration,
    clientId: workerCollaboration.connection?.replica.clientId ?? props.collaboration.clientId }, [props.collaboration, workerCollaboration.connection?.replica.clientId]);
  const changeOf = useCallback((item: ReviewSidebarItem) =>
    review?.revisions.find(revision => yrsIdToNumericId(revision.revisionId) === item.review!.change.revisionId)?.revisionId, [review?.revisions]);
  const selectReviewItem = useCallback((item: ReviewSidebarItem) => {
    const revisionId = changeOf(item);
    const toolbarMeansIt = controller.trackedChanges()?.entries.some(entry => entry.revisionId === item.review!.change.revisionId);
    const first = reviewRects.get(item.id)?.[0];
    const element = scroller.current;
    const page = first && pages?.find(page => page.page.pageIndex === first.pageIndex);
    if (element && first && page) element.scrollTop += (host.current?.getBoundingClientRect().top ?? 0) - element.getBoundingClientRect().top + (page.bounds.y + first.y) * zoom - 80;
    if (revisionId) void (toolbarMeansIt ? controller.goToChange(revisionId) : controller.revealReviewTarget({ kind: 'revision', revisionId })).catch(reportRecoverableError);
  }, [changeOf, reviewRects, pages, zoom, controller, reportRecoverableError]);
  const markedRevision = controller.markedRevision();
  const currentRevision = markedRevision === undefined ? shellState.view?.editState?.currentRevisionId : markedRevision;
  const selectionKey = JSON.stringify([selected, markedRevision ?? String(markedRevision)]);
  const lastReviewSelection = useRef<string | undefined>(undefined);
  useEffect(() => {
    if (!review || (review.revisions.length > 0 && reviewItems.length === 0)) return;
    const key = `${sourceKey}:${documentKey}:${selectionKey}`;
    if (lastReviewSelection.current === key) return;
    if (!selected) { lastReviewSelection.current = key; return; }
    const point = selected.focus;
    const revisions = review.revisions.filter(revision => {
      const range = revision.range;
      return range.story === point.story && ((range.start.paraId === point.paraId && point.offset >= range.start.offset &&
        (range.end.paraId !== point.paraId || point.offset <= range.end.offset)) ||
        (range.end.paraId === point.paraId && range.start.paraId !== point.paraId && point.offset <= range.end.offset));
    });
    const holds = (item: ReviewSidebarItem, revisionId: string) => reviewRevisionIds(item.review!.change).includes(yrsIdToNumericId(revisionId));
    const matches = currentRevision === null ? [] : reviewItems.filter(item => revisions.some(revision => holds(item, revision.revisionId)));
    if (revisions.length > 0 && matches.length === 0 && currentRevision !== null) return;
    lastReviewSelection.current = key;
    // The card that opens is the one Accept and Reject in the toolbar mean.
    const item = (currentRevision && reviewItems.find(item => holds(item, currentRevision))) || (matches.find(item => item.id === expandedSidebarItem) ?? matches[0]);
    if (item) setExpandedSidebarItem(item.id);
    else setExpandedSidebarItem(current => current && reviewItems.some(item => item.id === current) ? null : current);
  }, [sourceKey, documentKey, selectionKey, selected, currentRevision, review, reviewItems, expandedSidebarItem]);
  const acceptAllReviewItems = useCallback(() => {
    const shown = [...reviewItems];
    void (async () => {
      const snapshot = controller.reviewSnapshot() ?? (await controller.query<'reviewSnapshot'>({ kind: 'reviewSnapshot' })).value;
      const nativeIds = new Map(snapshot?.revisions.map(revision => [yrsIdToNumericId(revision.revisionId), revision.revisionId]));
      const revisions = shown.filter(item => !item.review!.proposalId);
      const unresolved = revisions.filter(item => !reviewRevisionIds(item.review!.change).some(id => nativeIds.has(id)));
      const settled = (result: DocxCommandResult) => {
        // One decision can take a later one along, such as the rows of a deleted table.
        if (!result.ok && result.failure.code !== 'revision-not-found') throw new Error(result.failure.message);
      };
      for (const id of new Set(revisions.flatMap(item => reviewRevisionIds(item.review!.change)))) {
        const revisionId = nativeIds.get(id);
        if (revisionId) settled(await controller.commands.store.execute('reviewAccept', { revisionId }));
      }
      // What somebody else wrote in a new fraction of an equation is listed once that one is accepted,
      // before the list on the page shows it. A change of the file has a plain number, one just made
      // in an editor has not. A list read while somebody types is read again, and one that cannot be
      // read is told once the proposals are accepted.
      const known = new Set(snapshot?.revisions.map(revision => revision.revisionId));
      let unread: unknown;
      for (let more = revisions.length > 0, tries = 0; more;) {
        const listed = await controller.query<'reviewSnapshot'>({ kind: 'reviewSnapshot' }, { selectionIndependent: true })
          .catch(error => { unread = error; });
        if (!listed?.value) {
          more = (tries += 1) < 10;
          if (!more) unread ??= new Error('The changes that are left could not be listed.');
          continue;
        }
        unread = undefined;
        const next = listed.value.revisions.filter(({ revisionId }) => /^\d+$/.test(revisionId) && !known.has(revisionId));
        for (const { revisionId } of next) {
          known.add(revisionId);
          settled(await controller.submit({ kind: 'acceptRevision', payload: { revisionId } }));
        }
        more = next.length > 0;
      }
      const proposals = [...new Set(shown.flatMap(item => item.review!.proposalId ? [item.review!.proposalId] : []))];
      if (proposals.length) {
        const current = await controller.ref.getProposals();
        const result = await controller.ref.setProposalStates({ expectVersion: current.version, expectPreviewVersion: current.previewVersion,
          changes: proposals.map(id => ({ id, state: 'accepted' as const })) });
        if (!result.ok) throw new Error(result.failure.message ?? result.failure.code);
      }
      if (unresolved.length) throw new Error(`Accept all could not resolve revisions ${unresolved.map(item => item.review!.change.revisionId).join(', ')}`);
      if (unread) throw unread;
    })().catch(reportRecoverableError);
  }, [reviewItems, controller, reportRecoverableError]);
  const showOutlineButton = props.showOutlineButton ?? true;
  const outlineWidth = navigation.showOutline ? OUTLINE_RESERVED_SPACE : showOutlineButton ? OUTLINE_BUTTON_RESERVED_SPACE : 20;
  const fitted = useInitialPageFit(scroller, initialZoom,
    documentReady && pages.length ? pageWidth : 0,
    { showOutlineButton, reserveRuler: !!props.showRuler && (showOutlineButton || !readOnly) }, zoom, setZoom);
  const pageFitInsets = navigation.showOutline ? undefined : fitted;
  const minLayoutWidth = pageWidth * zoom + (pageFitInsets ? pageFitInsets.left + pageFitInsets.right : 2 * outlineWidth) + sidebarWidth;
  useLayoutEffect(() => { pluginHost.geometryChanged(); }, [pluginHost, minLayoutWidth, documentShift, outlineWidth, zoom]);
  return <DocxCommandProvider commands={controller.commands.store}>
    <DocxEditorShell i18n={props.i18n} isDark={isDark} onEditorError={reportShellError}
      containerRef={container} scrollContainerRef={scroller} editorContentRef={content}
      className={className} containerStyle={{ display: 'flex', flexDirection: 'column', height: '100%', width: '100%', minHeight: 0, minWidth: 0, backgroundColor: 'var(--doc-bg)', ...style }}
      mainContentStyle={{ display: 'flex', flex: 1, minHeight: 0, minWidth: 0 }}
      editorContainerStyle={{ flex: 1, minHeight: 0, minWidth: 0, overflowX: 'auto', overflowY: 'auto', overscrollBehavior: 'contain', position: 'relative', overflowAnchor: 'none' }}
      showRuler={props.showRuler ?? false} readOnlyProp={readOnly} showOutline={navigation.showOutline} showOutlineButton={showOutlineButton}
      sidebarOpen={sidebarOpen} documentShift={documentShift} minLayoutWidth={minLayoutWidth} pageFitInsets={pageFitInsets} editorScrollLeft={navigation.pageInfo.scrollLeft} expandedSidebarItem={expandedSidebarItem}
      trackedChanges={trackedChanges?.entries ?? []} onScrollContainerMouseDown={ignore} onEditorBgMouseDown={(event) => {
        if (event.target !== event.currentTarget) return;
        event.preventDefault(); focus();
      }} onEditorContextMenu={contextMenu.open}
      horizontalRulerProps={horizontalRulerProps}
      verticalRulerProps={{ sectionProps: rulers.pageSectionProps, zoom, unit: props.rulerUnit ?? 'inch', editable: () => rulers.editable,
        onTopMarginChange: rulers.handleTopMarginChange, onBottomMarginChange: rulers.handleBottomMarginChange,
        onDragStart: rulers.startPageDrag, onDragEnd: () => { void rulers.endDrag(); } }}
      outlineProps={{ headings: navigation.headings.map((heading) => ({ text: heading.text, level: heading.level, pmPos: heading.position })),
        onHeadingClick: (position) => { const heading = navigation.headings.find((heading) => heading.position === position);
          if (heading) void navigation.scrollToParagraph(heading.paraId).catch((error) => reportRecoverableError(error)); },
        onClose: () => navigation.setShowOutline(false), scrollLeft: navigation.pageInfo.scrollLeft }}
      onToggleOutline={() => navigation.setShowOutline(!navigation.showOutline)} scrollPageInfo={navigation.pageInfo}
      toolbar={<EditorChromeContext.Provider value={chromeConfig}>{chrome}</EditorChromeContext.Provider>}
      connection={props.collaboration?.presence && { provider: props.collaboration.presence, readOnly: effectiveReadOnly }}
      renderDock={(placement, available) => <PluginDock host={pluginHost} placement={placement}
        activations={activations.filter((activation) => activation.plugin.panel?.placement === placement)} available={available} />}
      overlays={<>{contextMenu.element}<PluginOverlays host={pluginHost} activations={activations} target={host.current}
        layerRef={setPluginLayer} heldGeometry={documentReady ? pluginGeometry.geometry() : null} /><Toaster position="bottom-right" toastOptions={{ closeButtonAriaLabel: t('common.close') }} /></>} dialogs={<>{propertyDialogs.element}<FindReplaceDialog isOpen={searchState.isOpen} replaceMode={searchState.replaceMode}
        initialSearchText={searchState.initialSearchText}
        onClose={(text, options) => { findRequest.current++; search.close(text, options); focus(); }} currentResult={searchState.result}
        onFind={(text, options) => { void search.find(text, options).catch((error) => reportRecoverableError(error)); return null; }}
        onFindNext={() => { search.host.searchNext(); return search.getSnapshot().result?.matches[search.getSnapshot().result!.currentIndex] ?? null; }}
        onFindPrevious={() => { search.host.searchPrevious(); return search.getSnapshot().result?.matches[search.getSnapshot().result!.currentIndex] ?? null; }}
        onReplace={(text) => search.replace(text).then(count => count > 0).catch((error) => { reportRecoverableError(error); return false; })}
        onReplaceAll={async (query, text, options) => { try { await search.find(query, options); return await search.replace(text, true); }
          catch (error) { reportRecoverableError(error instanceof Error ? error : new Error(String(error))); return 0; } }} /></>} fileInputs={<><input ref={fileIO.imageInput} type="file" accept="image/*" hidden data-testid="docx-image-input" onChange={fileIO.imageChange} /><input ref={fileIO.input} type="file" accept=".docx" hidden data-testid="docx-file-input" onChange={fileIO.change} /></>}
      loadingIndicator={opening && (!shellState.previewPainted || typingPaused) ? <>
        {!shellState.previewPainted && (loadingIndicator ?? <DefaultLoadingIndicator />)}
        {typingPaused && <div style={{ position: 'absolute', top: 64, left: 0, right: 0, display: 'flex', justifyContent: 'center' }}>
          <div role="status" aria-live="polite" data-testid="docx-typing-paused" style={{ padding: '8px 14px', borderRadius: 6, fontSize: 14,
            background: '#fff7e0', color: '#4a3500', border: '1px solid #e8c15a', boxShadow: '0 1px 3px #0002' }}>{t('errors.stillOpening')}</div>
        </div>}
      </> : null}
      scrollContainerProps={{ tabIndex: 0, onKeyDown: (event) => {
        if (opening && !effectiveReadOnly && !isDocumentInput(event.target) && typingKey(event)) {
          event.preventDefault();
          setTypingPaused(true);
          return;
        }
        if ((event.key !== 'PageUp' && event.key !== 'PageDown') || event.defaultPrevented ||
          event.ctrlKey || event.metaKey || event.altKey || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229 ||
          !(event.target instanceof HTMLTextAreaElement) || !event.target.classList.contains('paged-editor__input')) return;
        event.preventDefault();
        event.currentTarget.scrollTop += event.currentTarget.clientHeight * (event.key === 'PageDown' ? 0.9 : -0.9);
      } }}
      pagedArea={<div ref={attachHost} style={{ position: 'relative', paddingTop: 48, paddingBottom: 48, paddingRight: documentShift * 2 }} onMouseDown={(event) => {
        if (event.target === event.currentTarget) { event.preventDefault(); focus(); }
      }}>
      <TrackedChangesReview key={sourceKey} items={reviewItems} options={props.trackedChanges} collaboration={reviewCollaboration}
        pages={pages} rects={reviewRects} zoom={zoom} pageWidth={pageWidth} sidebarOpen={sidebarOpen}
        hostRef={host} scrollerRef={scroller} activeId={expandedSidebarItem} setActive={pressCard} select={selectReviewItem}
        readOnly={effectiveReadOnly} acceptAll={acceptAllReviewItems}>
      {floating && <WorkerCommentButton top={floating.y * zoom} left={floating.right * zoom + 24} onAdd={() => { void workerComments.beginAddComment(); }} />}
      {documentReady && sidebarItems.length > 0 && <UnifiedSidebar key={`${sourceKey}:${JSON.stringify(shellState.view?.identity)}`} items={sidebarItems} anchorPositions={anchorPositions} renderedDomContext={geometry?.dom ?? null}
        pageWidth={pageWidth} zoom={zoom} editorContainerRef={scroller} documentShift={documentShift} width={columnWidth} activeItemId={expandedSidebarItem} onExpandedItemChange={pressCard} />}
      </TrackedChangesReview>
      {documentReady && props.pluginOverlays && <div className="paged-editor__plugin-overlays" style={pluginOverlaysStyles}>{props.pluginOverlays}</div>}
      {shellState.status === 'ready' && <WorkerDocumentReader controller={controller} version={shellState.view?.version ?? 0} />}
      {previewJob && shellState.preview === previewJob.frame &&
        <WorkerDocumentPreview job={previewJob} zoom={zoom} onPresented={onPreviewPresented} />}
      <HyperlinkPopup data={hyperlinkPopup} readOnly={effectiveReadOnly} onClose={() => setHyperlinkPopup(null)}
        onNavigate={href => { window.open(href, '_blank', 'noopener,noreferrer'); }}
        onCopy={async href => {
          try { await navigator.clipboard.writeText(href); } catch {
            const textarea = document.createElement('textarea');
            textarea.value = href; textarea.style.position = 'fixed'; textarea.style.opacity = '0';
            document.body.appendChild(textarea); textarea.select(); document.execCommand('copy'); textarea.remove();
          }
        }}
        onEdit={(displayText, href) => { void propertyDialogs.applyPopupLink(displayText, href, hyperlinkPopup?.tooltip).then(applied => { if (applied) setHyperlinkPopup(null); }); }}
        onRemove={() => { void propertyDialogs.removeLinkAtCaret().then(applied => { if (applied) { setHyperlinkPopup(null); toast(t('editor.linkRemoved')); } }); }} />
      {shellState.status === 'failed' && shellState.error ? !shellState.recoveryFailed && isEngineLoadError(shellState.error)
        ? <EditorLoadError message={shellState.error.message} onReload={reloadPage} />
        : <ParseError message={shellState.error.message} recoveryFailed={shellState.recoveryFailed} /> : sessionOptions ? (
        <MirrorLinkRouteContext.Provider value={mirrorLinkRoute}><PeerlessPagedEditor sessionOptions={sessionOptions} zoom={zoom} fitToWidth={!!fitted} onReady={onReady} autoFocus={!effectiveReadOnly} inputRef={documentInput}
          overlay={workerCollaboration.overlay(displayWindow)}
          displayWindow={displayWindow} onDisplayWindowChange={showWindow} onClipboard={onClipboard} clipboardReady={clipboardReady} onPasteFragment={onPasteFragment} onPasteRefused={notifyPasteRefused}
          pasteOptions={props.pasteOptions !== false && (props.mode ?? shellState.mode) !== 'suggesting'} onReplacePasteFragment={onReplacePasteFragment} pasteRecorder={pasteRecorder} highlights={searchState.highlights} onNavigateCell={controller.navigateCell} onPartPoint={onPartPoint} onDragSelectionChange={dragSelection} pictures={pictureMoves} tables={tableResize}
          pageMirror={props.pageMirror} unbuiltPageMirror={props.unbuiltPageMirror} readPageTexts={readPageTexts} mirrorReadBlocked={mirrorReadBlocked} scrollToPage={navigation.scrollToPage} pageOverlays={<>
            {partChrome}<WorkerContentControls controller={controller} onError={reportRecoverableError} />
            {paragraphFlash && <div key={paragraphFlash.nonce} data-testid="canvas-paragraph-flash" aria-hidden
              style={{ position: 'absolute', inset: 0, zIndex: 8, pointerEvents: 'none' }}>
              {paragraphFlash.rects.map((rect, index) => <div key={index} className="docx-canvas-paragraph-flash" style={{
                position: 'absolute', left: rect.x, top: rect.y, width: rect.width, height: rect.height, pointerEvents: 'none',
                '--docx-paragraph-flash-color': paragraphFlash.color, '--docx-paragraph-flash-duration': `${paragraphFlash.durationMs}ms`,
              } as CSSProperties} />)}
            </div>}
          </>} /></MirrorLinkRouteContext.Provider>
      ) : hasSource ? null : placeholder ?? <DefaultPlaceholder />}
    </div>} />
    {props.autosave !== undefined && !props.collaboration && <AutosaveBridge props={props} controller={controller} document={sourceGeneration}
      ready={documentReady} readOnly={effectiveReadOnly} />}
  </DocxCommandProvider>;
});

function AutosaveBridge({ props, controller, document, ready, readOnly }: {
  props: DocxEditorProps; controller: ReturnType<typeof createPeerlessShellController>; document: object; ready: boolean; readOnly: boolean;
}) {
  useAutosave({
    autosave: props.autosave,
    blocked: readOnly || !props.onSave,
    onSaveState: props.onSaveState,
    save: async () => ready ? (await controller.autosave())?.byteLength ?? null : null,
    subscribe: (changed) => controller.ref.onDocumentChange((change) => changed(change.version)),
  }, document);
  return null;
}
