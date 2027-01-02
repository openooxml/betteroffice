import { createContext, Fragment, memo, useCallback, useContext, useEffect, useInsertionEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type PointerEvent, type ReactElement, type ReactNode, type RefObject } from 'react';
import { useDocumentLayoutEffect } from '../../../../../../shared/documentEffect';
import type { DocxEchoRect } from '@betteroffice/docx/worker';
import type { DocxCommandPageIdentity } from '@betteroffice/docx/worker';
import { displayPageNoteAnchorRevision, displayPageRevision, loadedRustDisplayListQueryEngine, loadRustDisplayListQueryEngine } from '@betteroffice/docx/layout/render';
import { findVerticalScrollParentOrRoot } from '@betteroffice/docx/utils/findVerticalScrollParent';
import { nextPageWindow } from '../CanvasPagesView';
import { viewportColumnBand } from '../internals/viewportBand';
import {
  usePeerlessEditSession,
  type PeerlessEditSessionBinding,
  type UsePeerlessEditSessionOptions,
} from '../hooks/usePeerlessEditSession';
import { PeerlessInput, type PeerlessInputProps, type PeerlessPasteRecorder } from './PeerlessInput';
import type { DocxClipboardFragment } from '@betteroffice/docx/yrs';
import type { PeerlessCompositionState } from './composition';
import { captureSelectionIntent } from './selection';
import { holdPointerExtension, isCollapsed, type PeerlessAdmissionResult } from './inputAdmission';
import { geometryMatchesDocument, type PeerlessFrameGeometry, type PeerlessProvisionalCaret, type PeerlessViewSnapshot, type PeerlessViewStore } from './viewStore';
import { clientPointToPage } from './pagePoint';
import { beginPictureDrag, floatingPictureAt, inlinePictureAt, movePictureDrag, pictureAt, pictureDropIntent, pictureInSelection, type PictureDrag } from './pictureDrag';
import { beginPictureResize, movePictureResize, pictureResizeIntent, type PictureResize, type PictureResizeHandle } from './pictureResize';
import { tableHandleAt, tableResizeHandles, tableResizeIntent, tableRowHandleAt, tableRowResizeHandles, tableRowResizeIntent, type TableResizeHandle, type TableRowHandle } from './tableResize';
import { clampToTable, tableAt, tableSelectAt, tableSelectFragments, tableSelectHead, type TableSelectTarget } from './tableSelect';
import type { PeerlessPropertyIntent } from './inputEvents';
import { CanvasPageMirror } from '../CanvasPageMirror';
import { createPageChromeHold, type PageChromeHold } from '../usePageChrome';
import { CanvasA11yLiveRegion } from '../CanvasA11yLiveRegion';
import { caretBar } from '../overlays/caretBar';
import { DEFAULT_BLINK_INTERVAL } from '../overlays/SelectionOverlay';
import { createPresentedPageQueries } from './presentedPageQueries';
import { peerlessCaretPaint } from './caretColor';
import { useTranslation } from '../../../i18n';
import { workerPageAtViewport } from './pageNavigation';
import { UnbuiltMirrorSection, useUnbuiltPageMirrors, type ReadPageTexts } from './UnbuiltPageMirrors';

type PageGeometry = PeerlessFrameGeometry['pages'][number];
const emptyPages: readonly PageGeometry[] = [];
const SCROLL_SETTLE_MS = 150;
const HIT_TEST_TYPING_IDLE_MS = 2000;
const HIT_TEST_LARGE_PAGE_PRIMITIVES = 2000;
const HIT_TEST_LARGE_PAGE_IDLE_MS = 12;
const TOUCH_TAP_SLOP_PX = 8;
const TOUCH_LONG_PRESS_MS = 500;
const TABLE_HANDLE_PX = 6;
const TABLE_DRAG_SLOP_PX = 3;
const tableHandleClass = { col: 'layout-table-resize-handle', right: 'layout-table-edge-handle-right' } as const;
const pictureHandles = [
  { handle: 'nw', x: 0, y: 0, cursor: 'nw-resize' },
  { handle: 'n', x: 0.5, y: 0, cursor: 'ns-resize' },
  { handle: 'ne', x: 1, y: 0, cursor: 'ne-resize' },
  { handle: 'e', x: 1, y: 0.5, cursor: 'ew-resize' },
  { handle: 'se', x: 1, y: 1, cursor: 'se-resize' },
  { handle: 's', x: 0.5, y: 1, cursor: 'ns-resize' },
  { handle: 'sw', x: 0, y: 1, cursor: 'sw-resize' },
  { handle: 'w', x: 0, y: 0.5, cursor: 'ew-resize' },
] as const;
type TableBorderDrag = { id: string; border: string; axis: 'x' | 'y'; min: number; max: number; intent(delta: number): PeerlessPropertyIntent | null };
const pageLayouts = new WeakMap<readonly PageGeometry[], { width: number; height: number }>();

function pageLayout(pages: readonly PageGeometry[]) {
  const cached = pageLayouts.get(pages);
  if (cached) return cached;
  const layout = pages.reduce((extent, { bounds }) => ({
    width: Math.max(extent.width, bounds.x + bounds.width), height: Math.max(extent.height, bounds.y + bounds.height),
  }), { width: 0, height: 0 });
  pageLayouts.set(pages, layout);
  return layout;
}

function textHitAtPoint(page: PageGeometry, x: number, y: number, cache: ReturnType<typeof createPresentedPageQueries>): { body: boolean; caret: DocxEchoRect | null } | null {
  const engine = loadedRustDisplayListQueryEngine();
  if (!engine || !page.displayPage || page.displayPage.unbuilt) return null;
  const queries = cache.get(page.displayPage);
  if (!queries) return null;
  try {
    const hit = queries.hitTestRegions(0, x, y);
    if (!hit) return null;
    if (hit.region !== 'body') return { body: false, caret: null };
    if (hit.pos === null) return null;
    const rect = queries.caretRect(hit.pos);
    return { body: true, caret: rect && rect.pageIndex === 0 && rect.height > 0
      ? { x: page.bounds.x + rect.x, y: page.bounds.y + rect.y, ...caretBar(rect, 1) } : null };
  } finally {}
}

function provisionalTextHitAtPoint(...at: Parameters<typeof textHitAtPoint>): { caret: DocxEchoRect | null } | null {
  const hit = textHitAtPoint(...at);
  return hit?.body ? hit : null;
}

/**
 * The unscaled layer page bitmaps sit in, with the zoom that maps column units to its CSS pixels.
 * Kept outside the zoomed pages host so the browser shows each bitmap pixel for pixel instead of
 * resampling it through the host's scale.
 */
const PageImagePlane = createContext<{ ref: RefObject<HTMLDivElement | null>; zoom: number; ratio: number } | null>(null);

const PeerlessPage = memo(function PeerlessPage({ geometry, canvasForPage, visible, noteAnchorRevision, hold, fullMirror }: {
  geometry: PageGeometry;
  canvasForPage(page: DocxCommandPageIdentity): HTMLCanvasElement | null;
  visible: boolean;
  revision: number;
  noteAnchorRevision: number;
  hold: PageChromeHold;
  fullMirror: boolean;
}): ReactElement {
  const plane = useContext(PageImagePlane);
  const { x, y, width, height } = geometry.bounds;
  useLayoutEffect(() => {
    const layer = plane?.ref.current;
    if (!visible || !plane || !layer) return;
    const canvas = canvasForPage(geometry.page);
    if (!canvas) return;
    canvas.dataset.pageIndex = String(geometry.page.pageIndex);
    canvas.dataset.pageId = geometry.page.pageId;
    // page boxes are multiples of 1 / rasterScale, so the corner lands on whole device pixels; rounding
    // drops the float error a product like (715 / 0.9) * 0.9 leaves
    const { zoom, ratio } = plane;
    const device = (length: number) => Math.round(length * zoom * ratio);
    Object.assign(canvas.style, {
      display: 'block', position: 'absolute', left: `${device(x) / ratio}px`, top: `${device(y) / ratio}px`, background: 'white', contentVisibility: 'auto',
      // an app's `canvas { max-width: 100% }` would measure against the empty layer
      maxWidth: 'none', maxHeight: 'none',
    });
    const box = { width: device(width), height: device(height) };
    // a bitmap drawn for this page box shows pixel for pixel, sized from the bitmap itself, so a page
    // length times an uneven zoom landing a hair off it can't resample it; a bitmap still drawn for
    // another zoom is stretched to the box until its replacement arrives, so text stays under the caret
    // and selection. A new bitmap resizes the canvas without a render, hence the observer
    const size = () => {
      const drawn = Math.abs(canvas.width - box.width) <= 1 && Math.abs(canvas.height - box.height) <= 1;
      canvas.style.width = `${(drawn ? canvas.width : box.width) / ratio}px`;
      canvas.style.height = `${(drawn ? canvas.height : box.height) / ratio}px`;
    };
    size();
    const resized = typeof MutationObserver === 'function' ? new MutationObserver(size) : null;
    resized?.observe(canvas, { attributes: true, attributeFilter: ['width', 'height'] });
    layer.appendChild(canvas);
    return () => {
      resized?.disconnect();
      canvas.remove();
    };
  }, [canvasForPage, geometry.page.pageId, geometry.page.pageIndex, visible, plane, x, y, width, height]);
  return <div
    data-page-id={geometry.page.pageId}
    data-page-index={geometry.page.pageIndex}
    className="paged-editor__page canvas-page"
    style={{ position: 'absolute', left: geometry.bounds.x, top: geometry.bounds.y, width: geometry.bounds.width, height: geometry.bounds.height, background: visible ? undefined : 'white', touchAction: 'manipulation', cursor: 'text',
      contentVisibility: 'auto', containIntrinsicSize: `${geometry.bounds.width}px ${geometry.bounds.height}px` }}
  >{geometry.displayPage && <CanvasPageMirror page={geometry.displayPage} active={visible && fullMirror} visible={visible}
    noteAnchorRevision={noteAnchorRevision} hold={hold} />}</div>;
}, (previous, next) => previous.canvasForPage === next.canvasForPage &&
  previous.visible === next.visible && previous.hold === next.hold && previous.fullMirror === next.fullMirror &&
  previous.geometry.displayPage === next.geometry.displayPage &&
  previous.revision === next.revision && previous.noteAnchorRevision === next.noteAnchorRevision &&
  previous.geometry.page.pageId === next.geometry.page.pageId &&
  previous.geometry.page.pageIndex === next.geometry.page.pageIndex &&
  previous.geometry.bounds.x === next.geometry.bounds.x && previous.geometry.bounds.y === next.geometry.bounds.y &&
  previous.geometry.bounds.width === next.geometry.bounds.width && previous.geometry.bounds.height === next.geometry.bounds.height);

const PeerlessPages = memo(function PeerlessPages({ pages, visiblePages, canvasForPage, hold, textMirror, unbuiltMirrors }: {
  pages: readonly PageGeometry[];
  canvasForPage(page: DocxCommandPageIdentity): HTMLCanvasElement | null;
  visiblePages: readonly PageGeometry[];
  hold: PageChromeHold;
  textMirror: boolean;
  unbuiltMirrors?: ReturnType<typeof useUnbuiltPageMirrors>;
}) {
  const { t } = useTranslation();
  const visible = new Set(visiblePages.map(({ page }) => page.pageId));
  const pageNode = (page: PageGeometry) => <PeerlessPage key={page.page.pageId}
    geometry={page} visible={visible.has(page.page.pageId)} hold={hold} fullMirror={!textMirror} canvasForPage={canvasForPage}
    revision={page.displayPage ? displayPageRevision(page.displayPage) : 0}
    noteAnchorRevision={page.displayPage ? displayPageNoteAnchorRevision(page.displayPage) : 0} />;
  if (unbuiltMirrors) {
    const sections = new Map(unbuiltMirrors.snapshot.sections.map((section) => [section.pageIndex, section.value]));
    return <>{pages.map((page) => {
      const index = page.page.pageIndex;
      const range = unbuiltMirrors.snapshot.ranges.find(({ from }) => from === index + 1);
      const section = sections.get(index);
      if (page.displayPage?.unbuilt && !visible.has(page.page.pageId)) return <Fragment key={page.page.pageId}>
        {range && <section data-docx-unbuilt-range={`${range.from}-${range.to}`} data-docx-unbuilt-pending={range.pending ? '' : undefined}
          style={{ position: 'absolute', left: page.bounds.x, top: page.bounds.y, width: page.bounds.width, height: page.bounds.height, opacity: 0, pointerEvents: 'none' }}>
          {t('a11y.unbuiltPagesNotMirrored', { from: range.from, to: range.to })}<button type="button" tabIndex={-1}
            onClick={() => unbuiltMirrors.navigate(range.from)}>{t('a11y.goToPage', { number: range.from })}</button>
        </section>}
        {section && <UnbuiltMirrorSection page={page} value={section} remember={unbuiltMirrors.remember} />}
      </Fragment>;
      return visible.has(page.page.pageId) || page.displayPage ? pageNode(page) : null;
    })}</>;
  }
  return <>{pages.filter((page) => visible.has(page.page.pageId) || page.displayPage?.unbuilt === false ||
    (page.displayPage && !page.displayPage.unbuilt)).map((page) => <PeerlessPage key={page.page.pageId}
      geometry={page} visible={visible.has(page.page.pageId)} hold={hold} fullMirror={!textMirror} canvasForPage={canvasForPage}
      revision={page.displayPage ? displayPageRevision(page.displayPage) : 0}
      noteAnchorRevision={page.displayPage ? displayPageNoteAnchorRevision(page.displayPage) : 0} />)}</>;
});

function PeerlessCaret({ caret, input, pages }: { caret: DocxEchoRect; input: RefObject<HTMLTextAreaElement | null>; pages: readonly PageGeometry[] }): ReactElement {
  const [focused, setFocused] = useState(false);
  const [lit, setLit] = useState(true);
  useLayoutEffect(() => {
    const element = input.current;
    if (!element) return;
    const focus = () => setFocused(true);
    const blur = () => setFocused(false);
    setFocused(document.activeElement === element);
    element.addEventListener('focus', focus);
    element.addEventListener('blur', blur);
    return () => {
      element.removeEventListener('focus', focus);
      element.removeEventListener('blur', blur);
    };
  }, [input]);
  useLayoutEffect(() => {
    setLit(true);
    if (!focused) return;
    const blink = setInterval(() => setLit((shown) => !shown), DEFAULT_BLINK_INTERVAL);
    return () => clearInterval(blink);
  }, [focused, caret.x, caret.y]);
  const { color, halo } = useMemo(() => {
    const page = pages.find(({ bounds }) => caret.x >= bounds.x && caret.x <= bounds.x + bounds.width &&
      caret.y >= bounds.y && caret.y <= bounds.y + bounds.height);
    return peerlessCaretPaint(page?.displayPage, page ? { ...caret, x: caret.x - page.bounds.x, y: caret.y - page.bounds.y } : caret);
  }, [pages, caret]);
  return <div aria-hidden data-docx-caret style={{ position: 'absolute', left: 0, top: 0, transform: `translate(${caret.x}px, ${caret.y}px)`, willChange: 'transform', width: Math.max(1, caret.width), height: caret.height, background: color, boxShadow: halo ? `0 0 0 1px ${halo}` : undefined, opacity: focused && lit ? 1 : 0, pointerEvents: 'none' }} />;
}

/** The engine gives a caret for the body only. In a header, footer or note it stands at the focus; a header or footer shows it on the opened page. */
function partCaret({ workerSelection: selection, geometry, editState }: PeerlessViewSnapshot, pages: readonly PageGeometry[]): DocxEchoRect | null {
  const focus = geometry?.selectionFocus;
  if (!focus || geometry.selectionRects.length || !selection || !isCollapsed(selection) || /^body(?::|$)/u.test(selection.focus.story)) return null;
  const page = clientPointToPage(focus.x, focus.y, { left: 0, top: 0 }, 1, pages)?.page.page.pageIndex;
  return selection.focus.story.startsWith('hf:') && editState?.activePart?.page !== page ? null : focus;
}

function useShownProvisionalCaret(viewStore: PeerlessViewStore): PeerlessProvisionalCaret | null {
  const subscribe = useCallback((listener: () => void) => viewStore.subscribeProvisionalCaret?.(listener) ?? (() => {}), [viewStore]);
  const get = useCallback(() => viewStore.getProvisionalCaret?.() ?? null, [viewStore]);
  return useSyncExternalStore(subscribe, get, get);
}

function PeerlessSelectionLayer({ viewStore, rects, visible }: {
  viewStore: PeerlessViewStore;
  rects: readonly DocxEchoRect[] | undefined;
  visible: boolean;
}): ReactElement | null {
  const provisional = useShownProvisionalCaret(viewStore);
  if (!visible || provisional || !rects) return null;
  return <>{rects.map((rect, index) => <div key={index} aria-hidden style={{ position: 'absolute', left: rect.x, top: rect.y, width: rect.width, height: rect.height, background: 'rgba(59, 130, 246, 0.25)', pointerEvents: 'none' }} />)}</>;
}

/**
 * The caret. While an input method composes, the engine draws the composed text and the caret follows it, from the
 * first frame that shows the composition; before that the caret it would show can predate the composition's target.
 */
function PeerlessCaretLayer({ viewStore, geometryCaret, matches, composition, coversThroughSeq, multiCell, input, pages }: {
  viewStore: PeerlessViewStore;
  pages: readonly PageGeometry[];
  geometryCaret: DocxEchoRect | null;
  matches: boolean;
  composition: PeerlessCompositionState | null;
  coversThroughSeq: number | undefined;
  multiCell: boolean;
  input: RefObject<HTMLTextAreaElement | null>;
}): ReactElement | null {
  const provisional = useShownProvisionalCaret(viewStore);
  const typed = composition?.phase === 'active' ? composition.typed?.seq ?? Infinity : undefined;
  if (typed !== undefined && !(coversThroughSeq !== undefined && coversThroughSeq >= typed)) return null;
  const caret = provisional?.rect ?? (matches ? geometryCaret : null);
  if (!caret || (!provisional && multiCell)) return null;
  return <PeerlessCaret caret={caret} input={input} pages={pages} />;
}

function PeerlessReady({ binding, canvasForPage, zoom, fitToWidth, autoFocus, inputRef, onRecoverableText, displayWindow, onDisplayWindowChange, onClipboard, clipboardReady, onPasteFragment, onPasteRefused, pasteOptions, onReplacePasteFragment, pasteRecorder, highlights, onNavigateCell, onPartPoint, onDragSelectionChange, pageOverlays, pageMirror, unbuiltPageMirror, readPageTexts, mirrorReadBlocked, scrollToPage, overlay, pictures, tables, queryEngineReady }: {
  binding: PeerlessEditSessionBinding;
  canvasForPage(page: DocxCommandPageIdentity): HTMLCanvasElement | null;
  zoom: number;
  fitToWidth?: boolean;
  autoFocus?: boolean;
  inputRef?: RefObject<HTMLTextAreaElement | null>;
  onRecoverableText(text: string): void;
  displayWindow: readonly [number, number];
  onDisplayWindowChange(start: number, end: number): void;
  onClipboard?: PeerlessInputProps['onClipboard'];
  clipboardReady?: PeerlessInputProps['clipboardReady'];
  onPasteFragment?: PeerlessInputProps['onPasteFragment'];
  onPasteRefused?: PeerlessInputProps['onPasteRefused'];
  pasteOptions?: boolean;
  onReplacePasteFragment?(fragment: DocxClipboardFragment, selection: import('@betteroffice/docx/yrs').DocxCommandSelection, variant?: 'plain' | 'merge'): PeerlessAdmissionResult | false;
  pasteRecorder?: RefObject<PeerlessPasteRecorder | null>;
  highlights?: readonly (DocxEchoRect & { current: boolean })[];
  onNavigateCell?(direction: 'forward' | 'backward'): void;
  onPartPoint?(point: { page: PageGeometry; x: number; y: number; clickCount: number; intent: import('@betteroffice/docx/yrs').DocxSelectionPointIntent }): boolean | { bodyY: number };
  /** A pointer drag selection starts or ends. */
  onDragSelectionChange?(active: boolean): void;
  pageOverlays?: ReactNode;
  pageMirror?: 'full' | 'text';
  unbuiltPageMirror?: 'text' | 'off';
  readPageTexts?: ReadPageTexts;
  mirrorReadBlocked?: () => boolean;
  scrollToPage?: (number: number) => void;
  overlay?: ReactNode;
  pictures?: PeerlessPictureMoves;
  tables?: PeerlessTableResize;
  queryEngineReady: boolean;
}): ReactElement {
  const snapshot = useSyncExternalStore(binding.viewStore.subscribe, binding.viewStore.getSnapshot, binding.viewStore.getServerSnapshot);
  const pageQueries = useMemo(createPresentedPageQueries, []);
  useEffect(() => () => pageQueries.dispose(), [pageQueries]);
  const notify = useRef<(() => void) | null>(null);
  const getSelectionContext = useCallback(() => binding.viewStore.getSnapshot().editState?.toolbar, [binding]);
  useLayoutEffect(() => { notify.current?.(); }, [snapshot.editState]);
  const [composition, setComposition] = useState<PeerlessCompositionState | null>(null);
  const onCompositionChange = useCallback((state: PeerlessCompositionState | null) => {
    setComposition((current) => state && current && state.id !== current.id && state.phase !== 'active' ? current : state);
  }, []);
  const ownInput = useRef<HTMLTextAreaElement>(null);
  const input = inputRef ?? ownInput;
  const click = useRef<{ time: number; x: number; y: number; pageId: string; count: number; press: number; opening?: boolean } | null>(null);
  const touchPointer = useRef<{ pointerId: number; x: number; y: number } | null>(null);
  const touchLongPress = useRef<ReturnType<typeof setTimeout> | null>(null);
  const touchSelection = useRef<HTMLDivElement | null>(null);
  const cancelTouchPress = useCallback(() => {
    touchPointer.current = null;
    if (touchLongPress.current !== null) clearTimeout(touchLongPress.current);
    touchLongPress.current = null;
  }, []);
  const presses = useRef(0);
  const geometry = snapshot.geometry;
  const pages = geometry?.pages ?? emptyPages;
  const layout = useMemo(() => pageLayout(pages), [pages]);
  const width = Math.max(layout.width, geometry?.documentWidth ?? 0);
  const { height } = layout;
  const layoutZoom = fitToWidth ? zoom : undefined;
  const column = useRef<HTMLDivElement>(null);
  const pageImages = useRef<HTMLDivElement>(null);
  // the device pixel ratio the bitmaps are drawn for; a new one (the window moved to another screen)
  // re-places every page
  const pixelRatio = geometry?.rasterScale && zoom > 0 ? geometry.rasterScale / zoom : 1;
  const plane = useMemo(() => ({ ref: pageImages, zoom, ratio: pixelRatio }), [zoom, pixelRatio]);
  const [mirrorCurrentPage, setMirrorCurrentPage] = useState(0);
  const mirrorNavigate = useCallback((number: number) => {
    setMirrorCurrentPage(number - 1);
    scrollToPage?.(number);
  }, [scrollToPage]);
  const { t } = useTranslation();
  const measuredWindow = useRef<{ start: number; end: number } | null>(null);
  const chromeHold = useMemo(createPageChromeHold, []);
  const pauseWarm = useRef<(() => void) | null>(null);
  const scrollSettle = useRef<ReturnType<typeof setTimeout> | null>(null);
  useEffect(() => () => {
    if (scrollSettle.current !== null) clearTimeout(scrollSettle.current);
    scrollSettle.current = null;
  }, []);
  useLayoutEffect(() => {
    const host = column.current?.querySelector<HTMLDivElement>('[data-docx-pages-host]');
    if (!host) return;
    const view = host.ownerDocument.defaultView ?? window;
    let applied = { x: 0, y: 0 };
    let frame: number | null = null;
    const images = pageImages.current;
    // the image layer takes the host's whole-pixel correction in its layout position: a sub-pixel
    // translate on the layer is placed differently by browsers and resamples the bitmaps. Written only
    // on change: a style write can trigger the observers that schedule this pass
    const placeImages = () => {
      if (!images) return;
      const left = `${applied.x}px`;
      const top = `${applied.y}px`;
      if (images.style.left !== left) images.style.left = left;
      if (images.style.top !== top) images.style.top = top;
    };
    const align = () => {
      frame = null;
      placeImages();
      const ratio = view.devicePixelRatio || 1;
      const rect = host.getBoundingClientRect();
      const x = (rect.left - applied.x) * ratio;
      const y = (rect.top - applied.y) * ratio;
      const next = { x: (Math.round(x) - x) / ratio, y: (Math.round(y) - y) / ratio };
      if (Math.abs(next.x - applied.x) < 1e-4 && Math.abs(next.y - applied.y) < 1e-4) return;
      applied = next;
      const scale = layoutZoom ?? 1;
      host.style.translate = next.x || next.y ? `${next.x / scale}px ${next.y / scale}px` : '';
      placeImages();
    };
    const schedule = () => { if (frame === null) frame = view.requestAnimationFrame(align); };
    align();
    const observer = typeof view.ResizeObserver === 'function' ? new view.ResizeObserver(schedule) : null;
    for (const element of [column.current, column.current?.parentElement]) if (element) observer?.observe(element);
    view.addEventListener('resize', schedule);
    view.addEventListener('scroll', schedule, { capture: true, passive: true });
    return () => {
      if (frame !== null) view.cancelAnimationFrame(frame);
      observer?.disconnect();
      view.removeEventListener('resize', schedule);
      view.removeEventListener('scroll', schedule, { capture: true });
      host.style.translate = '';
    };
  }, [zoom, layoutZoom, width, height]);
  useLayoutEffect(() => {
    const host = column.current?.querySelector<HTMLDivElement>('[data-docx-pages-host]');
    if (!host) return;
    const owner = host.ownerDocument;
    const press = () => { presses.current += 1; cancelTouchPress(); };
    const move = (event: TouchEvent) => { if (touchSelection.current) event.preventDefault(); };
    owner.addEventListener('pointerdown', press, true);
    host.addEventListener('touchmove', move, { passive: false });
    return () => {
      cancelTouchPress();
      owner.removeEventListener('pointerdown', press, true);
      host.removeEventListener('touchmove', move);
    };
  }, [cancelTouchPress]);
  useLayoutEffect(() => {
    const host = column.current;
    if (!host || !pages.length) return;
    const scrollParent = findVerticalScrollParentOrRoot(host);
    const root = scrollParent === document.scrollingElement || scrollParent === document.documentElement;
    const target = root ? window : scrollParent;
    let raf: number | null = null;
    const measure = () => {
      raf = null;
      const band = viewportColumnBand(root ? null : scrollParent, host);
      if (unbuiltPageMirror === 'text') setMirrorCurrentPage(workerPageAtViewport(pages, band.top - band.columnTop, band.height, zoom) - 1);
      let next: { start: number; end: number };
      if (pages.length <= 12) next = { start: 0, end: pages.length - 1 };
      else {
        const top = (band.top - band.columnTop) / zoom;
        const bottom = top + band.height / zoom;
        let first = pages.length - 1;
        for (let index = 0; index < pages.length; index += 1) {
          const bounds = pages[index]!.bounds;
          if (bounds.y + bounds.height >= top) { first = index; break; }
        }
        let last = first;
        for (let index = pages.length - 1; index >= first; index -= 1) {
          if (pages[index]!.bounds.y <= bottom) { last = index; break; }
        }
        next = nextPageWindow(measuredWindow.current, first, last, pages.length);
      }
      measuredWindow.current = next;
      onDisplayWindowChange(pages[next.start]!.page.pageIndex, pages[next.end]!.page.pageIndex + 1);
    };
    const schedule = () => { if (raf === null) raf = requestAnimationFrame(measure); };
    const scroll = () => {
      schedule();
      chromeHold.set(true);
      pauseWarm.current?.();
      if (scrollSettle.current !== null) clearTimeout(scrollSettle.current);
      scrollSettle.current = setTimeout(() => {
        scrollSettle.current = null;
        chromeHold.set(false);
      }, SCROLL_SETTLE_MS);
    };
    // Later changes measure in a frame: a window set while committing chains synchronous renders during a scroll.
    if (measuredWindow.current) schedule(); else measure();
    target.addEventListener('scroll', scroll, { passive: true });
    window.addEventListener('resize', schedule);
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(schedule);
    observer?.observe(host);
    if (!root) observer?.observe(scrollParent);
    return () => {
      if (raf !== null) cancelAnimationFrame(raf);
      target.removeEventListener('scroll', scroll);
      window.removeEventListener('resize', schedule);
      observer?.disconnect();
    };
  }, [pages, zoom, onDisplayWindowChange, chromeHold, unbuiltPageMirror]);
  useLayoutEffect(() => {
    if (geometry && displayWindow[1] > displayWindow[0]) binding.setDisplayWindow?.(displayWindow[0], displayWindow[1]);
  }, [binding, displayWindow[0], displayWindow[1], geometry?.identity.incarnation, geometry?.identity.epoch]);
  const caretPage = geometry?.caret ? clientPointToPage(geometry.caret.x, geometry.caret.y, { left: 0, top: 0 }, 1, pages)?.page.page.pageId : undefined;
  const visiblePages = useMemo(() => pages.filter(({ page }) => page.pageId === caretPage ||
    (page.pageIndex >= displayWindow[0] && page.pageIndex < displayWindow[1])), [pages, caretPage, displayWindow]);
  const unbuiltMirrors = useUnbuiltPageMirrors({ binding, geometry, center: mirrorCurrentPage,
    enabled: unbuiltPageMirror === 'text', read: readPageTexts, blocked: mirrorReadBlocked,
    navigate: mirrorNavigate, column, t, mountedPages: visiblePages, fullMirror: pageMirror !== 'text' });
  const warmed = useRef(new WeakSet<NonNullable<ReturnType<typeof pageQueries.get>>>());
  const lastInput = useRef(Number.NEGATIVE_INFINITY);
  const lastDocumentChange = useRef(Number.NEGATIVE_INFINITY);
  const documentState = useRef({ layoutRevision: geometry?.layoutRevision, documentVersion: geometry?.documentVersion });
  useLayoutEffect(() => {
    const before = documentState.current;
    if ((before.layoutRevision !== undefined && before.layoutRevision !== geometry?.layoutRevision) ||
      (before.documentVersion !== undefined && before.documentVersion !== geometry?.documentVersion)) lastDocumentChange.current = performance.now();
    documentState.current = { layoutRevision: geometry?.layoutRevision, documentVersion: geometry?.documentVersion };
  }, [geometry?.layoutRevision, geometry?.documentVersion]);
  useEffect(() => {
    const input = () => { lastInput.current = performance.now(); };
    for (const type of ['keydown', 'beforeinput', 'compositionupdate']) document.addEventListener(type, input, true);
    return () => { for (const type of ['keydown', 'beforeinput', 'compositionupdate']) document.removeEventListener(type, input, true); };
  }, []);
  useEffect(() => {
    const presented = visiblePages.flatMap(({ displayPage }) => displayPage && !displayPage.unbuilt ? [displayPage] : []);
    pageQueries.retain(presented);
    let index = 0;
    let active = true;
    let cancel: (() => void) | null = null;
    let due: number | null = null;
    const editor = column.current?.closest('[data-docx-worker-editor]');
    const typingDelay = () => input.current === document.activeElement || editor?.contains(document.activeElement)
      ? Math.max(0, lastDocumentChange.current + HIT_TEST_TYPING_IDLE_MS - performance.now()) : 0;
    const warm = (deadline?: IdleDeadline) => {
      cancel = null;
      if (!active) return;
      if (chromeHold.held) { schedule(); return; }
      if (typingDelay() > 0) { due = null; schedule(); return; }
      const quiet = performance.now() - lastInput.current;
      if (quiet < 500) {
        due = null;
        const id = setTimeout(() => { cancel = null; schedule(); }, 500 - quiet);
        cancel = () => clearTimeout(id);
        return;
      }
      const overdue = !!deadline && (deadline.didTimeout || (due !== null && performance.now() >= due));
      while (index < presented.length) {
        const page = presented[index]!;
        const budget = page.primitives.length > HIT_TEST_LARGE_PAGE_PRIMITIVES ? HIT_TEST_LARGE_PAGE_IDLE_MS : 4;
        if (deadline && !overdue && deadline.timeRemaining() < budget) break;
        const queries = pageQueries.get(page);
        if (queries && !warmed.current.has(queries)) {
          if (deadline && !overdue && deadline.timeRemaining() < budget) break;
          queries.hitTestRegions(0, 0, 0);
          warmed.current.add(queries);
          index++;
          due = null;
          break;
        } else index++;
      }
      schedule();
    };
    const schedule = () => {
      if (cancel || !active || index >= presented.length || !queryEngineReady) return;
      const delay = typingDelay();
      if (chromeHold.held) {
        cancel = chromeHold.whenReleased(() => { cancel = null; schedule(); });
      } else if (delay > 0) {
        due = null;
        const id = setTimeout(() => { cancel = null; schedule(); }, delay);
        cancel = () => clearTimeout(id);
      } else if (typeof requestIdleCallback === 'function') {
        due ??= performance.now() + 1000;
        const id = requestIdleCallback(warm, { timeout: Math.max(1, due - performance.now()) });
        cancel = () => cancelIdleCallback(id);
      } else {
        const id = setTimeout(warm, 32);
        cancel = () => clearTimeout(id);
      }
    };
    const pause = () => { cancel?.(); cancel = null; due = null; schedule(); };
    const focus = () => { queueMicrotask(() => { if (active) pause(); }); };
    editor?.addEventListener('focusin', focus);
    editor?.addEventListener('focusout', focus);
    pauseWarm.current = pause;
    schedule();
    return () => {
      active = false;
      cancel?.();
      editor?.removeEventListener('focusin', focus);
      editor?.removeEventListener('focusout', focus);
      if (pauseWarm.current === pause) pauseWarm.current = null;
    };
  }, [pageQueries, visiblePages, geometry?.layoutRevision, queryEngineReady, chromeHold]);
  const dragPointer = useRef<number | null>(null);
  const picture = useRef<{ pointerId: number; host: HTMLDivElement; start: { x: number; y: number }; drag: PictureDrag } | null>(null);
  const [pictureDragging, setPictureDragging] = useState(false);
  const [picturePreview, setPicturePreview] = useState<{ x: number; y: number; width: number; height: number } | null>(null);
  const [selectingPicture, setSelectingPicture] = useState(0);
  const [pictureDropCaret, setPictureDropCaret] = useState<DocxEchoRect | null>(null);
  const canEditPictures = pictures?.canMove() ?? false;
  // Handles follow the worker selection, so a picture selected by click or keyboard shows them and any other selection hides them.
  const selected = geometry && canEditPictures ? pictureInSelection(geometry) : null;
  const canResizePicture = selected != null && (selected.rotation ?? 0) % 360 === 0;
  const selectedPage = selected && pages.find(page => page.page.pageIndex === selected.pageIndex);
  const resize = useRef<{ pointerId: number; host: HTMLDivElement; pageHost: HTMLDivElement; gesture: PictureResize } | null>(null);
  const [resizePreview, setResizePreview] = useState<PictureResize | null>(null);
  const endResize = () => {
    const active = resize.current;
    resize.current = null;
    setResizePreview(null);
    if (active?.host.hasPointerCapture(active.pointerId)) active.host.releasePointerCapture(active.pointerId);
  };
  useLayoutEffect(() => {
    const active = resize.current?.gesture;
    if (active && (!selected || active.target.version !== selected.version || active.target.pageIndex !== selected.pageIndex ||
      active.target.rect.x !== selected.rect.x || active.target.rect.y !== selected.rect.y ||
      active.target.rect.width !== selected.rect.width || active.target.rect.height !== selected.rect.height)) endResize();
  }, [geometry, canEditPictures]);
  const armPicture = (event: PointerEvent<HTMLDivElement>) => {
    picture.current = null;
    const current = binding.viewStore.getSnapshot().geometry;
    // Touch and modified presses (Shift extends a selection) keep the ordinary selection path.
    if (!current || !pictures?.canMove() || event.pointerType === 'touch' || event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return false;
    const bounds = event.currentTarget.getBoundingClientRect();
    const scale = bounds.width / width;
    const point = clientPointToPage(event.clientX, event.clientY, bounds, scale, current.pages);
    const hit = point && pictureAt(current, point.page.page.pageIndex, point.x, point.y);
    if (!hit || !point) return false;
    // The press first places the caret as any press does, so an earlier selection never survives it, even when the worker
    // refuses the picture selection below as stale. The worker then selects the body picture its handle names.
    if (!onPoint(event, false)) return true;
    if (current.objects?.objects.find(object => object.handle === hit.handle)?.story === 'body') {
      const selecting = binding.commands.submit({ kind: 'select', payload: { object: { handle: hit.handle, expectVersion: hit.version } } }, { source: 'selection', fence: true });
      if (selecting.status === 'submitted') {
        const settle = () => setSelectingPicture(count => count - 1);
        setSelectingPicture(count => count + 1);
        void selecting.ticket.presented.then(settle, settle);
      }
    }
    const target = floatingPictureAt(current, point.page.page.pageIndex, point.x, point.y) ??
      (pictures.canMoveInline() ? inlinePictureAt(current, point.page.page.pageIndex, point.x, point.y) : null);
    if (target) picture.current = { pointerId: event.pointerId, host: event.currentTarget, start: { x: point.x, y: point.y }, drag: beginPictureDrag(target, event.clientX, event.clientY) };
    return true;
  };
  const picturePoint = (host: HTMLDivElement, pageIndex: number, clientX: number, clientY: number) => {
    const page = binding.viewStore.getSnapshot().geometry?.pages.find(page => page.page.pageIndex === pageIndex);
    const bounds = host.getBoundingClientRect();
    const scale = bounds.width / width;
    if (!page || !Number.isFinite(scale) || scale <= 0) return null;
    return { x: (clientX - bounds.left) / scale - page.bounds.x, y: (clientY - bounds.top) / scale - page.bounds.y, scale };
  };
  const movePicture = (pressed: NonNullable<typeof picture.current>, clientX: number, clientY: number): PictureDrag | null => {
    const point = picturePoint(pressed.host, pressed.drag.target.pageIndex, clientX, clientY);
    return point ? { ...movePictureDrag(pressed.drag, clientX, clientY, point.scale), dx: point.x - pressed.start.x, dy: point.y - pressed.start.y } : null;
  };
  const inlineDropAtPoint = (host: HTMLDivElement, clientX: number, clientY: number) => {
    const current = binding.viewStore.getSnapshot().geometry;
    if (!current) return null;
    const bounds = host.getBoundingClientRect();
    const point = clientPointToPage(clientX, clientY, bounds, bounds.width / width, current.pages);
    if (!point) return null;
    const hit = provisionalTextHitAtPoint(point.page, point.x, point.y, pageQueries);
    if (!hit) return null;
    const intent = captureSelectionIntent({ kind: 'point', point: {
      page: point.page.page, x: point.x, y: point.y,
      frameEpoch: current.frameEpoch, layoutRevision: current.layoutRevision, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false },
    } }, current);
    return intent.kind === 'selectPoint' ? { caret: hit.caret, drop: intent.payload } : null;
  };
  const resizePicture = (active: NonNullable<typeof resize.current>, clientX: number, clientY: number, shift: boolean): PictureResize | null => {
    const point = picturePoint(active.pageHost, active.gesture.target.pageIndex, clientX, clientY);
    return point ? movePictureResize(active.gesture, point.x, point.y, 1, shift) : null;
  };
  const endPicture = () => {
    picture.current = null;
    setPictureDragging(false);
    setPicturePreview(null);
    setPictureDropCaret(null);
  };
  const previewingPicture = pictureDragging || picturePreview !== null || pictureDropCaret !== null;
  const selectedHandle = selected?.handle ?? null;
  useEffect(() => {
    if (!selectedHandle && !previewingPicture && !selectingPicture) return;
    const cancel = (event: KeyboardEvent) => {
      const active = picture.current;
      // With no gesture running, only Escape typed in the editor leaves the picture; menus and dialogs keep theirs.
      if (event.key !== 'Escape' || (!active && !resize.current && event.target !== input.current)) return;
      event.preventDefault();
      event.stopPropagation();
      if (resize.current) { endResize(); return; }
      if (!active) {
        // Escape leaves the picture: the selection collapses to its end, after the picture.
        binding.commands.submit({ kind: 'navigate', payload: { unit: 'character', direction: 'forward', extend: false } }, { source: 'selection', fence: true });
        return;
      }
      endPicture();
      dragPointer.current = null;
      if (active.host.hasPointerCapture(active.pointerId)) active.host.releasePointerCapture(active.pointerId);
    };
    document.addEventListener('keydown', cancel, true);
    return () => document.removeEventListener('keydown', cancel, true);
  }, [selectedHandle, previewingPicture, selectingPicture]);
  const startResize = (event: PointerEvent<HTMLDivElement>, handle: PictureResizeHandle) => {
    event.stopPropagation();
    event.preventDefault();
    if (event.button !== 0 || event.isPrimary === false || resize.current || picture.current || !selected || !canResizePicture || !pictures?.canMove()) return;
    const pageHost = event.currentTarget.closest<HTMLDivElement>('[data-docx-pages-host]');
    const point = pageHost && picturePoint(pageHost, selected.pageIndex, event.clientX, event.clientY);
    if (!pageHost || !point) return;
    const gesture = beginPictureResize(selected, handle, point.x, point.y);
    resize.current = { pointerId: event.pointerId, host: event.currentTarget, pageHost, gesture };
    setResizePreview(gesture);
    event.currentTarget.setPointerCapture(event.pointerId);
    input.current?.focus({ preventScroll: true });
  };
  const canResizeTables = tables?.canResize() ?? false;
  const tablePageIndices = useMemo(() => new Set(visiblePages.map(({ page }) => page.pageIndex)), [visiblePages]);
  const tableHandles = useMemo(() => canResizeTables ? tableResizeHandles(geometry, tablePageIndices) : [],
    [canResizeTables, geometry, tablePageIndices]);
  const tableRowHandles = useMemo(() => canResizeTables ? tableRowResizeHandles(geometry, tablePageIndices) : [],
    [canResizeTables, geometry, tablePageIndices]);
  const tableSelects = useMemo(() => tableSelectFragments(geometry, tablePageIndices), [geometry, tablePageIndices]);
  const tableSelect = useRef<{ from: TableSelectTarget; head: string; began: { pageIndex: number; x: number; y: number } } | null>(null);
  const pressedTable = useRef<{ table: string; pageIndex: number; x: number; y: number } | null>(null);
  const [tableSelectHover, setTableSelectHover] = useState<TableSelectTarget['target'] | null>(null);
  const tableDrag = useRef<(TableBorderDrag & { pointerId: number; start: number; scale: number; moved: boolean }) | null>(null);
  const [tableDragPreview, setTableDragPreview] = useState<{ border: string; axis: 'x' | 'y'; delta: number } | null>(null);
  const [tableHover, setTableHover] = useState<{ id: string; axis: 'x' | 'y' } | null>(null);
  const tableAxis = (tableDragPreview ?? tableHover)?.axis;
  const tableDragOffset = (active: NonNullable<typeof tableDrag.current>, event: PointerEvent<HTMLDivElement>) =>
    (active.axis === 'x' ? event.clientX : event.clientY) - active.start;
  const tableDragDelta = (active: NonNullable<typeof tableDrag.current>, event: PointerEvent<HTMLDivElement>) =>
    Math.min(Math.max(tableDragOffset(active, event) / active.scale, active.min), active.max);
  const endTableDrag = () => {
    tableDrag.current = null;
    setTableDragPreview(null);
  };
  const columnDrag = (handle: TableResizeHandle): TableBorderDrag => ({ id: handle.id, border: handle.border, axis: 'x', min: handle.minDelta, max: handle.maxDelta,
    intent: (delta) => tableResizeIntent(binding.viewStore.getSnapshot().geometry, handle, delta) });
  const rowDrag = (handle: TableRowHandle): TableBorderDrag => ({ id: handle.id, border: handle.border, axis: 'y', min: handle.minDelta, max: Infinity,
    intent: (delta) => tableRowResizeIntent(binding.viewStore.getSnapshot().geometry, handle, delta) });
  const tableBorderAt = (event: PointerEvent<HTMLDivElement>): TableBorderDrag | null => {
    if (event.pointerType === 'touch' || (tableHandles.length === 0 && tableRowHandles.length === 0)) return null;
    const point = clientPointToPage(event.clientX, event.clientY, event.currentTarget.getBoundingClientRect(), zoom, pages);
    if (!point) return null;
    const tolerance = TABLE_HANDLE_PX / 2 / zoom;
    const column = tableHandleAt(tableHandles, point.page.page.pageIndex, point.x, point.y, tolerance);
    const row = tableRowHandleAt(tableRowHandles, point.page.page.pageIndex, point.x, point.y, tolerance);
    if (column && (!row || Math.abs(point.x - column.x) <= Math.abs(point.y - row.y))) return columnDrag(column);
    return row ? rowDrag(row) : null;
  };
  const tableSelectionAt = (event: PointerEvent<HTMLDivElement>) => {
    if (event.pointerType === 'touch' || event.shiftKey || event.altKey || event.ctrlKey || event.metaKey || tableSelects.length === 0) return null;
    const point = clientPointToPage(event.clientX, event.clientY, event.currentTarget.getBoundingClientRect(), zoom, pages);
    if (!point) return null;
    const { page, x, y } = point;
    // While the page cannot say what text it shows there, a press sets the caret.
    const queries = page.displayPage && pageQueries.get(page.displayPage);
    if (!queries) return null;
    const from = tableSelectAt(tableSelects, page.page.pageIndex, x, y, 1 / zoom, page.displayPage?.contentBounds?.x, () => queries.lineAt(x, y));
    // Headers, footers and notes keep their clicks, also where they touch a table.
    return from && textHitAtPoint(page, x, y, pageQueries)?.body !== false ? { from, began: { pageIndex: page.page.pageIndex, x, y } } : null;
  };
  const selectTableLines = ({ from, head }: NonNullable<typeof tableSelect.current>) =>
    binding.commands.submit({ kind: 'selectTableCells', payload: { target: from.target, cells: { anchor: from.cell, head } } }, { source: 'selection', fence: true });
  const armTableSelect = (event: PointerEvent<HTMLDivElement>) => {
    const target = tableSelectionAt(event);
    tableSelect.current = target && { ...target, head: target.from.cell };
    if (!tableSelect.current) return false;
    event.preventDefault();
    click.current = null;
    pressedTable.current = null;
    selectTableLines(tableSelect.current);
    input.current?.focus({ preventScroll: true });
    return true;
  };
  const moveTableSelect = (active: NonNullable<typeof tableSelect.current>, event: PointerEvent<HTMLDivElement>) => {
    const point = clientPointToPage(event.clientX, event.clientY, event.currentTarget.getBoundingClientRect(), zoom, pages);
    const head = point && tableSelectHead(tableSelects, active.from, point.page.page.pageIndex, point.x, point.y, active.began);
    if (!head || head === active.head) return;
    active.head = head;
    extendDrag(() => selectTableLines(active));
  };
  const armTableDrag = (event: PointerEvent<HTMLDivElement>) => {
    if (event.shiftKey || event.altKey || event.ctrlKey || event.metaKey || tableDrag.current || !tables?.canResize()) return false;
    const border = tableBorderAt(event);
    const scale = event.currentTarget.getBoundingClientRect().width / width;
    if (!border || !Number.isFinite(scale) || scale <= 0) return false;
    // The press places the caret as any press does, so a click on a border stays a click; only moving turns it into a resize.
    if (!onPoint(event, false)) return true;
    tableDrag.current = { ...border, pointerId: event.pointerId, start: border.axis === 'x' ? event.clientX : event.clientY, scale, moved: false };
    event.currentTarget.setPointerCapture(event.pointerId);
    return true;
  };
  const moveTableDrag = (active: NonNullable<typeof tableDrag.current>, event: PointerEvent<HTMLDivElement>) => {
    if (!active.moved && Math.abs(tableDragOffset(active, event)) < TABLE_DRAG_SLOP_PX) return;
    active.moved = true;
    setTableDragPreview({ border: active.border, axis: active.axis, delta: tableDragDelta(active, event) });
  };
  const finishTableDrag = (active: NonNullable<typeof tableDrag.current>, event: PointerEvent<HTMLDivElement>) => {
    const moved = active.moved || event.button === 0 && Math.abs(tableDragOffset(active, event)) >= TABLE_DRAG_SLOP_PX;
    const intent = moved ? active.intent(tableDragDelta(active, event)) : null;
    endTableDrag();
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
    if (intent && tables?.canResize()) tables.resize(intent);
  };
  const onPoint = (event: PointerEvent<HTMLDivElement>, drag: boolean, host = event.currentTarget) => {
    event.preventDefault();
    const currentSnapshot = binding.viewStore.getSnapshot();
    const current = currentSnapshot.geometry;
    if (!current) return;
    const bounds = host.getBoundingClientRect();
    if (bounds.width === 0 || bounds.height === 0) return;
    const point = clientPointToPage(event.clientX, event.clientY, bounds, zoom, current.pages);
    if (!point) return;
    let { page, x, y } = point;
    if (!drag && (x < 0 || x > page.bounds.width || y < 0 || y > page.bounds.height)) return;
    if (!drag) {
      const table = tableAt(tableSelects, page.page.pageIndex, x, y);
      pressedTable.current = table === null ? null : { table, pageIndex: page.page.pageIndex, x, y };
    } else if (pressedTable.current) {
      const held = clampToTable(tableSelects, pressedTable.current.table, page.page.pageIndex, x, y, pressedTable.current);
      page = current.pages.find((candidate) => candidate.page.pageIndex === held.pageIndex) ?? page;
      ({ x, y } = held);
    }
    let clickCount = 1;
    let opening = false;
    if (!drag) {
      const previous = click.current;
      const continued = previous && previous.press === presses.current - 1 && event.timeStamp - previous.time < 500 && previous.pageId === page.page.pageId &&
        Math.hypot(event.clientX - previous.x, event.clientY - previous.y) < (event.pointerType === 'touch' ? TOUCH_TAP_SLOP_PX : 5) ? previous : null;
      // While a header or footer opens, further presses belong to the double-click that opens it.
      opening = continued?.opening === true;
      clickCount = opening ? 3 : continued ? continued.count % 3 + 1 : 1;
      click.current = { time: event.timeStamp, x: event.clientX, y: event.clientY, pageId: page.page.pageId, count: clickCount, press: presses.current };
    } else click.current = null;
    const capture = () => captureSelectionIntent({
      kind: drag ? 'drag' : 'point',
      point: {
        page: page.page, x, y,
        frameEpoch: current.frameEpoch, layoutRevision: current.layoutRevision,
        clickCount,
        modifiers: { shift: event.shiftKey, alt: event.altKey, ctrl: event.ctrlKey, meta: event.metaKey },
      },
    }, current);
    let intent = capture();
    if (!drag && intent.kind === 'selectPoint') {
      let part = onPartPoint?.({ page, x, y, clickCount, intent: intent.payload });
      if (opening && part !== true) {
        // The part is open now, so this press is the first one in it.
        opening = false;
        clickCount = 1;
        if (click.current) click.current.count = 1;
        intent = capture();
        if (intent.kind === 'selectPoint') part = onPartPoint?.({ page, x, y, clickCount, intent: intent.payload });
      }
      if (part === true) {
        if (click.current) click.current.opening = opening || clickCount === 2;
        return true;
      }
      if (part) {
        y = part.bodyY;
        intent = capture();
      }
    }
    const admission = binding.admission.getSnapshot();
    const tailSeq = admission.tail?.seq;
    const provisional = !drag && event.type === 'pointerdown' && event.pointerType !== 'touch' && event.button === 0 &&
      event.isPrimary !== false && (event.detail === 0 || event.detail === 1) && clickCount === 1 && intent.kind === 'selectPoint' &&
      !event.shiftKey && !event.altKey && !event.ctrlKey && !event.metaKey && composition?.phase !== 'active' &&
      admission.compositionSlot === null && !admission.readOnly &&
      (!admission.tail || tailSeq !== undefined && tailSeq <= current.coversThroughSeq) &&
      current.coversThroughSeq === currentSnapshot.throughSeq ? provisionalTextHitAtPoint(page, x, y, pageQueries)?.caret ?? null : null;
    const result = binding.commands.submit(intent, { source: 'selection', fence: true });
    if (provisional && result.status === 'submitted') {
      const caret = { source: 'click' as const, get throughSeq() { return result.ticket.seq; }, pageIndex: page.page.pageIndex, rect: provisional };
      binding.viewStore.setProvisionalCaret(caret);
      void result.ticket.presented.then(() => {
        if (binding.viewStore.getSnapshot().provisionalCaret === caret) binding.viewStore.setProvisionalCaret(null);
      });
    }
    input.current?.focus({ preventScroll: true });
    return result;
  };
  // One drag extension in flight; moves meanwhile keep only the latest point, sent when its ack lands.
  const dragExtend = useRef<{ inFlight: boolean; active: boolean; next: (() => ReturnType<typeof onPoint>) | null }>(
    { inFlight: false, active: false, next: null });
  const takeQueued = () => {
    const state = dragExtend.current;
    const next = state.next;
    state.next = null;
    holdPointerExtension(binding.admission, null);
    return next;
  };
  const flushQueued = () => { takeQueued()?.(); };
  const sendExtend = (send: () => ReturnType<typeof onPoint>) => {
    const state = dragExtend.current;
    if (state.inFlight) {
      state.next = send;
      holdPointerExtension(binding.admission, flushQueued);
      return;
    }
    const result = send();
    if (typeof result !== 'object' || result.status !== 'submitted') return;
    state.inFlight = true;
    const settle = () => {
      state.inFlight = false;
      const next = takeQueued();
      if (next) sendExtend(next);
    };
    void result.ticket.ack.then(settle, settle);
  };
  const extendDrag = (send: () => ReturnType<typeof onPoint>) => {
    if (!dragExtend.current.active) {
      dragExtend.current.active = true;
      onDragSelectionChange?.(true);
    }
    sendExtend(send);
  };
  const endDrag = () => {
    flushQueued();
    if (!dragExtend.current.active) return;
    dragExtend.current.active = false;
    onDragSelectionChange?.(false);
  };
  const dragEnded = useRef(onDragSelectionChange);
  dragEnded.current = onDragSelectionChange;
  useEffect(() => () => {
    const state = dragExtend.current;
    state.next = null;
    holdPointerExtension(binding.admission, null);
    if (state.active) {
      state.active = false;
      dragEnded.current?.(false);
    }
  }, [binding]);
  const releasePointer = (event: PointerEvent<HTMLDivElement>) => {
    if (tableDrag.current?.pointerId === event.pointerId) {
      endTableDrag();
      if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
      return;
    }
    if (resize.current?.pointerId === event.pointerId) endResize();
    if (touchPointer.current?.pointerId === event.pointerId) cancelTouchPress();
    if (picture.current?.pointerId === event.pointerId) endPicture();
    if (dragPointer.current !== event.pointerId) return;
    dragPointer.current = null;
    tableSelect.current = null;
    endDrag();
    if (touchSelection.current) {
      touchSelection.current.style.touchAction = 'manipulation';
      touchSelection.current = null;
    }
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId);
  };
  return <>
    <CanvasA11yLiveRegion active getSelectionContext={getSelectionContext} notifyRef={notify} />
    <div ref={column} data-docx-caret-host style={{ position: 'relative', width: width * zoom, height: height * zoom, marginLeft: 'auto', marginRight: 'auto' }}>
      <PeerlessInput admission={binding.admission} viewStore={binding.viewStore} textareaRef={input} autoFocus={autoFocus}
        onCompositionChange={onCompositionChange} onRecoverableText={onRecoverableText} onClipboard={onClipboard} clipboardReady={clipboardReady} onPasteFragment={onPasteFragment} onPasteRefused={onPasteRefused}
        pasteOptions={pasteOptions} onReplacePasteFragment={onReplacePasteFragment} pasteRecorder={pasteRecorder}
        onPasteOptionsLiveChange={binding.setPasteOptionsLive}
        caretHostRef={column} zoom={zoom} onNavigateCell={onNavigateCell} />
      {/* An empty box whose margin puts it where CSS puts the pages host, in either text direction. */}
      <div ref={pageImages} data-docx-page-images
        style={{ position: 'relative', width: 0, height: 0, marginRight: layoutZoom ? width * zoom : width, pointerEvents: 'none' }} />
      <PageImagePlane.Provider value={plane}>
      <div data-docx-pages-host data-table-resize={tableAxis && (tableAxis === 'x' ? 'col' : 'row')} data-table-select={tableSelectHover ?? undefined} style={{ position: 'relative', width, height, zoom: layoutZoom, transform: `scale(${layoutZoom ? 1 : zoom})`, transformOrigin: 'top left', touchAction: 'manipulation' }}
        onMouseDown={(event) => {
          if (event.button === 0 && !(event.target as HTMLElement).closest('button, input, select, [data-docx-escape-layer]')) event.preventDefault();
        }}
        onPointerDown={(event) => {
          if (event.button !== 0 || (event.pointerType === 'touch' && event.isPrimary === false) || dragPointer.current !== null || (event.target as HTMLElement).closest('button, input, select, [data-docx-escape-layer]')) return;
          if (armPicture(event)) {
            input.current?.focus({ preventScroll: true });
            if (picture.current) {
              event.currentTarget.setPointerCapture(event.pointerId);
              dragPointer.current = event.pointerId;
            }
            return;
          }
          if (armTableDrag(event)) return;
          if (event.pointerType === 'touch') {
            touchPointer.current = { pointerId: event.pointerId, x: event.clientX, y: event.clientY };
            const host = event.currentTarget;
            touchLongPress.current = setTimeout(() => {
              cancelTouchPress();
              if (!onPoint(event, false, host)) return;
              host.setPointerCapture(event.pointerId);
              dragPointer.current = event.pointerId;
              touchSelection.current = host;
              host.style.touchAction = 'none';
            }, TOUCH_LONG_PRESS_MS);
            return;
          }
          if (!armTableSelect(event) && !onPoint(event, false)) { picture.current = null; return; }
          event.currentTarget.setPointerCapture(event.pointerId);
          dragPointer.current = event.pointerId;
        }}
        onPointerMove={(event) => {
          const dragging = tableDrag.current;
          if (dragging?.pointerId === event.pointerId) {
            if (event.buttons === 1) moveTableDrag(dragging, event);
            return;
          }
          if (event.buttons === 0) {
            const border = tableBorderAt(event);
            setTableSelectHover(border ? null : tableSelectionAt(event)?.from.target ?? null);
            if (border?.id !== tableHover?.id) setTableHover(border && { id: border.id, axis: border.axis });
          }
          const resizing = resize.current;
          if (resizing?.pointerId === event.pointerId) {
            if (event.buttons !== 1) return;
            const gesture = resizePicture(resizing, event.clientX, event.clientY, event.shiftKey);
            if (!gesture) { endResize(); return; }
            resizing.gesture = gesture;
            setResizePreview(resizing.gesture);
            return;
          }
          const touch = touchPointer.current;
          if (touch?.pointerId === event.pointerId && Math.hypot(event.clientX - touch.x, event.clientY - touch.y) > TOUCH_TAP_SLOP_PX) cancelTouchPress();
          const pressed = picture.current;
          if (pressed?.pointerId === event.pointerId && dragPointer.current === event.pointerId) {
            if (event.buttons !== 1) return;
            const drag = movePicture(pressed, event.clientX, event.clientY);
            if (!drag || drag.target.floating === false && !pictures?.canMoveInline()) { endPicture(); return; }
            pressed.drag = drag;
            setPictureDragging(drag.dragging);
            if (drag.target.floating === false) {
              setPictureDropCaret(drag.dragging ? inlineDropAtPoint(pressed.host, event.clientX, event.clientY)?.caret ?? null : null);
              return;
            }
            const page = drag.dragging ? binding.viewStore.getSnapshot().geometry?.pages.find(page => page.page.pageIndex === drag.target.pageIndex) : null;
            if (page) setPicturePreview({ x: page.bounds.x + drag.target.rect.x + drag.dx, y: page.bounds.y + drag.target.rect.y + drag.dy,
              width: drag.target.rect.width, height: drag.target.rect.height });
            return;
          }
          if (dragPointer.current === event.pointerId && (event.buttons === 1 || touchSelection.current)) {
            const host = event.currentTarget;
            if (tableSelect.current) moveTableSelect(tableSelect.current, event);
            else extendDrag(() => onPoint(event, true, host));
          }
        }}
        onPointerUp={(event) => {
          const dragging = tableDrag.current;
          if (dragging?.pointerId === event.pointerId) {
            finishTableDrag(dragging, event);
            return;
          }
          const resizing = resize.current;
          if (resizing?.pointerId === event.pointerId) {
            const gesture = resizePicture(resizing, event.clientX, event.clientY, event.shiftKey);
            const intent = gesture && pictureResizeIntent(gesture);
            endResize();
            if (intent && pictures?.canMove()) pictures.resize(intent);
            return;
          }
          const touch = touchPointer.current;
          if (touch?.pointerId === event.pointerId) {
            cancelTouchPress();
            if (Math.hypot(event.clientX - touch.x, event.clientY - touch.y) <= TOUCH_TAP_SLOP_PX) onPoint(event, false);
          }
          const pressed = picture.current;
          if (pressed?.pointerId === event.pointerId) {
            const drag = movePicture(pressed, event.clientX, event.clientY);
            const drop = drag?.dragging && drag.target.floating === false ? inlineDropAtPoint(pressed.host, event.clientX, event.clientY) : null;
            const intent = drag && pictureDropIntent(drag, drop?.drop);
            endPicture();
            if (intent && pictures?.canMove() && (intent.kind !== 'moveEmbed' || pictures.canMoveInline())) pictures.move(intent);
          }
          releasePointer(event);
        }}
        onPointerLeave={() => { setTableHover(null); setTableSelectHover(null); }}
        onPointerCancel={releasePointer}
        onLostPointerCapture={(event) => {
          if (event.target === event.currentTarget) releasePointer(event);
        }}>
        {pageOverlays}
        <PeerlessPages pages={pages} visiblePages={visiblePages} canvasForPage={canvasForPage} hold={chromeHold}
          textMirror={pageMirror === 'text'} unbuiltMirrors={unbuiltPageMirror === 'text' && readPageTexts ? unbuiltMirrors : undefined} />
        {overlay}
        {highlights?.map((rect, index) => <div key={`find-${index}`} aria-hidden style={{ position: 'absolute', left: rect.x, top: rect.y, width: rect.width, height: rect.height, background: rect.current ? 'rgba(255, 150, 0, 0.4)' : 'rgba(255, 220, 0, 0.3)', pointerEvents: 'none' }} />)}
        <PeerlessSelectionLayer viewStore={binding.viewStore} rects={geometry?.selectionRects}
          visible={composition?.phase !== 'active' && geometryMatchesDocument(snapshot)} />
        <PeerlessCaretLayer viewStore={binding.viewStore} geometryCaret={geometry?.caret ?? partCaret(snapshot, pages)} pages={pages}
          matches={geometryMatchesDocument(snapshot)} composition={composition} coversThroughSeq={geometry?.coversThroughSeq}
          multiCell={snapshot.editState?.tableContext?.hasMultiCellSelection === true} input={input} />
        {picturePreview && <div className="paged-editor__picture-drag-preview" aria-hidden style={{ position: 'absolute', left: picturePreview.x, top: picturePreview.y,
          width: picturePreview.width, height: picturePreview.height, outline: '1px dashed rgb(59, 130, 246)', background: 'rgba(59, 130, 246, 0.12)', pointerEvents: 'none', cursor: 'move' }} />}
        {pictureDropCaret && <div className="paged-editor__picture-drop-caret" aria-hidden style={{ position: 'absolute', left: pictureDropCaret.x, top: pictureDropCaret.y,
          width: pictureDropCaret.width, height: pictureDropCaret.height, background: '#2563eb', pointerEvents: 'none', zIndex: 16 }} />}
        {selected && selectedPage && <div className="canvas-image-selection-overlay" aria-hidden style={{ position: 'absolute',
          left: selectedPage.bounds.x + selected.rect.x, top: selectedPage.bounds.y + selected.rect.y,
          width: selected.rect.width, height: selected.rect.height, outline: '2px solid #2563eb', pointerEvents: 'none', zIndex: 15 }}>
          {canResizePicture && pictureHandles.map(({ handle, x, y, cursor }) => <div key={handle} data-handle={handle}
            onPointerDown={event => startResize(event, handle)} onLostPointerCapture={event => { if (resize.current?.host === event.currentTarget) endResize(); }}
            style={{ position: 'absolute', left: `${x * 100}%`, top: `${y * 100}%`, width: 10, height: 10,
              transform: 'translate(-50%, -50%)', background: 'white', border: '1.5px solid #2563eb', borderRadius: '50%',
              boxSizing: 'border-box', boxShadow: '0 1px 2.5px #0006', pointerEvents: 'auto', touchAction: 'none', cursor }} />)}
        </div>}
        {resizePreview && selectedPage && <div className="paged-editor__picture-resize-preview" aria-hidden style={{ position: 'absolute',
          left: selectedPage.bounds.x + resizePreview.rect.x, top: selectedPage.bounds.y + resizePreview.rect.y,
          width: resizePreview.rect.width, height: resizePreview.rect.height, outline: '1px dashed rgb(59, 130, 246)',
          background: 'rgba(59, 130, 246, 0.12)', pointerEvents: 'none', zIndex: 16 }} />}
        {tableHandles.map((handle) => {
          const page = pages.find(({ page }) => page.pageIndex === handle.pageIndex);
          if (!page) return null;
          const dragging = tableDragPreview?.border === handle.border;
          const thickness = TABLE_HANDLE_PX / zoom;
          return <div key={handle.id} className={`${tableHandleClass[handle.kind]}${dragging ? ' dragging' : tableHover?.id === handle.id ? ' hovered' : ''}`} aria-hidden
            data-handle-type={handle.kind} data-column-edge={handle.columnEdge}
            style={{ position: 'absolute', left: page.bounds.x + handle.x + (dragging ? tableDragPreview?.delta ?? 0 : 0) - thickness / 2,
              top: page.bounds.y + handle.top, width: thickness, height: Math.max(0, handle.bottom - handle.top),
              pointerEvents: 'none', zIndex: 14 }} />;
        })}
        {tableRowHandles.map((handle) => {
          const page = pages.find(({ page }) => page.pageIndex === handle.pageIndex);
          if (!page) return null;
          const dragging = tableDragPreview?.border === handle.border;
          const thickness = TABLE_HANDLE_PX / zoom;
          return <div key={handle.id} className={`layout-table-row-resize-handle${dragging ? ' dragging' : tableHover?.id === handle.id ? ' hovered' : ''}`} aria-hidden
            data-handle-type="row" data-row-index={handle.row}
            style={{ position: 'absolute', left: page.bounds.x + handle.left, width: Math.max(0, handle.right - handle.left),
              top: page.bounds.y + handle.y + (dragging ? tableDragPreview?.delta ?? 0 : 0) - thickness / 2, height: thickness,
              pointerEvents: 'none', zIndex: 14 }} />;
        })}
      </div>
      </PageImagePlane.Provider>
    </div>
  </>;
}

/** @internal */
export interface PeerlessPagedEditorProps {
  overlay?: ReactNode;
  sessionOptions: UsePeerlessEditSessionOptions;
  zoom?: number;
  fitToWidth?: boolean;
  className?: string;
  autoFocus?: boolean;
  /** Receives the document input element. */
  inputRef?: RefObject<HTMLTextAreaElement | null>;
  onReady?(binding: PeerlessEditSessionBinding): void;
  displayWindow?: readonly [number, number];
  onDisplayWindowChange?(window: readonly [number, number]): void;
  onClipboard?: PeerlessInputProps['onClipboard'];
  clipboardReady?: PeerlessInputProps['clipboardReady'];
  onPasteFragment?: PeerlessInputProps['onPasteFragment'];
  onPasteRefused?: PeerlessInputProps['onPasteRefused'];
  pasteOptions?: boolean;
  onReplacePasteFragment?(fragment: DocxClipboardFragment, selection: import('@betteroffice/docx/yrs').DocxCommandSelection, variant?: 'plain' | 'merge'): PeerlessAdmissionResult | false;
  pasteRecorder?: RefObject<PeerlessPasteRecorder | null>;
  highlights?: readonly (DocxEchoRect & { current: boolean })[];
  onNavigateCell?(direction: 'forward' | 'backward'): void;
  onPartPoint?(point: { page: PageGeometry; x: number; y: number; clickCount: number; intent: import('@betteroffice/docx/yrs').DocxSelectionPointIntent }): boolean | { bodyY: number };
  /** A pointer drag selection starts or ends. */
  onDragSelectionChange?(active: boolean): void;
  pageOverlays?: ReactNode;
  pageMirror?: 'full' | 'text';
  unbuiltPageMirror?: 'text' | 'off';
  readPageTexts?: ReadPageTexts;
  mirrorReadBlocked?: () => boolean;
  scrollToPage?: (number: number) => void;
  /** Picture selection, floating drags and resizing. */
  pictures?: PeerlessPictureMoves;
  /** Table column border, right edge and row border dragging. */
  tables?: PeerlessTableResize;
}

/** @internal */
export interface PeerlessTableResize {
  canResize(): boolean;
  resize(intent: PeerlessPropertyIntent): void;
}

/** @internal */
export interface PeerlessPictureMoves {
  canMove(): boolean;
  canMoveInline(): boolean;
  move(intent: PeerlessPropertyIntent): void;
  resize(intent: PeerlessPropertyIntent): void;
}

/** @internal */
export function PeerlessPagedEditor({ sessionOptions, zoom = 1, fitToWidth, className, autoFocus, inputRef, onReady, displayWindow, onDisplayWindowChange, onClipboard, clipboardReady, onPasteFragment, onPasteRefused, pasteOptions, onReplacePasteFragment, pasteRecorder, highlights, onNavigateCell, onPartPoint, onDragSelectionChange, pageOverlays, pageMirror, unbuiltPageMirror = 'text', readPageTexts, mirrorReadBlocked, scrollToPage, overlay, pictures, tables }: PeerlessPagedEditorProps): ReactElement | null {
  const { t } = useTranslation();
  const [queryEngineReady, setQueryEngineReady] = useState(() => !!loadedRustDisplayListQueryEngine());
  useEffect(() => {
    let active = true;
    if (!loadedRustDisplayListQueryEngine()) void loadRustDisplayListQueryEngine().then(() => {
      if (active) setQueryEngineReady(true);
    }).catch(() => {});
    else setQueryEngineReady(true);
    return () => { active = false; };
  }, []);
  const [devicePixelRatio, setDevicePixelRatio] = useState(() => typeof window === 'undefined' ? 1 : window.devicePixelRatio || 1);
  useEffect(() => {
    if (typeof window.matchMedia !== 'function') return;
    let media: MediaQueryList;
    const arm = () => {
      media?.removeEventListener('change', change);
      media = window.matchMedia(`(resolution: ${window.devicePixelRatio || 1}dppx)`);
      media.addEventListener('change', change);
    };
    const change = () => {
      setDevicePixelRatio(window.devicePixelRatio || 1);
      arm();
    };
    change();
    return () => media.removeEventListener('change', change);
  }, []);
  const pageZoom = Number.isFinite(zoom) && zoom > 0 ? zoom : 1;
  const rasterScale = devicePixelRatio * pageZoom;
  const canvases = useRef(new Map<string, HTMLCanvasElement>());
  const [measuredWindow, setMeasuredWindow] = useState<readonly [number, number]>([0, 3]);
  const pageWindow = displayWindow ?? measuredWindow;
  const canvasWindow = useRef(pageWindow);
  useInsertionEffect(() => { canvasWindow.current = pageWindow; }, [pageWindow]);
  const windowChanged = useRef(onDisplayWindowChange);
  useInsertionEffect(() => { windowChanged.current = onDisplayWindowChange; }, [onDisplayWindowChange]);
  // Stable, so a new window does not re-run the window measurement.
  const changeWindow = useCallback((start: number, end: number) => {
    setMeasuredWindow((previous) => previous[0] === start && previous[1] === end ? previous : [start, end]);
    const [shownStart, shownEnd] = canvasWindow.current;
    if (shownStart !== start || shownEnd !== end) windowChanged.current?.([start, end]);
  }, []);
  const [recoverableText, setRecoverableText] = useState<readonly string[]>([]);
  const retainText = useCallback((text: string) => setRecoverableText((drafts) => [...drafts, text]), []);
  const { canvasForPage: suppliedCanvas, ...options } = sessionOptions;
  const suppliedCanvasRef = useRef(suppliedCanvas);
  suppliedCanvasRef.current = suppliedCanvas;
  const canvasForPage = useCallback((page: DocxCommandPageIdentity) => {
    let canvas = canvases.current.get(page.pageId);
    if (!canvas) {
      canvas = suppliedCanvasRef.current(page) ?? document.createElement('canvas');
      canvases.current.set(page.pageId, canvas);
    }
    return canvas;
  }, []);
  const evictCanvases = useCallback((geometry: PeerlessFrameGeometry) => {
    const [start, end] = canvasWindow.current;
    const caretPage = geometry.caret ? clientPointToPage(geometry.caret.x, geometry.caret.y, { left: 0, top: 0 }, 1, geometry.pages)?.page.page.pageId : undefined;
    const retained = new Set(geometry.pages.filter(({ page }) => page.pageId === caretPage ||
      (page.pageIndex >= start && page.pageIndex < end)).map(({ page }) => page.pageId));
    for (const [pageId, canvas] of canvases.current) {
      if (retained.has(pageId)) continue;
      canvas.remove();
      canvas.width = 0;
      canvas.height = 0;
      canvases.current.delete(pageId);
    }
  }, []);
  const residentCanvasForPage = useCallback((page: DocxCommandPageIdentity) => canvases.current.get(page.pageId) ?? null, []);
  const rasterScaleRef = useRef(rasterScale);
  rasterScaleRef.current = rasterScale;
  const prepareGeometry = useCallback((frame: Parameters<UsePeerlessEditSessionOptions['prepareGeometry']>[0]) => {
    const geometry = options.prepareGeometry(frame, rasterScaleRef.current);
    if (geometry) {
      for (const { page } of frame.payload.stagedPresentation?.pages ?? []) {
        if (geometry.pages.some((candidate) => candidate.page.pageId === page.pageId && candidate.page.pageIndex === page.pageIndex)) {
          canvasForPage(page);
        }
      }
    }
    return geometry;
  }, [options.prepareGeometry, canvasForPage]);
  const session = usePeerlessEditSession(useMemo(() => ({ ...options, rasterScale, canvasForPage: residentCanvasForPage, prepareGeometry,
    onLeftOut: (typed, more) => { if (typed) retainText(typed); if (more) options.onLeftOut?.(typed, more); } }), [
    options.source, options.openConnection, options.recovery, prepareGeometry, options.onError, options.onRecoverableError, options.onLeftOut, options.onOutcome, retainText,
    residentCanvasForPage, rasterScale,
  ]));
  useLayoutEffect(() => {
    if (session.status === 'ready') onReady?.(session.binding);
  }, [session, onReady]);
  useLayoutEffect(() => {
    if (session.status !== 'ready') return;
    const { viewStore } = session.binding;
    const geometry = viewStore.getSnapshot().geometry;
    if (!geometry || geometry.rasterScale === rasterScale) return;
    const rescaled = options.rescaleGeometry?.(geometry, rasterScale);
    if (rescaled) viewStore.rescaleFrameGeometry?.(rescaled);
  }, [session, rasterScale, options.rescaleGeometry]);
  useLayoutEffect(() => {
    if (session.status !== 'ready') return;
    let installedGeometry: PeerlessFrameGeometry | null = null;
    const evict = () => {
      const geometry = session.binding.viewStore.getSnapshot().geometry;
      if (!geometry || geometry === installedGeometry) return;
      installedGeometry = geometry;
      evictCanvases(geometry);
    };
    evict();
    return session.binding.viewStore.subscribe(evict);
  }, [session, evictCanvases]);
  useLayoutEffect(() => {
    if (session.status !== 'ready') return;
    const geometry = session.binding.viewStore.getSnapshot().geometry;
    if (geometry) evictCanvases(geometry);
  }, [session, pageWindow, evictCanvases]);
  useDocumentLayoutEffect(() => () => {
    for (const canvas of canvases.current.values()) {
      canvas.remove();
      canvas.width = 0;
      canvas.height = 0;
    }
    canvases.current.clear();
  }, [sessionOptions.source, session.status === 'failed']);
  return <div className={className} data-docx-worker-editor="true" aria-busy={session.status === 'opening'}>
    {session.status === 'ready' && <PeerlessReady binding={session.binding} canvasForPage={canvasForPage} zoom={pageZoom} fitToWidth={fitToWidth} autoFocus={autoFocus} inputRef={inputRef}
      onRecoverableText={retainText} displayWindow={pageWindow} onDisplayWindowChange={changeWindow} onClipboard={onClipboard} clipboardReady={clipboardReady} onPasteFragment={onPasteFragment} onPasteRefused={onPasteRefused}
      pasteOptions={pasteOptions} onReplacePasteFragment={onReplacePasteFragment} pasteRecorder={pasteRecorder} highlights={highlights} onNavigateCell={onNavigateCell} onPartPoint={onPartPoint} onDragSelectionChange={onDragSelectionChange} pageOverlays={pageOverlays} pageMirror={pageMirror} unbuiltPageMirror={unbuiltPageMirror} readPageTexts={readPageTexts} mirrorReadBlocked={mirrorReadBlocked} scrollToPage={scrollToPage} overlay={overlay} pictures={pictures} tables={tables} queryEngineReady={queryEngineReady} />}
    {session.status === 'failed' && <div role="alert">{t(session.recoveryFailed ? 'errors.recoveryFailedDescription' : 'errors.failedToLoad')}</div>}
    {recoverableText.map((text, index) => <div key={index} role="status">
      {t('editor.recoverableTextNotice')}
      <textarea aria-label={t('editor.recoverableText')} value={text} readOnly />
      <button type="button" onClick={() => setRecoverableText((drafts) => drafts.filter((_, draft) => draft !== index))}>{t('editor.dismissDraft')}</button>
    </div>)}
  </div>;
}
