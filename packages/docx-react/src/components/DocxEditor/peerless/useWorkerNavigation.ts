import { paragraphDelta, type ParagraphScroll } from '../internals/paragraphScroll';
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type RefObject } from 'react';
import type { DocxEditorProps } from '../../DocxEditor';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { WorkerReadSupersededError, type createPeerlessShellController } from './shellController';
import { workerDocumentVersion } from './workerPluginGeometry';
import type { PeerlessFrameGeometry } from './viewStore';
import { workerPageAtViewport } from './pageNavigation';
import { sameShellValue } from './shellSnapshot';
import type { DocxCommandSelection, DocxEchoRect, DocxOutlineHeading, DocxReviewTarget, DocxTextRange, YrsStoryRange } from '@betteroffice/docx/yrs';
import { createDisplayListQueries, loadRustDisplayListQueryEngine, type DisplayListRect } from '@betteroffice/docx/layout/render';
import { createCanvasHostProjector } from '@betteroffice/docx/plugin-api/RenderedDomContext';
import { DEFAULT_PARAGRAPH_FLASH_COLOR, DEFAULT_PARAGRAPH_FLASH_DURATION_MS, type ScrollToParaIdOptions } from '@betteroffice/docx/utils';
import { USER_SCROLL_EVENTS } from '../internals/scrollUtils';

const REFINE_WINDOW_MS = 15_000;

const samePoint = (a: DocxCommandSelection['anchor'], b: DocxCommandSelection['anchor']) =>
  a.story === b.story && a.paraId === b.paraId && a.offset === b.offset;
/** Whether a selection holds what `ours` was made for, its end first: what others type in front of it moves it, what they type at its end joins it. */
const holdsAsMuch = (shown: DocxCommandSelection | null | undefined, ours: DocxCommandSelection) =>
  !!shown && (['anchor', 'focus'] as const).every(end => shown[end].story === ours[end].story && shown[end].paraId === ours[end].paraId) &&
  shown.anchor.offset - ours.anchor.offset === (ours.anchor.paraId === ours.focus.paraId ? shown.focus.offset - ours.focus.offset : 0);
const samePosition = (shown: DocxCommandSelection | null | undefined, ours: DocxCommandSelection) =>
  !!shown && samePoint(shown.anchor, ours.anchor) && samePoint(shown.focus, ours.focus);
const samePagePlacement = (a: PeerlessFrameGeometry, b: PeerlessFrameGeometry) => a.layoutRevision === b.layoutRevision &&
  a.layoutEpoch === b.layoutEpoch && a.rasterScale === b.rasterScale && a.documentWidth === b.documentWidth;

function paragraphFlashRects(frame: PeerlessFrameGeometry, position: number, paraId: string, caret: DocxEchoRect,
  engine: Awaited<ReturnType<typeof loadRustDisplayListQueryEngine>> | undefined): DocxEchoRect[] {
  if (!engine) return [caret];
  const pages = frame.pages.flatMap(page => page.displayPage ? [{ bounds: page.bounds, displayPage: page.displayPage }] : []);
  const queries = createDisplayListQueries({ pages: pages.map(page => page.displayPage) }, engine);
  try {
    const spans = queries.paragraphRects(position).filter(rect => !rect.paraId || rect.paraId === paraId);
    if (!spans.length) return [caret];
    const from = Math.min(...spans.map(span => span.from));
    const to = Math.max(from + 1, ...spans.map(span => span.to));
    const rects = queries.rangeRects(from, to).flatMap(rect => {
      if (rect.width <= 0 || rect.height <= 0) return [];
      const page = pages[rect.pageIndex];
      return page ? [{ x: page.bounds.x + rect.x, y: page.bounds.y + rect.y, width: rect.width, height: rect.height }] : [];
    });
    return rects.length ? rects : [caret];
  } finally { queries.dispose(); }
}

/** Gives the scrollTop that shows a box of the page column, judged from the scroll position `before`. */
function columnScroll(scroller: HTMLElement, host: HTMLElement, zoom: number, alignment?: ParagraphScroll, before = scroller.scrollTop) {
  const origin = host.querySelector('[data-docx-caret-host]') ?? host, hostHeight = host.getBoundingClientRect().height;
  const clientScale = hostHeight > 0 && host.offsetHeight > 0 ? hostHeight / host.offsetHeight : 1;
  const column = scroller.scrollTop - before + (origin.getBoundingClientRect().top - scroller.getBoundingClientRect().top) / clientScale;
  return (y: number, height: number) => {
    const top = column + y * zoom;
    return before + (alignment ? paragraphDelta(top, height * zoom, scroller.clientHeight, alignment) : top - 24);
  };
}

export function useWorkerNavigation(controller: ReturnType<typeof createPeerlessShellController>,
  binding: () => PeerlessEditSessionBinding | null, scroller: RefObject<HTMLDivElement | null>,
  host: RefObject<HTMLDivElement | null>, zoom: number, props: DocxEditorProps) {
  const [showOutline, setShowOutline] = useState(props.showOutline ?? false);
  useEffect(() => { setShowOutline(props.showOutline ?? false); }, [props.showOutline]);
  const [headings, setHeadings] = useState<DocxOutlineHeading[]>([]);
  const [pageInfo, setPageInfo] = useState({ currentPage: 1, totalPages: 0, visible: false, scrollLeft: 0 });
  const [paragraphFlash, setParagraphFlash] = useState<{ rects: DocxEchoRect[]; color: string; durationMs: number; nonce: number } | null>(null);
  const flashNonce = useRef(0);
  const navigation = useRef(0);
  const revealWait = useRef<AbortController | null>(null);
  const nextNavigation = useCallback(() => { revealWait.current?.abort(); return ++navigation.current; }, []);
  useEffect(() => () => { revealWait.current?.abort(); }, []);
  const flashTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);
  useLayoutEffect(() => {
    const readyIdentity = () => {
      const { status, view } = controller.getSnapshot();
      return status === 'ready' ? view?.identity : undefined;
    };
    let identity = readyIdentity();
    const clear = () => {
      flashNonce.current++;
      clearTimeout(flashTimer.current);
      flashTimer.current = undefined;
    };
    setParagraphFlash(null);
    const unsubscribe = controller.subscribeShell(() => {
      const next = readyIdentity();
      if (sameShellValue(identity, next)) return;
      identity = next;
      clear();
      setParagraphFlash(null);
    });
    return () => { unsubscribe(); clear(); };
  }, [controller]);
  const latest = useRef({ zoom }); latest.current = { zoom };
  const readCurrentPage = useCallback(() => {
    const element = scroller.current;
    const pages = controller.getSnapshot().view?.geometry?.pages ?? [];
    if (!element || !pages.length) return 1;
    const offset = (host.current?.getBoundingClientRect().top ?? 0) - element.getBoundingClientRect().top + element.scrollTop;
    return workerPageAtViewport(pages, element.scrollTop - offset, element.clientHeight, latest.current.zoom);
  }, [controller, host, scroller]);
  useEffect(() => {
    const element = scroller.current;
    if (!element) return;
    let fade: ReturnType<typeof setTimeout> | undefined;
    const update = (visible: boolean | null = false) => {
      const count = controller.getSnapshot().view?.geometry?.pages.length ?? 0;
      const currentPage = readCurrentPage();
      setPageInfo((previous) => previous.currentPage === currentPage && previous.totalPages === count &&
        previous.visible === (visible ?? previous.visible) && previous.scrollLeft === element.scrollLeft ? previous :
        { currentPage, totalPages: count, visible: visible ?? previous.visible, scrollLeft: element.scrollLeft });
    };
    let frame: number | null = null;
    let reveal = false;
    let width = element.clientWidth, height = element.clientHeight;
    const refresh = (visible = false) => {
      reveal ||= visible;
      if (frame === null) frame = requestAnimationFrame(() => { frame = null; update(reveal ? true : null); reveal = false; });
    };
    const resize = () => refresh();
    const scroll = () => {
      const resized = width !== element.clientWidth || height !== element.clientHeight;
      width = element.clientWidth; height = element.clientHeight;
      refresh(!resized);
      if (resized) return;
      clearTimeout(fade);
      fade = setTimeout(() => update(false), 600);
    };
    update();
    const unsubscribe = controller.subscribe(() => update(null));
    element.addEventListener('scroll', scroll, { passive: true });
    window.addEventListener('resize', resize);
    return () => { unsubscribe(); clearTimeout(fade); if (frame !== null) cancelAnimationFrame(frame); element.removeEventListener('scroll', scroll); window.removeEventListener('resize', resize); };
  }, [controller, readCurrentPage, scroller, zoom]);
  const state = controller.getSnapshot();
  useEffect(() => {
    let current = true;
    setHeadings([]);
    if (!showOutline || state.status !== 'ready') return;
    void controller.ref.readParagraphs({ view: 'accepted', paraIds: [] }).then(async (version) => {
      if (!version.ok) return;
      const result = await controller.read({ kind: 'headings', expectVersion: version.version });
      if (current && result) setHeadings(result);
    }).catch((error) => { if (current) props.onError?.(error instanceof Error ? error : new Error(String(error))); });
    return () => { current = false; };
  }, [controller, showOutline, state.status, state.view?.identity.session, state.view?.version, props.onError]);
  const scrollToPage = useCallback((number: number) => {
    if (!Number.isInteger(number) || number < 1) return;
    const page = controller.getSnapshot().view?.geometry?.pages.find(({ page }) => page.pageIndex + 1 === number);
    const element = scroller.current;
    if (!page || !element) return;
    nextNavigation();
    element.scrollTop += (host.current?.getBoundingClientRect().top ?? 0) - element.getBoundingClientRect().top + page.bounds.y * latest.current.zoom;
  }, [controller, host, scroller, nextNavigation]);
  const atVersion = useCallback((expectVersion?: string) => {
    const current = binding();
    const identity = current?.viewStore.getSnapshot().identity;
    const check = () => {
      if (expectVersion === undefined) return;
      const snapshot = controller.getSnapshot();
      const view = snapshot.view;
      if (snapshot.status !== 'ready' || current !== binding() || !identity || !view ||
        identity.session !== view.identity.session || identity.incarnation !== view.identity.incarnation || identity.epoch !== view.identity.epoch) {
        throw new WorkerReadSupersededError('Document was replaced');
      }
      if (workerDocumentVersion(view) !== expectVersion) throw new WorkerReadSupersededError('Worker read was superseded');
    };
    check();
    return { current, check };
  }, [binding, controller]);
  const navigate = useCallback(async (operation: (current: PeerlessEditSessionBinding, check: () => void, overtaken: () => boolean) => Promise<boolean>, expectVersion?: string) => {
    const { current, check } = atVersion(expectVersion);
    if (!current || controller.getSnapshot().status !== 'ready') return false;
    const attempt = nextNavigation();
    const identity = current.viewStore.getSnapshot().identity;
    const isCurrent = () => current === binding() && controller.getSnapshot().status === 'ready' &&
      identity.session === current.viewStore.getSnapshot().identity.session && identity.incarnation === current.viewStore.getSnapshot().identity.incarnation &&
      identity.epoch === current.viewStore.getSnapshot().identity.epoch;
    try { const revealed = await operation(current, check, () => attempt !== navigation.current); check(); return isCurrent() && revealed; }
    catch (error) {
      if (expectVersion !== undefined) throw error;
      if (error instanceof WorkerReadSupersededError) return false;
      if (error && typeof error === 'object' && 'code' in error && error.code === 'disposed' &&
        !isCurrent()) return false;
      throw error;
    }
  }, [atVersion, binding, controller, nextNavigation]);
  const revealSelection = useCallback(async (current: PeerlessEditSessionBinding, selection: DocxCommandSelection, check: () => void = () => {}, requireGeometry = true,
    onReveal?: (frame: PeerlessFrameGeometry, rect: DocxEchoRect) => void, preserveDirection = false, alignment?: ParagraphScroll, othersMayEdit = false) => {
    const before = scroller.current?.scrollTop;
    const identity = current.viewStore.getSnapshot().identity;
    const isCurrent = () => current === binding() && identity.session === current.viewStore.getSnapshot().identity.session &&
      identity.incarnation === current.viewStore.getSnapshot().identity.incarnation && identity.epoch === current.viewStore.getSnapshot().identity.epoch;
    const select = async (value: DocxCommandSelection) => {
      check();
      const throughSeq = current.viewStore.getSnapshot().throughSeq;
      const result = current.commands.submit({ kind: 'select', payload: { selection: value } }, { source: 'selection', fence: true });
      if (result.status !== 'submitted') return false;
      const [outcome, presented] = await Promise.all([result.ticket.ack, result.ticket.presented]);
      check();
      if (!isCurrent() || (outcome.status !== 'applied' && outcome.status !== 'noop')) return false;
      const seq = outcome.seq ?? result.ticket.seq ?? throughSeq;
      const view = current.viewStore.getSnapshot();
      return presented === 'presented' && (!othersMayEdit || holdsAsMuch(view.workerSelection, value)) && (view.throughSeq <= seq ||
        (othersMayEdit || view.versionSinceSeq !== undefined && view.versionSinceSeq <= seq && samePosition(view.workerSelection, value)) &&
        view.editState?.tableContext?.hasMultiCellSelection !== true);
    };
    // Each step waits behind the edits of others, so the way to a change takes one.
    if (!await select(othersMayEdit ? { anchor: selection.focus, focus: selection.anchor } : { anchor: selection.anchor, focus: selection.anchor })) return false;
    const first = current.viewStore.getSnapshot().geometry;
    let shown = first?.caret ?? (othersMayEdit ? first?.selectionFocus : undefined);
    if (!first || !shown || !scroller.current || !host.current) return !requireGeometry;
    if (!othersMayEdit && (selection.anchor.story !== selection.focus.story || selection.anchor.paraId !== selection.focus.paraId || selection.anchor.offset !== selection.focus.offset)) {
      if (!await select(preserveDirection ? selection : { anchor: selection.focus, focus: selection.anchor })) return false;
      const final = current.viewStore.getSnapshot().geometry;
      const start = final && samePagePlacement(first, final) ? shown : null;
      shown = preserveDirection ? start ?? final?.selectionRects[0] : final?.caret ?? final?.selectionFocus ?? start;
      if (!shown) return !requireGeometry;
    }
    if (!scroller.current || !host.current) return false;
    check();
    if (alignment) scroller.current.scrollTop = columnScroll(scroller.current, host.current, latest.current.zoom, alignment, before)(shown.y, shown.height);
    else scroller.current.scrollTop += host.current.getBoundingClientRect().top - scroller.current.getBoundingClientRect().top + shown.y * latest.current.zoom - 24;
    onReveal?.(first, shown);
    return true;
  }, [binding, host, scroller]);
  const scrollToParagraph = useCallback((paraId: string, options?: ScrollToParaIdOptions, requestedStory?: string, expectVersion?: string, alignment?: ParagraphScroll) => {
    const story = requestedStory ?? 'body';
    const highlight = story === 'body' || story.startsWith('body:') ? options?.highlight : undefined;
    const nonce = highlight ? ++flashNonce.current : flashNonce.current;
    return navigate(async (current, check, overtaken) => {
      const request = { kind: 'navigationTarget', story, paraId } as const;
      let fallback = false;
      let target = await (expectVersion === undefined ? controller.read(request) : controller.readAt(request, expectVersion));
      check();
      if (target === 'missing-target' && requestedStory === undefined && expectVersion === undefined && current === binding() && !overtaken()) {
        fallback = true;
        const { paragraphs } = await controller.read({ kind: 'paragraphIdentities' });
        const child = paragraphs.find(({ session }) => session?.paraId === paraId)?.session?.story;
        if (!child?.startsWith('body:') || overtaken() || current !== binding()) return false;
        target = await controller.read({ kind: 'navigationTarget', story: child, paraId });
        if (overtaken()) return false;
      }
      if (typeof target === 'string' || current !== binding()) return false;
      const { loc, position } = target;
      const engine = highlight ? await loadRustDisplayListQueryEngine().catch(() => undefined) : undefined;
      if (current !== binding() || (fallback && overtaken())) return false;
      const flash = highlight && ((frame: PeerlessFrameGeometry, caret: DocxEchoRect) => {
        if (nonce !== flashNonce.current) return;
        const color = highlight.color?.trim() || DEFAULT_PARAGRAPH_FLASH_COLOR;
        const duration = highlight.durationMs;
        const durationMs = duration != null && Number.isFinite(duration) && duration >= 0 ? duration : DEFAULT_PARAGRAPH_FLASH_DURATION_MS;
        clearTimeout(flashTimer.current);
        setParagraphFlash({ rects: paragraphFlashRects(frame, position, paraId, caret, engine), color, durationMs, nonce });
        flashTimer.current = setTimeout(() => { flashTimer.current = undefined; setParagraphFlash(null); }, durationMs);
      });
      return revealSelection(current, { anchor: loc, focus: loc }, check, expectVersion === undefined, flash, false, alignment);
    }, expectVersion);
  }, [binding, controller, navigate, revealSelection]);
  const scrollToBookmark = useCallback((name: string, story = 'body') => navigate(async current => {
    const target = await controller.read({ kind: 'bookmarkTarget', story, name });
    if (!target || typeof target === 'string' || current !== binding()) return false;
    return revealSelection(current, { anchor: target.loc, focus: target.loc });
  }), [binding, controller, navigate, revealSelection]);
  /** Selects the first range a comment or revision anchors and scrolls its start into view; false when it does not exist. */
  const scrollToReviewTarget = useCallback((target: DocxReviewTarget, found?: YrsStoryRange) => navigate(async current => {
    const range = found ?? (await controller.read({ kind: 'reviewTarget', target }))?.ranges[0];
    if (!range || current !== binding()) return false;
    return revealSelection(current, { anchor: { story: range.story, ...range.start }, focus: { story: range.story, ...range.end } },
      // An empty paragraph at a page's end shows no caret to scroll to, but the change is selected.
      undefined, found === undefined, undefined, false, undefined, found !== undefined);
  }), [binding, controller, navigate, revealSelection]);
  const scrollToRange = useCallback((range: DocxTextRange) => navigate(async (current, _check, overtaken) => {
    const target = await controller.read({ kind: 'textRangeTarget', range }).catch(() => null);
    if (!target || current !== binding() || overtaken()) return false;
    const check = () => {
      if (overtaken()) throw new WorkerReadSupersededError('Navigation was superseded');
    };
    return revealSelection(current, { anchor: target.start, focus: target.end }, check, true, undefined, true);
  }), [binding, controller, navigate, revealSelection]);
  /** Scrolls to an unbuilt page's guess and refines once built unless the viewport, zoom, navigation, or document moves. */
  const refineReveal = useCallback((current: PeerlessEditSessionBinding, frame: PeerlessFrameGeometry,
    guessY: number, position: number, native: Awaited<ReturnType<typeof loadRustDisplayListQueryEngine>>, attempt: number, alignment?: ParagraphScroll) => {
    const scrollerEl = scroller.current!, hostEl = host.current!, startZoom = latest.current.zoom;
    const startView = current.viewStore.getSnapshot(), startVersion = workerDocumentVersion(startView);
    const place = columnScroll(scrollerEl, hostEl, startZoom, alignment);
    scrollerEl.scrollTop = place(guessY, 0);
    if (attempt !== navigation.current) return;
    const expectedTop = scrollerEl.scrollTop;
    let lastFrame = frame;
    const wait = revealWait.current = new AbortController();
    const stop = () => wait.abort();
    const timer = setTimeout(stop, REFINE_WINDOW_MS);
    const remove = controller.subscribe(() => {
      try {
        const view = current.viewStore.getSnapshot();
        if (current !== binding() || scroller.current !== scrollerEl || scrollerEl.scrollTop !== expectedTop || latest.current.zoom !== startZoom ||
          workerDocumentVersion(view) !== startVersion || !sameShellValue(view.identity, startView.identity)) return stop();
        const next = view.geometry;
        if (!next || next === lastFrame) return;
        lastFrame = next;
        if (next.documentVersion !== undefined && next.documentVersion !== startVersion) return;
        const queries = createDisplayListQueries({ pages: next.pages.map(page => page.displayPage!).filter(Boolean) }, native);
        let rect: DisplayListRect | null;
        try { rect = queries.anchorRect(position); } finally { queries.dispose(); }
        if (!rect) return stop();
        const { pageIndex, y, height } = rect;
        const page = next.pages.find(entry => entry.page.pageIndex === pageIndex);
        if (!page) return stop();
        if (!page.displayPage?.unbuilt) { scrollerEl.scrollTop = place(page.bounds.y + y, height); return stop(); }
      } catch { stop(); }
    });
    wait.signal.addEventListener('abort', () => { clearTimeout(timer); remove(); if (revealWait.current === wait) revealWait.current = null; }, { once: true });
    for (const type of USER_SCROLL_EVENTS) scrollerEl.addEventListener(type, stop, { passive: true, signal: wait.signal });
  }, [binding, controller, host, scroller]);
  const revealParagraph = useCallback(async (paraId: string, story: string, focus = false, expectVersion?: string, alignment?: ParagraphScroll) => {
    if (focus) return scrollToParagraph(paraId, undefined, story, expectVersion, alignment);
    const { current, check: checkVersion } = atVersion(expectVersion);
    if (!current || !host.current || !scroller.current) return false;
    const attempt = nextNavigation();
    const request = { kind: 'navigationTarget', story, paraId } as const;
    const target = await (expectVersion === undefined ? controller.read(request) : controller.readAt(request, expectVersion));
    checkVersion();
    if (typeof target === 'string' || current !== binding()) return false;
    const native = await loadRustDisplayListQueryEngine();
    checkVersion();
    const deadline = Date.now() + 30000;
    while (current === binding() && Date.now() < deadline) {
      checkVersion();
      const frame = current.viewStore.getSnapshot().geometry;
      if (!frame || !host.current || !scroller.current) return false;
      let unbuilt: number | undefined;
      const queries = createDisplayListQueries({ pages: frame.pages.map(page => page.displayPage!).filter(Boolean) }, native);
      try {
        const rect = queries.anchorRect(target.position);
        const point = rect && createCanvasHostProjector(host.current, queries, latest.current.zoom).projectRect(rect);
        const rectPage = rect && point ? frame.pages.find(entry => entry.page.pageIndex === rect.pageIndex) : undefined;
        if (rect && rectPage?.displayPage?.unbuilt) unbuilt = rectPage.bounds.y + rect.y;
        else if (point) {
          checkVersion();
          if (alignment && rect && rectPage) scroller.current.scrollTop = columnScroll(scroller.current, host.current, latest.current.zoom, alignment)(rectPage.bounds.y + rect.y, rect.height);
          else scroller.current.scrollTop += host.current.getBoundingClientRect().top - scroller.current.getBoundingClientRect().top + point.y * latest.current.zoom - 24;
          return true;
        }
      } finally { queries.dispose(); }
      if (unbuilt !== undefined) { checkVersion(); refineReveal(current, frame, unbuilt, target.position, native, attempt, alignment); return true; }
      const page = frame.pages.find(({ displayPage }) => displayPage?.positionSpan &&
        displayPage.positionSpan[0] <= target.position && target.position <= displayPage.positionSpan[1]);
      if (!page || !current.setDisplayWindow) return false;
      const presented = new Promise<boolean>((resolve, reject) => {
        let remove = () => {};
        const timer = setTimeout(() => { remove(); resolve(false); }, Math.max(0, deadline - Date.now()));
        const check = () => {
          try { checkVersion(); } catch (error) { clearTimeout(timer); remove(); reject(error); return; }
          if (current === binding() && current.viewStore.getSnapshot().geometry === frame) return;
          clearTimeout(timer); remove(); resolve(current === binding());
        };
        remove = controller.subscribe(check);
        check();
      });
      checkVersion();
      current.setDisplayWindow(page.page.pageIndex, page.page.pageIndex + 1);
      if (!await presented) return false;
      checkVersion();
    }
    return false;
  }, [atVersion, binding, controller, host, scroller, scrollToParagraph, nextNavigation, refineReveal]);
  return { showOutline, setShowOutline, headings, pageInfo, readCurrentPage, scrollToPage, scrollToParagraph, scrollToBookmark, scrollToReviewTarget, scrollToRange, revealParagraph, paragraphFlash };
}
