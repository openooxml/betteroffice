import { useCallback, useEffect, useLayoutEffect, useRef, useState, type RefObject } from 'react';
import type { DocxEditorProps } from '../../DocxEditor';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { WorkerReadSupersededError, type createPeerlessShellController } from './shellController';
import { workerDocumentVersion } from './workerPluginGeometry';
import type { PeerlessFrameGeometry } from './viewStore';
import { workerPageAtViewport } from './pageNavigation';
import { sameShellValue } from './shellSnapshot';
import type { DocxCommandSelection, DocxEchoRect, DocxOutlineHeading, DocxReviewTarget, YrsStoryRange } from '@betteroffice/docx/yrs';
import { createDisplayListQueries, loadRustDisplayListQueryEngine } from '@betteroffice/docx/layout/render';
import { createCanvasHostProjector } from '@betteroffice/docx/plugin-api/RenderedDomContext';
import { DEFAULT_PARAGRAPH_FLASH_COLOR, DEFAULT_PARAGRAPH_FLASH_DURATION_MS, type ScrollToParaIdOptions } from '@betteroffice/docx/utils';

const samePoint = (a: DocxCommandSelection['anchor'], b: DocxCommandSelection['anchor']) =>
  a.story === b.story && a.paraId === b.paraId && a.offset === b.offset;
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

export function useWorkerNavigation(controller: ReturnType<typeof createPeerlessShellController>,
  binding: () => PeerlessEditSessionBinding | null, scroller: RefObject<HTMLDivElement | null>,
  host: RefObject<HTMLDivElement | null>, zoom: number, props: DocxEditorProps) {
  const [showOutline, setShowOutline] = useState(props.showOutline ?? false);
  useEffect(() => { setShowOutline(props.showOutline ?? false); }, [props.showOutline]);
  const [headings, setHeadings] = useState<DocxOutlineHeading[]>([]);
  const [pageInfo, setPageInfo] = useState({ currentPage: 1, totalPages: 0, visible: false, scrollLeft: 0 });
  const [paragraphFlash, setParagraphFlash] = useState<{ rects: DocxEchoRect[]; color: string; durationMs: number; nonce: number } | null>(null);
  const flashNonce = useRef(0);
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
    element.scrollTop += (host.current?.getBoundingClientRect().top ?? 0) - element.getBoundingClientRect().top + page.bounds.y * latest.current.zoom;
  }, [controller, host, scroller]);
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
  const navigate = useCallback(async (operation: (current: PeerlessEditSessionBinding, check: () => void) => Promise<boolean>, expectVersion?: string) => {
    const { current, check } = atVersion(expectVersion);
    if (!current || controller.getSnapshot().status !== 'ready') return false;
    const identity = current.viewStore.getSnapshot().identity;
    const isCurrent = () => current === binding() && controller.getSnapshot().status === 'ready' &&
      identity.session === current.viewStore.getSnapshot().identity.session && identity.incarnation === current.viewStore.getSnapshot().identity.incarnation &&
      identity.epoch === current.viewStore.getSnapshot().identity.epoch;
    try { const revealed = await operation(current, check); check(); return isCurrent() && revealed; }
    catch (error) {
      if (expectVersion !== undefined) throw error;
      if (error instanceof WorkerReadSupersededError) return false;
      if (error && typeof error === 'object' && 'code' in error && error.code === 'disposed' &&
        !isCurrent()) return false;
      throw error;
    }
  }, [atVersion, binding, controller]);
  const revealSelection = useCallback(async (current: PeerlessEditSessionBinding, selection: DocxCommandSelection, check: () => void = () => {}, requireGeometry = true,
    onReveal?: (frame: PeerlessFrameGeometry, rect: DocxEchoRect) => void) => {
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
      return presented === 'presented' && (view.throughSeq <= seq ||
        view.versionSinceSeq !== undefined && view.versionSinceSeq <= seq && samePosition(view.workerSelection, value) &&
        view.editState?.tableContext?.hasMultiCellSelection !== true);
    };
    if (!await select({ anchor: selection.anchor, focus: selection.anchor })) return false;
    const first = current.viewStore.getSnapshot().geometry;
    let shown = first?.caret;
    if (!first || !shown || !scroller.current || !host.current) return !requireGeometry;
    if (selection.anchor.story !== selection.focus.story || selection.anchor.paraId !== selection.focus.paraId || selection.anchor.offset !== selection.focus.offset) {
      if (!await select({ anchor: selection.focus, focus: selection.anchor })) return false;
      const final = current.viewStore.getSnapshot().geometry;
      shown = final?.caret ?? final?.selectionFocus ?? (final && samePagePlacement(first, final) ? shown : null);
      if (!shown) return !requireGeometry;
    }
    if (!scroller.current || !host.current) return false;
    check();
    scroller.current.scrollTop += host.current.getBoundingClientRect().top - scroller.current.getBoundingClientRect().top + shown.y * latest.current.zoom - 24;
    onReveal?.(first, shown);
    return true;
  }, [binding, host, scroller]);
  const showParagraphFlash = useCallback((rects: DocxEchoRect[], highlight: NonNullable<ScrollToParaIdOptions['highlight']>, nonce: number) => {
    if (nonce !== flashNonce.current || !rects.length) return;
    const color = highlight.color?.trim() || DEFAULT_PARAGRAPH_FLASH_COLOR;
    const duration = highlight.durationMs;
    const durationMs = duration != null && Number.isFinite(duration) && duration >= 0 ? duration : DEFAULT_PARAGRAPH_FLASH_DURATION_MS;
    clearTimeout(flashTimer.current);
    setParagraphFlash({ rects, color, durationMs, nonce });
    flashTimer.current = setTimeout(() => { flashTimer.current = undefined; setParagraphFlash(null); }, durationMs);
  }, []);
  const revealPosition = useCallback(async (current: PeerlessEditSessionBinding, position: number, checkVersion: () => void,
    onReveal?: (frame: PeerlessFrameGeometry, rect: DocxEchoRect) => void) => {
    const native = await loadRustDisplayListQueryEngine();
    checkVersion();
    const deadline = Date.now() + 30000;
    while (current === binding() && Date.now() < deadline) {
      checkVersion();
      const frame = current.viewStore.getSnapshot().geometry;
      if (!frame || !host.current || !scroller.current) return false;
      const queries = createDisplayListQueries({ pages: frame.pages.map(page => page.displayPage!).filter(Boolean) }, native);
      try {
        const rect = queries.anchorRect(position);
        const point = rect && createCanvasHostProjector(host.current, queries, latest.current.zoom).projectRect(rect);
        if (point) {
          checkVersion();
          scroller.current.scrollTop += host.current.getBoundingClientRect().top - scroller.current.getBoundingClientRect().top + point.y * latest.current.zoom - 24;
          onReveal?.(frame, point);
          return true;
        }
      } finally { queries.dispose(); }
      const page = frame.pages.find(({ displayPage }) => displayPage?.positionSpan &&
        displayPage.positionSpan[0] <= position && position <= displayPage.positionSpan[1]);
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
  }, [binding, controller, host, scroller]);
  const revealPartParagraph = useCallback(async (current: PeerlessEditSessionBinding, root: string,
    band: 'header' | 'footer' | 'footnote' | 'endnote', range: YrsStoryRange, version: string,
    check: () => void, highlight: ScrollToParaIdOptions['highlight'], nonce: number) => {
    const initial = current.viewStore.getSnapshot().geometry;
    if (initial?.layoutProvisional || initial?.documentVersion !== version) {
      await controller.ref.whenLayoutComplete();
      check();
    }
    const frame = current.viewStore.getSnapshot().geometry;
    if (!frame || frame.documentVersion !== version || !scroller.current) return false;
    const { layoutEpoch, layoutRevision } = frame;
    const readFrame = () => {
      const shown = current.viewStore.getSnapshot().geometry;
      return shown?.documentVersion === version && !shown.layoutProvisional &&
        shown.layoutEpoch === layoutEpoch && shown.layoutRevision === layoutRevision ? shown : null;
    };
    const isBand = band === 'header' || band === 'footer';
    const deadline = Date.now() + 30000;
    for (const { page } of frame.pages) {
      const pageOf = (shown: PeerlessFrameGeometry) => shown.pages[page.pageIndex]?.page.pageId === page.pageId
        ? shown.pages[page.pageIndex] : undefined;
      let shown = readFrame();
      if (!shown) return false;
      const displayPage = pageOf(shown)?.displayPage;
      if (displayPage?.unbuilt && (!isBand || displayPage.hfParts?.[band]) && current.setDisplayWindow) {
        if (Date.now() >= deadline) return false;
        const presented = new Promise<boolean>((resolve) => {
          const finish = (built: boolean) => { clearTimeout(timer); remove(); resolve(built); };
          const update = () => {
            try { check(); } catch { finish(false); return; }
            const next = readFrame();
            const built = next && pageOf(next)?.displayPage;
            if (!built || !built.unbuilt) finish(!!built);
          };
          const remove = controller.subscribe(update);
          const timer = setTimeout(() => finish(false), Math.max(0, deadline - Date.now()));
        });
        current.setDisplayWindow(page.pageIndex, page.pageIndex + 1);
        if (!await presented) return false;
        check();
        shown = readFrame();
      }
      if (!shown?.parts?.some(part => part.story === root && part.kind === band &&
        part.pageId === page.pageId && part.pageIndex === page.pageIndex)) continue;
      const highlights = highlight && range.end.offset > 0 ? await controller.readAt({ kind: 'rangeHighlights', expectVersion: version,
        expectFrameEpoch: shown.frameEpoch, expectLayoutRevision: layoutRevision, ranges: [range],
      }, version).catch(() => null) : null;
      check();
      const latestFrame = readFrame();
      const pageBox = latestFrame && pageOf(latestFrame);
      if (!scroller.current || !latestFrame || !pageBox) return false;
      scrollToPage(page.pageIndex + 1);
      if (highlight && highlights?.version === version && highlights.frameEpoch === latestFrame.frameEpoch &&
        highlights.layoutRevision === layoutRevision) {
        const box = pageBox.bounds;
        showParagraphFlash((highlights.rects[0] ?? []).flatMap(rect => rect.pageId === page.pageId && rect.width > 0 && rect.height > 0
          ? [{ x: box.x + rect.x, y: box.y + rect.y, width: rect.width, height: rect.height }] : []), highlight, nonce);
      }
      return true;
    }
    return false;
  }, [controller, scroller, scrollToPage, showParagraphFlash]);
  const scrollToParagraph = useCallback((paraId: string, options?: ScrollToParaIdOptions, story?: string, expectVersion?: string) => {
    const requestedStory = story ?? 'body';
    const highlight = requestedStory === 'body' || requestedStory.startsWith('body:') ? options?.highlight : undefined;
    const nonce = highlight ? ++flashNonce.current : flashNonce.current;
    return navigate(async (current, check) => {
      const identity = current.viewStore.getSnapshot().identity;
      const request = { kind: 'navigationTarget', story: requestedStory, paraId } as const;
      const target = await (expectVersion === undefined ? controller.read(request) : controller.readAt(request, expectVersion));
      check();
      if (current !== binding()) return false;
      const flashAt = (position: number, engine: Awaited<ReturnType<typeof loadRustDisplayListQueryEngine>> | undefined) =>
        highlight && ((frame: PeerlessFrameGeometry, caret: DocxEchoRect) => {
          if (nonce !== flashNonce.current) return;
          showParagraphFlash(paragraphFlashRects(frame, position, paraId, caret, engine), highlight, nonce);
        });
      if (typeof target !== 'string') {
        const engine = highlight ? await loadRustDisplayListQueryEngine().catch(() => undefined) : undefined;
        if (current !== binding()) return false;
        return revealSelection(current, { anchor: target.loc, focus: target.loc }, check, expectVersion === undefined, flashAt(target.position, engine));
      }
      if (story !== undefined || expectVersion !== undefined || typeof paraId !== 'string') return false;
      const view = current.viewStore.getSnapshot();
      const version = workerDocumentVersion(view);
      try {
        const { check: checkVersion } = atVersion(version);
        const checkFallback = () => {
          const latestView = current.viewStore.getSnapshot();
          if (current !== binding() || !sameShellValue(identity, latestView.identity) || latestView.version !== view.version) {
            throw new WorkerReadSupersededError('Paragraph lookup was superseded');
          }
          checkVersion();
        };
        checkFallback();
        const { paragraphs } = await controller.readAt({ kind: 'paragraphIdentities' }, version);
        checkFallback();
        const match = paragraphs.find(({ session }) => session?.paraId === paraId)?.session;
        if (!match) return false;
        const { stories } = await controller.readAt({ kind: 'listStories' }, version);
        checkFallback();
        const owner = stories.find(candidate => candidate.story === match.story);
        const root = stories.find(candidate => candidate.story === owner?.root);
        if (!root || root.kind === 'other') return false;
        const range = await controller.readAt({ kind: 'paragraphTarget', story: root.story, paraId, expectVersion: version }, version);
        checkFallback();
        if (!range || !Number.isFinite(range.anchor) || range.anchor < 0) return false;
        if (root.kind === 'body') {
          const engine = highlight ? await loadRustDisplayListQueryEngine().catch(() => undefined) : undefined;
          checkFallback();
          const flash = flashAt(range.anchor, engine);
          const loc = { story: match.story, paraId, offset: 0 };
          if (paragraphs.filter(({ session }) => session?.story === loc.story && session.paraId === paraId).length > 1) {
            return await revealPosition(current, range.anchor, checkFallback, flash);
          }
          return await revealSelection(current, { anchor: loc, focus: loc }, checkFallback, true, flash);
        }
        if (root.kind === 'header' || root.kind === 'footer' || root.kind === 'footnote' || root.kind === 'endnote') {
          return await revealPartParagraph(current, root.story, root.kind, { story: match.story,
            start: { paraId, offset: 0 }, end: { paraId, offset: range.head - range.anchor },
          }, version, checkFallback, highlight, nonce);
        }
        return false;
      } catch { return false; }
    }, expectVersion);
  }, [atVersion, binding, controller, navigate, revealPartParagraph, revealPosition, revealSelection, showParagraphFlash]);
  const scrollToBookmark = useCallback((name: string, story = 'body') => navigate(async current => {
    const target = await controller.read({ kind: 'bookmarkTarget', story, name });
    if (!target || typeof target === 'string' || current !== binding()) return false;
    return revealSelection(current, { anchor: target.loc, focus: target.loc });
  }), [binding, controller, navigate, revealSelection]);
  /** Selects the first range a comment or revision anchors and scrolls its start into view; false when it does not exist. */
  const scrollToReviewTarget = useCallback((target: DocxReviewTarget) => navigate(async current => {
    const range = (await controller.read({ kind: 'reviewTarget', target }))?.ranges[0];
    if (!range || current !== binding()) return false;
    return revealSelection(current, { anchor: { story: range.story, ...range.start }, focus: { story: range.story, ...range.end } });
  }), [binding, controller, navigate, revealSelection]);
  const revealParagraph = useCallback(async (paraId: string, story: string, focus = false, expectVersion?: string) => {
    if (focus) return scrollToParagraph(paraId, undefined, story, expectVersion);
    const { current, check: checkVersion } = atVersion(expectVersion);
    if (!current || !host.current || !scroller.current) return false;
    const request = { kind: 'navigationTarget', story, paraId } as const;
    const target = await (expectVersion === undefined ? controller.read(request) : controller.readAt(request, expectVersion));
    checkVersion();
    if (typeof target === 'string' || current !== binding()) return false;
    return revealPosition(current, target.position, checkVersion);
  }, [atVersion, binding, controller, host, revealPosition, scroller, scrollToParagraph]);
  return { showOutline, setShowOutline, headings, pageInfo, readCurrentPage, scrollToPage, scrollToParagraph, scrollToBookmark, scrollToReviewTarget, revealParagraph, paragraphFlash };
}
