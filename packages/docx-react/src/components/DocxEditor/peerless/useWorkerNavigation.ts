import { useCallback, useEffect, useLayoutEffect, useRef, useState, type RefObject } from 'react';
import type { DocxEditorProps } from '../../DocxEditor';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { WorkerReadSupersededError, type createPeerlessShellController } from './shellController';
import { workerDocumentVersion } from './workerPluginGeometry';
import type { PeerlessFrameGeometry } from './viewStore';
import { workerPageAtViewport } from './pageNavigation';
import { sameShellValue } from './shellSnapshot';
import type { DocxCommandSelection, DocxEchoRect, DocxOutlineHeading, DocxReviewTarget } from '@betteroffice/docx/yrs';
import { createDisplayListQueries, loadRustDisplayListQueryEngine } from '@betteroffice/docx/layout/render';
import { createCanvasHostProjector } from '@betteroffice/docx/plugin-api/RenderedDomContext';
import { DEFAULT_PARAGRAPH_FLASH_COLOR, DEFAULT_PARAGRAPH_FLASH_DURATION_MS, type ScrollToParaIdOptions } from '@betteroffice/docx/utils';

const samePoint = (a: DocxCommandSelection['anchor'], b: DocxCommandSelection['anchor']) =>
  a.story === b.story && a.paraId === b.paraId && a.offset === b.offset;
const samePosition = (shown: DocxCommandSelection | null | undefined, ours: DocxCommandSelection) =>
  !!shown && samePoint(shown.anchor, ours.anchor) && samePoint(shown.focus, ours.focus);
const samePagePlacement = (a: PeerlessFrameGeometry, b: PeerlessFrameGeometry) => a.layoutRevision === b.layoutRevision &&
  a.layoutEpoch === b.layoutEpoch && a.rasterScale === b.rasterScale && a.documentWidth === b.documentWidth;
const bands = ['header', 'footer'] as const;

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
  const navigation = useRef(0);
  const cancelPartFlash = useRef<(() => void) | undefined>(undefined);
  const beginNavigation = useCallback(() => {
    cancelPartFlash.current?.();
    return ++navigation.current;
  }, []);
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
    return () => { beginNavigation(); unsubscribe(); clear(); };
  }, [beginNavigation, controller]);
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
  const scrollPage = useCallback((number: number) => {
    if (!Number.isInteger(number) || number < 1) return;
    const page = controller.getSnapshot().view?.geometry?.pages.find(({ page }) => page.pageIndex + 1 === number);
    const element = scroller.current;
    if (!page || !element) return;
    element.scrollTop += (host.current?.getBoundingClientRect().top ?? 0) - element.getBoundingClientRect().top + page.bounds.y * latest.current.zoom;
  }, [controller, host, scroller]);
  const scrollToPage = useCallback((number: number) => {
    beginNavigation();
    scrollPage(number);
  }, [beginNavigation, scrollPage]);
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
  const navigate = useCallback(async (operation: (current: PeerlessEditSessionBinding, check: () => void, attempt: number) => Promise<boolean>, expectVersion?: string) => {
    const attempt = beginNavigation();
    const { current, check } = atVersion(expectVersion);
    if (!current || controller.getSnapshot().status !== 'ready') return false;
    const identity = current.viewStore.getSnapshot().identity;
    const isCurrent = () => current === binding() && controller.getSnapshot().status === 'ready' &&
      identity.session === current.viewStore.getSnapshot().identity.session && identity.incarnation === current.viewStore.getSnapshot().identity.incarnation &&
      identity.epoch === current.viewStore.getSnapshot().identity.epoch;
    try { const revealed = await operation(current, check, attempt); check(); return isCurrent() && revealed; }
    catch (error) {
      if (expectVersion !== undefined) throw error;
      if (error instanceof WorkerReadSupersededError) return false;
      if (error && typeof error === 'object' && 'code' in error && error.code === 'disposed' &&
        !isCurrent()) return false;
      throw error;
    }
  }, [atVersion, beginNavigation, binding, controller]);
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
  const scrollToParagraph = useCallback((paraId: string, options?: ScrollToParaIdOptions, story?: string, expectVersion?: string) => {
    const requestedStory = story ?? 'body';
    const highlight = requestedStory === 'body' || requestedStory.startsWith('body:') ? options?.highlight : undefined;
    const nonce = highlight ? ++flashNonce.current : flashNonce.current;
    const flash = (rects: DocxEchoRect[]) => {
      if (!highlight || nonce !== flashNonce.current || !rects.length) return;
      const color = highlight.color?.trim() || DEFAULT_PARAGRAPH_FLASH_COLOR;
      const duration = highlight.durationMs;
      const durationMs = duration != null && Number.isFinite(duration) && duration >= 0 ? duration : DEFAULT_PARAGRAPH_FLASH_DURATION_MS;
      clearTimeout(flashTimer.current);
      setParagraphFlash({ rects, color, durationMs, nonce });
      flashTimer.current = setTimeout(() => { flashTimer.current = undefined; setParagraphFlash(null); }, durationMs);
    };
    return navigate(async (current, check, attempt) => {
      const request = { kind: 'navigationTarget', story: requestedStory, paraId } as const;
      const target = await (expectVersion === undefined ? controller.read(request) : controller.readAt(request, expectVersion));
      check();
      if (current !== binding()) return false;
      const revealBody = async (resolved: Exclude<typeof target, string>, checkLookup?: () => void) => {
        const engine = highlight ? await loadRustDisplayListQueryEngine().catch(() => undefined) : undefined;
        checkLookup?.();
        if (current !== binding()) return false;
        return revealSelection(current, { anchor: resolved.loc, focus: resolved.loc }, checkLookup ?? check, expectVersion === undefined,
          highlight && ((frame, caret) => {
            checkLookup?.();
            if (nonce === flashNonce.current) flash(paragraphFlashRects(frame, resolved.position, paraId, caret, engine));
          }));
      };
      if (typeof target !== 'string') return revealBody(target);
      if (target === 'ambiguous-target' || story !== undefined || expectVersion !== undefined || typeof paraId !== 'string') return false;

      const view = current.viewStore.getSnapshot();
      const version = workerDocumentVersion(view);
      const lookupIsCurrent = () => {
        const snapshot = controller.getSnapshot();
        const latestView = snapshot.view;
        return attempt === navigation.current && current === binding() && snapshot.status === 'ready' && !!latestView &&
          latestView.version === view.version && sameShellValue(latestView.identity, view.identity) && workerDocumentVersion(latestView) === version;
      };
      const checkLookup = () => {
        if (!lookupIsCurrent()) throw new WorkerReadSupersededError('Paragraph lookup was superseded');
      };
      checkLookup();
      const { paragraphs } = await controller.readAt({ kind: 'paragraphIdentities' }, version);
      checkLookup();
      const match = paragraphs.find(({ session }) => session?.paraId === paraId)?.session;
      if (!match) return false;
      if (match.story.startsWith('body:')) {
        const child = await controller.readAt({ kind: 'navigationTarget', story: match.story, paraId }, version);
        checkLookup();
        return typeof child !== 'string' && revealBody(child, checkLookup);
      }
      if (!match.story.startsWith('hf:')) return false;
      const [part] = await controller.readAt({ kind: 'anchorTargets', targets: [{ kind: 'paragraph', paragraph: match }] }, version);
      checkLookup();
      if (!part?.ok || !part.rIds) return false;
      const [range] = part.ranges;
      const engine = highlight && range && range.from < range.to
        ? await loadRustDisplayListQueryEngine().catch(() => undefined) : undefined;
      checkLookup();
      const frame = current.viewStore.getSnapshot().geometry;
      if (!frame || frame.layoutProvisional || frame.documentVersion !== version || !scroller.current) return false;
      const rIds = new Set(part.rIds);
      for (const { page, displayPage } of frame.pages) {
        const band = bands.find(kind => rIds.has(displayPage?.[kind]?.rId ?? displayPage?.hfParts?.[kind] ?? ''));
        if (!band) continue;
        checkLookup();
        scrollPage(page.pageIndex + 1);
        if (engine && range) {
          const deadline = performance.now() + 2000;
          const finish = () => { clearTimeout(timer); remove(); cancelPartFlash.current = undefined; };
          const update = () => {
            const shown = current.viewStore.getSnapshot().geometry;
            const box = shown?.pages[page.pageIndex];
            if (!lookupIsCurrent() || performance.now() >= deadline || !shown || shown.documentVersion !== version || shown.layoutProvisional ||
              shown.layoutEpoch !== frame.layoutEpoch || shown.layoutRevision !== frame.layoutRevision || !box || box.page.pageId !== page.pageId) {
              finish();
              return;
            }
            if (box.displayPage?.unbuilt) return;
            finish();
            const built = box.displayPage;
            const rId = built?.[band]?.rId;
            if (!built || !rId || !rIds.has(rId)) return;
            const queries = createDisplayListQueries({ pages: [built] }, engine);
            try {
              const rects = queries.hfRangeRects(band, rId, range.from, range.to)
                .filter(rect => rect.width > 0 && rect.height > 0)
                .map(rect => ({ x: box.bounds.x + rect.x, y: box.bounds.y + rect.y, width: rect.width, height: rect.height }));
              if (lookupIsCurrent()) flash(rects);
            } finally { queries.dispose(); }
          };
          const timer = setTimeout(finish, 2000);
          const remove = controller.subscribe(update);
          cancelPartFlash.current = finish;
          update();
        }
        return true;
      }
      return false;
    }, expectVersion);
  }, [binding, controller, navigate, revealSelection, scrollPage, scroller]);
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
    beginNavigation();
    const { current, check: checkVersion } = atVersion(expectVersion);
    if (!current || !host.current || !scroller.current) return false;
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
      const queries = createDisplayListQueries({ pages: frame.pages.map(page => page.displayPage!).filter(Boolean) }, native);
      try {
        const rect = queries.anchorRect(target.position);
        const point = rect && createCanvasHostProjector(host.current, queries, latest.current.zoom).projectRect(rect);
        if (point) {
          checkVersion();
          scroller.current.scrollTop += host.current.getBoundingClientRect().top - scroller.current.getBoundingClientRect().top + point.y * latest.current.zoom - 24;
          return true;
        }
      } finally { queries.dispose(); }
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
  }, [atVersion, beginNavigation, binding, controller, host, scroller, scrollToParagraph]);
  return { showOutline, setShowOutline, headings, pageInfo, readCurrentPage, scrollToPage, scrollToParagraph, scrollToBookmark, scrollToReviewTarget, revealParagraph, paragraphFlash };
}
