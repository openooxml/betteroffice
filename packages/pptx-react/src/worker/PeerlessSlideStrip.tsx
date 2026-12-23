import { peerlessProposalFrameSource } from './peerlessFrameSource';
import { AsyncProposalSlideStrip } from '../components/ProposalSlideStrip';
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import type { CSSProperties } from 'react';
import { useContextMenu } from '@betteroffice/shared/react-toolbar/ContextMenu';
import { pptxContextMenuEntries } from '../contextMenu/menus';
import type { PptxCommandStore } from '../commands/types';
import { pptxCommandController } from '../commands/createPptxCommandStore';
import { inPluginChrome, pluginEventStore } from '../commands/pluginEvents';
import type { SlideFit } from '../fitSlideScale';
import { useTranslation } from '../i18n';
import { useMenuTranslation } from '../i18n/useMenuTranslation';
import { slideActionStyles } from '../components/editorChromeStyles';
import type { PeerlessConfirmedFrame, PeerlessViewSnapshot } from './peerlessViewStore';
import { peerlessDeleteSlide, peerlessInsertSlide, peerlessMoveSlide } from './peerlessSlideCommands';
import { activatePeerlessSlide, jumpPeerlessSlide, peerlessSlideKeyJump } from './peerlessNavigation';
import { slideTitle } from './slideMirror';
import { takeClipboardGesture } from '@betteroffice/shared/keyboard/nativeGesture';
import { peerlessPainterFactories, type PeerlessPresentation } from './usePeerlessPresentation';

const SLIDE_PREVIEW_SETTLE_MS = 400;

type StripOrientation = 'vertical' | 'horizontal';

function afterNextPaint(callback: () => void): () => void {
  let timer: number | undefined;
  const frame = window.requestAnimationFrame(() => { timer = window.setTimeout(callback, 0); });
  return () => { window.cancelAnimationFrame(frame); if (timer !== undefined) window.clearTimeout(timer); };
}

function useSettledPreview(frame: PeerlessConfirmedFrame | null | undefined, active: boolean, run: PeerlessPresentation) {
  const [preview, setPreview] = useState({ run, active, source: frame, frame, activating: false });
  const latest = useRef({ run, frame });
  const slideId = frame?.frame.slideId;
  useEffect(() => {
    if (!active) return;
    const update = () => {
      const next = run.store.getSnapshot().confirmed;
      if (next?.frame.slideId === slideId) latest.current = { run, frame: next };
    };
    update();
    return run.store.subscribePresentation(update);
  }, [run, active, slideId]);
  let settled = preview;
  if (preview.run !== run || preview.active !== active || preview.source !== frame) {
    const departing = latest.current.run === run && preview.active && !active ? latest.current.frame : null;
    const next = departing && (!frame || departing.frame.slideRevision > frame.frame.slideRevision) ? departing : frame;
    const activating = preview.run === run && active && !preview.active;
    settled = { run, active, source: frame, activating,
      frame: activating ? preview.frame : preview.run !== run || preview.active !== active || !active || !preview.frame ? next : preview.frame };
    setPreview(settled);
  }
  useEffect(() => {
    if (!settled.activating) return;
    return afterNextPaint(() => {
      setPreview((value) => value.run === run && value.active && value.source === frame && value.activating
        ? { ...value, frame, activating: false } : value);
    });
  }, [settled.activating, frame, run]);
  useEffect(() => {
    if (!active || settled.activating || settled.frame === frame || !run.current || run.failure) return;
    let alive = true;
    const timer = window.setTimeout(() => {
      if (!alive || !run.current || run.failure || run.store.getSnapshot().confirmed !== frame) return;
      setPreview((value) => value.run === run && value.active && value.source === frame ? { ...value, frame } : value);
    }, SLIDE_PREVIEW_SETTLE_MS);
    return () => { alive = false; window.clearTimeout(timer); };
  }, [frame, active, run, settled.frame]);
  return settled.frame;
}

const Preview = memo(function Preview({ frame, run, fit, previewFit, current }: {
  frame: PeerlessConfirmedFrame; run: PeerlessPresentation; fit: SlideFit;
  previewFit(frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null;
  current(token: SlideFit, run: PeerlessPresentation): boolean;
}) {
  const canvas = useRef<HTMLCanvasElement>(null);
  const latest = useRef({ previewFit, current });
  latest.current = { previewFit, current };
  const resume = useRef<((current: () => boolean) => Promise<void>) | null>(null);
  useEffect(() => {
    const valid = () => {
      const token = latest.current.previewFit(frame, run);
      return Boolean(token && token.scale === fit.scale && token.dpr === fit.dpr && latest.current.current(token, run));
    };
    if (!canvas.current) return;
    const painter = peerlessPainterFactories.frame(canvas.current, { ...fit, images: run.thumbnailImages ?? run.images,
      retainLayers: false, current: valid, fontCoverage: run.fontCoverage?.thumbnails });
    const view: PeerlessViewSnapshot = { confirmed: frame, selection: null, focused: false, caret: null,
      selectionRects: [], composition: null, echo: null, activeLine: null, activeContextBytes: 0,
      pending: [], waitingInputCount: 0, appliedThroughSeq: frame.frame.coversThroughSeq,
      presentedThroughSeq: frame.frame.coversThroughSeq,
      editState: { readOnly: true, canUndo: false, canRedo: false,
        toolbar: { target: null, storedMarks: {}, formatting: null, alignment: null,
          hyperlink: null, table: null, canEditText: false } },
      thumbnails: new Map(), dirtyThumbnailIds: new Set<string>() };
    let alive = true;
    const paint = () => {
      painter.paintFrame(frame, view);
      const completion = painter.whenPainted();
      return completion.then((painted) => {
        if (painted && alive && painter.whenPainted() === completion) painter.freeze();
      });
    };
    void paint().catch(() => {});
    resume.current = async (current) => {
      const completion = painter.whenPainted();
      if (!await completion && current() && valid() && painter.whenPainted() === completion) await paint();
    };
    return () => { alive = false; resume.current = null; painter.dispose(); };
  }, [frame, run, fit.scale, fit.dpr]);
  useEffect(() => {
    let alive = true;
    void resume.current?.(() => alive).catch(() => {});
    return () => { alive = false; };
  }, [frame, run, fit.scale, fit.dpr, fit.generation]);
  return <canvas ref={canvas} style={{ width: 128, display: 'block' }} aria-hidden="true" />;
});

const Slide = memo(function Slide({ id, name, index, total, active, disabled, frame, run, previewFit, current, onNavigate, orientation }: {
  id: string; name: string | null; index: number; total: number; active: boolean; disabled: boolean;
  frame: PeerlessConfirmedFrame | null | undefined; run: PeerlessPresentation;
  orientation: StripOrientation;
  previewFit(frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null;
  current(token: SlideFit, run: PeerlessPresentation): boolean;
  onNavigate(): void;
}) {
  const { t } = useTranslation();
  const settled = useSettledPreview(frame, active, run);
  const fit = useMemo(() => settled ? previewFit(settled, run) : null, [settled, run, previewFit]);
  const counter = { current: index + 1, total };
  const title = frame ? slideTitle(frame.displayList) : name;
  return <button type="button" disabled={disabled}
    data-slide-id={id}
    aria-label={title ? t('a11y.slideWithTitle', { ...counter, title }) : t('slides.canvasLabel', counter)}
    aria-current={active ? 'page' : undefined} style={active ? styles.activeSlide : styles.slide}
    draggable={!run.store.getSnapshot().editState.readOnly}
    onDragStart={(event) => event.dataTransfer.setData('text/plain', id)}
    onDragOver={(event) => event.preventDefault()}
    onDrop={(event) => {
      event.preventDefault();
      const source = event.dataTransfer.getData('text/plain');
      if (run.client.state.slides.some((slide) => slide.id === source)) void peerlessMoveSlide(run, source, index).catch(() => {});
    }}
    onPointerDown={(event) => {
      if (event.isPrimary !== false && event.button === 0 && !active && !disabled) run.prerenderSlide?.(id);
    }}
    onPointerCancel={() => run.dropPrerender?.()}
    onPointerLeave={() => run.dropPrerender?.()}
    onKeyDown={(event) => {
      if (event.altKey) {
        if (!['ArrowUp', 'ArrowDown'].includes(event.key)) return;
        event.preventDefault();
        const next = index + (event.key === 'ArrowUp' ? -1 : 1);
        if (next >= 0 && next < run.client.state.slides.length) void peerlessMoveSlide(run, id, next).catch(() => {});
        return;
      }
      const jump = peerlessSlideKeyJump(event, orientation);
      if (!jump || event.defaultPrevented || event.currentTarget.ownerDocument.activeElement !== event.currentTarget) return;
      event.preventDefault();
      const target = jumpPeerlessSlide(run, jump, id);
      if (target === null) return;
      const buttons = event.currentTarget.closest('aside')?.querySelectorAll<HTMLButtonElement>('button[data-slide-id]');
      if (buttons) [...buttons].find((button) => button.dataset.slideId === target)?.focus();
    }}
    onClick={() => {
      const presented = !active && run.presentPrerendered?.(id) === true;
      const activation = activatePeerlessSlide(run, id).catch(() => {});
      if (presented) void activation.then(() => run.settlePrerendered?.(id));
      onNavigate();
    }}>
    <span style={styles.number}>{index + 1}</span>
    <span style={styles.preview}>
      {settled && fit ? <Preview frame={settled} run={run} fit={fit} previewFit={previewFit} current={current} /> : <span style={styles.title}>{name ?? t('slides.fallbackTitle', { number: index + 1 })}</span>}
    </span>
  </button>;
});

function SlideActions({ run, active, disabled }: { run: PeerlessPresentation; active?: string; disabled: boolean }) {
  const { t } = useTranslation();
  const subscribe = useCallback((listener: () => void) => run.store.subscribeEditState(listener), [run]);
  const snapshot = useCallback(() => run.store.getSnapshot().editState.readOnly, [run]);
  const readOnly = useSyncExternalStore(subscribe, snapshot, snapshot);
  return readOnly ? null : <div style={slideActionStyles.row}>
    <button type="button" disabled={disabled} style={actionButton(disabled)} onClick={() => { void peerlessInsertSlide(run).catch(() => {}); }}>{t('toolbar.addSlide')}</button>
    <button type="button" disabled={disabled || !active} style={actionButton(disabled || !active)} onClick={() => { if (active) void peerlessDeleteSlide(run, active).catch(() => {}); }}>{t('toolbar.deleteSlide')}</button>
  </div>;
}

export const PeerlessSlideStrip = memo(function PeerlessSlideStrip({ run, commands, onPicturePaste, previewFit, current, onNavigate, proposalId, previewSlideId, onPreviewSlide, orientation = 'vertical' }: {
  run: PeerlessPresentation; commands: PptxCommandStore; onPicturePaste?: (event: ClipboardEvent) => boolean; previewFit(frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null;
  current(token: SlideFit, run: PeerlessPresentation): boolean;
  onNavigate(): void;
  proposalId?: string | null;
  previewSlideId?: string | null;
  onPreviewSlide?(slideId: string): void;
  orientation?: StripOrientation;
}) {
  const { store, client } = run;
  const { t } = useMenuTranslation();
  const strip = useRef<HTMLElement>(null);
  const subscribeMenu = useCallback((listener: () => void) => {
    const releases = [commands.subscribe(listener), store.subscribePresentation(listener)];
    return () => { for (const release of releases) release(); };
  }, [commands, store]);
  const contextMenu = useContextMenu({
    surface: strip,
    subscribe: subscribeMenu,
    keyboardPoint() {
      const button = strip.current?.ownerDocument.activeElement;
      const bounds = button instanceof HTMLElement && strip.current?.contains(button) ? button.getBoundingClientRect() : null;
      return bounds ? { x: bounds.left, y: bounds.bottom } : null;
    },
    resolve(request) {
      if (proposalId || !run.current || request.target instanceof Element && request.target.closest('[role="menu"]')) return null;
      const button = request.target instanceof Element ? request.target.closest<HTMLButtonElement>('button[data-slide-id]') : null;
      const slideId = button?.dataset.slideId;
      if (!button || button.disabled || !slideId) return null;
      pptxCommandController(commands)?.refresh();
      button.focus({ preventScroll: true });
      if (run.store.getSnapshot().confirmed?.frame.slideId !== slideId)
        void activatePeerlessSlide(run, slideId).catch(() => {});
      return { label: t('contextMenu.slide'), entries: () => {
        const entries = pptxContextMenuEntries('slide', commands, t);
        return run.store.getSnapshot().confirmed?.frame.slideId === slideId ? entries
          : entries.map((entry) => entry.kind === 'item' ? { ...entry, disabled: true } : entry);
      } };
    },
  });
  useEffect(() => contextMenu.close(), [run, proposalId, contextMenu.close]);
  const subscribe = useCallback((listener: () => void) => {
    const offStructure = store.subscribeStructure(listener);
    const offPresentation = store.subscribePresentation(listener);
    return () => { offStructure(); offPresentation(); };
  }, [store]);
  const snapshot = useMemo(() => {
    let previous: { active: string | undefined; disabled: boolean; slides: { id: string; name: string | null;
      frame: PeerlessConfirmedFrame | null | undefined }[] } | undefined;
    return () => {
      const view = store.getSnapshot();
      const active = view.confirmed?.frame.slideId;
      const disabled = !run.current || Boolean(run.failure);
      const slides = client.state.slides.map((slide) => ({ id: slide.id, name: slide.name,
        frame: slide.id === active ? view.confirmed : view.thumbnails.get(slide.id) }));
      if (previous && previous.active === active && previous.disabled === disabled && previous.slides.length === slides.length &&
        slides.every((slide, index) => slide.id === previous!.slides[index]!.id &&
          slide.name === previous!.slides[index]!.name && slide.frame === previous!.slides[index]!.frame)) return previous;
      previous = { active, disabled, slides };
      return previous;
    };
  }, [store, client, run]);
  const view = useSyncExternalStore(subscribe, snapshot, snapshot);
  const horizontal = orientation === 'horizontal';
  const revealSlide = useCallback((button: HTMLButtonElement | null) => {
    const scroller = button?.closest('aside');
    if (!button || !scroller) return;
    const thumbnail = button.getBoundingClientRect();
    const viewport = scroller.getBoundingClientRect();
    const start = horizontal ? thumbnail.left - viewport.left : thumbnail.top - viewport.top;
    const end = horizontal ? thumbnail.right - viewport.left - scroller.clientWidth
      : thumbnail.bottom - viewport.top - scroller.clientHeight;
    const delta = start < 0 ? start : Math.max(0, end);
    if (!delta) return;
    if (horizontal) scroller.scrollLeft += delta;
    else scroller.scrollTop += delta;
  }, [horizontal]);
  const activeIndex = view.slides.findIndex((slide) => slide.id === view.active);
  useLayoutEffect(() => {
    revealSlide(strip.current?.querySelector<HTMLButtonElement>('button[aria-current="page"]') ?? null);
  }, [activeIndex, view.active, proposalId, revealSlide, run]);
  const readStrip = useCallback((id: string) => client.access!('proposalSlideStrip', id), [client, view]);
  const loadProposalSlide = useCallback((slideId: string) => peerlessProposalFrameSource(run, proposalId!, slideId), [run, proposalId, view]);
  return <div data-pptx-slide-strip="" style={horizontal ? { ...styles.strip, ...styles.horizontalStrip } : styles.strip}>
    <aside ref={strip} style={horizontal ? styles.horizontalThumbnails : styles.verticalThumbnails} aria-label={t('slides.panelLabel')}
      onPaste={(event) => {
        const target = event.target instanceof Element ? event.target : null;
        const focused = (event.currentTarget.getRootNode() as Document | ShadowRoot).activeElement;
        if (event.defaultPrevented || !target || !event.currentTarget.contains(target) ||
          !focused?.matches('button[data-slide-id]') || !event.currentTarget.contains(focused) || pluginEventStore(event.nativeEvent) ||
          [target, focused].some((element) => inPluginChrome(element) || element.closest('textarea, input, select, [contenteditable]')) ||
          takeClipboardGesture(focused) !== null) return;
        onPicturePaste?.(event.nativeEvent);
      }}>
      {proposalId && onPreviewSlide ? <AsyncProposalSlideStrip id={proposalId} read={readStrip}
        load={loadProposalSlide} fontCoverage={run.fontCoverage?.thumbnails}
        selectedSlideId={previewSlideId ?? view.active} onSelect={onPreviewSlide} horizontal={horizontal} activeButtonRef={revealSlide} />
        : view.slides.map((slide, index) => <Slide key={slide.id} {...slide} index={index} total={view.slides.length} active={slide.id === view.active}
        disabled={view.disabled} run={run} previewFit={previewFit} current={current} onNavigate={onNavigate} orientation={orientation} />)}
    </aside><SlideActions run={run} active={view.active} disabled={view.disabled} />{contextMenu.element}</div>;
});

function actionButton(disabled: boolean): CSSProperties {
  return disabled ? { ...slideActionStyles.button, opacity: 0.5, cursor: 'default' } : slideActionStyles.button;
}

const styles: Record<string, CSSProperties> = {
  strip: { width: 184, display: 'flex', flexDirection: 'column', padding: '14px 10px', background: '#eef1f5',
    borderRight: '1px solid #d8dee9', boxSizing: 'border-box' },
  horizontalStrip: { gridRow: 2, width: 'auto', padding: '8px 10px', borderRight: 0, borderTop: '1px solid #d8dee9' },
  verticalThumbnails: { overflowY: 'auto', flex: 1 },
  horizontalThumbnails: { display: 'grid', gridAutoFlow: 'column', gridAutoColumns: '164px', alignItems: 'start',
    gap: 8, overflowX: 'auto', overflowY: 'hidden', flex: 1 },
  slide: { display: 'flex', alignItems: 'flex-start', gap: 6, width: '100%', marginBottom: 12, padding: 4,
    border: '2px solid transparent', borderRadius: 5, background: 'transparent', cursor: 'pointer' },
  activeSlide: { display: 'flex', alignItems: 'flex-start', gap: 6, width: '100%', marginBottom: 12, padding: 4,
    border: '2px solid #325ee6', borderRadius: 5, background: 'transparent', cursor: 'pointer' },
  number: { width: 18, flex: '0 0 auto', paddingTop: 3, fontSize: 11, color: '#647087', textAlign: 'right' },
  preview: { display: 'flex', alignItems: 'center', justifyContent: 'center', minWidth: 0, background: '#ffffff',
    boxShadow: '0 1px 4px rgba(20, 31, 50, 0.16)' },
  title: { padding: 8, fontSize: 9, lineHeight: 1.25, color: '#39445a', textAlign: 'center' },
};
