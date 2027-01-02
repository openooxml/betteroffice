import { ConnectionEnded } from '@betteroffice/shared/ConnectionEnded';
import { usePluginGestures } from '@betteroffice/shared/plugin-host/usePluginGestures';
import { useAutosave } from '@betteroffice/shared/autosave/useAutosave';
import { useEditorRef } from '@betteroffice/shared/editorRef';
import { isEngineLoadError } from '@betteroffice/shared/office-session/engineLoad';
import { initialPptxZoom } from '../initialPptxZoom';
import { useCallback, useEffect, useInsertionEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react';
import type { CSSProperties, MouseEvent, PointerEvent, RefObject } from 'react';
import { indexGeometry, transformedRect } from '@betteroffice/pptx/worker';
import { passedDragThreshold, slidePoint } from '../interactions';
import type { Proposal, ShapeRect, SlideDisplayList, SlidePrimitive, TextLinkTarget } from '@betteroffice/pptx';
import { usePeerlessCommandBinding } from '../commands/usePeerlessCommandBinding';
import { PptxCommandContext } from '../commands/PptxCommandProvider';
import type { PptxCommandStore } from '../commands/types';
import { usePeerlessInsertion, peerlessInsertionOrigin, type PeerlessInsertionOrigin } from './usePeerlessInsertion';
import { PeerlessImagePicker } from './PeerlessImagePicker';
import { fitSlideScale, type SlideFit } from '../fitSlideScale';
import type { PptxAsyncEditorInternalProps } from '../PptxEditor';
import { EditorToolbar } from '../components/EditorToolbar';
import { PresentButton } from '../components/PresentButton';
import { ProposalsButton } from '../components/ProposalsButton';
import { EditorChromeContext, HiddenToolbarCommandsContext, useHiddenToolbarCommands } from '../components/EditorToolbarContext';
import { useToolbarButtonRef } from '../components/useToolbarButtonRef';
import type { TranslationKey } from '@betteroffice/pptx-i18n';
import { useTranslation } from '../i18n';
import { pptxCommandController } from '../commands/createPptxCommandStore';
import { useCommandShortcuts } from '../commands/useCommandShortcuts';
import { isKeyReleasedFromInput, takeClipboardGesture } from '@betteroffice/shared/keyboard/nativeGesture';
import { useDocumentLayoutEffect } from '@betteroffice/shared/documentEffect';
import { inPluginChrome, pluginEventStore } from '../commands/pluginEvents';
import { PluginDock, useDockArea } from '../plugins/PluginPanels';
import { PluginOverlays } from '../plugins/PluginOverlays';
import { usePeerlessPluginHost } from './usePeerlessPluginHost';
import { PeerlessSlideStrip } from './PeerlessSlideStrip';
import { invalidateCommandFrameCanvas } from './commandFrameRasters';
import { PeerlessNotes } from './PeerlessNotes';
import { PeerlessRecovery } from './PeerlessRecovery';
import { PresentationFailure } from '../components/PresentationFailure';
import { peerlessClipboard } from './peerlessClipboard';
import { capturePeerlessPicturePaste, pastePeerlessPictures } from './peerlessPicturePaste';
import { PeerlessReview, type PeerlessReviewState } from './PeerlessReview';
import { peerlessExportPng } from './peerlessFrameSource';
import { PeerlessPresence } from './PeerlessPresence';
import { peerlessObjectCommand } from './peerlessObjectCommands';
import { createPeerlessReplica, retirePeerlessReplica } from './peerlessCollaboration';
import { navigatePeerlessSlide } from './peerlessNavigation';
import { peerlessHistoryKey } from './peerlessHistory';
import { PeerlessCaret } from './PeerlessCaret';
import { PeerlessTextInput } from './PeerlessTextInput';
import { PeerlessSlideAnnouncer, PeerlessSlideMirror } from './PeerlessSlideMirror';
import { followSlideLink, resolveSlideLink, slideLinkAt, type LinkClickHandler } from './slideLinks';
import { sameSlideLink, slideObjectName, slideTitle } from './slideMirror';
import { peerlessKnownState, type PeerlessConfirmedFrame } from './peerlessViewStore';
import { usePeerlessPresentation, type PeerlessPresentation } from './usePeerlessPresentation';
import { createPeerlessEditorApi, notifyingSaveApi, type PptxAsyncEditorApi } from './createPeerlessEditorApi';
import { usePeerlessTextSelection } from './usePeerlessTextSelection';
import { PeerlessResizeHandles, PeerlessShapeOverlay } from './PeerlessShapeOverlay';
import { PlaceholderGuides } from '../components/PlaceholderGuides';
import { usePeerlessShapeGestures, type PeerlessShapePreviewStore } from './usePeerlessShapeGestures';
import { usePeerlessContextMenu } from './usePeerlessContextMenu';
import { PeerlessShapeResizePreview } from './PeerlessShapeResizePreview';
import { usePptxPinchZoom } from '../usePptxPinchZoom';
import { MAX_ZOOM, MIN_ZOOM } from '../commands/evaluate';

const hasLinks = new WeakMap<SlideDisplayList, boolean>();
const reloadPage = () => globalThis.location?.reload();

function hasTextLink(primitive: SlidePrimitive): boolean {
  if (primitive.kind === 'textBox') return primitive.paragraphs.some((paragraph) => paragraph.links?.length);
  return (primitive.kind === 'table' || primitive.kind === 'chart') && primitive.primitives.some(hasTextLink);
}

function useStageFit(stage: RefObject<HTMLDivElement | null>, run: PeerlessPresentation | null,
  chrome: PeerlessPresentation | null,
  toolbar: unknown, showToolbarShell: boolean, zoom: number | 'fit') {
  const owner = useRef(run);
  owner.current = run;
  const generation = useRef(0);
  const measured = useRef<{ run: PeerlessPresentation; token: SlideFit; width: number; height: number } | null>(null);
  const [fit, setFit] = useState<SlideFit | null>(null);
  const measure = useCallback((width?: number, height?: number) => {
    const element = stage.current;
    const current = owner.current;
    if (!element || !current?.current) return;
    const slide = current.store.getSnapshot().confirmed?.displayList;
    if (!slide) return;
    width ??= element.clientWidth;
    height ??= element.clientHeight;
    const scale = zoom === 'fit' ? fitSlideScale(width, height, slide) : zoom;
    const dpr = element.ownerDocument.defaultView?.devicePixelRatio ?? 1;
    const previous = measured.current;
    if (previous?.run === current && previous.width === width && previous.height === height &&
      previous.token.scale === scale && previous.token.dpr === dpr) return;
    const token = { scale, dpr, generation: ++generation.current };
    measured.current = { run: current, token, width, height };
    current.fit(token);
    setFit(token);
  }, [stage, zoom]);
  const subscribeConfirmed = useCallback((listener: () => void) => run?.store.subscribePresentation(listener) ?? (() => {}), [run]);
  const confirmedSnapshot = useCallback(() => {
    const slide = run?.store.getSnapshot().confirmed?.displayList;
    return slide && run.client.state.slides.length > 0 ? `${slide.width}x${slide.height}` : '';
  }, [run]);
  const confirmedSize = useSyncExternalStore(subscribeConfirmed, confirmedSnapshot, confirmedSnapshot);
  useLayoutEffect(() => {
    const element = stage.current;
    if (!element) return;
    const observer = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver((entries) => {
      const entry = entries.find((value) => value.target === element);
      if (entry) measure(entry.contentRect.width, entry.contentRect.height);
    });
    observer?.observe(element);
    const resize = () => measure();
    window.addEventListener('resize', resize);
    return () => { observer?.disconnect(); window.removeEventListener('resize', resize); };
  }, [stage, measure]);
  useLayoutEffect(() => { measure(); }, [run, chrome, toolbar, showToolbarShell, measure, confirmedSize]);
  const previewFit = useCallback((frame: PeerlessConfirmedFrame, run: PeerlessPresentation): SlideFit | null => {
    const token = measured.current?.run === run ? measured.current.token : run.getVisualSnapshot()?.fit;
    return token ? { ...token, scale: fitSlideScale(128, Number.MAX_VALUE, frame.displayList, 0) } : null;
  }, [fit]);
  const current = useCallback((token: SlideFit, run: PeerlessPresentation) => {
    const value = measured.current;
    return value !== null && owner.current === run && value.run === run && run.current && Boolean(value.token.scale) &&
      value.token.generation === token.generation;
  }, []);
  return { fit, previewFit, current };
}

function PeerlessPlaceholderGuides({ displayList, scale, preview, selectedShapeId, editingShapeId }: {
  displayList: Parameters<typeof PlaceholderGuides>[0]['displayList'];
  scale: number;
  preview: PeerlessShapePreviewStore;
  selectedShapeId: string | null;
  editingShapeId: string | null;
}) {
  const activePreview = useSyncExternalStore(preview.subscribe, preview.getSnapshot, preview.getSnapshot);
  return <PlaceholderGuides displayList={displayList} scale={scale}
    selectedShapeId={selectedShapeId} editingShapeId={editingShapeId}
    hiddenShapeId={activePreview ? selectedShapeId : null} />;
}

function Overlays({ run, commands, inputRef, canvas, preview, insertion, editor, onError, onPicturePaste, onLinkClick }: { run: PeerlessPresentation; commands: PptxCommandStore; inputRef: RefObject<HTMLTextAreaElement | null>; canvas: RefObject<HTMLCanvasElement | null>; preview: PeerlessShapePreviewStore; insertion: ShapeRect | null; editor: RefObject<HTMLDivElement | null>; onError(error: Error): void; onPicturePaste(event: ClipboardEvent): boolean; onLinkClick?: LinkClickHandler }) {
  const { t } = useTranslation();
  const snapshot = useSyncExternalStore(run.subscribeVisual, run.getVisualSnapshot, run.getVisualSnapshot);
  const isComposing = () => Boolean(run.store.getSnapshot().composition);
  const composing = useSyncExternalStore(run.store.subscribePresentation, isComposing, isComposing);
  const isReadOnly = () => run.store.getSnapshot().editState.readOnly;
  const readOnly = useSyncExternalStore(run.store.subscribeEditState, isReadOnly, isReadOnly);
  const geometry = useMemo(() => snapshot?.view.confirmed ? indexGeometry(snapshot.view.confirmed.displayList) : null,
    [snapshot?.view.confirmed]);
  if (!snapshot?.view.confirmed) return null;
  const { view, fit } = snapshot;
  const confirmed = view.confirmed!;
  const selected = view.selection;
  const editedEntries = selected && selected.kind !== 'object' && selected.slideId === confirmed.frame.slideId
    ? geometry!.hits.filter(({ primitive }) => primitive.shapeId === selected.shapeId) : [];
  const rectangles = editedEntries.map(({ primitive, transforms }) => transformedRect(transforms,
    { x: primitive.x, y: primitive.y, width: primitive.w, height: primitive.h }));
  const canResizeEdited = selected?.kind !== 'object' && selected?.canResize === true && editedEntries.some(({ transforms }) =>
    transforms.length === 1 && transforms[0]?.shapeId === selected?.shapeId) &&
    editedEntries.every(({ transforms }) => transforms.length === 1 && transforms.every(({ transform }) => {
      const rotation = ((transform?.rotationDeg ?? 0) % 360 + 360) % 360;
      return rotation === 0 && !transform?.flipH && !transform?.flipV;
    }));
  const x = Math.min(...rectangles.map((rect) => rect.x));
  const y = Math.min(...rectangles.map((rect) => rect.y));
  const edited = insertion ?? (rectangles.length ? { x, y,
    width: Math.max(...rectangles.map((rect) => rect.x + rect.width)) - x,
    height: Math.max(...rectangles.map((rect) => rect.y + rect.height)) - y } : null);
  const slides = run.client.state.slides;
  const index = slides.findIndex((slide) => slide.id === confirmed.frame.slideId);
  const title = slideTitle(confirmed.displayList);
  const counter = { current: index + 1, total: slides.length };
  const slideLabel = t('slides.canvasLabel', counter);
  const onSlide = selected?.slideId === confirmed.frame.slideId ? selected : null;
  const objectName = onSlide ? slideObjectName(confirmed.displayList, onSlide.shapeId, t('toolbar.shapeTool')) : '';
  return <div style={{ position: 'absolute', left: 0, top: 0, pointerEvents: 'none',
    touchAction: 'none', overflow: 'hidden',
    width: confirmed.displayList.width * fit.scale, height: confirmed.displayList.height * fit.scale }}>
    <PeerlessSlideMirror run={run} list={confirmed.displayList} label={slideLabel} scale={fit.scale} onLinkClick={onLinkClick} />
    <PeerlessSlideAnnouncer slideKey={confirmed.frame.slideId} scope={editor}
      slideText={title ? t('a11y.slideWithTitle', { ...counter, title }) : slideLabel}
      selectionKey={onSlide ? `${onSlide.kind === 'object' ? 'object' : 'text'}:${onSlide.shapeId}` : ''}
      selectionText={!onSlide ? null : t(onSlide.kind === 'object' ? 'a11y.objectSelected' : 'a11y.editingText', { name: objectName })} />
    {!readOnly && <div style={{ position: 'absolute', left: 0, top: 0, pointerEvents: 'none',
      width: confirmed.displayList.width, height: confirmed.displayList.height,
      transform: `scale(${fit.scale})`, transformOrigin: '0 0' }}>
      <PeerlessCaret store={run.visual} canvas={canvas} scale={fit.scale} />
    </div>}
    <PeerlessShapeResizePreview run={run} preview={preview} scale={fit.scale} />
    {!view.editState.readOnly && <PeerlessPlaceholderGuides displayList={confirmed.displayList} scale={fit.scale}
      preview={preview}
      selectedShapeId={onSlide?.kind === 'object' ? onSlide.shapeId : null}
      editingShapeId={onSlide && onSlide.kind !== 'object' ? onSlide.shapeId : null} />}
    {!readOnly && !insertion && view.selection?.kind === 'object' && <PeerlessShapeOverlay selection={view.selection} preview={preview}
      scale={fit.scale} readOnly={composing} />}
    {!composing && !insertion && edited && selected && selected.kind !== 'object' &&
      <PeerlessResizeHandles bounds={edited} scale={fit.scale} readOnly={readOnly} canResize={canResizeEdited} />}
    {!readOnly && edited && <span data-testid="pptx-text-edit-outline" aria-hidden="true" style={{
      position: 'absolute', zIndex: 3, pointerEvents: 'none', border: '1px solid #6b7280',
      boxSizing: 'border-box', boxShadow: '0 0 0 1px rgba(255, 255, 255, 0.9)',
      left: edited.x * fit.scale, top: edited.y * fit.scale,
      width: Math.max(1, edited.width * fit.scale), height: Math.max(1, edited.height * fit.scale),
    }} />}
    <PeerlessTextInput inputRef={inputRef} store={run.store} commands={commands} onPicturePaste={onPicturePaste} visual={run.visual} viewport={{ left: 0, top: 0, scale: fit.scale }}
      onShortcut={(shortcut) => {
        if (shortcut === 'copy' || shortcut === 'cut') void peerlessClipboard(run, shortcut === 'cut').catch((error: unknown) => { if (!run.failure) onError(error instanceof Error ? error : new Error(String(error))); });
        if (shortcut === 'save' || shortcut === 'undo' || shortcut === 'redo') void commands.execute(shortcut, null);
      }} />
  </div>;
}

function measurePinch(touches: Map<number, PointerEvent<HTMLDivElement>>) {
  const [first, second] = touches.values();
  if (!first || !second) return null;
  return {
    distance: Math.hypot(first.clientX - second.clientX, first.clientY - second.clientY),
    clientX: (first.clientX + second.clientX) / 2,
    clientY: (first.clientY + second.clientY) / 2,
  };
}

export function PeerlessPptxSurface(props: PptxAsyncEditorInternalProps) {
  const { t } = useTranslation();
  const editor = useRef<HTMLDivElement>(null);
  const [compact, setCompact] = useState(false);
  useLayoutEffect(() => {
    const element = editor.current;
    if (!element) return;
    const measure = (width: number) => setCompact(width > 0 && width < 600);
    measure(element.clientWidth);
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(([entry]) => { if (entry) measure(entry.contentRect.width); });
    observer.observe(element);
    return () => observer.disconnect();
  }, []);
  usePluginGestures(editor);
  const canvas = useRef<HTMLCanvasElement>(null);
  const stage = useRef<HTMLDivElement>(null);
  const capturedPointer = useRef<PointerEvent<HTMLDivElement> | null>(null);
  const touches = useRef(new Map<number, PointerEvent<HTMLDivElement>>());
  const pinch = useRef<{ previous: ReturnType<typeof measurePinch>; scale: number; start: { distance: number; scale: number } | null } | null>(null);
  const resetTouches = useCallback(() => {
    touches.current.clear();
    pinch.current = null;
  }, []);
  useEffect(() => {
    const view = stage.current?.ownerDocument.defaultView;
    view?.addEventListener('blur', resetTouches);
    return () => view?.removeEventListener('blur', resetTouches);
  }, [resetTouches]);
  const slideFrame = useRef<HTMLDivElement>(null);
  const selectable = !props.readOnly || props.readOnlySelection !== false;
  const selectableRef = useRef(selectable);
  selectableRef.current = selectable;
  const allowsSelection = useCallback(() => selectableRef.current, []);
  const { presentation, pending, failure } = usePeerlessPresentation(props, canvas, allowsSelection);
  const chrome = pending ?? presentation;
  const subscribeStructure = useCallback((listener: () => void) => chrome?.store.subscribeStructure(listener) ?? (() => {}), [chrome]);
  const structureSnapshot = useCallback(() => chrome?.client.state.slides ?? null, [chrome]);
  const slides = useSyncExternalStore(subscribeStructure, structureSnapshot, structureSnapshot);
  const empty = Boolean(presentation && presentation.store.getSnapshot().confirmed === null);
  useLayoutEffect(() => {
    if (!empty || !canvas.current) return;
    const surface = canvas.current;
    const ctx = surface.getContext('2d');
    ctx?.setTransform(1, 0, 0, 1, 0, 0);
    ctx?.clearRect(0, 0, surface.width, surface.height);
    invalidateCommandFrameCanvas(surface);
  }, [empty]);
  const { toolbar, showToolbar } = props;
  const hiddenToolbarCommands = useHiddenToolbarCommands(props.hiddenToolbarCommands);
  const [zoom, setZoom] = useState<number | 'fit'>(() => initialPptxZoom(props.initialZoom));
  const initialZoom = useRef(props.initialZoom);
  initialZoom.current = props.initialZoom;
  useLayoutEffect(() => {
    if (initialZoom.current !== undefined) setZoom(initialPptxZoom(initialZoom.current));
  }, [props.file]);
  const toolbarVisible = showToolbar !== false && toolbar !== null;
  const editorToolbar = toolbar !== undefined || !props.readOnly;
  const showPresent = toolbar === undefined && chrome && !hiddenToolbarCommands.has('slideshow');
  const showToolbarShell = Boolean(toolbarVisible && (editorToolbar || showPresent));
  const { fit, previewFit, current } = useStageFit(stage, pending ?? presentation, chrome, toolbar, showToolbarShell, zoom);
  const zoomAt = usePptxPinchZoom(stage, canvas, fit?.scale ?? null, setZoom, props.file);
  const callbacks = useRef(props);
  callbacks.current = props;
  /** Where a save goes: the props of the last committed render, asked when the bytes are there. */
  const committed = useRef(props);
  useInsertionEffect(() => { committed.current = props; });
  const reportError = useCallback((error: Error) => {
    if (presentation?.current) callbacks.current.onError?.(error, { recoverable: true });
    else callbacks.current.onError?.(error);
  }, [presentation]);
  const api = useRef<PptxAsyncEditorApi | null>(null);
  const publish = useEditorRef(props.editorRef, presentation);
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const focus = useCallback(() => {
    (inputRef.current ?? stage.current)?.focus();
  }, []);
  const [, setPresentButtonRef] = useToolbarButtonRef(focus);
  const [, setProposalButtonRef] = useToolbarButtonRef(focus);
  const navigate = useCallback(() => { stage.current?.focus(); }, []);
  const selection = usePeerlessTextSelection(selectable ? presentation?.store ?? null : null, { canvas, presentation, focus });
  const insertion = usePeerlessInsertion(presentation, canvas, focus);
  const [review, setReview] = useState<PeerlessReviewState>({ open: false, selectedId: null, diff: false, presenting: false });
  const reviewRef = useRef(review);
  reviewRef.current = review;
  const previewSlide = useCallback((slideId: string) => {
    if (chrome) setReview((state) => ({ ...state, slideId, slideVersion: chrome.client.state.version }));
  }, [chrome]);
  const subscribeReview = useCallback((listener: () => void) => presentation?.store.subscribeEditState(listener) ?? (() => {}), [presentation]);
  const reviewSnapshot = useCallback(() => presentation?.store.getSnapshot().editState ?? null, [presentation]);
  const reviewState = useSyncExternalStore(subscribeReview, reviewSnapshot, reviewSnapshot);
  const proposals = reviewState?.proposals ?? noProposals;
  useLayoutEffect(() => {
    if (review.selectedId && !proposals.some((proposal) => proposal.id === review.selectedId)) {
      setReview((state) => ({ ...state, selectedId: null, diff: false }));
    }
  }, [proposals, review.selectedId]);
  useEffect(() => { if (!review.diff) inputRef.current?.focus(); }, [review.diff]);
  const exportPng = useCallback(async () => {
    if (!presentation) return;
    try {
      const { png, index } = await peerlessExportPng(presentation);
      presentation.require();
      const url = URL.createObjectURL(png);
      const stem = (callbacks.current.fileName ?? 'presentation.pptx').replace(/\.pptx$/i, '');
      const link = document.createElement('a'); link.href = url; link.download = `${stem}-slide-${index + 1}.png`; link.click(); URL.revokeObjectURL(url);
    } catch (error: unknown) {
      if (presentation.current && !presentation.failure) reportError(error instanceof Error ? error : new Error(String(error)));
      throw error;
    }
  }, [presentation, reportError]);
  const picker = useRef<HTMLInputElement>(null);
  const pictureOrigin = useRef<PeerlessInsertionOrigin | null>(null);
  const openPicture = useCallback(() => {
    pictureOrigin.current = peerlessInsertionOrigin(presentation);
    if (pictureOrigin.current) picker.current?.click();
  }, [presentation]);
  const picturePasteOptions = useMemo(() => ({
    blocked: () => reviewRef.current.diff || reviewRef.current.presenting,
    onError: reportError,
  }), [reportError]);
  const capturePicturePaste = useCallback(() => presentation && capturePeerlessPicturePaste(presentation, picturePasteOptions),
    [presentation, picturePasteOptions]);
  const picturePaste = useCallback((event: ClipboardEvent) => presentation
    ? pastePeerlessPictures(presentation, event, picturePasteOptions) : false, [presentation, picturePasteOptions]);
  const shapes = usePeerlessShapeGestures(selectable ? presentation?.store ?? null : null, { canvas, presentation });
  const linkPress = useRef<{ x: number; y: number; slideId: string; target: TextLinkTarget; released: boolean } | null>(null);
  const clearLinkCursor = useCallback((dragCursor?: string) => {
    if (canvas.current?.style.cursor === 'pointer') canvas.current.style.cursor = dragCursor ?? (insertion.tool === 'select' ? 'default' : 'crosshair');
    if (stage.current?.style.cursor === 'pointer') stage.current.style.cursor = dragCursor ?? '';
  }, [insertion.tool]);
  useLayoutEffect(() => {
    clearLinkCursor();
    if (!props.readOnly || !presentation) return;
    let visual = presentation.pluginVisual();
    return presentation.subscribeVisual(() => {
      const next = presentation.pluginVisual();
      if (!presentation.current || next?.view.confirmed !== visual?.view.confirmed || next?.fit !== visual?.fit) clearLinkCursor();
      visual = next;
    });
  }, [presentation, props.readOnly, fit, clearLinkCursor]);
  const onLinkClick = useCallback<LinkClickHandler>((link, event) => callbacks.current.onLinkClick?.(link, event), []);
  const linkClick = props.onLinkClick ? onLinkClick : undefined;
  const linkAt = (event: MouseEvent<HTMLElement>) => {
    if (!props.readOnly || review.diff || !presentation?.current || !canvas.current) return null;
    const confirmed = presentation.pluginVisual()?.view.confirmed;
    if (!confirmed) return null;
    const { displayList, frame } = confirmed;
    if (!hasLinks.has(displayList)) hasLinks.set(displayList, displayList.primitives.some(hasTextLink));
    if (!hasLinks.get(displayList)) return null;
    const point = slidePoint(canvas.current.getBoundingClientRect(), displayList, event.clientX, event.clientY);
    const target = point && slideLinkAt(displayList, point);
    if (!target || target.kind === 'slide' && presentation.client.state.slides[target.index]?.id === frame.slideId) return null;
    return resolveSlideLink(presentation, target) ? { target, slideId: frame.slideId } : null;
  };
  const cancelDraggedLink = (event: MouseEvent<HTMLElement>) => {
    const press = linkPress.current;
    if (!press || !passedDragThreshold(press.x, press.y, event.clientX, event.clientY, 3)) return;
    linkPress.current = null;
    clearLinkCursor(capturedPointer.current ? shapes.geometryCursor(capturedPointer.current) : undefined);
  };
  const pressedLinkAt = (event: MouseEvent<HTMLElement>) => {
    cancelDraggedLink(event);
    const press = linkPress.current;
    if (!press || event.shiftKey || event.altKey || pluginEventStore(event.nativeEvent) || inPluginChrome(event.target)) return null;
    const link = linkAt(event);
    return link && press.slideId === link.slideId && sameSlideLink(press.target, link.target) ? link.target : null;
  };
  const clearPressCursor = (stage: HTMLDivElement, pointerId: number) => {
    if (pointerId !== capturedPointer.current?.pointerId) return;
    if (!linkPress.current?.released) clearLinkCursor();
    stage.style.cursor = '';
    capturedPointer.current = null;
  };
  const clearStalePressCursor = (event: PointerEvent<HTMLDivElement>) => {
    const stage = event.currentTarget;
    const pointerId = capturedPointer.current?.pointerId;
    if (pointerId !== undefined && !stage.hasPointerCapture?.(pointerId)) clearPressCursor(stage, pointerId);
  };
  const endTouch = (pointerId: number) => {
    if (!touches.current.delete(pointerId) || !pinch.current) return false;
    if (touches.current.size === 0) pinch.current = null;
    else {
      const previous = measurePinch(touches.current);
      pinch.current.previous = previous;
      pinch.current.start = previous ? { distance: previous.distance, scale: pinch.current.scale } : null;
    }
    return true;
  };
  useEffect(() => {
    if (canvas.current) canvas.current.style.cursor = insertion.tool !== 'select' ? 'crosshair' : 'default';
    if (!selectable && stage.current && capturedPointer.current !== null) clearPressCursor(stage.current, capturedPointer.current.pointerId);
  }, [insertion.tool, review.diff, selectable]);
  useLayoutEffect(() => {
    const clearMoveCursor = () => {
      if (!props.readOnly && !presentation?.store.getSnapshot().editState.readOnly) return;
      if (canvas.current?.style.cursor === 'move') canvas.current.style.cursor = 'default';
      if (stage.current?.style.cursor === 'move') stage.current.style.cursor = 'default';
    };
    clearMoveCursor();
    return presentation?.store.subscribeEditState(clearMoveCursor);
  }, [presentation, props.readOnly]);
  const [saveFailed, setSaveFailed] = useState(false);
  useEffect(() => { setSaveFailed(false); }, [presentation]);
  useEffect(() => {
    if (!saveFailed) return;
    const timer = setTimeout(() => setSaveFailed(false), 10_000);
    return () => clearTimeout(timer);
  }, [saveFailed]);
  const save = useCallback(async () => {
    setSaveFailed(false);
    try {
      const value = api.current;
      if (!value || !presentation?.current) return;
      const request = committed.current.onSaveRequest;
      if (request && await request() !== true) return;
      const bytes = await value.save();
      if (api.current !== value) return;
      committed.current.onSave?.(bytes);
      setSaveFailed(false);
      if (!(committed.current.downloadOnSave ?? !committed.current.onSave)) return;
      const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], {
        type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      }));
      const link = document.createElement('a');
      link.href = url;
      link.download = committed.current.fileName ?? 'presentation.pptx';
      link.click();
      URL.revokeObjectURL(url);
    } catch (error: unknown) {
      if (!presentation?.session.failure) {
        reportError(error instanceof Error ? error : new Error(String(error)));
        setSaveFailed(presentation?.current === true);
      }
      throw error;
    }
  }, [presentation, reportError]);
  const commands = usePeerlessCommandBinding(presentation, { tool: insertion.tool, setTool: insertion.setTool,
    openPicture, capturePicturePaste, save, focus, i18n: props.i18n, zoom, setZoom, review, proposals, setReview, exportPng,
    fontFamilies: props.fontFamilies }, hiddenToolbarCommands);
  useLayoutEffect(() => {
    if (selectable || !presentation?.current) return;
    const { store, client } = presentation;
    const clear = client.state.selection || store.getSnapshot().selection || !peerlessKnownState(store);
    store.setSelection(null);
    if (clear) {
      void store.dispatch({ kind: 'setSelection', payload: { selection: null,
        inputTime: performance.now(), undoGroup: 'selection' } }).catch(() => {});
    }
  }, [selectable, presentation]);
  const contextMenu = usePeerlessContextMenu(presentation, commands, stage, canvas, review.diff || !selectable, focus);
  const [workspace, available] = useDockArea(Boolean(props.plugins?.length));
  useCommandShortcuts({ commands: pptxCommandController(commands)!, containerRef: editor, editorInput: inputRef,
    suspended: () => review.presenting || Boolean(presentation?.store.getSnapshot().composition),
    shortcuts: props.shortcuts, onShortcutIssue: props.onShortcutIssue });
  useDocumentLayoutEffect(() => {
    api.current = null;
    if (!presentation?.current || !canvas.current) return;
    const value = createPeerlessEditorApi(presentation, canvas.current, focus, allowsSelection, commands);
    api.current = value;
    let current = true;
    let cleanup: (() => void) | undefined;
    const failed = (cause: unknown) => {
      if (!current || !presentation.current || presentation.failure) return;
      const error = cause instanceof Error ? cause : new Error(String(cause));
      console.error('[PptxEditor] onReady failed', error);
      try { reportError(error); } catch {}
    };
    void (async () => {
      while (current && presentation.current) {
        await presentation.ready;
        if (current && presentation.current && presentation.hydrated) {
          cleanup = publish(() => notifyingSaveApi(value, (bytes) => committed.current.onSave?.(bytes)), callbacks.current.onReady,
            () => current && presentation.current && !presentation.failure, failed);
          return;
        }
      }
    })().catch(failed);
    return () => { current = false; api.current = null; cleanup?.(); };
  }, [presentation, focus, allowsSelection, commands, reportError, publish]);
  const plugins = usePeerlessPluginHost(presentation, commands, canvas, api, props, review.diff, stage, allowsSelection);
  useEffect(() => {
    const collaboration = props.collaboration;
    if (!presentation?.current || failure || !collaboration?.onReplica) return;
    const replica = createPeerlessReplica(presentation, presentation.collaborationClientId ?? collaboration.clientId!);
    collaboration.onReplica(replica);
    return () => { try { collaboration.onReplica?.(null); } finally { retirePeerlessReplica(replica); } };
  }, [presentation, failure, props.collaboration?.onReplica]);
  const insertionScale = presentation?.getVisualSnapshot()?.fit.scale ?? 1;
  const engineFailed = !presentation && isEngineLoadError(failure);
  return <PptxCommandContext.Provider value={commands}><div dir="ltr" ref={editor} className={props.className} style={{ ...styles.editor, ...props.style }} data-testid="pptx-worker-editor">
    {showToolbarShell && <div style={styles.toolbarShell}><EditorChromeContext.Provider value>
      <HiddenToolbarCommandsContext.Provider value={hiddenToolbarCommands}>
        {editorToolbar && <div style={styles.toolbar}>{toolbar ?? (chrome ? <EditorToolbar mode="commands" /> : null)}</div>}
      </HiddenToolbarCommandsContext.Provider>
      {toolbar === undefined && !props.readOnly && reviewState?.proposals && !hiddenToolbarCommands.has('proposalsPanel') &&
        <ProposalsButton buttonRef={setProposalButtonRef} count={proposals.length} />}
      {showPresent && <PresentButton buttonRef={setPresentButtonRef} />}
    </EditorChromeContext.Provider></div>}
    {props.collaboration?.presence && <ConnectionEnded provider={props.collaboration.presence}
      readOnly={props.readOnly} t={t} reloadPage={t('editor.reloadPage')} />}
    {!failure && (!props.file || !presentation || empty) && <div role="status" data-testid="pptx-worker-status" style={{ position: 'absolute' }}>
      {!props.file ? t('editor.openPrompt') : empty ? t('editor.noSlides')
        : props.loadingIndicator !== undefined ? props.loadingIndicator : t('worker.preparing')}
    </div>}
    {failure && <PresentationFailure kind={presentation ? 'stopped' : engineFailed ? 'load' : 'open'} details={failure.message}
      onReload={engineFailed ? reloadPage : undefined}>
      {presentation && <PeerlessRecovery run={presentation} fileName={props.fileName} />}
    </PresentationFailure>}
    <div ref={workspace} data-pptx-compact={compact ? '' : undefined}
      style={compact ? styles.compactLayout : styles.workspace}>
      <PeerlessImagePicker input={picker} origin={pictureOrigin} onError={reportError} />
      {(props.showSlidePanel !== false || review.diff && review.selectedId) && chrome && slides && (slides.length > 0 || review.diff && review.selectedId) && <PeerlessSlideStrip run={chrome} commands={commands} onPicturePaste={picturePaste} previewFit={previewFit} current={current}
        onNavigate={navigate} proposalId={review.diff ? review.selectedId : null} previewSlideId={review.slideVersion && review.slideVersion !== chrome.client.state.version ? null : review.slideId}
        onPreviewSlide={previewSlide} orientation={compact ? 'horizontal' : 'vertical'} />}
      <div style={compact ? styles.workspaceRow : styles.contents}>
      {plugins.managed && <PluginDock host={plugins.host} placement="left" activations={plugins.activations.filter((entry) => entry.plugin.panel?.placement === 'left')} available={available} />}
      <div ref={stage} role="application" aria-label={t('editor.appLabel')} tabIndex={0}
        aria-description={props.readOnly || failure ? t('commands.reasons.readOnly') : undefined} style={styles.stage}
        onScroll={() => clearLinkCursor()}
        onKeyDown={(event) => {
          if (event.target instanceof Element && event.target.closest('[role="menu"], [data-testid="pptx-slide-mirror"]')) return;
          if (pluginEventStore(event.nativeEvent) || inPluginChrome(event.target)) return;
          if (event.key === 'Escape') insertion.cancel();
          shapes.onKeyDown(event);
          if (event.defaultPrevented) return;
          if (event.target === event.currentTarget && (event.ctrlKey || event.metaKey) && !event.altKey &&
            !event.shiftKey && event.key.toLowerCase() === 'a') {
            event.preventDefault();
            return;
          }
          if (!presentation?.current || review.diff) return;
          const selected = presentation.store.getSnapshot().selection;
          if ((event.key === 'Delete' || event.key === 'Backspace') && selected?.kind === 'object') {
            event.preventDefault();
            if (presentation.inputEnabled) void peerlessObjectCommand(presentation, { kind: 'remove' }).catch(() => {});
            return;
          }
          if (!isKeyReleasedFromInput(event.nativeEvent)) peerlessHistoryKey(event, presentation.store);
          if (!event.defaultPrevented) navigatePeerlessSlide(event, presentation);
        }}
        onPaste={(event) => {
          const target = event.target instanceof Element ? event.target : null;
          const focused = (event.currentTarget.getRootNode() as Document | ShadowRoot).activeElement;
          if (event.defaultPrevented || !target || !event.currentTarget.contains(target) ||
            !focused || !event.currentTarget.contains(focused) || pluginEventStore(event.nativeEvent) ||
            [target, focused].some((element) => inPluginChrome(element) || element.closest('textarea, input, select, [contenteditable]')) ||
            takeClipboardGesture(focused) !== null) return;
          picturePaste(event.nativeEvent);
        }}
        onPointerDown={(event) => {
          linkPress.current = null;
          clearStalePressCursor(event);
          if (event.pointerType === 'touch' && event.isPrimary) resetTouches();
          if (pluginEventStore(event.nativeEvent) || inPluginChrome(event.target)) return;
          if (event.pointerType === 'touch') {
            touches.current.set(event.pointerId, event);
            if (touches.current.size === 2) {
              const press = capturedPointer.current;
              if (press) {
                insertion.onPointerCancel(press);
                if (!shapes.onPointerCancel(press)) selection.onPointerCancel(press);
                clearPressCursor(event.currentTarget, press.pointerId);
              }
              const previous = measurePinch(touches.current);
              const scale = pinch.current?.scale || fit?.scale || 0;
              pinch.current = { previous, scale, start: previous ? { distance: previous.distance, scale } : null };
              for (const id of touches.current.keys()) event.currentTarget.setPointerCapture?.(id);
            } else if (pinch.current) {
              event.currentTarget.setPointerCapture?.(event.pointerId);
            }
            if (pinch.current) event.preventDefault();
          }
          const link = event.target === canvas.current && !pinch.current && event.button === 0 && event.isPrimary &&
            !event.shiftKey && !event.altKey && linkAt(event);
          if (link) {
            linkPress.current = { ...link, x: event.clientX, y: event.clientY, released: false };
          }
          if (pinch.current || review.diff || !selectable) return;
          const geometryCursor = link ? 'pointer' : insertion.tool === 'select' ? shapes.geometryCursor(event) : null;
          const cursor = geometryCursor === null ? 'crosshair' : shapes.cursorAt(event, geometryCursor);
          const overHandle = Boolean((event.target as HTMLElement).dataset?.pptxResize);
          if (!insertion.onPointerDown(event) && !shapes.onPointerDown(event)) selection.onPointerDown(event);
          if (!event.currentTarget.hasPointerCapture?.(event.pointerId)) return;
          capturedPointer.current = event;
          event.currentTarget.style.cursor = cursor;
          if (geometryCursor && !overHandle && canvas.current) canvas.current.style.cursor = geometryCursor;
        }}
        onClick={(event) => {
          const target = !event.defaultPrevented && event.detail <= 1 && pressedLinkAt(event);
          linkPress.current = null;
          if (!target) return;
          if (followSlideLink(presentation!, target, event, linkClick) && target.kind !== 'url') event.currentTarget.focus();
        }}
        onPointerMove={(event) => {
          cancelDraggedLink(event);
          clearStalePressCursor(event);
          if (touches.current.has(event.pointerId)) {
            touches.current.set(event.pointerId, event);
            const gesture = pinch.current;
            const previous = gesture?.previous;
            const point = previous && measurePinch(touches.current);
            if (gesture && previous && point) {
              const start = gesture.start;
              if (start && point.distance > 0 && start.distance > 0 && start.scale > 0)
                gesture.scale = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, start.scale * point.distance / start.distance));
              if (gesture.scale > 0) zoomAt.current?.(gesture.scale, point, event.timeStamp, previous);
              event.currentTarget.scrollLeft += previous.clientX - point.clientX;
              event.currentTarget.scrollTop += previous.clientY - point.clientY;
              gesture.previous = point;
            }
          }
          if (pinch.current) return;
          if (pluginEventStore(event.nativeEvent) || inPluginChrome(event.target) || review.diff) return clearLinkCursor();
          const link = event.buttons === 0 && !capturedPointer.current && event.target === canvas.current && linkAt(event);
          if (!selectable) {
            if (canvas.current) canvas.current.style.cursor = link ? 'pointer' : 'default';
            return;
          }
          const cursor = link ? 'pointer' : insertion.tool === 'select' ? shapes.hoverCursor(event) : null;
          if (cursor && canvas.current) canvas.current.style.cursor = cursor;
          else if (!cursor && !capturedPointer.current) clearLinkCursor();
          if (!insertion.onPointerMove(event) && !shapes.onPointerMove(event)) selection.onPointerMove(event);
        }}
        onPointerLeave={(event) => {
          // Touch can leave after pointerup and before click.
          if (!linkPress.current?.released) linkPress.current = null;
          clearLinkCursor();
          clearStalePressCursor(event);
        }}
        onPointerUp={(event) => {
          if (linkPress.current) {
            if (pressedLinkAt(event)) linkPress.current.released = true;
            else linkPress.current = null;
          }
          clearStalePressCursor(event);
          clearPressCursor(event.currentTarget, event.pointerId);
          if (endTouch(event.pointerId)) return;
          if (!pluginEventStore(event.nativeEvent) && !inPluginChrome(event.target) && !review.diff && selectable && !insertion.onPointerUp(event) && !shapes.onPointerUp(event)) selection.onPointerUp(event);
        }}
        onPointerCancel={(event) => {
          linkPress.current = null;
          clearStalePressCursor(event);
          clearPressCursor(event.currentTarget, event.pointerId);
          if (endTouch(event.pointerId)) return;
          if (pluginEventStore(event.nativeEvent) || inPluginChrome(event.target)) return;
          insertion.onPointerCancel(event);
          if (!shapes.onPointerCancel(event)) selection.onPointerCancel(event);
        }}
        onLostPointerCapture={(event) => {
          if (touches.current.has(event.pointerId) && event.currentTarget.hasPointerCapture?.(event.pointerId)) return;
          clearStalePressCursor(event);
          clearPressCursor(event.currentTarget, event.pointerId);
          if (endTouch(event.pointerId)) return;
          if (pluginEventStore(event.nativeEvent) || inPluginChrome(event.target)) return;
          insertion.onPointerCancel(event);
          if (!shapes.onLostPointerCapture(event)) selection.onLostPointerCapture(event);
        }}>
        <div ref={slideFrame} style={styles.slideFrame}>
        <canvas ref={canvas} style={presentation && !empty && !failure ? styles.slideCanvas : styles.canvas} data-testid="pptx-slide-canvas"
          data-pptx-input-ready={presentation?.selectionEnabled && !failure ? 'true' : undefined} />
        {insertion.preview && <div data-testid="pptx-insertion-preview" style={{ position: 'absolute', pointerEvents: 'none',
          left: insertion.preview.x * insertionScale, top: insertion.preview.y * insertionScale,
          width: insertion.preview.width * insertionScale, height: insertion.preview.height * insertionScale, border: '1px dashed #2563eb' }} />}
        {plugins.managed && <PluginOverlays host={plugins.host} activations={plugins.activations} layerRef={plugins.layerRef} claimPointerEvents />}
        {presentation && !failure && props.collaboration?.presence && <PeerlessPresence run={presentation} presence={props.collaboration.presence} />}
        {presentation && !review.diff && <Overlays run={presentation} commands={commands} inputRef={inputRef} canvas={canvas} preview={shapes.preview}
          insertion={insertion.echo?.rect ?? null} editor={editor} onError={reportError} onPicturePaste={picturePaste} onLinkClick={linkClick} />}
        </div>
      </div>
      {plugins.managed && <PluginDock host={plugins.host} placement="right" activations={plugins.activations.filter((entry) => entry.plugin.panel?.placement === 'right')} available={available} />}
      {presentation && <PeerlessReview run={presentation} diffHost={slideFrame} state={review} proposals={proposals} commands={commands}
        onError={reportError} exit={(focusStage) => {
          setReview((state) => ({ ...state, presenting: false }));
          if (focusStage) stage.current?.focus();
        }} />}
      </div>
    </div>
    {saveFailed && !failure && <div style={styles.saveFailed}>
      <div role="alert" data-testid="pptx-save-failed" style={styles.saveFailedText}>{t('editor.failedToSave' as string as TranslationKey)}</div>
    </div>}
    {plugins.managed && <PluginDock host={plugins.host} placement="bottom" activations={plugins.activations.filter((entry) => entry.plugin.panel?.placement === 'bottom')} available={available} />}
    {props.showNotes !== false && presentation && <PeerlessNotes run={presentation} onError={reportError} />}
    {contextMenu.element}
    {props.autosave !== undefined && !props.collaboration && presentation && <AutosaveBridge props={props} latest={committed} presentation={presentation} api={api} saved={() => setSaveFailed(false)} />}
  </div></PptxCommandContext.Provider>;
}

function AutosaveBridge({ props, latest, presentation, api, saved }: {
  props: PptxAsyncEditorInternalProps; latest: { readonly current: PptxAsyncEditorInternalProps }; presentation: PeerlessPresentation; api: RefObject<PptxAsyncEditorApi | null>;
  saved(): void;
}) {
  const postponed = useRef(false);
  useAutosave({
    autosave: props.autosave,
    blocked: props.readOnly || !props.onSave,
    onSaveState: props.onSaveState,
    save: async () => {
      const value = api.current;
      if (!value || !presentation.current) return null;
      postponed.current = !presentation.hydrated;
      if (postponed.current || presentation.store.getSnapshot().editState.readOnly) return null;
      const bytes = await value.save();
      const { onSave } = latest.current;
      if (api.current !== value || !onSave) return null;
      onSave(bytes);
      saved();
      return bytes.byteLength;
    },
    subscribe: (changed) => {
      let version = presentation.client.state.version;
      const unsubscribe = presentation.client.subscribe((ack) => {
        if (ack.version === version || !ack.outcomes.some((outcome) => outcome.committed)) return;
        version = ack.version;
        changed(version);
      });
      const stopVisual = presentation.subscribeVisual(() => {
        if (!postponed.current || !presentation.hydrated) return;
        postponed.current = false;
        changed(version);
      });
      return () => { unsubscribe(); stopVisual(); postponed.current = false; };
    },
    version: () => presentation.client.state.version,
    opened: presentation.openedVersion,
  }, presentation);
  return null;
}

const noProposals: Proposal[] = [];

const styles: Record<string, CSSProperties> = {
  editor: { position: 'relative', display: 'flex', flexDirection: 'column', height: '100%', minHeight: 0,
    color: '#172033', fontFamily: 'ui-sans-serif, system-ui, sans-serif' },
  saveFailed: { position: 'relative', flex: '0 0 auto', height: 0, zIndex: 3 },
  saveFailedText: { position: 'absolute', left: '50%', bottom: 14, transform: 'translateX(-50%)', boxSizing: 'border-box',
    width: 'max-content', maxWidth: 'calc(100% - 32px)', padding: '9px 12px', pointerEvents: 'none',
    color: '#8b1e2d', background: '#fff0f2', border: '1px solid #efb8c0', borderRadius: 6, fontSize: 12 },
  toolbarShell: { display: 'flex', alignItems: 'center', flex: '0 0 auto' },
  toolbar: { flex: '1 1 auto', minWidth: 0 },
  workspace: { display: 'flex', flex: 1, minHeight: 0 },
  compactLayout: { display: 'grid', flex: 1, minHeight: 0, gridTemplateColumns: 'minmax(0, 1fr)', gridTemplateRows: 'minmax(0, 1fr) auto' },
  workspaceRow: { display: 'flex', gridRow: 1, minWidth: 0, minHeight: 0 },
  contents: { display: 'contents' },
  stage: { position: 'relative', display: 'flex', flex: 1, minWidth: 0, minHeight: 0, overflow: 'auto', background: '#e2e8f0', touchAction: 'none' },
  slideFrame: { position: 'relative', flex: '0 0 auto', margin: 'auto' },
  canvas: { display: 'block', touchAction: 'none' },
  slideCanvas: { display: 'block', background: '#ffffff', boxShadow: '0 8px 32px rgba(27, 39, 61, 0.2)', touchAction: 'none' },
};

