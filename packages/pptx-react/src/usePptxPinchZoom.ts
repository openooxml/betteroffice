import { useEffect, useLayoutEffect, useRef } from 'react';
import type { RefObject } from 'react';
import { MAX_ZOOM, MIN_ZOOM } from './commands/evaluate';

const MAX_WHEEL_DELTA = 50;
const WHEEL_ZOOM_SENSITIVITY = 0.005;
const ANCHOR_IDLE_MS = 300;

type ZoomPoint = { clientX: number; clientY: number };

export function pinchZoomScale(
  scale: number,
  deltaY: number,
  deltaMode: number,
  viewportHeight: number
): number {
  const unit = deltaMode === WheelEvent.DOM_DELTA_LINE
    ? 16
    : deltaMode === WheelEvent.DOM_DELTA_PAGE
      ? viewportHeight
      : 1;
  const delta = Math.max(-MAX_WHEEL_DELTA, Math.min(MAX_WHEEL_DELTA, deltaY * unit));
  return Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, scale * Math.exp(-delta * WHEEL_ZOOM_SENSITIVITY)));
}

/**
 * Converts the browser's Ctrl+wheel trackpad pinch gesture into editor zoom while
 * keeping the point below the gesture stationary in the scroll viewport.
 */
export function usePptxPinchZoom(
  viewportRef: RefObject<HTMLElement | null>,
  contentRef: RefObject<HTMLElement | null>,
  scale: number | null,
  setScale: (scale: number) => void,
  presentation: unknown
) {
  const scaleRef = useRef(scale);
  const committedScaleRef = useRef(scale);
  const presentationRef = useRef(presentation);
  const setScaleRef = useRef(setScale);
  const touchZoomRef = useRef<((next: number, point: ZoomPoint, timeStamp: number, previousPoint: ZoomPoint) => void) | null>(null);
  const cancelPendingRef = useRef<(() => void) | null>(null);
  const commitAnimationRef = useRef<number | null>(null);
  const anchorAnimationRef = useRef<number | null>(null);
  const pendingAnchorRef = useRef<{
    width: number;
    height: number;
    baseWidth: number;
    baseHeight: number;
    anchorX: number;
    anchorY: number;
    point: ZoomPoint;
    touch: boolean;
    timeStamp: number;
  } | null>(null);
  setScaleRef.current = setScale;

  useLayoutEffect(() => {
    if (Object.is(presentationRef.current, presentation) && scale === committedScaleRef.current) return;
    presentationRef.current = presentation;
    committedScaleRef.current = scale;
    scaleRef.current = scale;
    cancelPendingRef.current?.();
  }, [presentation, scale]);

  useEffect(() => {
    const viewport = viewportRef.current;
    if (!viewport) return;
    const view = viewport.ownerDocument.defaultView;
    const applyAnchor = () => {
      const pending = pendingAnchorRef.current;
      const content = contentRef.current;
      if (!pending || !content) return;
      const after = content.getBoundingClientRect();
      if (
        Math.abs(after.width - pending.width) >= 0.5 ||
        Math.abs(after.height - pending.height) >= 0.5
      ) {
        return;
      }
      clearAnchor();
      viewport.scrollLeft += after.left + pending.anchorX * after.width - pending.point.clientX;
      viewport.scrollTop += after.top + pending.anchorY * after.height - pending.point.clientY;
    };
    const observer =
      typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(applyAnchor);
    const clearAnchor = () => {
      pendingAnchorRef.current = null;
      observer?.disconnect();
    };
    const commitScale = () => {
      const currentScale = scaleRef.current;
      if (currentScale === null) return;
      committedScaleRef.current = currentScale;
      setScaleRef.current(currentScale);
    };
    const zoomAt = (next: number, point: ZoomPoint, timeStamp: number, previousPoint?: ZoomPoint) => {
      const content = contentRef.current;
      const currentScale = scaleRef.current;
      if (!content || currentScale === null) return;
      const pending = pendingAnchorRef.current;
      const anchor = pending && (previousPoint ? pending.point === previousPoint : !pending.touch) ? pending : null;
      if (next === currentScale) {
        if (previousPoint && anchor) {
          anchor.point = point;
          anchor.timeStamp = timeStamp;
        }
        return;
      }
      const before = content.getBoundingClientRect();
      const baseWidth = pending?.baseWidth ??
        (currentScale > 0 ? before.width / currentScale : before.width);
      const baseHeight = pending?.baseHeight ??
        (currentScale > 0 ? before.height / currentScale : before.height);
      const from = previousPoint ?? point;
      const anchorX = anchor?.anchorX ?? (before.width > 0 ? (from.clientX - before.left) / before.width : 0.5);
      const anchorY = anchor?.anchorY ?? (before.height > 0 ? (from.clientY - before.top) / before.height : 0.5);
      pendingAnchorRef.current = {
        width: baseWidth * next,
        height: baseHeight * next,
        baseWidth,
        baseHeight,
        anchorX,
        anchorY,
        point,
        touch: Boolean(previousPoint),
        timeStamp,
      };
      observer?.disconnect();
      observer?.observe(content);
      scaleRef.current = next;
      if (!view) {
        commitScale();
        return;
      }
      if (commitAnimationRef.current === null) {
        commitAnimationRef.current = view.requestAnimationFrame(() => {
          commitAnimationRef.current = null;
          commitScale();
          if (anchorAnimationRef.current !== null) {
            view.cancelAnimationFrame(anchorAnimationRef.current);
          }
          anchorAnimationRef.current = view.requestAnimationFrame(() => {
            anchorAnimationRef.current = null;
            applyAnchor();
          });
        });
      }
    };
    const onWheel = (event: WheelEvent) => {
      if (!event.ctrlKey || event.metaKey || event.altKey || !event.cancelable) return;
      const currentScale = scaleRef.current;
      if (!contentRef.current || currentScale === null) return;
      event.preventDefault();
      if (pendingAnchorRef.current && event.timeStamp - pendingAnchorRef.current.timeStamp > ANCHOR_IDLE_MS) clearAnchor();
      const next = pinchZoomScale(currentScale, event.deltaY, event.deltaMode, viewport.clientHeight);
      zoomAt(next, { clientX: event.clientX, clientY: event.clientY }, event.timeStamp);
    };
    const cancelPending = () => {
      clearAnchor();
      if (view && commitAnimationRef.current !== null) {
        view.cancelAnimationFrame(commitAnimationRef.current);
        commitAnimationRef.current = null;
      }
      if (view && anchorAnimationRef.current !== null) {
        view.cancelAnimationFrame(anchorAnimationRef.current);
        anchorAnimationRef.current = null;
      }
    };
    cancelPendingRef.current = cancelPending;
    touchZoomRef.current = zoomAt;
    viewport.addEventListener('wheel', onWheel, { passive: false });
    return () => {
      viewport.removeEventListener('wheel', onWheel);
      cancelPending();
      cancelPendingRef.current = null;
      touchZoomRef.current = null;
    };
  }, [contentRef, presentation, viewportRef]);
  return touchZoomRef;
}
