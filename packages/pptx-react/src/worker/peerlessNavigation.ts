import type { KeyboardEvent } from 'react';
import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { PeerlessPresentation } from './usePeerlessPresentation';
import { commitComposition, peerlessGestureActive } from './peerlessViewStore';

const targets = new WeakMap<PeerlessPresentation, { slideId: string }>();

type SlideJump = 'next' | 'previous' | 'first' | 'last';

export function activatePeerlessSlide(run: PeerlessPresentation, slideId: string): Promise<PresentationCommandAck> {
  const composition = run.store.getSnapshot().composition;
  if (composition) void commitComposition(run.store, composition.text, performance.now()).catch(() => {});
  const target = { slideId };
  targets.set(run, target);
  return run.store.dispatch({ kind: 'activateSlide', payload: { slideId } }).finally(() => {
    if (targets.get(run) === target) targets.delete(run);
  });
}

export function peerlessPendingSlideId(run: PeerlessPresentation): string | null {
  return targets.get(run)?.slideId ?? null;
}

export function jumpPeerlessSlide(run: PeerlessPresentation, jump: SlideJump, fromSlideId?: string): string | null {
  if (!run.current) return null;
  const slides = run.client.state.slides;
  const active = targets.get(run)?.slideId ?? run.store.getSnapshot().confirmed?.frame.slideId;
  const slideId = fromSlideId ?? active;
  const index = slides.findIndex((slide) => slide.id === slideId);
  if (index < 0) return null;
  const next = jumpIndex(index, slides.length, jump);
  if (next === index && (slides[next]!.id === active || (jump !== 'first' && jump !== 'last'))) return null;
  const target = slides[next]!.id;
  void activatePeerlessSlide(run, target).catch(() => {});
  return target;
}

export function peerlessJumpIndex(run: PeerlessPresentation, jump: SlideJump): number | null {
  const slides = run.client.state.slides;
  const active = targets.get(run)?.slideId ?? run.store.getSnapshot().confirmed?.frame.slideId;
  const index = slides.findIndex((slide) => slide.id === active);
  if (index < 0) return null;
  const next = jumpIndex(index, slides.length, jump);
  return next === index ? null : next;
}

function jumpIndex(index: number, length: number, jump: SlideJump): number {
  return jump === 'previous' ? Math.max(0, index - 1)
    : jump === 'next' ? Math.min(length - 1, index + 1)
    : jump === 'first' ? 0 : length - 1;
}

export function peerlessSlideKeyJump(event: KeyboardEvent<HTMLElement>, orientation: 'vertical' | 'horizontal' = 'vertical'): SlideJump | null {
  if (event.altKey || event.ctrlKey || event.metaKey || event.shiftKey || event.nativeEvent.isComposing) return null;
  switch (event.key) {
    case 'ArrowUp': case 'PageUp': return 'previous';
    case 'ArrowDown': case 'PageDown': return 'next';
    case 'ArrowLeft': return orientation === 'horizontal' ? 'previous' : null;
    case 'ArrowRight': return orientation === 'horizontal' ? 'next' : null;
    case 'Home': return 'first';
    case 'End': return 'last';
    default: return null;
  }
}

export function navigatePeerlessSlide(event: KeyboardEvent<HTMLDivElement>, run: PeerlessPresentation, allowArrows = true): void {
  const view = run.store.getSnapshot();
  if (!run.current || event.target !== event.currentTarget ||
    event.currentTarget.ownerDocument.activeElement !== event.currentTarget ||
    view.focused || view.composition) return;
  const holdsArrows = (view.selection && !targets.has(run)) || peerlessGestureActive(run.store);
  if ((!allowArrows || holdsArrows) && (event.key === 'ArrowUp' || event.key === 'ArrowDown')) return;
  const jump = peerlessSlideKeyJump(event);
  if (!jump) return;
  const slideId = targets.get(run)?.slideId ?? view.confirmed?.frame.slideId;
  if (jumpPeerlessSlide(run, jump) !== null || run.client.state.slides.some((slide) => slide.id === slideId)) event.preventDefault();
}
