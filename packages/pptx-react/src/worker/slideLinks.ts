import type { MouseEvent } from 'react';
import type { SlideDisplayList, TextBoxPrimitive, TextLinkTarget } from '@betteroffice/pptx';
import { hitGeometry } from '@betteroffice/pptx/worker';
import { sanitizeHref } from '../../../../shared/safeHref';
import { localPoint, type SlidePoint } from '../interactions';
import { pluginGeometryIndex } from '../plugins/geometry';
import type { PptxLink } from '../PptxEditor';
import { activatePeerlessSlide, jumpPeerlessSlide, peerlessJumpIndex } from './peerlessNavigation';
import { slideLinkOptions } from './slideMirror';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export type LinkClickHandler = (link: PptxLink, event: MouseEvent<HTMLElement>) => void;

function boxLinkAt(box: TextBoxPrimitive, point: SlidePoint): TextLinkTarget | null {
  const lines = box.lines.filter((line) => point.y >= line.y && point.y <= line.y + line.height);
  let paragraphStart = 0;
  for (const { links = [], runs } of box.paragraphs) {
    for (const link of links) for (const line of lines) for (const run of line.runs) {
      const start = Math.max(run.start, paragraphStart + link.start);
      const end = Math.min(run.end, paragraphStart + link.end);
      if (start >= end || point.x < run.x || point.x > run.x + run.width) continue;
      if (start === run.start && end === run.end) return link.target;
      const stops = line.caretStops.filter((stop) => stop.position >= start && stop.position <= end).map((stop) => stop.x);
      if (stops.length > 1 && point.x >= Math.min(...stops) && point.x <= Math.max(...stops)) return link.target;
    }
    paragraphStart += runs.reduce((length, run) => length + run.text.length, 1);
  }
  return null;
}

/** The link whose text is drawn at a slide point, unless another shape covers it. */
export function slideLinkAt(list: SlideDisplayList, point: SlidePoint): TextLinkTarget | null {
  if (point.x < 0 || point.y < 0 || point.x > list.width || point.y > list.height) return null;
  const index = pluginGeometryIndex(list);
  const hit = hitGeometry(index, point);
  if (hit?.kind !== 'text') return null;
  for (const { primitive, transforms } of index.hits) {
    if (primitive.kind !== 'textBox' || primitive.shapeId !== hit.shapeId || primitive.storyId !== hit.storyId) continue;
    const target = boxLinkAt(primitive, transforms.reduce((local, transform) => localPoint(transform, local), point));
    if (target) return target;
  }
  return null;
}

export function resolveSlideLink(run: PeerlessPresentation, target: TextLinkTarget): PptxLink | null {
  if (target.kind === 'url') {
    const href = sanitizeHref(target.href, slideLinkOptions);
    if (!href) return null;
    try { return { kind: 'url', href: new URL(href).href }; } catch { return null; }
  }
  const index = target.kind === 'slide' ? target.index : peerlessJumpIndex(run, target.jump);
  return index !== null && run.client.state.slides[index] ? { kind: 'slide', slide: index + 1 } : null;
}

export function followSlideLink(run: PeerlessPresentation, target: TextLinkTarget,
  event: MouseEvent<HTMLElement>, onLinkClick?: LinkClickHandler): void {
  const link = resolveSlideLink(run, target);
  try {
    if (!link || (onLinkClick && event.isDefaultPrevented())) return;
    onLinkClick?.(link, event);
    if (onLinkClick && event.isDefaultPrevented()) return;
  } finally {
    event.preventDefault();
  }
  if (link.kind === 'url') window.open(link.href, '_blank', 'noopener,noreferrer');
  else if (target.kind === 'jump') jumpPeerlessSlide(run, target.jump);
  else void activatePeerlessSlide(run, run.client.state.slides[link.slide - 1]!.id).catch(() => {});
}
