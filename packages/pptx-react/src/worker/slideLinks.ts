import type { MouseEvent } from 'react';
import type { SlideDisplayList, SlidePrimitive, TextBoxPrimitive, TextLinkTarget } from '@betteroffice/pptx';
import { hitGeometry } from '@betteroffice/pptx/worker';
import { lineLetters, mixedLetters, RIGHT_TO_LEFT } from '@betteroffice/shared/pptxLineLetters';
import { sanitizeHref } from '@betteroffice/shared/safeHref';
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
      const letters = run.glyphs.length === 0 ? null
        : mixedLetters(line) ?? (RIGHT_TO_LEFT.test(run.text) ? lineLetters(line) : null);
      if (letters) {
        if (letters.some((letter) => letter.start < end && letter.end > start && point.x >= letter.left && point.x <= letter.right)) return link.target;
        continue;
      }
      const stops = line.caretStops.filter(({ position }) => position >= run.start && position <= run.end)
        .sort((a, b) => a.position - b.position);
      if (stops.some((stop, i) => i > 0 && (stop.position === stops[i - 1].position || stop.x <= stops[i - 1].x))) continue;
      const range = stops.filter(({ position }) => position >= start && position <= end);
      if (range.length > 1 && point.x >= range[0].x && point.x <= range[range.length - 1].x) return link.target;
    }
    paragraphStart += runs.reduce((length, run) => length + run.text.length, 1);
  }
  return null;
}

function coveredByArtwork(list: SlideDisplayList, path: readonly SlidePrimitive[], point: SlidePoint): boolean {
  let siblings = list.primitives;
  for (const layer of path) {
    for (let i = siblings.length - 1; i >= 0 && siblings[i] !== layer; i--) {
      const item = siblings[i];
      if (item.shapeId) continue;
      const { x, y } = localPoint(item, point);
      if (x >= item.x && x <= item.x + item.w && y >= item.y && y <= item.y + item.h) return true;
    }
    if (layer.kind !== 'chart' && layer.kind !== 'table') break;
    siblings = layer.primitives;
    point = localPoint(layer, point);
  }
  return false;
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
    if (target) return coveredByArtwork(list, transforms, point) ? null : target;
  }
  return null;
}

export function resolveSlideLink(run: PeerlessPresentation, target: TextLinkTarget): PptxLink | null {
  if (target.kind === 'url') {
    const href = sanitizeHref(target.href, slideLinkOptions);
    if (!href) return null;
    try { return { kind: 'url', href: new URL(href).href }; } catch { return null; }
  }
  if (!run.current) return null;
  const index = target.kind === 'slide' ? target.index : peerlessJumpIndex(run, target.jump);
  return index !== null && run.client.state.slides[index] ? { kind: 'slide', slide: index + 1 } : null;
}

export function followSlideLink(run: PeerlessPresentation, target: TextLinkTarget,
  event: MouseEvent<HTMLElement>, onLinkClick?: LinkClickHandler): boolean {
  const link = resolveSlideLink(run, target);
  try {
    if (!link || (onLinkClick && event.isDefaultPrevented())) return false;
    onLinkClick?.(link, event);
    if (onLinkClick && event.isDefaultPrevented()) return false;
  } finally {
    event.preventDefault();
  }
  if (link.kind === 'url') window.open(link.href, '_blank', 'noopener,noreferrer');
  else if (target.kind === 'jump') return jumpPeerlessSlide(run, target.jump) !== null;
  else void activatePeerlessSlide(run, run.client.state.slides[link.slide - 1]!.id).catch(() => {});
  return true;
}
