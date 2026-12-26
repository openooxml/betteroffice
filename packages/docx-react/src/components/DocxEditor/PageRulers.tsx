import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { effectiveZoom } from '@betteroffice/docx/layout/render';
import type { SectionProperties } from '@betteroffice/docx/types/document';
import { VerticalRuler, RULER_WIDTH } from '../ui/VerticalRuler';
import { Z_INDEX } from '../../styles/zIndex';
import { transformScale } from './internals/viewportBand';

export interface PageRulersProps {
  zoom: number;
  unit: 'inch' | 'cm';
  editable: (pageIndex: number) => boolean;
  sectionProps: (pageIndex: number) => SectionProperties | undefined;
  onTopMarginChange: (marginTwips: number, pageIndex: number) => void;
  onBottomMarginChange: (marginTwips: number, pageIndex: number) => void;
  onDragStart?: () => void;
  onDragEnd?: () => void;
}

interface RulerPage {
  index: number;
  /** Layout pixels from the top of the editor content. */
  top: number;
}

// Must match `.paged-editor__pages` padding-top (24 viewport + 24 pages container) in editor.css.
const FIRST_PAGE: readonly RulerPage[] = [{ index: 0, top: 48 }];
const OVERSCAN_PX = 100;

/** The pages near the scroller's box, found by bisection because a long document mounts every page. */
function pagesInView(content: HTMLElement, dragged: RulerPage | null): readonly RulerPage[] {
  const box = content.getBoundingClientRect();
  const scale = effectiveZoom(content) * transformScale(content);
  const scroller = content.closest('.docx-editor__scroll-container')?.getBoundingClientRect();
  const from = Math.max(0, scroller?.top ?? 0) - OVERSCAN_PX;
  const to = Math.min(window.innerHeight, scroller?.bottom ?? Infinity) + OVERSCAN_PX;
  const papers = content.querySelectorAll<HTMLElement>('.canvas-page[data-page-index]');
  const rulerPage = (paper: HTMLElement): RulerPage =>
    ({ index: Number(paper.dataset.pageIndex), top: (paper.getBoundingClientRect().top - box.top) / scale });
  let first = 0;
  for (let end = papers.length; first < end; ) {
    const middle = (first + end) >> 1;
    if (papers[middle]!.getBoundingClientRect().bottom > from) end = middle;
    else first = middle + 1;
  }
  const pages: RulerPage[] = [];
  for (let at = first; at < papers.length && papers[at]!.getBoundingClientRect().top < to; at++) pages.push(rulerPage(papers[at]!));
  if (dragged && !pages.some(({ index }) => index === dragged.index)) {
    // Its ruler ends the drag, so it stays even when the page itself is unmounted.
    const paper = content.querySelector<HTMLElement>(`.canvas-page[data-page-index="${dragged.index}"]`);
    pages.push(paper ? rulerPage(paper) : dragged);
  }
  return pages.length ? pages : FIRST_PAGE;
}

const samePages = (first: readonly RulerPage[], second: readonly RulerPage[]) =>
  first.length === second.length &&
  first.every(({ index, top }, at) => index === second[at]!.index && Math.abs(top - second[at]!.top) < 0.01);

/** A vertical ruler beside each page in view, with the margins of that page's section. */
export function PageRulers({ left, zoom, unit, editable, sectionProps, onTopMarginChange, onBottomMarginChange, onDragStart,
  onDragEnd }: PageRulersProps & { left: number }) {
  const layer = useRef<HTMLDivElement>(null);
  const dragged = useRef<RulerPage | null>(null);
  const frame = useRef<number | null>(null);
  const [pages, setPages] = useState(FIRST_PAGE);
  const measure = useCallback(() => {
    const content = layer.current?.parentElement;
    if (!content) return;
    const next = pagesInView(content, dragged.current);
    setPages((previous) => (samePages(previous, next) ? previous : next));
  }, []);
  const schedule = useCallback(() => {
    frame.current ??= requestAnimationFrame(() => {
      frame.current = null;
      measure();
    });
  }, [measure]);
  useLayoutEffect(measure, [measure, zoom]);
  useEffect(schedule);
  useEffect(() => {
    const content = layer.current!.parentElement!;
    const scroller = content.closest('.docx-editor__scroll-container');
    document.addEventListener('scroll', schedule, { capture: true, passive: true });
    window.addEventListener('resize', schedule);
    const resized = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(schedule);
    resized?.observe(content);
    if (scroller) resized?.observe(scroller);
    return () => {
      document.removeEventListener('scroll', schedule, { capture: true });
      window.removeEventListener('resize', schedule);
      resized?.disconnect();
      if (frame.current !== null) cancelAnimationFrame(frame.current);
      frame.current = null;
    };
  }, [schedule]);
  return (
    // Above the inline HF editor so it stays readable on horizontal scroll.
    <div ref={layer} style={{ position: 'absolute', left, top: 0, width: RULER_WIDTH, zIndex: Z_INDEX.ruler }}>
      {pages.map(({ index, top }) => (
        <VerticalRuler
          key={index}
          pageNumber={index + 1}
          zoom={zoom}
          unit={unit}
          editable={editable(index)}
          sectionProps={sectionProps(index)}
          onTopMarginChange={(twips) => onTopMarginChange(twips, index)}
          onBottomMarginChange={(twips) => onBottomMarginChange(twips, index)}
          onDragStart={() => { dragged.current = { index, top }; onDragStart?.(); }}
          onDragEnd={() => { dragged.current = null; onDragEnd?.(); schedule(); }}
          style={{ position: 'absolute', top }}
        />
      ))}
    </div>
  );
}
