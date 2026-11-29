import { useLayoutEffect, useRef, useState, type RefObject } from 'react';
import { clampZoom } from '../../../commands/evaluate';
import { OUTLINE_BUTTON_RIGHT_EDGE } from '../../DocumentOutline';
import { RULER_WIDTH } from '../../ui/VerticalRuler';

const PAGE_FIT_MARGIN = 5;

export function useInitialPageFit(
  scroller: RefObject<HTMLDivElement | null>,
  initialZoom: number | undefined,
  pageWidth: number,
  chrome: { showOutlineButton: boolean; reserveRuler: boolean },
  zoom: number,
  setZoom: (zoom: number) => void,
) {
  const pending = useRef(initialZoom === undefined);
  const [fitted, setFitted] = useState(false);
  const left = (chrome.showOutlineButton ? OUTLINE_BUTTON_RIGHT_EDGE : PAGE_FIT_MARGIN) +
    (chrome.reserveRuler ? RULER_WIDTH : 0);
  const right = PAGE_FIT_MARGIN;

  useLayoutEffect(() => {
    if (zoom !== 1) pending.current = false;
    const element = scroller.current;
    if (!pending.current || !element || pageWidth <= 0) return;

    const fit = () => {
      const width = element.clientWidth;
      if (width <= 0) return false;
      pending.current = false;
      if (width < pageWidth + 2 * PAGE_FIT_MARGIN) {
        setFitted(true);
        setZoom(clampZoom((width - left - right) / pageWidth));
      }
      return true;
    };

    if (fit() || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(() => {
      if (fit()) observer.disconnect();
    });
    observer.observe(element);
    return () => observer.disconnect();
  }, [scroller, pageWidth, left, right, zoom, setZoom]);

  return fitted && zoom < 1 ? { left, right } : undefined;
}
