import { useLayoutEffect, useRef, useState, type RefObject } from 'react';
import { clampZoom } from '../../../commands/evaluate';

export default function useInitialPageFit(
  scroller: RefObject<HTMLDivElement | null>,
  initialZoom: number | undefined,
  widthAtFullZoom: number,
  zoom: number,
  setZoom: (zoom: number) => void,
): boolean {
  const pending = useRef(initialZoom === undefined);
  const [fitted, setFitted] = useState(false);

  useLayoutEffect(() => {
    if (zoom !== 1) pending.current = false;
    const element = scroller.current;
    if (!pending.current || !element || widthAtFullZoom <= 0) return;

    const fit = () => {
      const width = element.clientWidth;
      if (width <= 0) return false;
      pending.current = false;
      if (width < widthAtFullZoom) {
        setFitted(true);
        setZoom(clampZoom(width / widthAtFullZoom));
      }
      return true;
    };

    if (fit() || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(() => {
      if (fit()) observer.disconnect();
    });
    observer.observe(element);
    return () => observer.disconnect();
  }, [scroller, widthAtFullZoom, zoom, setZoom]);

  return fitted;
}
