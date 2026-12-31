"use client";

import { useEffect, useState, type RefObject } from "react";
import { useWanted } from "./editors";

type Connection = { saveData?: boolean; effectiveType?: string };

export function mayStartAlone(): boolean {
  const connection = (navigator as Navigator & { connection?: Connection }).connection;
  if (connection?.saveData || (connection?.effectiveType && connection.effectiveType !== "4g")) return false;
  if (new URLSearchParams(location.search).has("still")) return false;
  return matchMedia("(min-width: 64rem) and (hover: hover) and (pointer: fine)").matches;
}

const idle = (run: () => void) =>
  "requestIdleCallback" in window ? requestIdleCallback(run, { timeout: 2500 }) : setTimeout(run, 600);

/**
 * True when the editor should load: at once when a visitor asks for it, or by itself on a desktop
 * with a fast line, after the page has loaded, is idle and shows the element.
 */
export function useAutoStart(element: RefObject<HTMLElement | null>): boolean {
  const wanted = useWanted();
  const [alone, setAlone] = useState(false);

  useEffect(() => {
    const target = element.current;
    if (!target || !mayStartAlone()) return;
    let cancelled = false;
    const observer = new IntersectionObserver((entries) => {
      if (!entries.some((entry) => entry.isIntersecting)) return;
      observer.disconnect();
      const start = () => idle(() => !cancelled && setAlone(true));
      if (document.readyState === "complete") start();
      else window.addEventListener("load", start, { once: true });
    });
    observer.observe(target);
    return () => {
      cancelled = true;
      observer.disconnect();
    };
  }, [element]);

  return wanted || alone;
}
