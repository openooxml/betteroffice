import { useCallback, useLayoutEffect, useMemo, useRef, type RefObject } from 'react';
import type { DisplayList, WorkbookSession, XlsxFontFace, XlsxPngFont, XlsxPngTarget } from '@betteroffice/xlsx';
import type { RemoteFontProvider } from '@betteroffice/fonts/remote';
import type { createDefaultFontPainter } from './defaultFonts';
import type { FontFaceLoader } from '../../../shared/fontFaceRequest';

export const defaultFontPainterModule = { load: () => import('./defaultFonts') };

type WorkerFonts = {
  painter: ReturnType<typeof createDefaultFontPainter>;
  repaint?: () => void;
  settled?: () => void;
};

type ExportFonts = (fonts: readonly XlsxPngFont[], signal?: AbortSignal) => Promise<XlsxFontFace[] | undefined>;

export function useDefaultFonts(
  owner: unknown, decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined,
  defaultFonts: boolean | undefined, repaint: () => void, settled?: () => void,
  remoteFonts?: RemoteFontProvider, loadFontFace?: FontFaceLoader, worker?: WorkerFonts,
  exportRef?: RefObject<ExportFonts | null>, repaintCurrent?: () => void,
) {
  const remote = JSON.stringify(remoteFonts);
  const loadFontFaceRef = useRef(loadFontFace);
  loadFontFaceRef.current = loadFontFace;
  const hostFaces = Boolean(loadFontFace);
  const repaintRef = useRef(repaint);
  repaintRef.current = repaint;
  const settledRef = useRef(settled);
  settledRef.current = settled;
  const state = useRef<{ owner: unknown; painter?: ReturnType<typeof createDefaultFontPainter>; last?: DisplayList }>(undefined);
  const openingFrame = useRef<DisplayList>(undefined);
  const previous = useRef<{ owner: unknown; worker?: WorkerFonts }>(undefined);
  const nextWorker = useRef(worker);
  nextWorker.current = worker;
  const repaintCurrentRef = useRef(repaintCurrent);
  repaintCurrentRef.current = repaintCurrent;
  useLayoutEffect(() => {
    const switched = previous.current && previous.current.owner === owner && previous.current.worker !== worker;
    previous.current = { owner, worker };
    if (exportRef) exportRef.current = (fonts, signal) =>
      editorExportFaces(fonts, decoder, defaultFonts, undefined, worker, signal);
    if (worker) {
      const current = { owner, painter: worker.painter };
      state.current = current;
      worker.repaint = () => repaintRef.current();
      worker.settled = () => settledRef.current?.();
      if (switched) repaintCurrentRef.current?.();
      return () => {
        worker.repaint = undefined;
        worker.settled = undefined;
        if (state.current === current) state.current = undefined;
      };
    }
    if (defaultFonts === false || decoder === undefined) {
      if (switched) repaintCurrentRef.current?.();
      return;
    }
    const current: NonNullable<typeof state.current> = { owner };
    if (owner != null) {
      current.last = openingFrame.current;
      openingFrame.current = undefined;
    }
    state.current = current;
    if (switched) repaintCurrentRef.current?.();
    void defaultFontPainterModule.load().then(({ createDefaultFontPainter }) => {
      if (state.current !== current) return;
      current.painter = createDefaultFontPainter(decoder, () => repaintRef.current(),
        { onSettled: () => settledRef.current?.(),
          remoteFonts: remote === undefined ? undefined : JSON.parse(remote) as RemoteFontProvider,
          ...(hostFaces ? { loadFontFace: (request) => loadFontFaceRef.current?.(request) ?? Promise.resolve(null) } : {}) });
      if (current.last) current.painter.adopt(current.last);
    }, () => {
      if (state.current !== current) return;
      state.current = undefined;
      repaintRef.current();
      settledRef.current?.();
    });
    return () => {
      current.painter?.dispose(nextWorker.current !== undefined);
      if (state.current === current) state.current = undefined;
    };
  }, [owner, decoder, defaultFonts, remote, hostFaces, worker, exportRef]);
  const paintWithFonts = useCallback((displayList: DisplayList, paint: (list: DisplayList) => void): boolean => {
    const current = state.current;
    if (current && current.owner == null) openingFrame.current = displayList;
    if (current?.painter) return current.painter.paint(displayList, paint);
    paint(displayList);
    if (!current) return true;
    current.last = displayList;
    return false;
  }, []);
  return useMemo(() => Object.assign(paintWithFonts, {
    preload: (displayList: DisplayList, idle: () => boolean) => { state.current?.painter?.preload(displayList, idle); },
    withScriptFonts: (displayList: DisplayList) => state.current?.painter?.withScriptFonts?.(displayList) ?? displayList,
  }), [paintWithFonts]);
}

/** The faces a PNG export should paint `fonts` with, as the editor paints them; none when default fonts are off. */
export async function editorExportFaces(
  fonts: readonly XlsxPngFont[], decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined, defaultFonts: boolean | undefined,
  target?: XlsxPngTarget, worker?: WorkerFonts, signal?: AbortSignal,
): Promise<XlsxFontFace[] | undefined> {
  if (worker) return worker.painter.exportFaces(fonts, signal);
  if (defaultFonts === false || fonts.length === 0) return undefined;
  const { exportFaces } = await defaultFontPainterModule.load();
  const reported = new Set<Error>();
  const faces = await exportFaces(fonts, decoder, reported);
  if (faces.length) return faces;
  if (target && reported.size) {
    Object.defineProperty(target, Symbol.for('@betteroffice/xlsx/reportedFontCdnErrors'), { value: reported });
  }
  return undefined;
}
