import { useCallback, useLayoutEffect, useMemo, useRef } from 'react';
import type { DisplayList, WorkbookSession, XlsxFontFace, XlsxPngFont, XlsxPngTarget } from '@betteroffice/xlsx';
import type { RemoteFontProvider } from '@betteroffice/fonts/remote';
import type { FontEnvironment } from '@betteroffice/fonts/options';
import type { createDefaultFontPainter, xlsxDefaultFontManager } from './defaultFonts';
import type { FontFaceLoader } from '../../../shared/fontFaceRequest';
import type { XlsxSessionPaint } from '../../../shared/office-session/xlsxSessionPaint';

export const defaultFontPainterModule = { load: () => import('./defaultFonts') };

type WorkerFonts = {
  source: FontEnvironment['source'];
  prepared?: Awaited<ReturnType<typeof xlsxDefaultFontManager.prepare>>;
  painter: ReturnType<typeof createDefaultFontPainter>;
  repaint?: () => void;
  settled?: () => void;
};

export function useDefaultFonts(
  owner: unknown, decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined,
  defaultFonts: boolean | undefined, repaint: () => void, settled?: () => void,
  remoteFonts?: RemoteFontProvider, loadFontFace?: FontFaceLoader, worker?: WorkerFonts,
  sessionPaint?: XlsxSessionPaint,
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
  useLayoutEffect(() => {
    if (worker) {
      const current = { owner, painter: worker.painter };
      state.current = current;
      worker.repaint = () => repaintRef.current();
      worker.settled = () => settledRef.current?.();
      return () => {
        worker.repaint = undefined;
        worker.settled = undefined;
        if (state.current === current) state.current = undefined;
      };
    }
    if (defaultFonts === false || decoder === undefined) return;
    const current: NonNullable<typeof state.current> = { owner };
    if (owner != null) {
      current.last = openingFrame.current;
      openingFrame.current = undefined;
    }
    state.current = current;
    void defaultFontPainterModule.load().then(({ createDefaultFontPainter }) => {
      if (state.current !== current) return;
      current.painter = createDefaultFontPainter(decoder, () => repaintRef.current(),
        { onSettled: () => settledRef.current?.(),
          ...(sessionPaint ? { sessionPaint } : {}),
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
      current.painter?.dispose();
      if (state.current === current) state.current = undefined;
    };
  }, [owner, decoder, defaultFonts, remote, hostFaces, worker, sessionPaint]);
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
  target?: XlsxPngTarget, worker?: WorkerFonts,
): Promise<XlsxFontFace[] | undefined> {
  const source = worker?.source;
  const backstop = source?.kind === 'backstop';
  const customRoot = source?.kind === 'bundled' && source.baseUrl !== undefined;
  if ((!worker && defaultFonts === false) || fonts.length === 0) return backstop || customRoot ? [] : undefined;
  const appFaces: XlsxFontFace[] = [];
  const prepared = worker?.prepared;
  const requests = prepared ? fonts.filter((font) => {
    const face = prepared.appFaceFor(font);
    if (!face) return true;
    appFaces.push({ ...face, family: font.family });
    return false;
  }) : fonts;
  if (backstop) return appFaces;
  const { exportFaces } = await defaultFontPainterModule.load();
  const reported = new Set<Error>();
  const faces = await exportFaces(requests, decoder, reported, source?.kind === 'google' && appFaces.length ? undefined : source);
  faces.push(...appFaces);
  if (faces.length) return faces;
  if (target && reported.size) {
    Object.defineProperty(target, Symbol.for('@betteroffice/xlsx/reportedFontCdnErrors'), { value: reported });
  }
  return customRoot ? [] : undefined;
}
