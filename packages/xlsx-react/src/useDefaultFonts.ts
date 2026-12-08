import { useCallback, useLayoutEffect, useMemo, useRef } from 'react';
import type { DisplayList, WorkbookSession, XlsxFontFace, XlsxPngFont, XlsxPngTarget } from '@betteroffice/xlsx';
import type { FontEnvironment } from '@betteroffice/fonts';
import type { RemoteFontProvider } from '@betteroffice/fonts/remote';
import type { createDefaultFontPainter, xlsxDefaultFontManager } from './defaultFonts';
import type { FontFaceLoader } from '../../../shared/fontFaceRequest';

export const defaultFontPainterModule = { load: () => import('./defaultFonts') };

type WorkerFonts = {
  environment: FontEnvironment;
  prepared?: Awaited<ReturnType<typeof xlsxDefaultFontManager.prepare>>;
};

export function useDefaultFonts(
  owner: unknown, decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined,
  defaultFonts: boolean | undefined, repaint: () => void, settled?: () => void,
  remoteFonts?: RemoteFontProvider, loadFontFace?: FontFaceLoader, worker?: WorkerFonts,
) {
  const remote = JSON.stringify(remoteFonts);
  const source = worker?.environment.source;
  const prepared = worker?.prepared;
  const loadFontFaceRef = useRef(loadFontFace);
  loadFontFaceRef.current = loadFontFace;
  const hostFaces = Boolean(loadFontFace);
  const preparedRef = useRef({ prepared, hostFaces });
  preparedRef.current = { prepared, hostFaces };
  const repaintRef = useRef(repaint);
  repaintRef.current = repaint;
  const settledRef = useRef(settled);
  settledRef.current = settled;
  const state = useRef<{ owner: unknown; painter?: ReturnType<typeof createDefaultFontPainter>; last?: DisplayList }>(undefined);
  const openingFrame = useRef<DisplayList>(undefined);
  useLayoutEffect(() => {
    if (source) repaintRef.current();
  }, [source, prepared]);
  useLayoutEffect(() => {
    if (defaultFonts === false || source?.kind === 'backstop' || decoder === undefined) return;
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
          remoteFonts: remote === undefined ? undefined : JSON.parse(remote) as RemoteFontProvider,
          ...(source ? { source, prepared } : {}),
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
  }, [owner, decoder, defaultFonts, remote, hostFaces, source, prepared]);
  const withPreparedFaces = useCallback((list: DisplayList) => {
    const { prepared, hostFaces } = preparedRef.current;
    return prepared?.withFaces(list, !hostFaces) ?? list;
  }, []);
  const paintWithFonts = useCallback((displayList: DisplayList, paint: (list: DisplayList) => void): boolean => {
    const current = state.current;
    if (current && current.owner == null) openingFrame.current = displayList;
    if (current?.painter) return current.painter.paint(displayList, (list) => paint(withPreparedFaces(list)));
    paint(withPreparedFaces(displayList));
    if (!current) return true;
    current.last = displayList;
    return false;
  }, [withPreparedFaces]);
  return useMemo(() => Object.assign(paintWithFonts, {
    preload: (displayList: DisplayList, idle: () => boolean) => { state.current?.painter?.preload(displayList, idle); },
    withScriptFonts: (displayList: DisplayList) => withPreparedFaces(state.current?.painter?.withScriptFonts?.(displayList) ?? displayList),
  }), [paintWithFonts, withPreparedFaces]);
}

/** The faces a PNG export should paint `fonts` with, as the editor paints them; none when default fonts are off. */
export async function editorExportFaces(
  fonts: readonly XlsxPngFont[], decoder: WorkbookSession['call']['decodeFontFace'] | null | undefined, defaultFonts: boolean | undefined,
  target?: XlsxPngTarget, worker?: WorkerFonts,
): Promise<XlsxFontFace[] | undefined> {
  if (defaultFonts === false || (!worker && fonts.length === 0)) return undefined;
  const source = worker?.environment.source;
  const prepared = worker?.prepared;
  const app = new Map(Array.from(prepared?.appFaces.values() ?? [], (face) => [face, face] as const));
  const fromSource: XlsxPngFont[] = [];
  for (const font of fonts) {
    const face = prepared?.appFaceFor(font);
    if (face) {
      app.set(face, { ...face, family: font.family });
    } else fromSource.push(font);
  }
  if (source?.kind === 'backstop' || source?.kind === 'google') return [...app.values()];
  const reported = new Set<Error>();
  const faces = fromSource.length ? await defaultFontPainterModule.load().then(({ exportFaces }) =>
    exportFaces(fromSource, decoder, reported, source)) : [];
  if (app.size || faces.length || source?.kind === 'provider'
    || (source?.kind === 'bundled' && (source.baseUrl !== undefined || source.packs.length !== 3))) {
    return [...faces, ...app.values()];
  }
  if (target && reported.size) {
    Object.defineProperty(target, Symbol.for('@betteroffice/xlsx/reportedFontCdnErrors'), { value: reported });
  }
  return undefined;
}
