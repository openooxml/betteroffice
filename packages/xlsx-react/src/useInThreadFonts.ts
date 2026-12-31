import type { XlsxFontFace, XlsxPngFont, XlsxPngTarget } from '@betteroffice/xlsx';
import { useEffect, useMemo, useRef, useState } from 'react';
import type { XlsxAsyncSessionProps } from './XlsxEditor.types';
import { asError } from './worker/asError';
import { fontPreparation, openFontEnvironment, prepareWorkerFonts, type FontPreparation } from './fontEnvironment';
import { editorExportFaces, type WorkerFonts } from './useDefaultFonts';

/** The fonts of a workbook open in the page: `current` once they are prepared, `ready()` for work that has to wait for them. */
export interface InThreadFonts {
  current?: WorkerFonts;
  pending: boolean;
  ready(): Promise<WorkerFonts | undefined>;
}

/** For the editors without font options: they draw and export without any font download. */
export const withoutFontDownloads: InThreadFonts = { pending: false, ready: async () => undefined };

/** Invalid options draw without any font download, so a mistake never reaches a font host. */
const noDownloads: FontPreparation = {
  source: { kind: 'backstop' }, options: { source: { kind: 'backstop' }, loading: 'on-demand', faces: [] }, aliases: {},
};

function readFonts(props: XlsxAsyncSessionProps): { preparation?: FontPreparation; error?: Error } {
  try {
    return { preparation: fontPreparation(openFontEnvironment(props, true), props.fonts) };
  } catch (error) {
    return { preparation: noDownloads, error: asError(error) };
  }
}

/** Reads the font options when a workbook opens, as the worker editor does; undefined when only deprecated font props are in use. */
export function useInThreadFonts(props: XlsxAsyncSessionProps): InThreadFonts | undefined {
  const { file, collaboration } = props;
  const collaborative = collaboration !== undefined;
  const opened = useMemo(() => readFonts(props),
    [file, collaborative, collaboration?.clientId, collaboration?.initialUpdate]);
  const onError = useRef(props.onError);
  onError.current = props.onError;
  const pending = useRef<{ opened: typeof opened; fonts: Promise<WorkerFonts | undefined> }>(undefined);
  const [prepared, setPrepared] = useState<{ opened: typeof opened; fonts?: WorkerFonts }>();
  useEffect(() => {
    const { preparation, error } = opened;
    if (!file || !preparation) return;
    const controller = new AbortController();
    const report = (value: Error) => {
      if (controller.signal.aborted) return;
      try { onError.current?.(value, { recoverable: true }); } catch {}
    };
    if (error) report(error);
    let reportedMissing = false;
    const onMissing = (value: Error) => {
      if (reportedMissing) return;
      reportedMissing = true;
      report(value);
    };
    const reportedFaces = new Set<string>();
    const onFaceError = (value: Error) => {
      if (reportedFaces.has(value.message)) return;
      reportedFaces.add(value.message);
      report(value);
    };
    const fonts = prepareWorkerFonts(preparation, null, controller.signal, onMissing, { onFaceError })
      .catch((value: unknown) => {
        controller.signal.throwIfAborted();
        const failure = asError(value);
        if ('code' in failure && failure.code === 'MissingFontPack') onMissing(failure);
        else report(failure);
        return prepareWorkerFonts({ ...preparation, options: { ...preparation.options, loading: 'on-demand' } },
          null, controller.signal, onMissing, { onFaceError });
      })
      .catch(() => undefined);
    pending.current = { opened, fonts };
    void fonts.then((value) => { if (!controller.signal.aborted) setPrepared({ opened, fonts: value }); });
    return () => { controller.abort(); };
  }, [file, opened]);
  return useMemo(() => opened.preparation && {
    current: prepared?.opened === opened ? prepared.fonts : undefined,
    pending: prepared?.opened !== opened,
    ready: async () => pending.current?.opened === opened ? pending.current.fonts : undefined,
  }, [opened, prepared]);
}

/** The faces a PNG of the open workbook paints with; an empty list where the fonts could not be prepared, so the export loads none itself. */
export async function inThreadExportFaces(
  opened: InThreadFonts | undefined, fonts: readonly XlsxPngFont[], defaultFonts: boolean | undefined, target: XlsxPngTarget,
): Promise<XlsxFontFace[] | undefined> {
  if (!opened) return editorExportFaces(fonts, null, defaultFonts, target);
  const prepared = await opened.ready();
  return prepared ? editorExportFaces(fonts, null, undefined, undefined, prepared) : [];
}
