import type { WorkbookSession } from '@betteroffice/xlsx';
import {
  hasConfiguredFontDefaults, normalizeFontOptions, toFontWorkerOptions,
  type FontEnvironment, type FontOptions, type FontWorkerOptions,
} from '@betteroffice/fonts/options';
import type { XlsxAsyncEditorProps } from './XlsxEditor.types';
import { defaultFontPainterModule, type WorkerFonts } from './useDefaultFonts';
import type { XlsxSessionPaint } from '../../../shared/office-session/xlsxSessionPaint';

const warnedFontAliases = new Set<string>();

function warnFontAlias(alias: 'remoteFonts' | 'loadFontFace', replacement: 'fontSource' | 'fonts'): void {
  if (typeof process === 'undefined' || process.env?.NODE_ENV === 'production' || warnedFontAliases.has(alias)) return;
  warnedFontAliases.add(alias);
  console.warn(`${alias} is deprecated; use ${replacement}`);
}

type FontProps = Pick<XlsxAsyncEditorProps, 'fontSource' | 'fontLoading' | 'fonts' | 'defaultFonts' | 'remoteFonts' | 'loadFontFace'>;

export function openFontEnvironment({ fontSource, fontLoading, fonts, defaultFonts, remoteFonts, loadFontFace }: FontProps, warnAliases: boolean) {
  const aliases = { defaultFonts, remoteFonts, loadFontFace };
  const browser = typeof document !== 'undefined';
  if (fontSource === undefined && fontLoading === undefined && fonts === undefined) {
    const environment = normalizeFontOptions({ browser: defaultFonts !== undefined || browser });
    const legacy = !hasConfiguredFontDefaults();
    if (legacy || defaultFonts === undefined) return { environment, aliases, legacy };
  }
  if (warnAliases) {
    if (fontSource !== undefined && remoteFonts !== undefined) warnFontAlias('remoteFonts', 'fontSource');
    if (fonts !== undefined && loadFontFace !== undefined) warnFontAlias('loadFontFace', 'fonts');
  }
  const aliasSource = defaultFonts === false ? 'backstop' : defaultFonts === true ? 'bundled' : undefined;
  const optionSource = warnAliases || fontSource !== undefined ? fontSource : aliasSource;
  const environment = normalizeFontOptions({
    options: { fontSource: optionSource, fontLoading, fonts: fonts as FontOptions['fonts'] },
    aliases: warnAliases ? { fontSource: aliasSource } : undefined,
    aliasNames: { fontSource: 'defaultFonts' }, browser,
  });
  return { environment, aliases, legacy: false };
}

export interface FontPreparation {
  source: FontEnvironment['source'];
  options: FontWorkerOptions;
  aliases: Pick<FontProps, 'remoteFonts' | 'loadFontFace'>;
}

/** What to prepare for an opened font environment, or undefined when only deprecated font props are in use. */
export function fontPreparation(
  { environment, aliases: { remoteFonts, loadFontFace }, legacy }: ReturnType<typeof openFontEnvironment>, fonts: FontProps['fonts'],
): FontPreparation | undefined {
  return legacy ? undefined : {
    source: environment.source, options: toFontWorkerOptions(environment),
    aliases: {
      remoteFonts: typeof remoteFonts === 'object' && remoteFonts ? { cssUrl: String(remoteFonts.cssUrl) } : remoteFonts,
      loadFontFace: fonts === undefined ? loadFontFace : undefined,
    },
  };
}

/**
 * The fonts of a workbook that opens whatever happens to them: an app face or a pack that cannot load is reported once and
 * left out, and the text then asks for the faces it needs. Invalid options reject.
 */
export async function prepareFonts(
  { source, options, aliases }: FontPreparation, decoder: WorkbookSession['call']['decodeFontFace'] | null,
  signal: AbortSignal, onError: (error: Error) => void, sessionPaint?: XlsxSessionPaint,
): Promise<WorkerFonts> {
  const report = (error: Error) => { if (!signal.aborted) onError(error); };
  let missing = false;
  const onMissing = (error: Error) => {
    if (missing) return;
    missing = true;
    report(error);
  };
  const faces = new Set<string>();
  const onFaceError = (error: Error) => {
    if (faces.has(error.message)) return;
    faces.add(error.message);
    report(error);
  };
  let onDemand = options.loading === 'on-demand';
  const onPackError = (error: Error) => {
    onDemand = true;
    if ('code' in error && error.code === 'MissingFontPack') onMissing(error);
    else report(error);
  };
  const { createDefaultFontPainter, xlsxDefaultFontManager } = await defaultFontPainterModule.load();
  signal.throwIfAborted();
  const prepared = options.faces.length || (options.loading === 'preload' && source.kind === 'bundled' && source.packs.length)
    ? await xlsxDefaultFontManager.prepare(options, decoder, signal, sessionPaint, onFaceError, onPackError) : undefined;
  signal.throwIfAborted();
  const worker: WorkerFonts = { source, prepared, painter: createDefaultFontPainter(decoder, () => worker.repaint?.(), {
    ...aliases, source, prepared, onSettled: () => worker.settled?.(), ...(sessionPaint ? { sessionPaint } : {}),
    onMissing: onDemand ? onMissing : undefined,
  }) };
  signal.addEventListener('abort', () => worker.painter.dispose(), { once: true });
  return worker;
}

/** Whether `"backstop"` was asked for, by the editor or by `configureFonts`: the editors without font options then load no fonts either. */
export function fontDownloadsOff(props: object): boolean {
  const { fontSource } = props as Pick<FontProps, 'fontSource'>;
  return fontSource === undefined
    ? hasConfiguredFontDefaults() && normalizeFontOptions({}).source.kind === 'backstop' : fontSource === 'backstop';
}
