import {
  FontOptionsError, fontPropsKey, normalizeFontOptions,
  type FontDefinition, type FontEnvironment, type FontOptions,
} from '@betteroffice/fonts/options';
import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { shouldSlicePresentationFonts } from '@betteroffice/shared/office-session/render/pptxSlicedFonts';
import type { FontPolicyOption } from '@betteroffice/shared/pptxDefaultFonts';
import { isMissingFontPack, versionedBundledRoot } from '@betteroffice/shared/pptxMissingFontPack';
import type { FontOptionsOpen, FontRouteProps, LegacyFont } from './fontOptionsRoute';
import type { PptxAsyncEditorProps } from './PptxEditor';
import type { PptxBundledFont } from './bundledFonts';
import { adaptFontProvider, type FontOptionsFaceLoader } from './fontOptionsProvider';
import { useFontWarning } from './fontFaces';
import {
  appFontError, createAppFontLoader, fontOptionsDeadline, isWoff2, sfntAppFace, UnsupportedAppFont, untilAborted,
} from './fontOptionsFaces';

const PRELOAD_WAIT_MS = 30_000;
const APP_FACE_WAIT_MS = 4_000;

type SessionFontProps = Pick<FontRouteProps, 'defaultFonts' | 'loadFontFace'> & FontPolicyOption & {
  fonts: readonly LegacyFont[];
  loadHostFontFace?: FontOptionsFaceLoader;
  warnFontFaces?: (error?: Error) => void;
  reportMissingFontPack?: (error: Error) => void;
  experimentalSlicedFonts: boolean;
};

function explicitDefaults({ source, loading, faces }: FontEnvironment): Required<FontOptions> {
  return {
    fontSource: source.kind === 'bundled'
      ? { bundled: { packs: source.packs, profile: source.profile, baseUrl: source.baseUrl } }
      : source.kind === 'provider' ? source.provider : source.kind,
    fontLoading: loading,
    fonts: faces.map(({ family, weight, style, src, data }) => ({
      family, weight, style, ...(src === undefined ? { data: data! } : { src }),
    })),
  };
}

function toSessionFontProps(environment: FontEnvironment, descriptors: PptxBundledFont[], {
  defaultFonts, loadFontFace, experimentalSlicedFonts,
}: Pick<SessionFontProps, 'defaultFonts' | 'loadFontFace' | 'experimentalSlicedFonts'>, legacyBytes: ReadonlySet<object>) {
  const { source, faces: fontDefinitions, loading } = environment;
  const host = source.kind !== 'bundled';
  const provider = host ? adaptFontProvider(source.kind === 'provider' ? source.provider : undefined) : undefined;
  const fontPolicy = host ? { kind: 'host' as const }
    : source.kind === 'bundled' && (source.packs.length !== 3 || source.baseUrl !== undefined)
      ? { kind: source.kind, packs: source.packs, ...(source.baseUrl === undefined ? {} : { baseUrl: source.baseUrl }) }
      : undefined;
  const loadAppFont = createAppFontLoader();
  const remote = fontDefinitions.filter((face) => face.src !== undefined);
  let fontError: Error | undefined;
  const fonts: LegacyFont[] = [];
  const woff2 = new Set<LegacyFont>();
  for (const { family, bold, italic, data } of fontDefinitions) {
    if (data === undefined) continue;
    const legacy = legacyBytes.has(data);
    const error = legacy ? undefined : appFontError(data);
    if (error) { fontError ??= error; continue; }
    const face = { family, bold, italic, bytes: data instanceof Uint8Array ? data : new Uint8Array(data) };
    if (!legacy && isWoff2(face.bytes)) woff2.add(face);
    fonts.push(face);
  }
  if (source.kind !== 'google') fonts.push(...descriptors.map((font) =>
    font.baseUrl === undefined && source.kind === 'bundled' && source.baseUrl !== undefined
      ? Object.defineProperty({ ...font, baseUrl: source.baseUrl }, versionedBundledRoot, { value: true }) : font));
  const loadHostFontFace: FontOptionsFaceLoader | undefined = provider || fontDefinitions.length ? async (request, warn, signal, retry) => {
    if (signal.aborted) return null;
    const { family, bold, italic } = request;
    if (!('kind' in request) || request.kind === 'primary') {
      const name = family.trim().toLowerCase();
      const face = remote.find((font) => font.family.toLowerCase() === name && font.bold === bold && font.italic === italic);
      if (face) {
        try { return { family, bold, italic, bytes: await loadAppFont(face.family, face.src!, signal, APP_FACE_WAIT_MS) }; }
        catch (error) {
          if (signal.aborted) return null;
          warn(error instanceof UnsupportedAppFont || error instanceof FontOptionsError ? error : undefined);
          retry?.();
        }
      }
    }
    return provider && 'kind' in request ? provider(request, warn, signal) : null;
  } : undefined;
  const props: SessionFontProps = {
    fonts: woff2.size ? fonts.filter((face) => !woff2.has(face)) : fonts, loadHostFontFace,
    defaultFonts, loadFontFace, experimentalSlicedFonts: !fontPolicy && loading !== 'preload' && experimentalSlicedFonts,
    ...(fontPolicy ? { fontPolicy } : {}),
    ...(!host && fontDefinitions.length ? { appFontFaces: true } : {}),
  };
  const preloading = loading === 'preload' && (fontDefinitions.length > 0 || source.kind === 'bundled' && source.packs.length > 0);
  const preload = preloading || woff2.size
    ? async (file: Uint8Array, signal: AbortSignal) => {
      signal.throwIfAborted();
      if (woff2.size) {
        const decoded = await Promise.allSettled(fonts.map(async (face) => {
          if (!woff2.has(face) || !('bytes' in face)) return face;
          const bytes = await sfntAppFace(face.family, face.bytes);
          return bytes instanceof ArrayBuffer ? { ...face, bytes: new Uint8Array(bytes) } : face;
        }));
        signal.throwIfAborted();
        props.fonts = decoded.flatMap((result) => result.status === 'fulfilled' ? [result.value] : []);
        const failed = decoded.find((result): result is PromiseRejectedResult => result.status === 'rejected');
        if (failed) throw failed.reason;
      }
      if (!preloading) return;
      if (fontError) throw fontError;
      await Promise.all([
        source.kind === 'bundled' && source.packs.length > 0
          ? import('./bundledFontsLoad').then(({ warmBundledFonts }) => warmBundledFonts(file, source, signal)) : undefined,
        ...remote.map(({ family, src }) => loadAppFont(family, src!, signal)),
      ]);
    } : undefined;
  return { props, preload, fontError };
}

function rawKey({ fontSource, fontLoading, fonts }: FontRouteProps) {
  const key = fontPropsKey({ fontSource, fontLoading, fonts: fonts as readonly FontDefinition[] | undefined });
  const bytes: Uint8Array[] = [];
  try {
    const legacy = Array.isArray(fonts) && Array.from(fonts as NonNullable<FontRouteProps['fonts']>, (font) => {
      if (!font || typeof font !== 'object' || 'src' in font || 'data' in font) return null;
      if ('face' in font) {
        const { family, file, weight, style, byteLength, metricCompatWith, script } = font.face;
        return [family, file, weight, style, byteLength, metricCompatWith, script, font.baseUrl?.toString()];
      }
      if ('bytes' in font) {
        bytes.push(font.bytes);
        return [!!font.bold, !!font.italic];
      }
      return null;
    });
    return { key: key + JSON.stringify(legacy), bytes };
  } catch {
    return { key, bytes: [] };
  }
}

const snapshots = new WeakMap<FontOptionsOpen, {
  key: ReturnType<typeof rawKey>; session: ReturnType<typeof toSessionFontProps> | FontOptionsError; notice?: FontOptionsError;
}>();

export function warnFontOptionsChange(warned: { current: boolean }) {
  if (warned.current || typeof process === 'undefined' || process.env?.NODE_ENV === 'production') return;
  warned.current = true;
  console.warn('PptxEditor reads fontSource, fontLoading and fonts when a presentation opens. Changes apply at the next open.');
}

function readOpen(open: FontOptionsOpen) {
  const cached = snapshots.get(open);
  if (cached) return cached;
  const { props, defaults } = open;
  const { fontSource, fontLoading, fonts, defaultFonts, loadFontFace, experimentalSlicedFonts } = props;
  const key = rawKey(props);
  let session: ReturnType<typeof toSessionFontProps> | FontOptionsError;
  let notice: FontOptionsError | undefined;
  try {
    const descriptors: PptxBundledFont[] = [];
    const definitions: FontDefinition[] = [];
    const legacyBytes = new Set<object>();
    const isArray = Array.isArray(fonts);
    if (isArray) {
      for (const font of fonts as NonNullable<FontRouteProps['fonts']>) {
        if (font && typeof font === 'object' && !('src' in font || 'data' in font)) {
          if ('face' in font) {
            descriptors.push(font);
            continue;
          }
          if ('bytes' in font) {
            legacyBytes.add(font.bytes);
            definitions.push({ family: font.family, data: font.bytes,
              weight: font.bold ? 700 : 400, style: font.italic ? 'italic' : 'normal' });
            continue;
          }
        }
        definitions.push(font as FontDefinition);
      }
    }
    const aliasSource = defaultFonts === false ? 'backstop' : defaultFonts || loadFontFace ? 'bundled' : undefined;
    const fallback = explicitDefaults(defaults);
    const environment = normalizeFontOptions({
      options: {
        fontSource: fontSource === undefined && aliasSource === undefined ? fallback.fontSource : fontSource,
        fontLoading: fontLoading === undefined ? fallback.fontLoading : fontLoading,
        fonts: isArray ? definitions : fonts === undefined ? fallback.fonts : fonts as readonly FontDefinition[],
      },
      aliases: { fontSource: aliasSource },
      aliasNames: { fontSource: defaultFonts === undefined ? 'loadFontFace' : 'defaultFonts' },
    });
    if (environment.source.kind === 'backstop' && descriptors.length) {
      throw new FontOptionsError('InvalidFontOptions', 'Bundled font descriptors are incompatible with fontSource "backstop"');
    }
    session = toSessionFontProps(environment, descriptors, {
      defaultFonts: environment.source.kind === 'backstop' ? false : fontSource === undefined ? defaultFonts : undefined,
      loadFontFace: fontSource === undefined && aliasSource === 'bundled' ? loadFontFace : undefined,
      experimentalSlicedFonts: shouldSlicePresentationFonts(experimentalSlicedFonts),
    }, legacyBytes);
    if (environment.source.kind === 'google') {
      notice = new FontOptionsError('UnsupportedSource', 'PptxEditor does not support fontSource "google"');
    }
  } catch (error) {
    session = error instanceof FontOptionsError ? error : new FontOptionsError('InvalidFontOptions', 'Invalid options');
  }
  const snapshot = { key, session, notice };
  snapshots.set(open, snapshot);
  return snapshot;
}

export function FontOptionsHost({ open, editorProps, warned, render, Failure, fallback }: {
  open: FontOptionsOpen;
  editorProps: PptxAsyncEditorProps & { file?: Uint8Array };
  warned: { current: boolean };
  render: (props: PptxAsyncEditorProps & { file?: Uint8Array } & SessionFontProps, legacy: boolean, sliced: boolean) => ReactNode;
  Failure: (props: Pick<PptxAsyncEditorProps, 'className' | 'style'> & { error: Error }) => ReactNode;
  fallback: ReactNode;
}) {
  const { key, session, notice } = readOpen(open);
  const error = session instanceof FontOptionsError ? session : notice;
  const reported = useRef<FontOptionsError | undefined>(undefined);
  const onError = useRef(editorProps.onError);
  onError.current = editorProps.onError;
  const warnFontFaces = useFontWarning(open);
  const [preloaded, setPreloaded] = useState<FontOptionsOpen>();
  const { preload, fontError } = session instanceof FontOptionsError ? {} : session;
  const missingFontPack = useMemo(() => ({ live: false, reported: false }), [open]);
  const reportMissingFontPack = useCallback((error: Error) => {
    if (!missingFontPack.live || missingFontPack.reported) return;
    missingFontPack.reported = true;
    try { onError.current?.(error, { recoverable: true }); } catch {}
  }, [missingFontPack]);
  useLayoutEffect(() => {
    missingFontPack.live = true;
    return () => { missingFontPack.live = false; };
  }, [missingFontPack]);
  useLayoutEffect(() => {
    const file = open.props.file;
    if (fontError) warnFontFaces(fontError);
    if (!file || !preload) { setPreloaded(undefined); return; }
    let active = true;
    const controller = new AbortController();
    const { signal } = controller;
    const stop = fontOptionsDeadline.start(PRELOAD_WAIT_MS, () => controller.abort(new Error('Timed out preloading presentation fonts')));
    const loading = Promise.resolve().then(() => preload(file, signal));
    void untilAborted(loading, signal).catch((error: unknown) => {
      if (!active) return;
      if (error instanceof UnsupportedAppFont) warnFontFaces(error);
      if (isMissingFontPack(error)) { reportMissingFontPack(error); return; }
      try { onError.current?.(error instanceof Error ? error : new Error(String(error)), { recoverable: true }); } catch {}
    }).finally(() => {
      stop();
      controller.abort();
      if (active) setPreloaded(open);
    });
    return () => { active = false; stop(); controller.abort(); };
  }, [open, preload, fontError, warnFontFaces, reportMissingFontPack]);
  useEffect(() => {
    if (!warned.current && typeof process !== 'undefined' && process.env?.NODE_ENV !== 'production') {
      const current = rawKey(editorProps);
      let changed = current.key !== key.key;
      try {
        changed ||= current.bytes.some((bytes, index) => {
          const original = key.bytes[index]!;
          return bytes !== original && (bytes.length !== original.length || !bytes.every((byte, offset) => byte === original[offset]));
        });
      } catch { changed = true; }
      if (changed) warnFontOptionsChange(warned);
    }
    if (error && error !== reported.current) {
      reported.current = error;
      try {
        if (error === notice) editorProps.onError?.(error, { recoverable: true });
        else editorProps.onError?.(error);
      } catch {}
    }
  });
  return session instanceof FontOptionsError
    ? <Failure error={session} className={editorProps.className} style={editorProps.style} />
    : preload && preloaded !== open ? fallback
      : render({ ...editorProps, ...session.props, warnFontFaces, reportMissingFontPack }, false,
        session.props.experimentalSlicedFonts);
}
