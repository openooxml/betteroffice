import { forwardRef, useEffect, useLayoutEffect, useMemo, useRef } from 'react';
import { FontOptionsError, fontOptionsKey, fontPropsKey, normalizeFontOptions, toFontWorkerOptions } from '@betteroffice/fonts/options';
import type { FontDefinition, FontEnvironment, FontProvider, FontWorkerOptions } from '@betteroffice/fonts/options';
import type { EmbeddedFontFace } from '@betteroffice/docx/utils';
import type { DocxEditorProps, DocxEditorRef } from '../../DocxEditor';
import { hostedFontKey, hostedFontProvider } from '../../../hooks/hostedFonts';
import { PeerlessDocxEditor } from './PeerlessDocxEditor';
import { backstopProvider } from './baseLatinProvider';
import type { PreparedSource } from './preparedFontSource';
import { preloadedAppFontFaces } from './workerFonts';

type MeasurementProvider = DocxEditorProps['measurementFontProvider'];

function rawFontProps({ fontSource, fontLoading, fonts }: DocxEditorProps) {
  return { fontSource, fontLoading, fonts: fonts as readonly FontDefinition[] | undefined };
}

function isRuntimeDefault({ source, loading, faces }: FontEnvironment): boolean {
  return source.kind === 'bundled' && source.profile === 'full' && source.baseUrl === undefined &&
    source.packs.length === 3 && loading === 'on-demand' && faces.length === 0;
}

function aliasSource(provider: NonNullable<MeasurementProvider>): FontProvider {
  const resolveScriptFallback = provider.resolveScriptFallback?.bind(provider);
  const resolveLastResort = provider.resolveLastResort?.bind(provider);
  return {
    resolve: provider.resolve.bind(provider),
    resolveFamily: provider.resolveFamily?.bind(provider) ?? (() => undefined),
    resolveScriptFallback(script, ...args) {
      switch (script) {
        case 'arabic':
        case 'hebrew':
        case 'cjk-sc':
        case 'cjk-tc':
        case 'cjk-jp':
        case 'cjk-kr':
          return resolveScriptFallback?.(script, ...args);
        default:
          return undefined;
      }
    },
    resolveLastResort: (...args) => resolveLastResort?.(...args)!,
    resolveBaseLatin: provider.resolveBaseLatin?.bind(provider),
    resolveGlyphFallback: provider.resolveGlyphFallback?.bind(provider),
  } as FontProvider;
}

function prepareForOpen(
  source: PreparedSource, { loading, faces }: FontWorkerOptions, fonts: readonly FontDefinition[] | undefined,
  reportError: (error: Error) => void,
): NonNullable<MeasurementProvider> {
  let pending: Promise<NonNullable<MeasurementProvider>> | undefined;
  let appFaces: EmbeddedFontFace[] = [];
  const getProvider = () => pending ??= import('./preparedFontSource')
    .then(({ prepareFontSource }) => prepareFontSource(source, loading, faces))
    .then(prepared => {
      appFaces = prepared.appFaces;
      return prepared.provider;
    })
    .catch((error: unknown) => {
      try { reportError(error instanceof Error ? error : new Error(String(error))); } catch {}
      return backstopProvider;
    });
  if (loading === 'preload' && fonts) {
    preloadedAppFontFaces.set(fonts, async () => {
      await getProvider();
      return appFaces;
    });
  }
  return getProvider as unknown as NonNullable<MeasurementProvider>;
}

function snapshotFonts(props: DocxEditorProps, reportError: (error: Error) => void) {
  const options = rawFontProps(props);
  const { fontSource, fontLoading } = options;
  if (fontSource === undefined && fontLoading === undefined && isRuntimeDefault(normalizeFontOptions({}))) return null;

  const { measurementFontProvider, preloadFontScripts } = props;
  const alias = hostedFontKey(measurementFontProvider) ? undefined : measurementFontProvider;
  const environment = normalizeFontOptions({
    options,
    aliases: { fontSource: alias && aliasSource(alias) },
    aliasNames: { fontSource: 'measurementFontProvider' },
    browser: true,
  });
  const { source } = environment;
  const backstop = source.kind === 'backstop' || source.kind === 'google';
  const workerOptions = toFontWorkerOptions(environment);
  const faces: FontDefinition[] = workerOptions.faces.map(({ family, weight, style, src, data }) =>
    data === undefined ? { family, weight, style, src: src! } : { family, weight, style, data });
  const fonts = faces.length ? faces : undefined;
  const liveAlias = fontSource === undefined && alias !== undefined;
  const prepared = (source.kind === 'bundled' || source.kind === 'provider') &&
    ((!liveAlias && workerOptions.loading === 'preload') ||
      (source.kind === 'bundled' && (source.packs.length !== 3 || source.baseUrl !== undefined)))
    ? prepareForOpen(source, workerOptions, fonts, reportError) : undefined;
  return {
    key: fontOptionsKey({ environment, aliases: { measurementFontProvider, preloadFontScripts } }),
    propsKey: fontPropsKey(options),
    fontLoading: workerOptions.loading,
    fonts,
    provider: prepared ?? (backstop ? backstopProvider : fontSource !== undefined && source.kind === 'provider'
      ? aliasSource(source.provider) : hostedFontProvider(undefined, fonts)),
    backstop,
    liveProvider: !prepared && !backstop && fontSource === undefined,
    unsupported: source.kind === 'google'
      ? new FontOptionsError('UnsupportedSource', 'DocxEditor does not load Google fonts yet') : undefined,
  };
}

function readOpenFonts(props: DocxEditorProps, reportError: (error: Error) => void) {
  try {
    return { snapshot: snapshotFonts(props, reportError), invalid: undefined };
  } catch (error) {
    if (!(error instanceof FontOptionsError)) throw error;
    return { snapshot: null, invalid: error };
  }
}

const emptyOverrides = {};
const invalidOverrides = { documentBuffer: undefined, document: undefined };

const FontOptionsPeerlessDocxEditor = forwardRef<DocxEditorRef, DocxEditorProps>(function FontOptionsPeerlessDocxEditor(props, ref) {
  const { documentBuffer, collaboration, measurementFontProvider, onError } = props;
  const document = documentBuffer ? null : props.document;
  const collaborative = collaboration !== undefined;
  const clientId = collaboration?.clientId;
  const initialUpdate = collaboration?.initialUpdate;
  const identity = useMemo(() => ({}), [documentBuffer, document, collaborative, clientId, initialUpdate]);
  const committed = useRef<(ReturnType<typeof readOpenFonts> & { identity: object }) | null>(null);
  const onErrorRef = useRef(onError);
  const opened = committed.current?.identity === identity ? committed.current : {
    ...readOpenFonts(props, error => {
      if (committed.current?.identity === identity) onErrorRef.current?.(error, { recoverable: true });
    }), identity,
  };
  const { snapshot, invalid } = opened;
  const liveProvider = snapshot?.liveProvider && !hostedFontKey(measurementFontProvider) ? measurementFontProvider : undefined;
  const overrides = useMemo(() => {
    if (invalid) return invalidOverrides;
    if (!snapshot) return emptyOverrides;
    return {
      fonts: snapshot.fonts,
      measurementFontProvider: liveProvider ?? snapshot.provider,
      ...(snapshot.backstop && { preloadFontScripts: undefined }),
    };
  }, [invalid, snapshot, liveProvider]);
  useLayoutEffect(() => {
    committed.current = opened;
    onErrorRef.current = onError;
  }, [opened, onError]);

  const reported = useRef<FontOptionsError | undefined>(undefined);
  useEffect(() => {
    const error = invalid ?? snapshot?.unsupported;
    if (!error || reported.current === error) return;
    reported.current = error;
    if (invalid) onError?.(error);
    else onError?.(error, { recoverable: true });
  }, [invalid, snapshot, onError]);

  const warned = useRef(false);
  useEffect(() => {
    if (!snapshot || warned.current || typeof process === 'undefined' || process.env?.NODE_ENV === 'production' ||
      snapshot.propsKey === fontPropsKey(rawFontProps(props))) return;
    warned.current = true;
    console.warn('DocxEditor font props changed after the document opened; the change applies at the next open.');
  });

  return <PeerlessDocxEditor {...props} {...overrides} ref={ref} />;
});

export { FontOptionsPeerlessDocxEditor as PeerlessDocxEditor };
