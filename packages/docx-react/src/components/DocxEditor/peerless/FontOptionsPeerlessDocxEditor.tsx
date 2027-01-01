import { forwardRef, useEffect, useLayoutEffect, useMemo, useRef } from 'react';
import { FontOptionsError, fontPropsKey, hasConfiguredFontDefaults, normalizeFontOptions, toFontWorkerOptions } from '@betteroffice/fonts/options';
import type { FontDefinition, FontProvider, FontWorkerOptions } from '@betteroffice/fonts/options';
import type { EmbeddedFontFace } from '@betteroffice/docx/utils';
import type { DocxEditorProps, DocxEditorRef } from '../../DocxEditor';
import { hostedFontKey, hostedFontProvider } from '../../../hooks/hostedFonts';
import { PeerlessDocxEditor } from './PeerlessDocxEditor';
import { backstopProvider } from './baseLatinProvider';
import type { PreparedSource } from './preparedFontSource';
import { preloadedAppFontFaces } from './workerFonts';

type MeasurementProvider = DocxEditorProps['measurementFontProvider'];
type EditorFont = NonNullable<DocxEditorProps['fonts']>[number];

function rawFontProps({ fontSource, fontLoading, fonts }: DocxEditorProps) {
  return { fontSource, fontLoading, fonts: fonts as readonly FontDefinition[] | undefined };
}

function withFontKeys<T extends EditorFont>(fonts: readonly T[] | undefined): readonly T[] | undefined {
  if (!fonts?.some(font => 'data' in font && font.data !== undefined)) return fonts;
  return fonts.map(font => 'data' in font && font.data !== undefined
    ? { ...font, toJSON: () => fontPropsKey({ fonts: [font as FontDefinition] }) } : font);
}

function withoutStringWeight(font: EditorFont): FontDefinition {
  const { weight } = font;
  if (typeof weight !== 'string' || weight === 'normal' || weight === 'bold') return font as FontDefinition;
  return { ...font, weight: weight === 'bolder' || Number(weight) >= 600 ? 'bold' : 'normal' } as FontDefinition;
}

function aliasSource(provider: NonNullable<MeasurementProvider>): FontProvider {
  const resolveScriptFallback = provider.resolveScriptFallback?.bind(provider) as FontProvider['resolveScriptFallback'] | undefined;
  const resolveLastResort = provider.resolveLastResort?.bind(provider);
  return {
    resolve: provider.resolve.bind(provider),
    resolveFamily: provider.resolveFamily?.bind(provider) ?? (() => undefined),
    resolveScriptFallback: (...args) => resolveScriptFallback?.(...args),
    resolveLastResort: (...args) => resolveLastResort?.(...args)!,
    resolveBaseLatin: provider.resolveBaseLatin?.bind(provider),
    resolveGlyphFallback: provider.resolveGlyphFallback?.bind(provider),
    isGeneralFallback: provider.isGeneralFallback?.bind(provider),
  } as FontProvider;
}

function prepareForOpen(
  source: PreparedSource, { loading, faces }: FontWorkerOptions, fonts: readonly FontDefinition[] | undefined,
  reportError: (error: Error) => void,
): NonNullable<MeasurementProvider> {
  let pending: Promise<NonNullable<MeasurementProvider>> | undefined;
  let appFaces: EmbeddedFontFace[] = [];
  const reportMissingPack = (error: Error) => {
    try { reportError(error); } catch {}
  };
  const getProvider = () => pending ??= import('./preparedFontSource')
    .then(({ prepareFontSource }) => prepareFontSource(source, loading, faces, reportMissingPack))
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
  if (fontSource === undefined && fontLoading === undefined && !hasConfiguredFontDefaults()) return null;

  const { measurementFontProvider, preloadFontScripts } = props;
  const alias = hostedFontKey(measurementFontProvider) ? undefined : measurementFontProvider;
  const environment = normalizeFontOptions({
    options: { ...options, fonts: props.fonts?.map(withoutStringWeight) },
    aliases: { fontSource: alias && aliasSource(alias) },
    aliasNames: { fontSource: 'measurementFontProvider' },
    browser: true,
  });
  const { source } = environment;
  const backstop = source.kind === 'backstop' || source.kind === 'google';
  const workerOptions = toFontWorkerOptions(environment);
  const faces: FontDefinition[] = workerOptions.faces.map(({ family, weight, style, src, data }) =>
    data === undefined ? { family, weight, style, src: src! } : { family, weight, style, data });
  const fonts = withFontKeys(faces.length ? faces : undefined);
  const preparedSource: PreparedSource | undefined = source.kind === 'bundled' || source.kind === 'provider' ? source
    : workerOptions.loading === 'preload' && fonts ? { kind: 'provider', provider: aliasSource(backstopProvider) } : undefined;
  const prepared = preparedSource &&
    (workerOptions.loading === 'preload' ||
      (preparedSource.kind === 'bundled' && (preparedSource.packs.length !== 3 || preparedSource.baseUrl !== undefined)))
    ? prepareForOpen(preparedSource, workerOptions, fonts, reportError) : undefined;
  return {
    propsKey: fontPropsKey(options),
    prepared,
    fonts,
    measurementFontProvider: prepared ?? (backstop ? backstopProvider : source.kind !== 'provider'
      ? hostedFontProvider(undefined, fonts) : fontSource === undefined && alias ? alias : source.provider),
    preloadFontScripts: backstop ? undefined : preloadFontScripts,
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

const invalidOverrides = { documentBuffer: undefined, document: undefined, fonts: undefined,
  preloadFontScripts: undefined, measurementFontProvider: backstopProvider };

type OpenIdentity = readonly unknown[];

function sameOpen(committed: OpenIdentity | undefined, current: OpenIdentity): boolean {
  return committed !== undefined && committed.every((value, index) => Object.is(value, current[index]));
}

type OpenEntry = ReturnType<typeof readOpenFonts> & { identity: OpenIdentity; reportedMissingPack: boolean };
const resetMissingPackReport = Symbol.for('betteroffice.docx.reset-missing-pack-report');

function openFonts(
  props: DocxEditorProps, identity: OpenIdentity, onError: (entry: OpenEntry) => (error: Error) => void,
): OpenEntry {
  const entry = { identity, reportedMissingPack: false } as OpenEntry;
  const result = Object.assign(entry, readOpenFonts(props, onError(entry)));
  const provider = result.snapshot?.prepared;
  if (provider) {
    Object.defineProperty(provider, resetMissingPackReport, { value: () => { entry.reportedMissingPack = false; } });
  }
  return result;
}

const FontOptionsPeerlessDocxEditor = forwardRef<DocxEditorRef, DocxEditorProps>(function FontOptionsPeerlessDocxEditor(props, ref) {
  const { documentBuffer, collaboration, onError } = props;
  const document = documentBuffer ? null : props.document;
  const collaborative = collaboration !== undefined;
  const clientId = collaboration?.clientId;
  const initialUpdate = collaboration?.initialUpdate;
  const identity: OpenIdentity = [documentBuffer, document, collaborative, clientId, initialUpdate];
  const committed = useRef<OpenEntry | null>(null);
  const onErrorRef = useRef(onError);
  const mounted = useRef(false);
  useEffect(() => {
    mounted.current = true;
    return () => { mounted.current = false; };
  }, []);
  const opened = sameOpen(committed.current?.identity, identity) ? committed.current! : openFonts(props, identity, entry => error => {
    if (!mounted.current || committed.current !== entry) return;
    if ('code' in error && error.code === 'MissingFontPack') {
      if (entry.reportedMissingPack) return;
      entry.reportedMissingPack = true;
    }
    onErrorRef.current?.(error, { recoverable: true });
  });
  const { snapshot, invalid } = opened;
  const liveFonts = snapshot || invalid ? undefined : props.fonts;
  const keyedLiveFonts = useMemo(() => withFontKeys(liveFonts), [liveFonts]);
  const overrides = useMemo(() => {
    if (invalid) return invalidOverrides;
    if (!snapshot) return { fonts: keyedLiveFonts };
    const { fonts, measurementFontProvider, preloadFontScripts } = snapshot;
    return { fonts, measurementFontProvider, preloadFontScripts };
  }, [invalid, snapshot, keyedLiveFonts]);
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
    console.warn('DocxEditor font props changed after the document opened; the change applies at the next open through props.');
  });

  return <PeerlessDocxEditor {...props} {...overrides} ref={ref} />;
});

export { FontOptionsPeerlessDocxEditor as PeerlessDocxEditor };
