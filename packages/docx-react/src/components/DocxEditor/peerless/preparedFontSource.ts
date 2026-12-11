import type { EmbeddedFontFace } from '@betteroffice/docx/utils';
import { decodeFontFace } from '@betteroffice/docx/yrs';
import { FontOptionsError, type FontLoading, type FontPack, type FontProvider, type FontEnvironment, type FontWorkerOptions } from '@betteroffice/fonts/options';
import { isImplicitFontCdnError, reportImplicitCdnFailure } from '../../../../../../shared/fontCdnDiagnostics';
import { baseLatinLoader } from './baseLatinProvider';

export type PreparedSource = Extract<FontEnvironment['source'], { kind: 'bundled' | 'provider' }>;

type BundledFace = (typeof import('@betteroffice/fonts'))['BUNDLED_FONTS'][number];
type Loader = ReturnType<FontProvider['resolveLastResort']>;
type AppFaces = FontWorkerOptions['faces'];
const missingFontPackKey = Symbol.for('betteroffice.fonts.on-missing-pack');

function inPacks(face: BundledFace, packs: readonly FontPack[]): boolean {
  const { script } = face;
  return packs.includes(script?.startsWith('cjk-') ? 'cjk'
    : script && script !== 'arabic' && script !== 'hebrew' ? 'intl' : 'latin');
}

function familyKey(family: string): string {
  return family.trim().toLowerCase();
}

function faceKey(family: string, bold: boolean, italic: boolean): string {
  return `${familyKey(family)}|${Number(bold)}|${Number(italic)}`;
}

function loadError(label: string, error: unknown): Error {
  return new Error(`Could not load ${label}: ${error instanceof Error ? error.message : String(error)}`, { cause: error });
}

const WOFF2_SIGNATURE = [0x77, 0x4f, 0x46, 0x32];
const MAX_FACE_BYTES = 64 * 1024 * 1024;

async function sfntAppFace(family: string, data: ArrayBuffer): Promise<ArrayBuffer> {
  const bytes = new Uint8Array(data);
  if (bytes.byteLength > MAX_FACE_BYTES || !WOFF2_SIGNATURE.every((byte, index) => bytes[index] === byte)) return data;
  try {
    return (await decodeFontFace(bytes, { codec: 'woff2' })).font;
  } catch (error) {
    throw new FontOptionsError('InvalidFontOptions',
      `fonts: "${family}" could not be decoded as WOFF2: ${error instanceof Error ? error.message : String(error)}`);
  }
}

async function preloadAppFaces(faces: AppFaces): Promise<EmbeddedFontFace[]> {
  const bytesBySource = new Map<string, ArrayBuffer>();
  const loaded: EmbeddedFontFace[] = [];
  for (const { family, bold, style, src, data } of faces) {
    let bytes = data;
    if (src !== undefined) {
      bytes = bytesBySource.get(src);
      if (bytes === undefined) {
        try {
          const response = await fetch(src);
          if (!response.ok) throw new Error(`HTTP ${response.status}`);
          bytes = await response.arrayBuffer();
          if (bytes.byteLength === 0) throw new Error('Empty font response');
        } catch (error) {
          throw loadError(`font "${family}"`, error);
        }
        bytes = await sfntAppFace(family, bytes);
        bytesBySource.set(src, bytes);
      }
    } else {
      bytes = await sfntAppFace(family, bytes!);
    }
    loaded.push({ family, weight: bold ? 'bold' : 'normal', style, data: bytes!, subsetted: false });
  }
  return loaded;
}

async function bundledProvider(
  { baseUrl, packs }: Extract<PreparedSource, { kind: 'bundled' }>, preload: boolean, faces: AppFaces,
  reportError?: (error: Error) => void,
): Promise<FontProvider> {
  const manager = await import('@betteroffice/fonts');
  const runtime = { retain: preload, strict: true as const };
  if (baseUrl !== undefined && !preload && reportError) {
    const global = globalThis as { [missingFontPackKey]?: WeakMap<object, (error: Error) => void> };
    (global[missingFontPackKey] ??= new WeakMap()).set(runtime, reportError);
  }
  const provider = manager.createFontProvider({ fontSource: { bundled: { baseUrl } } }, runtime);
  const unavailable = new Set<string>();
  if (preload) {
    for (const face of manager.BUNDLED_FONTS) {
      if (!inPacks(face, packs)) continue;
      try {
        await provider.resolveFamily(face.family === 'Selawik' ? face.metricCompatWith! : face.family,
          face.weight === 700, face.style === 'italic')!();
      } catch (error) {
        if (error instanceof Error && 'code' in error && error.code === 'MissingFontPack') throw error;
        if (isImplicitFontCdnError(error)) {
          reportImplicitCdnFailure(error);
          if (error.diagnostic.pack === 'latin') throw loadError(`bundled font "${face.family}"`, error);
        } else if (!manager.isMissingFontAddon(error)) {
          throw loadError(`bundled font "${face.family}"`, error);
        }
        unavailable.add(face.file);
      }
    }
  }

  const hosted = new Set(faces.map(({ family }) => familyKey(family)));
  const allowed = (face: BundledFace | undefined) => face !== undefined && face.family !== manager.BASE_LATIN_FAMILY &&
    inPacks(face, packs) && !unavailable.has(face.file);
  return {
    resolve(family, bold, italic) {
      if (hosted.has(familyKey(family))) return undefined;
      if (allowed(manager.resolveMetricCompatFace(family, bold, italic))) return provider.resolve(family, bold, italic);
      return allowed(manager.resolveBundledFamilyFace(family, bold, italic)) ? provider.resolveFamily(family, bold, italic) : undefined;
    },
    resolveFamily(family, bold, italic) {
      return !hosted.has(familyKey(family)) && allowed(manager.resolveBundledFamilyFace(family, bold, italic))
        ? provider.resolveFamily(family, bold, italic) : undefined;
    },
    resolveLightVariant(family, bold, italic) {
      return !hosted.has(familyKey(family)) && allowed(manager.resolveLightVariantFace(family, bold, italic))
        ? provider.resolveLightVariant?.(family, bold, italic) : undefined;
    },
    resolveScriptFallback(script, bold, italic, family) {
      return allowed(manager.resolveScriptFallbackFace(script, bold, italic, family))
        ? provider.resolveScriptFallback(script, bold, italic, family) : undefined;
    },
    resolveGlyphFallback(family, bold, italic, office) {
      return !hosted.has(familyKey(family)) && allowed(manager.resolveGlyphFallbackFace(family, bold, italic, office))
        ? provider.resolveGlyphFallback?.(family, bold, italic, office) : undefined;
    },
    resolveLastResort(family, bold, italic, office) {
      return !hosted.has(familyKey(family)) && allowed(manager.resolveLastResortFace(family, bold, italic, office))
        ? provider.resolveLastResort(family, bold, italic, office) : baseLatinLoader(bold, italic);
    },
    resolveBaseLatin: baseLatinLoader,
  };
}

function withoutSlices(provider: FontProvider, appFaces: EmbeddedFontFace[]): FontProvider {
  const whole = new WeakMap<Loader, Loader>();
  const loadWhole = (loader: Loader | undefined): Loader | undefined => {
    if (!loader?.slices) return loader;
    let result = whole.get(loader);
    if (!result) {
      const { slices: _, ...metadata } = loader;
      result = Object.assign(() => loader(), metadata);
      whole.set(loader, result);
    }
    return result;
  };
  const app = new Map(appFaces.map(({ family, weight, style, data }) =>
    [faceKey(family, weight === 'bold', style === 'italic'), async () => data]));
  return {
    resolve: (family, bold, italic) => app.get(faceKey(family, bold, italic))
      ?? app.get(faceKey(family, false, false))
      ?? loadWhole(provider.resolve(family, bold, italic)),
    resolveFamily: (...args) => loadWhole(provider.resolveFamily(...args)),
    resolveLightVariant: (...args) => loadWhole(provider.resolveLightVariant?.(...args)),
    resolveScriptFallback: (...args) => loadWhole(provider.resolveScriptFallback(...args)),
    resolveGlyphFallback: (...args) => loadWhole(provider.resolveGlyphFallback?.(...args)),
    resolveLastResort: (family, bold, italic, office) =>
      loadWhole(provider.resolveLastResort(family, bold, italic, office)) ?? baseLatinLoader(bold, italic),
    resolveBaseLatin: (bold, italic) => loadWhole(provider.resolveBaseLatin?.(bold, italic)) ?? baseLatinLoader(bold, italic),
  };
}

export async function prepareFontSource(
  source: PreparedSource, loading: FontLoading, faces: AppFaces,
  reportError?: (error: Error) => void,
): Promise<{ provider: FontProvider; appFaces: EmbeddedFontFace[] }> {
  const preload = loading === 'preload';
  const appFaces = preload ? await preloadAppFaces(faces) : [];
  const provider = source.kind === 'bundled' ? await bundledProvider(source, preload, faces, reportError) : source.provider;
  return { provider: preload ? withoutSlices(provider, appFaces) : provider, appFaces };
}
