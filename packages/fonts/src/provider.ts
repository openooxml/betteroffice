import {
  BASE_LATIN_FONTS,
  resolveBundledFamilyFace,
  resolveMetricCompatFace,
  resolveScriptFallbackFace,
  resolveLastResortChoice,
  drawsNamedFamily,
  resolveGlyphFallbackFace,
  resolveLightVariantFace,
  type BundledFontFace,
  type LastResortOffice,
  type BundledFontScript,
} from './manifest';
import type { SliceLocation } from './progressive';
import { knownCoverage } from './coverage';

export type BundledFontLoader = (() => Promise<ArrayBuffer>) & {
  /** Word measurement family; defaults to the requested family. */
  measureAs?: string;
  onlyIfPrimaryFails?: boolean;
  /** @internal Whether the requested name itself leads to this face, as a lighter or heavier member of a bundled family or by its widths. */
  ownFamily?: boolean;
  /**
   * Present for a face shipped in slices: `openSlicedFace` from
   * `@betteroffice/fonts/progressive` opens it as a face whose outlines load as
   * they are needed. Calling the loader itself still yields the whole face.
   */
  slices?: SliceLocation;
  /** @internal Base Latin characters the face is known to cover, as coverage bits. */
  coverage?: string;
  /** @internal The face's decoded bytes, shared with the font cache: read them, never change or transfer them. */
  readOnlyBytes?: () => Promise<ArrayBuffer>;
};

/** Structural provider contract keeps this package independent of the engine. */
export interface BundledFontSource {
  /** @internal */
  resolveBaseLatin?(bold: boolean, italic: boolean): BundledFontLoader | undefined;
  resolve(
    family: string,
    bold: boolean,
    italic: boolean,
  ): BundledFontLoader | undefined;
  /** Like `resolve`, but also accepts bundled family names such as `"Gelasio"`, and leaves missing styles for browser synthesis. */
  resolveFamily(
    family: string,
    bold: boolean,
    italic: boolean,
  ): BundledFontLoader | undefined;
  /** Coverage for a script; `family`, the family the text requests, can select a closer face of it. */
  resolveScriptFallback(
    script: BundledFontScript,
    bold: boolean,
    italic: boolean,
    family?: string,
  ): BundledFontLoader | undefined;
  /** Coverage for characters absent from a bundled substitute. */
  resolveGlyphFallback?(
    family: string,
    bold: boolean,
    italic: boolean,
    office?: LastResortOffice,
  ): BundledFontLoader | undefined;
  resolveLastResort(
    family: string,
    bold: boolean,
    italic: boolean,
    office?: LastResortOffice,
  ): BundledFontLoader;
  /** A lighter member of a bundled family, such as `Calibri Light`, drawn with its regular face. */
  resolveLightVariant?(
    family: string,
    bold: boolean,
    italic: boolean,
  ): BundledFontLoader | undefined;
}

export function fontProvider(
  loadBytes: (face: BundledFontFace) => Promise<ArrayBuffer>,
  readBytes?: (face: BundledFontFace) => Promise<ArrayBuffer>,
  locateSlices?: (face: BundledFontFace) => SliceLocation | undefined,
): BundledFontSource {
  const loaders = new Map<string, BundledFontLoader>();
  const load = (
    face: BundledFontFace,
    options?: Pick<BundledFontLoader, 'measureAs' | 'onlyIfPrimaryFails' | 'ownFamily'>,
  ): BundledFontLoader => {
    const key = `${face.file}|${options?.measureAs ?? ''}|${options?.onlyIfPrimaryFails ?? false}|${options?.ownFamily ?? false}`;
    let loader = loaders.get(key);
    if (loader === undefined) {
      const slices = locateSlices?.(face);
      const coverage = knownCoverage(face.file);
      loader = Object.assign(() => loadBytes(face), options, {
        ...(slices && { slices }),
        ...(coverage === undefined ? undefined : { coverage }),
        ...(readBytes && { readOnlyBytes: () => readBytes(face) }),
      });
      loaders.set(key, loader);
    }
    return loader;
  };
  return {
    resolveBaseLatin(bold, italic) {
      const face = BASE_LATIN_FONTS.find((face) => face.weight === (bold ? 700 : 400) && face.style === (italic ? 'italic' : 'normal'));
      return face ? load(face) : undefined;
    },
    resolve(family, bold, italic) {
      const face = resolveMetricCompatFace(family, bold, italic);
      return face ? load(face, { measureAs: face.family === 'Selawik' ? face.metricCompatWith : undefined }) : undefined;
    },
    resolveFamily(family, bold, italic) {
      const face = resolveBundledFamilyFace(family, bold, italic);
      return face ? load(face) : undefined;
    },
    resolveScriptFallback(script, bold, italic, family) {
      const face = resolveScriptFallbackFace(script, bold, italic, family);
      return face ? load(face) : undefined;
    },
    resolveGlyphFallback(family, bold, italic, office = 'powerpoint') {
      const face = resolveGlyphFallbackFace(family, bold, italic, office);
      return face ? load(face) : undefined;
    },
    resolveLightVariant(family, bold, italic) {
      const face = resolveLightVariantFace(family, bold, italic);
      return face ? load(face) : undefined;
    },
    resolveLastResort(family, bold, italic, office) {
      const { face, onlyIfPrimaryFails } = resolveLastResortChoice(family, bold, italic, office);
      if (onlyIfPrimaryFails) return load(face, { onlyIfPrimaryFails });
      return load(face, drawsNamedFamily(family, bold, italic) ? { ownFamily: true } : undefined);
    },
  };
}
