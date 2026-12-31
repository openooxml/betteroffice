// @betteroffice/fonts "./options" public API surface
// Regenerate: bun scripts/api-surface.ts --write fonts
// ---- decode.d.ts ----
export type FontDecoder = (bytes: ArrayBuffer | Uint8Array, options: {
    codec: string;
    dict?: ArrayBuffer | Uint8Array;
    maxOutput?: number;
}) => Promise<{
    font: ArrayBuffer;
    payload?: ArrayBuffer;
}>;
/** Drops the decoder instances, and with them their memory; decodes already running keep theirs until done. */
export declare function releaseFontDecoder(): void;
export declare function decodeFontBytes(bytes: ArrayBuffer | Uint8Array, dict?: ArrayBuffer | Uint8Array, options?: {
    maxOutput?: number;
    wasmUrl?: URL;
    codec?: string;
}): Promise<ArrayBuffer>;
export declare function decodeFontFace(bytes: ArrayBuffer | Uint8Array, dict?: ArrayBuffer | Uint8Array, options?: {
    maxOutput?: number;
    wasmUrl?: URL;
    codec?: string;
}): Promise<{
    font: ArrayBuffer;
    payload?: ArrayBuffer;
}>;

// ---- fontOptions.d.ts ----
/**
 * @packageDocumentation
 * @internal
 */
import type { BundledFontSource } from './provider';
export type FontPack = 'latin' | 'intl' | 'cjk';
export type FontLoading = 'on-demand' | 'preload';
export type FontSource = 'bundled' | {
    bundled: {
        packs?: FontPack[];
        profile?: 'full' | 'lean';
        baseUrl?: string | URL;
    };
} | 'google' | 'backstop' | FontProvider;
export type FontDefinition = {
    family: string;
    weight?: number | 'normal' | 'bold';
    style?: 'normal' | 'italic';
} & ({
    src: string | URL;
} | {
    data: ArrayBuffer | Uint8Array;
});
export type FontOptions = {
    fontSource?: FontSource;
    fontLoading?: FontLoading;
    fonts?: FontDefinition[];
};
export type FontProvider = BundledFontSource;
type AppFontFace = {
    family: string;
    key: string;
    bold: boolean;
    italic: boolean;
    weight: number;
    style: 'normal' | 'italic';
    src?: string;
    data?: ArrayBuffer | Uint8Array;
};
type BundledSource = {
    kind: 'bundled';
    packs: FontPack[];
    profile: 'full';
    baseUrl?: string;
};
type BuiltInSource = BundledSource | {
    kind: 'google';
} | {
    kind: 'backstop';
};
/** @internal */
export type FontEnvironment = {
    source: BuiltInSource | {
        kind: 'provider';
        provider: FontProvider;
    };
    loading: FontLoading;
    faces: AppFontFace[];
};
/** @internal */
export type FontWorkerOptions = {
    source: BuiltInSource | {
        kind: 'provider';
    };
    loading: FontLoading;
    faces: (Omit<AppFontFace, 'data'> & {
        data?: ArrayBuffer;
    })[];
};
/** @internal */
export type FontOptionsErrorCode = 'InvalidFontOptions' | 'UnsupportedProfile' | 'UnsupportedSource';
/**
 * Reports `InvalidFontOptions` for invalid values or combinations, including `src` with `'backstop'`.
 * `UnsupportedProfile` reports the bundled `'lean'` profile.
 * `UnsupportedSource` reports `'google'` when `browser` is `false`.
 *
 * @internal
 */
export declare class FontOptionsError extends Error {
    readonly code: FontOptionsErrorCode;
    constructor(code: FontOptionsErrorCode, message: string);
}
/**
 * Sets defaults for subsequent normalization. Omitted fields retain their current defaults.
 * A supplied `fontSource` replaces the entire source.
 *
 * @throws An error for invalid or unsupported options. Match on the error's `code` property.
 */
export declare function configureFonts(options: FontOptions): void;
/** @internal */
export declare function resetFontOptionsForTests(): void;
/**
 * Resolves each field from explicit options, deprecated aliases, {@link configureFonts} defaults,
 * then runtime defaults (`'bundled'`, `'on-demand'`, `[]`). `fontSource` is replaced as a whole.
 * A weight of at least 600 selects the bold slot.
 *
 * The `'backstop'` source contributes no external faces. Every path using that environment, including
 * measurement, painting, and PNG export, makes zero font, CSS, or decoder requests.
 *
 * @throws {@link FontOptionsError} for invalid or unsupported options.
 * @internal
 */
export declare function normalizeFontOptions(input: {
    options?: {
        fontSource?: FontSource;
        fontLoading?: FontLoading;
        fonts?: readonly FontDefinition[];
    };
    aliases?: {
        fontSource?: FontSource;
        fontLoading?: FontLoading;
        fonts?: readonly FontDefinition[];
    };
    aliasNames?: Partial<Record<keyof FontOptions, string>>;
    browser?: boolean;
}): FontEnvironment;
/**
 * Returns whether the configured font defaults differ from the runtime defaults.
 * It reflects {@link configureFonts} only, regardless of an editor's props.
 *
 * @internal
 */
export declare function hasConfiguredFontDefaults(): boolean;
/**
 * Editors read font props at the start of each document open. A change during or after an open
 * triggers one development warning and applies at the next open without automatically reopening the document.
 * Pass a stable custom provider, which is keyed by reference identity.
 *
 * @internal
 */
export declare function fontOptionsKey(input: {
    environment: FontEnvironment;
    aliases?: Record<string, unknown>;
}): string;
/**
 * Editors store this key of their three raw font props at open and warn once in development
 * if a later render has a different key while a document is open.
 * Deprecated aliases and {@link configureFonts} defaults are excluded.
 *
 * @internal
 */
export declare function fontPropsKey(props: {
    fontSource?: FontSource;
    fontLoading?: FontLoading;
    fonts?: readonly FontDefinition[];
}): string;
/**
 * Creates structured-cloneable options for a worker. The provider stays on the calling side,
 * and its source is marked as `{ kind: 'provider' }` in the worker options.
 *
 * @internal
 */
export declare function toFontWorkerOptions({ source, loading, faces }: FontEnvironment): FontWorkerOptions;
export {};

// ---- manifest.d.ts ----
/** @internal */
export declare const BASE_LATIN_FAMILY = "BetterOffice Base Latin";
/** @internal */
export declare const BASE_LATIN_FONTS: BundledFontFace[];
/** Script bucket a bundled face provides glyph coverage for. */
export type BundledFontScript = 'cjk-sc' | 'cjk-tc' | 'cjk-jp' | 'cjk-kr' | 'arabic' | 'hebrew' | 'thai' | 'lao' | 'khmer' | 'myanmar' | 'devanagari' | 'bengali' | 'gurmukhi' | 'gujarati' | 'oriya' | 'tamil' | 'telugu' | 'kannada' | 'malayalam' | 'sinhala' | 'armenian' | 'georgian' | 'ethiopic' | 'tibetan' | 'mongolian' | 'syriac' | 'thaana' | 'cherokee' | 'tifinagh';
/** One bundled font binary and the Word font(s) it stands in for. */
export interface BundledFontFace {
    /** Family name as it appears in the font's own name table, e.g. "Carlito". */
    family: string;
    /**
     * The Word font this face substitutes, e.g. "Calibri". For the Latin set
     * this is a true metric match; for the CJK set it is a coverage fallback
     * (see the module doc). Absent on the pure script-fallback faces (RTL).
     */
    metricCompatWith?: string;
    weight: 400 | 700;
    style: 'normal' | 'italic';
    /** Asset filename within its font pack. */
    file: string;
    byteLength: number;
    /** Present on faces that serve as per-script coverage fallbacks. */
    script?: BundledFontScript;
}
/** Complete face manifest, ordered by script fallback preference. */
export declare const BUNDLED_FONTS: BundledFontFace[];
/**
 * Alternate Word font names that resolve to the same bundled face as a
 * covered Word family (keys and values lowercase). Kept separate from the
 * manifest: these are aliases of the *Word-side* name, resolved through
 * `BUNDLED_FONTS`.
 *
 * The CJK alias set mirrors the CJK table in core's `utils/fontResolver.ts`
 * (both romanized and native spellings; native full-width Latin lowercases
 * too, e.g. `ＭＳ ゴシック` -> `ｍｓ ゴシック`). Where fontResolver picks a
 * serif Noto family this package does not vendor (Noto Serif TC/JP/KR), the
 * alias points at the vendored sans face of the same region — coverage
 * first.
 */
export declare const WORD_FAMILY_ALIASES: Record<string, string>;
/**
 * Resolve a Word font name (case-insensitive) to the bundled substitute
 * family, e.g. `"calibri"` -> `"Carlito"`, `"SimSun"` -> `"Noto Serif SC"`.
 * Returns `undefined` when no bundled font covers the name.
 */
export declare function resolveMetricCompatFamily(wordFamily: string): string | undefined;
/**
 * Resolve a Word font name plus style request to a concrete bundled face.
 * Exact (weight, style) match first; families that only ship a Regular (the
 * CJK set) fall back to it — bold then falls back through the font chain,
 * mirroring how the measurement registry treats embedded faces. Selawik
 * ships upright faces only, so italic Segoe UI keeps the fallback chain and
 * its true italic.
 */
export declare function resolveMetricCompatFace(wordFamily: string, bold: boolean, italic: boolean): BundledFontFace | undefined;
/**
 * Resolve a family by its bundled name (`"Gelasio"`, `"Noto Sans SC"`) or as a
 * Word family, returning only a face whose style matches so a browser can
 * synthesize missing italics. Segoe UI light names preserve their own weight.
 */
export declare function resolveBundledFamilyFace(family: string, bold: boolean, italic: boolean): BundledFontFace | undefined;
/** Pick the best available style of the bundled script fallback. */
export declare function resolveScriptFallbackFace(script: BundledFontScript, bold: boolean, italic: boolean, family?: string): BundledFontFace | undefined;
/**
 * The bundled face for a lighter member such as `Calibri Light`, honoring bold
 * when the substitute has a bold face. Returns undefined for other names.
 */
export declare function resolveLightVariantFace(family: string, bold: boolean, italic: boolean): BundledFontFace | undefined;
/**
 * Whether the last-resort face of a family is a general one: no style of the
 * family is bundled, and its name leads neither to a lighter or heavier member
 * of a bundled family nor to a stand-in with its widths.
 * @internal
 */
export declare function isGeneralFallback(family: string, bold: boolean, italic: boolean): boolean;
/** The Office application whose font substitution a last-resort pick follows. */
export type LastResortOffice = 'powerpoint' | 'word';
/**
 * Choose a related family, then a serif or sans fallback.
 *
 * The sans fallback follows the application that drew the file. PowerPoint
 * substitutes Calibri for a family it cannot find: a deck asking for Google
 * Sans, Inter or Questrial is drawn in Calibri, which is ~7% narrower than
 * Arial, so falling back to Arial rewraps every line the deck wrote against
 * those metrics. Word substitutes Arial, and a document paginated against
 * Arial loses pages when drawn in Calibri. A heavy weight in the name is read
 * only for a family we bundle: Office substitutes `Archivo Black` with a
 * regular face, and matching that keeps the line breaks.
 */
export declare function resolveLastResortFace(family: string, bold: boolean, italic: boolean, office?: LastResortOffice): BundledFontFace;
/**
 * {@link resolveLastResortFace} plus whether the face only stands in for a
 * failed primary: when the base face is the metric-compatible face itself, the
 * last resort is another base, which a chain needs only once the primary fails.
 */
export declare function resolveLastResortChoice(family: string, bold: boolean, italic: boolean, office?: LastResortOffice): {
    face: BundledFontFace;
    onlyIfPrimaryFails: boolean;
};
export declare function resolveGlyphFallbackFace(family: string, bold: boolean, italic: boolean, office?: LastResortOffice): BundledFontFace | undefined;
/** Recorded widest digit advance in em for the requested family and style. */
export declare function resolveDigitAdvance(family: string, bold?: boolean, italic?: boolean): number | undefined;
/** Widest digit advance in whole pixels for spreadsheet column widths. */
export declare function maxDigitWidth(family: string, sizePx: number, measure: (digit: string) => number, bold?: boolean, italic?: boolean): number;

// ---- progressive.d.ts ----
import type { FontDecoder } from './decode';
/**
 * A sliced face that loads its outlines as they are needed. Its layout tables
 * are complete from the start, so shaping, metrics and line breaks equal the
 * whole face's; a glyph whose outline chunk is not loaded yet draws nothing.
 * @public
 */
export interface ProgressiveFontFace {
    /** Increases each time outlines are added. */
    readonly revision: number;
    /** The face with every outline loaded so far, in a new buffer on each call. */
    bytes(): ArrayBuffer;
    /** Loads the outlines of these glyph ids; resolves with a revision that includes them. */
    ensureGlyphs(glyphIds: Iterable<number>): Promise<number>;
    /** Starts loading the outlines of these characters' glyphs; `ensureGlyphs` is authoritative. */
    prefetch(text: string): void;
    /**
     * Loads the outlines of these characters' glyphs, including every glyph the face's layout can substitute for them;
     * resolves with a revision that includes them, or rejects if one of their files fails to load. For drawing text
     * the browser shapes itself, where the engine's glyph ids are not known.
     */
    ensureText(text: string): Promise<number>;
    /** The chunks `ensureText` needs for this text. */
    chunksOf(text: string): number[];
    /** @internal The chunks that hold these glyph ids' outlines, which `ensureGlyphs` loads; chunk 0 is the core, loaded from the start. */
    chunksOfGlyphs(glyphIds: Iterable<number>): number[];
    /** The chunks `bytes` holds right now; it grows as chunks load. */
    loadedChunks(): ReadonlySet<number>;
    /** @internal Every outline chunk the face has, for loading it whole a few chunks at a time. */
    chunks(): readonly number[];
    /** @internal Loads these chunks' outlines; resolves with a revision that includes them, or rejects if one fails to load. */
    ensureChunks(chunks: Iterable<number>): Promise<number>;
    /** Calls `listener` with each new revision; returns an unsubscribe. */
    onUpdate(listener: (revision: number) => void): () => void;
    /** Whether every outline is loaded. */
    complete(): boolean;
}
type SliceAssetUrl = ((file: string) => Promise<URL>) & {
    implicitCdn?(file: string): boolean;
};
/**
 * Where a sliced face's files are and how to decode them: what a font loader
 * carries as `slices`, which `openSlicedFace` from `@betteroffice/fonts/progressive` opens.
 * @public
 */
export interface SliceLocation {
    ref: SliceRef;
    /** The asset base the files resolve against; part of the shared face's identity. */
    base: string;
    /** The URL of a pack file by its manifest path. */
    url: SliceAssetUrl;
    timeoutMs?: number;
    /** @internal Snapshot the asset URLs for one open and its outline loads. */
    prepareUrls?(): Promise<Pick<SliceLocation, 'base' | 'url' | 'timeoutMs'> & Partial<Pick<SliceLocation, 'decode'>>>;
    /** @internal */
    loadWholeForExport?(): Promise<ArrayBuffer>;
    /** @internal */
    requestTimeoutMs?(url: URL): number | undefined;
    /** Decompresses a zstd file to at most `maxOutput` bytes. */
    decode(encoded: ArrayBuffer, maxOutput: number): Promise<ArrayBuffer>;
    /** The host's decoder behind `decode`, when it has one; part of the shared face's identity. */
    decoder?: FontDecoder;
    /** @internal Drop the opened face from the shared cache once it settles, as `retain: false` does for whole faces. */
    retain?: boolean;
}
/** @internal A face row's pointer to its slice index. */
export interface SliceRef {
    format: number;
    index: string;
    /** Pins the index, which pins every file it lists by length and SHA-256. */
    indexSha256: string;
}
/** @internal */
export interface SliceTransport {
    /** The bytes of a pack file by its manifest path. */
    read(file: string): Promise<ArrayBuffer>;
    /** Where `read` fetches a pack file from, for another realm to fetch the same files. */
    url?: SliceAssetUrl;
    /** The fetch timeout `read` uses, which another realm reading the same files keeps. */
    timeoutMs?: number;
    /** Decompresses a zstd file to at most `maxOutput` bytes. */
    decode(encoded: ArrayBuffer, maxOutput: number): Promise<ArrayBuffer>;
}
/** @internal Where a progressive face's files are, so a worker can open the same face. */
export interface SliceSource {
    ref: SliceRef;
    /** Absolute URL of the index, skeleton, core and every chunk by manifest path. */
    urls: Record<string, string>;
    implicitCdnFiles?: string[];
    /** @internal Reject redirects when the worker refetches these files. */
    rejectRedirects?: true;
    /** The fetch timeout of the realm that opened the face. */
    timeoutMs?: number;
}
/** @internal The files of a face `openProgressiveFace` opened with a transport that names URLs. */
export declare function sliceSourceOf(face: ProgressiveFontFace): Promise<SliceSource> | undefined;
/** @internal Loads a sliced face's index, skeleton and core; chunks follow on demand. */
export declare function openProgressiveFace(ref: SliceRef, transport: SliceTransport): Promise<ProgressiveFontFace>;
export {};

// ---- provider.d.ts ----
import { type BundledFontFace, type LastResortOffice, type BundledFontScript } from './manifest';
import type { SliceLocation } from './progressive';
export type BundledFontLoader = (() => Promise<ArrayBuffer>) & {
    /** Word measurement family; defaults to the requested family. */
    measureAs?: string;
    onlyIfPrimaryFails?: boolean;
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
    /** @internal Whether nothing but the lack of the family leads to its last-resort face. */
    isGeneralFallback?(family: string, bold: boolean, italic: boolean): boolean;
    resolve(family: string, bold: boolean, italic: boolean): BundledFontLoader | undefined;
    /** Like `resolve`, but also accepts bundled family names such as `"Gelasio"`, and leaves missing styles for browser synthesis. */
    resolveFamily(family: string, bold: boolean, italic: boolean): BundledFontLoader | undefined;
    /** Coverage for a script; `family`, the family the text requests, can select a closer face of it. */
    resolveScriptFallback(script: BundledFontScript, bold: boolean, italic: boolean, family?: string): BundledFontLoader | undefined;
    /** Coverage for characters absent from a bundled substitute. */
    resolveGlyphFallback?(family: string, bold: boolean, italic: boolean, office?: LastResortOffice): BundledFontLoader | undefined;
    resolveLastResort(family: string, bold: boolean, italic: boolean, office?: LastResortOffice): BundledFontLoader;
    /** A lighter member of a bundled family, such as `Calibri Light`, drawn with its regular face. */
    resolveLightVariant?(family: string, bold: boolean, italic: boolean): BundledFontLoader | undefined;
}
export declare function fontProvider(loadBytes: (face: BundledFontFace) => Promise<ArrayBuffer>, readBytes?: (face: BundledFontFace) => Promise<ArrayBuffer>, locateSlices?: (face: BundledFontFace) => SliceLocation | undefined): BundledFontSource;
