// @betteroffice/fonts "." public API surface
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

// ---- fontCdn.d.ts ----
import type { FontCdnDiagnostic } from '../../../shared/fontCdnDiagnostics';
import type { RemoteFontProvider } from './remote';
import { type FontCdnConfiguration } from '../../../shared/office-session/fontCdnRuntime';
export { fontCdnCacheKey, isBrowserFontPage, workerFontCdnConfiguration, type FontCdnConfiguration } from '../../../shared/office-session/fontCdnRuntime';
type Pack = FontCdnDiagnostic['pack'];
type CheckFontAsset = <T>(check: () => T | Promise<T>) => Promise<T>;
interface ImplicitFontRequest {
    check(url: URL): void;
    load<T>(file: string, url: URL, decode: (bytes: ArrayBuffer, check: CheckFontAsset) => Promise<T>, checkDependencies?: () => void): Promise<T>;
}
export type FontRequestPolicy = number | ImplicitFontRequest;
export declare function implicitFontRequest(pack: Pack, checkPack?: (pack: Pack) => void): ImplicitFontRequest;
export declare function checkImplicitUrlCooldown(url: URL): void;
export declare function checkImplicitSliceCooldown(index: URL): void;
export declare function implicitAssetCooldown(url: URL, sliceIndex?: URL): number | undefined;
export declare function loadImplicitFontAsset<T>(file: string, url: URL, pack: Pack, load: (bytes: ArrayBuffer, check: CheckFontAsset) => Promise<T>, checkDependencies?: () => void): Promise<T>;
export interface FontCdnOptions {
    baseUrl: string | URL | false;
    timeoutMs?: number;
    remote?: RemoteFontProvider;
}
/** @internal */
export declare function fontCdnAssetUrl(pack: {
    pack: string;
    version: string;
}, file: string, baseUrl?: string): URL;
/** Configures the pack fallback and optionally the page's remote font provider. Call before the first editor mounts. */
export declare function configureFontCdn(options: FontCdnOptions): void;
/** @internal */
export declare function fontCdnConfiguration(): FontCdnConfiguration;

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

// ---- fontRuntime.d.ts ----
import type { FontDecoder } from './decode';
import { type BundledFontFace } from './manifest';
import { type BundledFontSource } from './provider';
import { type FontOptions } from './fontOptions';
import type { FontPackDiagnostic } from '../../../shared/fontPackDiagnostics';
import { type FontCdnConfiguration } from './fontCdn';
import type { FontAssetKind } from '../../../shared/office-session/optionalFontPacks';
export interface FontAssetOptions {
    /**
     * Relative roots resolve against the document. Server roots must be absolute.
     * @deprecated For `createFontProvider`, use `fontSource.bundled.baseUrl` with the versioned pack layout.
     */
    baseUrl?: string | URL;
}
export type FontAssetUrls = Record<string, () => URL>;
type FontPack = Exclude<FontAssetKind, 'decoder'>;
type FontPackAssets = {
    urls?: FontAssetUrls;
    cdn?: FontCdnConfiguration;
};
export type FontPackLookup = (pack: FontPack) => Promise<FontPackAssets>;
type FontLoadOptions = {
    decoder?: FontDecoder;
    retain?: boolean;
    strict?: boolean | 'except-optional-cdn-failure';
};
type RuntimeFontSource = BundledFontSource & {
    /** @internal */
    faceUnavailableUntil?(face: BundledFontFace): Promise<number | undefined>;
};
export declare function createFontRuntime(lookup: FontPackLookup, { inspectDisk, pageLocation, localCdn, }?: {
    inspectDisk?: boolean;
    pageLocation?: () => Promise<string | undefined>;
    localCdn?: () => FontCdnConfiguration;
}): {
    bundledFaceInstalled: (face: BundledFontFace) => Promise<boolean>;
    isMissingFontAddon: (error: unknown) => boolean;
    loadBundledFontBytes: (face: BundledFontFace, options?: FontAssetOptions, runtime?: FontLoadOptions) => Promise<ArrayBuffer>;
    registerBundledFontFace: (face: BundledFontFace, cssFamily?: string, options?: FontAssetOptions, runtime?: {
        decoder?: FontDecoder; /** @internal Entries this call creates are dropped once settled; concurrent requests still share one decode. */
        retain?: boolean;
    }) => Promise<void>;
    createFontProvider: (options?: FontAssetOptions | Pick<FontOptions, "fontSource">, runtime?: FontLoadOptions) => RuntimeFontSource;
    decodeFontFaceOutsideEngine: FontDecoder;
    checkFontPacks: () => Promise<FontPackDiagnostic[]>;
};
export type { FontPackDiagnostic } from '../../../shared/fontPackDiagnostics';

// ---- index.d.ts ----
import type { FontAssetKind } from '../../../shared/office-session/optionalFontPacks';
export { configureFontCdn, fontCdnConfiguration, type FontCdnOptions, type FontCdnConfiguration } from './fontCdn';
export { configureFonts, type FontPack, type FontLoading, type FontSource, type FontDefinition, type FontOptions, type FontProvider, } from './fontOptions';
export * from './manifest';
export type { FontDecoder } from './decode';
export type { BundledFontLoader, BundledFontSource } from './provider';
export type { ProgressiveFontFace, SliceLocation } from './progressive';
export { warmUpBundledFonts, type WarmUpFontRequest, type WarmUpOptions, type WarmUpResult, } from './warmUp';
export type { FontAssetOptions, FontPackDiagnostic } from './fontRuntime';
export declare const bundledFaceInstalled: (face: import("./manifest").BundledFontFace) => Promise<boolean>, isMissingFontAddon: (error: unknown) => boolean, loadBundledFontBytes: (face: import("./manifest").BundledFontFace, options?: import("./fontRuntime").FontAssetOptions, runtime?: {
    decoder?: import("./decode").FontDecoder;
    retain?: boolean;
    strict?: boolean | "except-optional-cdn-failure";
}) => Promise<ArrayBuffer>, registerBundledFontFace: (face: import("./manifest").BundledFontFace, cssFamily?: string, options?: import("./fontRuntime").FontAssetOptions, runtime?: {
    decoder?: import("./decode").FontDecoder;
    retain?: boolean;
}) => Promise<void>, createFontProvider: (options?: import("./fontRuntime").FontAssetOptions | Pick<import("./fontOptions").FontOptions, "fontSource">, runtime?: {
    decoder?: import("./decode").FontDecoder;
    retain?: boolean;
    strict?: boolean | "except-optional-cdn-failure";
}) => import("./provider").BundledFontSource & {
    faceUnavailableUntil?(face: import("./manifest").BundledFontFace): Promise<number | undefined>;
}, decodeFontFaceOutsideEngine: import("./decode").FontDecoder, checkFontPacks: () => Promise<import("./fontRuntime").FontPackDiagnostic[]>;
/** @internal Installed font asset URLs by file name, or undefined when the package is absent. */
export declare function fontAssetUrls(kind: FontAssetKind): Promise<Record<string, string> | undefined>;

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

// ---- remote.d.ts ----
export { WORD_FAMILY_SUBSTITUTES, resolveWordFamilySubstitute, type GenericFontFamily, type WordFamilySubstitute, } from './substitutes';
/**
 * Where fonts without a bundled metric-compatible face are fetched from:
 * `'bunny'` (fonts.bunny.net, the default), `'google'` (fonts.googleapis.com),
 * `{ cssUrl }` for any Google-compatible CSS endpoint (for example your own
 * pull zone), or `'off'` to never fetch.
 */
export type RemoteFontProvider = 'bunny' | 'google' | 'off' | {
    cssUrl: string | URL;
};
export declare const DEFAULT_REMOTE_FONT_PROVIDER: RemoteFontProvider;
export interface RemoteFaceRequest {
    weight: number;
    style: 'normal' | 'italic';
}
export interface RemoteFontSource {
    url: string;
    format: string | null;
}
export interface RemoteFontFaceRule {
    family: string;
    weight: string;
    style: string;
    unicodeRange: string | null;
    sources: RemoteFontSource[];
}
export interface RemoteFontLoadOptions {
    provider?: RemoteFontProvider;
    signal?: AbortSignal;
    fetch?: typeof globalThis.fetch;
    /** Gives up on a stylesheet or face that has not arrived after this long. Defaults to 5000 ms. */
    timeoutMs?: number;
    /**
     * The characters to cover. Only the slices whose `unicode-range` includes one of them are
     * fetched, so a later call with newly typed characters fetches only the slices those add.
     * Without it every slice of the face is fetched, and a face in more than 12 slices is skipped.
     */
    text?: string;
}
/** The provider's stylesheet URL for `family` in the requested faces, or null when the provider is off. */
export declare function remoteFontStylesheetUrl(family: string, faces?: readonly RemoteFaceRequest[], provider?: RemoteFontProvider): string | null;
/** Parses the `@font-face` rules of a provider stylesheet; source URLs resolve against `base` and must be https. */
export declare function parseRemoteFontCss(css: string, base: string | URL): RemoteFontFaceRule[];
/** The `@font-face` rules the provider serves for `family`, cached per stylesheet URL. */
export declare function fetchRemoteFontRules(family: string, faces: readonly RemoteFaceRequest[], options?: RemoteFontLoadOptions): Promise<RemoteFontFaceRule[]>;
/** Whether a CSS `unicode-range` value includes the code point; a rule without one covers every character. */
export declare function unicodeRangeIncludes(range: string | null, point: number): boolean;
/**
 * The provider's slices of the look-alike for an Office `family` in `face`, or in its regular face
 * when the look-alike lacks that weight or style. With `options.text`, only the slices covering one
 * of its characters, or none when the face comes in several files some of which name no
 * `unicode-range` (their characters are unknown, as in Bunny's CJK stylesheets); without it, every
 * slice, or none for a face in more than 12 slices. Empty when the table has no look-alike or the
 * provider is off. Fetch their bytes with `fetchRemoteFontSlices`.
 */
export declare function remoteFontSlices(family: string, face: RemoteFaceRequest, options?: RemoteFontLoadOptions): Promise<RemoteFontFaceRule[]>;
/** The font files of `slices`, fetched without credentials or referrer, in the same order. */
export declare function fetchRemoteFontSlices(slices: readonly RemoteFontFaceRule[], options?: RemoteFontLoadOptions): Promise<ArrayBuffer[]>;
/** A range-aware load in which some slices failed; `faces` are the slices that registered while the call waited. */
export declare class RemoteFontLoadError extends Error {
    readonly faces: FontFace[];
    constructor(message: string, faces: FontFace[], options?: {
        cause?: unknown;
    });
}
/** Whether `face` was registered by `loadRemoteFontFaces`, rather than by the host or the browser. */
export declare function isRemoteFontFace(face: FontFace): boolean;
/**
 * Registers the provider's look-alike for an Office family under the document's own family name
 * (`alias`) in `fontSet`. With `options.text`, only the unicode-range slices covering its
 * characters are fetched and registered, and slices registered by an earlier call are reused, so
 * newly typed characters fetch only the slices they add. Without it, every slice of the requested
 * face is fetched and registered once all have loaded, and a look-alike served in more than 12
 * slices (the CJK families) is not loaded. The font files are fetched without credentials or
 * referrer, like the stylesheet. A look-alike without the requested weight or style registers its
 * regular face, which the browser emboldens or slants. Resolves to the faces covering the request,
 * or an empty list when the table has no look-alike, the provider is off or nothing matches.
 * Nothing is registered once `signal` aborts. With `text`, concurrent calls share one fetch per
 * slice: an aborting caller stops waiting while the fetch continues for the others, and a slice
 * every caller abandoned is not registered. The record of registered slices lives with `fontSet`,
 * refetches a slice whose face was removed from the set and holds at most 1024 slices; a call
 * needing more rejects. A call settles once all its slices have; when some failed it rejects with a
 * `RemoteFontLoadError` listing the faces that registered while it waited.
 */
export declare function loadRemoteFontFaces(family: string, alias: string, face: RemoteFaceRequest, fontSet: FontFaceSet, options?: RemoteFontLoadOptions): Promise<FontFace[]>;

// ---- shared/fontCdnDiagnostics.d.ts ----
import type { FontPackDiagnostic } from './fontPackDiagnostics';
export type FontCdnDiagnostic = Omit<FontPackDiagnostic, 'reason'> & {
    reason: 'cdn-unavailable';
};
export type FontCdnReporter = (error: {
    diagnostic: FontCdnDiagnostic;
}) => void;
export declare function isImplicitFontCdnError(error: unknown): error is Error & {
    diagnostic: FontCdnDiagnostic;
    cause?: unknown;
    retryAt?: number;
};
export declare function reportImplicitCdnFailure({ diagnostic }: {
    diagnostic: FontCdnDiagnostic;
}): void;

// ---- shared/fontPackDiagnostics.d.ts ----
/** An installed font pack that cannot be used, so its faces are substituted. */
export interface FontPackDiagnostic {
    /** The add-on package: `@betteroffice/fonts-latin`, `-intl` or `-cjk`. */
    pack: 'latin' | 'intl' | 'cjk';
    /** `version-mismatch`: another release is installed; `missing-file`: files are absent; `invalid-manifest`: its manifest cannot be read. */
    reason: 'version-mismatch' | 'missing-file' | 'invalid-manifest';
    /** A sentence naming the package and what is wrong. */
    detail: string;
}
/**
 * Emits each diagnostic once per pack and process as a Node process warning with code `BETTEROFFICE_FONT_PACK`,
 * so server hosts can filter it. Does nothing outside Node.
 */
export declare function warnFontPackDiagnostics(diagnostics: readonly FontPackDiagnostic[]): void;

// ---- shared/office-session/fontCdn.d.ts ----
/** @internal */
export interface FontCdnConfiguration {
    baseUrl: string | false;
    timeoutMs: number;
}
/** @internal */
export declare function getFontCdnConfiguration(): FontCdnConfiguration | undefined;
/** @internal */
export declare function setFontCdnConfiguration(configuration: FontCdnConfiguration | undefined): void;

// ---- shared/office-session/fontCdnRuntime.d.ts ----
import type { FontCdnConfiguration as SessionFontCdnConfiguration } from './fontCdn';
export interface FontCdnConfiguration extends SessionFontCdnConfiguration {
    implicit?: true;
}
type FontGlobals = {
    window?: {
        document?: unknown;
    };
    process?: {
        versions?: {
            node?: string;
        };
    };
    Deno?: unknown;
    Bun?: unknown;
};
type Failure = {
    error: Error;
    until: number;
};
type RemoteFontProvider = 'bunny' | 'google' | 'off' | {
    cssUrl: string | URL;
};
export interface ImplicitFontCdnBase {
    transfer: Promise<void>;
    unavailable?: Failure;
    invalid: Map<string, Failure>;
    warnedUntil: number;
}
export declare const JSDELIVR = "https://cdn.jsdelivr.net/npm/";
export declare const STALL_MS = 10000;
export declare function implicitFontCdnBases(): Map<string, ImplicitFontCdnBase>;
export declare function isBrowserFontPage(globals: FontGlobals): boolean;
export declare function getFontCdnConfiguration(): FontCdnConfiguration | undefined;
export declare function setFontCdnConfiguration(configuration: FontCdnConfiguration | undefined, configuredHere?: true): void;
export declare function getPageRemoteFontProvider(): RemoteFontProvider | undefined;
export declare function setPageRemoteFontProvider(provider: RemoteFontProvider | undefined): void;
export declare function workerFontCdnConfiguration(reply: {
    cdn?: FontCdnConfiguration;
} | undefined): FontCdnConfiguration | undefined;
export declare function fontCdnCacheKey(configuration?: FontCdnConfiguration | null): string;
export declare function pngFontCdnCacheKey(): Promise<string>;
export {};

// ---- shared/office-session/optionalFontPacks.d.ts ----
import type { FontCdnConfiguration } from './fontCdnRuntime';
export type FontAssetKind = 'base' | 'latin' | 'intl' | 'cjk' | 'decoder';
export type FontPackUrls = Record<string, string>;
export type FontPackSource = (pack: FontAssetKind) => Promise<FontPackUrls | undefined>;
type FontPackAssets = {
    urls?: FontPackUrls;
    cdn?: FontCdnConfiguration;
    pageUrl?: string;
};
export type WorkerFontPackSource = (pack: FontAssetKind, options?: {
    fresh?: boolean;
}) => Promise<FontPackAssets | undefined>;
export type FontPackRequest = {
    protocol: 1;
    kind: 'font-pack-request';
    id: string;
    pack: FontAssetKind;
};
export type FontPackReply = FontPackAssets & {
    protocol: 1;
    kind: 'font-pack-reply';
    id: string;
    error?: string;
};
export declare function setWorkerFontAssets(source: WorkerFontPackSource): void;
export declare const workerFontAssets: WorkerFontPackSource;
export declare class WorkerFontModuleUnavailableError extends TypeError {
    constructor(specifier: string);
}
export declare function isFontPackRequest(message: unknown): message is FontPackRequest;
export declare function createFontPackResponder(post: (message: FontPackReply) => void, source: FontPackSource, fontCdn?: () => FontCdnConfiguration | undefined): {
    receive(message: unknown): boolean;
};
export declare function installWorkerFontPacks(scope: Pick<Worker, 'postMessage' | 'addEventListener' | 'removeEventListener'>, install: (source: WorkerFontPackSource) => void): () => void;
export declare function createWorkerFontPacks(post: (message: FontPackRequest) => void, waitMs?: number): {
    source: WorkerFontPackSource;
    receive(message: unknown): boolean;
    dispose(): void;
};
export {};

// ---- substitutes.d.ts ----
export type GenericFontFamily = 'serif' | 'sans-serif' | 'monospace' | 'cursive' | 'fantasy';
export interface WordFamilySubstitute {
    /**
     * Look-alike family on a Google-compatible font CSS service, or null when none is close enough.
     * Only used when no bundled face resolves for the family.
     */
    remote: string | null;
    generic: GenericFontFamily;
}
export declare const WORD_FAMILY_SUBSTITUTES: Record<string, WordFamilySubstitute>;
/** The table entry for an Office family name (case-insensitive), or undefined. */
export declare function resolveWordFamilySubstitute(family: string): WordFamilySubstitute | undefined;

// ---- warmUp.d.ts ----
import type { BundledFontSource } from './provider';
/** A face to warm, named the way the document names it (`Calibri`, `Times New Roman`) or as a bundled family (`Carlito`). */
export interface WarmUpFontRequest {
    family: string;
    bold?: boolean;
    italic?: boolean;
}
export interface WarmUpOptions {
    /**
     * Faces to warm. Defaults to the regular weights of the four families a Word document inherits from
     * the default theme, which is what an unstyled document asks for first.
     */
    families?: readonly WarmUpFontRequest[];
    /** Reject on the first failure instead of collecting them. Defaults to `false`. */
    strict?: boolean;
}
export interface WarmUpResult {
    /** Faces the provider now holds in cache: the wait a later open would otherwise pay. */
    loaded: number;
    /** Families the provider has no bundled face for; the engine will substitute at render time. */
    missing: string[];
    failed: {
        family: string;
        bold: boolean;
        italic: boolean;
        error: unknown;
    }[];
}
/**
 * Starts loading a bundled provider's faces before anything asks for them.
 *
 * The provider resolves faces lazily, and a document only asks for them once it has been parsed and
 * laid out — on a cold open that is most of the way through the load, so the faces are the last bytes
 * on the wire and first paint waits for them. Calling this as soon as the provider exists moves that
 * fetch to the start, overlapped with the engine's boot.
 *
 * It goes through the provider itself rather than fetching the pack files directly, so the bytes land
 * in exactly the caches the renderer reads: an HTTP-cache warm-up is not reused by the loader (see
 * #3244), while this one cannot miss.
 *
 * Failures are collected, not thrown: a host warming a document it has not opened yet must not fail on
 * a font it may never need. Pass `strict` to surface the first one.
 */
export declare function warmUpBundledFonts(source: BundledFontSource, options?: WarmUpOptions): Promise<WarmUpResult>;
