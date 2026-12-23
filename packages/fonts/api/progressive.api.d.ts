// @betteroffice/fonts "./progressive" public API surface
// Regenerate: bun scripts/api-surface.ts --write fonts
// ---- asset.d.ts ----
/**
 * Reads a pack file the way {@link readFontBytes} does, except that a `data:`
 * URL decodes here: bundlers inline small assets as `data:` URLs, and a strict
 * CSP `connect-src` without `data:` refuses a fetch of one.
 */
export declare function readFontAsset(file: string, url: URL, timeoutMs?: number): Promise<ArrayBuffer>;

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

// ---- progressive-entry.d.ts ----
import { type ProgressiveFontFace, type SliceLocation } from './progressive';
export { readFontAsset } from './asset';
export { openProgressiveFace, sliceSourceOf, type ProgressiveFontFace, type SliceLocation, type SliceRef, type SliceSource, type SliceTransport, } from './progressive';
/**
 * Opens the sliced face a loader's `slices` locates. One face is shared per
 * sliced face, asset base and decoder; a failed open is dropped so a later
 * call retries.
 * @public
 */
export declare function openSlicedFace(location: SliceLocation): Promise<ProgressiveFontFace>;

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
