// @betteroffice/fonts "./remote" public API surface
// Regenerate: bun scripts/api-surface.ts --write fonts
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
