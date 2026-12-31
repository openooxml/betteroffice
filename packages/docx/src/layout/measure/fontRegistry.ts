/** Where a sliced face's files are, as `@betteroffice/fonts` loaders carry it; opaque to the registry. */
export type SliceLocation = object;

/** What the registry uses of a face `@betteroffice/fonts/progressive` opens. */
export interface ProgressiveFontFace {
  bytes(): ArrayBuffer;
}

import { baseLatinAlias, baseLatinCandidate, coverageFromBits, symbolFamily, wordsCoverage, type FontCoverage } from './fontCoverage';
import { ImplicitFontAbsentError, isImplicitFontProvider } from './defaultFontProvider';
import { isImplicitFontCdnError, reportImplicitCdnFailure } from '../../../../../shared/fontCdnDiagnostics';

const standInKey = Symbol.for('@betteroffice/docx/standInFamily');

/** What the default provider tells the registry about the families it stands in for. */
interface StandInHook {
  standsIn(family: string): boolean;
  report(family: string): boolean;
}

async function parsedCoverage(data: Uint8Array): Promise<FontCoverage | undefined> {
  try {
    const words = (await import('./cmapCoverage')).fontCoverageWords(data);
    return words && wordsCoverage(words);
  } catch {
    return undefined;
  }
}

/** A lazy face loader with measurement and fallback options. */
export type BundledFontLoader = (() => Promise<ArrayBuffer>) & {
  /** Word measurement family; defaults to the requested family. */
  measureAs?: string;
  /** Only stands in for a primary face that failed to load. */
  onlyIfPrimaryFails?: boolean;
  /** Locates a sliced face whose outlines load as they are needed. */
  slices?: SliceLocation;
  /** @internal Precomputed base Latin coverage bits of the face. */
  coverage?: string;
  /** @internal The face's decoded bytes, shared with the font cache: read them, never change or transfer them. */
  readOnlyBytes?: () => Promise<ArrayBuffer>;
};

/** Byte sink of the wasm text engine (`crates/docx-text` FontStore). */
export interface TextEngineFontSink {
  /**
   * Register raw sfnt bytes with the engine; returns its font id.
   * Throws on unparseable bytes.
   */
  registerFont(bytes: Uint8Array, face?: { family: string; bold: boolean; italic: boolean }): number;
  /**
   * Register a measurement view of `id` carrying the vertical metrics and
   * advance pitch Word measures `family` with, and return its id — the
   * engine's answer to a face this host had to substitute. Returns `id` for a
   * family whose metrics the engine does not know. Optional so partial sinks
   * (tests, older hosts) keep working; without it a substitute measures with
   * its own metrics.
   */
  registerSubstituteFont?(id: number, family: string): number;
}

/**
 * Script bucket a fallback face provides glyph coverage for. Han text is
 * region-resolved by the caller (SC/TC/JP/KR — see `rustMeasureSource.ts`);
 * kana, Hangul, Arabic and Hebrew detect directly.
 *
 * @public
 */
export type FontScript = 'cjk-sc' | 'cjk-tc' | 'cjk-jp' | 'cjk-kr' | 'arabic' | 'hebrew';

/**
 * Resolver for the bundled metric-compatible set (Carlito↔Calibri,
 * Liberation↔Arial/Times/Courier, …). Returns a lazy byte loader so the
 * (lazily fetched, same-origin) binary is only downloaded when a document
 * actually needs the face, or `undefined` when the family has no bundled
 * substitute.
 *
 * @public
 */
export interface BundledFontProvider {
  /** @internal */
  resolveBaseLatin?(bold: boolean, italic: boolean): BundledFontLoader | undefined;
  /** @internal Whether nothing but the lack of the family leads to its last-resort face. Without an answer no other family draws it. */
  isGeneralFallback?(family: string, bold: boolean, italic: boolean): boolean;
  /** Resolve a Word family to bundled metric-compatible face byte loaders, or undefined. */
  resolve(family: string, bold: boolean, italic: boolean): BundledFontLoader | undefined;
  /** Like {@link BundledFontProvider.resolve}, but also accepts bundled family names such as `"Gelasio"`, and leaves missing styles for browser synthesis. */
  resolveFamily?(
    family: string,
    bold: boolean,
    italic: boolean
  ): (() => Promise<ArrayBuffer>) | undefined;
  /**
   * Optional per-script coverage fallback (Noto CJK/RTL faces). Same loader
   * contract as {@link BundledFontProvider.resolve}; providers without
   * script faces simply omit the method. These faces are coverage fallbacks
   * first, metric approximations second — CJK metric compatibility is much
   * weaker than the Carlito/Calibri class of substitutes. `family` is the
   * family the text requests, which can select a closer face of the script.
   */
  resolveScriptFallback?(
    script: FontScript,
    bold: boolean,
    italic: boolean,
    family?: string
  ): (() => Promise<ArrayBuffer>) | undefined;
  /** Coverage for characters absent from a bundled substitute. */
  resolveGlyphFallback?(
    family: string,
    bold: boolean,
    italic: boolean,
    office?: 'word' | 'powerpoint'
  ): (() => Promise<ArrayBuffer>) | undefined;
  /**
   * The always-available last-resort base face (broad-coverage Latin —
   * Liberation Sans/Serif per serif-ness). Unlike {@link
   * BundledFontProvider.resolve}, a conforming provider (e.g.
   * `@betteroffice/fonts`'s `resolveLastResortFace`) returns a loader for
   * EVERY family, so the chain this registry builds is guaranteed non-empty
   * and a run never routes to the browser measurer for want of font bytes. The
   * face's metrics are the base font's, not the requested family's — the
   * accepted divergence for a truly-unknown font, in exchange for staying on
   * the native measurement path.
   *
   * Optional so mock/partial providers can omit it; when absent (or returning
   * undefined) an unmapped family still yields an empty chain and the caller
   * browser-falls-back that run — the pre-policy behavior. Same lazy loader
   * contract as {@link BundledFontProvider.resolve}. This registry passes
   * `office: 'word'` so the pick follows Word's substitution.
   */
  resolveLastResort?(
    family: string,
    bold: boolean,
    italic: boolean,
    office?: 'word' | 'powerpoint'
  ): BundledFontLoader | undefined;
}

/**
 * One embedded face extracted from the open document. Structurally identical
 * to `EmbeddedFontFace` (`utils/embeddedFonts.ts`), so the output of
 * `getEmbeddedFontFaces` feeds straight in; duplicated here so this module
 * stays decoupled from the loader.
 *
 * @public
 */
export interface EmbeddedFaceInput {
  /** Word font name the face is registered under (attacker-controlled). */
  family: string;
  /** `'bold'` for the embedBold/embedBoldItalic slots, else `'normal'`. */
  weight: 'normal' | 'bold';
  /** `'italic'` for the embedItalic/embedBoldItalic slots, else `'normal'`. */
  style: 'normal' | 'italic';
  /** De-obfuscated OpenType/TrueType bytes. */
  data: ArrayBuffer;
  /** Whether the source face was subsetted (`w:subsetted`). */
  subsetted: boolean;
}

/**
 * Family keys are matched case-insensitively and whitespace-trimmed —
 * the same normalization `resolveFontFamily` (`utils/fontResolver.ts`)
 * applies to Word font names.
 */
function familyKey(family: string): string {
  return family.trim().toLowerCase();
}

/** An alternate uses only its own face. A supplied face must come from the document or app. */
type AlternateFace = 'own' | 'supplied';

function chainKey(family: string, bold: boolean, italic: boolean, alternate?: AlternateFace): string {
  const key = `${familyKey(family)}|${bold ? 1 : 0}|${italic ? 1 : 0}`;
  return alternate ? `${key}|${alternate}` : key;
}

function scriptKey(script: FontScript, family: string | undefined): string {
  return family === undefined ? script : `${script}|${familyKey(family)}`;
}

/** A provider or async factory; `undefined` means no bundled bytes. @public */
export type BundledFontProviderSource =
  | BundledFontProvider
  | (() => Promise<BundledFontProvider | undefined>);

interface ChainResolution {
  ids: number[];
  retryable: boolean;
  /** The head of `ids` when it is the family's own face: an embedded or app face, or the face the provider resolves it to. */
  own?: number;
  /** Whether the family is missing in every style and `ids` holds only general fallbacks for it. */
  general?: boolean;
}

interface ScriptResolution {
  id: number | null;
  retryable: boolean;
}

interface PromiseMemo<K, V> {
  get(key: K): Promise<V> | undefined;
  delete(key: K): boolean;
}

function evictFailedPromise<K, V>(
  memo: PromiseMemo<K, V>,
  key: K,
  pending: Promise<V>,
  failed: (value: V) => boolean
): void {
  pending.then(
    (value) => {
      if (failed(value) && memo.get(key) === pending) memo.delete(key);
    },
    () => {
      if (memo.get(key) === pending) memo.delete(key);
    }
  );
}

export class TextMeasureFontRegistry {
  private coverage = new Map<number, FontCoverage>();
  /** Ids whose coverage is a known lower bound, with the loader that yields their exact coverage. */
  private inexact = new Map<number, () => Promise<FontCoverage | undefined>>();
  private baseLatinResults = new Map<string, { ids: number[]; characters: Set<string>; earlier: string; failed?: Set<string> }>();
  private readonly baseLatinSource: BundledFontProviderSource | undefined;
  private baseLatinLoaders = new WeakMap<BundledFontLoader, BundledFontLoader>();
  private readonly sink: TextEngineFontSink;
  private readonly bundledSource: BundledFontProviderSource | undefined;
  private bundledPromise: Promise<BundledFontProvider | undefined> | undefined;
  /** Per-registry so misconfigured editors warn independently. */
  private warnedFallback = false;

  /** Normalized family → embedded faces of the current document. */
  private facesByFamily = new Map<string, EmbeddedFaceInput[]>();
  private appFacesByFamily = new Map<string, EmbeddedFaceInput[]>();
  /**
   * Per-face registration memo, keyed by face object identity so re-feeding
   * the same faces (or sharing one face across several chains) never
   * re-registers its bytes. Failed registrations are evicted. Weak so faces of
   * a closed document can be collected.
   */
  private faceIds = new WeakMap<EmbeddedFaceInput, Promise<number | null>>();
  private bundledIds = new Map<string, Promise<number | null>>();
  /**
   * Last-resort base-face registration memo, keyed by chain key. Kept separate
   * from `bundledIds` so a family's metric-compat face and its (possibly
   * different) last-resort base face don't clobber each other's registration.
   * Document-independent like `bundledIds` — survives `setEmbeddedFaces`, reset
   * by `clear()`. Failed registrations are evicted.
   */
  private lastResortIds = new Map<string, Promise<number | null>>();
  /**
   * Byte-identity dedupe across every registration path. Rejections are
   * evicted. Weak so buffers of a cleared registry can be collected.
   */
  private bufferIds = new WeakMap<ArrayBuffer, Promise<number>>();
  private loaderIds = new WeakMap<() => Promise<ArrayBuffer>, Promise<number>>();
  private slicedIds = new WeakMap<SliceLocation, Promise<number | { error: unknown }>>();
  private scriptIds = new Map<string, Promise<ScriptResolution>>();
  /** Settled per-script, per-requested-family results for the synchronous view. */
  private scriptResults = new Map<string, ScriptResolution>();
  /** Chain memo — concurrent `getFontIdChain` calls share one resolution. */
  private chains = new Map<string, Promise<ChainResolution>>();
  /** Settled chains for the synchronous view. */
  private chainResults = new Map<string, ChainResolution>();
  /** Bumped on invalidation so stale in-flight resolutions can't repopulate caches. */
  private generation = 0;

  /** Script-fallback faces registered from their skeleton and core, by font id. */
  private progressiveIds = new Map<number, ProgressiveFontFace>();
  /** The id each measurement view measures the bytes of. */
  private viewBases = new Map<number, number>();
  private readonly progressive?: (slices: SliceLocation) => Promise<ProgressiveFontFace>;
  private readonly standInTail: boolean;
  private readonly baseLatinStandIn: boolean;

  /** `progressive` opens sliced faces, which register from their skeleton and core. */
  constructor(sink: TextEngineFontSink, opts?: {
    bundled?: BundledFontProviderSource;
    baseLatin?: BundledFontProviderSource;
    progressive?: (slices: SliceLocation) => Promise<ProgressiveFontFace>;
    /** Explicit stand-ins always append the last-resort face. */
    standInTail?: boolean;
    baseLatinStandIn?: boolean;
  }) {
    this.sink = sink;
    this.bundledSource = opts?.bundled;
    this.baseLatinSource = opts?.baseLatin;
    this.progressive = opts?.progressive;
    this.standInTail = opts?.standInTail === true;
    this.baseLatinStandIn = opts?.baseLatinStandIn !== false;
  }

  /** The sliced faces registered from their skeleton and core, by font id. */
  progressiveFaces(): ReadonlyMap<number, ProgressiveFontFace> {
    return this.progressiveIds;
  }

  /** Whether `id`, or the face a measurement view `id` measures, was registered from a sliced face's skeleton and core. */
  isProgressive(id: number): boolean {
    const base = this.viewBases.get(id);
    return this.progressiveIds.has(id) || (base !== undefined && this.progressiveIds.has(base));
  }

  /** Shares in-flight resolution but evicts misses for retry. */
  private bundled(): Promise<BundledFontProvider | undefined> {
    if (this.bundledPromise === undefined) {
      const source = this.bundledSource;
      const promise = Promise.resolve()
        .then(() => (typeof source === 'function' ? source() : source))
        .catch(() => undefined);
      promise.then((provider) => {
        if (provider === undefined && this.bundledPromise === promise) {
          this.bundledPromise = undefined;
        }
      });
      this.bundledPromise = promise;
    }
    return this.bundledPromise;
  }

  /**
   * Feed the embedded faces extracted from the open document, replacing any
   * previous set and invalidating every cached chain. Font ids already issued
   * by the sink stay valid (the engine keeps the bytes); faces passed again
   * by object identity keep their registration. Script-fallback
   * registrations are document-independent and survive.
   */
  setEmbeddedFaces(faces: EmbeddedFaceInput[], appFaces: EmbeddedFaceInput[] = []): void {
    this.baseLatinResults.clear();
    this.generation++;
    this.facesByFamily = new Map();
    this.appFacesByFamily = new Map();
    for (const [source, byFamily] of [[faces, this.facesByFamily], [appFaces, this.appFacesByFamily]] as const) {
      for (const face of source) {
        const key = familyKey(face.family);
        const list = byFamily.get(key);
        if (list) list.push(face);
        else byFamily.set(key, [face]);
      }
    }
    this.chains = new Map();
    this.chainResults = new Map();
  }

  /**
   * Lazily resolves and registers a font chain. Concurrent calls share work;
   * failed registrations remain retryable.
   */
  getFontIdChain(family: string, bold: boolean, italic: boolean, alternate?: AlternateFace): Promise<number[]> {
    const key = chainKey(family, bold, italic, alternate);
    let chain = this.chains.get(key);
    if (!chain) {
      const chains = this.chains;
      const results = this.chainResults;
      const generation = this.generation;
      const pending = this.resolveChain(family, bold, italic, alternate);
      pending.then(
        (resolution) => {
          if (generation !== this.generation) return;
          results.set(key, resolution);
          if (resolution.retryable && chains.get(key) === pending) chains.delete(key);
        },
        () => {
          if (chains.get(key) === pending) chains.delete(key);
        }
      );
      chains.set(key, pending);
      chain = pending;
    }
    return chain.then((resolution) => resolution.ids);
  }

  /** Synchronous settled view; retryable results are evicted after one read. */
  getCachedFontIdChain(
    family: string,
    bold: boolean,
    italic: boolean,
    consumeRetryable = true,
    alternate?: AlternateFace
  ): readonly number[] | undefined {
    const key = chainKey(family, bold, italic, alternate);
    const resolution = this.chainResults.get(key);
    if (consumeRetryable && resolution?.retryable) {
      const results = this.chainResults;
      queueMicrotask(() => {
        if (results.get(key) === resolution) results.delete(key);
      });
    }
    return resolution?.ids;
  }

  /** The settled head of a family's chain when it is the family's own face: an embedded or app face, or the face the provider resolves it to; never a last-resort or glyph fallback face. */
  getCachedFamilyFace(family: string, bold: boolean, italic: boolean): number | undefined {
    return this.chainResults.get(chainKey(family, bold, italic))?.own;
  }

  /** @internal Whether the settled chain has nothing but a general fallback: no style of the family is there, and its name leads the provider to no other face. */
  fallsBack(family: string, bold: boolean, italic: boolean): boolean {
    return this.chainResults.get(chainKey(family, bold, italic))?.general === true;
  }

  coverageOf(id: number): FontCoverage | undefined {
    return this.coverage.get(id);
  }

  /** Characters the base Latin tier settled for `key`, without those whose face failed to load. */
  settledBaseLatinCharacters(key: string): Set<string> {
    const result = this.baseLatinResults.get(key);
    return new Set([...(result?.characters ?? [])].filter(character => !result?.failed?.has(character)));
  }

  getCachedBaseLatinIds(
    family: string,
    bold: boolean,
    italic: boolean,
    characters?: readonly string[],
    earlier?: readonly number[],
    key = chainKey(family, bold, italic),
  ): readonly number[] | undefined {
    if (earlier?.length === 0 || earlier?.some(id => !this.coverage.has(id))) return [];
    const result = this.baseLatinResults.get(key);
    if (characters?.length) {
      if (result && earlier !== undefined && result.earlier !== earlier.join(',')) return undefined;
      const ids = [...(earlier ?? []), ...(result?.ids ?? [])];
      for (const character of characters) {
        if (result?.characters.has(character)) continue;
        if (baseLatinCandidate(character, false) && (!baseLatinAlias(character) || symbolFamily(family)) &&
          !ids.some(id => this.coverage.get(id)?.(character))) return undefined;
        result?.characters.add(character);
      }
    }
    return result?.ids ?? [];
  }

  async prepareBaseLatin(
    family: string,
    bold: boolean,
    italic: boolean,
    characters: readonly string[],
    earlier: readonly number[],
    key = chainKey(family, bold, italic),
  ): Promise<boolean> {
    const generation = this.generation;
    const aliases = symbolFamily(family);
    const uncovered = () => earlier.length === 0 || earlier.some(id => !this.coverage.has(id)) ? [] : characters.filter((character) =>
      baseLatinCandidate(character, false) && (!baseLatinAlias(character) || aliases) &&
      !earlier.some((id) => this.coverage.get(id)?.(character)));
    let missing = uncovered();
    if (missing.length > 0 && earlier.some((id) => this.inexact.has(id))) {
      await Promise.all(earlier.map((id) => this.exactCoverage(id)));
      missing = uncovered();
    }
    const ids: number[] = [];
    let failed: Set<string> | undefined;
    if (missing.length > 0) {
      try {
        const { loadBaseLatinFaces } = await import('./baseLatinFaces');
        await loadBaseLatinFaces({
          bold, italic, missing, ids,
          provider: async () => {
            const provider = await this.bundled();
            if (provider?.resolveBaseLatin) return provider;
            const source = this.baseLatinSource;
            return typeof source === 'function' ? source() : source;
          },
          wrapped: this.baseLatinLoaders,
          register: (loader, face) => this.registerLoader(loader, face),
          coverage: (id) => this.coverage.get(id),
          candidate: baseLatinCandidate,
        });
      } catch {
        failed = new Set(missing);
        this.warnFailure(`[fontRegistry] base Latin face for "${family}" failed to load; falling back`);
      }
    }
    if (generation !== this.generation) return false;
    const previous = this.baseLatinResults.get(key)?.ids ?? [];
    this.baseLatinResults.set(key, { ids, characters: new Set(characters), earlier: earlier.join(','), failed });
    return previous.length !== ids.length || previous.some((id, index) => ids[index] !== id);
  }

  /** Resolves unique script fallbacks in order; stable misses cache and failures retry. */
  getScriptFallbackIds(scripts: FontScript[], family?: string): Promise<number[]> {
    const unique = [...new Set(scripts)];
    return Promise.all(unique.map((script) => this.resolveScript(script, family))).then((resolutions) => {
      const out: number[] = [];
      for (const { id } of resolutions) {
        if (id !== null && !out.includes(id)) out.push(id);
      }
      return out;
    });
  }

  /** Registers the sliced face of each script's bundled fallback; a fallback that is not sliced or does not open is skipped, never loaded whole. */
  async getSlicedScriptFallbackIds(scripts: readonly FontScript[]): Promise<number[]> {
    if (this.progressive === undefined) return [];
    const bundled = await this.bundled();
    const ids = await Promise.all([...new Set(scripts)].map(async (script) => {
      let loader: BundledFontLoader | undefined;
      try {
        loader = bundled?.resolveScriptFallback?.(script, false, false);
      } catch {
        return null;
      }
      if (loader?.slices === undefined) return null;
      return this.registerFaceLoader(loader, script, false).catch(() => null);
    }));
    return [...new Set(ids.filter((id): id is number => id !== null))];
  }

  /** Synchronous settled view; retryable results are evicted after one pass. */
  getCachedScriptFallbackIds(
    scripts: FontScript[],
    consumeRetryable = true,
    family?: string
  ): readonly number[] | undefined {
    const results = this.scriptResults;
    const resolutions: Array<[string, ScriptResolution]> = [];
    for (const script of scripts) {
      const key = scriptKey(script, family);
      const resolution = results.get(key);
      if (!resolution) return undefined;
      resolutions.push([key, resolution]);
    }
    const out: number[] = [];
    for (const [key, resolution] of resolutions) {
      const { id } = resolution;
      if (id !== null && !out.includes(id)) out.push(id);
      if (consumeRetryable && resolution.retryable) {
        queueMicrotask(() => {
          if (results.get(key) === resolution) results.delete(key);
        });
      }
    }
    return out;
  }

  /**
   * Forget every cached chain, face registration, bundled registration and
   * script-fallback registration. Call when the engine/FontStore is
   * recreated — previously issued font ids are invalid then. The embedded
   * face set is retained; pass a new set via `setEmbeddedFaces` when the
   * document changes.
   */
  clear(): void {
    this.coverage.clear();
    this.inexact.clear();
    this.baseLatinResults.clear();
    this.baseLatinLoaders = new WeakMap();
    this.generation++;
    this.bundledPromise = undefined;
    this.faceIds = new WeakMap();
    this.bundledIds = new Map();
    this.lastResortIds = new Map();
    this.bufferIds = new WeakMap();
    this.loaderIds = new WeakMap();
    this.slicedIds = new WeakMap();
    this.progressiveIds = new Map();
    this.viewBases = new Map();
    this.scriptIds = new Map();
    this.scriptResults = new Map();
    this.chains = new Map();
    this.chainResults = new Map();
  }

  private warnFailure(message: string): void {
    if (this.warnedFallback) return;
    this.warnedFallback = true;
    console.warn(message);
  }

  private async resolveChain(
    family: string,
    bold: boolean,
    italic: boolean,
    alternate?: AlternateFace
  ): Promise<ChainResolution> {
    const key = chainKey(family, bold, italic);
    const ids: number[] = [];
    let retryable = false;
    let cdnUnavailable = false;
    const fromCdn = (pending: Promise<number | null>) => pending.catch((error: unknown) => {
      if (!isImplicitFontCdnError(error)) throw error;
      cdnUnavailable = true;
      return null;
    });

    for (const byFamily of [this.facesByFamily, this.appFacesByFamily]) {
      const face = this.pickEmbeddedFace(family, bold, italic, byFamily, alternate === 'supplied');
      if (face) {
        const id = await this.registerFace(face);
        if (alternate && id !== null) return { ids: [id], retryable };
        if (id !== null && !ids.includes(id)) ids.push(id);
        else if (id === null) retryable = true;
      }
    }

    if (alternate === 'supplied') return { ids, retryable };
    const bundled = await this.bundled();
    if (bundled === undefined && typeof this.bundledSource === 'function') retryable = true;
    let loader: BundledFontLoader | undefined;
    try {
      loader = bundled?.resolve(family, bold, italic);
    } catch (error) {
      retryable = true;
      this.warnFailure(
        `[fontRegistry] bundled face resolver for "${family}" failed; falling back: ` +
          `${error instanceof Error ? error.message : String(error)}`
      );
    }
    let primaryRegistered = false;
    if (loader) {
      const id = await fromCdn(this.registerBundled(key, loader, family));
      if (id !== null && !ids.includes(id)) ids.push(id);
      if (id === null) retryable = true;
      primaryRegistered = id !== null;
    }
    if (alternate) return { ids, retryable };
    const own = ids[0];

    // Terminal link: the always-available last-resort base face. Appended after
    // the embedded + metric-compatible faces so the chain NEVER ends empty — a
    // run whose family has no embedded/bundled match still has real (Liberation)
    // bytes to measure with, keeping the block on the native path instead of the
    // browser fallback. Deduped by engine id (a family whose metric-compat IS
    // the base face, e.g. Arial→Liberation Sans, contributes one id).
    const standIn = (bundled as { [standInKey]?: StandInHook } | undefined)?.[standInKey];
    const standsIn = standIn?.standsIn(family) === true;
    const noOtherFace = ids.length === 0;
    const tail = !standsIn || noOtherFace || this.standInTail;
    let lastResort: BundledFontLoader | undefined;
    try {
      if (tail && !cdnUnavailable) lastResort = bundled?.resolveLastResort?.(family, bold, italic, 'word');
    } catch (error) {
      retryable = true;
      this.warnFailure(
        `[fontRegistry] last-resort resolver for "${family}" failed; falling back: ` +
          `${error instanceof Error ? error.message : String(error)}`
      );
    }
    const general = noOtherFace && !loader && ![this.facesByFamily, this.appFacesByFamily].some(faces => faces.has(familyKey(family))) &&
      (!lastResort || bundled?.isGeneralFallback?.(family, bold, italic) === true);
    if (lastResort && !(lastResort.onlyIfPrimaryFails && primaryRegistered)) {
      const id = await fromCdn(this.registerLastResort(key, lastResort, family));
      if (id !== null && !ids.includes(id)) ids.push(id);
      if (id === null) retryable = true;
      else if (standsIn && noOtherFace && standIn?.report(family)) this.warnStandIn(family);
    }

    try {
      const coverage = tail && !cdnUnavailable ? bundled?.resolveGlyphFallback?.(family, bold, italic, 'word') : undefined;
      if (coverage) {
        const id = await fromCdn(this.registerLastResort(`${key}|coverage`, coverage, family));
        if (id !== null && !ids.includes(id)) ids.push(id);
        if (id === null) retryable = true;
      }
    } catch {
      retryable = true;
    }

    if (this.baseLatinStandIn && ids.length === 0 && (loader || lastResort) &&
        (!cdnUnavailable || !isImplicitFontProvider(bundled))) {
      const provider = bundled as (BundledFontProvider & {
        resolveBaseLatin?(bold: boolean, italic: boolean, family?: string): BundledFontLoader | undefined;
      }) | undefined;
      const base = provider?.resolveBaseLatin?.(bold, italic, family);
      if (base) {
        const id = await fromCdn(this.registerLastResort(`${key}|base-latin`, base, family));
        if (id !== null) ids.push(id);
        else retryable = true;
      }
    }

    if (ids.length === 0 && !cdnUnavailable) {
      this.warnFallback(
        family,
        bundled !== undefined,
        loader !== undefined || lastResort !== undefined
      );
    }

    return { ids, retryable, ...(own !== undefined && { own }), ...(general && { general }) };
  }

  private warnStandIn(family: string): void {
    console.warn(
      `[fontRegistry] no font bytes for "${family}": a last-resort face stands in for it, so line ` +
        'breaks can differ from Word. Pass the font to the editor or embed it in the document. ' +
        'Reported once per family.'
    );
  }

  /**
   * An empty chain forces browser measurement. Distinguish absent, incomplete,
   * and broken providers so the one warning gives applicable remediation.
   */
  private warnFallback(family: string, providerResolved: boolean, loaderResolved: boolean): void {
    if (this.warnedFallback) return;
    this.warnedFallback = true;
    const consequence =
      'Text is measured with approximate fallback metrics, so pagination can vary. ' +
      'Reported once per registry.';
    console.warn(
      loaderResolved
        ? `[fontRegistry] no font bytes for "${family}": the font provider resolved but every ` +
            `matching face failed to load. ${consequence} If a bundler inlined ` +
            '@betteroffice/fonts, mark it external so its asset URLs resolve.'
        : providerResolved
          ? `[fontRegistry] no font bytes for "${family}": the configured font provider has ` +
            `no matching face. Add coverage for this family. ${consequence}`
          : `[fontRegistry] no font bytes for "${family}": no font provider is configured. ` +
            'Install @betteroffice/fonts and pass it with configureDefaultFonts({ fonts }). ' +
            consequence
    );
  }

  /**
   * Exact (weight, style) match first; otherwise the family's regular face —
   * the engine synthesizes bold/italic from regular outlines when asked for a
   * style the document did not embed.
   */
  private pickEmbeddedFace(
    family: string,
    bold: boolean,
    italic: boolean,
    byFamily: ReadonlyMap<string, EmbeddedFaceInput[]>,
    exact = false,
  ): EmbeddedFaceInput | undefined {
    const faces = byFamily.get(familyKey(family));
    if (!faces) return undefined;
    const weight = bold ? 'bold' : 'normal';
    const style = italic ? 'italic' : 'normal';
    return (
      faces.find((f) => f.weight === weight && f.style === style) ??
      (exact ? undefined : faces.find((f) => f.weight === 'normal' && f.style === 'normal'))
    );
  }

  /**
   * The id that measures `base`'s bytes the way Word measures `family` — what
   * a chain head must be for a substituted face, since line metrics come from
   * the head. Falls back to `base` when the sink or the engine has no metrics
   * for the family, which is how every face measured before this existed.
   */
  private measuredAs(base: number, family: string): number {
    const substitute = this.sink.registerSubstituteFont;
    if (!substitute) return base;
    try {
      const id = substitute.call(this.sink, base, family);
      if (id !== base) this.viewBases.set(id, base);
      const coverage = this.coverage.get(base);
      if (coverage) this.coverage.set(id, coverage);
      const exact = this.inexact.get(base);
      if (exact) this.inexact.set(id, exact);
      return id;
    } catch (error) {
      this.warnFailure(
        `[fontRegistry] measurement view of the substitute for "${family}" failed; ` +
          `measuring with the substitute's own metrics: ` +
          `${error instanceof Error ? error.message : String(error)}`
      );
      return base;
    }
  }

  /** Register raw bytes exactly once per buffer identity (see `bufferIds`). */
  private registerBuffer(
    bytes: ArrayBuffer,
    face?: { family: string; bold: boolean; italic: boolean },
    known?: BundledFontLoader,
  ): Promise<number> {
    let pending = this.bufferIds.get(bytes);
    if (!pending) {
      const ids = this.bufferIds;
      pending = Promise.resolve().then(async () => {
        const data = new Uint8Array(bytes);
        const id = face ? this.sink.registerFont(data, face) : this.sink.registerFont(data);
        const bits = known?.coverage;
        const coverage = bits === undefined ? await parsedCoverage(data) : coverageFromBits(bits);
        if (coverage) {
          this.coverage.set(id, coverage);
          if (bits !== undefined) {
            let exact: Promise<FontCoverage | undefined> | undefined;
            this.inexact.set(id, () => (exact ??= (known!.readOnlyBytes ?? known!)().then((bytes) => parsedCoverage(new Uint8Array(bytes)))));
          }
        }
        return id;
      });
      evictFailedPromise(ids, bytes, pending, () => false);
      ids.set(bytes, pending);
    }
    return pending;
  }

  /** Replaces a known lower bound by the face's exact coverage. */
  private async exactCoverage(id: number): Promise<void> {
    const exact = this.inexact.get(id);
    if (!exact) return;
    let coverage: FontCoverage | undefined;
    try { coverage = await exact(); } catch {}
    if (this.inexact.get(id) !== exact) return;
    this.inexact.delete(id);
    if (coverage) this.coverage.set(id, coverage);
  }

  /** Registers a sliced face's skeleton and core when progressive loading is on, else the whole face; `whole` false fails instead. */
  private registerFaceLoader(loader: BundledFontLoader, label: string, whole = true): Promise<number> {
    const open = this.progressive;
    const slices = loader.slices;
    if (open === undefined || slices === undefined) {
      return whole ? this.registerLoader(loader) : Promise.reject(new Error(`"${label}" has no sliced face`));
    }
    const ids = this.loaderIds;
    const cached = whole ? ids.get(loader) : undefined;
    if (cached) return cached;
    const slicedIds = this.slicedIds;
    let sliced = slicedIds.get(slices);
    if (!sliced) {
      const generation = this.generation;
      sliced = Promise.resolve().then(() => open(slices)).then(async (face) => {
        const known = loader.coverage === undefined ? undefined
          : Object.assign(async () => face.bytes(), { coverage: loader.coverage });
        const id = await this.registerBuffer(face.bytes(), undefined, known);
        if (generation === this.generation) this.progressiveIds.set(id, face);
        return id;
      }, (error: unknown) => ({ error }));
      evictFailedPromise(slicedIds, slices, sliced, (result) => typeof result !== 'number');
      slicedIds.set(slices, sliced);
    }
    const pending = sliced.then(async (result) => {
      if (typeof result === 'number') return result;
      const { error } = result;
      if (!whole || isImplicitFontCdnError(error)) throw error;
      this.warnFailure(
        `[fontRegistry] sliced face for "${label}" failed to open; loading it whole: ` +
          `${error instanceof Error ? error.message : String(error)}`
      );
      const { loadWholeForExport } = slices as SliceLocation & { loadWholeForExport?(): Promise<ArrayBuffer> };
      const bytes = await (loadWholeForExport?.call(slices) ?? (loader.readOnlyBytes ?? loader)()).catch((failure: unknown) => {
        if (isImplicitFontCdnError(failure)) reportImplicitCdnFailure(failure);
        throw failure;
      });
      return this.registerBuffer(bytes, undefined, loader);
    });
    if (whole) {
      evictFailedPromise(ids, loader, pending, () => false);
      ids.set(loader, pending);
    }
    return pending;
  }

  private registerLoader(loader: BundledFontLoader, face?: { family: string; bold: boolean; italic: boolean }): Promise<number> {
    let pending = this.loaderIds.get(loader);
    if (!pending) {
      const ids = this.loaderIds;
      pending = Promise.resolve().then(() => (loader.readOnlyBytes ?? loader)()).then((bytes) => this.registerBuffer(bytes, face, loader));
      evictFailedPromise(ids, loader, pending, () => false);
      ids.set(loader, pending);
    }
    return pending;
  }

  private registerFace(face: EmbeddedFaceInput): Promise<number | null> {
    let pending = this.faceIds.get(face);
    if (!pending) {
      const ids = this.faceIds;
      pending = (async () => {
        try {
          return await this.registerBuffer(face.data);
        } catch {
          // A corrupt embedded face (attacker-controlled bytes the engine
          // rejected) must not take down the chain — drop it and let the
          // bundled/browser fallbacks cover the run. console.warn matches
          // the sibling loader's convention (see loadEmbeddedFonts).
          this.warnFailure(
            `[fontRegistry] embedded face "${face.family}" (${face.weight} ${face.style}) ` +
              'was rejected by the text engine; falling back'
          );
          return null;
        }
      })();
      evictFailedPromise(ids, face, pending, (id) => id === null);
      ids.set(face, pending);
    }
    return pending;
  }

  private registerBundled(
    key: string,
    loader: BundledFontLoader,
    family: string
  ): Promise<number | null> {
    let pending = this.bundledIds.get(key);
    if (!pending) {
      const ids = this.bundledIds;
      pending = (async () => {
        try {
          const base = await this.registerFaceLoader(loader, family);
          return this.measuredAs(base, loader.measureAs ?? family);
        } catch (error) {
          if (isImplicitFontCdnError(error)) throw error;
          if (error instanceof ImplicitFontAbsentError) return null;
          this.warnFailure(
            `[fontRegistry] bundled face for "${family}" failed to load or register; ` +
              `falling back: ${error instanceof Error ? error.message : String(error)}`
          );
          return null;
        }
      })();
      evictFailedPromise(ids, key, pending, (id) => id === null);
      ids.set(key, pending);
    }
    return pending;
  }

  /**
   * Register the last-resort base face. Mirrors {@link registerBundled} but
   * uses its own memo so it never collides with metric-compatible registration.
   */
  private registerLastResort(
    key: string,
    loader: () => Promise<ArrayBuffer>,
    family: string
  ): Promise<number | null> {
    let pending = this.lastResortIds.get(key);
    if (!pending) {
      const ids = this.lastResortIds;
      pending = (async () => {
        try {
          return this.measuredAs(await this.registerLoader(loader), family);
        } catch (error) {
          if (isImplicitFontCdnError(error)) throw error;
          if (error instanceof ImplicitFontAbsentError) return null;
          this.warnFailure(
            `[fontRegistry] last-resort base face for "${family}" failed to load or register; ` +
              'falling back'
          );
          return null;
        }
      })();
      evictFailedPromise(ids, key, pending, (id) => id === null);
      ids.set(key, pending);
    }
    return pending;
  }

  private resolveScript(script: FontScript, family: string | undefined): Promise<ScriptResolution> {
    const key = scriptKey(script, family);
    let pending = this.scriptIds.get(key);
    if (!pending) {
      const ids = this.scriptIds;
      const results = this.scriptResults;
      pending = (async () => {
        let id: number | null = null;
        let retryable = false;
        const bundled = await this.bundled();
        if (bundled === undefined && typeof this.bundledSource === 'function') retryable = true;
        let loader: (() => Promise<ArrayBuffer>) | undefined;
        try {
          loader = family === undefined
            ? bundled?.resolveScriptFallback?.(script, false, false)
            : bundled?.resolveScriptFallback?.(script, false, false, family);
        } catch (error) {
          retryable = true;
          this.warnFailure(
            `[fontRegistry] script-fallback resolver for "${script}" failed; falling back: ` +
              `${error instanceof Error ? error.message : String(error)}`
          );
        }
        if (loader) {
          try {
            id = await this.registerFaceLoader(loader, script);
          } catch (error) {
            retryable = true;
            if (!isImplicitFontCdnError(error) && !(error instanceof ImplicitFontAbsentError)) this.warnFailure(
              `[fontRegistry] script-fallback face for "${script}" failed to load or register; ` +
                `falling back: ${error instanceof Error ? error.message : String(error)}`
            );
          }
        }
        const resolution = { id, retryable };
        results.set(key, resolution);
        return resolution;
      })();
      evictFailedPromise(ids, key, pending, (resolution) => resolution.retryable);
      ids.set(key, pending);
    }
    return pending;
  }
}
