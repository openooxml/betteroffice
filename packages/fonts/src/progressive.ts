import type { FontDecoder } from './decode';
import { absoluteHref } from './assetHref';
import { chunkEntries, parseSkeleton, textChunks, type SliceSkeleton } from './slices';
import { sha256 } from '../../../shared/sha256';
import { checkImplicitSliceCooldown, loadImplicitFontAsset } from './fontCdn';
import { isImplicitFontCdnError, reportImplicitCdnFailure, type FontCdnReporter } from '../../../shared/fontCdnDiagnostics';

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

interface SliceFile {
  id?: number;
  file: string;
  encodedLength: number;
  byteLength: number;
  sha256: string;
}

interface SliceIndex {
  format: number;
  skeleton: SliceFile;
  core: SliceFile;
  chunks: SliceFile[];
  byteLength: number;
  sha256: string;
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

const opened = new WeakMap<ProgressiveFontFace, [SliceRef, SliceIndex, SliceTransport]>();
const sources = new WeakMap<ProgressiveFontFace, Promise<SliceSource>>();

/** @internal The files of a face `openProgressiveFace` opened with a transport that names URLs. */
export function sliceSourceOf(face: ProgressiveFontFace): Promise<SliceSource> | undefined {
  const entry = opened.get(face);
  const url = entry?.[2].url;
  if (!entry || !url) return undefined;
  const [ref, index, transport] = entry;
  const { timeoutMs, base } = transport as SliceTransport & { base?: unknown };
  let source = sources.get(face);
  if (source === undefined) {
    source = (async () => {
      const urls: Record<string, string> = {};
      const implicitCdnFiles: string[] = [];
      for (const { file } of [{ file: ref.index }, index.skeleton, index.core, ...index.chunks]) {
        urls[file] = absoluteHref((await url(file)).href);
        if (url.implicitCdn?.(file)) implicitCdnFiles.push(file);
      }
      return {
        ref, urls,
        ...(timeoutMs === undefined ? {} : { timeoutMs }),
        ...(typeof base === 'string' && base.endsWith('#redirect-error') ? { rejectRedirects: true as const } : {}),
        ...(implicitCdnFiles.length === 0 ? {} : { implicitCdnFiles }),
      };
    })();
    sources.set(face, source);
  }
  return source;
}

async function readChecked<T>(
  transport: SliceTransport, file: string, validate: (bytes: ArrayBuffer) => Promise<T>,
  checkCooldown?: (url: URL) => void,
): Promise<T> {
  if (!transport.url?.implicitCdn?.(file)) return validate(await transport.read(file));
  const url = new URL((await transport.url(file)).href);
  return loadImplicitFontAsset(file, url, 'cjk', (bytes, check) => check(() => validate(bytes)),
    checkCooldown && (() => checkCooldown(url)));
}

async function reportSliceFailure<T>(pending: Promise<T>, report: FontCdnReporter): Promise<T> {
  try { return await pending; }
  catch (error) {
    if (isImplicitFontCdnError(error)) report(error);
    throw error;
  }
}

function readFile(transport: SliceTransport, entry: SliceFile): Promise<Uint8Array> {
  return readChecked(transport, entry.file, async (encoded) => {
    if (encoded.byteLength !== entry.encodedLength) {
      throw new Error(`Font slice ${entry.file} has ${encoded.byteLength} encoded bytes; expected ${entry.encodedLength}`);
    }
    const decoded = await transport.decode(encoded, entry.byteLength);
    if (decoded.byteLength !== entry.byteLength) {
      throw new Error(`Font slice ${entry.file} has ${decoded.byteLength} bytes; expected ${entry.byteLength}`);
    }
    if (await sha256(decoded) !== entry.sha256) throw new Error(`Font slice ${entry.file} SHA-256 mismatch`);
    return new Uint8Array(decoded);
  });
}

/** @internal Loads a sliced face's index, skeleton and core; chunks follow on demand. */
export function openProgressiveFace(ref: SliceRef, transport: SliceTransport): Promise<ProgressiveFontFace>;
export async function openProgressiveFace(
  ref: SliceRef, transport: SliceTransport & { reportCdnFailure?: FontCdnReporter },
): Promise<ProgressiveFontFace> {
  if (ref.format !== 1) throw new Error(`Unsupported font slice format ${ref.format}`);
  const report = transport.reportCdnFailure ?? reportImplicitCdnFailure;
  const index = await reportSliceFailure(readChecked(transport, ref.index, async (indexBytes) => {
    if (await sha256(indexBytes) !== ref.indexSha256) throw new Error(`Font slice index ${ref.index} SHA-256 mismatch`);
    const index = JSON.parse(new TextDecoder().decode(indexBytes)) as SliceIndex;
    if (index.format !== 1) throw new Error(`Unsupported font slice index format in ${ref.index}`);
    return index;
  }, checkImplicitSliceCooldown), report);
  const skeletonFile = readFile(transport, index.skeleton);
  const sequential = transport.url?.implicitCdn?.(index.skeleton.file) || transport.url?.implicitCdn?.(index.core.file);
  const [skeletonBytes, core] = await reportSliceFailure(Promise.all([
    skeletonFile, sequential ? skeletonFile.then(() => readFile(transport, index.core)) : readFile(transport, index.core),
  ]), report);
  const skeleton: SliceSkeleton = parseSkeleton(skeletonBytes);
  const files = new Map<number, SliceFile>(index.chunks.map((chunk) => [chunk.id!, chunk]));
  const chunkIds: readonly number[] = Object.freeze([...files.keys()]);
  const outlines = new Map<number, Uint8Array>();
  const loaded = new Set<number>([0]);
  const pending = new Map<number, Promise<void>>();
  const listeners = new Set<(revision: number) => void>();
  let revision = 1;
  let dirty = false;
  const install = (bytes: Uint8Array) => {
    for (const [glyph, outline] of chunkEntries(bytes)) outlines.set(glyph, outline);
  };
  install(core);

  const load = (chunk: number): Promise<void> => {
    if (loaded.has(chunk)) return Promise.resolve();
    let promise = pending.get(chunk);
    if (promise === undefined) {
      const entry = files.get(chunk);
      if (entry === undefined) return Promise.reject(new Error(`Unknown font slice chunk ${chunk}`));
      promise = readFile(transport, entry).then((bytes) => {
        install(bytes);
        loaded.add(chunk);
        pending.delete(chunk);
        dirty = true;
      }, (error: unknown) => {
        pending.delete(chunk);
        throw error;
      });
      pending.set(chunk, promise);
    }
    return promise;
  };

  const publish = (): number => {
    if (!dirty) return revision;
    dirty = false;
    revision += 1;
    for (const listener of [...listeners]) {
      try {
        listener(revision);
      } catch {}
    }
    return revision;
  };

  const ensure = async (chunks: Iterable<number>): Promise<number> => {
    const wanted = [...new Set(chunks)].filter((chunk) => !loaded.has(chunk));
    if (wanted.length === 0) return publish();
    const results = await Promise.allSettled(wanted.map(load));
    const failure = results.find((result) => result.status === 'rejected');
    const next = publish();
    if (failure?.status === 'rejected') {
      if (isImplicitFontCdnError(failure.reason)) report(failure.reason);
      throw failure.reason;
    }
    return next;
  };

  const chunksOfGlyphs = (glyphIds: Iterable<number>): number[] => {
    const chunks = new Set<number>();
    for (const glyph of glyphIds) {
      const chunk = skeleton.chunkOfGlyph(glyph);
      if (chunk !== undefined) chunks.add(chunk);
    }
    return [...chunks];
  };

  const face: ProgressiveFontFace = {
    get revision() {
      return revision;
    },
    bytes() {
      return skeleton.reassemble(outlines);
    },
    ensureGlyphs(glyphIds) {
      return ensure(chunksOfGlyphs(glyphIds));
    },
    chunksOfGlyphs,
    prefetch(text) {
      void ensure(textChunks(text, skeleton.chunkOfCodepoint)).catch(() => {});
    },
    ensureText(text) {
      return ensure(textChunks(text, skeleton.chunkOfCodepoint));
    },
    chunksOf: (text) => textChunks(text, skeleton.chunkOfCodepoint),
    loadedChunks: () => loaded,
    chunks: () => chunkIds,
    ensureChunks: (chunks) => ensure(chunks),
    onUpdate(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    complete() {
      return loaded.size === files.size + 1;
    },
  };
  opened.set(face, [ref, index, transport]);
  return face;
}
