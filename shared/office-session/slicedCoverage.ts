import type { ProgressiveFontFace } from '@betteroffice/fonts/progressive';
import { readFontTraits } from '../fontTraits';

export const WHOLE_FONT_REVISION = Number.MAX_SAFE_INTEGER;

export interface SlicedFontRead {
  revision: number;
  bytes?: ArrayBuffer;
}

type SliceSource = Pick<ProgressiveFontFace, 'revision' | 'bytes' | 'chunksOf' | 'loadedChunks'>;
type ChunkSource = SliceSource & Pick<ProgressiveFontFace, 'ensureChunks'>;
type TextSource = SliceSource & Pick<ProgressiveFontFace, 'ensureText'>;

interface FontSet {
  add(face: FontFace): void;
  delete(face: FontFace): void;
}

interface Options {
  fontSet(): FontSet | undefined;
  revisionFamily(family: string, revision: number): string;
  revisionLifetime?: 'caller';
  canInstall?(key: string): boolean;
  open?(key: string): Promise<ChunkSource>;
  wholeLoad?(key: string): Promise<ArrayBuffer>;
  onRevision?(key: string, revision: number): void;
}

interface Revision extends SlicedFontRead {
  family: string;
  face: FontFace;
  fonts: FontSet;
  chunks?: ReadonlySet<number> | null;
}

function createCoverageEntry(key: string, family: string, options: Options, wholeLoad?: () => Promise<ArrayBuffer>) {
  const callerManaged = options.revisionLifetime === 'caller';
  const installed: Revision[] = [];
  const requested = new Set<number>();
  const waiters = new Set<{ chunks: number[]; resolve(): void }>();
  let state: 'sliced' | 'whole' = 'sliced';
  let source: ChunkSource | undefined;
  let opening: Promise<ChunkSource | undefined> | undefined;
  let installing: { revision: number; done: Promise<string | undefined> } | undefined;
  let wholeBytes: ArrayBuffer | undefined;
  let loadingWhole: Promise<ArrayBuffer> | undefined;
  let draining = false;
  let stopped = false;

  const latest = (): Revision | undefined => installed[installed.length - 1];
  const coversChunks = (chunks: readonly number[]) => {
    const loaded = latest()?.chunks;
    return loaded === null || (loaded !== undefined && chunks.every((chunk) => loaded.has(chunk)));
  };
  const coveredFamily = (face: SliceSource, text: string) => {
    const revision = latest();
    const chunks = revision?.chunks;
    if (chunks === null || (chunks !== undefined && face.chunksOf(text).every((chunk) => chunks.has(chunk)))) return revision?.family;
  };

  async function install(
    revision: number, bytes: ArrayBuffer, chunks?: ReadonlySet<number> | null,
    name = family, current?: () => boolean,
  ): Promise<string | undefined> {
    if (stopped && !callerManaged) return;
    const fonts = options.fontSet();
    if (!fonts || typeof FontFace !== 'function') return;
    const paintFamily = options.revisionFamily(name, revision);
    const traits = readFontTraits(new Uint8Array(bytes));
    const face = await new FontFace(paintFamily, bytes, traits ? {
      weight: String(traits.weight), style: traits.italic ? 'italic' : traits.oblique ? 'oblique' : 'normal',
    } : {}).load();
    if (stopped && !callerManaged) return;
    const permitted = current?.() !== false && options.canInstall?.(key) !== false;
    if (!permitted || (stopped && !callerManaged)) return;
    const newest = latest();
    if (newest && newest.revision >= revision) return newest.family;
    fonts.add(face);
    if (stopped && !callerManaged) { fonts.delete(face); return; }
    installed.push({ revision, family: paintFamily, face, fonts, chunks, bytes: options.open ? bytes : undefined });
    if (installed.length > 2) {
      const previous = installed.shift()!;
      retire(previous, fonts);
    }
    if (chunks === null) state = 'whole';
    try { if (!stopped) options.onRevision?.(key, revision); } catch {}
    return paintFamily;
  }

  function retire(revision: Revision, fonts?: FontSet): void {
    (callerManaged ? fonts : revision.fonts)?.delete(revision.face);
  }

  function publish(face: SliceSource): Promise<string | undefined> {
    if (stopped && !callerManaged) return Promise.resolve(undefined);
    const newest = latest();
    if (newest?.revision === WHOLE_FONT_REVISION) return Promise.resolve(newest.family);
    const revision = face.revision;
    if (newest?.revision === revision) return Promise.resolve(newest.family);
    if (installing?.revision === revision) return installing.done;
    const chunks = new Set(face.loadedChunks());
    const pending = { revision, done: install(revision, face.bytes(), chunks) };
    installing = pending;
    void pending.done.catch(() => {}).finally(() => { if (installing === pending) installing = undefined; });
    return pending.done;
  }

  function settle(finished = false): void {
    for (const waiter of waiters) {
      if (!finished && !coversChunks(waiter.chunks)) continue;
      waiters.delete(waiter);
      waiter.resolve();
    }
  }

  function loadWhole(): Promise<ArrayBuffer> {
    if (!wholeLoad) return Promise.reject(new Error('Whole font unavailable'));
    return loadingWhole ??= wholeLoad().then((bytes) => {
      if (!stopped || !options.open) wholeBytes = bytes;
      return bytes;
    }, (error: unknown) => {
      loadingWhole = undefined;
      throw error;
    });
  }

  function installWhole(bytes: ArrayBuffer): Promise<string | undefined> {
    const newest = latest();
    if (newest?.revision === WHOLE_FONT_REVISION) return Promise.resolve(newest.family);
    return install(WHOLE_FONT_REVISION, bytes, null);
  }

  async function fallback(): Promise<void> {
    try {
      const bytes = await loadWhole();
      if (!stopped) await installWhole(bytes);
    } catch {}
  }

  async function openFace(open: NonNullable<Options['open']>): Promise<ChunkSource | undefined> {
    try {
      const opened = await open(key);
      if (!stopped) return source = opened;
    } catch {
      if (!stopped) await fallback();
    } finally {
      opening = undefined;
    }
  }

  async function drain(face: ChunkSource): Promise<void> {
    draining = true;
    try {
      do {
        const chunks = [...requested];
        requested.clear();
        if (!coversChunks(chunks)) {
          const loaded = face.loadedChunks();
          await face.ensureChunks(chunks.filter((chunk) => !loaded.has(chunk)));
          if (stopped) return;
          const installedFamily = await publish(face);
          if (stopped || installedFamily === undefined) return;
        }
        settle();
      } while (state === 'sliced' && requested.size);
    } catch {
      if (!stopped) await fallback();
    } finally {
      draining = false;
      requested.clear();
      settle(true);
    }
  }

  async function demand(text: string, wait: boolean): Promise<void> {
    if (stopped || state !== 'sliced' || !options.open) return;
    const face = source ?? await (opening ??= openFace(options.open));
    if (!face || stopped || state !== 'sliced') return;
    const chunks = face.chunksOf(text);
    if (coversChunks(chunks)) return;
    const ready = wait ? new Promise<void>((resolve) => waiters.add({ chunks, resolve })) : undefined;
    for (const chunk of chunks) requested.add(chunk);
    if (!draining) void drain(face);
    return ready;
  }

  return {
    install,
    installWhole,
    loadWhole,
    loadedWhole: () => wholeBytes,
    publish,
    latest,
    at: (revision: number) => installed.find((face) => face.revision === revision),
    coveredFamily,
    request(text: string): void { void demand(text, false).catch(() => {}); },
    prepare: (text: string) => demand(text, true),
    covers: (text: string) => !stopped && (state === 'whole' || (state === 'sliced' && source !== undefined && coveredFamily(source, text) !== undefined)),
    paintFamily: () => stopped ? family : latest()?.family ?? family,
    dispose(fonts?: FontSet): void {
      if (stopped && !callerManaged) return;
      stopped = true;
      settle(true);
      requested.clear();
      for (const revision of installed) retire(revision, fonts);
    },
  };
}

export type SlicedCoverageEntry = ReturnType<typeof createCoverageEntry>;

export function createSlicedCoverage(options: Options) {
  const entries = new Map<string, SlicedCoverageEntry>();
  const cancellations = new Set<() => void>();
  let disposed = false;

  function untilDisposed<T>(work: Promise<T>, fallback: T): Promise<T> {
    if (disposed) {
      void work.catch(() => {});
      return Promise.resolve(fallback);
    }
    return new Promise((resolve, reject) => {
      const cancel = () => resolve(fallback);
      cancellations.add(cancel);
      void work.then((value) => {
        cancellations.delete(cancel);
        resolve(value);
      }, (error) => {
        cancellations.delete(cancel);
        reject(error);
      });
    });
  }

  function add(key: string, family: string, wholeLoad?: () => Promise<ArrayBuffer>): SlicedCoverageEntry | undefined {
    if (disposed) return;
    const existing = entries.get(key);
    if (existing) return existing;
    const load = options.wholeLoad;
    const entry = createCoverageEntry(key, family, options, wholeLoad ?? (load && (() => load(key))));
    entries.set(key, entry);
    return entry;
  }

  function clear(): void {
    const fonts = options.revisionLifetime === 'caller' ? options.fontSet() : undefined;
    for (const entry of entries.values()) entry.dispose(fonts);
    entries.clear();
  }

  return {
    add,
    get: (key: string) => entries.get(key),
    resolve(family: string, bold: boolean, italic: boolean,
      resolver: (family: string, bold: boolean, italic: boolean) => { key: string; family: string } | undefined,
    ): string | undefined {
      if (disposed) return;
      const resolved = resolver(family, bold, italic);
      if (resolved && add(resolved.key, resolved.family)) return resolved.key;
    },
    request(key: string, text: string): void { entries.get(key)?.request(text); },
    prepare(key: string, text: string): Promise<void> {
      const entry = entries.get(key);
      return entry ? untilDisposed(entry.prepare(text), undefined) : Promise.resolve();
    },
    paintFamily: (key: string) => entries.get(key)?.paintFamily(),
    covers: (key: string, text: string) => entries.get(key)?.covers(text) ?? false,
    async read(key: string, text: string, have: number | null): Promise<SlicedFontRead | undefined> {
      const entry = entries.get(key);
      if (!entry) return;
      await untilDisposed(entry.prepare(text), undefined);
      if (!entry.covers(text)) return;
      const newest = entry.latest();
      if (newest?.bytes) return newest.revision === have
        ? { revision: newest.revision } : { revision: newest.revision, bytes: newest.bytes.slice(0) };
    },
    async fill(text: string, faces: Iterable<{ face: TextSource; revisions: SlicedCoverageEntry }>,
      quiet: () => Promise<void>, batchSize: number,
    ): Promise<void> {
      const characters = [...new Set(`${text}${text.normalize('NFC')}`)];
      for (const { face, revisions } of [...faces]) {
        const loaded = face.loadedChunks();
        const missing = characters.filter((character) => face.chunksOf(character).some((chunk) => !loaded.has(chunk)));
        for (let start = 0; start < missing.length; start += batchSize) {
          await quiet();
          if (disposed || revisions.loadedWhole()) return;
          await face.ensureText(missing.slice(start, start + batchSize).join(''));
        }
        await quiet();
        if (disposed || revisions.loadedWhole()) return;
        await revisions.publish(face);
      }
    },
    forget(key: string, fonts?: FontSet): void {
      const entry = entries.get(key);
      entries.delete(key);
      entry?.dispose(fonts);
    },
    clear,
    dispose(): void {
      disposed = true;
      for (const cancel of cancellations) cancel();
      cancellations.clear();
      clear();
    },
  };
}
