import { isImplicitFontCdnError } from '../../../../shared/fontCdnDiagnostics';
import { isEngineTrap } from '../../../../shared/office-session/trap';
import { importProgressiveFonts } from '../../../../shared/office-session/fontModules';

const packRequestsKey = Symbol.for('betteroffice.fonts.pack-requests');
const packRequests = (globalThis as {
  [packRequestsKey]?: WeakMap<URL, { pack: string; version: string }>;
})[packRequestsKey] ??= new WeakMap();

/** A sliced face's pack files, as `sliceSourceOf` from `@betteroffice/fonts/progressive` describes them. */
export interface ProgressiveFontSource {
  ref: { format: number; index: string; indexSha256: string };
  /** Absolute URL of the index, skeleton, core and every chunk by manifest path. */
  urls: Record<string, string>;
  timeoutMs?: number;
}

/** A command font slot registered from a sliced face's skeleton and core. */
export interface ProgressiveFontSpec {
  slot: number;
  source: ProgressiveFontSource;
  /** @internal Load every outline of the face once the editor is idle, so any character in it draws without waiting. */
  fill?: boolean;
}

/** What the worker uses of a face `@betteroffice/fonts/progressive` opens. */
interface OutlineFace {
  readonly revision: number;
  bytes(): ArrayBuffer;
  ensureGlyphs(glyphIds: Iterable<number>): Promise<number>;
  complete(): boolean;
  /** Absent from a `@betteroffice/fonts` release older than filling; such a face only loads as frames need it. */
  chunks?(): readonly number[];
  loadedChunks?(): ReadonlySet<number>;
  ensureChunks?(chunks: Iterable<number>): Promise<number>;
  chunksOfGlyphs?(glyphIds: Iterable<number>): readonly number[];
}

/**
 * Opened faces by identity, kept by the worker across font environments: a face a fill loaded, or one frames
 * loaded, is not fetched and decoded again when the host sends the fonts anew.
 */
export type SharedOutlineFaces = Map<string, Promise<OutlineFace>>;

/** How long a frame waits for missing outlines before it paints without them and repaints later. */
export const PROGRESSIVE_OUTLINE_WAIT_MS = 10_000;

/** Pauses before each retry of a chunk that failed to load. */
const CHUNK_RETRY_DELAYS_MS = [250, 1_000, 4_000];

/** A fill starts this long after the fonts land, so opening and the first frames go first. */
export const FILL_DELAY_MS = 1_000;
/** A fill loads its next chunks only once no frame has drawn for this long. */
export const FILL_QUIET_MS = 300;
/** Chunks a fill loads in one step, between which frames go first. */
const FILL_BATCH = 8;

interface Owner {
  /** The font id of every slot registered with these bytes; the engine may share one face among them. */
  ids: number[];
  open: (module: ProgressiveModule) => Promise<OutlineFace>;
  face?: OutlineFace;
  installed: number;
  /** The chunks the engine's bytes for these slots hold; the host registered them with the core (chunk 0). */
  installedChunks: ReadonlySet<number>;
  complete: boolean;
  refused: boolean;
  fill: boolean;
}

interface OutlineEngine {
  updateFontOutlines(fontId: number, bytes: Uint8Array): void;
}

/** Glyph ids per font id drawn by a display page: its own runs and those of its regions and note areas. */
export function glyphsByFont(page: unknown, into = new Map<number, Set<number>>()): Map<number, Set<number>> {
  const visit = (node: unknown, depth: number): void => {
    if (depth > 12 || node === null || typeof node !== 'object') return;
    if (Array.isArray(node)) {
      for (const child of node) visit(child, depth + 1);
      return;
    }
    const value = node as { kind?: unknown; fontId?: unknown; glyphs?: unknown };
    if (value.kind === 'glyphRun' && typeof value.fontId === 'number' && Array.isArray(value.glyphs)) {
      let glyphs = into.get(value.fontId);
      if (!glyphs) into.set(value.fontId, glyphs = new Set());
      for (const glyph of value.glyphs as Array<{ id?: unknown }>) {
        if (typeof glyph.id === 'number') glyphs.add(glyph.id);
      }
      return;
    }
    for (const child of Object.values(node)) visit(child, depth + 1);
  };
  visit(page, 0);
  return into;
}

/** What the worker uses of `@betteroffice/fonts/progressive`. */
interface ProgressiveModule {
  openProgressiveFace(ref: ProgressiveFontSource['ref'], transport: {
    read(file: string): Promise<ArrayBuffer>;
    decode(encoded: ArrayBuffer, maxOutput: number): Promise<ArrayBuffer>;
  }): Promise<OutlineFace>;
  readFontAsset(file: string, url: URL, timeoutMs?: number): Promise<ArrayBuffer>;
}

/**
 * Sliced CJK faces registered from their skeleton and core. Before a page is
 * rasterized, the outlines of the glyphs it draws are fetched (each chunk
 * once, shared across frames) and installed in place; layout never changes.
 */
export class ResidentProgressiveFonts {
  private readonly owners = new Map<number, Owner>();
  private readonly ownerOf = new Map<number, number>();
  private readonly pending = new Set<Promise<unknown>>();
  private readonly lateListeners = new Set<() => void>();
  private readonly refusalListeners = new Set<(owner: number) => void>();
  private readonly fillListeners = new Set<(owners: ReadonlySet<number>) => void>();
  private readonly trapListeners = new Set<(error: Error) => void>();
  private module?: Promise<ProgressiveModule>;
  private warned = false;
  private late = 0;
  private disposed = false;
  /** When a frame last asked for outlines; a fill waits for a quiet stretch after it. */
  private lastFrame = -Infinity;
  private fillTimer: ReturnType<typeof setTimeout> | undefined;
  private filling: Promise<void> | undefined;

  /** Outline installs that arrived after the frame that needed them had painted. */
  get lateInstalls(): number {
    return this.late;
  }

  constructor(
    specs: readonly ProgressiveFontSpec[],
    ids: readonly (number | null)[],
    substituteOf: readonly (number | undefined)[],
    private readonly engine: OutlineEngine,
    decode: (encoded: ArrayBuffer, maxOutput: number) => Promise<ArrayBuffer>,
    private readonly log: (message: string) => void = (message) => console.warn(message),
    private readonly loadModule: () => Promise<ProgressiveModule> = importProgressiveFonts,
    shared: SharedOutlineFaces = new Map(),
  ) {
    const rootSlot = (slot: number): number => {
      let current = slot;
      for (let hops = 0; substituteOf[current] !== undefined && hops < substituteOf.length; hops += 1) {
        current = substituteOf[current]!;
      }
      return current;
    };
    const bySource = new Map<string, number>();
    const liveSources = new Set<string>();
    for (const spec of specs) {
      const id = ids[spec.slot];
      if (id === null || id === undefined) continue;
      const source = spec.source as ProgressiveFontSource & { implicitCdnFiles?: string[]; rejectRedirects?: true };
      const implicitCdnFiles = new Set(source.implicitCdnFiles);
      const key = JSON.stringify([source.ref.format, source.ref.index, source.ref.indexSha256, source.timeoutMs, source.rejectRedirects,
        Object.keys(source.urls).sort().map(file => [file, source.urls[file]]), [...implicitCdnFiles].sort()]);
      liveSources.add(key);
      const known = bySource.get(key);
      const owner = known ?? id;
      if (known === undefined) bySource.set(key, id);
      else {
        const state = this.owners.get(known)!;
        if (!state.ids.includes(id)) state.ids.push(id);
        state.fill ||= spec.fill === true;
      }
      for (let slot = 0; slot < ids.length; slot += 1) {
        const view = ids[slot];
        if (view !== null && view !== undefined && rootSlot(slot) === spec.slot) this.ownerOf.set(view, owner);
      }
      if (known !== undefined) continue;
      const url = Object.assign(async (file: string) => {
        const href = source.urls[file];
        if (href === undefined) throw new Error(`Font slice ${file} has no URL`);
        const asset = new URL(href);
        if (source.rejectRedirects) {
          const suffix = new URL(file, 'https://font-slice.invalid/').pathname;
          const path = asset.pathname.slice(0, -suffix.length);
          const [, pack, version] = /\/(latin|intl|cjk)\/([^/]+)$/.exec(path) ?? [];
          if (!asset.pathname.endsWith(suffix) || !pack || !version) {
            throw new Error(`Invalid versioned font slice URL for ${file}`);
          }
          packRequests.set(asset, { pack, version });
        }
        return asset;
      }, { implicitCdn: (file: string) => implicitCdnFiles.has(file) });
      let opening: Promise<OutlineFace> | undefined;
      const open = ({ openProgressiveFace, readFontAsset }: ProgressiveModule): Promise<OutlineFace> => {
        if (opening) return opening;
        let created = shared.get(key);
        if (created === undefined) {
          const transport = {
            read: async (file: string) => readFontAsset(file, await url(file), source.timeoutMs),
            url,
            decode,
          };
          created = openProgressiveFace(source.ref, transport);
          shared.set(key, created);
        }
        const attempt = created;
        opening = attempt.catch((error: unknown) => {
          opening = undefined;
          if (shared.get(key) === attempt) shared.delete(key);
          throw error;
        });
        return opening;
      };
      this.owners.set(owner, {
        ids: [id], open, installed: 1, installedChunks: new Set([0]), complete: false, refused: false, fill: spec.fill === true,
      });
    }
    for (const key of shared.keys()) if (!liveSources.has(key)) shared.delete(key);
  }

  /** Stops installing outlines, for fonts that were cleared or replaced; pending loads finish unused. */
  dispose(): void {
    this.disposed = true;
    clearTimeout(this.fillTimer);
    this.fillTimer = undefined;
    this.lateListeners.clear();
    this.refusalListeners.clear();
    this.fillListeners.clear();
    if (!this.filling) this.trapListeners.clear();
  }

  get size(): number {
    return this.owners.size;
  }

  /** Every font id drawing with the bytes of `owners`: the owners and their substitute views. */
  fontIdsOf(owners: ReadonlySet<number>): Set<number> {
    const ids = new Set<number>();
    for (const [id, owner] of this.ownerOf) if (owners.has(owner)) ids.add(id);
    return ids;
  }

  /** Calls `listener` when outlines a frame stopped waiting for are installed. */
  onLateInstall(listener: () => void): () => void {
    this.lateListeners.add(listener);
    return () => {
      this.lateListeners.delete(listener);
    };
  }

  /**
   * Installs the outlines of `glyphs` (per font id) before a raster. Resolves
   * with the owner font ids whose outlines changed once they are installed,
   * or after `waitMs` of waiting for outlines once the module loads.
   */
  async ensure(glyphs: Map<number, Set<number>>, waitMs = PROGRESSIVE_OUTLINE_WAIT_MS): Promise<Set<number>> {
    this.lastFrame = performance.now();
    const wanted = new Map<number, Set<number>>();
    for (const [fontId, ids] of glyphs) {
      const owner = this.ownerOf.get(fontId);
      if (owner === undefined || ids.size === 0 || this.owners.get(owner)!.complete) continue;
      const set = wanted.get(owner) ?? new Set<number>();
      for (const id of ids) set.add(id);
      wanted.set(owner, set);
    }
    if (wanted.size === 0 || this.disposed) return new Set();
    const frame = this.ensureOutlines(wanted, waitMs);
    this.track(frame);
    return frame;
  }

  private async ensureOutlines(wanted: Map<number, Set<number>>, waitMs: number): Promise<Set<number>> {
    const unopened = [...wanted.keys()].filter((owner) => !this.owners.get(owner)!.face);
    let module: ProgressiveModule | undefined;
    if (unopened.length) {
      try {
        module = await this.progressiveModule();
      } catch (error) {
        if (this.disposed) return new Set();
        const reason = error instanceof Error ? error.message : String(error);
        for (const owner of unopened) {
          this.refuse(owner, `the progressive font module is unavailable here: ${reason}`);
          wanted.delete(owner);
        }
      }
    }
    if (wanted.size === 0 || this.disposed) return new Set();
    const changed = new Set<number>();
    let waiting = true;
    const work = Promise.all([...wanted].map(async ([owner, ids]) => {
      const state = this.owners.get(owner)!;
      const before = state.installed;
      await this.load(owner, ids, module);
      const installed = state.fill
        ? (!this.drawsInstalled(state, ids) && this.install(owner)) || state.installed > before
        : this.install(owner);
      if (installed) {
        changed.add(owner);
        if (!waiting) {
          this.late += 1;
          for (const listener of [...this.lateListeners]) listener();
        }
      }
    }));
    this.track(work);
    let timer: ReturnType<typeof setTimeout> | undefined;
    const timedOut = await Promise.race([
      work.then(() => false),
      new Promise<boolean>((resolve) => {
        timer = setTimeout(() => resolve(true), waitMs);
      }),
    ]).finally(() => clearTimeout(timer));
    waiting = false;
    if (timedOut && !this.warned) {
      this.warned = true;
      this.log(`[docx] font outlines still loading after ${waitMs} ms; painting with the outlines installed and repainting when the rest arrive`);
    }
    return new Set(changed);
  }

  /** Settles once every outline requested so far is installed or has failed. */
  async whenInstalled(): Promise<void> {
    while (this.pending.size) await Promise.allSettled([...this.pending]);
  }

  /** Calls `listener` with the owner font ids a fill installed; glyph images cached from their earlier bytes go stale. */
  onFilled(listener: (owners: ReadonlySet<number>) => void): () => void {
    this.fillListeners.add(listener);
    return () => {
      this.fillListeners.delete(listener);
    };
  }

  /**
   * Loads every outline of the faces marked `fill`, a few chunks at a time while no frame draws, and installs each
   * face once it is whole, so later text in it never waits for a chunk. Starts `FILL_DELAY_MS` after the first call;
   * later calls while one is scheduled or running do nothing. A face that cannot fill keeps loading as frames need it.
   */
  scheduleFill(): void {
    if (this.disposed || this.fillTimer !== undefined || this.filling) return;
    if (![...this.owners.values()].some((state) => state.fill && !state.complete && !state.refused)) return;
    this.fillTimer = setTimeout(() => {
      this.fillTimer = undefined;
      const filling: Promise<void> = this.fill().catch((error: unknown) => {
        if (isEngineTrap(error) && this.trapListeners.size) {
          for (const listener of [...this.trapListeners]) listener(error as Error);
          return;
        }
        this.log(`[docx] filling sliced faces stopped: ${error instanceof Error ? error.message : String(error)}`);
      }).finally(() => {
        if (this.disposed) this.trapListeners.clear();
        if (this.filling === filling) this.filling = undefined;
      });
      this.filling = filling;
    }, FILL_DELAY_MS);
  }

  /** Calls `listener` with an engine trap a fill hit while installing outlines; the engine cannot go on. */
  onTrapped(listener: (error: Error) => void): () => void {
    this.trapListeners.add(listener);
    return () => {
      this.trapListeners.delete(listener);
    };
  }

  /** Settles once a scheduled fill has run, or at once without one. */
  async whenFilled(): Promise<void> {
    while (!this.disposed && (this.fillTimer !== undefined || this.filling)) {
      await (this.filling ?? new Promise((resolve) => setTimeout(resolve, 10)));
    }
  }

  private async fill(): Promise<void> {
    faces: for (const [owner, state] of this.owners) {
      if (!state.fill || state.complete || state.refused) continue;
      try {
        await this.quiet();
        if (this.disposed) return;
        if (state.refused) continue;
        if (!state.face) {
          let module: ProgressiveModule;
          try {
            module = await this.progressiveModule();
          } catch (error) {
            if (isEngineTrap(error)) throw error;
            if (this.disposed) return;
            this.refuse(owner, `the progressive font module is unavailable here: ${error instanceof Error ? error.message : String(error)}`);
            continue;
          }
          if (this.disposed) return;
          if (state.refused) continue;
          state.face ??= await state.open(module);
        }
        const face = state.face;
        const { chunks, loadedChunks, ensureChunks } = face;
        if (!chunks || !loadedChunks || !ensureChunks) continue;
        const missing = chunks.call(face).filter((chunk) => !loadedChunks.call(face).has(chunk));
        for (let start = 0; start < missing.length; start += FILL_BATCH) {
          await this.quiet();
          if (this.disposed) return;
          if (state.refused) continue faces;
          await ensureChunks.call(face, missing.slice(start, start + FILL_BATCH));
        }
        await this.quiet();
        if (this.disposed) return;
        if (state.refused) continue;
        if (this.install(owner)) {
          const owners = new Set([owner]);
          for (const listener of [...this.fillListeners]) listener(owners);
        }
      } catch (error) {
        if (isEngineTrap(error)) throw error;
        if (this.disposed) return;
        this.log(`[docx] a sliced face could not load whole in the background; its outlines keep loading as frames need them: ${error instanceof Error ? error.message : String(error)}`);
      }
    }
  }

  /** Resolves once no frame has asked for outlines for `FILL_QUIET_MS` and no frame's outlines are loading. */
  private async quiet(): Promise<void> {
    for (;;) {
      if (this.disposed) return;
      const idle = performance.now() - this.lastFrame;
      if (idle >= FILL_QUIET_MS && this.pending.size === 0) return;
      await new Promise((resolve) => setTimeout(resolve, Math.max(FILL_QUIET_MS - idle, 20)));
    }
  }

  /** The progressive font module, loaded once; after a failed load the next caller tries again. */
  private progressiveModule(): Promise<ProgressiveModule> {
    return this.module ??= this.loadModule().catch((error: unknown) => {
      this.module = undefined;
      throw error;
    });
  }

  private track(work: Promise<unknown>): void {
    const settled = work.then(() => {}, () => {});
    this.pending.add(settled);
    void settled.finally(() => this.pending.delete(settled));
  }

  /**
   * Loads the chunks of `ids`, retrying a chunk that fails. Chunks that keep
   * failing leave their glyphs blank; the next frame drawing them asks again.
   */
  private async load(owner: number, ids: Set<number>, module: ProgressiveModule | undefined): Promise<void> {
    const state = this.owners.get(owner)!;
    if (state.complete) return;
    for (let attempt = 0; !this.disposed; attempt += 1) {
      try {
        if (!state.face && module) state.face = await state.open(module);
        if (this.disposed) return;
        await state.face?.ensureGlyphs(ids);
        return;
      } catch (error) {
        if (isImplicitFontCdnError(error)) return;
        const pause = CHUNK_RETRY_DELAYS_MS[attempt];
        if (pause === undefined) {
          this.log(`[docx] font outline chunks failed to load after ${attempt + 1} attempts; their glyphs stay blank until a frame needs them again: ${error instanceof Error ? error.message : String(error)}`);
          return;
        }
        await new Promise((resolve) => setTimeout(resolve, pause));
      }
    }
  }

  /** Whether the engine's bytes already hold every outline these glyph ids draw from; unknown counts as no. */
  private drawsInstalled(state: Owner, ids: Set<number>): boolean {
    const chunks = state.face?.chunksOfGlyphs?.(ids);
    return chunks !== undefined && chunks.every((chunk) => state.installedChunks.has(chunk));
  }

  /** Installs the face's current outlines; on refusal stops progressive loading for it. True when outlines changed. */
  private install(owner: number): boolean {
    const state = this.owners.get(owner)!;
    const face = state.face;
    if (!face || this.disposed || state.refused || face.revision <= state.installed) return false;
    try {
      const bytes = new Uint8Array(face.bytes());
      const chunks = state.fill ? new Set(face.loadedChunks?.() ?? []) : state.installedChunks;
      for (const id of state.ids) this.engine.updateFontOutlines(id, bytes);
      state.installed = face.revision;
      state.installedChunks = chunks;
      state.complete = face.complete();
      return true;
    } catch (error) {
      if (isEngineTrap(error)) throw error;
      this.refuse(owner, `the engine refused the outlines of a sliced face: ${error instanceof Error ? error.message : String(error)}`);
      return false;
    }
  }

  /** Stops progressive loading for `owner` and asks the host to reload it whole. */
  private refuse(owner: number, reason: string): void {
    const state = this.owners.get(owner)!;
    if (state.refused) return;
    state.complete = true;
    state.refused = true;
    this.log(`[docx] ${reason}`);
    for (const listener of [...this.refusalListeners]) listener(owner);
  }

  /** Calls `listener` with a font id that cannot load progressively here (the engine refused its outlines or the module is unavailable); the host reloads it whole. */
  onRefused(listener: (owner: number) => void): () => void {
    this.refusalListeners.add(listener);
    return () => {
      this.refusalListeners.delete(listener);
    };
  }
}
