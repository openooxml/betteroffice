/**
 * Shared init-state machinery for the generated wasm modules (opc / edit / parse).
 * The binaries are external assets (gitignored,
 * rebuilt by scripts/build-docx-wasm.ts, shipped in dist/generated/) —
 * never embedded base64.
 *
 * Two ways a module becomes ready:
 *  - `preload()` (async): browsers and workers — downloads and compiles the
 *    asset, which the wasm-bindgen glue then instantiates. A `file:` asset is
 *    read from disk instead, since `fetch` may reject that scheme.
 *  - `ensure()` (sync): Node/Bun/SSR — reads the asset from disk via
 *    `process.getBuiltinModule` (no static `node:fs` import, so browser
 *    bundlers never see a node builtin) and feeds `initSync`. In a browser
 *    without a prior `preload()` this throws with a call-to-action.
 *
 * IMPORTANT — URL geometry: every `new URL('./generated/…', import.meta.url)`
 * literal must live in a module physically inside `src/wasm/`, and each loader
 * is its own root-named tsup entry. That keeps the relative path valid in BOTH
 * layouts: `src/wasm/*` next to `src/wasm/generated/` in source mode, and
 * root-level chunks next to `dist/generated/` in package builds (the xlsx
 * package established the pattern).
 */

import { readWasmSync as readAssetSync } from '@betteroffice/shared/office-session/readWasmAsset';
import { fetchWasm } from '@betteroffice/shared/office-session/fetchWasm';
import { engineStartError } from '@betteroffice/shared/office-session/engineSupport';

export type WasmSyncInput = BufferSource | WebAssembly.Module;
export type WasmAsyncInput = RequestInfo | URL | Response | BufferSource | WebAssembly.Module;

async function compileResponse(response: Response): Promise<WebAssembly.Module> {
  if (typeof WebAssembly.compileStreaming === 'function') {
    try {
      return await WebAssembly.compileStreaming(response);
    } catch (error) {
      if (
        !response.ok ||
        !['basic', 'cors', 'default'].includes(response.type) ||
        response.headers.get('Content-Type') === 'application/wasm'
      ) {
        throw error;
      }
    }
  }
  return WebAssembly.compile(await response.arrayBuffer());
}

/** @internal */
export async function compileWasm(input: WasmAsyncInput): Promise<WebAssembly.Module> {
  if (input instanceof WebAssembly.Module) return input;
  if (
    typeof input === 'string' ||
    (typeof Request === 'function' && input instanceof Request) ||
    (typeof URL === 'function' && input instanceof URL)
  ) {
    return fetchWasm(input, compileResponse);
  }
  if (typeof Response === 'function' && input instanceof Response) return compileResponse(input);
  return WebAssembly.compile(input as BufferSource);
}

/** Read a `file:` wasm asset synchronously from disk; undefined off-Node. */
export function readWasmSync(url: URL): Uint8Array | undefined {
  return readAssetSync(url);
}

/**
 * Default async input. URL inputs are downloaded, but `file:` is served
 * only by Bun's own `fetch` — Node's rejects it, and a DOM shim replaces Bun's
 * with one that rejects it too. So `file:` assets resolve to disk bytes, as
 * `ensure()` already does; http(s) stays a URL for the browser streaming path.
 */
function defaultAsyncInput(url: URL): WasmAsyncInput {
  if (url.protocol !== 'file:') return url;
  return readWasmSync(url) ?? url;
}

export interface WasmModuleState {
  /** Ready after init; loading during init or a shared compile, including before instantiation. */
  status(): 'idle' | 'loading' | 'ready';
  /** Async init from the packaged asset URL (or an explicit override). */
  preload(input?: WasmAsyncInput): Promise<void>;
  /** @internal */
  module(): Promise<WebAssembly.Module>;
  /** @internal This thread's shared compile, or null when it loaded the engine from another input. */
  sharedModule(): Promise<WebAssembly.Module | null>;
  /** @internal */
  preloadFrom(source: Promise<WebAssembly.Module | null>): Promise<void>;
  /** Sync guard used by every call site; disk-inits on Node/Bun, throws in a browser before `preload()`. */
  ensure(): void;
}

/** A wasm module's Rust heap, from the allocator's counters. */
export interface WasmHeapStats {
  /** Bytes allocated now. */
  liveBytes: number;
  /** The most bytes allocated at once since the module started. */
  peakBytes: number;
  /** Size of the allocation the memory could not satisfy, or 0. */
  failedAllocationBytes: number;
}

/**
 * One instantiated engine module's memory in this thread; heap counters only for modules that
 * keep them. A native engine that counts its heap is listed too, with no linear memory.
 */
export interface WasmModuleMemory extends Partial<WasmHeapStats> {
  label: string;
  /**
   * Size of its linear memory. It only grows, so it is also the module's
   * high-water mark. A native engine has no linear memory: this is its peak
   * heap bytes, its high-water mark, and `maximumBytes` is absent.
   */
  bufferBytes: number;
  maximumBytes?: number;
  /** Listed by a native engine, which has no linear memory and no 4 GiB limit. */
  native?: true;
}

/** The address space of a wasm32 memory: 4 GiB. */
export const WASM32_MEMORY_LIMIT_BYTES = 4 * 1024 * 1024 * 1024;

interface RegisteredModule {
  label: string;
  memory: () => WebAssembly.Memory | null;
  nativeReady?: () => boolean;
  heap?: () => WasmHeapStats | undefined;
  startHeapCounting?: () => boolean;
}

const registered: RegisteredModule[] = [];

/**
 * Starts counting the heap of every native engine in this process, so that
 * {@link wasmModuleMemories} lists it. A native engine does not count by default:
 * counting costs a little on every allocation. It starts at zero and stays on for
 * the life of the process, for every thread and session in it: one caller starting
 * it changes what every session in the process reports, and it cannot be stopped.
 * Each thread's figures stay its own. Call it before opening documents: memory allocated
 * earlier is subtracted when freed without having been counted (saturating at
 * zero), so live and peak bytes can read low. Pressure events on a native engine
 * also need a host memory budget. WebAssembly engines always count, each module
 * instance its own heap, from the start, and cannot be stopped either. Returns
 * whether every engine module that can count now does.
 */
export function startHeapCounting(): boolean {
  let counting = true;
  for (const module of registered) {
    if (module.startHeapCounting && !module.startHeapCounting()) counting = false;
  }
  return counting;
}

/** The memory of every engine module instantiated in this thread, by label. */
export function wasmModuleMemories(): WasmModuleMemory[] {
  const out: WasmModuleMemory[] = [];
  for (const module of registered) {
    const memory = module.memory();
    if (!memory) {
      const heap = module.nativeReady?.() ? module.heap?.() : undefined;
      if (heap) out.push({ label: module.label, bufferBytes: heap.peakBytes, native: true, ...heap });
      continue;
    }
    const maximumBytes = memoryMaximumBytes(memory);
    out.push({ label: module.label, bufferBytes: memory.buffer.byteLength,
      ...(maximumBytes === undefined ? {} : { maximumBytes }), ...module.heap?.() });
  }
  return out;
}

function memoryMaximumBytes(memory: WebAssembly.Memory): number | undefined {
  try {
    const reflected = memory as WebAssembly.Memory & { type?(): { maximum?: number | bigint } };
    const maximum = reflected.type?.().maximum;
    if (maximum === undefined) return undefined;
    const bytes = Number(maximum) * 65536;
    return Number.isSafeInteger(bytes) && bytes > 0 && bytes < WASM32_MEMORY_LIMIT_BYTES ? bytes : undefined;
  } catch (error) {
    if (error instanceof WebAssembly.RuntimeError) throw error;
    return undefined;
  }
}

function exportedMemory(output: unknown): WebAssembly.Memory | null {
  const memory = (output as { memory?: unknown } | null | undefined)?.memory;
  return typeof WebAssembly !== 'undefined' && memory instanceof WebAssembly.Memory ? memory : null;
}

export function createWasmModuleState(options: {
  label: string;
  preloadName: string;
  assetUrl: () => URL;
  engineKind?: 'wasm' | 'native';
  initAsync: (input: { module_or_path: WasmAsyncInput | Promise<WasmAsyncInput> }) => Promise<unknown>;
  initSync: (input: { module: WasmSyncInput }) => unknown;
  shareModule?: boolean;
  /** Reads the module's allocator counters, if it counts; called only once initialized. */
  heap?: () => WasmHeapStats | undefined;
  /** Starts a native engine's heap counting; returns whether it counts. */
  startHeapCounting?: () => boolean;
}): WasmModuleState {
  let initialized = false;
  let pending: Promise<void> | undefined;
  let compiled: Promise<WebAssembly.Module> | undefined;
  let memory: WebAssembly.Memory | null = null;
  registered.push({
    label: options.label,
    memory: () => (initialized ? memory : null),
    ...(options.engineKind === 'native' ? { nativeReady: () => initialized } : {}),
    ...(options.heap ? { heap: options.heap } : {}),
    ...(options.engineKind === 'native' && options.startHeapCounting
      ? { startHeapCounting: options.startHeapCounting }
      : {}),
  });

  function module(): Promise<WebAssembly.Module> {
    if (options.engineKind === 'native') {
      return Promise.reject(new Error('Native engines have no WebAssembly module'));
    }
    if (!compiled) {
      const compiling = compileWasm(defaultAsyncInput(options.assetUrl())).catch((error) => {
        if (compiled === compiling) compiled = undefined;
        throw error;
      });
      compiled = compiling;
    }
    return compiled;
  }

  function defaultInput(): WasmAsyncInput | Promise<WasmAsyncInput> {
    if (options.shareModule) return module();
    const input = defaultAsyncInput(options.assetUrl());
    return input instanceof URL ? compileWasm(input) : input;
  }

  function initialize(input: WasmAsyncInput | Promise<WasmAsyncInput>): Promise<void> {
    pending = options.initAsync({ module_or_path: input }).then(
      (output) => {
        memory = exportedMemory(output);
        initialized = true;
      },
      (error: unknown) => {
        pending = undefined;
        compiled = undefined;
        const failure = engineStartError(error);
        throw failure instanceof Error ? failure : new Error(String(failure));
      }
    );
    return pending;
  }

  return {
    status() {
      return initialized ? 'ready' : pending || compiled ? 'loading' : 'idle';
    },
    module,
    sharedModule(): Promise<WebAssembly.Module | null> {
      if (options.engineKind === 'native') return Promise.resolve(null);
      if (compiled) return compiled;
      if (initialized || pending) return Promise.resolve(null);
      return module();
    },
    preload(input?: WasmAsyncInput): Promise<void> {
      if (options.engineKind === 'native') {
        initialized = true;
        return Promise.resolve();
      }
      if (initialized) return Promise.resolve();
      if (pending) return pending;
      if (typeof WebAssembly !== 'undefined' && input instanceof WebAssembly.Module) {
        compiled = Promise.resolve(input);
      }
      return initialize(input ?? defaultInput());
    },
    preloadFrom(source: Promise<WebAssembly.Module | null>): Promise<void> {
      if (options.engineKind === 'native') {
        initialized = true;
        void source.catch(() => {});
        return Promise.resolve();
      }
      if (initialized) return Promise.resolve();
      if (pending) return pending;
      return initialize(
        source.catch(() => null).then((input) => {
          if (input) {
            compiled = Promise.resolve(input);
            return input;
          }
          return defaultInput();
        })
      );
    },
    ensure(): void {
      if (initialized) return;
      if (options.engineKind === 'native') {
        initialized = true;
        return;
      }
      const bytes = readWasmSync(options.assetUrl());
      if (bytes) {
        memory = exportedMemory(options.initSync({ module: bytes }));
        initialized = true;
        return;
      }
      throw new Error(
        `${options.label} wasm is not initialized; await ${options.preloadName}() before first use ` +
          '(browser builds load the external wasm asset asynchronously)'
      );
    },
  };
}

