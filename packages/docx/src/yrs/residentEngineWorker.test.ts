import { afterEach, beforeAll, beforeEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { applyFrameDeltaOwned, decodeFrameDelta } from '../layout/render/frameDelta';
import { encodeDisplayListFrameExtras, loadRustDisplayListQueryEngine, loadedRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import type { ResidentSaveRecord } from './residentSave';
import { syntheticDocx } from './__fixtures__/previewChain';
import { structureKeptDocx } from './__fixtures__/structureKeptDocx';
import { isLayoutMetaV1, type LayoutMetaV1 } from './layoutMeta';
import type { Layout } from '../layout/pagination';
import { proposalRevisionPreview } from './proposals';
import { createYrsSession } from './index';
import { storiesDocx } from './__fixtures__/storiesDocx';
import { readSidebar, readOutlineHeadings } from './sidebarReads';
import { sidebarDocx } from './__fixtures__/sidebarDocx';
import { readResidentSearch } from './residentSearch';
import { findBodyMatches } from './findMatches';
import { createYrsInputPositionMap } from './inputPositionMap';
import { createYrsPositionProjection, yrsLocToProjectedDisplayPosition } from './yrsPositionProjection';
import { preloadEditWasm } from './wasm/index';
import * as editWasm from './wasm/index';
import { preloadOpcWasm } from '../wasm/opc';
import { extractEmbeddedFontFaces, getEmbeddedFontFaces } from '../utils/embeddedFonts';
import { PeerMetadataError } from './peerMetadata';
import { RESIDENT_WORKER_SILENCE_MS, ResidentEngineWorkerClient, type ResidentEngineWorkerPort } from './residentEngineWorkerClient';
import { createDocxCommandConnection } from './residentCommandConnection';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import type {
  DocxCommandEnvelope,
  DocxCommandEchoContext,
  DocxCommandFrame,
  DocxEditState,
  DocxCommandConnection,
  DocxCommandHooksFactory,
  DocxCommandInitRequest,
  DocxCommandPayloads,
} from './residentCommandProtocol';
import type { ResidentScheduler, SchedulerMessage } from './residentScheduler';
import type { DecodedFrameDelta, FramePageOperation } from '../layout/render/frameDelta';
import type { DisplayPage } from '../layout/render/displayList';
import type {
  DocxEditRequest,
  DocxContentControlsResult,
  DocxParagraphAnchor,
  DocxProposalInput,
  YrsResidentCaretRect,
  YrsResidentWorkerSnapshot,
} from './index';
import {
  RESIDENT_HOST_MODULE_WAIT_MS,
  type DocxEngineWorkerHostModule,
  type DocxEngineWorkerRequest,
  type ResidentEngineWorkerRequestWithoutId,
  type DocxEngineWorkerResponse,
  type DocxDocumentRead,
  type ResidentProposalOperation,
} from './residentEngineWorkerProtocol';
import type { EchoGlyphProvider } from './residentCommandViewProjection';
import type { SharedOutlineFaces } from './residentProgressiveFonts';
import { saveWarmupPolicy } from './saveWarmupPolicy';
import {
  SAVE_SEED_MAX_GROWTH,
  SAVE_SEED_MAX_SLICE_BYTES,
  SAVE_SEED_MIN_SLICE_BYTES,
  SAVE_SEED_SLICE_BYTES,
  nextPrimeByteBudget,
} from './residentEngineWorker';

let startWorker: (scope: unknown, canvas: unknown, harness: unknown, clock: unknown, fetch: unknown, decode: unknown, schedule: unknown, unschedule: unknown) => void;
const retireWorkerTimers: (() => void)[] = [];

interface WorkerEditCaches {
  fontRequirements: { version: string; layoutInput: string; requirementsJson: string } | null;
  completedLayout: { extras: string; layoutJson: string; headersFootersJson: string | undefined } | null;
}

afterEach(() => {
  for (const retire of retireWorkerTimers.splice(0)) retire();
});

function testScopedTimers() {
  const armed = new Set<ReturnType<typeof setTimeout>>();
  let retired = false;
  retireWorkerTimers.push(() => {
    retired = true;
    for (const handle of armed) globalThis.clearTimeout(handle);
    armed.clear();
  });
  return {
    schedule(callback: (...args: unknown[]) => void, ms?: number, ...args: unknown[]) {
      if (retired) return 0 as unknown as ReturnType<typeof setTimeout>;
      const handle = globalThis.setTimeout(() => {
        armed.delete(handle);
        callback(...args);
      }, ms);
      armed.add(handle);
      return handle;
    },
    unschedule(handle: ReturnType<typeof setTimeout>) {
      armed.delete(handle);
      globalThis.clearTimeout(handle);
    },
  };
}

beforeAll(async () => {
  const frameDelta = resolve(import.meta.dir, '../layout/render/frameDelta.ts');
  const scheduler = resolve(import.meta.dir, 'residentScheduler.ts');
  const modules: Record<string, string> = {
    './yrsSessionFacade': 'export const decodeDocxHostJson = () => { throw new Error("Unexpected source decode"); };',
    '../utils/embeddedFonts': `
      export const extractEmbeddedFontFaces = (...args) => testHarness.extractEmbeddedFontFaces(...args);
      export const getEmbeddedFontFaces = (...args) => testHarness.getEmbeddedFontFaces(...args);
    `,
    './residentEngineSession':
      `export const createResidentEngineSession = async (heapLimitBytes) => {
        await testHarness.preload();
        testHarness.sessionsCreated += 1;
        (testHarness.heapLimits ??= []).push(heapLimitBytes);
        return testHarness.createSession
          ? testHarness.createSession(heapLimitBytes)
          : testHarness.session;
      };`,
    './wasm/index': `
      export const preloadEditWasm = () => testHarness.preload();
      export const preloadEditWasmFrom = (source) => testHarness.preloadFrom(source);
      export const decodePackedFontFace = (...args) => testHarness.decodePackedFontFace(...args);
    `,
    '../docx/wasm': 'export const preloadOpcWasm = () => testHarness.preloadSave("opc");',
    '../docx/parseWasm': `
      export const preloadParseWasm = () => testHarness.preloadSave("parse");
      export const builtinTableStylesWire = () => '[]';
    `,
    './residentSaveWarmup': 'export const warmResidentSave = (yieldSave) => testHarness.warmSave(yieldSave);',
    '../../../../shared/glyphCache':
      'export class GlyphCache { constructor(options) { testHarness.glyphs = options.provider; testHarness.glyphCacheCreations += 1; } }',
    '../wasm/loadWasmAsset': 'export const WASM32_MEMORY_LIMIT_BYTES = 2 ** 32; export const wasmModuleMemories = () => testHarness.memories;',
    '../wasm/engineEdit': `
      export let engineKind = 'wasm';
      testHarness.setEngineKind = (kind) => { engineKind = kind; };
    `,
    './residentCommandViewProjection':
      'export const projectCommandEchoContext = (input) => testHarness.projectEchoContext?.(input);',
    '../layout/render/frameDelta': `
      export { applyFrameDelta, applyFrameDeltaOwned, retainedFramePageById } from ${JSON.stringify(frameDelta)};
      export const decodeFrameDelta = () => { testHarness.decodes += 1; return testHarness.delta; };
    `,
    './residentScheduler': `
      import { createResidentScheduler as create } from ${JSON.stringify(scheduler)};
      export const createResidentScheduler = (host) => {
        const scheduler = create(host);
        testHarness.scheduler = scheduler;
        const submit = scheduler.submit;
        scheduler.submit = (message) => { testHarness.messages.push(message); submit(message); };
        return scheduler;
      };
    `,
    '../layout/render/canvasBackend': `
      export const rasterizeDisplayPageToBackBuffer = (...args) => testHarness.rasterize(...args);
      export const presentOffscreenPageBackBuffer = (...args) => testHarness.present(...args);
      export const presentOffscreenPageBackBufferWithCaret = (...args) => testHarness.presentCaret(...args);
      export const releaseOffscreenPageCanvas = (...args) => testHarness.release(...args);
    `,
  };
  const result = await Bun.build({
    entrypoints: [resolve(import.meta.dir, 'docxWorker.browser.ts')],
    target: 'bun',
    format: 'iife',
    plugins: [
      {
        name: 'isolated-worker-dependencies',
        setup(build) {
          build.onLoad({ filter: /\/docxWorker\.browser\.ts$/ }, () => ({
            contents: "import { startWorker } from './residentEngineWorker';\nstartWorker(self);\n",
            loader: 'ts',
          }));
          build.onLoad({ filter: /\/rustDisplayList\.ts$/ }, () => ({
            contents: `
              export const encodeDisplayListFrameExtras = (...args) => testHarness.encodeDisplayListFrameExtras(...args);
              export const loadRustDisplayListQueryEngine = () => testHarness.loadRustDisplayListQueryEngine();
              export const loadedRustDisplayListQueryEngine = () => testHarness.loadedRustDisplayListQueryEngine();
            `,
            loader: 'js',
          }));
          build.onLoad({ filter: /\/residentEngineWorker\.ts$/ }, ({ path }) => ({
            contents: `${readFileSync(path, 'utf8')}\ntestHarness.installCommands = setResidentCommandHooksFactory; testHarness.pendingPages = pendingOffscreenPageIds; testHarness.saveWarmupState = () => ({ attempts: typeof saveWarmupAttempts === 'undefined' ? 0 : saveWarmupAttempts, active: typeof saveWarmup !== 'undefined' && saveWarmup !== null, finished: typeof saveWarmupFinished !== 'undefined' && saveWarmupFinished, record: editorSaves, saveDelayMs: typeof saveWarmupStats === 'undefined' ? null : saveWarmupStats.saveDelayMs }); testHarness.editCaches = () => ({ fontRequirements, completedLayout }); testHarness.seedEditCaches = (caches) => { fontRequirements = caches.fontRequirements; completedLayout = caches.completedLayout; };
              testHarness.outlineFaces = () => sharedOutlineFaces;`,
            loader: 'ts',
          }));
          build.onResolve({ filter: /.*/ }, ({ path, importer }) =>
            (/\/(?:residentEngineWorker|tableStyleOptions)\.ts$/.test(importer) ||
              (importer.endsWith('/residentCommandFrame.ts') && path === '../layout/render/frameDelta')) && path in modules
              ? { path, namespace: 'worker-test' }
              : undefined
          );
          build.onLoad({ filter: /.*/, namespace: 'worker-test' }, ({ path }) => ({
            contents: modules[path],
            loader: 'js',
          }));
        },
      },
    ],
  });
  if (!result.success) throw new AggregateError(result.logs, 'Worker test bundle failed');
  startWorker = new Function(
    'self',
    'OffscreenCanvas',
    'testHarness',
    'performance',
    'fetch',
    'createImageBitmap',
    'setTimeout',
    'clearTimeout',
    await result.outputs[0].text()
  ) as typeof startWorker;
}, 30_000);

class Surface {
  pixels: string | null = null;
  constructor(public width = 1, public height = 1) {}
  getContext(_kind: string) {
    return { drawImage: (source: Surface) => { this.pixels = source.pixels; } };
  }
  transferToImageBitmap(): ImageBitmap {
    const bitmap = new Surface(this.width, this.height);
    bitmap.pixels = this.pixels;
    this.pixels = null;
    return bitmap as unknown as ImageBitmap;
  }
  close() { this.pixels = null; }
}

function worker() {
  let nextId = 0;
  let frameEpoch = 0;
  const replies = new Map<number, (reply: DocxEngineWorkerResponse) => void>();
  const answered: number[] = [];
  const transfers = new Map<number, Transferable[]>();
  const surfaces = new Map<string, Surface>();
  const scope = {
    onmessage: (_event: { data: DocxEngineWorkerRequest | DocxEngineWorkerHostModule }) => {},
    onmessageerror: null as (() => void) | null,
    postMessage(reply: DocxEngineWorkerResponse, transfer: Transferable[] = []) {
      transfers.set(reply.id, transfer);
      answered.push(reply.id);
      replies.get(reply.id)?.(reply);
      replies.delete(reply.id);
    },
  };
  const harness = {
    encodeDisplayListFrameExtras, loadRustDisplayListQueryEngine, loadedRustDisplayListQueryEngine,
    extractEmbeddedFontFaces, getEmbeddedFontFaces,
    createSession: null as ((heapLimitBytes?: number) => Promise<ResidentEngineSession>) | null,
    installCommands: null as ((factory: DocxCommandHooksFactory) => void) | null,
    scheduler: null as ResidentScheduler | null,
    messages: [] as SchedulerMessage[],
    decodes: 0,
    commandText: null as string | null,
    pendingPages: null as Set<string> | null,
    projectEchoContext: null as ((input: { glyphs: EchoGlyphProvider; layout: { frame: { frameEpoch: number } } }) => DocxCommandEchoContext) | null,
    failImageDecode: false,
    imageDecodes: 0,
    resolvedImages: [] as unknown[],
    async fetchImage(source: string) { return { blob: async () => new Blob([source]) }; },
    async decodeImage(_blob?: Blob) {
      harness.imageDecodes += 1;
      if (harness.failImageDecode) throw new Error('unsupported image');
      return new Surface() as unknown as ImageBitmap;
    },
    updateListeners: new Set<(update: Uint8Array) => void>(),
    emitUpdate() {
      for (const listener of harness.updateListeners) listener(new Uint8Array([8, 9]));
    },
    now: () => performance.now(),
    initializations: 0,
    glyphCacheCreations: 0,
    clearFontCalls: 0,
    fontIds: [] as number[],
    loadedStates: [] as Uint8Array[],
    loadedMediaSources: [] as string[],
    partialDocuments: [] as boolean[],
    sessionsCreated: 0,
    wasmReady: false,
    failWarm: null as Error | null,
    decodePackedFontFace: mock((_bytes: Uint8Array, _codec: string, _dict?: Uint8Array, _maxOutput?: number) => ({
      font: new Uint8Array([0, 1, 0, 0]), payload: new Uint8Array([7, 8]),
    })),
    preloadBlock: null as Promise<void> | null,
    preloadInputs: [] as (WebAssembly.Module | undefined)[],
    preloadSave: mock(async (_module: string) => {}),
    warmSave: mock(async (yieldSave: () => Promise<void>) => {
      await yieldSave();
      await yieldSave();
    }),
    setEngineKind: null as ((kind: 'wasm' | 'native') => void) | null,
    saveWarmupState: null as (() => { attempts: number; active: boolean; finished: boolean; record: ResidentSaveRecord; saveDelayMs: number | null }) | null,
    editCaches: null as (() => WorkerEditCaches) | null,
    seedEditCaches: null as ((caches: WorkerEditCaches) => void) | null,
    outlineFaces: null as (() => SharedOutlineFaces) | null,
    async preloadFrom(source: Promise<WebAssembly.Module | null>): Promise<void> {
      await harness.preload((await source) ?? undefined);
    },
    async preload(input?: WebAssembly.Module): Promise<void> {
      harness.preloadInputs.push(input);
      await harness.preloadBlock;
      if (harness.failWarm) {
        const error = harness.failWarm;
        harness.failWarm = null;
        throw error;
      }
      if (!harness.wasmReady) {
        harness.initializations += 1;
        harness.wasmReady = true;
      }
    },
    delta: null as DecodedFrameDelta | null,
    caret: null as YrsResidentCaretRect | null,
    displayWindows: [] as [number, number][],
    retainBuiltPages: [] as boolean[],
    windowedIncrementalBuilds: [] as boolean[],
    directBatches: [] as boolean[],
    rasterized: [] as number[],
    buffers: [] as Surface[],
    releaseCalls: [] as Array<{ pages: number[]; expectedFrameEpoch: number }>,
    releaseSuperseded: false,
    presented: [] as number[],
    failRaster: null as number | null,
    failPresent: null as number | null,
    memories: [{ label: 'docx-edit', bufferBytes: 65536, liveBytes: 100, peakBytes: 100, failedAllocationBytes: 0 }],
    session: {
      initializeComments() {},
      primeSaveSeedStates: mock(() => true),
      primeSaveSeedStatesSlice: mock((_paragraphs: number, _inflated: number, _bytes: number) => 0),
      primeLastSliceCost: mock(() => 0),
      partGeometry: () => [],
      proposalEngine: { version: () => 'v' },
      geometryReader: { storyIds: () => ['body'] },
      markProjectionStories(_stories: readonly string[]) {},
      loadState(state: Uint8Array) {
        harness.loadedStates.push(state);
      },
      loadMediaSources(json: string) {
        harness.loadedMediaSources.push(json);
      },
      loadNoteSeparators(_state: Uint8Array) {},
      setPartialDocument(partial: boolean) {
        harness.partialDocuments.push(partial);
      },
      setDisplayWindow(start: number, end: number) {
        harness.displayWindows.push([start, end]);
      },
      setDisplayRetainBuiltPages(retain: boolean) {
        harness.retainBuiltPages.push(retain);
      },
      setWindowedIncrementalBuilds(enabled: boolean) {
        harness.windowedIncrementalBuilds.push(enabled);
      },
      setDirectBatches(enabled: boolean) {
        harness.directBatches.push(enabled);
      },
      directBatchesApplied() {
        return 0;
      },
      clearFonts() {
        harness.clearFontCalls += 1;
        harness.fontIds = [];
      },
      registerFont(_bytes: Uint8Array) {
        const id = harness.fontIds.length;
        harness.fontIds.push(id);
        return id;
      },
      registerSubstituteFont(_base: number, _family: string) {
        const id = harness.fontIds.length;
        harness.fontIds.push(id);
        return id;
      },
      layoutDocumentJson() {},
      layoutDocumentWithRegionsRetained() {},
      layoutDocumentWithRegionsAfterEdit() {},
      retainedHeadersFootersJson(): string | undefined {
        return undefined;
      },
      onUpdate(listener: (update: Uint8Array) => void) {
        harness.updateListeners.add(listener);
        return () => { harness.updateListeners.delete(listener); };
      },
      buildDisplayListFrame() {
        return new Uint8Array([frameEpoch]);
      },
      buildDisplayPagesFrame(pages: number[], _expectedFrameEpoch: number) {
        delta(pages.map((index) => index + 1));
        return new Uint8Array([frameEpoch]);
      },
      releaseDisplayPagesFrame(pages: number[], expectedFrameEpoch: number): Uint8Array | null {
        harness.releaseCalls.push({ pages, expectedFrameEpoch });
        if (harness.releaseSuperseded || expectedFrameEpoch !== frameEpoch) return null;
        delta(pages.map((index) => index + 1), false, 100, 3, pages);
        return new Uint8Array([frameEpoch]);
      },
      applyUpdate(_update: Uint8Array) {
        harness.releaseSuperseded = true;
      },
      setSelection() {},
      applyInput() {
        delta([1]);
        return new Uint8Array([frameEpoch]);
      },
      applyDelete() {
        delta([1]);
        return new Uint8Array([frameEpoch]);
      },
      residentDeletedUnits() {
        return 1;
      },
      residentCaretSnapshot() {
        return { frameEpoch, caretRect: harness.caret };
      },
      selection() {
        return null;
      },
      encodeStateVector() {
        return new Uint8Array([1]);
      },
      revisionCount(_excluding?: ReadonlySet<string>) {
        return 0;
      },
      destroy() {},
    },
    async rasterize(
      buffer: Surface,
      page: DisplayPage,
      options: { resolveImage?: (source: string) => unknown },
      dpr: number,
      zoom = 1
    ) {
      const id = page.pageIndex + 1;
      harness.rasterized.push(id);
      harness.buffers.push(buffer);
      for (const primitive of page.primitives) {
        if (primitive.kind === 'image') harness.resolvedImages.push(await options.resolveImage?.(primitive.relId));
      }
      if (harness.failRaster === id) {
        harness.failRaster = null;
        throw new Error('raster failed');
      }
      buffer.width = Math.ceil(page.width * dpr * zoom);
      buffer.height = Math.ceil(page.height * dpr * zoom);
      buffer.pixels = harness.commandText ?? `${id}:${page.width}`;
    },
    present(canvas: Surface, buffer: Surface) {
      if (!buffer.pixels) throw new Error('presented a detached buffer');
      const id = harness.commandText === null ? Number(buffer.pixels.split(':')[0]) : 1;
      if (harness.failPresent === id) {
        harness.failPresent = null;
        throw new Error('present failed');
      }
      harness.presented.push(id);
      canvas.pixels = buffer.pixels;
      canvas.width = buffer.width;
      canvas.height = buffer.height;
      buffer.pixels = null;
    },
    release(canvas: Surface) {
      canvas.width = 1;
      canvas.height = 1;
      canvas.pixels = null;
    },
    presentCaret(canvas: Surface, buffer: Surface, _stage: Surface, caret: { color: string }) {
      if (!buffer.pixels) throw new Error('caret used a detached buffer');
      harness.presented.push(Number(buffer.pixels.split(':')[0]));
      canvas.pixels = `${buffer.pixels}|caret:${caret.color}`;
      canvas.width = buffer.width;
      canvas.height = buffer.height;
    },
  };
  const timers = testScopedTimers();
  startWorker(scope, Surface, harness, { now: () => harness.now() },
    (source: string) => harness.fetchImage(source), (blob: Blob) => harness.decodeImage(blob),
    timers.schedule, timers.unschedule);
  function send(request: ResidentEngineWorkerRequestWithoutId) {
    const id = ++nextId;
    return new Promise<DocxEngineWorkerResponse>((resolve) => {
      replies.set(id, resolve);
      scope.onmessage({
        data: { ...request, id } as DocxEngineWorkerRequest,
      });
    });
  }
  function delta(
    upserts: number[],
    full = false,
    width = 100,
    pageCount = 3,
    unbuilt: number[] = []
  ) {
    const baseFrameEpoch = frameEpoch++;
    const operations: FramePageOperation[] = upserts.map((id) => ({
      kind: 'upsert',
      pageId: BigInt(id),
      pageIndex: id - 1,
      fingerprint: BigInt(frameEpoch),
      primitiveIds: new BigUint64Array(),
      page: {
        pageIndex: id - 1,
        width,
        height: 100,
        primitives: [],
        ...(unbuilt.includes(id - 1)
          ? { unbuilt: true, positionSpan: [id, id + 1] as [number, number] }
          : {}),
      },
    }));
    harness.delta = {
      protocolVersion: 1,
      full,
      frameEpoch,
      baseFrameEpoch,
      docEpoch: frameEpoch,
      layoutEpoch: frameEpoch,
      pageCount,
      operations,
      bytes: new Uint8Array(),
    };
  }
  return {
    scope,
    harness,
    surfaces,
    answered,
    transfers,
    send,
    delta,
    resetCalls() {
      harness.rasterized = [];
      harness.presented = [];
    },
    async bootstrap(
      pageCount = 3,
      { keepSurfaces = false, heapLimitBytes }: { keepSurfaces?: boolean; heapLimitBytes?: number } = {}
    ) {
      delta(Array.from({ length: pageCount }, (_, index) => index + 1), true, 100, pageCount);
      return send({
        type: 'bootstrap',
        expectedFrameEpoch: 0,
        extras: '',
        ...(keepSurfaces ? { keepSurfaces } : {}),
        ...(heapLimitBytes !== undefined ? { heapLimitBytes } : {}),
        snapshot: {
          clientId: 1,
          state: new Uint8Array(),
          fontsRevision: 0,
          fonts: [],
          renderInputs: [],
          measureInputs: [],
          layoutInput: '',
          layoutWithRegions: false,
          layoutRevision: 1,
          selection: null,
        },
      });
    },
    build(
      upserts: number[],
      width = 100,
      caret: YrsResidentCaretRect | null = null,
      displayWindow?: [number, number],
      retainBuiltPages?: boolean
    ) {
      delta(upserts, false, width);
      harness.caret = caret;
      return send({
        type: 'buildFrame',
        extras: '',
        expectedFrameEpoch: frameEpoch - 1,
        paintCaret: !!caret,
        displayWindow,
        ...(retainBuiltPages ? { retainBuiltPages } : {}),
      });
    },
    attach(active: number[], zoom = 1, color = '#000') {
      const pages = active
        .filter((id) => !surfaces.has(String(id)))
        .map((id) => {
          const canvas = new Surface();
          surfaces.set(String(id), canvas);
          return {
            pageId: String(id),
            canvas: canvas as unknown as OffscreenCanvas,
          };
        });
      return send({
        type: 'attachCanvases',
        pages,
        activePageIds: active.map(String),
        devicePixelRatio: 1,
        zoom,
        caretStyle: { color, width: 2 },
      });
    },
  };
}

function caret(page: number): YrsResidentCaretRect {
  return { pageIndex: page - 1, pageId: String(page), x: 5, y: 6, height: 12 };
}

const COMMAND_INIT: DocxCommandInitRequest = {
  session: 'resident-dispatch-test', incarnation: 1, epoch: 7, readOnly: false,
  fonts: [], layoutInput: '', layoutWithRegions: false, layoutRevision: 1, extras: '{}',
};

async function commandWorker(options: { heapLimitBytes?: number } = {}) {
  const w = worker();
  let terminated = false;
  const posted: DocxEngineWorkerRequest[] = [];
  const replies: DocxEngineWorkerResponse[] = [];
  const held: DocxEngineWorkerRequest[] = [];
  let holdEdits = false;
  const port: ResidentEngineWorkerPort = {
    onmessage: null, onerror: null, onmessageerror: null,
    postMessage(message) {
      if ('id' in message) posted.push(message);
      if (message.type === 'edit' && holdEdits) held.push(message);
      else w.scope.onmessage({ data: message });
    },
    terminate() { terminated = true; },
  };
  const post = w.scope.postMessage;
  w.scope.postMessage = (response, transfer) => {
    replies.push(response);
    post(response, transfer);
    port.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  };
  w.harness.commandText = 'Seed';
  Object.assign(w.harness.session, {
    openDocx: () => '{}',
    encodeState: () => new TextEncoder().encode(w.harness.commandText!),
    buildDisplayListFrame: (_extras: string, expected: number) => {
      w.delta([1], expected === 0, 100, 1);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
    applyInput: () => {
      w.delta([1], false, 100, 1);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
    applyDelete: () => {
      w.delta([1], false, 100, 1);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
  });
  w.harness.installCommands!((_engine, init) => {
    const selection = init.selection ?? null;
    const editState: DocxEditState = {
      readOnly: init.readOnly, toolbar: null, effectiveFormatting: null, storedMarks: null,
      canUndo: false, canRedo: false, hyperlink: null, tableContext: null,
    };
    return {
      preflight(command) {
        if (command.kind === 'setFontEnvironment') {
          return { status: 'ready', prepared: {
            command: { ...command, kind: 'setFontEnvironment', payload: command.payload as DocxCommandPayloads['setFontEnvironment'] },
            selection, range: null,
          } };
        }
        if (command.kind !== 'insertText' || !('text' in command.payload)) {
          return { status: 'refused', reason: 'invalid-payload' };
        }
        return {
          status: 'ready', prepared: {
            command: { ...command, kind: 'insertText', payload: { text: command.payload.text } },
            selection, range: null,
          },
        };
      },
      apply({ command }) {
        if (command.kind === 'setFontEnvironment') return { status: 'noop' };
        if (command.kind !== 'insertText') throw new Error('Unexpected test command');
        if (command.payload.text === 'throw') throw new Error('command apply failed');
        w.harness.commandText += command.payload.text;
        w.harness.emitUpdate();
        return { status: 'applied' };
      },
      selection: () => selection,
      editState: () => editState,
    };
  });
  const client = new ResidentEngineWorkerClient(port);
  await client.open(new Uint8Array([1]), options);
  return {
    w, client, posted, replies,
    get terminated() { return terminated; },
    holdEdits() { holdEdits = true; },
    crash() { port.onerror?.({ message: 'command worker crashed' } as ErrorEvent); },
    releaseEdits() {
      holdEdits = false;
      for (const message of held.splice(0)) w.scope.onmessage({ data: message });
    },
  };
}

function commandEnvelope(seq: number, text = '!'): DocxCommandEnvelope {
  return {
    session: COMMAND_INIT.session, incarnation: COMMAND_INIT.incarnation,
    basis: { epoch: COMMAND_INIT.epoch, version: 0 }, seq, kind: 'insertText', payload: { text },
  };
}

test('replacing worker fonts with no sliced faces releases decoded outlines', async () => {
  const { client, w } = await commandWorker();
  try {
    const source = { ref: { format: 1, index: 'index.json', indexSha256: '0'.repeat(64) }, urls: {} };
    await client.commandInit({ ...COMMAND_INIT, layoutInput: '{}', fonts: [Uint8Array.of(1, 2)],
      fontRegistrationSlots: { fontChains: {} }, progressiveFonts: [{ slot: 0, source }] });
    const cached = w.harness.outlineFaces!();
    cached.set('decoded face', Promise.resolve({ revision: 2,
      bytes: () => Uint8Array.of(1, 2, 3).buffer, ensureGlyphs: async () => 2, complete: () => false }));
    const ack = await client.edit({ ...commandEnvelope(1), kind: 'setFontEnvironment', payload: { faces: [], chains: {}, families: [] } });
    expect(ack.outcomes).toMatchObject([{ status: 'noop' }]);
    expect(cached.size).toBe(0);
    expect(w.harness.outlineFaces!().size).toBe(0);
  } finally { client.destroy(); }
});

test('a decode trap after replacing fonts is terminal even when another slice failed first', async () => {
  const { client, w, replies } = await commandWorker();
  const hash = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');
  const skeleton = Uint8Array.of(1);
  const core = Uint8Array.of(2);
  const entry = (file: string, bytes: Uint8Array) => ({ file, encodedLength: 1, byteLength: 1, sha256: hash(bytes) });
  const index = new TextEncoder().encode(JSON.stringify({ format: 1, skeleton: entry('skeleton.bin', skeleton),
    core: entry('core.bin', core), chunks: [] }));
  const assets = new Map([['index.json', index], ['skeleton.bin', skeleton], ['core.bin', core]]);
  const source = { ref: { format: 1, index: 'index.json', indexSha256: hash(index) },
    urls: Object.fromEntries([...assets.keys()].map(file => [file, `https://worker-fill-trap.example/${file}`])) };
  let skeletonFailed!: () => void;
  let coreDecoded!: () => void;
  let releaseCore!: () => void;
  const failed = new Promise<void>(resolve => { skeletonFailed = resolve; });
  const decoded = new Promise<void>(resolve => { coreDecoded = resolve; });
  const release = new Promise<void>(resolve => { releaseCore = resolve; });
  w.harness.fetchImage = async (input) => {
    const file = new URL(input).pathname.slice(1);
    if (file === 'core.bin') await release;
    return new Response(assets.get(file));
  };
  w.harness.decodePackedFontFace.mockImplementation(bytes => {
    if (bytes[0] === 1) {
      skeletonFailed();
      throw new Error('invalid skeleton');
    }
    coreDecoded();
    throw new WebAssembly.RuntimeError('unreachable');
  });
  try {
    await client.commandInit({ ...COMMAND_INIT, layoutInput: '{}', fonts: [Uint8Array.of(1, 2)],
      fontRegistrationSlots: { fontChains: {} }, progressiveFonts: [{ slot: 0, source, fill: true }] });
    await failed;
    await client.edit({ ...commandEnvelope(1), kind: 'setFontEnvironment', payload: { faces: [], chains: {}, families: [] } });
    releaseCore();
    await decoded;
    await new Promise<void>(resolve => setTimeout(resolve, 0));
    expect(replies).toContainEqual(expect.objectContaining({ id: 0, ok: false, terminal: true }));
  } finally { releaseCore(); client.destroy(); }
});

test('font decoding initializes the resident engine before open and transfers font and payload', async () => {
  const w = worker();
  const bytes = new Uint8Array([1, 2, 3]).buffer;
  const dict = new Uint8Array([4, 5]).buffer;
  const response = await w.send({ type: 'decodeFontFace', bytes, codec: 'woff2t+zstd', dict, maxOutput: 100 });
  expect(response.ok).toBe(true);
  if (!response.ok) throw new Error(response.error);
  expect(w.harness.initializations).toBe(1);
  expect(w.harness.sessionsCreated).toBe(0);
  expect(w.harness.decodePackedFontFace).toHaveBeenCalledWith(new Uint8Array(bytes), 'woff2t+zstd', new Uint8Array(dict), 100);
  expect(new Uint8Array(response.decodedFontFace!.font)).toEqual(new Uint8Array([0, 1, 0, 0]));
  expect(w.transfers.get(response.id)).toEqual([response.decodedFontFace!.font, response.decodedFontFace!.payload!]);
  const message = 'Font face is corrupt or uses a wrong dictionary';
  w.harness.decodePackedFontFace.mockImplementationOnce(() => { throw new Error(message); });
  const failure = await w.send({ type: 'decodeFontFace', bytes, codec: 'zstd' });
  expect(failure).toMatchObject({ ok: false, error: message, commandError: { name: 'Error', message } });
  expect(w.harness.sessionsCreated).toBe(0);
});

test('selection noop answers in one message whose frame carries the echo context, with no earlier context beside it', async () => {
  const arm = await commandWorker();
  const { client, w } = arm;
  const at = { story: 'body', paraId: 'p', offset: 1 };
  Object.assign(w.harness.session.geometryReader, {
    version: () => w.harness.session.proposalEngine.version(),
    hasStory: (story: string) => story === 'body',
    paragraphSpans: () => [{ paraId: 'p', length: 2 }],
    locateParagraph: () => ({ start: 0, end: 2 }),
    storySegments: () => [
      { kind: 'text', text: 'ab', attributes: {} },
      { kind: 'pilcrow', paraId: 'p', properties: {}, attributes: {} },
    ],
  });
  const state: DocxEditState = { readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
    canUndo: false, canRedo: false, hyperlink: null, tableContext: null };
  w.harness.installCommands!(() => ({
    preflight: command => ({ status: 'ready', prepared: {
      command: { ...command, kind: 'select', payload: { selection: { anchor: at, focus: at } } },
      selection: { anchor: at, focus: at }, range: null,
    } }),
    apply: () => ({ status: 'noop' }), selection: () => ({ anchor: at, focus: at }), editState: () => state,
  }));
  const page = { pageId: '1', pageIndex: 0 };
  const projected: number[] = [];
  w.harness.projectEchoContext = ({ layout }) => {
    projected.push(layout.frame.frameEpoch);
    return { page, frameEpoch: layout.frame.frameEpoch, layoutRevision: 1, serializedBytes: 100, text: 'ab',
      styleRuns: [], boundaries: [], selection: { anchorGrapheme: 1, focusGrapheme: 1 },
      damage: [{ page, rect: { x: 0, y: 0, width: 100, height: 20 },
        backgroundId: `${layout.frame.frameEpoch}:1:echo`, omittedPrimitiveIds: [] }],
      transform: [1, 0, 0, 1, 0, 0], shaping: 'simple-ltr', glyphs: {
        glyphSet: 'set', fontId: 1, size: 12, color: '#000', x: 0, y: 14, next: '', right: 100,
        device: { x: 0, y: 0, width: 100, height: 20 }, pixelRatio: 1,
      } };
  };
  try {
    const initial = await client.commandInit(COMMAND_INIT);
    projected.length = 0;
    let builds = 0;
    const build = w.harness.session.buildDisplayListFrame;
    w.harness.session.buildDisplayListFrame = (...args: Parameters<typeof build>) => {
      builds += 1;
      return build(...args);
    };
    w.harness.session.buildDisplayPagesFrame = (pages: number[]) => {
      builds += 1;
      const { docEpoch, layoutEpoch } = w.harness.delta!;
      w.delta(pages.map(index => index + 1), false, 100, 1);
      Object.assign(w.harness.delta!, { docEpoch, layoutEpoch });
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    };
    const answered: DocxEngineWorkerResponse[] = [];
    const post = w.scope.postMessage;
    w.scope.postMessage = (response, transfer) => {
      if (response.ok && (response.commandAck || response.commandFrame)) answered.push(response);
      post(response, transfer);
    };
    const ack = await client.edit({ ...commandEnvelope(1), kind: 'selectPoint', payload: {} });
    expect(answered).toHaveLength(1);
    expect(projected[0]).toBe(initial.frame.revision);
    expect(ack.frame?.coversThroughSeq).toBe(1);
    expect(ack.frame!.payload.echoContext).toMatchObject({ frameEpoch: initial.frame.revision, selection: { focusGrapheme: 1 } });
    expect(ack.echoContext).toBeUndefined();
    expect(builds).toBe(1);
  } finally { client.destroy(); }
});

async function selectionStepWorker() {
  const arm = await commandWorker();
  const { w } = arm;
  const at = (seq: number) => ({ story: 'body', paraId: 'p', offset: seq % 2 });
  Object.assign(w.harness.session.geometryReader, {
    version: () => w.harness.session.proposalEngine.version(),
    hasStory: (story: string) => story === 'body',
    paragraphSpans: () => [{ paraId: 'p', length: 2 }],
    locateParagraph: () => ({ start: 0, end: 2 }),
    storySegments: () => [
      { kind: 'text', text: 'ab', attributes: {} },
      { kind: 'pilcrow', paraId: 'p', properties: {}, attributes: {} },
    ],
  });
  const state: DocxEditState = { readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
    canUndo: false, canRedo: false, hyperlink: null, tableContext: null };
  let selected = { anchor: at(0), focus: at(0) };
  w.harness.installCommands!(() => ({
    preflight: command => ({ status: 'ready', prepared: {
      command: { ...command, kind: 'select', payload: { selection: { anchor: at(command.seq), focus: at(command.seq) } } },
      selection: { anchor: at(command.seq), focus: at(command.seq) }, range: null,
    } }),
    apply: ({ command }) => {
      selected = { anchor: at(command.seq), focus: at(command.seq) };
      return { status: 'noop' };
    },
    selection: () => selected, editState: () => state,
  }));
  const initial = await arm.client.commandInit(COMMAND_INIT);
  w.harness.session.buildDisplayPagesFrame = (pages: number[]) => {
    const { docEpoch, layoutEpoch } = w.harness.delta!;
    w.delta(pages.map(index => index + 1), false, 100, 1);
    Object.assign(w.harness.delta!, { docEpoch, layoutEpoch });
    return new Uint8Array([w.harness.delta!.frameEpoch]);
  };
  const step = (seq: number) => arm.client.edit({ ...commandEnvelope(seq), kind: 'extendSelection', payload: {
    page: { pageId: '1', pageIndex: 0 }, x: 20, y: 10, frameEpoch: initial.frame.revision, layoutRevision: 1,
    clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  } });
  return { ...arm, step, settle: () => new Promise<void>(resolve => setTimeout(resolve, 50)) };
}

test('a drag selection step leaves the scheduler stamps, earlier stamped work and the layout caches alone', async () => {
  const arm = await selectionStepWorker();
  const { w } = arm;
  try {
    await arm.settle();
    const scheduler = w.harness.scheduler!;
    const caches: WorkerEditCaches = {
      fontRequirements: { version: 'v', layoutInput: '{}', requirementsJson: '[]' },
      completedLayout: { extras: '{}', layoutJson: '{}', headersFootersJson: undefined },
    };
    w.harness.seedEditCaches!(caches);
    const stamps = { version: scheduler.version, generation: scheduler.generation };
    await arm.step(1);
    await arm.settle();
    expect(w.harness.messages.at(-1)).not.toMatchObject({ mutates: true });
    expect({ version: scheduler.version, generation: scheduler.generation }).toEqual(stamps);
    const outcome = new Promise<'ran' | 'cancelled'>((resolve) => scheduler.schedule({
      kind: 'pageBuild', version: stamps.version, generation: stamps.generation,
      onStale: () => 'cancel', cancel: () => resolve('cancelled'),
      run: () => { resolve('ran'); return 'done'; },
    }));
    expect(await outcome).toBe('ran');
    expect(w.harness.editCaches!()).toEqual(caches);
  } finally { arm.client.destroy(); }
});

test('a drag selection step answers main with one message carrying the selection and no frame geometry', async () => {
  const arm = await selectionStepWorker();
  try {
    await arm.settle();
    for (const seq of [1, 2, 3]) {
      const before = arm.replies.length;
      await arm.step(seq);
      await arm.settle();
      const answered = arm.replies.slice(before).filter(reply => !(reply.ok && reply.progress !== undefined));
      expect(answered.map(reply => reply.ok && reply.commandFrame ? 'commandFrame' : reply.ok && reply.commandAck ? 'commandAck' : 'other'),
        `replies to selection step ${seq}`).toHaveLength(1);
      const [only] = answered;
      expect(JSON.stringify(only)).toContain('"selection"');
      expect(Object.keys(only!.ok && only!.commandFrame ? only!.commandFrame.frame.payload : {})).not.toContain('geometry');
      expect(only!.ok && only!.commandAck?.frame?.payload.geometry).toBeFalsy();
    }
  } finally { arm.client.destroy(); }
});

test('command raster scale sizes the initial bitmaps before presentation', async () => {
  const { client, w } = await commandWorker();
  try {
    const initial = await client.commandInit({ ...COMMAND_INIT, rasterScale: 2 } as DocxCommandInitRequest);
    const pages = initial.frame.payload.stagedPresentation!.pages;
    expect(pages.map(({ bitmap }) => [bitmap.width, bitmap.height])).toEqual([[200, 200]]);
    expect(w.harness.rasterized).toEqual([1]);
  } finally { client.destroy(); }
});

test('command raster scale repaints every window page in one viewport frame', async () => {
  const { client, w } = await commandWorker();
  Object.assign(w.harness.session, {
    buildDisplayListFrame(_extras: string, expected: number) {
      w.delta([1, 2, 3], expected === 0, 100.25, 3);
      return Uint8Array.of(w.harness.delta!.frameEpoch);
    },
  });
  try {
    const initial = await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 3], rasterScale: 1 } as DocxCommandInitRequest);
    const frames: DocxCommandFrame[] = [];
    client.onFrame((candidate) => frames.push(candidate));
    w.resetCalls();
    await client.requestViewport({ start: 0, end: 3, frameEpoch: initial.frame.revision, rasterScale: 2 } as Parameters<typeof client.requestViewport>[0]);
    expect(frames).toHaveLength(1);
    expect(frames[0]!.payload.stagedPresentation!.pages.map(({ page, bitmap }) => [page.pageIndex, bitmap.width, bitmap.height]))
      .toEqual([[0, 201, 200], [1, 201, 200], [2, 201, 200]]);
    expect(w.harness.rasterized).toEqual([1, 2, 3]);
  } finally { client.destroy(); }
});

test('command raster scale preserves pixels when rounded window sizes match', async () => {
  const { client, w } = await commandWorker();
  Object.assign(w.harness.session, {
    buildDisplayPagesFrame(pages: number[]) {
      w.delta(pages.map((index) => index + 1), false, 100, 1);
      return Uint8Array.of(w.harness.delta!.frameEpoch);
    },
  });
  try {
    const initial = await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1], rasterScale: 1.001 } as DocxCommandInitRequest);
    const frames: DocxCommandFrame[] = [];
    client.onFrame((candidate) => frames.push(candidate));
    w.resetCalls();
    await client.requestViewport({ start: 0, end: 1, frameEpoch: initial.frame.revision, rasterScale: 1.002 } as Parameters<typeof client.requestViewport>[0]);
    expect(frames).toHaveLength(1);
    expect(frames[0]!.payload.stagedPresentation!.pages).toEqual([]);
    expect(w.harness.rasterized).toEqual([]);
  } finally { client.destroy(); }
});

test('command echo refreshes its scale when rounded page dimensions stay equal', async () => {
  const { client, w } = await commandWorker();
  const page = { pageId: '1', pageIndex: 0 };
  const rect = { x: 40, y: 400, width: 100, height: 20 };
  const build = (full: boolean) => {
    w.delta(full ? [1] : [], full, 816, 1);
    for (const operation of w.harness.delta!.operations) {
      if (operation.kind === 'upsert') operation.page.height = 1056;
    }
    return Uint8Array.of(w.harness.delta!.frameEpoch);
  };
  Object.assign(w.harness.session, {
    buildDisplayListFrame: (_extras: string, expected: number) => build(expected === 0),
    buildDisplayPagesFrame: () => build(false),
  });
  w.harness.projectEchoContext = ({ glyphs, layout }) => ({
    page, frameEpoch: layout.frame.frameEpoch, layoutRevision: 1, serializedBytes: 900, text: 'AA',
    styleRuns: [], boundaries: [0, 1, 2].map((utf16) => ({ utf16, grapheme: utf16, caret: rect })),
    selection: { anchorGrapheme: 2, focusGrapheme: 2 }, transform: [1, 0, 0, 1, 0, 0],
    damage: [{ page, rect, backgroundId: 'background', omittedPrimitiveIds: [] }], shaping: 'simple-ltr',
    glyphs: { glyphSet: 'set', fontId: 1, size: 12, color: '#000', x: 40, y: 414, next: '', right: 140,
      device: { x: 50, y: 500, width: 125, height: 25 }, pixelRatio: glyphs.pixelRatio },
  });
  try {
    const initial = await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1], rasterScale: 1.25 });
    const original = initial.frame.payload.stagedPresentation!.pages[0]!;
    expect([original.bitmap.width, original.bitmap.height]).toEqual([1020, 1320]);
    expect(initial.frame.payload.echoContext!.glyphs!.pixelRatio).toBe(1.25);
    const frames: DocxCommandFrame[] = [];
    client.onFrame((candidate) => frames.push(candidate));
    w.resetCalls();
    await client.requestViewport({ start: 0, end: 1, frameEpoch: initial.frame.revision, rasterScale: 1.2499 });
    expect(frames).toHaveLength(1);
    expect(frames[0]!.payload.echoContext?.glyphs?.pixelRatio).toBe(1.2499);
    const refreshed = frames[0]!.payload.stagedPresentation!.pages[0]!;
    expect([refreshed.bitmap.width, refreshed.bitmap.height]).toEqual([1020, 1320]);
    expect(refreshed.backgrounds).toHaveLength(1);
    expect(w.harness.rasterized).toEqual([1, 1]);
    w.harness.projectEchoContext = null;
    await client.requestViewport({ start: 0, end: 1, frameEpoch: frames[0]!.revision, rasterScale: 1.25 });
    expect(frames).toHaveLength(2);
    expect(frames[1]!.payload.echoContext).toBeUndefined();
    expect(frames[1]!.payload.stagedPresentation!.pages).toHaveLength(1);
    expect(frames[1]!.payload.stagedPresentation!.pages[0]!.backgrounds).toBeUndefined();
    expect(w.harness.rasterized).toEqual([1, 1, 1]);
    w.resetCalls();
    await client.requestViewport({ start: 0, end: 1, frameEpoch: frames[1]!.revision, rasterScale: 1.25 });
    expect(frames).toHaveLength(3);
    expect(frames[2]!.payload.stagedPresentation!.pages).toEqual([]);
    expect(w.harness.rasterized).toEqual([]);
  } finally { client.destroy(); }
});

function replaceCommandDocument(client: ResidentEngineWorkerClient) {
  return client.bootstrap({
    clientId: 1, state: new Uint8Array(), selection: null,
    fonts: [], fontsRevision: 0, renderInputs: [], measureInputs: [],
    layoutInput: '', layoutWithRegions: false, layoutRevision: 2,
  }, '{}');
}

async function nativeCommandWorker(withHeader = false, withImage = false) {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(
    import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'
  ))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(
    import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'
  ))));
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
  ));
  parts.set('_rels/.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
  ));
  parts.set('word/document.xml', toBytes(
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p><w:sectPr>${withHeader ? '<w:headerReference w:type="default" r:id="rIdHeader"/>' : ''}</w:sectPr></w:body></w:document>`
  ));
  if (withHeader) {
    parts.set('[Content_Types].xml', toBytes(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'
    ));
    parts.set('word/_rels/document.xml.rels', toBytes(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>'
    ));
    parts.set('word/header1.xml', toBytes(
      '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:p w14:paraId="00000002"><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>'
    ));
  }
  if (withImage) {
    const fixture = resolve(import.meta.dir, '__fixtures__/seed-parity/images/word');
    parts.set('word/document.xml', new Uint8Array(readFileSync(resolve(fixture, 'document.xml'))));
    parts.set('word/_rels/document.xml.rels', new Uint8Array(readFileSync(resolve(fixture, '_rels/document.xml.rels'))));
    parts.set('word/media/image1.png', new Uint8Array(Buffer.from(readFileSync(resolve(fixture, 'media/image1.png.base64'), 'utf8'), 'base64')));
    parts.set('[Content_Types].xml', toBytes(new TextDecoder().decode(parts.get('[Content_Types].xml')!)
      .replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>')));
  }
  const w = worker();
  const engines: ResidentEngineSession[] = [];
  let updateListeners = 0;
  w.harness.createSession = async (heapLimitBytes) => {
    const engine = await createResidentEngineSession(heapLimitBytes);
    engines.push(engine);
    return {
      ...engine,
      onUpdate(listener) {
        updateListeners += 1;
        const release = engine.onUpdate(listener);
        return () => { updateListeners -= 1; release(); };
      },
      buildDisplayListFrame(extras, epoch) {
        const frame = engine.buildDisplayListFrame(extras, epoch);
        w.harness.delta = decodeFrameDelta(frame);
        return frame;
      },
    };
  };
  w.harness.installCommands!((engine, init) => {
    const selection = () => {
      const current = engine.selection();
      return current ? { anchor: current.anchor, focus: current.head } : null;
    };
    return {
      preflight(command) {
        if (command.kind !== 'insertText' || !('text' in command.payload)) {
          return { status: 'refused', reason: 'invalid-payload' };
        }
        return {
          status: 'ready', prepared: {
            command: { ...command, kind: 'insertText', payload: { text: command.payload.text } },
            selection: selection(), range: null,
          },
        };
      },
      apply({ command }) {
        if (command.kind !== 'insertText') throw new Error('Unexpected test command');
        engine.applyInput(command.payload.text, engine.residentCaretSnapshot().frameEpoch);
        return { status: 'applied' };
      },
      selection,
      editState: () => ({
        readOnly: init.readOnly, toolbar: null, effectiveFormatting: null, storedMarks: null,
        canUndo: false, canRedo: false, hyperlink: null, tableContext: null,
      }),
    };
  });
  expect((await w.send({ type: 'open', bytes: rezipPartsToArrayBuffer(parts) })).ok).toBe(true);
  const read = engines[0]!.proposalEngine.readParagraphs({ view: 'accepted' });
  if (!read.ok) throw new Error(read.failure.message);
  const point = { story: 'body', paraId: read.paragraphs[0]!.paraId, offset: 4 };
  const init: DocxCommandInitRequest = {
    ...COMMAND_INIT,
    fonts: [new Uint8Array(readFileSync(resolve(
      import.meta.dir, '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
    )))],
    layoutInput: JSON.stringify({
      bodyStory: 'body', regions: { sections: [{
        sectionId: 'main', properties: {},
        ...(withHeader ? { headerFooterRefs: { headerDefault: 'rIdHeader' } } : {}),
      }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
    }),
    layoutWithRegions: true,
    selection: { anchor: point, focus: point },
  };
  const snapshot = (): YrsResidentWorkerSnapshot => ({
    clientId: 1, state: engines.at(-1)!.encodeState(), selection: engines.at(-1)!.selection(),
    fonts: init.fonts, fontsRevision: 0, renderInputs: [], measureInputs: [],
    layoutInput: init.layoutInput, layoutWithRegions: true, layoutRevision: 2,
  });
  return { w, engines, init, snapshot, get updateListeners() { return updateListeners; } };
}

test('worker save reports kept paragraphs and omits the report after undo', async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(
    import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'
  ))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(
    import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'
  ))));
  const engine = await createResidentEngineSession();
  const w = worker();
  w.harness.createSession = async () => engine;
  try {
    expect(await w.send({ type: 'open', bytes: structureKeptDocx().buffer })).toMatchObject({ ok: true });
    const target = engine.geometryReader.paragraphs('body').find(paragraph => paragraph.text.startsWith('Target'))!;
    engine.clearFormatting({ story: 'body', start: { paraId: target.paraId, offset: 0 }, end: { paraId: target.paraId, offset: 6 } });
    expect(await w.send({ type: 'save', comments: [] })).toMatchObject({
      ok: true,
      saved: expect.any(ArrayBuffer),
      saveReport: { keptUnchanged: { structure: 1, paragraphs: [expect.objectContaining({
        part: 'word/document.xml', ordinal: 1, text: 'TargetPlace', scope: 'paragraph', dropped: ['w:smartTag'],
      })] } },
    });

    expect(engine.undo()).toBe(true);
    const saved = await w.send({ type: 'save', comments: [] });
    expect(saved).toMatchObject({ ok: true, saved: expect.any(ArrayBuffer) });
    expect(saved).not.toHaveProperty('saveReport');
  } finally {
    engine.destroy();
  }
}, 15_000);

test('d0_replacement_command_edit_saves_native_package_and_reopens', async () => {
  const { w, engines, init, snapshot } = await nativeCommandWorker();
  let reopened: ResidentEngineSession | undefined;
  try {
    expect((await w.send({ type: 'commandInit', request: init })).ok).toBe(true);
    expect(await w.send({ type: 'edit', command: commandEnvelope(1, 'old') }))
      .toMatchObject({ ok: true, commandAck: { version: 1 } });
    const replacement = await w.send({
      type: 'bootstrap', snapshot: snapshot(), extras: '{}', expectedFrameEpoch: 0,
    });
    expect(replacement).toMatchObject({
      ok: true, commandInitial: { epoch: 8, version: 0, throughSeq: 0 },
    });
    expect(engines).toHaveLength(2);
    expect(await w.send({
      type: 'edit', command: { ...commandEnvelope(1, '!'), basis: { epoch: 8, version: 0 } },
    })).toMatchObject({
      ok: true, commandAck: { version: 1, outcomes: [{ seq: 1, status: 'applied' }] },
    });
    const saved = await w.send({ type: 'save', comments: [] });
    expect(saved.ok).toBe(true);
    if (!saved.ok || !saved.saved) throw new Error('Expected a saved native package');
    reopened = await createResidentEngineSession();
    reopened.openDocx(new Uint8Array(saved.saved));
    const read = reopened.proposalEngine.readParagraphs({ view: 'accepted' });
    expect(read.ok).toBe(true);
    if (!read.ok) throw new Error(read.failure.message);
    expect(read.paragraphs.map(({ text }) => text)).toEqual(['Seedold!']);
  } finally {
    reopened?.destroy();
    for (const engine of engines) engine.destroy();
  }
}, 15_000);

test('d0_replacement_save_preserves_restored_header_and_new_body_edits', async () => {
  const { w, engines, init, snapshot } = await nativeCommandWorker(true);
  let reopened: ResidentEngineSession | undefined;
  try {
    expect((await w.send({ type: 'commandInit', request: init })).ok).toBe(true);
    engines[0]!.applyRawOps('hf:rIdHeader', [{ op: 'insert', index: 0, text: 'Edited ' }]);
    expect(engines[0]!.geometryReader.paragraphs('hf:rIdHeader').map(({ text }) => text))
      .toEqual(['Edited Header']);
    expect(await w.send({
      type: 'bootstrap', snapshot: snapshot(), extras: '{}', expectedFrameEpoch: 0,
    })).toMatchObject({ ok: true, commandInitial: { epoch: 8, version: 0 } });
    expect(engines).toHaveLength(2);
    expect(engines[1]!.geometryReader.paragraphs('hf:rIdHeader').map(({ text }) => text))
      .toEqual(['Edited Header']);
    expect(await w.send({
      type: 'edit', command: { ...commandEnvelope(1, '!'), basis: { epoch: 8, version: 0 } },
    })).toMatchObject({
      ok: true, commandAck: { version: 1, outcomes: [{ seq: 1, status: 'applied' }] },
    });
    const saved = await w.send({ type: 'save', comments: [] });
    expect(saved.ok).toBe(true);
    if (!saved.ok || !saved.saved) throw new Error('Expected a saved native package');
    reopened = await createResidentEngineSession();
    reopened.openDocx(new Uint8Array(saved.saved));
    expect(reopened.geometryReader.paragraphs('body').map(({ text }) => text)).toEqual(['Seed!']);
    expect(reopened.geometryReader.paragraphs('hf:rIdHeader').map(({ text }) => text))
      .toEqual(['Edited Header']);
  } finally {
    reopened?.destroy();
    for (const engine of engines) engine.destroy();
  }
}, 15_000);

test('d0_drain_destroy_defers_native_cleanup_and_free_once', async () => {
  const nativeCreate = editWasm.createEditSession;
  const rawSessions: ReturnType<typeof nativeCreate>[] = [];
  const create = spyOn(editWasm, 'createEditSession').mockImplementation((...args) => {
    const raw = nativeCreate(...args);
    rawSessions.push(raw);
    return raw;
  });
  const engines: ResidentEngineSession[] = [];
  try {
    const arm = await nativeCommandWorker();
    engines.push(...arm.engines);
    const engine = engines[0]!;
    const raw = rawSessions[0]!;
    const clear = spyOn(raw, 'clear_update_event_observation');
    const free = spyOn(raw, 'free');
    let updates = 0;
    try {
      const release = engine.onUpdate(() => {
        updates += 1;
        release();
        engine.destroy();
        engine.destroy();
      });
      engine.applyRawOps('body', [{ op: 'insert', index: 0, text: 'Edited ' }]);
      expect(updates).toBe(1);
      expect(clear).not.toHaveBeenCalled();
      expect(free).not.toHaveBeenCalled();
      engine.destroy();
      await Promise.resolve();
      expect(clear).toHaveBeenCalledTimes(1);
      expect(clear.mock.results[0]!.type).toBe('return');
      expect(free).toHaveBeenCalledTimes(1);
      expect(free.mock.results[0]!.type).toBe('return');
      release();
      engine.destroy();
      await Promise.resolve();
      expect(clear).toHaveBeenCalledTimes(1);
      expect(free).toHaveBeenCalledTimes(1);
    } finally {
      engine.destroy();
      clear.mockRestore();
      free.mockRestore();
    }
  } finally {
    for (const engine of engines) engine.destroy();
    create.mockRestore();
  }
}, 15_000);

test('d0_command_proposal_snapshots_survive_init_and_replacement_without_update_capture', async () => {
  const arm = await nativeCommandWorker();
  const { w, engines, init, snapshot } = arm;
  try {
    expect(await w.send({ type: 'proposal', operation: { kind: 'snapshot' } }))
      .toMatchObject({ ok: false, error: 'Document worker has not laid out its document' });
    expect((await w.send({
      type: 'bootstrap', opened: true, snapshot: snapshot(), extras: '{}', expectedFrameEpoch: 0,
    })).ok).toBe(true);
    expect(arm.updateListeners).toBe(1);
    expect((await w.send({ type: 'commandInit', request: init })).ok).toBe(true);
    expect(arm.updateListeners).toBe(0);
    expect(await w.send({ type: 'proposal', operation: { kind: 'snapshot' } }))
      .toMatchObject({ ok: true, proposal: { updates: [], mirror: { proposals: { entries: [] } } } });
    expect((await w.send({
      type: 'bootstrap', snapshot: snapshot(), extras: '{}', expectedFrameEpoch: 0,
    })).ok).toBe(true);
    expect(await w.send({ type: 'proposal', operation: { kind: 'snapshot' } }))
      .toMatchObject({ ok: true, proposal: { updates: [], mirror: { proposals: { entries: [] } } } });
    expect(arm.updateListeners).toBe(0);
  } finally {
    for (const engine of engines) engine.destroy();
  }
}, 15_000);

test('d0_command_edits_skip_legacy_update_capture', async () => {
  const { client, w } = await commandWorker();
  const applyInput = w.harness.session.applyInput;
  w.harness.session.applyInput = () => {
    w.harness.emitUpdate();
    return applyInput();
  };
  try {
    const legacy = await client.bootstrap({
      clientId: 1, state: new Uint8Array(), selection: null,
      fonts: [], fontsRevision: 0, renderInputs: [], measureInputs: [],
      layoutInput: '', layoutWithRegions: false, layoutRevision: 1,
    }, '{}', { opened: true });
    expect(w.harness.updateListeners.size).toBe(1);
    w.harness.caret = caret(1);
    const point = { story: 'body', paraId: 'p1', offset: 0 };
    const edited = await client.applyInput('legacy', { anchor: point, head: point }, legacy.caret.frameEpoch);
    expect(edited).toMatchObject({ applied: true, updates: [new Uint8Array([8, 9])] });
    await client.commandInit(COMMAND_INIT);
    expect(await client.edit(commandEnvelope(1))).toMatchObject({ version: 1, throughSeq: 1 });
    expect(w.harness.updateListeners.size).toBe(0);
    await replaceCommandDocument(client);
    expect(await client.edit({ ...commandEnvelope(1), basis: { epoch: 8, version: 0 } }))
      .toMatchObject({ version: 1, throughSeq: 1 });
    expect(w.harness.updateListeners.size).toBe(0);
  } finally {
    client.destroy();
  }
}, 15_000);

test('command_lazy_pages_and_remote_updates_repaint_at_same_coverage_without_full_frame_requests', async () => {
  for (const background of [false, true]) {
    const arm = await commandWorker();
    const { client, w } = arm;
    const layouts: string[] = [];
    const layoutInput = JSON.stringify({
      measured: [], retainOnly: true, workerOwned: { bodyStory: 'body' },
    });
    let relayoutPages = false;
    function frameBytes(): Uint8Array {
      const delta = w.harness.delta!;
      const keys = ['pageIndex', 'width', 'height', 'primitives', 'unbuilt', 'positionSpan'];
      const u32 = (value: number): number[] => {
        const bytes = new Uint8Array(4);
        new DataView(bytes.buffer).setUint32(0, value, true);
        return [...bytes];
      };
      const encode = (value: number | boolean | readonly number[]): number[] => {
        if (typeof value === 'boolean') return [value ? 2 : 1];
        if (typeof value === 'number') {
          const bytes = new Uint8Array(8);
          new DataView(bytes.buffer).setFloat64(0, value, true);
          return [5, ...bytes];
        }
        const body = value.flatMap((item) => encode(item));
        return [7, ...u32(body.length), ...u32(value.length), ...body];
      };
      const payloads = delta.operations.map((operation) => {
        if (operation.kind !== 'upsert') throw new Error('Expected a page upsert');
        const values: Array<number | boolean | readonly number[]> = [
          operation.pageIndex, operation.page.width, operation.page.height, [],
          ...(operation.page.unbuilt ? [true, operation.page.positionSpan!] : []),
        ];
        const body = values.flatMap((value, index) => [...u32(index), ...encode(value)]);
        return [8, ...u32(body.length), ...u32(values.length), ...body];
      });
      const strings = [...u32(keys.length), ...keys.flatMap((key) => {
        const bytes = new TextEncoder().encode(key);
        return [...u32(bytes.length), ...bytes];
      })];
      const stringsOffset = 80 + 48 * payloads.length;
      const dataOffset = Math.ceil((stringsOffset + strings.length) / 8) * 8;
      const sizes = payloads.map((payload, index) => index === payloads.length - 1
        ? payload.length : Math.ceil(payload.length / 8) * 8);
      const bytes = new Uint8Array(dataOffset + sizes.reduce((total, size) => total + size, 0));
      const view = new DataView(bytes.buffer);
      bytes.set([0x46, 0x44, 0x56, 0x31]);
      view.setUint16(4, 1, true);
      view.setUint16(6, 80, true);
      view.setUint32(8, bytes.length, true);
      view.setUint32(12, delta.full ? 1 : 0, true);
      for (const [offset, value] of [[16, delta.docEpoch], [24, delta.layoutEpoch],
        [32, delta.frameEpoch], [40, delta.full ? 0 : delta.baseFrameEpoch]] as const) {
        view.setBigUint64(offset, BigInt(value), true);
      }
      for (const [offset, value] of [[48, delta.pageCount], [52, payloads.length], [56, 80],
        [60, stringsOffset], [64, strings.length], [68, dataOffset]] as const) view.setUint32(offset, value, true);
      bytes.set(strings, stringsOffset);
      let payloadOffset = dataOffset;
      delta.operations.forEach((operation, index) => {
        if (operation.kind !== 'upsert') throw new Error('Expected a page upsert');
        const offset = 80 + index * 48;
        bytes[offset] = 1;
        view.setUint32(offset + 4, operation.pageIndex, true);
        view.setBigUint64(offset + 8, operation.pageId, true);
        view.setBigUint64(offset + 16, operation.fingerprint, true);
        view.setUint32(offset + 28, payloadOffset, true);
        view.setUint32(offset + 32, payloadOffset, true);
        view.setUint32(offset + 36, payloads[index]!.length, true);
        bytes.set(payloads[index]!, payloadOffset);
        payloadOffset += sizes[index]!;
      });
      return bytes;
    }
    Object.assign(w.harness.session, {
      layoutDocumentJson(input: string) { layouts.push(input); relayoutPages = true; },
      buildDisplayListFrame(_extras: string, expected: number) {
        const lazy = expected === 0 || relayoutPages;
        relayoutPages = false;
        w.delta(lazy ? [1, 2] : [1], expected === 0, 100, 2, lazy ? [1] : []);
        return frameBytes();
      },
      buildDisplayPagesFrame(pages: number[], _expected: number) {
        w.delta(pages.map((index) => index + 1), false, 100, 2);
        return frameBytes();
      },
    });
    const applyUpdate = w.harness.session.applyUpdate;
    w.harness.session.applyUpdate = (update: Uint8Array) => {
      applyUpdate(update);
      w.harness.commandText += new TextDecoder().decode(update);
    };
    const connection = await createDocxCommandConnection(client, COMMAND_INIT);
    const installed: DocxCommandFrame[] = [];
    const retired: number[] = [];
    const remaining: string[][] = [];
    const applied: number[] = [];
    const queued: Array<() => void> = [];
    let retained: ReturnType<typeof applyFrameDeltaOwned> | null = null;
    const surface = new Surface();
    const session = createDocxWorkerEditSession<Uint8Array, string>({
      source: new Uint8Array([1]), connection, enqueue(callback) { queued.push(callback); },
      echo: {
        paint() {}, drop() {},
        present(frame, done, pending) {
          for (const bytes of [...(frame.payload.pageFrames ?? []), frame.payload.frame]) {
            const delta = decodeFrameDelta(bytes);
            expect(delta.baseFrameEpoch).toBe(delta.full ? 0 : retained!.frameEpoch);
            expect(applied).not.toContain(delta.frameEpoch);
            retained = applyFrameDeltaOwned(retained, delta);
            applied.push(delta.frameEpoch);
          }
          installed.push(frame);
          retired.push(done.length);
          remaining.push(pending.map(({ value }) => value));
          const page = frame.payload.stagedPresentation!.pages.find(({ page }) => page.pageId === '1');
          if (page) surface.getContext('2d').drawImage(page.bitmap as unknown as Surface);
        },
      },
      recovery: { reopen: () => Promise.reject(new Error('Unexpected recovery')) },
    });
    try {
      const ticket = session.submit('insertText', { text: 'pending' }, { echo: 'pending' });
      let acknowledged = false;
      let presented = false;
      void ticket.ack.then(() => { acknowledged = true; });
      void ticket.presented.then(() => { presented = true; });
      expect(retained!.pages[1]!.page.unbuilt).toBe(true);
      await client.attachCanvases([{ pageId: '1', canvas: surface as unknown as OffscreenCanvas }],
        ['1'], 1, 1, { color: '#000', width: 1 });
      const built = await client.buildPages([1], installed[0]!.revision, false, background);
      expect(installed).toHaveLength(2);
      expect(built?.frame.buffer).toBe(installed[1]!.payload.frame);
      expect(retained!.pages[1]!.page.unbuilt).not.toBe(true);
      expect(installed[1]).toMatchObject({ coversThroughSeq: 0, baseRevision: installed[0]!.revision });
      await client.applyRemoteUpdate(new TextEncoder().encode(' remote'));
      expect(installed).toHaveLength(3);
      expect(installed[2]).toMatchObject({ coversThroughSeq: 0, baseRevision: installed[1]!.revision });
      expect(installed[2]!.revision).toBeGreaterThan(installed[1]!.revision);
      expect(surface.pixels).toBe('Seed remote');
      expect(layouts).toEqual([COMMAND_INIT.layoutInput, layoutInput, layoutInput]);
      expect(session.state).toMatchObject({ version: 0, throughSeq: 0, presentedThroughSeq: 0 });
      expect(retired).toEqual([0, 0, 0]);
      expect(remaining.slice(1)).toEqual([['pending'], ['pending']]);
      await Promise.resolve();
      expect(acknowledged).toBe(false);
      expect(presented).toBe(false);
      expect(arm.posted.filter(({ type }) => type === 'requestFullFrame' || type === 'edit')).toEqual([]);
      expect(arm.replies.filter((response) => response.ok && response.commandFrame)).toHaveLength(2);
      expect(await client.checkpoint()).toMatchObject({
        state: new TextEncoder().encode('Seed remote'), version: 0, throughSeq: 0,
      });
      const blocked = deferred();
      const entered = deferred();
      w.harness.scheduler!.submit({ lane: 'interactive', run: async () => {
        entered.resolve();
        await blocked.promise;
      } });
      await entered.promise;
      const base = retained!.frameEpoch;
      const replyStart = arm.replies.length;
      const updated = client.applyRemoteUpdate(new TextEncoder().encode(' combined'));
      const pages = client.buildPages([1], base, false, background);
      const admission = deferred();
      const waiting = deferred();
      w.harness.scheduler!.submit({ lane: 'interactive', run: async () => {
        waiting.resolve();
        await admission.promise;
      } });
      while (queued.length) queued.shift()!();
      expect(arm.posted.at(-1)?.type).toBe('edit');
      blocked.resolve();
      await waiting.promise;
      expect(installed).toHaveLength(3);
      expect(arm.replies.slice(replyStart)).toEqual([]);
      expect(w.harness.commandText).toBe('Seed remote');
      expect(acknowledged).toBe(false);
      expect(presented).toBe(false);
      admission.resolve();
      await ticket.ack;
      expect(await ticket.presented).toBe('presented');
      await updated;
      const combined = await pages;
      const returned = arm.replies.slice(replyStart).flatMap((response) => response.ok
        ? response.commandAck?.frame ? [response.commandAck.frame]
          : response.commandFrame ? [response.commandFrame.frame] : [] : []);
      expect(returned).toHaveLength(3);
      expect(returned.map(({ coversThroughSeq }) => coversThroughSeq)).toEqual([1, 1, 1]);
      expect(returned.map(({ revision, baseRevision }) => [revision, baseRevision])).toEqual([
        [base + 2, base], [base + 3, base + 2], [base + 4, base + 3],
      ]);
      expect(returned[0]!.payload.pageFrames).toHaveLength(1);
      expect(returned.slice(1).map(({ payload }) => payload.pageFrames)).toEqual([undefined, undefined]);
      const preceding = decodeFrameDelta(returned[0]!.payload.pageFrames![0]!);
      const builtPages = decodeFrameDelta(returned[0]!.payload.frame);
      expect([preceding.frameEpoch, preceding.baseFrameEpoch]).toEqual([base + 1, base]);
      expect([builtPages.frameEpoch, builtPages.baseFrameEpoch]).toEqual([base + 2, base + 1]);
      expect(preceding.operations.map(({ pageId }) => pageId)).toEqual([1n, 2n]);
      expect(preceding.operations[1]).toMatchObject({ kind: 'upsert', page: { unbuilt: true } });
      expect(builtPages.operations.map(({ pageId }) => pageId)).toEqual([2n]);
      expect(installed.slice(3)).toEqual(returned);
      expect(applied).toEqual(Array.from({ length: base + 4 }, (_, index) => index + 1));
      expect(new Set(applied).size).toBe(applied.length);
      expect(combined?.frame.buffer).toBe(returned[2]!.payload.frame);
      expect(retained!.pages[1]!.page.unbuilt).not.toBe(true);
      expect(retired).toEqual([0, 0, 0, 1, 0, 0]);
      expect(remaining.slice(3)).toEqual([[], [], []]);
      expect(layouts).toEqual([COMMAND_INIT.layoutInput, layoutInput, layoutInput, layoutInput, layoutInput]);
      expect(surface.pixels).toBe('Seed remotepending combined');
      expect(session.state).toMatchObject({ version: 1, throughSeq: 1, presentedThroughSeq: 1 });
      expect(arm.posted.filter(({ type }) => type === 'requestFullFrame')).toEqual([]);
      expect(await client.checkpoint()).toMatchObject({
        state: new TextEncoder().encode('Seed remotepending combined'), version: 1, throughSeq: 1,
      });
    } finally {
      await session.dispose();
      client.destroy();
    }
  }
}, 15_000);

test('command_applied_edit_with_queued_pages_emits_preceding_display_list_frame', async () => {
  for (const full of [false, true]) {
    const arm = await commandWorker();
    const { client, w } = arm;
    const blocked = deferred();
    const entered = deferred();
    try {
      const initial = await client.commandInit(COMMAND_INIT);
      const frames: Array<{ kind: string; delta: DecodedFrameDelta }> = [];
      Object.assign(w.harness.session, {
        buildDisplayListFrame(_extras: string, expected: number) {
          expect(expected).toBe(w.harness.delta!.frameEpoch);
          w.delta(frames.length && !full ? [1] : [1, 2], full, 100, 2, frames.length ? [] : [1]);
          frames.push({ kind: 'list', delta: w.harness.delta! });
          return new Uint8Array([w.harness.delta!.frameEpoch]);
        },
        buildDisplayPagesFrame(pages: number[], expected: number) {
          expect(pages).toEqual([1]);
          expect(expected).toBe(w.harness.delta!.frameEpoch);
          w.delta([2], false, 100, 2);
          frames.push({ kind: 'pages', delta: w.harness.delta! });
          return new Uint8Array([w.harness.delta!.frameEpoch]);
        },
      });
      w.harness.scheduler!.submit({ lane: 'interactive', run: async () => {
        entered.resolve();
        await blocked.promise;
      } });
      await entered.promise;
      const pages = client.buildPages([1], initial.frame.revision);
      const edit = client.edit(commandEnvelope(1));
      blocked.resolve();
      const ack = await edit;
      await pages;
      expect(ack).toMatchObject({ version: 1, throughSeq: 1, outcomes: [{ seq: 1, status: 'applied' }] });
      expect(w.harness.commandText).toBe('Seed!');
      expect(arm.posted.filter(({ type }) => type === 'commandUpdate' || type === 'requestFullFrame')).toEqual([]);
      expect(frames.map(({ kind }) => kind)).toEqual(['list', 'pages', 'list']);
      const preceding = frames[0]!.delta;
      const builtPages = frames[1]!.delta;
      expect(ack.frame).toMatchObject({ coversThroughSeq: 1, revision: builtPages.frameEpoch });
      expect(ack.frame!.payload.pageFrames).toHaveLength(1);
      expect(new Uint8Array(ack.frame!.payload.pageFrames![0]!)).toEqual(new Uint8Array([preceding.frameEpoch]));
      expect(new Uint8Array(ack.frame!.payload.frame)).toEqual(new Uint8Array([builtPages.frameEpoch]));
      expect(preceding.full).toBe(full);
      expect(builtPages.full).toBe(false);
      expect(preceding.baseFrameEpoch).toBe(initial.frame.revision);
      expect(builtPages.baseFrameEpoch).toBe(preceding.frameEpoch);
      expect(ack.frame!.baseRevision).toBe(full ? undefined : preceding.baseFrameEpoch);
      const clean = await client.buildPages([1], frames.at(-1)!.delta.frameEpoch);
      expect(frames.map(({ kind }) => kind)).toEqual(['list', 'pages', 'list', 'pages']);
      expect(clean?.pageFrames).toBeUndefined();
    } finally {
      blocked.resolve();
      client.destroy();
    }
  }
}, 15_000);

test.each(['commandUpdate', 'buildPages'] as const)(
  '%s frame rendering serializes canvas replay', async (kind) => {
    const { client, w } = await commandWorker();
    const paint = deferred();
    const entered = deferred();
    const attaching = deferred();
    try {
      const initial = await client.commandInit(COMMAND_INIT);
      const surface = new Surface();
      await client.attachCanvases([{ pageId: '1', canvas: surface as unknown as OffscreenCanvas }],
        ['1'], 1, 1, { color: '#000', width: 1 });
      w.harness.session.buildDisplayPagesFrame = () => {
        w.delta([1], false, 100, 1);
        return new Uint8Array([w.harness.delta!.frameEpoch]);
      };
      w.resetCalls();
      const rasterize = w.harness.rasterize;
      let rasterCalls = 0;
      w.harness.rasterize = async (...args) => {
        rasterCalls += 1;
        if (rasterCalls === 1) {
          entered.resolve();
          await paint.promise;
        }
        await rasterize(...args);
      };
      const framed = kind === 'commandUpdate'
        ? client.applyRemoteUpdate(new Uint8Array([7]))
        : client.buildPages([0], initial.frame.revision);
      await entered.promise;
      const scheduler = w.harness.scheduler!;
      const submit = scheduler.submit;
      scheduler.submit = (message) => submit({ ...message,
        run: () => { attaching.resolve(); return message.run(); },
      });
      const attached = client.attachCanvases([], ['1'], 1, 2, { color: '#000', width: 1 });
      scheduler.submit = submit;
      await attaching.promise;
      expect(rasterCalls).toBe(1);
      expect(surface.pixels).toBe('Seed');
      paint.resolve();
      await framed;
      await attached;
      expect(rasterCalls).toBe(2);
      expect(w.harness.presented).toEqual([1]);
      expect(surface.pixels).toBe('Seed');
      expect(surface.width).toBe(200);
      expect(client.hasFailed()).toBe(false);
    } finally {
      paint.resolve();
      client.destroy();
    }
  }, 15_000
);

test('d0_real_client_round_trips_init_edit_checkpoint_full_frame_and_error', async () => {
  const arm = await commandWorker();
  const { client, w } = arm;
  try {
    const initial = await client.commandInit(COMMAND_INIT);
    expect(initial).toMatchObject({ epoch: 7, version: 0, throughSeq: 0, selection: null });
    const decodes = w.harness.decodes;
    const edited = await client.edit(commandEnvelope(1));
    expect(edited).toMatchObject({ version: 1, throughSeq: 1, outcomes: [{ seq: 1, status: 'applied' }] });
    expect(w.harness.commandText).toBe('Seed!');
    expect(w.harness.decodes - decodes).toBe(1);
    expect(edited.frame).toMatchObject({ revision: w.harness.delta!.frameEpoch, baseRevision: initial.frame.revision });
    expect(await client.checkpoint()).toEqual({
      state: new TextEncoder().encode('Seed!'), epoch: 7, version: 1, throughSeq: 1,
    });
    const full = await client.requestFullFrame();
    expect(full.frame).toMatchObject({ coversThroughSeq: 1 });
    expect(full.frame).not.toHaveProperty('baseRevision');
    await expect(client.edit(commandEnvelope(2, 'throw'))).rejects.toMatchObject({
      name: 'CommandOutcomeUnknown', refusal: { seq: 2 },
    });
    expect(arm.posted.map(({ type }) => type)).toEqual([
      'open', 'commandInit', 'edit', 'checkpoint', 'requestFullFrame', 'edit',
    ]);
  } finally {
    client.destroy();
  }
}, 15_000);

test('d2c_command_image_decode_failure_preserves_initial_and_edit_frames', async () => {
  const { client, w } = await commandWorker();
  const build = (w.harness.session as unknown as ResidentEngineSession).buildDisplayListFrame;
  Object.assign(w.harness.session, {
    buildDisplayListFrame(extras: string, expected: number) {
      const bytes = build(extras, expected);
      w.harness.delta = { ...w.harness.delta!, operations: w.harness.delta!.operations.map((operation): FramePageOperation =>
        operation.kind === 'upsert' ? { ...operation, page: { ...operation.page, primitives: [
          { kind: 'image', relId: 'data:image/unsupported;base64,AA==', x: 0, y: 0, w: 10, h: 10 },
          { kind: 'image', relId: 'data:image/unsupported;base64,AA==', x: 10, y: 0, w: 10, h: 10 },
        ] } } : operation) };
      return bytes;
    },
  });
  w.harness.failImageDecode = true;
  try {
    const initial = await client.commandInit(COMMAND_INIT);
    expect(initial.frame.payload.stagedPresentation?.pages).toHaveLength(1);
    const ack = await client.edit(commandEnvelope(1));
    expect(ack.outcomes).toMatchObject([{ seq: 1, status: 'applied' }]);
    expect(ack.frame?.payload.stagedPresentation?.pages).toHaveLength(1);
    expect(w.harness.imageDecodes).toBe(2);
    expect(w.harness.resolvedImages).toEqual([null, null, null, null]);
  } finally {
    client.destroy();
  }
});

test('d2c_command_edit_stages_only_the_damaged_visible_page', async () => {
  const { client, w } = await commandWorker();
  Object.assign(w.harness.session, {
    buildDisplayListFrame(_extras: string, expected: number) {
      w.delta(expected === 0 ? [1, 2, 3, 4, 5] : [1], expected === 0, 100, 5);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
  });
  try {
    const initial = await client.commandInit(COMMAND_INIT);
    expect(initial.frame.payload.stagedPresentation?.pages.map(({ page }) => page.pageId)).toEqual(['1', '2', '3']);
    w.resetCalls();
    const ack = await client.edit(commandEnvelope(1));
    expect(w.harness.rasterized).toEqual([1]);
    expect(ack.frame?.payload.stagedPresentation?.pages.map(({ page }) => page.pageId)).toEqual(['1']);
  } finally {
    client.destroy();
  }
});

test('d2c_command_staging_consumes_damage_and_prunes_deleted_pages', async () => {
  const { client, w } = await commandWorker();
  Object.assign(w.harness.session, {
    buildDisplayListFrame(_extras: string, expected: number) {
      w.delta(expected === 0 ? [1, 2, 3, 4, 5] : [1], true, 100, expected === 0 ? 5 : 1);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
  });
  try {
    await client.commandInit(COMMAND_INIT);
    expect([...w.harness.pendingPages!]).toEqual(['4', '5']);
    await client.edit(commandEnvelope(1));
    expect([...w.harness.pendingPages!]).toEqual([]);
  } finally {
    client.destroy();
  }
});

test.each(['window', 'requested', 'active'] as const)(
  'd2c_command_stages_all_nine_damaged_%s_pages', async (visibility) => {
    const { client, w, replies } = await commandWorker();
    const pages = Array.from({ length: 9 }, (_, index) => index);
    const pageIds = pages.map((index) => index + 1);
    Object.assign(w.harness.session, {
      buildDisplayListFrame(_extras: string, expected: number) {
        w.delta(expected === 0 ? [...pageIds, 10, 11] : [...pageIds, 11], expected === 0, 100, 11);
        return new Uint8Array([w.harness.delta!.frameEpoch]);
      },
      buildDisplayPagesFrame(indices: number[]) {
        w.delta(indices.map((index) => index + 1), false, 100, 11);
        return new Uint8Array([w.harness.delta!.frameEpoch]);
      },
    });
    try {
      const initial = await client.commandInit({ ...COMMAND_INIT,
        displayWindow: [0, visibility === 'window' ? 9 : 1],
      });
      if (visibility === 'requested') {
        await client.buildPages(pages, initial.frame.revision);
        const reply = replies.at(-1)!;
        expect(reply.ok ? reply.commandFrame?.frame.payload.stagedPresentation?.pages.map(({ page }) => page.pageId)
          : undefined).toEqual(pageIds.map(String));
      }
      if (visibility === 'active') {
        await client.attachCanvases(pageIds.map((id) => ({
          pageId: String(id), canvas: new Surface() as unknown as OffscreenCanvas,
        })), pageIds.map(String), 1, 1, { color: '#000', width: 1 });
      }
      w.resetCalls();
      const ack = await client.edit(commandEnvelope(1));
      expect(ack.frame?.coversThroughSeq).toBe(1);
      expect(ack.frame?.payload.stagedPresentation?.pages.map(({ page }) => page.pageId)).toEqual(pageIds.map(String));
      expect(w.harness.rasterized).toEqual(pageIds);
      expect([...w.harness.pendingPages!]).toEqual(['10', '11']);
    } finally {
      client.destroy();
    }
  }
);

test('d2c_declined_echo_stages_outside_window_caret_and_tracks_page_build_viewport', async () => {
  const { client, w } = await commandWorker();
  const paint = deferred();
  const entered = deferred();
  let edits = 0;
  Object.assign(w.harness.session, {
    buildDisplayListFrame(_extras: string, expected: number) {
      const ids = expected === 0 ? [1, 2, 3, 4, 5, 6] : ++edits === 1 ? [1, 6] : [1, 4, 6];
      const [start, end] = w.harness.displayWindows.at(-1)!;
      const unbuilt = ids.map((id) => id - 1).filter((index) =>
        (index < start || index >= end) && index !== w.harness.caret?.pageIndex);
      w.delta(ids, expected === 0, 100, 6, unbuilt);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
    buildDisplayPagesFrame(pages: number[]) {
      w.delta(pages.map((index) => index + 1), false, 100, 6);
      return new Uint8Array([w.harness.delta!.frameEpoch]);
    },
  });
  w.harness.caret = caret(1);
  try {
    await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1] });
    w.harness.caret = caret(6);
    w.resetCalls();
    const rasterize = w.harness.rasterize;
    w.harness.rasterize = async (...args) => {
      if (args[1].pageIndex === 5) {
        entered.resolve();
        await paint.promise;
      }
      await rasterize(...args);
    };
    let replied = false;
    const edit = client.edit(commandEnvelope(1)).then((ack) => { replied = true; return ack; });
    expect(await Promise.race([entered.promise.then(() => 'painting'), edit.then(() => 'reply')])).toBe('painting');
    expect(replied).toBe(false);
    paint.resolve();
    const ack = await edit;
    expect(ack.frame?.payload.echoContext).toBeUndefined();
    expect(ack.frame?.coversThroughSeq).toBe(1);
    expect(ack.frame?.payload.stagedPresentation?.pages.map(({ page }) => page.pageId)).toEqual(['6', '1']);
    expect(w.harness.rasterized).toEqual([6, 1]);
    await client.buildPages([3, 4], ack.frame!.revision);
    expect(w.harness.displayWindows.at(-1)).toEqual([3, 5]);
    w.resetCalls();
    const next = await client.edit(commandEnvelope(2));
    expect(next.frame?.payload.stagedPresentation?.pages.map(({ page }) => page.pageId)).toEqual(['6', '4']);
    expect(w.harness.rasterized).toEqual([6, 4]);
  } finally {
    paint.resolve();
    client.destroy();
  }
});

test('d2c_command_bitmap_is_staged_before_edit_reply', async () => {
  const { client, w } = await commandWorker();
  const paint = deferred();
  const entered = deferred();
  try {
    await client.commandInit(COMMAND_INIT);
    const surface = new Surface();
    await client.attachCanvases([{ pageId: '1', canvas: surface as unknown as OffscreenCanvas }],
      ['1'], 1, 1, { color: '#000', width: 2 });
    expect(surface.pixels).toBe('Seed');
    const rasterize = w.harness.rasterize;
    w.harness.rasterize = async (...args) => {
      entered.resolve();
      await paint.promise;
      await rasterize(...args);
    };
    let replied = false;
    const edit = client.edit(commandEnvelope(1)).then((ack) => { replied = true; return ack; });
    expect(await Promise.race([entered.promise.then(() => 'painting'), edit.then(() => 'reply')])).toBe('painting');
    expect(replied).toBe(false);
    expect(surface.pixels).toBe('Seed');
    paint.resolve();
    const ack = await edit;
    expect(ack).toMatchObject({ throughSeq: 1, version: 1 });
    expect(ack.frame?.payload.stagedPresentation).toBeDefined();
    const bitmap = ack.frame!.payload.stagedPresentation!.pages[0]!.bitmap;
    expect((bitmap as unknown as Surface).pixels).toBe('Seed!');
    expect(surface.pixels).toBe('Seed');
  } finally {
    paint.resolve();
    client.destroy();
  }
}, 15_000);

test('d0_replacement_fences_sent_and_queued_tickets_and_recreates_main_session', async () => {
  const arm = await commandWorker();
  const connection = await createDocxCommandConnection(arm.client, COMMAND_INIT);
  const queued: (() => void)[] = [];
  const options = {
    source: new Uint8Array([1]), connection,
    echo: { paint() {}, drop() {}, present() {} },
    recovery: { reopen: () => Promise.reject(new Error('Unexpected recovery')) },
    enqueue: (callback: () => void) => { queued.push(callback); },
    maxInFlight: 1,
  };
  const old = createDocxWorkerEditSession(options);
  let replacement: typeof old | undefined;
  function pump() {
    let remaining = 1024;
    while (queued.length) {
      if (--remaining < 0) throw new Error('Command queue did not drain');
      queued.shift()!();
    }
  }
  try {
    arm.holdEdits();
    const sent = old.submit('insertText', { text: 'old' });
    const waiting = old.submit('insertText', { text: 'queued' });
    pump();
    const flushed = old.flush();
    const frame = await replaceCommandDocument(arm.client);
    await expect(sent.ack).rejects.toMatchObject({ code: 'disposed' });
    await expect(waiting.ack).rejects.toMatchObject({ code: 'disposed' });
    await expect(flushed).rejects.toMatchObject({ code: 'disposed' });
    await expect(sent.presented).resolves.toBe('dropped');
    await expect(waiting.presented).resolves.toBe('dropped');
    expect(frame.commandInitial).toMatchObject({ epoch: 8, version: 0, throughSeq: 0 });
    await old.dispose();
    expect(arm.terminated).toBe(false);
    const next = await createDocxCommandConnection(arm.client, frame.commandInitial!);
    replacement = createDocxWorkerEditSession({ ...options, connection: next });
    arm.releaseEdits();
    expect(await arm.client.checkpoint()).toMatchObject({ epoch: 8, version: 0, throughSeq: 0 });
    expect(arm.w.harness.commandText).toBe('Seed');
    expect(arm.replies.find((reply) => reply.ok && reply.commandAck?.outcomes.some(({ reason }) =>
      reason === 'stale-epoch'))).toMatchObject({
      commandAck: { epoch: 8, version: 0, throughSeq: 0,
        outcomes: [{ seq: 1, status: 'refused', reason: 'stale-epoch', committed: false }] },
    });
    const ticket = replacement.submit('insertText', { text: 'new' });
    pump();
    await expect(ticket.ack).resolves.toMatchObject({ seq: 1, status: 'applied' });
    await expect(ticket.presented).resolves.toBe('presented');
    expect(replacement.state).toMatchObject({ epoch: 8, version: 1, throughSeq: 1 });
    expect(arm.w.harness.commandText).toBe('Seednew');
    expect(await arm.client.checkpoint()).toEqual({
      state: new TextEncoder().encode('Seednew'), epoch: 8, version: 1, throughSeq: 1,
    });
  } finally {
    await replacement?.dispose();
    await old.dispose();
    arm.client.destroy();
  }
}, 15_000);

test('d0_cached_initial_ack_is_bound_to_its_client_generation', async () => {
  const arm = await commandWorker();
  let older: DocxCommandConnection | undefined;
  let current: DocxCommandConnection | undefined;
  try {
    const initial = await arm.client.commandInit(COMMAND_INIT);
    const first = await replaceCommandDocument(arm.client);
    older = await createDocxCommandConnection(arm.client, first.commandInitial!);
    const second = await replaceCommandDocument(arm.client);
    current = await createDocxCommandConnection(arm.client, second.commandInitial!);
    for (const stale of [initial, first.commandInitial!]) {
      await expect(createDocxCommandConnection(arm.client, stale)).rejects.toMatchObject({ code: 'disposed' });
      expect(arm.terminated).toBe(false);
    }
    await older.client.dispose();
    expect(arm.terminated).toBe(false);
    expect(current.client.failure).toBeUndefined();
    expect(await current.client.call.edit({ ...commandEnvelope(1, 'current'), basis: { epoch: 9, version: 0 } }))
      .toMatchObject({ epoch: 9, throughSeq: 1, version: 1, outcomes: [{ seq: 1, status: 'applied' }] });
    await replaceCommandDocument(arm.client);
    expect(current.client.failure).toMatchObject({ code: 'disposed' });
    await current.client.dispose();
    expect(arm.terminated).toBe(false);
  } finally {
    await current?.client.dispose();
    await older?.client.dispose();
    arm.client.destroy();
  }
}, 15_000);

test('d0_cached_initial_ack_adoption_replays_recorded_worker_failure', async () => {
  const arm = await commandWorker();
  let connection: DocxCommandConnection | undefined;
  try {
    await arm.client.commandInit(COMMAND_INIT);
    const frame = await replaceCommandDocument(arm.client);
    const requests = arm.posted.length;
    arm.crash();
    connection = await createDocxCommandConnection(arm.client, frame.commandInitial!);
    expect(connection.client.failure).toMatchObject({ code: 'crash', message: expect.stringContaining('command worker crashed') });
    const failures: unknown[] = [];
    const off = connection.client.onFailure((failure) => { failures.push(failure); });
    expect(failures).toEqual([connection.client.failure]);
    expect(arm.posted).toHaveLength(requests);
    off();
    const recovering = deferred();
    const session = createDocxWorkerEditSession({
      source: new Uint8Array([1]), connection,
      echo: { paint() {}, drop() {}, present() {} },
      recovery: {
        reopen() {
          recovering.resolve();
          return Promise.reject(new Error('No replacement test worker'));
        },
      },
    });
    try {
      await recovering.promise;
      expect(arm.posted).toHaveLength(requests);
    } finally {
      await session.dispose();
    }
  } finally {
    await connection?.client.dispose();
    arm.client.destroy();
  }
}, 15_000);

test('d0_command_input_renews_scheduler_budget_and_idle_hold', async () => {
  const { client, w } = await commandWorker();
  try {
    await client.commandInit(COMMAND_INIT);
    let now = 2000;
    w.harness.now = () => now;
    const kinds = ['moveEmbed', 'insertText', 'select', 'replaceSelection', 'deleteBackward', 'deleteForward',
      'paragraphBreak', 'lineBreak', 'toggleMark', 'formatRange', 'clearFormatting', 'setParagraphAttrs', 'applyParagraphStyle'];
    for (const [index, kind] of kinds.entries()) {
      expect(w.harness.scheduler!.budget()).toBe(24);
      await client.edit({ ...commandEnvelope(index + 1), kind });
      expect(w.harness.scheduler!.budget()).toBe(8);
      expect(w.harness.messages.at(-1)).toMatchObject({ userInput: true, holdsIdleTasks: true });
      now += 1001;
    }
    await client.edit({ ...commandEnvelope(kinds.length + 1), kind: 'setReadOnly', payload: { readOnly: true } });
    expect(w.harness.scheduler!.budget()).toBe(24);
    expect(w.harness.messages.at(-1)).not.toHaveProperty('holdsIdleTasks');
  } finally {
    client.destroy();
  }
}, 15_000);

test('d0_command_host_rejects_legacy_mutations_without_changing_checkpoint', async () => {
  const { client, w } = await commandWorker();
  try {
    await client.commandInit(COMMAND_INIT);
    const before = await client.checkpoint();
    const point = { story: 'body', paraId: 'p1', offset: 0 };
    const snapshot: YrsResidentWorkerSnapshot = {
      clientId: 1, state: new Uint8Array([1]), selection: null, fonts: [], fontsRevision: 0,
      renderInputs: [], measureInputs: [], layoutInput: '', layoutWithRegions: false, layoutRevision: 1,
    };
    const requests: ResidentEngineWorkerRequestWithoutId[] = [
      { type: 'applyInput', text: 'legacy', selection: { anchor: point, head: point },
        expectedFrameEpoch: 0, profile: false, paintCaret: false },
      { type: 'applyDelete', direction: 'backward', count: 1, selection: { anchor: point, head: point },
        expectedFrameEpoch: 0, profile: false, paintCaret: false },
      { type: 'applyUpdate', update: new Uint8Array([1]), selection: null },
      { type: 'syncUpdate', update: new Uint8Array([1]), stateVector: new Uint8Array([1]) },
      { type: 'sync', snapshot, extras: '{}', expectedFrameEpoch: 0, paintCaret: false },
      { type: 'bootstrap', opened: true, snapshot, extras: '{}', expectedFrameEpoch: 0 },
      { type: 'proposal', operation: { kind: 'setStates', request: {
        expectVersion: 'v', expectPreviewVersion: 0, changes: [],
      } } },
    ];
    for (const request of requests) {
      expect(await w.send(request)).toMatchObject({
        ok: false, error: 'Legacy mutations are unavailable in a worker command session',
      });
    }
    expect(w.harness.releaseSuperseded).toBe(false);
    expect(w.harness.loadedStates).toEqual([]);
    expect(await client.checkpoint()).toEqual(before);
    expect(await client.edit(commandEnvelope(1))).toMatchObject({ version: 1, throughSeq: 1 });
    const legacy = worker();
    await legacy.bootstrap();
    void legacy.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null });
    expect(await legacy.build([])).toMatchObject({ ok: true });
    expect(legacy.harness.releaseSuperseded).toBe(true);
  } finally {
    client.destroy();
  }
}, 15_000);

function deferred() {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}

test.each([false, true])(
  'a background page batch yields and returns ordered frames once with editModule=%s',
  async (hostModule) => {
    const w = worker();
    await w.bootstrap(9);
    w.harness.now = () => 0;
    const calls: number[][] = [];
    Object.assign(w.harness.session, {
      buildDisplayPagesFrame(pages: number[]) {
        calls.push(pages);
        const bytes = w.harness.session.applyInput();
        w.harness.delta = { ...w.harness.delta!, pageCount: 9 };
        if (hostModule && calls.length === 1) {
          w.scope.onmessage({ data: { type: 'editModule', module: null } });
        }
        return bytes;
      },
    });
    const response = await w.send({
      type: 'buildPages', pages: Array.from({ length: 9 }, (_, index) => index),
      expectedFrameEpoch: 1, paintCaret: false, background: true,
    });
    expect(response.ok).toBe(true);
    expect(calls).toEqual([[0, 1, 2, 3], [4, 5, 6, 7, 8]]);
    if (!response.ok) throw new Error(response.error);
    expect(response.pageFrames?.map((frame) => new Uint8Array(frame)[0])).toEqual([2, 3]);
    expect(response.caret?.frameEpoch).toBe(3);
    expect(w.answered).toEqual([1, 2]);
  }
);

test('a document read between background page slices leaves the complete batch intact', async () => {
  const w = worker();
  await w.bootstrap(9);
  w.harness.now = () => 0;
  const calls: number[][] = [];
  const order: string[] = [];
  let read!: Promise<DocxEngineWorkerResponse>;
  Object.assign(w.harness.session, {
    proposalEngine: { version: () => 'current' },
    paragraphIdentities: () => ({ paragraphs: [] }),
    buildDisplayPagesFrame(pages: number[]) {
      calls.push(pages);
      const bytes = w.harness.session.applyInput();
      w.harness.delta = { ...w.harness.delta!, pageCount: 9 };
      if (calls.length === 1) {
        read = w.send({ type: 'documentRead', read: { kind: 'paragraphIdentities' } })
          .then((reply) => { order.push('read'); return reply; });
      }
      return bytes;
    },
  });
  const response = await w.send({
    type: 'buildPages', pages: Array.from({ length: 9 }, (_, index) => index),
    expectedFrameEpoch: 1, paintCaret: false, background: true,
  }).then((reply) => { order.push('build'); return reply; });
  expect(await read).toMatchObject({
    ok: true, read: { version: 'current', value: { paragraphs: [] } },
  });
  expect(response.ok).toBe(true);
  if (!response.ok) throw new Error(response.error);
  expect(response.pageBuildSuperseded).toBeUndefined();
  expect(calls).toEqual([[0, 1, 2, 3], [4, 5, 6, 7, 8]]);
  expect(response.pageFrames?.map((frame) => new Uint8Array(frame)[0])).toEqual([2, 3]);
  expect(response.caret?.frameEpoch).toBe(3);
  expect(order).toEqual(['read', 'build']);
  expect(w.answered).toEqual([1, 3, 2]);
});

test.each(['cancelled as stale', 'replaced while queued'])(
  'a background page build %s after a trap is answered with the trap',
  async (variant) => {
    const w = worker();
    await w.bootstrap(9);
    w.harness.now = () => 0;
    Object.assign(w.harness.session, {
      proposalEngine: { version: () => 'current' },
      paragraphIdentities: () => {
        throw new WebAssembly.RuntimeError('unreachable');
      },
    });
    const build = () => w.send({
      type: 'buildPages', pages: Array.from({ length: 9 }, (_, index) => index),
      expectedFrameEpoch: 1, paintCaret: false, background: true,
    });
    const read = () => w.send({ type: 'documentRead', read: { kind: 'paragraphIdentities' } });
    const replies = variant === 'cancelled as stale'
      ? [build(), read(), w.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null })]
      : (() => {
          const trapped = read();
          const queued = build();
          return [trapped, queued, trapped.then(build)];
        })();
    for (const reply of await Promise.all(replies)) {
      expect(!reply.ok && reply.terminal).toBe(true);
    }
    expect(new Set(w.answered).size).toBe(w.answered.length);
  }
);

test('document reads skip stale versions and read the current version', async () => {
  const w = worker();
  await w.bootstrap();
  let reads = 0;
  Object.assign(w.harness.session, {
    proposalEngine: { version: () => 'current' },
    paragraphIdentities: () => {
      reads += 1;
      return { paragraphs: [] };
    },
  });
  const stale = await w.send({
    type: 'documentRead', expectVersion: 'stale', read: { kind: 'paragraphIdentities' },
  });
  expect(stale).toMatchObject({ ok: true, superseded: true });
  expect(stale).not.toHaveProperty('read');
  expect(reads).toBe(0);
  const current = await w.send({
    type: 'documentRead', expectVersion: 'current', read: { kind: 'paragraphIdentities' },
  });
  expect(current).toMatchObject({
    ok: true, read: { version: 'current', value: { paragraphs: [] } },
  });
  expect(current).not.toHaveProperty('superseded');
  expect(reads).toBe(1);
});

test('story reads answer from the worker as the session would', async () => {
  const main = await createYrsSession();
  const engine = await createResidentEngineSession();
  const w = worker();
  try {
    main.openDocx(storiesDocx(), true);
    engine.openDocx(storiesDocx());
    await w.bootstrap();
    Object.assign(w.harness.session, {
      proposalEngine: engine.proposalEngine,
      listStories: engine.listStories,
      readStories: engine.readStories,
    });
    const version = engine.proposalEngine.version();
    const value = (reply: unknown) => (reply as { read?: { value?: Record<string, unknown> } }).read?.value;
    const listed = await w.send({ type: 'documentRead', read: { kind: 'listStories' } });
    expect(listed).toMatchObject({ ok: true, read: { version, value: { ok: true, version } } });
    expect(value(listed)?.stories).toEqual(main.listStories().stories);
    for (const stories of ['all', ['header', 'tableCell'], ['missing', 'footer']] as const) {
      const request = { stories, view: 'accepted' as const };
      const reply = await w.send({ type: 'documentRead', read: { kind: 'readStories', request } });
      const local = main.readStories(request);
      expect(reply).toMatchObject({ ok: true, read: { value: { ok: true, version } } });
      expect(value(reply)?.stories).toEqual(local.ok ? local.stories : undefined);
    }
    const stale = await w.send({
      type: 'documentRead',
      read: { kind: 'readStories', request: { view: 'accepted', expectVersion: 'older' } },
    });
    expect(stale).toMatchObject({
      ok: true,
      read: { value: { ok: false, version, failure: { code: 'stale-version' } } },
    });
  } finally {
    main.destroy();
    engine.destroy();
  }
});

test.each([false, true])(
  'input overtakes only version-checked reads behind a running request with expectVersion=%s',
  async (checked) => {
    const w = worker();
    await w.bootstrap();
    let version = 'before';
    let reads = 0;
    const applyInput = w.harness.session.applyInput;
    Object.assign(w.harness.session, {
      proposalEngine: { version: () => version },
      paragraphIdentities: () => {
        reads += 1;
        return { paragraphs: [] };
      },
      applyInput: () => {
        version = 'after';
        return applyInput();
      },
    });
    const entered = deferred();
    const held = deferred();
    const rasterize = w.harness.rasterize;
    w.harness.rasterize = async (...args) => {
      entered.resolve();
      await held.promise;
      return rasterize(...args);
    };
    const attached = w.attach([1]);
    await entered.promise;
    const read = w.send({
      type: 'documentRead', read: { kind: 'paragraphIdentities' },
      ...(checked ? { expectVersion: 'before' } : {}),
    });
    w.harness.caret = caret(1);
    const loc = { story: 'body', paraId: 'p1', offset: 0 };
    const input = w.send({
      type: 'applyInput', text: 'x', selection: { anchor: loc, head: loc },
      expectedFrameEpoch: 1, profile: false, paintCaret: false,
    });
    expect(w.answered).toEqual([1]);
    expect(reads).toBe(0);
    held.resolve();
    const [surface, answer, edited] = await Promise.all([attached, read, input]);
    expect(surface.ok).toBe(true);
    expect(edited).toMatchObject({ ok: true, caret: { frameEpoch: 2 } });
    expect(edited).toHaveProperty('frame');
    if (checked) {
      expect(answer).toMatchObject({ ok: true, superseded: true });
      expect(answer).not.toHaveProperty('read');
      expect(reads).toBe(0);
      expect(w.answered).toEqual([1, 2, 4, 3]);
    } else {
      expect(answer).toMatchObject({
        ok: true, read: { version: 'before', value: { paragraphs: [] } },
      });
      expect(reads).toBe(1);
      expect(w.answered).toEqual([1, 2, 3, 4]);
    }
  }
);

test('fast background page slices grow beyond four pages and keep every frame', async () => {
  const w = worker();
  await w.bootstrap(50);
  w.harness.now = () => 0;
  const calls: number[][] = [];
  Object.assign(w.harness.session, {
    buildDisplayPagesFrame(pages: number[]) {
      calls.push(pages);
      const bytes = w.harness.session.applyInput();
      w.harness.delta = { ...w.harness.delta!, pageCount: 50 };
      return bytes;
    },
  });
  const pages = Array.from({ length: 50 }, (_, index) => index);
  const response = await w.send({
    type: 'buildPages', pages, expectedFrameEpoch: 1, paintCaret: false, background: true,
  });
  expect(response.ok).toBe(true);
  if (!response.ok) throw new Error(response.error);
  expect(calls.map((slice) => slice.length)).toEqual([4, 32, 14]);
  expect(calls.flat()).toEqual(pages);
  expect(response.pageFrames?.map((frame) => new Uint8Array(frame)[0])).toEqual([2, 3, 4]);
  expect(response.caret?.frameEpoch).toBe(4);
  expect(w.answered).toEqual([1, 2]);
});

test('slow background page slices keep at least four pages', async () => {
  const w = worker();
  await w.bootstrap(12);
  let clock = 0;
  w.harness.now = () => clock;
  const calls: number[][] = [];
  Object.assign(w.harness.session, {
    buildDisplayPagesFrame(pages: number[]) {
      calls.push(pages);
      clock += 100;
      const bytes = w.harness.session.applyInput();
      w.harness.delta = { ...w.harness.delta!, pageCount: 12 };
      return bytes;
    },
  });
  const pages = Array.from({ length: 12 }, (_, index) => index);
  const response = await w.send({
    type: 'buildPages', pages, expectedFrameEpoch: 1, paintCaret: false, background: true,
  });
  expect(response.ok).toBe(true);
  expect(calls.map((slice) => slice.length)).toEqual([4, 4, 4]);
  expect(calls.flat()).toEqual(pages);
});

test('a visible page request supersedes the remaining background slices', async () => {
  const w = worker();
  await w.bootstrap(9);
  const calls: number[][] = [];
  let visible!: Promise<DocxEngineWorkerResponse>;
  Object.assign(w.harness.session, {
    buildDisplayPagesFrame(pages: number[]) {
      calls.push(pages);
      const bytes = w.harness.session.applyInput();
      w.harness.delta = { ...w.harness.delta!, pageCount: 9 };
      if (calls.length === 1) {
        visible = w.send({
          type: 'buildPages', pages: [8], expectedFrameEpoch: 2, paintCaret: false,
        });
      }
      return bytes;
    },
  });
  const background = await w.send({
    type: 'buildPages', pages: Array.from({ length: 9 }, (_, index) => index),
    expectedFrameEpoch: 1, paintCaret: false, background: true,
  });
  expect(background).toMatchObject({ ok: true, pageBuildSuperseded: true });
  expect((await visible).ok).toBe(true);
  expect(calls).toEqual([[0, 1, 2, 3], [8]]);
  expect(w.answered).toEqual([1, 2, 3]);
});

test('font suffixes preserve ids and glyph caches; mismatches require a full snapshot', async () => {
  const w = worker();
  expect(await w.bootstrap()).toMatchObject({ ok: true });
  expect(await w.attach([1])).toMatchObject({ ok: true });
  const font = new Uint8Array([1]);
  const sync = (
    fontsRevision: number,
    fonts: YrsResidentWorkerSnapshot['fonts'],
    fontsBaseRevision?: number
  ) => {
    return w.send({
      type: 'sync',
      extras: '',
      expectedFrameEpoch: w.harness.delta!.baseFrameEpoch,
      paintCaret: false,
      snapshot: {
        clientId: 1,
        state: new Uint8Array(),
        selection: null,
        fonts,
        fontsRevision,
        ...(fontsBaseRevision === undefined ? {} : { fontsBaseRevision }),
        renderInputs: [],
        measureInputs: [],
        layoutInput: '',
        layoutWithRegions: false,
        layoutRevision: 1,
      },
    });
  };
  w.delta([]);
  expect(await sync(1, [font], 0)).toMatchObject({ ok: true });
  w.delta([]);
  expect(await sync(2, [{ substituteOf: 0, family: 'Calibri' }], 1)).toMatchObject({ ok: true });
  w.delta([]);
  expect(await sync(2, [], 2)).toMatchObject({ ok: true });
  expect(w.harness.fontIds).toEqual([0, 1]);
  expect(w.harness.clearFontCalls).toBe(1);
  expect(w.harness.glyphCacheCreations).toBe(1);
  const beforeMismatch = {
    states: w.harness.loadedStates.length,
    media: w.harness.loadedMediaSources.length,
    partial: w.harness.partialDocuments.length,
    windows: w.harness.displayWindows.length,
  };
  expect(await sync(3, [font], 0)).toMatchObject({
    ok: false, error: 'Document worker font base revision mismatch',
  });
  expect(await sync(2, [], 1)).toMatchObject({
    ok: false, error: 'Document worker font base revision mismatch',
  });
  expect(w.harness.fontIds).toEqual([0, 1]);
  expect(w.harness.clearFontCalls).toBe(1);
  expect(w.harness.glyphCacheCreations).toBe(1);
  expect(w.harness.loadedStates).toHaveLength(beforeMismatch.states);
  expect(w.harness.loadedMediaSources).toHaveLength(beforeMismatch.media);
  expect(w.harness.partialDocuments).toHaveLength(beforeMismatch.partial);
  expect(w.harness.displayWindows).toHaveLength(beforeMismatch.windows);
  w.delta([]);
  expect(await sync(3, [font])).toMatchObject({ ok: true });
  expect(w.harness.fontIds).toEqual([0]);
  expect(w.harness.clearFontCalls).toBe(2);
  expect(w.harness.glyphCacheCreations).toBe(2);
});

test('full font sync repaints retained pages while suffix appends preserve their pixels', async () => {
  for (const paintCaret of [false, true]) {
    const w = worker();
    expect(await w.bootstrap()).toMatchObject({ ok: true });
    w.harness.caret = paintCaret ? caret(1) : null;
    const sync = (
      fontsRevision: number,
      fonts: YrsResidentWorkerSnapshot['fonts'],
      fontsBaseRevision?: number
    ) => {
      w.delta([]);
      return w.send({
        type: 'sync',
        extras: '',
        expectedFrameEpoch: w.harness.delta!.baseFrameEpoch,
        paintCaret,
        snapshot: {
          clientId: 1,
          state: new Uint8Array(),
          selection: null,
          fonts,
          fontsRevision,
          ...(fontsBaseRevision === undefined ? {} : { fontsBaseRevision }),
          renderInputs: [],
          measureInputs: [],
          layoutInput: '',
          layoutWithRegions: false,
          layoutRevision: 1,
        },
      });
    };
    expect(await sync(1, [new Uint8Array([1])])).toMatchObject({ ok: true });
    expect(await w.attach([1, 2])).toMatchObject({ ok: true });
    expect(w.harness.rasterized).toEqual([1, 2]);
    w.resetCalls();
    expect(await sync(2, [new Uint8Array([2])])).toMatchObject({
      ok: true,
      replayedPages: 2,
      caretPainted: paintCaret,
    });
    expect(w.harness.delta!.operations).toEqual([]);
    expect(w.harness.rasterized).toEqual([1, 2]);
    expect(w.harness.presented).toEqual([1, 2]);
    expect(w.surfaces.get('1')!.pixels).toBe(paintCaret ? '1:100|caret:#000' : '1:100');
    expect(w.surfaces.get('2')!.pixels).toBe('2:100');
    w.resetCalls();
    expect(await w.build([], 100, w.harness.caret)).toMatchObject({
      ok: true,
      replayedPages: 0,
      caretPainted: paintCaret,
    });
    expect(await sync(3, [new Uint8Array([3])], 2)).toMatchObject({
      ok: true,
      replayedPages: 0,
      caretPainted: paintCaret,
    });
    expect(w.harness.rasterized).toEqual([]);
    expect(w.harness.presented).toEqual([]);
  }
});

describe('resident display page release', () => {
  test('answers build, release, then input in FIFO order', async () => {
    const w = worker();
    await w.bootstrap();
    w.harness.caret = caret(1);
    const order: string[] = [];
    const build = w
      .send({ type: 'buildPages', pages: [2], expectedFrameEpoch: 1, paintCaret: false })
      .then((reply) => {
        order.push('build');
        return reply;
      });
    const release = w
      .send({
        type: 'releasePages',
        pages: [{ index: 2, pageId: '3' }],
        expectedFrameEpoch: 2,
        paintCaret: false,
      })
      .then((reply) => {
        order.push('release');
        return reply;
      });
    const loc = { story: 'body', paraId: 'p1', offset: 0 };
    const input = w
      .send({
        type: 'applyInput',
        text: 'x',
        selection: { anchor: loc, head: loc },
        expectedFrameEpoch: 3,
        profile: false,
        paintCaret: false,
      })
      .then((reply) => {
        order.push('input');
        return reply;
      });
    const replies = await Promise.all([build, release, input]);
    expect(order).toEqual(['build', 'release', 'input']);
    expect(w.answered).toEqual([1, 2, 3, 4]);
    for (const [index, reply] of replies.entries()) {
      expect(reply).toMatchObject({ ok: true, caret: { frameEpoch: index + 2 }, selection: null });
      expect(reply).toHaveProperty('frame');
    }
    expect(w.harness.releaseCalls).toEqual([{ pages: [2], expectedFrameEpoch: 2 }]);
  });

  test('stale epochs and mismatched page identities supersede without calling the engine', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([3]);
    w.resetCalls();
    const before = w.harness.delta;
    for (const request of [
      { pages: [{ index: 2, pageId: '3' }], expectedFrameEpoch: 0 },
      { pages: [{ index: 2, pageId: '2' }], expectedFrameEpoch: 1 },
      { pages: [{ index: 8, pageId: '3' }], expectedFrameEpoch: 1 },
    ]) {
      const reply = await w.send({ type: 'releasePages', ...request, paintCaret: false });
      expect(reply).toMatchObject({ ok: true, superseded: true });
      expect(reply).not.toHaveProperty('frame');
    }
    expect(w.harness.releaseCalls).toEqual([]);
    expect(w.harness.delta).toBe(before);
    expect(w.harness.rasterized).toEqual([]);
    expect(w.surfaces.get('3')?.pixels).toBe('3:100');
    expect(
      await w.send({
        type: 'releasePages',
        pages: [{ index: 2, pageId: '3' }],
        expectedFrameEpoch: 1,
        paintCaret: false,
      })
    ).toHaveProperty('frame');
  });

  test('an engine superseded release after an update emits no frame and preserves surfaces', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([3]);
    w.resetCalls();
    const before = w.harness.delta;
    void w.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null });
    const reply = await w.send({
      type: 'releasePages',
      pages: [{ index: 2, pageId: '3' }],
      expectedFrameEpoch: 1,
      paintCaret: false,
    });
    expect(reply).toMatchObject({ ok: true, superseded: true });
    expect(reply).not.toHaveProperty('frame');
    expect(w.harness.delta).toBe(before);
    expect(w.harness.rasterized).toEqual([]);
    expect(w.surfaces.get('3')?.pixels).toBe('3:100');
  });

  test('a released page keeps its transferred canvas without pixels and paints into it once rebuilt', async () => {
    const w = worker();
    await w.bootstrap();
    await w.build([], 100, caret(3));
    await w.attach([3]);
    const canvas = w.surfaces.get('3')!;
    expect(canvas.pixels).toStartWith('3:100');
    const oldBuffer = w.harness.buffers.at(-1)!;
    w.resetCalls();
    const reply = await w.send({
      type: 'releasePages',
      pages: [{ index: 2, pageId: '3' }],
      expectedFrameEpoch: 2,
      paintCaret: false,
    });
    expect(reply).toMatchObject({ ok: true, replayedPages: 0, caretPainted: false });
    expect(w.harness.rasterized).toEqual([]);
    expect([canvas.pixels, canvas.width, canvas.height]).toEqual([null, 1, 1]);
    await w.attach([3]);
    expect(w.harness.rasterized).toEqual([]);
    expect(canvas.pixels).toBeNull();
    await w.send({ type: 'buildPages', pages: [2], expectedFrameEpoch: 3, paintCaret: false });
    expect(w.harness.rasterized).toEqual([3]);
    expect(w.surfaces.get('3')).toBe(canvas);
    expect(canvas.pixels).toBe('3:100');
    expect(w.harness.buffers.at(-1)).not.toBe(oldBuffer);
  });

  test('a canvas attached while its page is unbuilt is painted once the page builds', async () => {
    const w = worker();
    await w.bootstrap();
    await w.send({
      type: 'releasePages',
      pages: [{ index: 2, pageId: '3' }],
      expectedFrameEpoch: 1,
      paintCaret: false,
    });
    w.resetCalls();
    await w.attach([3]);
    const canvas = w.surfaces.get('3')!;
    expect(w.harness.rasterized).toEqual([]);
    expect(canvas.pixels).toBeNull();
    await w.send({ type: 'buildPages', pages: [2], expectedFrameEpoch: 2, paintCaret: false });
    expect(w.harness.rasterized).toEqual([3]);
    expect(canvas.pixels).toBe('3:100');
  });
});

describe('document worker warmup', () => {
  const SAVE_WARMUP_IDLE_MS = 300;
  const SAVE_WARMUP_INPUT_IDLE_MS = 600;
  const SAVE_WARMUP_HEAP_LIMIT_BYTES = 512 * 1024 * 1024;
  const timers = new Map<number, { callback: () => void; ms: number }>();
  const realSetTimeout = globalThis.setTimeout;
  const realClearTimeout = globalThis.clearTimeout;
  let nextTimer = 1;
  let now = 0;

  beforeEach(() => {
    timers.clear();
    now = 0;
    globalThis.setTimeout = ((callback: () => void, ms: number) => {
      const id = nextTimer++;
      timers.set(id, { callback, ms });
      return id;
    }) as unknown as typeof setTimeout;
    globalThis.clearTimeout = ((id: number) => {
      timers.delete(id);
    }) as unknown as typeof clearTimeout;
  });

  afterEach(() => {
    globalThis.setTimeout = realSetTimeout;
    globalThis.clearTimeout = realClearTimeout;
  });

  function advanceTimers(ms: number): void {
    now += ms;
    for (const [id, timer] of [...timers]) {
      timer.ms -= ms;
      if (timer.ms > 0) continue;
      timers.delete(id);
      timer.callback();
    }
  }

  function armedBudgets(): number[] {
    return [...timers.values()].map((timer) => timer.ms);
  }

  function hostWarm(w: ReturnType<typeof worker>) {
    const started = deferred();
    const preloadFrom = w.harness.preloadFrom;
    w.harness.preloadFrom = (source) => {
      started.resolve();
      return preloadFrom(source);
    };
    return { reply: w.send({ type: 'warm', hostModule: true }), started: started.promise };
  }

  async function settleWarmup(until: () => boolean): Promise<void> {
    for (let turn = 0; turn < 100 && !until(); turn += 1) {
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    }
    expect(until()).toBe(true);
  }

  async function preparedSaveWorker(options: { heapLimitBytes?: number } = { heapLimitBytes: SAVE_WARMUP_HEAP_LIMIT_BYTES }) {
    const arm = await commandWorker(options);
    arm.w.harness.now = () => now;
    await arm.client.commandInit(COMMAND_INIT);
    arm.client.prepareSave();
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    return arm;
  }

  test('save seed priming runs once when an editable open settles, without replying', async () => {
    const { w, client, replies } = await commandWorker();
    w.harness.now = () => now;
    try {
      await client.commandInit(COMMAND_INIT);
      const before = replies.length;
      await settleWarmup(() => w.harness.session.primeSaveSeedStatesSlice.mock.calls.length === 1);
      expect(w.harness.session.primeSaveSeedStatesSlice).toHaveBeenCalledWith(4096, 16 * 1024 * 1024, 16 * 1024);
      expect(w.harness.session.primeSaveSeedStates).not.toHaveBeenCalled();
      expect(replies).toHaveLength(before);
      await client.edit(commandEnvelope(1));
      advanceTimers(5_000);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.session.primeSaveSeedStatesSlice).toHaveBeenCalledTimes(1);
    } finally {
      client.destroy();
    }
  });

  test('save seed priming runs in slices until the states are known', async () => {
    const { w, client } = await commandWorker();
    w.harness.now = () => now;
    const answers = [1, 1, 0];
    w.harness.session.primeSaveSeedStatesSlice.mockImplementation(() => answers.shift() ?? 0);
    try {
      await client.commandInit(COMMAND_INIT);
      await settleWarmup(() => w.harness.session.primeSaveSeedStatesSlice.mock.calls.length === 3);
      advanceTimers(5_000);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      const calls = w.harness.session.primeSaveSeedStatesSlice.mock.calls;
      expect(calls).toHaveLength(3);
      for (const [paragraphs, inflated, bytes] of calls) {
        expect([paragraphs, inflated]).toEqual([4096, 16 * 1024 * 1024]);
        expect(bytes).toBeGreaterThanOrEqual(2 * 1024);
        expect(bytes).toBeLessThanOrEqual(1024 * 1024);
      }
    } finally {
      client.destroy();
    }
  });

  test('prime byte budget bounds are 16 KiB initially, 2 KiB at the floor and 1 MiB at the cap', () => {
    expect([SAVE_SEED_SLICE_BYTES, SAVE_SEED_MIN_SLICE_BYTES, SAVE_SEED_MAX_SLICE_BYTES])
      .toEqual([16 * 1024, 2 * 1024, 1024 * 1024]);
  });

  test('prime budget growth limit is 2 or 4 times a slice', () => {
    expect([2, 4]).toContain(SAVE_SEED_MAX_GROWTH);
  });

  test('prime budget holds through slices that charge nothing', () => {
    let budget = SAVE_SEED_SLICE_BYTES;
    for (const elapsed of [0, 0.1, 0.2, 0.3, 0.4, 0.5]) {
      budget = nextPrimeByteBudget(budget, 0, elapsed, 10, 4);
      expect(budget).toBe(SAVE_SEED_SLICE_BYTES);
    }
  });

  test('prime budget stays where the last charged slice left it across slices that charge nothing', () => {
    const measured = nextPrimeByteBudget(SAVE_SEED_SLICE_BYTES, 64 * 1024, 20, 10, 4);
    let budget = measured;
    for (const elapsed of [0, 0.25, 0.5]) {
      budget = nextPrimeByteBudget(budget, 0, elapsed, 10, 4);
      expect(budget).toBe(measured);
    }
  });

  test('prime budget is the target times the measured charge rate within the growth limit', () => {
    expect(nextPrimeByteBudget(SAVE_SEED_SLICE_BYTES, 64 * 1024, 20, 10, 4)).toBe(32 * 1024);
    expect(nextPrimeByteBudget(SAVE_SEED_SLICE_BYTES, 64 * 1024, 20, 10, 2)).toBe(32 * 1024);
    expect(nextPrimeByteBudget(SAVE_SEED_MIN_SLICE_BYTES, 64 * 1024, 20, 10, 4)).toBe(8 * 1024);
    expect(nextPrimeByteBudget(SAVE_SEED_MIN_SLICE_BYTES, 64 * 1024, 20, 10, 2)).toBe(4 * 1024);
  });

  test('prime budget grows by at most the growth limit after a slice that took no measurable time', () => {
    for (const elapsed of [0, 0.01, 0.25]) {
      expect(nextPrimeByteBudget(SAVE_SEED_SLICE_BYTES, 16 * 1024, elapsed, 10, 4)).toBe(64 * 1024);
      expect(nextPrimeByteBudget(SAVE_SEED_SLICE_BYTES, 16 * 1024, elapsed, 10, 2)).toBe(32 * 1024);
    }
  });

  test('prime budget shrinks without limit', () => {
    expect(nextPrimeByteBudget(SAVE_SEED_MAX_SLICE_BYTES, 64 * 1024, 20, 10, 2)).toBe(32 * 1024);
    expect(nextPrimeByteBudget(SAVE_SEED_MAX_SLICE_BYTES, 64 * 1024, 20, 10, 4)).toBe(32 * 1024);
    expect(nextPrimeByteBudget(SAVE_SEED_MAX_SLICE_BYTES, 1, 100, 10, 2)).toBe(SAVE_SEED_MIN_SLICE_BYTES);
  });

  test('prime budget holds the cap and the floor', () => {
    expect(nextPrimeByteBudget(512 * 1024, 64 * 1024 * 1024, 1, 10, 4)).toBe(SAVE_SEED_MAX_SLICE_BYTES);
    expect(nextPrimeByteBudget(SAVE_SEED_MAX_SLICE_BYTES, 64 * 1024 * 1024, 0, 10, 4)).toBe(SAVE_SEED_MAX_SLICE_BYTES);
    expect(nextPrimeByteBudget(SAVE_SEED_SLICE_BYTES, 1, 100, 10, 4)).toBe(SAVE_SEED_MIN_SLICE_BYTES);
  });

  test('a run of cheap slices raises the prime budget one growth step at a time', () => {
    const offered: number[] = [];
    let budget = SAVE_SEED_SLICE_BYTES;
    for (let slice = 0; slice < 4; slice += 1) {
      offered.push(budget);
      budget = nextPrimeByteBudget(budget, budget, 0.01, 10, 4);
    }
    expect(offered).toEqual([16 * 1024, 64 * 1024, 256 * 1024, 1024 * 1024]);
    expect(offered[1]).toBeLessThan(SAVE_SEED_MAX_SLICE_BYTES);
    expect(offered[2]).toBeLessThan(SAVE_SEED_MAX_SLICE_BYTES);
  });

  test('a heavy slice after sub-millisecond slices that charge nothing is offered the initial budget', () => {
    let budget = SAVE_SEED_SLICE_BYTES;
    for (let slice = 0; slice < 3; slice += 1) budget = nextPrimeByteBudget(budget, 0, 0.1, 10, SAVE_SEED_MAX_GROWTH);
    expect(budget).toBe(SAVE_SEED_SLICE_BYTES);
    const next = nextPrimeByteBudget(budget, 16 * 1024, 0.1, 10, SAVE_SEED_MAX_GROWTH);
    expect(next).toBeLessThanOrEqual(budget * SAVE_SEED_MAX_GROWTH);
    expect(next).toBeLessThan(SAVE_SEED_MAX_SLICE_BYTES);
  });

  test('the first charged slice after slices that charge nothing is offered the initial budget', () => {
    const offered: number[] = [];
    let budget = SAVE_SEED_SLICE_BYTES;
    const slices: Array<[charged: number, elapsed: number]> = [[0, 0], [0, 0.1], [0, 0.2], [0, 0.4], [0, 0.5], [8 * 1024, 4], [0, 0.1]];
    for (const [charged, elapsed] of slices) {
      offered.push(budget);
      budget = nextPrimeByteBudget(budget, charged, elapsed, 10, 4);
    }
    expect(offered.slice(0, 6)).toEqual(Array(6).fill(SAVE_SEED_SLICE_BYTES));
    expect(offered[6]).toBe(20 * 1024);
    expect(budget).toBe(20 * 1024);
  });

  test('read-only opens do not prime save seed states', async () => {
    const { w, client } = await commandWorker();
    w.harness.now = () => now;
    try {
      await client.commandInit({ ...COMMAND_INIT, readOnly: true });
      advanceTimers(5_000);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.session.primeSaveSeedStatesSlice).not.toHaveBeenCalled();
    } finally {
      client.destroy();
    }
  });

  test('low heap headroom skips save seed priming', async () => {
    const { w, client } = await commandWorker({ heapLimitBytes: 128 * 1024 * 1024 });
    w.harness.now = () => now;
    w.harness.memories[0].liveBytes = 65 * 1024 * 1024;
    try {
      await client.commandInit(COMMAND_INIT);
      advanceTimers(5_000);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.session.primeSaveSeedStatesSlice).not.toHaveBeenCalled();
    } finally {
      client.destroy();
    }
  });

  const MiB = 1024 * 1024;
  test.each([
    ['wasm', undefined, { liveBytes: 100 }, { warm: true, primeSeeds: true, reason: 'ok' }],
    ['wasm', 512 * MiB, { liveBytes: 100 }, { warm: true, primeSeeds: true, reason: 'ok' }],
    ['wasm', 512 * MiB, { liveBytes: 385 * MiB }, { warm: false, primeSeeds: false, reason: 'low-headroom' }],
    ['wasm', 512 * MiB, undefined, { warm: false, primeSeeds: false, reason: 'no-stats' }],
    ['native', undefined, { liveBytes: 100 }, { warm: false, primeSeeds: false, reason: 'no-limit' }],
    ['native', 512 * MiB, { liveBytes: 100 }, { warm: false, primeSeeds: false, reason: 'engine-native' }],
    ['native', 512 * MiB, { liveBytes: 385 * MiB }, { warm: false, primeSeeds: false, reason: 'low-headroom' }],
    ['native', 512 * MiB, undefined, { warm: false, primeSeeds: false, reason: 'no-stats' }],
  ] as const)('save warmup policy: %s engine, limit=%p, memory=%o', (engine, limit, memory, expected) => {
    expect(saveWarmupPolicy(engine, limit, memory)).toEqual(expected);
  });

  test.each([['wasm', 1], ['native', 0]] as const)(
    '%s engine with a 512 MiB limit and ample headroom warms the save and primes seeds %i times',
    async (engine, runs) => {
      const { w, client } = await commandWorker({ heapLimitBytes: SAVE_WARMUP_HEAP_LIMIT_BYTES });
      w.harness.setEngineKind!(engine);
      w.harness.now = () => now;
      try {
        await client.commandInit(COMMAND_INIT);
        client.prepareSave();
        advanceTimers(0);
        await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
        advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
        await settleWarmup(() => runs === 0 || (w.harness.saveWarmupState!().finished &&
          w.harness.session.primeSaveSeedStatesSlice.mock.calls.length === runs));
        for (let turn = 0; turn < 10; turn += 1) {
          advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
          await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
        }
        expect(w.harness.warmSave).toHaveBeenCalledTimes(runs);
        expect(w.harness.session.primeSaveSeedStatesSlice).toHaveBeenCalledTimes(runs);
        expect(w.harness.saveWarmupState!().attempts).toBe(runs);
      } finally {
        client.destroy();
      }
    },
  );

  test('save warmup waits for save intent, wasm loading and command idle, then runs once', async () => {
    const { w, client } = await commandWorker({ heapLimitBytes: SAVE_WARMUP_HEAP_LIMIT_BYTES });
    w.harness.now = () => now;
    const loading = deferred();
    w.harness.preloadSave.mockImplementation(async () => loading.promise);
    try {
      await client.commandInit(COMMAND_INIT);
      advanceTimers(5_000);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      client.prepareSave();
      advanceTimers(0);
      await client.edit(commandEnvelope(1));
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      loading.resolve();
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      advanceTimers(0);
      await settleWarmup(() => w.harness.saveWarmupState!().finished);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
      client.prepareSave();
      advanceTimers(10_000);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
    } finally {
      loading.resolve();
      client.destroy();
    }
  });

  test('save warmup starts within 600 ms of the first edit when typing stays idle', async () => {
    const { w, client } = await preparedSaveWorker();
    let startedAt: number | null = null;
    w.harness.warmSave.mockImplementation(async (yieldSave) => {
      startedAt = now;
      await yieldSave();
    });
    try {
      advanceTimers(SAVE_WARMUP_IDLE_MS);
      await client.edit(commandEnvelope(1));
      const editedAt = now;
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS - 1);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      advanceTimers(1);
      await settleWarmup(() => w.harness.saveWarmupState!().finished);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
      expect(startedAt as number | null).toBe(editedAt + SAVE_WARMUP_INPUT_IDLE_MS);
    } finally {
      client.destroy();
    }
  });

  test('save warmup preserves real state, history, saved ids, checkpoints, peers, frames and accounting', async () => {
    const { w, client, replies } = await preparedSaveWorker();
    const state = new Uint8Array([1, 3, 5]);
    const undo = new Uint8Array([2, 4]);
    const redo = new Uint8Array([6, 8]);
    const savedIds = new Uint8Array([9, 10]);
    const mutate = mock(() => {
      state.fill(0); undo.fill(0); redo.fill(0); savedIds.fill(0);
    });
    const checkpoint = mock(() => {});
    Object.assign(w.harness.session, {
      encodeState: () => state.slice(), encodeStateVector: () => state.slice(),
      undoHistory: () => undo.slice(), redoHistory: () => redo.slice(),
      savedParagraphIds: () => savedIds.slice(), recordSavedParagraphIds: mutate,
      applyInput: mutate, applyDelete: mutate, applyUpdate: mutate,
      undo: mutate, redo: mutate, save: mutate, saveDocument: mutate,
      initializeComments: mutate, persistParagraphIds: mutate, checkpoint,
      loadState: mutate, setSelection: mutate, markProjectionStories: mutate,
      clearFonts: mutate, registerFont: mutate,
    });
    const before = {
      state: state.slice(), undo: undo.slice(), redo: redo.slice(), savedIds: savedIds.slice(),
      replies: replies.length, record: { ...w.harness.saveWarmupState!().record },
      memory: structuredClone(w.harness.memories), frame: w.harness.delta,
      version: w.harness.scheduler!.version, generation: w.harness.scheduler!.generation,
    };
    const peerUpdates = mock(() => {});
    w.harness.updateListeners.add(peerUpdates);
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS - 1);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      advanceTimers(1);
      await settleWarmup(() => w.harness.saveWarmupState!().finished);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
      expect(w.harness.session.encodeStateVector()).toEqual(before.state);
      expect(state).toEqual(before.state);
      expect(undo).toEqual(before.undo);
      expect(redo).toEqual(before.redo);
      expect(savedIds).toEqual(before.savedIds);
      expect(mutate).not.toHaveBeenCalled();
      expect(checkpoint).not.toHaveBeenCalled();
      expect(peerUpdates).not.toHaveBeenCalled();
      expect(replies).toHaveLength(before.replies);
      expect(w.harness.saveWarmupState!().record).toEqual(before.record);
      expect(w.harness.memories).toEqual(before.memory);
      expect(w.harness.delta).toBe(before.frame);
      expect(w.harness.scheduler!.version).toBe(before.version);
      expect(w.harness.scheduler!.generation).toBe(before.generation);
    } finally {
      client.destroy();
    }
  });

  test('every incoming request postpones save warmup and commands restart input idle', async () => {
    const { w, client } = await preparedSaveWorker();
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS * 3 / 4);
      await client.revisionCount();
      advanceTimers(SAVE_WARMUP_IDLE_MS - 1);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      await client.edit(commandEnvelope(1));
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS - 1);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      advanceTimers(1);
      await settleWarmup(() => w.harness.saveWarmupState!().finished);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
    } finally {
      client.destroy();
    }
  });

  test.each([false, true])('destroy cancels save warmup, started=%s', async (started) => {
    const { w, client } = await preparedSaveWorker();
    const phase = deferred();
    const after = mock(() => {});
    w.harness.warmSave.mockImplementation(async (yieldSave) => {
      await phase.promise;
      await yieldSave();
      after();
    });
    if (started) {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => w.harness.warmSave.mock.calls.length === 1);
    }
    client.destroy();
    await w.send({ type: 'warm' });
    phase.resolve();
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    advanceTimers(10_000);
    expect(w.harness.warmSave).toHaveBeenCalledTimes(started ? 1 : 0);
    expect(after).not.toHaveBeenCalled();
  });

  test('input aborts between save warmup phases and allows at most one retry', async () => {
    const { w, client } = await preparedSaveWorker();
    let phase = deferred();
    const after = mock(() => {});
    w.harness.warmSave.mockImplementation(async (yieldSave) => {
      await phase.promise;
      await yieldSave();
      after();
    });
    try {
      for (let attempt = 1; attempt <= 2; attempt += 1) {
        advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
        await settleWarmup(() => w.harness.warmSave.mock.calls.length === attempt);
        await client.edit(commandEnvelope(attempt));
        phase.resolve();
        await settleWarmup(() => !w.harness.saveWarmupState!().active);
        expect(after).not.toHaveBeenCalled();
        phase = deferred();
      }
      client.prepareSave();
      advanceTimers(10_000);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.warmSave).toHaveBeenCalledTimes(2);
    } finally {
      phase.resolve();
      client.destroy();
    }
  });

  test.each([0, 3])('a real save bypasses warmup without awaiting it after %s phases', async (phases) => {
    const { w, client } = await preparedSaveWorker();
    const phase = deferred();
    const after = mock(() => {});
    const save = mock(async () => new ArrayBuffer(4));
    Object.assign(w.harness.session, { save, commentProjection: () => null });
    let blocked = false;
    w.harness.warmSave.mockImplementation(async (yieldSave) => {
      for (let phase = 0; phase < phases; phase += 1) await yieldSave();
      blocked = true;
      await phase.promise;
      await yieldSave();
      after();
    });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => blocked);
      expect((await client.save({ comments: [] })).bytes.byteLength).toBe(4);
      expect(w.harness.saveWarmupState!().saveDelayMs).toBeGreaterThanOrEqual(0);
      expect(save).toHaveBeenCalledTimes(1);
      expect(w.harness.saveWarmupState!().active).toBe(true);
      phase.resolve();
      await settleWarmup(() => !w.harness.saveWarmupState!().active);
      expect(after).not.toHaveBeenCalled();
    } finally {
      phase.resolve();
      client.destroy();
    }
  });

  test('save warmup errors do not fail a later real save or retry forever', async () => {
    const { w, client } = await preparedSaveWorker();
    w.harness.warmSave.mockRejectedValueOnce(new Error('warmup failed'));
    const save = mock(async () => new ArrayBuffer(4));
    Object.assign(w.harness.session, { save, commentProjection: () => null });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => w.harness.saveWarmupState!().finished);
      expect((await client.save({ comments: [] })).bytes.byteLength).toBe(4);
      client.prepareSave();
      advanceTimers(10_000);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
    } finally {
      client.destroy();
    }
  });

  test.each([[128, 65], [512, 385]])('save warmup skips low headroom with limit=%s MiB and live=%s MiB', async (limitMiB, liveMiB) => {
    const { w, client } = await preparedSaveWorker({ heapLimitBytes: limitMiB * 1024 * 1024 });
    w.harness.memories[0].liveBytes = liveMiB * 1024 * 1024;
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => !w.harness.saveWarmupState!().active);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      expect(w.harness.saveWarmupState!().attempts).toBe(0);
      expect(await client.revisionCount()).toBe(0);
    } finally {
      client.destroy();
    }
  });

  test.each([false, true])('an uncapped session checks the wasm32 ceiling, near ceiling=%s', async (nearCeiling) => {
    const { w, client } = await preparedSaveWorker({});
    w.harness.memories[0].liveBytes = nearCeiling ? 2 ** 32 - 64 * 1024 * 1024 : 100;
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => !w.harness.saveWarmupState!().active);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(nearCeiling ? 0 : 1);
      expect(await client.revisionCount()).toBe(0);
    } finally {
      client.destroy();
    }
  });

  test('an uncapped session honors a lower declared memory maximum', async () => {
    const { w, client } = await preparedSaveWorker({});
    Object.assign(w.harness.memories[0], { maximumBytes: 128 * 1024 * 1024, liveBytes: 65 * 1024 * 1024 });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => !w.harness.saveWarmupState!().active);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      expect(w.harness.saveWarmupState!().attempts).toBe(0);
    } finally {
      client.destroy();
    }
  });

  test.each(['unlimited', 'no-module', 'no-live-bytes', 'invalid-live-bytes', 'unreadable-stats'])('save warmup skips unavailable headroom: %s', async (missing) => {
    const options = {
      heapLimitBytes: missing === 'unlimited' ? Infinity : SAVE_WARMUP_HEAP_LIMIT_BYTES,
    };
    const { w, client } = await preparedSaveWorker(options);
    const memories = w.harness.memories;
    if (missing === 'no-module') w.harness.memories = [];
    if (missing === 'no-live-bytes') Object.assign(memories[0], { liveBytes: undefined });
    if (missing === 'invalid-live-bytes') memories[0].liveBytes = NaN;
    if (missing === 'unreadable-stats') Object.defineProperty(w.harness, 'memories', {
      configurable: true, get() { throw new Error('unreadable memory stats'); },
    });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => !w.harness.saveWarmupState!().active);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
      expect(w.harness.saveWarmupState!().attempts).toBe(0);
    } finally {
      Object.defineProperty(w.harness, 'memories', { configurable: true, writable: true, value: memories });
      client.destroy();
    }
  });

  test.each([false, true])('save warmup stops before a phase after headroom drops, queued=%s', async (queued) => {
    const { w, client } = await preparedSaveWorker();
    const after = mock(() => {});
    w.harness.warmSave.mockImplementation(async (yieldSave) => {
      await yieldSave();
      const next = queued ? yieldSave() : null;
      w.harness.memories[0].liveBytes = 385 * 1024 * 1024;
      await (next ?? yieldSave());
      after();
    });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => w.harness.saveWarmupState!().finished);
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
      expect(after).not.toHaveBeenCalled();
      expect(await client.revisionCount()).toBe(0);
    } finally {
      client.destroy();
    }
  });

  test.each([false, true])('a save warmup runtime error terminates the worker through the trap path, oom=%s', async (oom) => {
    const { w, client, replies } = await preparedSaveWorker();
    w.harness.warmSave.mockImplementation(async () => {
      if (oom) w.harness.memories[0].failedAllocationBytes = 64;
      throw new WebAssembly.RuntimeError('warmup unreachable');
    });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      await settleWarmup(() => replies.some((reply) => !reply.ok && reply.terminal === true));
      expect(replies.find((reply) => !reply.ok && reply.terminal)).toMatchObject({
        id: 0, ok: false, terminal: true,
        error: oom
          ? 'Document worker ran out of memory allocating 64 bytes: warmup unreachable'
          : 'Document worker trapped: warmup unreachable',
        ...(oom ? { outOfMemory: true } : {}),
      });
      expect(client.commandFailure).toMatchObject({ code: oom ? 'out-of-memory' : 'trap' });
      expect(await w.send({ type: 'revisionCount' })).toMatchObject({ ok: false, terminal: true });
      expect(w.harness.warmSave).toHaveBeenCalledTimes(1);
    } finally {
      client.destroy();
    }
  });

  test('a runtime error reading warmup headroom still reports a terminal trap', async () => {
    const { w, client, replies } = await preparedSaveWorker();
    const memories = w.harness.memories;
    Object.defineProperty(w.harness, 'memories', {
      configurable: true, get() { throw new WebAssembly.RuntimeError('headroom unreachable'); },
    });
    try {
      advanceTimers(SAVE_WARMUP_INPUT_IDLE_MS);
      expect(replies.at(-1)).toMatchObject({
        id: 0, ok: false, terminal: true, memory: [],
        error: 'Document worker trapped: headroom unreachable',
      });
      expect(client.commandFailure).toMatchObject({ code: 'trap' });
      expect(w.harness.warmSave).not.toHaveBeenCalled();
    } finally {
      Object.defineProperty(w.harness, 'memories', { configurable: true, writable: true, value: memories });
      client.destroy();
    }
  });

  test('command editor frames do not preload save wasm without save intent', async () => {
    const { w, client, posted } = await commandWorker();
    advanceTimers(0);
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    const initial = await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1] });
    expect(initial.frame.payload.stagedPresentation?.pages).toHaveLength(1);
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    expect(armedBudgets()).toEqual([]);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    expect(posted.some((request) => request.type === 'save')).toBe(false);
    await client.requestFullFrame();
    advanceTimers(0);
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
  });

  test('save intent preloads save wasm once without queueing work or changing the document', async () => {
    const { w, client, posted } = await commandWorker();
    await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1] });
    const scheduler = w.harness.scheduler!;
    const before = { version: scheduler.version, generation: scheduler.generation, sequence: client.stateSequence() };
    const messages = w.harness.messages.length;
    const replies = w.answered.length;
    client.prepareSave();
    client.prepareSave();
    expect(armedBudgets()).toEqual([0]);
    expect(w.harness.messages).toHaveLength(messages);
    expect(w.answered).toHaveLength(replies);
    expect({ version: scheduler.version, generation: scheduler.generation, sequence: client.stateSequence() }).toEqual(before);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave.mock.calls.map(([module]) => module).sort()).toEqual(['opc', 'parse']);
    client.prepareSave();
    advanceTimers(0);
    expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
    expect(posted.some(request => request.type === 'save')).toBe(false);
  });

  test('save wasm loading does not hold command frames or document reads', async () => {
    const { w, client } = await commandWorker();
    const loading = deferred();
    w.harness.preloadSave.mockImplementation(async () => loading.promise);
    try {
      await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1] });
      client.prepareSave();
      advanceTimers(0);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
      expect((await client.requestFullFrame()).frame).toBeDefined();
      expect(await client.revisionCount()).toBe(0);
    } finally {
      loading.resolve();
    }
  });

  test('read-only command frames and save intent never preload save wasm', async () => {
    const { w, client } = await commandWorker();
    try {
      expect((await client.commandInit({ ...COMMAND_INIT, readOnly: true })).editState.readOnly).toBe(true);
      await client.requestFullFrame();
      client.prepareSave();
      expect(armedBudgets()).toEqual([]);
      advanceTimers(0);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.preloadSave).not.toHaveBeenCalled();
      advanceTimers(3_000);
      expect(w.harness.warmSave).not.toHaveBeenCalled();
    } finally {
      client.destroy();
    }
  });

  test('a queued viewer preload rechecks read-only command state', async () => {
    const { w, client } = await commandWorker();
    try {
      const framed = await w.send({
        type: 'bootstrap', opened: true, extras: '{}', expectedFrameEpoch: 0,
        snapshot: {
          clientId: 1, state: new Uint8Array(), selection: null,
          fonts: [], fontsRevision: 0, renderInputs: [], measureInputs: [],
          layoutInput: '', layoutWithRegions: false, layoutRevision: 1,
        },
      });
      expect(framed).toMatchObject({ ok: true, frame: expect.any(ArrayBuffer) });
      client.prepareSave();
      expect(armedBudgets()).toEqual([0]);
      await client.commandInit({ ...COMMAND_INIT, readOnly: true });
      advanceTimers(0);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.preloadSave).not.toHaveBeenCalled();
      expect(armedBudgets()).toEqual([]);
    } finally {
      client.destroy();
    }
  });

  test('replica frames without an opened source never schedule save wasm', async () => {
    const w = worker();
    expect(await w.bootstrap()).toMatchObject({ ok: true, frame: expect.any(ArrayBuffer) });
    w.scope.onmessage({ data: { id: 999, type: 'prepare-save' } });
    expect(armedBudgets()).toEqual([]);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
  });

  test('a whole parsed source shown as a preview never schedules save wasm', async () => {
    const w = worker();
    Object.assign(w.harness.session, {
      clientId: 1,
      openDocument() {},
      layoutDocumentWithRegionsPrefixRetainedJson: () => '{"layout":{"pages":[{}]}}',
      buildDisplayListFrame: () => {
        w.delta([1], true, 100, 1);
        return new Uint8Array([1]);
      },
    });
    const framed = await w.send({
      type: 'openSource',
      source: {
        document: { package: { document: { content: [] } } },
        preview: { layoutInput: '{}' },
      },
    });
    expect(framed).toMatchObject({ ok: true, frame: expect.any(ArrayBuffer), documentPreview: true });
    w.scope.onmessage({ data: { id: 999, type: 'prepare-save' } });
    expect(armedBudgets()).toEqual([]);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    advanceTimers(3_000);
    expect(w.harness.warmSave).not.toHaveBeenCalled();
  });

  test.each(['none', 'queued', 'loading'])('save awaits the shared preload with intent=%s', async (intent) => {
    const { w, client } = await commandWorker();
    const loading = deferred();
    const save = mock(async () => new ArrayBuffer(4));
    Object.assign(w.harness.session, { save, commentProjection: () => null });
    w.harness.preloadSave.mockImplementation(async () => loading.promise);
    let saving: ReturnType<typeof client.save> | undefined;
    try {
      await client.commandInit(COMMAND_INIT);
      expect(armedBudgets()).toEqual([]);
      if (intent !== 'none') client.prepareSave();
      if (intent === 'loading') {
        advanceTimers(0);
        await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
        expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
        await client.requestFullFrame();
        expect(armedBudgets()).toEqual([]);
      }
      saving = client.save({ comments: [] });
      void saving.catch(() => {});
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(save).not.toHaveBeenCalled();
      expect(w.harness.preloadSave.mock.calls.map(([module]) => module).sort()).toEqual(['opc', 'parse']);
      expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
      loading.resolve();
      expect((await saving).bytes.byteLength).toBe(4);
      await client.save({ comments: [] });
      expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
      expect(save).toHaveBeenCalledTimes(2);
      expect(armedBudgets()).toEqual([]);
    } finally {
      loading.resolve();
      await saving?.catch(() => {});
      client.destroy();
    }
  });

  test('save retries a rejected background preload', async () => {
    const { w, client } = await commandWorker();
    const save = mock(async () => new ArrayBuffer(4));
    Object.assign(w.harness.session, { save, commentProjection: () => null });
    w.harness.preloadSave.mockRejectedValueOnce(new Error('download interrupted'));
    try {
      await client.commandInit(COMMAND_INIT);
      client.prepareSave();
      advanceTimers(0);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
      expect((await client.save({ comments: [] })).bytes.byteLength).toBe(4);
      expect(w.harness.preloadSave).toHaveBeenCalledTimes(4);
      expect(save).toHaveBeenCalledTimes(1);
    } finally {
      client.destroy();
    }
  });

  test.each([false, true])('save intent preloads only a saveable viewer document, preview=%s', async (preview) => {
    const w = worker();
    Object.assign(w.harness.session, { openDocx: () => '{}', openDocxPreview: () => '{}' });
    expect((await w.send({
      type: 'open', bytes: new ArrayBuffer(1), ...(preview ? { previewBlocks: 1 } : {}),
    })).ok).toBe(true);
    advanceTimers(0);
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    w.delta([1], true, 100, 1);
    const framed = await w.send({
      type: 'bootstrap', opened: true, extras: '{}', expectedFrameEpoch: 0,
      snapshot: {
        clientId: 1, state: new Uint8Array(), selection: null,
        fonts: [], fontsRevision: 0, renderInputs: [], measureInputs: [],
        layoutInput: '', layoutWithRegions: false, layoutRevision: 1,
      },
    });
    expect(framed).toMatchObject({ ok: true, frame: expect.any(ArrayBuffer) });
    expect(framed.ok && framed.documentPreview).toBe(preview ? true : undefined);
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    expect(armedBudgets()).toEqual([]);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
    w.scope.onmessage({ data: { id: 999, type: 'prepare-save' } });
    expect(armedBudgets()).toEqual(preview ? [] : [0]);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave.mock.calls.map(([module]) => module).sort()).toEqual(preview ? [] : ['opc', 'parse']);
  });

  test('cancels the deferred save preload when its document is destroyed', async () => {
    const { w, client } = await commandWorker();
    await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1] });
    client.prepareSave();
    expect(armedBudgets()).toEqual([0]);
    w.scope.onmessage({ data: { id: 999, type: 'destroy' } });
    expect((await w.send({ type: 'warm' })).ok).toBe(true);
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).not.toHaveBeenCalled();
  });

  test('handles an in-flight preload rejection after document destruction', async () => {
    const { w, client } = await commandWorker();
    const loading = deferred();
    w.harness.preloadSave.mockImplementation(async () => {
      await loading.promise;
      throw new Error('download interrupted after close');
    });
    try {
      await client.commandInit(COMMAND_INIT);
      client.prepareSave();
      advanceTimers(0);
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
      w.scope.onmessage({ data: { id: 999, type: 'destroy' } });
      expect((await w.send({ type: 'warm' })).ok).toBe(true);
      loading.resolve();
      await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
      expect(armedBudgets()).toEqual([]);
      expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
    } finally {
      loading.resolve();
      client.destroy();
    }
  });

  test('retries a failed background save preload only on later save intent', async () => {
    const { w, client } = await commandWorker();
    w.harness.preloadSave.mockRejectedValueOnce(new Error('download interrupted'));
    await client.commandInit({ ...COMMAND_INIT, displayWindow: [0, 1] });
    client.prepareSave();
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
    expect((await client.requestFullFrame()).frame).toBeDefined();
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave).toHaveBeenCalledTimes(2);
    client.prepareSave();
    advanceTimers(0);
    await new Promise<void>((resolve) => realSetTimeout(resolve, 0));
    expect(w.harness.preloadSave.mock.calls.map(([module]) => module).sort()).toEqual(['opc', 'opc', 'parse', 'parse']);
    expect(await client.revisionCount()).toBe(0);
  });

  test('waits for the host module outside the request queue and does not answer it', async () => {
    const w = worker();
    const module = new WebAssembly.Module(
      new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00])
    );
    const { reply: warm, started } = hostWarm(w);
    const bootstrap = w.bootstrap();
    await started;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    advanceTimers(RESIDENT_HOST_MODULE_WAIT_MS - 1);
    await Promise.resolve();
    expect(w.harness.preloadInputs).toEqual([]);
    expect(w.harness.initializations).toBe(0);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([]);
    w.scope.onmessage({ data: { type: 'editModule', module } });
    expect((await warm).ok).toBe(true);
    expect((await bootstrap).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([module, undefined]);
    expect(w.harness.initializations).toBe(1);
    expect(w.answered).toEqual([1, 2]);
    expect(armedBudgets()).toEqual([]);
    advanceTimers(1);
    w.scope.onmessage({ data: { type: 'editModule', module: null } });
    expect((await w.send({ type: 'warm', hostModule: true })).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([module, undefined, module]);
    expect(w.answered).toEqual([1, 2, 3]);
  });

  test('waits for a fresh host module after a failed warm', async () => {
    const w = worker();
    const bytes = new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00]);
    const moduleA = new WebAssembly.Module(bytes);
    const moduleB = new WebAssembly.Module(bytes);
    w.harness.failWarm = new Error('init failed');
    const { reply: warm, started } = hostWarm(w);
    await started;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    const firstTimers = [...timers.keys()];
    w.scope.onmessage({ data: { type: 'editModule', module: moduleA } });
    const failed = await warm;
    expect(failed).toMatchObject({ id: 1, ok: false, error: 'init failed' });
    expect(failed).not.toHaveProperty('terminal');
    expect(w.harness.preloadInputs).toEqual([moduleA]);
    expect(w.harness.initializations).toBe(0);
    expect(w.answered).toEqual([1]);
    expect(armedBudgets()).toEqual([]);

    const { reply: retry, started: retryStarted } = hostWarm(w);
    await retryStarted;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    expect([...timers.keys()]).not.toEqual(firstTimers);
    advanceTimers(RESIDENT_HOST_MODULE_WAIT_MS - 1);
    await Promise.resolve();
    expect(w.harness.preloadInputs).toEqual([moduleA]);
    expect(w.harness.initializations).toBe(0);
    expect(w.answered).toEqual([1]);

    w.scope.onmessage({ data: { type: 'editModule', module: moduleB } });
    expect(await retry).toMatchObject({ id: 2, ok: true });
    expect(w.harness.preloadInputs).toEqual([moduleA, moduleB]);
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([1, 2]);
    expect(armedBudgets()).toEqual([]);
  });

  test('falls back to the asset preload when the host sends null', async () => {
    const w = worker();
    const { reply: warm, started } = hostWarm(w);
    await started;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    w.scope.onmessage({ data: { type: 'editModule', module: null } });
    expect((await warm).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([undefined]);
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([1]);
    expect(armedBudgets()).toEqual([]);
  });

  test('falls back at once when the host sends a value that is not a module', async () => {
    const w = worker();
    const { reply: warm, started } = hostWarm(w);
    await started;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    expect(w.harness.preloadInputs).toEqual([]);
    expect(w.answered).toEqual([]);
    w.scope.onmessage({ data: { type: 'editModule', module: {} as WebAssembly.Module } });
    expect((await warm).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([undefined]);
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([1]);
    expect(armedBudgets()).toEqual([]);
  });

  test('falls back at once when the host module message cannot be received', async () => {
    const w = worker();
    const { reply: warm, started } = hostWarm(w);
    await started;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    w.scope.onmessageerror?.();
    expect((await warm).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([undefined]);
    expect(w.answered).toEqual([1]);
    expect(armedBudgets()).toEqual([]);
  });

  test('falls back after the host module wait expires and ignores late modules', async () => {
    const w = worker();
    const module = new WebAssembly.Module(
      new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00])
    );
    const { reply: warm, started } = hostWarm(w);
    await started;
    expect(armedBudgets()).toEqual([RESIDENT_HOST_MODULE_WAIT_MS]);
    advanceTimers(RESIDENT_HOST_MODULE_WAIT_MS - 1);
    await Promise.resolve();
    expect(w.harness.preloadInputs).toEqual([]);
    expect(w.harness.initializations).toBe(0);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([]);
    advanceTimers(1);
    w.scope.onmessage({ data: { type: 'editModule', module } });
    expect((await warm).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([undefined]);
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([1]);
    expect(armedBudgets()).toEqual([]);
    w.scope.onmessage({ data: { type: 'editModule', module } });
    expect((await w.send({ type: 'warm', hostModule: true })).ok).toBe(true);
    expect(w.harness.preloadInputs).toEqual([undefined, undefined]);
    expect(w.answered).toEqual([1, 2]);
  });

  test('initializes wasm without creating a session, then bootstraps a frame', async () => {
    const w = worker();
    expect(await w.send({ type: 'warm' })).toMatchObject({ ok: true });
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.harness.preloadInputs).toEqual([undefined]);
    expect(await w.build([])).toMatchObject({
      ok: false,
      error: 'Document worker is not initialized',
    });
    expect(await w.bootstrap()).toMatchObject({ ok: true, layoutRevision: 1 });
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(1);
    expect((await w.attach([1])).ok).toBe(true);
    expect(w.harness.rasterized).toEqual([1]);
  });

  test('retries initialization after a failed warm, including a wasm runtime error', async () => {
    const w = worker();
    w.harness.failWarm = new WebAssembly.RuntimeError('init failed');
    const failed = await w.send({ type: 'warm' });
    expect(failed).toMatchObject({ ok: false, error: 'init failed' });
    expect(failed).not.toHaveProperty('terminal');
    expect(w.harness.sessionsCreated).toBe(0);
    expect((await w.bootstrap()).ok).toBe(true);
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(1);
  });

  test('queues bootstrap behind an in-flight warm', async () => {
    const w = worker();
    const loading = deferred();
    w.harness.preloadBlock = loading.promise;
    const started = deferred();
    const preload = w.harness.preload;
    w.harness.preload = async (...args) => {
      started.resolve();
      return preload(...args);
    };
    const warm = w.send({ type: 'warm' });
    const bootstrap = w.bootstrap();
    await started.promise;
    expect(w.harness.sessionsCreated).toBe(0);
    expect(w.answered).toEqual([]);
    loading.resolve();
    expect((await warm).ok).toBe(true);
    expect((await bootstrap).ok).toBe(true);
    expect(w.answered).toEqual([1, 2]);
    expect(w.harness.initializations).toBe(1);
  });
});

describe('document worker page damage', () => {
  test('frame requests opt into windowed incremental builds only with a display window', async () => {
    const w = worker();
    expect((await w.bootstrap()).ok).toBe(true);
    expect(w.harness.windowedIncrementalBuilds).toEqual([false]);
    expect((await w.build([], 100, null, [8, 11])).ok).toBe(true);
    expect(w.harness.displayWindows).toEqual([[8, 11]]);
    expect(w.harness.retainBuiltPages).toEqual([false]);
    expect(w.harness.windowedIncrementalBuilds).toEqual([false, true]);
    expect((await w.build([])).ok).toBe(true);
    expect(w.harness.displayWindows).toEqual([[8, 11]]);
    expect(w.harness.retainBuiltPages).toEqual([false]);
    expect(w.harness.windowedIncrementalBuilds).toEqual([false, true, false]);
    expect((await w.build([], 100, null, [8, 11], true)).ok).toBe(true);
    expect(w.harness.retainBuiltPages).toEqual([false, true]);
    expect((await w.build([], 100, null, [8, 11])).ok).toBe(true);
    expect(w.harness.retainBuiltPages).toEqual([false, true, false]);
  });

  test('input and delete requests without a display window disable a previous opt-in', async () => {
    const w = worker();
    await w.bootstrap();
    const loc = { story: 'body', paraId: 'p1', offset: 1 };
    const options = {
      selection: { anchor: loc, head: loc },
      profile: false,
      paintCaret: false,
    };
    expect((await w.build([], 100, caret(1), [8, 11])).ok).toBe(true);
    expect(
      (
        await w.send({
          type: 'applyInput',
          text: 'x',
          expectedFrameEpoch: 2,
          ...options,
        })
      ).ok
    ).toBe(true);
    expect((await w.build([], 100, caret(1), [8, 11])).ok).toBe(true);
    expect(
      (
        await w.send({
          type: 'applyDelete',
          direction: 'backward',
          count: 1,
          expectedFrameEpoch: 4,
          ...options,
        })
      ).ok
    ).toBe(true);
    expect(w.harness.windowedIncrementalBuilds).toEqual([false, true, false, true, false]);
  });

  test('a bootstrap that keeps surfaces paints the next document into the attached canvases', async () => {
    const w = worker();
    await w.bootstrap(3);
    await w.attach([1, 2]);
    w.resetCalls();
    expect((await w.bootstrap(3, { keepSurfaces: true })).ok).toBe(true);
    expect(w.harness.presented).toEqual([1, 2]);
    w.resetCalls();
    await w.bootstrap(3);
    expect(w.harness.presented).toEqual([]);
  });

  test('paints each page once while a three-page window crosses twelve pages', async () => {
    const w = worker();
    await w.bootstrap(12);
    for (let first = 1; first <= 10; first++) {
      expect((await w.attach([first, first + 1, first + 2])).ok).toBe(true);
    }
    expect(w.harness.rasterized).toEqual(Array.from({ length: 12 }, (_, index) => index + 1));
  });

  test('replays only entering pages after successful presentation', async () => {
    const w = worker();
    expect((await w.bootstrap()).ok).toBe(true);
    expect((await w.attach([1, 2])).ok).toBe(true);
    expect(w.harness.rasterized).toEqual([1, 2]);
    w.resetCalls();
    expect((await w.attach([2, 3])).ok).toBe(true);
    expect(w.harness.rasterized).toEqual([3]);
    expect(w.surfaces.get('1')!.pixels).toBeNull();
    w.resetCalls();
    await w.attach([2, 3]);
    expect(w.harness.rasterized).toEqual([]);
    await w.attach([1, 2]);
    expect(w.harness.rasterized).toEqual([1]);
  });

  test('retains failed frame damage across a newer clean frame', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([1, 2]);
    w.resetCalls();
    w.harness.failRaster = 1;
    expect((await w.build([1], 120)).ok).toBe(false);
    expect(w.surfaces.get('1')!.pixels).toBe('1:100');
    w.resetCalls();
    expect((await w.build([])).ok).toBe(true);
    expect(w.harness.rasterized).toEqual([1]);
    expect(w.surfaces.get('1')!.pixels).toBe('1:120');
    w.resetCalls();
    await w.build([]);
    expect(w.harness.rasterized).toEqual([]);
  });

  test('finishes rejected-batch writers before a queued frame can reuse their buffers', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([1, 2]);
    const oldStarted = deferred();
    const releaseOld = deferred();
    const oldFinished = deferred();
    const retryStarted = deferred();
    const releaseRetry = deferred();
    const rasterize = w.harness.rasterize;
    let retryWriting = false;
    w.harness.rasterize = async (...args) => {
      const page = args[1];
      if (page.pageIndex === 1 && page.width === 120) {
        oldStarted.resolve();
        await releaseOld.promise;
        await rasterize(...args);
        oldFinished.resolve();
        return;
      }
      if (page.pageIndex === 0 && page.width === 140) {
        retryWriting = true;
        retryStarted.resolve();
        await releaseRetry.promise;
      }
      await rasterize(...args);
    };
    w.harness.failRaster = 1;
    let failedReplyArrived = false;
    const failed = w.build([1, 2], 120).then((reply) => {
      failedReplyArrived = true;
      return reply;
    });
    await oldStarted.promise;
    const retry = w.build([1, 2], 140);
    await new Promise((resolve) => setTimeout(resolve, 0));
    const beforeRelease = { failedReplyArrived, retryWriting };
    releaseOld.resolve();
    await oldFinished.promise;
    await retryStarted.promise;
    releaseRetry.resolve();
    expect((await failed).ok).toBe(false);
    expect((await retry).ok).toBe(true);
    expect(w.surfaces.get('2')!.pixels).toBe('2:140');
    expect(beforeRelease).toEqual({ failedReplyArrived: false, retryWriting: false });
  });

  test('retries every unpresented page after a failed zoom change', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([1, 2]);
    await w.build([]);
    w.harness.failRaster = 2;
    expect((await w.attach([1, 2], 2)).ok).toBe(false);
    w.resetCalls();
    expect((await w.attach([1, 2], 2)).ok).toBe(true);
    expect(w.harness.rasterized).toEqual([1, 2]);
    expect(w.surfaces.get('1')!.width).toBe(200);
    expect(w.surfaces.get('2')!.width).toBe(200);
  });

  test('consumes only pages successfully presented before a presentation failure', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([1, 2]);
    w.harness.failPresent = 2;
    expect((await w.build([1, 2], 130)).ok).toBe(false);
    expect(w.surfaces.get('1')!.pixels).toBe('1:130');
    expect(w.surfaces.get('2')!.pixels).toBe('2:100');
    w.resetCalls();
    expect((await w.build([])).ok).toBe(true);
    expect(w.harness.rasterized).toEqual([2]);
    expect(w.harness.presented).toEqual([2]);
    expect(w.surfaces.get('2')!.pixels).toBe('2:130');
  });

  test('reuses clean caret buffers and rerasterizes detached buffers when gaining a caret', async () => {
    const w = worker();
    await w.bootstrap();
    await w.attach([1, 2]);
    await w.build([1], 120, caret(1));
    w.resetCalls();
    await w.attach([1, 2], 1, '#f00');
    expect(w.harness.rasterized).toEqual([]);
    expect(w.surfaces.get('1')!.pixels).toBe('1:120|caret:#f00');
    await w.send({ type: 'eraseCaret' });
    expect(w.harness.rasterized).toEqual([]);
    expect(w.surfaces.get('1')!.pixels).toBe('1:120');
    w.resetCalls();
    await w.build([], 100, caret(1));
    expect(w.harness.rasterized).toEqual([1]);
    w.resetCalls();
    await w.build([], 100, caret(2));
    expect(w.harness.rasterized).toEqual([2]);
    expect(w.surfaces.get('1')!.pixels).toBe('1:120');
    expect(w.surfaces.get('2')!.pixels).toBe('2:100|caret:#f00');
  });
});

describe('document worker layout ownership', () => {
  test('returns the layout it ran and completes the frame extras from it', async () => {
    const w = worker();
    expect((await w.send({ type: 'warm' })).ok).toBe(true);
    expect(w.harness.sessionsCreated).toBe(0);
    const extras: string[] = [];
    const layoutJson = JSON.stringify({
      layout: { pages: [] },
      headersFooters: { parts: [] },
      notesConverged: true,
    });
    let epoch = 0;
    const layouts: string[] = [];
    Object.assign(w.harness.session, {
      layoutDocumentWithRegionsRetainedJson: () => {
        layouts.push('reply');
        return layoutJson;
      },
      layoutDocumentWithRegionsRetained: () => layouts.push('retained'),
      retainedHeadersFootersJson: () => JSON.stringify({ parts: [] }),
      residentCaretSnapshot: () => ({ frameEpoch: epoch, caretRect: null }),
      buildDisplayListFrame: (input: string) => {
        extras.push(input);
        epoch += 1;
        w.harness.delta = {
          protocolVersion: 1,
          full: true,
          frameEpoch: epoch,
          baseFrameEpoch: 0,
          docEpoch: epoch,
          layoutEpoch: epoch,
          pageCount: 0,
          operations: [],
          bytes: new Uint8Array(),
        };
        return new Uint8Array([0]);
      },
    });
    const snapshot = {
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [],
      renderInputs: [],
      measureInputs: [],
      layoutInput: '{}',
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
    };
    const reply = await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: 'unused',
      snapshot,
      layoutExtras: JSON.stringify({ resolvedCommentIds: [4], fontChains: { 'a|0|0': [1] } }),
    });
    expect(reply.ok && reply.layoutJson).toBe(layoutJson);
    expect(w.harness.initializations).toBe(1);
    expect(w.harness.sessionsCreated).toBe(1);
    expect(extras).toEqual([
      '{"headersFooters":{"parts":[]},"fontChains":{"a|0|0":[1]},"resolvedCommentIds":[4]}',
    ]);
    expect(w.harness.directBatches).toEqual([]);

    const plain = await w.send({
      type: 'sync',
      expectedFrameEpoch: 0,
      extras: 'given',
      paintCaret: false,
      snapshot,
    });
    expect(plain.ok && plain.layoutJson).toBeUndefined();
    expect(extras.at(-1)).toBe('given');
    expect(layouts).toEqual(['reply', 'retained']);
  });

  test('marks a replica as a preview or not before it lays it out', async () => {
    const w = worker();
    const calls: string[] = [];
    Object.assign(w.harness.session, {
      loadState: () => calls.push('load'),
      setPartialDocument: (partial: boolean) => calls.push(`partial:${partial}`),
      layoutDocumentWithRegionsRetained: () => calls.push('layout'),
    });
    const snapshot = {
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [],
      renderInputs: [],
      measureInputs: [],
      layoutInput: '{}',
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
    };
    await w.send({ type: 'bootstrap', expectedFrameEpoch: 0, extras: '{}', snapshot });
    expect(calls).toEqual(['load', 'partial:false', 'layout']);
    calls.length = 0;
    await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '{}',
      snapshot: { ...snapshot, partialDocument: true },
    });
    expect(calls).toEqual(['load', 'partial:true', 'layout']);
    calls.length = 0;
    // A complete document synced into the same session is no longer a preview's.
    await w.send({ type: 'sync', expectedFrameEpoch: 0, extras: '{}', paintCaret: false, snapshot });
    expect(calls).toEqual(['load', 'partial:false', 'layout']);
  });

  test('builds only the pages a cut preview lays out like the whole document', async () => {
    const w = worker();
    let epoch = 0;
    const built: number[][] = [];
    const frame = (full: boolean) => {
      epoch += 1;
      w.harness.delta = {
        protocolVersion: 1,
        full,
        frameEpoch: epoch,
        baseFrameEpoch: full ? 0 : epoch - 1,
        docEpoch: epoch,
        layoutEpoch: epoch,
        pageCount: 0,
        operations: [],
        bytes: new Uint8Array(),
      };
      return new Uint8Array([0]);
    };
    Object.assign(w.harness.session, {
      layoutDocumentWithRegionsPrefixRetainedJson: () =>
        '{"layout":{"pages":[1,2,3]},"notesConverged":true}',
      residentCaretSnapshot: () => ({ frameEpoch: epoch, caretRect: null }),
      buildDisplayListFrame: () => frame(true),
      buildDisplayPagesFrame: (pages: number[]) => {
        built.push(pages);
        return frame(false);
      },
    });
    const snapshot = {
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [],
      renderInputs: [],
      measureInputs: [],
      layoutInput: '{}',
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
      partialDocument: true,
    };
    // The seed ran out on its third page, so only its first is final.
    await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '',
      snapshot,
      layoutExtras: '{}',
      provisionalPages: 3,
      displayWindow: [0, 2],
    });
    expect(w.harness.displayWindows.at(-1)).toEqual([0, 1]);
    await w.send({
      type: 'buildFrame',
      extras: '',
      expectedFrameEpoch: epoch,
      paintCaret: false,
      displayWindow: [0, 3],
    });
    expect(w.harness.displayWindows.at(-1)).toEqual([0, 1]);
    await w.send({ type: 'buildPages', pages: [0, 1, 2], expectedFrameEpoch: epoch, paintCaret: false });
    expect(built).toEqual([[0]]);
    await w.send({
      type: 'sync',
      expectedFrameEpoch: epoch,
      extras: '',
      paintCaret: false,
      snapshot: { ...snapshot, partialDocument: false },
      layoutExtras: '{}',
      provisionalPages: 3,
      displayWindow: [0, 3],
    });
    expect(w.harness.displayWindows.at(-1)).toEqual([0, 3]);
    await w.send({ type: 'buildPages', pages: [0, 1, 2], expectedFrameEpoch: epoch, paintCaret: false });
    expect(built).toEqual([[0], [0, 1, 2]]);
  });

  test('lays out the media sources a snapshot carries, and clears them when it carries none', async () => {
    const w = worker();
    const loaded: string[] = [];
    Object.assign(w.harness.session, {
      loadMediaSources: (json: string) => loaded.push(json),
      layoutDocumentWithRegionsRetainedJson: () =>
        JSON.stringify({ layout: { pages: [] }, notesConverged: true }),
    });
    const snapshot = {
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [],
      renderInputs: [],
      measureInputs: [],
      layoutInput: '{}',
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
    };
    await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '{}',
      snapshot: { ...snapshot, mediaSources: '{"sources":1}' },
    });
    await w.send({ type: 'sync', expectedFrameEpoch: 0, extras: '{}', paintCaret: false, snapshot });
    expect(loaded).toEqual(['{"sources":1}', '']);
  });

  test('lays out the note separators a snapshot carries, clears absent ones, and preserves worker-owned ones', async () => {
    const w = worker();
    const loaded: Uint8Array[] = [];
    Object.assign(w.harness.session, {
      loadNoteSeparators: (state: Uint8Array) => loaded.push(state),
      layoutDocumentWithRegionsRetainedJson: () =>
        JSON.stringify({ layout: { pages: [] }, notesConverged: true }),
    });
    const snapshot: YrsResidentWorkerSnapshot = {
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [],
      renderInputs: [],
      measureInputs: [],
      layoutInput: '{}',
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
    };
    const noteSeparators = new Uint8Array([1, 2, 3]);
    await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '{}',
      snapshot: { ...snapshot, noteSeparators },
    });
    expect(loaded[0]).toBe(noteSeparators);
    await w.send({ type: 'sync', expectedFrameEpoch: 0, extras: '{}', paintCaret: false, snapshot });
    expect(loaded).toEqual([noteSeparators, new Uint8Array(0)]);
    for (const workerSnapshot of [{ ...snapshot, noteSeparators }, snapshot]) {
      await w.send({
        type: 'sync',
        expectedFrameEpoch: 0,
        extras: '{}',
        paintCaret: false,
        snapshot: { ...workerSnapshot, workerAuthoritative: true },
      });
    }
    expect(loaded).toHaveLength(2);
  });

  test('finishes a provisional layout on request and before other work', async () => {
    const w = worker();
    const extras: string[] = [];
    const calls: string[] = [];
    let epoch = 0;
    const provisional = '{"layout":{"pages":[1]},"notesConverged":true,"provisional":true}';
    const full = '{"layout":{"pages":[1,2]},"notesConverged":true}';
    let headersFooters = '{"parts":["full"]}';
    Object.assign(w.harness.session, {
      layoutDocumentWithRegionsPrefixRetainedJson: (_input: string, pages: number) => {
        calls.push(`prefix:${pages}`);
        return provisional;
      },
      layoutDocumentWithRegionsRetainedJson: () => {
        calls.push('full');
        return full;
      },
      retainedHeadersFootersJson: () => headersFooters,
      residentCaretSnapshot: () => ({ frameEpoch: epoch, caretRect: null }),
      buildDisplayListFrame: (input: string) => {
        extras.push(input);
        epoch += 1;
        w.harness.delta = {
          protocolVersion: 1,
          full: true,
          frameEpoch: epoch,
          baseFrameEpoch: 0,
          docEpoch: epoch,
          layoutEpoch: epoch,
          pageCount: 0,
          operations: [],
          bytes: new Uint8Array(),
        };
        return new Uint8Array([0]);
      },
    });
    const snapshot = {
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [],
      renderInputs: [],
      measureInputs: [],
      layoutInput: '{}',
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
    };
    const bootstrap = await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '',
      snapshot,
      layoutExtras: '{}',
      provisionalPages: 3,
    });
    expect(bootstrap.ok && bootstrap.layoutJson).toBe(provisional);
    expect(bootstrap.ok && bootstrap.layoutProvisional).toBe(true);
    expect(calls).toEqual(['prefix:3']);

    const completed = await w.send({ type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(completed.ok && completed.layoutProvisional).toBeUndefined();
    expect(calls).toEqual(['prefix:3', 'full']);
    expect(extras).toHaveLength(2);

    const again = await w.send({ type: 'completeLayout', expectedFrameEpoch: 2, paintCaret: false });
    expect(again.ok && again.frame).toBeUndefined();

    await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '',
      snapshot,
      layoutExtras: '{}',
      provisionalPages: 3,
    });
    await w.send({ type: 'buildFrame', extras: 'given', expectedFrameEpoch: 3, paintCaret: false });
    expect(calls.slice(2)).toEqual(['prefix:3', 'full']);
    // A later edit changes what the session retains; the completed layout's reply keeps its own.
    headersFooters = '{"parts":["edited"]}';
    const late = await w.send({ type: 'completeLayout', expectedFrameEpoch: 4, paintCaret: false });
    expect(late.ok && late.layoutJson).toBe(full);
    expect(extras.at(-1)).toBe('{"headersFooters":{"parts":["full"]}}');
    expect(calls).toHaveLength(4);

    await w.send({
      type: 'bootstrap',
      expectedFrameEpoch: 0,
      extras: '',
      snapshot,
      layoutExtras: '{}',
      provisionalPages: 3,
    });
    Object.assign(w.harness.session, {
      setSelection: () => {},
      applyInput: (_text: string, expected: number) => {
        calls.push('input');
        const session = w.harness.session as unknown as {
          buildDisplayListFrame: (input: string, expected: number) => Uint8Array;
        };
        return session.buildDisplayListFrame('input', expected);
      },
    });
    // A header caret needs no body caret geometry from the stub.
    const loc = { story: 'header1', paraId: '1', offset: 0 };
    const selection = { anchor: loc, head: loc };
    await w.send({
      type: 'applyInput',
      text: 'x',
      selection,
      expectedFrameEpoch: epoch,
      profile: false,
      paintCaret: false,
    });
    expect(calls.slice(4)).toEqual(['prefix:3', 'full', 'input']);
    // The edit re-paginated: a completion built now would pair its cached headers with the new pages.
    const framesBefore = extras.length;
    const afterEdit = await w.send({ type: 'completeLayout', expectedFrameEpoch: epoch, paintCaret: false });
    expect(afterEdit.ok && afterEdit.frame).toBeUndefined();
    expect(afterEdit.ok && afterEdit.layoutJson).toBeUndefined();
    expect(extras).toHaveLength(framesBefore);
  });
});

describe('document worker whole-document provisional pages', () => {
  const snapshot: YrsResidentWorkerSnapshot = {
    clientId: 1,
    state: new Uint8Array(),
    fontsRevision: 0,
    fonts: [],
    renderInputs: [],
    measureInputs: [],
    layoutInput: '{}',
    layoutWithRegions: true,
    layoutRevision: 1,
    selection: null,
  };
  const provisional = JSON.stringify({ layout: { pages: [0, 1, 2, 3, 4, 5] }, provisional: true });
  const full = JSON.stringify({ layout: { pages: [0, 1, 2, 3, 4, 5, 6] } });

  function provisionalWorker(prefixComplete = false) {
    const w = worker();
    let epoch = 0;
    const built: number[][] = [];
    const calls: string[] = [];
    const frameWindows: Array<[number, number] | undefined> = [];
    const frame = (isFull: boolean) => {
      epoch += 1;
      w.harness.delta = {
        protocolVersion: 1,
        full: isFull,
        frameEpoch: epoch,
        baseFrameEpoch: isFull ? 0 : epoch - 1,
        docEpoch: epoch,
        layoutEpoch: epoch,
        pageCount: 0,
        operations: [],
        bytes: new Uint8Array(),
      };
      return new Uint8Array([0]);
    };
    Object.assign(w.harness.session, {
      layoutDocumentWithRegionsPrefixRetainedJson: (_input: string, pages: number) => {
        calls.push(`prefix:${pages}`);
        return prefixComplete ? full : provisional;
      },
      layoutDocumentWithRegionsRetainedJson: () => {
        calls.push('full');
        return full;
      },
      beginRegionLayout: () => ({ measuredBlocks: 0, bodyBlocks: 10 }),
      resumeRegionLayout: () => ({ measuredBlocks: 10, bodyBlocks: 10, layoutJson: full }),
      residentCaretSnapshot: () => ({ frameEpoch: epoch, caretRect: null }),
      buildDisplayListFrame: () => {
        frameWindows.push(w.harness.displayWindows.at(-1));
        return frame(true);
      },
      buildDisplayPagesFrame: (pages: number[]) => {
        built.push(pages);
        return frame(false);
      },
      applyInput: () => {
        calls.push('input');
        frameWindows.push(w.harness.displayWindows.at(-1));
        return frame(true);
      },
    });
    return { w, built, calls, frameWindows, epoch: () => epoch };
  }

  test('bootstrap builds only exact prefix pages and restores the window on completion', async () => {
    const { w, built, calls, frameWindows, epoch } = provisionalWorker();
    const bootstrap = await w.send({
      type: 'bootstrap', snapshot, provisionalPages: 3, displayWindow: [0, 6],
      retainBuiltPages: true, extras: '', layoutExtras: '{}', expectedFrameEpoch: 0,
    });
    expect(bootstrap.ok && bootstrap.layoutProvisional).toBe(true);
    expect(frameWindows).toEqual([[0, 3]]);
    expect(w.harness.retainBuiltPages.at(-1)).toBe(false);
    for (const background of [false, true]) {
      const reply = await w.send({
        type: 'buildPages', pages: [2, 3, 4, 5], background,
        expectedFrameEpoch: epoch(), paintCaret: false,
      });
      expect(reply.ok).toBe(true);
    }
    expect(built).toEqual([[2], [2]]);
    const completed = await w.send({
      type: 'completeLayout', expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(frameWindows).toEqual([[0, 3], [0, 6]]);
    expect(w.harness.retainBuiltPages.at(-1)).toBe(true);
    await w.send({ type: 'buildPages', pages: [4], expectedFrameEpoch: epoch(), paintCaret: false });
    expect(built.at(-1)).toEqual([4]);
    expect(calls).toEqual(['prefix:3', 'full']);
  });

  test('worker-authoritative sync limits the prefix until sliced completion', async () => {
    const { w, built, calls, frameWindows, epoch } = provisionalWorker();
    await w.bootstrap();
    const synced = await w.send({
      type: 'sync', snapshot: { ...snapshot, workerAuthoritative: true },
      provisionalPages: 3, displayWindow: [0, 6], retainBuiltPages: true,
      extras: '', layoutExtras: '{}', expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(synced.ok && synced.layoutProvisional).toBe(true);
    expect(frameWindows.at(-1)).toEqual([0, 3]);
    expect(w.harness.retainBuiltPages.at(-1)).toBe(false);
    await w.send({
      type: 'buildPages', pages: [2, 3, 4, 5], expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(built).toEqual([[2]]);
    const completed = await w.send({
      type: 'completeLayout', expectedFrameEpoch: epoch(), paintCaret: false, sliceBlocks: 8,
    });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(frameWindows.at(-1)).toEqual([0, 6]);
    expect(w.harness.retainBuiltPages.at(-1)).toBe(true);
    await w.send({ type: 'buildPages', pages: [4], expectedFrameEpoch: epoch(), paintCaret: false });
    expect(built.at(-1)).toEqual([4]);
    expect(calls).toEqual(['prefix:3']);
  });

  test('a complete whole-document prefix is not clamped', async () => {
    const { w, built, frameWindows, epoch } = provisionalWorker(true);
    const bootstrap = await w.send({
      type: 'bootstrap', snapshot, provisionalPages: 3, displayWindow: [0, 6],
      retainBuiltPages: true, extras: '', layoutExtras: '{}', expectedFrameEpoch: 0,
    });
    expect(bootstrap.ok && bootstrap.layoutProvisional).toBeUndefined();
    expect(frameWindows).toEqual([[0, 6]]);
    expect(w.harness.retainBuiltPages.at(-1)).toBe(true);
    await w.send({
      type: 'buildPages', pages: [2, 3, 4, 5], expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(built).toEqual([[2, 3, 4, 5]]);
  });

  test('background slices build only the requested pages below the provisional limit', async () => {
    const { w, built, epoch } = provisionalWorker();
    await w.send({
      type: 'bootstrap', snapshot, provisionalPages: 6, displayWindow: [0, 10],
      extras: '', expectedFrameEpoch: 0,
    });
    const reply = await w.send({
      type: 'buildPages', pages: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9], background: true,
      expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(reply.ok).toBe(true);
    expect(built).toEqual([[0, 1, 2, 3], [4, 5]]);
  });

  test('worker-authoritative buildFrame keeps the limit and preserves an omitted window', async () => {
    const { w, built, calls, frameWindows, epoch } = provisionalWorker();
    await w.send({
      type: 'bootstrap', snapshot: { ...snapshot, workerAuthoritative: true },
      provisionalPages: 3, displayWindow: [0, 6], extras: '', expectedFrameEpoch: 0,
    });
    await w.send({
      type: 'buildFrame', displayWindow: [1, 6], retainBuiltPages: true,
      extras: '', expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(frameWindows.at(-1)).toEqual([1, 3]);
    expect(w.harness.retainBuiltPages.at(-1)).toBe(false);
    await w.send({ type: 'buildFrame', extras: '', expectedFrameEpoch: epoch(), paintCaret: false });
    expect(frameWindows.at(-1)).toEqual([1, 3]);
    expect(w.harness.windowedIncrementalBuilds.at(-1)).toBe(false);
    expect(calls).toEqual(['prefix:3']);
    await w.send({
      type: 'completeLayout', expectedFrameEpoch: epoch(), paintCaret: false,
    });
    expect(frameWindows.at(-1)).toEqual([1, 6]);
    await w.send({ type: 'buildPages', pages: [4], expectedFrameEpoch: epoch(), paintCaret: false });
    expect(built.at(-1)).toEqual([4]);
  });

  test('sync and bootstrap replace the provisional limit with a complete layout', async () => {
    const { w, built, frameWindows, epoch } = provisionalWorker();
    for (const type of ['sync', 'bootstrap'] as const) {
      await w.send({
        type: 'bootstrap', snapshot, provisionalPages: 3, displayWindow: [0, 6],
        extras: '', expectedFrameEpoch: 0,
      });
      const reply = await w.send({
        type, snapshot, displayWindow: [0, 6], extras: '',
        expectedFrameEpoch: epoch(), paintCaret: false,
      });
      expect(reply.ok).toBe(true);
      expect(frameWindows.at(-1)).toEqual([0, 6]);
      await w.send({ type: 'buildPages', pages: [4], expectedFrameEpoch: epoch(), paintCaret: false });
      expect(built.at(-1)).toEqual([4]);
    }
  });

  test('input completes the layout and lifts the limit before building its frame', async () => {
    const { w, built, calls, frameWindows, epoch } = provisionalWorker();
    await w.send({
      type: 'bootstrap', snapshot: { ...snapshot, workerAuthoritative: true },
      provisionalPages: 3, displayWindow: [0, 6], extras: '', expectedFrameEpoch: 0,
    });
    const loc = { story: 'header1', paraId: '1', offset: 0 };
    const reply = await w.send({
      type: 'applyInput', text: 'x', selection: { anchor: loc, head: loc },
      expectedFrameEpoch: epoch(), profile: false, paintCaret: false,
    });
    expect(reply.ok).toBe(true);
    expect(calls).toEqual(['prefix:3', 'full', 'input']);
    expect(frameWindows.at(-1)).toEqual([0, 6]);
    await w.send({ type: 'buildPages', pages: [4], expectedFrameEpoch: epoch(), paintCaret: false });
    expect(built.at(-1)).toEqual([4]);
  });
});

describe('document worker revision counts', () => {
  test('revisionCount excludes revisions created by worker proposals', async () => {
    const w = worker();
    let version = 'proposal-1';
    const revisions = ['document-1', 'document-2'];
    const excluded: ReadonlySet<string>[] = [];
    const engine = {
      version: () => version,
      resolveParagraphAnchor: (anchor: DocxParagraphAnchor) => ({ status: 'found', anchor }),
      applyEdits: (request: DocxEditRequest) => {
        version = 'proposal-2';
        return {
          ok: true,
          version,
          source: 'host',
          changedStories: ['body'],
          receipts: request.steps.map((_step, stepIndex) => {
            const revisionId = `worker-${stepIndex + 1}`;
            revisions.push(revisionId);
            return {
              stepIndex, changed: true, revisionIds: [revisionId],
              newParagraphs: [], removedParagraphs: [],
            };
          }),
        };
      },
    };
    Object.assign(w.harness.session, {
      proposalEngine: engine,
      geometryReader: {
        version: engine.version,
        listRevisions: () => [],
        resolveParagraphAnchor: () => ({ status: 'missing' }),
        hasStory: () => false,
      },
      storiesChangedSince: () => ({ revision: 0, stories: [] }),
    });
    w.harness.session.revisionCount = (excluding) => {
      expect(excluding).toBeInstanceOf(Set);
      excluded.push(excluding!);
      return revisions.filter((id) => !excluding!.has(id)).length;
    };
    expect((await w.bootstrap()).ok).toBe(true);
    const proposed = await w.send({
      type: 'proposal',
      operation: {
        kind: 'propose',
        request: {
          expectVersion: 'proposal-1',
          proposals: [1, 2].map<DocxProposalInput>((index) => ({
            id: `host-${index}`,
            paragraph: {
              kind: 'session', sessionId: 'session', story: 'body', paraId: `p${index}`,
            },
            suggest: { author: 'Host', date: '2026-09-30T00:00:00Z' },
            op: 'insertText',
            at: 'end',
            text: '!',
          })),
        },
      },
    });
    expect(proposed.ok && proposed.proposal?.result?.ok).toBe(true);
    expect(proposed.ok && proposed.proposal?.mirror.proposals.entries.map(
      ({ record }) => ({ id: record.id, revisionIds: record.revisionIds })
    )).toEqual([
      { id: 'host-1', revisionIds: ['worker-1'] },
      { id: 'host-2', revisionIds: ['worker-2'] },
    ]);
    expect(revisions).toEqual(['document-1', 'document-2', 'worker-1', 'worker-2']);

    const counted = await w.send({ type: 'revisionCount' });
    expect(counted.ok && counted.revisionCount).toBe(2);
    expect(excluded).toEqual([new Set(['worker-1', 'worker-2'])]);
  });

  test('revisionCount passes an empty exclusion set without a proposal registry', async () => {
    const w = worker();
    const revisions = ['document-1', 'document-2'];
    const excluded: ReadonlySet<string>[] = [];
    w.harness.session.revisionCount = (excluding) => {
      expect(excluding).toBeInstanceOf(Set);
      excluded.push(excluding!);
      return revisions.filter((id) => !excluding!.has(id)).length;
    };
    expect((await w.bootstrap()).ok).toBe(true);
    const counted = await w.send({ type: 'revisionCount' });
    expect(counted.ok && counted.revisionCount).toBe(2);
    expect(excluded).toEqual([new Set<string>()]);
  });
});

describe('document worker proposal failures', () => {
  const operations: ResidentProposalOperation[] = [
    { kind: 'propose', request: { expectVersion: 'proposal', proposals: [] } },
    {
      kind: 'setStates',
      request: { expectVersion: 'proposal', expectPreviewVersion: 0, changes: [] },
    },
    { kind: 'withdraw', request: { expectVersion: 'proposal', ids: [] } },
  ];

  function proposalWorker() {
    const w = worker();
    const engine = { version: () => 'proposal' };
    Object.assign(w.harness.session, {
      proposalEngine: engine,
      geometryReader: engine,
      storiesChangedSince: () => ({ revision: 0, stories: [] }),
    });
    return { w, engine };
  }

  for (const operation of operations) {
    test(
      `a reply failure after ${operation.kind} returns is terminal without document updates`,
      async () => {
        const { w } = proposalWorker();
        expect((await w.bootstrap()).ok).toBe(true);
        w.harness.session.encodeStateVector = () => {
          throw new Error('state vector failed');
        };
        const failed = await w.send({ type: 'proposal', operation });
        expect(failed).toMatchObject({
          ok: false,
          terminal: true,
          error: 'state vector failed',
        });
        expect(w.answered.filter((id) => id === failed.id)).toHaveLength(1);
      }
    );
  }

  test('a reply failure after a proposal snapshot is not terminal', async () => {
    const { w } = proposalWorker();
    expect((await w.bootstrap()).ok).toBe(true);
    const encodeStateVector = w.harness.session.encodeStateVector;
    w.harness.session.encodeStateVector = () => {
      throw new Error('state vector failed');
    };
    const failed = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
    expect(failed).toMatchObject({ ok: false, error: 'state vector failed' });
    expect(!failed.ok && failed.terminal).toBeUndefined();
    w.harness.session.encodeStateVector = encodeStateVector;
    const snapshot = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
    expect(snapshot.ok && snapshot.proposal?.mirror.proposals).toEqual({
      previewVersion: 0,
      entries: [],
    });
  });

  test('a proposal failure before the registry operation commits is not terminal', async () => {
    const { w } = proposalWorker();
    expect((await w.bootstrap()).ok).toBe(true);
    const failed = await w.send({
      type: 'proposal',
      operation: {
        kind: 'propose',
        request: { expectVersion: 'proposal', proposals: null },
      } as never,
    });
    expect(failed).toMatchObject({
      ok: false,
      error: 'a proposal request needs a proposals array',
    });
    expect(!failed.ok && failed.terminal).toBeUndefined();
    const snapshot = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
    expect(snapshot.ok && snapshot.proposal?.mirror.proposals.entries).toEqual([]);
  });

  test('a proposal failure with updates is terminal before the registry returns', async () => {
    const { w, engine } = proposalWorker();
    let onUpdate: ((update: Uint8Array) => void) | undefined;
    Object.assign(w.harness.session, {
      onUpdate: (listener: (update: Uint8Array) => void) => {
        onUpdate = listener;
        return () => {
          onUpdate = undefined;
        };
      },
    });
    expect((await w.bootstrap()).ok).toBe(true);
    engine.version = () => {
      onUpdate!(new Uint8Array([1]));
      throw new Error('registry failed after update');
    };
    const failed = await w.send({ type: 'proposal', operation: operations[0]! });
    expect(failed).toMatchObject({
      ok: false,
      terminal: true,
      error: 'registry failed after update',
    });
    expect(w.answered.filter((id) => id === failed.id)).toHaveLength(1);
  });

  test('a proposal trap after the registry returns refuses queued requests', async () => {
    const { w } = proposalWorker();
    expect((await w.bootstrap()).ok).toBe(true);
    w.harness.session.encodeStateVector = () => {
      throw new WebAssembly.RuntimeError('unreachable');
    };
    const failed = w.send({ type: 'proposal', operation: operations[0]! });
    const queued = w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
    for (const reply of await Promise.all([failed, queued])) {
      expect(reply).toMatchObject({
        ok: false,
        terminal: true,
        error: 'Document worker trapped: unreachable',
      });
      expect(w.answered.filter((id) => id === reply.id)).toHaveLength(1);
    }
  });
});

describe('document worker memory', () => {
  test('a bootstrap starts the session under its heap limit', async () => {
    const w = worker();
    await w.bootstrap(3, { heapLimitBytes: 1024 });
    await w.bootstrap();
    expect((w.harness as { heapLimits?: unknown[] }).heapLimits).toEqual([1024, undefined]);
  });

  test('every reply carries the worker memory', async () => {
    const w = worker();
    const reply = await w.bootstrap();
    expect(reply.memory).toEqual(w.harness.memories);
  });

  test('a trap after a failed allocation replies out of memory', async () => {
    const w = worker();
    await w.bootstrap();
    w.harness.memories = [
      { label: 'docx-edit', bufferBytes: 4294901760, liveBytes: 4172000000, peakBytes: 4172000000, failedAllocationBytes: 65536 },
    ];
    w.harness.session.buildDisplayListFrame = () => {
      throw new WebAssembly.RuntimeError('unreachable');
    };
    const trapped = await w.build([1]);
    expect(trapped.ok).toBe(false);
    expect(!trapped.ok && trapped.terminal).toBe(true);
    expect(!trapped.ok && trapped.outOfMemory).toBe(true);
    expect(!trapped.ok && trapped.error).toBe(
      'Document worker ran out of memory allocating 65536 bytes: unreachable'
    );
    expect(trapped.memory).toEqual(w.harness.memories);
  });

  test('a trap that the raster paints past still answers the request as out of memory', async () => {
    const w = worker();
    await w.bootstrap();
    w.harness.memories = [
      { label: 'docx-edit', bufferBytes: 65536, liveBytes: 65000, peakBytes: 65000, failedAllocationBytes: 112 },
    ];
    Object.assign(w.harness.session, {
      outlineGlyphJson: () => {
        throw new WebAssembly.RuntimeError('unreachable');
      },
    });
    const rasterize = w.harness.rasterize;
    w.harness.rasterize = async (...args: Parameters<typeof rasterize>) => {
      try {
        (w.harness as { glyphs?: (fontId: number, glyphId: number) => string }).glyphs?.(1, 1);
      } catch {
        // painted with browser text instead
      }
      return rasterize(...args);
    };
    const attached = await w.attach([1]);
    expect(!attached.ok && attached.terminal && attached.outOfMemory).toBe(true);
    const next = await w.build([1]);
    expect(!next.ok && next.terminal).toBe(true);
  });

  test('a trap the raster paints past without a failed allocation keeps the worker', async () => {
    const w = worker();
    await w.bootstrap();
    Object.assign(w.harness.session, {
      outlineGlyphJson: () => {
        throw new WebAssembly.RuntimeError('unreachable');
      },
    });
    const rasterize = w.harness.rasterize;
    w.harness.rasterize = async (...args: Parameters<typeof rasterize>) => {
      try {
        (w.harness as { glyphs?: (fontId: number, glyphId: number) => string }).glyphs?.(1, 1);
      } catch {
        // painted with browser text instead
      }
      return rasterize(...args);
    };
    expect((await w.attach([1])).ok).toBe(true);
    expect((await w.build([1])).ok).toBe(true);
  });

  test('a trap without a failed allocation is not reported as out of memory', async () => {
    const w = worker();
    await w.bootstrap();
    w.harness.session.buildDisplayListFrame = () => {
      throw new WebAssembly.RuntimeError('unreachable');
    };
    const trapped = await w.build([1]);
    expect(!trapped.ok && trapped.terminal).toBe(true);
    expect(!trapped.ok && trapped.outOfMemory).toBeUndefined();
    expect(!trapped.ok && trapped.error).toBe('Document worker trapped: unreachable');
  });
});

describe('sliced layout completion', () => {
  const provisional = '{"layout":{"pages":[1]},"notesConverged":true,"provisional":true}';
  const full = '{"layout":{"pages":[1,2]},"notesConverged":true}';
  const snapshot = {
    clientId: 1,
    state: new Uint8Array(),
    fontsRevision: 0,
    fonts: [],
    renderInputs: [],
    measureInputs: [],
    layoutInput: '{}',
    layoutWithRegions: true,
    layoutRevision: 1,
    selection: null,
  };

  function steppedWorker(bodyBlocks = 10) {
    const w = worker();
    const calls: string[] = [];
    let epoch = 0;
    let measured = 0;
    let begun = false;
    let changed = false;
    const onResume: Array<() => void> = [];
    Object.assign(w.harness.session, {
      layoutDocumentWithRegionsPrefixRetainedJson: () => provisional,
      layoutDocumentWithRegionsRetainedJson: () => {
        calls.push('whole');
        return full;
      },
      beginRegionLayout: () => {
        calls.push('begin');
        begun = true;
        changed = false;
        measured = 0;
        return { measuredBlocks: 0, bodyBlocks };
      },
      resumeRegionLayout: (blocks: number) => {
        calls.push(`resume:${Math.min(blocks, bodyBlocks)}`);
        onResume.shift()?.();
        if (!begun || changed) {
          begun = false;
          throw new Error('the document or its fonts changed since the region layout began');
        }
        measured = Math.min(bodyBlocks, measured + blocks);
        if (measured < bodyBlocks) return { measuredBlocks: measured, bodyBlocks };
        begun = false;
        return { measuredBlocks: measured, bodyBlocks, layoutJson: full };
      },
      applyUpdate: () => {
        calls.push('update');
        changed = true;
        return null;
      },
      buildDisplayPagesFrame: () => {
        calls.push('pages');
        return new Uint8Array([0]);
      },
      residentCaretSnapshot: () => ({ frameEpoch: epoch, caretRect: null }),
      buildDisplayListFrame: () => {
        epoch += 1;
        // One page, as a provisional frame shows its prefix.
        w.harness.delta = {
          protocolVersion: 1,
          full: true,
          frameEpoch: epoch,
          baseFrameEpoch: 0,
          docEpoch: epoch,
          layoutEpoch: epoch,
          pageCount: 1,
          operations: [
            {
              kind: 'upsert',
              pageId: 1n,
              pageIndex: 0,
              fingerprint: BigInt(epoch),
              primitiveIds: new BigUint64Array(),
              page: { pageIndex: 0, width: 100, height: 100, primitives: [] },
            },
          ],
          bytes: new Uint8Array(),
        };
        return new Uint8Array([0]);
      },
    });
    const bootstrap = () =>
      w.send({
        type: 'bootstrap',
        expectedFrameEpoch: 0,
        extras: '',
        snapshot,
        layoutExtras: '{}',
        provisionalPages: 3,
      });
    return { w, calls, onResume, bootstrap };
  }

  test('measures the rest in steps, running requests that arrive meanwhile between them', async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker();
    await bootstrap();
    const order: string[] = [];
    onResume.push(() => {
      void w
        .send({ type: 'buildPages', pages: [0], expectedFrameEpoch: 1, paintCaret: false })
        .then(() => order.push('pages'));
    });
    const completed = await w
      .send({ type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false, sliceBlocks: 3 })
      .then((reply) => {
        order.push('complete');
        return reply;
      });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(order).toEqual(['pages', 'complete']);
    expect(calls[0]).toBe('begin');
    expect(calls[1]).toBe('resume:3');
    expect(calls[2]).toBe('pages');
    expect(calls.slice(3).every((call) => call.startsWith('resume:'))).toBe(true);
    expect(calls).not.toContain('whole');
  });

  test('an update in between begins the pass again on the new state', async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker();
    await bootstrap();
    onResume.push(() => {
      void w.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null });
    });
    const completed = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 4,
    });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(calls.filter((call) => call === 'begin')).toHaveLength(2);
    expect(calls.indexOf('update')).toBeLessThan(calls.lastIndexOf('begin'));
    expect(calls).not.toContain('whole');
  });

  test('a collaboration update restarts the completion without holding it for idle input', async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker();
    await bootstrap();
    let inputAt = 0;
    onResume.push(() => {
      inputAt = performance.now();
      void w.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null });
    });
    const completed = await w.send({
      type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false, sliceBlocks: 4,
    });
    expect(performance.now() - inputAt).toBeLessThan(290);
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(completed).toHaveProperty('frame');
    expect(calls.slice(0, 3)).toEqual(['begin', 'resume:4', 'update']);
    expect(calls.filter((call) => call === 'begin')).toHaveLength(2);
    expect(calls).not.toContain('whole');
    expect(new Set(w.answered).size).toBe(w.answered.length);
  });

  test('a glyph trap while a frame request finishes the pass answers both requests once', async () => {
    const { w, onResume, bootstrap } = steppedWorker(100);
    await bootstrap();
    await w.attach([1]);
    // Presenting fails too once the trap is recorded; the trap still answers.
    w.harness.failPresent = 1;
    w.harness.memories = [
      { label: 'docx-edit', bufferBytes: 65536, liveBytes: 65000, peakBytes: 65000, failedAllocationBytes: 112 },
    ];
    Object.assign(w.harness.session, {
      outlineGlyphJson: () => {
        throw new WebAssembly.RuntimeError('unreachable');
      },
    });
    const rasterize = w.harness.rasterize;
    w.harness.rasterize = async (...args: Parameters<typeof rasterize>) => {
      try {
        (w.harness as { glyphs?: (fontId: number, glyphId: number) => string }).glyphs?.(1, 1);
      } catch {
        // painted with browser text instead
      }
      return rasterize(...args);
    };
    let frame: Promise<DocxEngineWorkerResponse> | undefined;
    onResume.push(() => {
      frame = w.send({ type: 'buildFrame', extras: 'given', expectedFrameEpoch: 2, paintCaret: false });
    });
    const completion = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 2,
    });
    const framed = await frame!;
    expect(!completion.ok && completion.terminal && completion.outOfMemory).toBe(true);
    expect(!framed.ok && framed.terminal && framed.outOfMemory).toBe(true);
    await new Promise((resolve) => setTimeout(resolve, 10));
    expect(new Set(w.answered).size).toBe(w.answered.length);
  });

  test('a frame request finishes the pass first and answers it first', async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker(100);
    await bootstrap();
    const order: string[] = [];
    let frame: Promise<unknown> | undefined;
    onResume.push(() => {
      frame = w
        .send({ type: 'buildFrame', extras: 'given', expectedFrameEpoch: 2, paintCaret: false })
        .then(() => order.push('frame'));
    });
    const completed = await w
      .send({ type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false, sliceBlocks: 2 })
      .then((reply) => {
        order.push('complete');
        return reply;
      });
    await frame;
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(order).toEqual(['complete', 'frame']);
    expect(calls).toEqual(['begin', 'resume:2', 'resume:100']);
  });

  test('a completion that fails when a frame request finishes it is answered once, as is the frame request', async () => {
    const { w, onResume, bootstrap } = steppedWorker(100);
    await bootstrap();
    Object.assign(w.harness.session, {
      layoutDocumentWithRegionsRetainedJson: () => {
        throw new Error('layout failed');
      },
    });
    let frame: Promise<DocxEngineWorkerResponse> | undefined;
    onResume.push(() => {
      (w.harness.session as { resumeRegionLayout?: unknown }).resumeRegionLayout = () => {
        throw new Error('layout failed');
      };
      frame = w.send({ type: 'buildFrame', extras: 'given', expectedFrameEpoch: 2, paintCaret: false });
    });
    const completion = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 2,
    });
    const framed = await frame!;
    expect(completion.ok).toBe(false);
    expect(framed.ok).toBe(false);
    await new Promise((resolve) => setTimeout(resolve, 10));
    expect(new Set(w.answered).size).toBe(w.answered.length);
  });

  test('a step queued behind a request that traps finishing the pass leaves the completion answered once', async () => {
    const { w, onResume, bootstrap } = steppedWorker(100);
    const build = w.harness.session.buildDisplayListFrame;
    w.harness.session.buildDisplayListFrame = () => {
      const bytes = build();
      w.harness.delta = {
        ...w.harness.delta!,
        pageCount: 1,
        operations: [
          {
            kind: 'upsert',
            pageId: 1n,
            pageIndex: 0,
            fingerprint: BigInt(w.harness.delta!.frameEpoch),
            primitiveIds: new BigUint64Array(),
            page: { pageIndex: 0, width: 100, height: 100, primitives: [] },
          },
        ],
      };
      return bytes;
    };
    await bootstrap();
    const raster = deferred();
    const rasterize = w.harness.rasterize;
    let frame: Promise<DocxEngineWorkerResponse> | undefined;
    onResume.push(() => {
      w.harness.rasterize = async (...args) => {
        await raster.promise;
        return rasterize(...args);
      };
      (w.harness.session as { resumeRegionLayout?: unknown }).resumeRegionLayout = () => {
        throw new WebAssembly.RuntimeError('unreachable');
      };
      // The attach holds the queue while the next step is queued behind the frame request.
      void w.attach([1]);
      frame = w.send({ type: 'buildFrame', extras: 'given', expectedFrameEpoch: 2, paintCaret: false });
      setTimeout(() => raster.resolve(), 20);
    });
    const completion = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 2,
    });
    const framed = await frame!;
    expect(completion.ok).toBe(false);
    expect(framed.ok).toBe(false);
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(new Set(w.answered).size).toBe(w.answered.length);
  });

  test("a superseded completion's queued step never runs the next completion", async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker(12);
    await bootstrap();
    let second: Promise<DocxEngineWorkerResponse> | undefined;
    onResume.push(() => {
      void bootstrap();
      second = w.send({
        type: 'completeLayout',
        expectedFrameEpoch: 1,
        paintCaret: false,
        sliceBlocks: 4,
      });
    });
    const first = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 4,
    });
    const next = await second!;
    expect(first.ok && first.frame).toBeUndefined();
    expect(next.ok && next.layoutJson).toBe(full);
    expect(calls.filter((call) => call === 'begin')).toHaveLength(2);
    await new Promise((resolve) => setTimeout(resolve, 10));
    expect(new Set(w.answered).size).toBe(w.answered.length);
  });

  test('a new snapshot supersedes the pass', async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker();
    await bootstrap();
    onResume.push(() => {
      void w.send({
        type: 'sync',
        expectedFrameEpoch: 1,
        extras: '{}',
        paintCaret: false,
        snapshot: { ...snapshot, layoutWithRegions: false },
      });
    });
    const superseded = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 2,
    });
    expect(superseded.ok && superseded.frame).toBeUndefined();
    expect(calls).toEqual(['begin', 'resume:2']);
  });

  test('a measurement failure answers the completion once without a synchronous retry', async () => {
    const { w, calls, onResume, bootstrap } = steppedWorker();
    await bootstrap();
    onResume.push(() => {
      Object.assign(w.harness.session, {
        resumeRegionLayout: () => { throw new Error('measurement failed'); },
      });
    });
    const failed = await w.send({
      type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false, sliceBlocks: 1,
    });
    expect(failed).toMatchObject({ ok: false, error: 'measurement failed' });
    expect((await w.send({ type: 'revisionCount' })).ok).toBe(true);
    expect(new Set(w.answered).size).toBe(w.answered.length);
    expect(calls).not.toContain('whole');
  });

  test('without a slice size the rest is laid out in one step', async () => {
    const { w, calls, bootstrap } = steppedWorker();
    await bootstrap();
    const completed = await w.send({ type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(calls).toEqual(['whole']);
  });
});

describe('worker proposals during sliced completion', () => {
  const layoutInput = JSON.stringify({
    bodyStory: 'body',
    regions: { sections: [{ sectionId: 'main', properties: {} }] },
    measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } },
    renderEnv: {},
  });

  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(resolve(
    import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'
  )))), 30_000);

  test('content-control reads equal a main session opened from the same package', async () => {
    const bytes = new Uint8Array(readFileSync(resolve(
      import.meta.dir, '__fixtures__/content-controls/template.docx'
    )));
    const engine = await createResidentEngineSession(undefined, 97200);
    const main = await createYrsSession({ clientId: 97200 });
    const w = worker();
    Object.assign(w.harness.session, engine);
    const normalize = (result: DocxContentControlsResult) => ({ ...result, version: '<version>' });
    try {
      expect((await w.send({ type: 'open', bytes: bytes.buffer })).ok).toBe(true);
      main.openDocx(bytes, true);
      const listed = main.listContentControls();
      if (!listed.ok) throw new Error(listed.failure.message);
      expect(new Set(listed.content.controls.map(({ placement }) => placement))).toEqual(
        new Set(['inline', 'block'])
      );
      const query = { kind: 'ooxmlId', ooxmlId: listed.content.controls[0]!.ooxmlId! } as const;
      for (const options of [{}, { maxControls: 1 }, { stories: ['body'] as const }]) {
        for (const read of [
          { kind: 'listContentControls', options },
          { kind: 'findContentControls', query, options },
        ] satisfies DocxDocumentRead[]) {
          const reply = await w.send({ type: 'documentRead', read });
          if (!reply.ok || !reply.read) throw new Error('expected a content-control read');
          expect(normalize(reply.read.value as DocxContentControlsResult)).toEqual(normalize(
            read.kind === 'listContentControls'
              ? main.listContentControls(options)
              : main.findContentControls(query, options)
          ));
        }
      }
    } finally {
      main.destroy();
      engine.destroy();
    }
  });

  async function proposalWorker(extraBody = '', comments?: string, bytes?: Uint8Array, options: { clientId?: number; headersFooters?: boolean } = {}) {
    const parts: PartsMap = new Map();
    parts.set('[Content_Types].xml', toBytes(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ));
    parts.set('_rels/.rels', toBytes(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    ));
    const body = Array.from({ length: 40 }, (_, index) =>
      `<w:p w14:paraId="${(index + 1).toString(16).padStart(8, '0')}"><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Paragraph ${index + 1}</w:t></w:r></w:p>${index === 0 ? extraBody : ''}`
    ).join('');
    parts.set('word/document.xml', toBytes(
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`
    ));
    if (comments !== undefined) {
      const types = new TextDecoder().decode(parts.get('[Content_Types].xml')!);
      parts.set('[Content_Types].xml', toBytes(types.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>')));
      parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'));
      parts.set('word/comments.xml', toBytes(`<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${comments}</w:comments>`));
    }
    if (options.headersFooters) {
      const document = new TextDecoder().decode(parts.get('word/document.xml')!);
      parts.set('word/document.xml', toBytes(document.replace('<w:sectPr/>',
        '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>'
      ).replace('<w:document ', '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')));
      const types = new TextDecoder().decode(parts.get('[Content_Types].xml')!);
      parts.set('[Content_Types].xml', toBytes(types.replace('</Types>',
        '<Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'
      )));
      parts.set('word/_rels/document.xml.rels', toBytes(
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header.xml"/><Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer.xml"/></Relationships>'
      ));
      parts.set('word/header.xml', toBytes('<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>'));
      parts.set('word/footer.xml', toBytes('<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Footer</w:t></w:r></w:p></w:ftr>'));
    }
    const engine = await createResidentEngineSession(undefined, options.clientId);
    engine.openDocx(bytes ?? new Uint8Array(rezipPartsToArrayBuffer(parts)));
    const w = worker();
    const calls: string[] = [];
    const onResume: Array<() => void> = [];
    Object.assign(w.harness.session, engine, {
      layoutDocumentWithRegionsPrefixRetainedJson: (input: string, pages: number) => {
        calls.push(`prefix:${pages}`);
        return engine.layoutDocumentWithRegionsPrefixRetainedJson(input, pages);
      },
      layoutDocumentWithRegionsRetainedJson: (input: string) => {
        calls.push('whole');
        return engine.layoutDocumentWithRegionsRetainedJson(input);
      },
      beginRegionLayout: (input: string) => {
        calls.push('begin');
        return engine.beginRegionLayout(input);
      },
      resumeRegionLayout: (blocks: number) => {
        calls.push('resume');
        const progress = engine.resumeRegionLayout(Math.min(blocks, 1));
        onResume.shift()?.();
        return progress;
      },
      buildDisplayListFrame: (extras: string, epoch: number) => {
        const frame = engine.buildDisplayListFrame(extras, epoch);
        w.harness.delta = decodeFrameDelta(frame);
        return frame;
      },
      buildDisplayPagesFrame: (pages: number[], epoch: number) => {
        const frame = engine.buildDisplayPagesFrame(pages, epoch);
        w.harness.delta = decodeFrameDelta(frame);
        return frame;
      },
    });
    const snapshot: YrsResidentWorkerSnapshot = {
      workerAuthoritative: true,
      clientId: 1,
      state: new Uint8Array(),
      fontsRevision: 0,
      fonts: [new Uint8Array(readFileSync(resolve(
        import.meta.dir, '../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'
      )))],
      renderInputs: [],
      measureInputs: [],
      layoutInput,
      layoutWithRegions: true,
      layoutRevision: 1,
      selection: null,
    };
    const booted = await w.send({
      type: 'bootstrap', snapshot, extras: '', layoutExtras: '{}',
      provisionalPages: 1, displayWindow: [0, 1], expectedFrameEpoch: 0,
    });
    expect(booted.ok).toBe(true);
    if (!bytes) expect(booted.ok && booted.layoutProvisional).toBe(true);
    const proposal = (index = 1): Extract<DocxProposalInput, { op: 'replaceText' }> => ({
      id: `p${index}`,
      paragraph: {
        kind: 'persisted',
        story: { kind: 'body', partUri: '/word/document.xml' },
        paraId: index.toString(16).padStart(8, '0'),
      },
      suggest: { author: 'Host', date: '2026-09-30T00:00:00Z' },
      op: 'replaceText', search: `Paragraph ${index}`, replaceWith: `Changed ${index}`,
    });
    const complete = () => w.send({
      type: 'completeLayout', expectedFrameEpoch: 1, paintCaret: false, sliceBlocks: 1,
    });
    const expectFullLayout = async (reply: DocxEngineWorkerResponse, input = layoutInput) => {
      const fresh = await createResidentEngineSession();
      try {
        fresh.loadState(engine.encodeState());
        expect(reply.ok && reply.layoutJson).toBe(
          fresh.layoutDocumentWithRegionsRetainedJson(input)
        );
      } finally {
        fresh.destroy();
      }
      expect(calls).not.toContain('whole');
    };
    return { w, engine, calls, onResume, snapshot, booted, proposal, complete, expectFullLayout };
  }

  test('sidebar and headings reads match a main session and reject stale versions', async () => {
    const bytes = sidebarDocx();
    const { w, engine } = await proposalWorker('', undefined, bytes);
    const main = await createYrsSession();
    try {
      main.openDocx(bytes, true);
      const version = engine.geometryReader.version();
      const expected = {
        sidebar: readSidebar(main, ['7', 'missing'], main.version()),
        headings: readOutlineHeadings(main, main.version()),
      };
      for (const expectVersion of [version, 'stale']) {
        const reads: DocxDocumentRead[] = [
          { kind: 'sidebar', commentIds: ['7', 'missing'], expectVersion },
          { kind: 'headings', expectVersion },
        ];
        for (const read of reads) {
          const reply = await w.send({ type: 'documentRead', read });
          expect(reply).toMatchObject({ ok: true, read: {
            version,
            value: expectVersion === version ? expected[read.kind as keyof typeof expected] : null,
          } });
        }
      }
    } finally {
      main.destroy();
      engine.destroy();
    }
  });

  test('headings reads keep the words of a proposed and a rejected host deletion', async () => {
    const { w, engine } = await proposalWorker('', undefined, sidebarDocx());
    try {
      const headings = async () => {
        const reply = await w.send({
          type: 'documentRead', read: { kind: 'headings', expectVersion: engine.geometryReader.version() },
        });
        if (!reply.ok || !reply.read) throw new Error('expected a headings read');
        return (reply.read.value as Array<{ text: string }>).map(({ text }) => text);
      };
      const applied = await w.send({
        type: 'proposal', operation: {
          kind: 'propose', request: { expectVersion: engine.proposalEngine.version(), proposals: [{
            id: 'remove-first', op: 'replaceText', search: 'First ', replaceWith: '',
            paragraph: { kind: 'persisted', story: { partUri: '/word/document.xml', kind: 'body' }, paraId: '00000001' },
            suggest: { author: 'Assistant', date: '2026-10-04T00:00:00Z' },
          }] },
        },
      });
      if (!applied.ok || !applied.proposal?.result?.ok) throw new Error('expected a proposal');
      expect(await headings()).toEqual(['First heading', 'Second heading']);
      const rejected = await w.send({
        type: 'proposal', operation: {
          kind: 'setStates', request: {
            expectVersion: applied.proposal.mirror.version,
            expectPreviewVersion: applied.proposal.mirror.proposals.previewVersion,
            changes: [{ id: 'remove-first', state: 'rejected' }],
          },
        },
      });
      if (!rejected.ok || !rejected.proposal?.result?.ok) throw new Error('expected a decision');
      expect(await headings()).toEqual(['First heading', 'Second heading']);
    } finally {
      engine.destroy();
    }
  });

  test('paged export replies with the resident session export of its retained layout', async () => {
    const { w, engine, complete } = await proposalWorker();
    try {
      const completed = await complete();
      expect(completed.ok && completed.layoutProvisional).not.toBe(true);
      const options = { revisionView: 'markup' } as const;
      for (const currentRequest of [
        layoutInput,
        JSON.stringify({ ...JSON.parse(layoutInput), renderEnv: { revisionPreview: { '1': 'accepted' } } }),
      ]) {
        const reply = await w.send({
          type: 'documentRead',
          read: { kind: 'exportStructuredWithPages', options, currentRequest },
        });
        if (!reply.ok || !reply.read) throw new Error('expected a paged export read');
        expect(reply.read.value).toBe(engine.exportStructuredWithPagesJson(options, currentRequest));
        expect(JSON.parse(reply.read.value as string).version).toBe(reply.read.version);
      }
      const preview = JSON.parse(engine.exportStructuredWithPagesJson(options, JSON.stringify({
        ...JSON.parse(layoutInput), renderEnv: { revisionPreview: { '1': 'accepted' } },
      })));
      expect(preview).toMatchObject({ ok: false, failure: { code: 'unsupported-revision-layout' } });
    } finally {
      engine.destroy();
    }
  });

  test('proposal mirrors retain the same navigation target as repeated worker reads', async () => {
    const { w, engine, proposal } = await proposalWorker();
    try {
      let projectionReads = 0;
      const storyIds = engine.geometryReader.storyIds;
      engine.geometryReader.storyIds = () => { projectionReads += 1; return storyIds(); };
      const snapshot = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
      expect(snapshot.ok).toBe(true);
      expect(projectionReads).toBe(0);
      const applied = await w.send({
        type: 'proposal', operation: {
          kind: 'propose', request: { expectVersion: engine.proposalEngine.version(), proposals: [proposal()] },
        },
      });
      expect(applied.ok).toBe(true);
      if (!applied.ok || !applied.proposal?.result?.ok) throw new Error('expected a proposal');
      expect(applied.proposal.changedStories).toEqual(['body']);
      expect(applied.proposal.geometry.navigationTargets).toBeUndefined();
      expect(projectionReads).toBe(0);
      const paragraph = applied.proposal.result.snapshot.proposals[0]!.paragraph;
      const read = { kind: 'navigationTarget', story: paragraph.story, paraId: paragraph.paraId } as const;
      const toggled = await w.send({
        type: 'proposal', operation: {
          kind: 'setStates', request: {
            expectVersion: applied.proposal.mirror.version,
            expectPreviewVersion: applied.proposal.mirror.proposals.previewVersion,
            changes: [{ id: 'p1', state: 'rejected' }],
          },
        },
      });
      expect(toggled.ok).toBe(true);
      if (!toggled.ok || !toggled.proposal?.result?.ok) throw new Error('expected a toggle');
      expect(toggled.proposal.mirror.version).toBe(applied.proposal.mirror.version);
      expect(toggled.proposal.geometry.previewVersion).toBe(applied.proposal.geometry.previewVersion + 1);
      expect(toggled.proposal.changedStories).toEqual([]);
      expect(projectionReads).toBe(1);
      const first = await w.send({ type: 'documentRead', read });
      const second = await w.send({ type: 'documentRead', read });
      expect(first.ok).toBe(true);
      expect(second.ok).toBe(true);
      if (!first.ok || !second.ok) throw new Error('expected navigation reads');
      expect(first.read).toEqual(second.read);
      expect(first.read).toEqual({
        version: applied.proposal.mirror.version,
        value: toggled.proposal.geometry.navigationTargets?.p1,
      });
      expect(projectionReads).toBe(1);
    } finally {
      engine.destroy();
    }
  });

  const requirementsInput = (preview?: ReturnType<typeof proposalRevisionPreview>) => JSON.stringify({
    bodyStory: 'body',
    regions: { sections: [{ sectionId: 'main', properties: {} }] },
    renderEnv: { revisionPreview: preview },
  });

  async function decided(
    w: Awaited<ReturnType<typeof proposalWorker>>['w'],
    engine: Awaited<ReturnType<typeof proposalWorker>>['engine'],
    proposal: Awaited<ReturnType<typeof proposalWorker>>['proposal']
  ) {
    const applied = await w.send({
      type: 'proposal', operation: {
        kind: 'propose', request: { expectVersion: engine.proposalEngine.version(), proposals: [proposal()] },
      },
    });
    if (!applied.ok || !applied.proposal?.result?.ok) throw new Error('expected a proposal');
    let previewVersion = applied.proposal.mirror.proposals.previewVersion;
    return async (state: 'proposed' | 'accepted' | 'rejected') => {
      const reply = await w.send({
        type: 'proposal', operation: {
          kind: 'setStates', request: {
            expectVersion: applied.proposal!.mirror.version,
            expectPreviewVersion: previewVersion,
            changes: [{ id: 'p1', state }],
          },
        },
      });
      const result = reply.ok ? reply.proposal?.result : undefined;
      if (!reply.ok || !reply.proposal || !result?.ok) throw new Error('expected a decision');
      previewVersion = reply.proposal.mirror.proposals.previewVersion;
      return { fontRequirements: reply.proposal.fontRequirements, preview: proposalRevisionPreview(result.snapshot) };
    };
  }

  test('viewer reservation carried sets preserve one owner and remove absent owners', async () => {
    const { w, engine, snapshot } = await proposalWorker();
    try {
      let epoch = w.harness.delta!.frameEpoch;
      let frame = applyFrameDeltaOwned(null, w.harness.delta!);
      let revision = snapshot.layoutRevision;
      const oldVersion = engine.proposalEngine.version();
      const item = (id: string, version: string, width: number) => ({ id, kind: 'inline', width, height: 10,
        anchor: { kind: 'range', version, range: { story: 'body', view: 'accepted',
          start: { paraId: '00000001', offset: 0 }, end: { paraId: '00000001', offset: 0 },
        } },
      });
      const sync = async (sets: unknown[]) => {
        const reply = await w.send({ type: 'sync', expectedFrameEpoch: epoch, paintCaret: false,
          extras: '', layoutExtras: '{}', snapshot: { ...snapshot, fonts: [], layoutRevision: ++revision,
            layoutInput: JSON.stringify({ ...JSON.parse(layoutInput), renderEnv: {
              reservationSets: { version: engine.proposalEngine.version(), sets },
            } }),
          },
        });
        if (!reply.ok || !reply.frame) throw new Error('expected viewer frame');
        epoch = reply.caret!.frameEpoch;
        frame = applyFrameDeltaOwned(frame, decodeFrameDelta(reply.frame));
        return frame.displayList.pages.flatMap((page) => page.reservations ?? []);
      };
      expect(await sync([
        { owner: 'a', items: [item('a', oldVersion, 35)] },
        { owner: 'removed', items: [item('removed', oldVersion, 20)] },
      ])).toEqual(expect.arrayContaining([expect.objectContaining({ owner: 'a', width: 35 })]));
      engine.applyRawOps('body', [{ op: 'insert', index: 2, text: 'X' }]);
      const boxes = await sync([
        { owner: 'a', version: oldVersion, items: [item('a', oldVersion, 99)] },
        { owner: 'fresh', items: [item('fresh', engine.proposalEngine.version(), 75)] },
      ]);
      expect(boxes.map(({ owner, width }) => ({ owner, width }))).toEqual([
        { owner: 'a', width: 35 }, { owner: 'fresh', width: 75 },
      ]);
    } finally { engine.destroy(); }
  });

  test('meta and JSON replies preserve decisions, frame bytes, sizes and header epochs', async () => {
    const run = async (mode: 'json' | 'meta') => {
      const { w, engine, proposal, snapshot, calls } = await proposalWorker('', undefined, undefined, {
        clientId: 9501, headersFooters: true,
      });
      const frames: Uint8Array[] = [];
      const layouts: string[] = [];
      const metas: LayoutMetaV1[] = [];
      let revision = snapshot.layoutRevision;
      let epoch = w.harness.delta!.frameEpoch;
      let input = layoutInput;
      const sync = async () => {
        const response = await w.send({
          type: 'sync', expectedFrameEpoch: epoch, paintCaret: false, extras: '', layoutExtras: '{}',
          ...(mode === 'meta' ? { layoutReply: 'meta' as const } : {}),
          snapshot: { ...snapshot, fonts: [], layoutRevision: ++revision, layoutInput: input },
        });
        if (!response.ok || !response.frame) throw new Error('expected layout frame');
        frames.push(new Uint8Array(response.frame));
        epoch = response.caret!.frameEpoch;
        const full = await w.send({ type: 'layoutJson', layoutRevision: revision });
        if (!full.ok || full.layoutJsonStatus !== 'ok' || full.layoutJson === undefined) {
          throw new Error('expected retained JSON');
        }
        layouts.push(full.layoutJson);
        if (mode === 'json') {
          expect(response.layoutJson).toBe(full.layoutJson);
          expect(response.layoutMeta).toBeUndefined();
        } else {
          expect(response.layoutJson).toBeUndefined();
          if (!isLayoutMetaV1(response.layoutMeta)) throw new Error('expected v1 meta');
          const meta = response.layoutMeta;
          metas.push(meta);
          expect(w.transfers.get(response.id)).toContain(meta.pageSizes.buffer);
          const output = JSON.parse(full.layoutJson) as { layout: Layout; notesConverged: boolean; provisional?: boolean };
          expect(meta.pageCount).toBe(output.layout.pages.length);
          expect(meta.pageCount).toBeGreaterThan(1);
          expect(meta.partial).toBe(output.layout.partial === true);
          expect(meta.provisional).toBe(output.provisional === true);
          expect(meta.notesConverged).toBe(output.notesConverged);
          const sizes = new Float64Array(output.layout.pages.flatMap((page) => [page.size.w, page.size.h]));
          expect(new Uint8Array(meta.pageSizes.buffer)).toEqual(new Uint8Array(sizes.buffer));
          expect(JSON.parse(meta.layoutShell)).toEqual({
            ...output.layout,
            pages: output.layout.pages.map((page) => ({ ...page, fragments: [] })),
          });
        }
        expect(await w.send({ type: 'layoutJson', layoutRevision: revision - 1 })).toMatchObject({
          ok: true, layoutJsonStatus: 'stale',
        });
      };
      try {
        const decide = await decided(w, engine, proposal);
        for (const state of ['accepted', 'rejected', 'proposed', 'accepted'] as const) {
          const decision = await decide(state);
          input = JSON.stringify({ ...JSON.parse(layoutInput),
            regions: { sections: [{ sectionId: 'main', headerFooterRefs: {
              headerDefault: 'rIdHeader', footerDefault: 'rIdFooter',
            } }] },
            renderEnv: { revisionPreview: decision.preview },
          });
          await sync();
        }
        engine.applyRawOps('hf:rIdHeader', [{ op: 'insert', index: 0, text: 'Changed ' }]);
        await sync();
        await sync();
        input = JSON.stringify({ ...JSON.parse(input), regions: { sections: [{ sectionId: 'main' }] } });
        await sync();
        await sync();
        if (mode === 'meta') {
          expect(calls).not.toContain('whole');
          expect(metas[0]!.headersFooters).toContain('Header');
          expect(metas[0]!.headersFooters).toContain('Footer');
          for (const meta of metas.slice(1, 4)) {
            expect(meta.headersFootersEpoch).toBe(metas[0]!.headersFootersEpoch);
            expect(meta.headersFooters).toBeUndefined();
          }
          expect(metas[4]!.headersFootersEpoch).toBe(metas[0]!.headersFootersEpoch + 1);
          expect(metas[4]!.headersFooters).toContain('Changed ');
          expect(metas[5]!.headersFootersEpoch).toBe(metas[4]!.headersFootersEpoch);
          expect(metas[5]!.headersFooters).toBeUndefined();
          expect(metas[6]!.headersFootersEpoch).toBe(metas[4]!.headersFootersEpoch + 1);
          expect(metas[6]!.headersFooters).toBe('null');
          expect(metas[7]!.headersFootersEpoch).toBe(metas[6]!.headersFootersEpoch);
          expect(metas[7]!.headersFooters).toBeUndefined();
        }
        return { frames, layouts };
      } finally {
        void w.send({ type: 'destroy' });
      }
    };
    const full = await run('json');
    const meta = await run('meta');
    expect(meta.layouts).toEqual(full.layouts);
    expect(meta.frames).toEqual(full.frames);
  });

  test('a decision answers with the font requirements of the layout input the host builds next, and an undo reads cached ones', async () => {
    const { w, engine, proposal } = await proposalWorker();
    try {
      const decide = await decided(w, engine, proposal);
      const asked = await w.send({ type: 'fontRequirements', layoutInput: requirementsInput() });
      if (!asked.ok) throw new Error('expected font requirements');
      let reads = 0;
      Object.assign(w.harness.session, {
        layoutFontRequirementsJson: (input: string) => {
          reads += 1;
          return engine.layoutFontRequirementsJson(input);
        },
      });

      const accepted = await decide('accepted');
      expect(accepted.preview).toBeDefined();
      expect(accepted.fontRequirements).toEqual({
        layoutInput: requirementsInput(accepted.preview),
        requirementsJson: engine.layoutFontRequirementsJson(requirementsInput(accepted.preview)),
      });
      await w.send({ type: 'fontRequirements', layoutInput: requirementsInput(accepted.preview) });

      const undone = await decide('proposed');
      expect(undone.fontRequirements).toEqual({
        layoutInput: requirementsInput(),
        requirementsJson: asked.requirementsJson!,
      });
      const base = await w.send({ type: 'fontRequirements', layoutInput: requirementsInput() });
      expect(base.ok && base.requirementsJson).toBe(asked.requirementsJson);
      const rejected = await decide('rejected');
      expect(rejected.fontRequirements?.layoutInput).toBe(requirementsInput(rejected.preview));
      const again = await w.send({ type: 'fontRequirements', layoutInput: requirementsInput(rejected.preview) });
      expect(again.ok && again.requirementsJson).toBe(rejected.fontRequirements!.requirementsJson);
      expect(reads).toBe(2);
    } finally {
      void w.send({ type: 'destroy' });
    }
  });

  test('a decision whose font requirements cannot be read leaves them to the host', async () => {
    const { w, engine, proposal } = await proposalWorker();
    try {
      const decide = await decided(w, engine, proposal);
      await w.send({ type: 'fontRequirements', layoutInput: requirementsInput() });
      Object.assign(w.harness.session, {
        layoutFontRequirementsJson: () => {
          throw new Error('unreadable');
        },
      });
      const accepted = await decide('accepted');
      expect(accepted.fontRequirements).toBeUndefined();
      const asked = await w.send({
        type: 'fontRequirements',
        layoutInput: requirementsInput(accepted.preview),
      });
      expect(asked.ok).toBe(false);
    } finally {
      void w.send({ type: 'destroy' });
    }
  });

  test('cached navigation targets populate the first mirror and changed versions defer rebuilding', async () => {
    const { w, engine, proposal } = await proposalWorker();
    try {
      let projectionReads = 0;
      const storyIds = engine.geometryReader.storyIds;
      engine.geometryReader.storyIds = () => { projectionReads += 1; return storyIds(); };
      const read = { kind: 'navigationTarget', story: 'body', paraId: '00000001' } as const;
      const initial = await w.send({ type: 'documentRead', read });
      expect(initial.ok).toBe(true);
      expect(projectionReads).toBe(1);
      const unchanged = await w.send({
        type: 'proposal', operation: {
          kind: 'propose', request: {
            expectVersion: engine.proposalEngine.version(),
            proposals: [{ ...proposal(), replaceWith: 'Paragraph 1' }],
          },
        },
      });
      expect(unchanged.ok).toBe(true);
      if (!initial.ok || !unchanged.ok || !unchanged.proposal?.result?.ok) {
        throw new Error('expected unchanged proposal and navigation');
      }
      expect(unchanged.proposal.changedStories).toEqual([]);
      expect(initial.read).toEqual({
        version: unchanged.proposal.mirror.version,
        value: unchanged.proposal.geometry.navigationTargets?.p1,
      });
      expect(unchanged.proposal.geometry.navigationTargets?.p1).toMatchObject({
        loc: { story: read.story, paraId: read.paraId, offset: 0 }, position: 1,
      });
      expect(projectionReads).toBe(1);

      const changed = await w.send({
        type: 'proposal', operation: {
          kind: 'propose', request: { expectVersion: engine.proposalEngine.version(), proposals: [proposal(2)] },
        },
      });
      expect(changed.ok).toBe(true);
      if (!changed.ok || !changed.proposal?.result?.ok) throw new Error('expected changed proposal');
      expect(changed.proposal.changedStories).toEqual(['body']);
      expect(changed.proposal.mirror.version).not.toBe(unchanged.proposal.mirror.version);
      expect(changed.proposal.geometry.navigationTargets).toBeUndefined();
      expect(projectionReads).toBe(1);
      const snapshot = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
      expect(snapshot.ok).toBe(true);
      if (!snapshot.ok || !snapshot.proposal) throw new Error('expected snapshot');
      expect(projectionReads).toBe(2);
      const navigation = await w.send({ type: 'documentRead', read });
      expect(navigation.ok).toBe(true);
      expect(navigation.ok && navigation.read).toEqual({
        version: snapshot.proposal.mirror.version,
        value: snapshot.proposal.geometry.navigationTargets?.p1,
      });
      expect(projectionReads).toBe(2);
      const withdrawn = await w.send({
        type: 'proposal', operation: {
          kind: 'withdraw', request: { expectVersion: snapshot.proposal.mirror.version, ids: ['p2'] },
        },
      });
      expect(withdrawn.ok).toBe(true);
      if (!withdrawn.ok || !withdrawn.proposal?.result?.ok) throw new Error('expected withdrawal');
      expect(withdrawn.proposal.changedStories).toEqual(['body']);
      expect(withdrawn.proposal.geometry.navigationTargets).toBeUndefined();
      expect(projectionReads).toBe(2);
      const first = await w.send({ type: 'documentRead', read });
      expect(first.ok).toBe(true);
      expect(projectionReads).toBe(3);
      const warmed = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
      expect(warmed.ok).toBe(true);
      if (!warmed.ok || !warmed.proposal) throw new Error('expected warmed snapshot');
      expect(first.ok && first.read).toEqual({
        version: warmed.proposal.mirror.version,
        value: warmed.proposal.geometry.navigationTargets?.p1,
      });
      expect(projectionReads).toBe(3);
    } finally {
      engine.destroy();
    }
  });

  test('snapshot and document reads answer before the background layout without restarting it', async () => {
    const { w, engine, calls, onResume, proposal, complete, expectFullLayout } = await proposalWorker();
    try {
      const order: string[] = [];
      let snapshot: Promise<DocxEngineWorkerResponse> | undefined;
      const reads: Array<Promise<DocxEngineWorkerResponse>> = [];
      const tail = engine.paragraphIdentities().paragraphs.at(-1)!.session!;
      const requests: DocxDocumentRead[] = [
        { kind: 'paragraphIdentities' },
        { kind: 'resolveParagraphAnchors', anchors: [proposal().paragraph] },
        { kind: 'readParagraphs', request: { view: 'accepted' } },
        { kind: 'navigationTarget', story: tail.story, paraId: tail.paraId },
      ];
      onResume.push(() => {
        snapshot = w.send({ type: 'proposal', operation: { kind: 'snapshot' } }).then((reply) => {
          order.push('snapshot');
          return reply;
        });
        for (const read of requests) {
          reads.push(w.send({ type: 'documentRead', read }).then((reply) => {
            order.push(read.kind);
            return reply;
          }));
        }
      });
      const completed = await complete().then((reply) => {
        order.push('complete');
        return reply;
      });
      expect((await snapshot!).ok).toBe(true);
      const replies = await Promise.all(reads);
      for (const reply of replies) expect(reply.ok).toBe(true);
      expect(replies.at(-1)).toMatchObject({
        ok: true, read: { value: { loc: { story: tail.story, paraId: tail.paraId, offset: 0 } } },
      });
      expect(order).toEqual(['snapshot', ...requests.map((read) => read.kind), 'complete']);
      expect(calls.filter((call) => call === 'begin')).toHaveLength(1);
      await expectFullLayout(completed);
    } finally {
      engine.destroy();
    }
  });

  test('find matches read equals the replica and rejects a different version', async () => {
    const { w, engine } = await proposalWorker();
    const replica = await createYrsSession();
    try {
      replica.loadState(engine.encodeState());
      const expectVersion = engine.proposalEngine.version();
      const options = { matchCase: false, matchWholeWord: true };
      const matches = findBodyMatches(replica, (loc) => yrsLocToProjectedDisplayPosition(
        replica,
        (root) => createYrsPositionProjection(replica, root),
        loc,
        'body',
        (story) => createYrsInputPositionMap(story, replica.paragraphSpans(story))
      ), 'paragraph', options);
      expect(matches).toHaveLength(40);
      const read = { kind: 'findMatches', searchText: 'paragraph', options, expectVersion } as const;
      const reply = await w.send({ type: 'documentRead', read });
      expect(reply.ok && reply.read).toEqual({ version: expectVersion, value: matches });
      const stale = await w.send({
        type: 'documentRead', read: { ...read, expectVersion: `${expectVersion}-stale` },
      });
      expect(stale.ok && stale.read).toEqual({ version: expectVersion, value: null });
    } finally {
      replica.destroy();
      engine.destroy();
    }
  });

  test('comment deletion removes only its worker anchor and missing ids are harmless', async () => {
    const extraBody = [1, 2].map((id) =>
      `<w:p w14:paraId="0000010${id}"><w:commentRangeStart w:id="${id}"/><w:r><w:t>Marked ${id}</w:t></w:r><w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r></w:p>`
    ).join('');
    const comments = [1, 2].map((id) =>
      `<w:comment w:id="${id}" w:author="Reviewer"><w:p><w:r><w:t>Comment ${id}</w:t></w:r></w:p></w:comment>`
    ).join('');
    const { w, engine } = await proposalWorker(extraBody, comments);
    try {
      expect(engine.resolveComment('1')).not.toHaveLength(0);
      const untouched = engine.resolveComment('2');
      const reply = await w.send({ type: 'proposal', operation: { kind: 'removeComment', id: '1' } });
      if (!reply.ok || !reply.proposal) throw new Error('expected comment deletion reply');
      expect(reply.proposal.result).toBeUndefined();
      expect(reply.proposal.changedStories.length).toBeGreaterThan(0);
      expect(reply.proposal.updates.length).toBeGreaterThan(0);
      let anchors: ReturnType<typeof engine.resolveComment> = [];
      try { anchors = engine.resolveComment('1'); } catch {}
      expect(anchors).toEqual([]);
      expect(engine.resolveComment('2')).toEqual(untouched);
      expect(readSidebar(engine.geometryReader, ['1'], engine.proposalEngine.version())!.comments)
        .toEqual([{ id: '1', anchors: [] }]);

      const version = engine.proposalEngine.version();
      const missing = await w.send({ type: 'proposal', operation: { kind: 'removeComment', id: 'missing' } });
      expect(missing).toMatchObject({ ok: true, proposal: { changedStories: [], updates: [] } });
      expect(engine.proposalEngine.version()).toBe(version);
      expect(engine.resolveComment('2')).toEqual(untouched);
    } finally {
      engine.destroy();
    }
  });

  test('viewer document reads reply with the current version and value', async () => {
    const extraBody = '<w:p w14:paraId="00000100"><w:r><w:t xml:space="preserve">Before </w:t></w:r>' +
      '<w:commentRangeStart w:id="1"/><w:r><w:t>the phrase</w:t></w:r><w:commentRangeEnd w:id="1"/>' +
      '<w:r><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>' +
      '<w:ins w:id="9" w:author="A" w:date="2026-10-01T00:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins>' +
      '<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>';
    const comments = '<w:comment w:id="1" w:author="Reviewer"><w:p><w:r><w:t>Check phrase</w:t></w:r></w:p></w:comment>';
    const { w, engine } = await proposalWorker(extraBody, comments);
    const main = await createYrsSession();
    try {
      main.loadState(engine.encodeState());
      const version = engine.proposalEngine.version();
      const projection = createYrsPositionProjection(main, 'body');
      const position = (offset: number) => yrsLocToProjectedDisplayPosition(main, () => projection, {
        story: 'body', paraId: '00000100', offset,
      })!;
      const revision = main.listRevisions().find((candidate) => candidate.kind === 'insertion')!;
      const requests: Array<{ read: DocxDocumentRead; value?: unknown; text?: string }> = [
        {
          read: { kind: 'findText', request: { text: 'phrase', within: { kind: 'story', story: 'body' }, view: 'accepted', limit: 1 } },
          value: { ...main.findText({ text: 'phrase', within: { kind: 'story', story: 'body' }, view: 'accepted', limit: 1 }), version },
        },
        {
          read: { kind: 'findParagraphs', query: 'phrase', caseSensitive: true, limit: 1 },
          value: [{ paraId: '00000100', match: 'phrase', before: 'Before the ', after: ' new after' }],
        },
        {
          read: { kind: 'selectionInfo', story: 'body', anchor: position(17), head: position(7), expectVersion: version },
          value: main.selectionText({
            story: 'body', start: { paraId: '00000100', offset: 7 }, end: { paraId: '00000100', offset: 17 },
          }),
        },
        {
          read: { kind: 'commentTarget', story: 'body', commentId: '1', expectVersion: version },
          text: 'the phrase',
        },
        {
          read: { kind: 'revisionTarget', story: 'body', revisionId: revision.revisionId, expectVersion: version },
          text: 'new',
        },
      ];
      for (const { read, value, text } of requests) {
        const reply = await w.send({ type: 'documentRead', read });
        expect(reply.ok).toBe(true);
        if (text === undefined) {
          expect(reply.ok && reply.read).toEqual({ version, value });
        } else {
          const range = reply.ok ? (reply.read!.value as { anchor: number; head: number } | null) : null;
          expect(reply.ok && reply.read!.version).toBe(version);
          expect(range).not.toBeNull();
          const covered = await w.send({
            type: 'documentRead',
            read: { kind: 'selectionText', story: 'body', anchor: range!.anchor, head: range!.head, expectVersion: version },
          });
          expect(covered.ok && (covered.read!.value as { text: string } | null)?.text).toBe(text);
        }
        if ('expectVersion' in read) {
          const stale = await w.send({ type: 'documentRead', read: { ...read, expectVersion: `${version}-stale` } });
          expect(stale.ok).toBe(true);
          expect(stale.ok && stale.read).toEqual({ version, value: null });
        }
      }
    } finally {
      main.destroy();
      engine.destroy();
    }
  });

  test('search reads match main display ranges and carry anchors without restarting background layout', async () => {
    const extraBody = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>' +
      '<w:tc><w:tcPr/><w:p w14:paraId="00000100"><w:r><w:t>Paragraph cell</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr/><w:p w14:paraId="00000101"><w:r><w:t>PARAGRAPH cell</w:t></w:r></w:p></w:tc>' +
      '</w:tr></w:tbl><w:sdt><w:sdtPr><w:id w:val="100"/></w:sdtPr><w:sdtContent>' +
      '<w:p w14:paraId="00000102"><w:r><w:t>Paragraph boxed</w:t></w:r></w:p>' +
      '</w:sdtContent></w:sdt>';
    const { w, engine, calls, onResume, complete, expectFullLayout } = await proposalWorker(extraBody);
    const main = await createYrsSession();
    try {
      main.loadState(engine.encodeState());
      const projection = createYrsPositionProjection(main, 'body');
      const expected = main.searchText('paragraph').filter((hit) =>
        hit.story === 'body' || hit.story.startsWith('body:')
      ).map((hit) => ({
        story: hit.story, paraId: hit.paraId, start: hit.start, text: hit.text,
        displayFrom: yrsLocToProjectedDisplayPosition(main, () => projection, {
          story: hit.story, paraId: hit.paraId, offset: hit.start,
        })!,
        displayTo: yrsLocToProjectedDisplayPosition(main, () => projection, {
          story: hit.story, paraId: hit.paraId, offset: hit.end,
        })!,
      })).sort((a, b) => a.displayFrom! - b.displayFrom!);
      const read = { kind: 'searchText', query: 'paragraph', caseSensitive: false } as const;
      let pending!: Promise<DocxEngineWorkerResponse>;
      const order: string[] = [];
      onResume.push(() => {
        pending = w.send({ type: 'documentRead', read }).then((reply) => {
          order.push('search');
          return reply;
        });
      });
      const completed = await complete().then((reply) => { order.push('complete'); return reply; });
      const reply = await pending;
      expect(reply.ok).toBe(true);
      if (!reply.ok || !reply.read) throw new Error('expected search read');
      const value = reply.read.value as ReturnType<typeof readResidentSearch>;
      expect(value).toEqual(readResidentSearch({ ...engine.geometryReader, ...engine }, 'paragraph', false));
      expect(value.matches).toEqual(expected);
      expect(value.matches).toHaveLength(43);
      expect(value.matches.slice(0, 5).map(({ paraId }) => paraId)).toEqual([
        '00000001', '00000100', '00000101', '00000102', '00000002',
      ]);
      expect(value.matches.every((match) => !('anchor' in match))).toBe(true);
      expect(value.carried).toBe(0);
      expect(reply.read.version).toBe(engine.proposalEngine.version());
      expect(order).toEqual(['search', 'complete']);
      expect(calls.filter((call) => call === 'begin')).toHaveLength(1);
      await expectFullLayout(completed);
      const anchors = async (indices: number[]) => {
        const locs = indices.map((index) => {
          const match = value.matches[index];
          return { story: match.story, paraId: match.paraId, offset: match.start };
        });
        const answer = await w.send({ type: 'documentRead', read: {
          kind: 'stickyAnchors', locs, version: reply.read!.version,
        } });
        expect(answer.ok).toBe(true);
        if (!answer.ok || !answer.read) throw new Error('expected sticky anchor read');
        const sticky = answer.read.value as Array<ReturnType<typeof engine.encodeStickyPosition> | null>;
        expect(answer.read.version).toBe(engine.proposalEngine.version());
        expect(sticky).toHaveLength(locs.length);
        sticky.forEach((anchor, index) => {
          expect(anchor).not.toBeNull();
          expect(anchor).toEqual(engine.encodeStickyPosition(locs[index]));
          expect(engine.resolveStickyPosition(anchor!)).toEqual(locs[index]);
          expect(main.resolveStickyPosition(anchor!)).toEqual(locs[index]);
        });
        return sticky;
      };
      const [firstAnchor, cellAnchor, lastAnchor] = await anchors([0, 2, value.matches.length - 1]);
      const validLoc = { story: 'body', paraId: '00000001', offset: 0 };
      const invalid = await w.send({ type: 'documentRead', read: {
        kind: 'stickyAnchors', version: reply.read.version, locs: [
          { story: 'missing', paraId: 'missing', offset: 0 }, validLoc,
        ],
      } });
      expect(invalid).toMatchObject({
        ok: true, read: { value: [null, engine.encodeStickyPosition(validLoc)] },
      });
      const search = async (caseSensitive: boolean, carry = cellAnchor) => {
        const answer = await w.send({ type: 'documentRead', read: {
          ...read, query: 'Paragraph', caseSensitive, carry,
        } });
        expect(answer.ok).toBe(true);
        if (!answer.ok || !answer.read) throw new Error('expected search read');
        return answer.read.value as ReturnType<typeof readResidentSearch>;
      };
      expect((await search(false)).carried).toBe(2);
      const sensitive = await search(true);
      expect(sensitive.matches).toHaveLength(42);
      expect(sensitive.matches.some(({ paraId }) => paraId === '00000101')).toBe(false);
      expect(sensitive.carried).toBe(2);
      expect(engine.proposalEngine.applyEdits({
        expectVersion: engine.proposalEngine.version(),
        steps: [{
          op: 'replaceText', target: { kind: 'paragraph', story: 'body', paraId: '00000001' },
          text: 'Changed 1',
        }],
      }).ok).toBe(true);
      main.loadState(engine.encodeState());
      expect(engine.proposalEngine.version()).not.toBe(reply.read.version);
      await anchors([0, 2]);
      const after = await search(false, firstAnchor);
      expect(after.matches).toHaveLength(42);
      expect(after.carried).toBe(0);
      expect(after.matches[after.carried].paraId).toBe('00000100');
      expect((await search(false, lastAnchor)).carried).toBe(41);
      expect(engine.proposalEngine.applyEdits({
        expectVersion: engine.proposalEngine.version(),
        steps: [{
          op: 'replaceText', target: { kind: 'paragraph', story: 'body', paraId: '00000028' },
          text: 'Changed tail',
        }],
      }).ok).toBe(true);
      const last = await search(false, lastAnchor);
      expect(last.matches).toHaveLength(41);
      expect(last.carried).toBe(40);
      const empty = await w.send({ type: 'documentRead', read: { ...read, query: '' } });
      expect(empty).toMatchObject({ ok: true, read: { value: { matches: [], carried: -1 } } });
    } finally {
      main.destroy();
      engine.destroy();
    }
  });

  test('repeated proposals restart the background layout without switching to synchronous completion', async () => {
    const { w, engine, calls, onResume, proposal, complete, expectFullLayout } = await proposalWorker();
    try {
      const order: string[] = [];
      const proposed: Array<Promise<DocxEngineWorkerResponse>> = [];
      for (let index = 1; index <= 6; index += 1) {
        onResume.push(() => {
          proposed.push(w.send({
            type: 'proposal',
            operation: {
              kind: 'propose',
              request: { expectVersion: engine.proposalEngine.version(), proposals: [proposal(index)] },
            },
          }).then((reply) => {
            order.push(`proposal:${index}`);
            return reply;
          }));
        });
      }
      const completed = await complete().then((reply) => {
        order.push('complete');
        return reply;
      });
      expect(order).toEqual([
        'proposal:1', 'proposal:2', 'proposal:3', 'proposal:4', 'proposal:5', 'proposal:6', 'complete',
      ]);
      for (const reply of await Promise.all(proposed)) {
        expect(reply.ok && reply.proposal?.result?.ok).toBe(true);
        expect(reply.ok && reply.proposal?.changedStories).toEqual(['body']);
      }
      expect(calls.filter((call) => call === 'begin')).toHaveLength(7);
      await expectFullLayout(completed);
    } finally {
      engine.destroy();
    }
  });

  test.each(['propose', 'setStates', 'withdraw'] as const)(
    '%s replies during completion and its relayout paints the visible prefix before completing',
    async (kind) => {
      const { w, engine, calls, onResume, snapshot, booted, proposal, complete, expectFullLayout } =
        await proposalWorker();
      try {
        if (kind !== 'propose') {
          const seeded = await w.send({
            type: 'proposal',
            operation: {
              kind: 'propose',
              request: { expectVersion: engine.proposalEngine.version(), proposals: [proposal()] },
            },
          });
          expect(seeded.ok && seeded.proposal?.result?.ok).toBe(true);
        }
        const order: string[] = [];
        let operation: Promise<DocxEngineWorkerResponse> | undefined;
        let relayout: Promise<DocxEngineWorkerResponse> | undefined;
        let input = layoutInput;
        onResume.push(() => {
          const expectVersion = engine.proposalEngine.version();
          operation = w.send({
            type: 'proposal',
            operation: kind === 'propose'
              ? { kind, request: { expectVersion, proposals: [proposal()] } }
              : kind === 'setStates'
                ? { kind, request: { expectVersion, expectPreviewVersion: 0, changes: [{ id: 'p1', state: 'rejected' }] } }
                : { kind, request: { expectVersion, ids: ['p1'] } },
          }).then((reply) => {
            order.push(kind);
            expect(reply.ok && reply.proposal?.result?.ok).toBe(true);
            if (!reply.ok || !reply.proposal?.result?.ok) throw new Error('proposal failed');
            if (kind === 'withdraw') expect(reply.proposal.geometry.targets.p1).toBeUndefined();
            else expect(reply.proposal.geometry.targets.p1?.ok).toBe(true);
            input = JSON.stringify({
              ...JSON.parse(layoutInput),
              renderEnv: { revisionPreview: proposalRevisionPreview(reply.proposal.result.snapshot) },
            });
            relayout = w.send({
              type: 'sync',
              snapshot: { ...snapshot, fonts: [], layoutInput: input, layoutRevision: 2 },
              extras: '', layoutExtras: '{}', provisionalPages: 1, displayWindow: [0, 1],
              expectedFrameEpoch: 1, paintCaret: false,
            }).then((frame) => {
              order.push('prefix');
              return frame;
            });
            return reply;
          });
        });
        const superseded = await complete();
        expect(superseded.ok && superseded.frame).toBeUndefined();
        await operation!;
        const prefix = await relayout!;
        expect(prefix.ok && prefix.layoutProvisional).toBe(true);
        expect(order).toEqual([kind, 'prefix']);
        expect(calls.filter((call) => call === 'prefix:1')).toHaveLength(2);
        if (!booted.ok || !booted.frame || !prefix.ok || !prefix.frame) throw new Error('frame missing');
        const visible = applyFrameDeltaOwned(
          applyFrameDeltaOwned(null, decodeFrameDelta(new Uint8Array(booted.frame))),
          decodeFrameDelta(new Uint8Array(prefix.frame))
        );
        const pageText = visible.displayList.pages.flatMap((page) => page.primitives.map((primitive) =>
          primitive.kind === 'glyphRun' || primitive.kind === 'text' ? primitive.text : ''
        )).join('');
        expect(pageText).toContain(kind === 'propose' ? 'Changed 1' : 'Paragraph 1');
        let framed: Promise<DocxEngineWorkerResponse> | undefined;
        onResume.push(() => {
          framed = w.send({ type: 'buildFrame', extras: '{}', expectedFrameEpoch: 2, paintCaret: false })
            .then((frame) => {
              order.push('frame');
              return frame;
            });
        });
        const completed = await complete().then((reply) => {
          order.push('complete');
          return reply;
        });
        expect((await framed!).ok).toBe(true);
        expect(order).toEqual([kind, 'prefix', 'frame', 'complete']);
        await expectFullLayout(completed, input);
      } finally {
        engine.destroy();
      }
    }
  );
});

describe('document worker opening', () => {
  test.each([undefined, 256])('forwards the optional preview paragraph budget %s', async (paragraphBudget) => {
    await preloadEditWasm(new Uint8Array(readFileSync(resolve(
      import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'
    ))));
    const bytes = syntheticDocx('plain', 44, 17, {
      tableDense: true,
      blocks: 40,
      trailingShortParagraphs: 170,
    });
    const engine = await createResidentEngineSession();
    const w = worker();
    const forwarded: Array<number | undefined> = [];
    Object.assign(w.harness.session, engine, {
      openDocxPreview: (source: Uint8Array, blocks: number, budget?: number) => {
        forwarded.push(budget);
        return engine.openDocxPreview(source, blocks, budget);
      },
    });
    try {
      const reply = await w.send({
        type: 'open',
        bytes: bytes.buffer as ArrayBuffer,
        previewBlocks: 200,
        ...(paragraphBudget === undefined ? {} : { previewParagraphBudget: paragraphBudget }),
      });
      expect(reply.ok).toBe(true);
      expect(reply.ok && reply.hostJson).toBeDefined();
      expect(forwarded).toEqual([paragraphBudget]);
      const expected = await createResidentEngineSession();
      try {
        const hostJson = expected.openDocxPreview(bytes, 200, paragraphBudget);
        expect(reply.ok && reply.hostJson).toBe(hostJson ?? undefined);
        expect(engine.paragraphIdentities().paragraphs.length).toBe(
          expected.paragraphIdentities().paragraphs.length
        );
        const blockCount = await createResidentEngineSession();
        try {
          blockCount.openDocxPreview(bytes, 200);
          const count = blockCount.paragraphIdentities().paragraphs.length;
          if (paragraphBudget === undefined) {
            expect(engine.paragraphIdentities().paragraphs.length).toBe(count);
          } else {
            expect(engine.paragraphIdentities().paragraphs.length).toBeLessThan(count);
          }
        } finally {
          blockCount.destroy();
        }
      } finally {
        expected.destroy();
      }
    } finally {
      engine.destroy();
    }
  });

  const provisional = '{"layout":{"pages":[1]},"notesConverged":true,"provisional":true}';
  const full = '{"layout":{"pages":[1,2]},"notesConverged":true}';
  const snapshot = {
    clientId: 1,
    state: new Uint8Array([5]),
    fontsRevision: 1,
    fonts: [new Uint8Array([9])],
    renderInputs: [],
    measureInputs: [],
    layoutInput: '{"request":1}',
    layoutWithRegions: true,
    layoutRevision: 1,
    selection: null,
  };

  function openingWorker() {
    const w = worker();
    const calls: string[] = [];
    let epoch = 0;
    Object.assign(w.harness.session, {
      openDocx: (bytes: Uint8Array, digest?: string, generation?: string) => {
        calls.push(`open:${bytes.join(',')}:${digest}:${generation}`);
        return '{"host":1}';
      },
      storiesChangedSince: () => ({ revision: 0, stories: [] }),
      layoutFontRequirementsJson: (input: string) => {
        calls.push(`requirements:${input}`);
        return '[{"key":"a"}]';
      },
      loadState: () => calls.push('loadState'),
      registerFont: () => {
        calls.push('font');
        return 1;
      },
      layoutDocumentWithRegionsPrefixRetainedJson: (input: string, pages: number) => {
        calls.push(`prefix:${input}:${pages}`);
        return provisional;
      },
      layoutDocumentWithRegionsRetainedJson: (input: string) => {
        calls.push(`layout:${input}`);
        return full;
      },
      beginRegionLayout: (input: string) => {
        calls.push(`begin:${input}`);
        return { measuredBlocks: 0, bodyBlocks: 2 };
      },
      resumeRegionLayout: (blocks: number) => {
        calls.push(`resume:${blocks}`);
        return { measuredBlocks: 2, bodyBlocks: 2, layoutJson: full };
      },
      residentCaretSnapshot: () => ({ frameEpoch: epoch, caretRect: null }),
      buildDisplayListFrame: (_input: string, expectedFrameEpoch: number) => {
        calls.push(`frame:${expectedFrameEpoch}`);
        epoch += 1;
        w.harness.delta = {
          protocolVersion: 1,
          full: true,
          frameEpoch: epoch,
          baseFrameEpoch: 0,
          docEpoch: epoch,
          layoutEpoch: epoch,
          pageCount: 0,
          operations: [],
          bytes: new Uint8Array(),
        };
        return new Uint8Array([0]);
      },
      encodeState: () => {
        calls.push('state');
        return new Uint8Array([7, 8]);
      },
      proposalEngine: { version: () => 'opened' },
    });
    return { w, calls };
  }

  async function peerReply(w: ReturnType<typeof worker>, request: ResidentEngineWorkerRequestWithoutId) {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      return await Promise.race([
        w.send(request),
        new Promise<never>((_, reject) => {
          timer = setTimeout(() => reject(new Error(`No ${request.type} reply`)), 1000);
        }),
      ]);
    } finally {
      clearTimeout(timer);
    }
  }

  test('encodeState captures peer metadata, state, version and proposals in one synchronous handler', async () => {
    const { w } = openingWorker();
    await peerReply(w, { type: 'open', bytes: new Uint8Array([1]).buffer });
    let revision = 7;
    const captures: string[] = [];
    Object.assign(w.harness.session, {
      encodeState: () => {
        captures.push(`state:${revision}`);
        queueMicrotask(() => { revision += 1; });
        return new Uint8Array([0, revision, 0]).subarray(1, 2);
      },
      encodePeerMetadata: () => {
        captures.push(`metadata:${revision}`);
        return new Uint8Array([0, revision, 0]).subarray(1, 2);
      },
      proposalEngine: { version: () => {
        captures.push(`version:${revision}`);
        return `v${revision}`;
      } },
    });
    const reply = await peerReply(w, { type: 'encodeState', peerMetadata: true });
    if (!reply.ok || !reply.state || !reply.peerMetadata) throw new Error('Expected peer snapshot');
    expect(captures).toEqual(['state:7', 'metadata:7', 'version:7']);
    expect(new Uint8Array(reply.state)).toEqual(new Uint8Array([7]));
    expect(new Uint8Array(reply.peerMetadata)).toEqual(new Uint8Array([7]));
    expect(reply.version).toBe('v7');
    expect(reply.proposals).toEqual({ previewVersion: 0, entries: [] });
    expect(w.transfers.get(reply.id)).toEqual([reply.state, reply.peerMetadata]);
  });

  test('state-only encodeState keeps its reply and transfer unchanged', async () => {
    const { w } = openingWorker();
    await peerReply(w, { type: 'open', bytes: new Uint8Array([1]).buffer });
    const metadata = mock(() => new Uint8Array([9]));
    Object.assign(w.harness.session, { encodePeerMetadata: metadata });
    const reply = await peerReply(w, { type: 'encodeState' });
    if (!reply.ok || !reply.state) throw new Error('Expected state');
    expect(reply).toEqual({
      id: reply.id, ok: true, state: new Uint8Array([7, 8]).buffer,
      version: 'opened', proposals: { previewVersion: 0, entries: [] },
      memory: w.harness.memories,
    });
    expect(metadata).not.toHaveBeenCalled();
    expect(w.transfers.get(reply.id)).toEqual([reply.state]);
  });

  test.each(['missing', 'rejected'] as const)('encodeState preserves state when metadata is %s', async (kind) => {
    const { w } = openingWorker();
    await peerReply(w, { type: 'open', bytes: new Uint8Array([1]).buffer });
    if (kind === 'rejected') Object.assign(w.harness.session, {
      encodePeerMetadata: () => { throw new PeerMetadataError('unopened', 'No peer source'); },
    });
    const reply = await peerReply(w, { type: 'encodeState', peerMetadata: true });
    if (!reply.ok || !reply.state) throw new Error('Expected valid state despite metadata absence');
    expect(new Uint8Array(reply.state)).toEqual(new Uint8Array([7, 8]));
    expect(reply.peerMetadata).toBeUndefined();
    expect(reply.peerMetadataReason).toContain(kind === 'missing' ? 'missing-capability' : 'unopened');
    expect(reply.version).toBe('opened');
    expect(w.transfers.get(reply.id)).toEqual([reply.state]);
  });

  test('retains the opened source, keeps save history across an opened bootstrap and resets it on destroy/open', async () => {
    const { w } = openingWorker();
    const host = { package: { document: { content: [] } } };
    let source = new Uint8Array([1, 2, 3]).buffer;
    const records: ResidentSaveRecord[] = [];
    const save: ResidentEngineSession['save'] = async (bytes, hostJson, metadata, comments, record) => {
      expect(bytes.buffer).toBe(source);
      expect(hostJson).toBe('{"host":1}');
      expect(metadata).toBe(host);
      expect(comments).toEqual([]);
      if (records.at(-1) !== record) {
        expect(record).toEqual({ full: false });
        records.push(record);
      } else {
        expect(record.full).toBe(true);
        expect(record.saved).toBeDefined();
        expect(record.base).toBe(host);
      }
      const saved = new Uint8Array([4, 5, 6]).buffer;
      record.full = true;
      record.saved = saved;
      record.base = host as unknown as NonNullable<ResidentSaveRecord['base']>;
      return saved;
    };
    Object.assign(w.harness.session, { save });
    expect((await w.send({ type: 'open', bytes: source })).ok).toBe(true);
    const first = await w.send({ type: 'save', host, comments: [] });
    expect(first.ok && first.saved).not.toBe(records[0]!.saved);
    expect(first.ok && [...new Uint8Array(first.saved!)]).toEqual([4, 5, 6]);
    expect((await w.send({ type: 'save', host, comments: [] })).ok).toBe(true);
    expect((await w.send({
      type: 'bootstrap', opened: true, snapshot, extras: '', layoutExtras: '{}', expectedFrameEpoch: 0,
    })).ok).toBe(true);
    expect((await w.send({ type: 'save', host, comments: [] })).ok).toBe(true);
    expect(records).toHaveLength(1);
    w.scope.onmessage({ data: { id: 999, type: 'destroy' } });
    source = new Uint8Array([7, 8]).buffer;
    expect((await w.send({ type: 'open', bytes: source })).ok).toBe(true);
    expect((await w.send({ type: 'save', host, comments: [] })).ok).toBe(true);
    expect(records).toHaveLength(2);
    expect((await w.bootstrap()).ok).toBe(true);
    expect(await w.send({ type: 'save', host, comments: [] })).toMatchObject({
      ok: false, code: 'save-unavailable',
    });
  });

  test('save returns exactly the peer diff only when given a state vector', async () => {
    const { w } = openingWorker();
    const diff = new Uint8Array([7, 8, 9]);
    const encodeStateAsUpdate = mock((_stateVector: Uint8Array) => diff);
    Object.assign(w.harness.session, {
      save: async () => new ArrayBuffer(4),
      encodeStateAsUpdate,
    });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1) })).ok).toBe(true);
    const stateVector = new Uint8Array([1, 2, 3]);
    const saved = await w.send({ type: 'save', comments: [], stateVector });
    expect(saved.ok && saved.updates).toEqual([diff.buffer]);
    expect(encodeStateAsUpdate).toHaveBeenCalledTimes(1);
    expect(encodeStateAsUpdate).toHaveBeenCalledWith(stateVector);
    encodeStateAsUpdate.mockClear();
    expect(await w.send({ type: 'save', comments: [] })).toMatchObject({ ok: true, updates: [] });
    expect(encodeStateAsUpdate).not.toHaveBeenCalled();
  });

  test('syncUpdate applies in mutation order and acknowledges its version, vector and repairs', async () => {
    const { w } = openingWorker();
    const calls: string[] = [];
    let version = 'opened';
    const vector = new Uint8Array([1, 2]);
    const repair = new Uint8Array([3, 4]);
    Object.assign(w.harness.session, {
      applyUpdate: (update: Uint8Array) => { version = String(update[0]); calls.push(`apply:${version}`); },
      encodeStateAsUpdate: (captured: Uint8Array) => {
        expect(captured).toEqual(vector);
        calls.push(`repair:${version}`);
        return repair;
      },
      encodeStateVector: () => vector,
      proposalEngine: { version: () => version },
      save: async () => { calls.push(`save:${version}`); return new ArrayBuffer(0); },
    });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1) })).ok).toBe(true);
    void w.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null });
    const acknowledged = w.send({ type: 'syncUpdate', update: new Uint8Array([2]), stateVector: vector });
    void w.send({ type: 'applyUpdate', update: new Uint8Array([3]), selection: null });
    const saved = w.send({ type: 'save', comments: [] });
    expect(await acknowledged).toMatchObject({ ok: true, version: '2', stateVector: vector.buffer, repair: repair.buffer });
    expect((await saved).ok).toBe(true);
    expect(calls).toEqual(['apply:1', 'apply:2', 'repair:2', 'apply:3', 'save:3']);
  });

  test('a long save reports progress at most once a second, and only while it runs', async () => {
    const { w } = openingWorker();
    let clock = 0;
    const notices: Array<{ progress: number; at: number }> = [];
    const post = w.scope.postMessage.bind(w.scope);
    w.scope.postMessage = (reply: DocxEngineWorkerResponse, transfer?: Transferable[]) => {
      if (reply.ok && reply.progress !== undefined) notices.push({ progress: reply.progress, at: clock });
      post(reply, transfer);
    };
    const engineProgress = () => (globalThis as { __betterofficeEngineProgress?: () => void }).__betterofficeEngineProgress?.();
    Object.assign(w.harness.session, {
      save: async () => {
        for (let step = 0; step < 50; step++) {
          clock += 250;
          engineProgress();
        }
        return new ArrayBuffer(4);
      },
    });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1) })).ok).toBe(true);
    w.harness.now = () => clock;
    expect(notices).toEqual([]);
    const saved = await w.send({ type: 'save', comments: [] });
    expect(saved.ok).toBe(true);
    const saveId = w.answered.at(-1)!;
    expect(notices).toEqual(Array.from({ length: 12 }, (_, index) => ({ progress: saveId, at: (index + 1) * 1_000 })));
    await new Promise((settled) => setTimeout(settled, 0));
    clock += 5_000;
    engineProgress();
    expect(notices).toHaveLength(12);
  });

  test('syncUpdate acknowledges an empty diff and a deletion with an unchanged state vector', async () => {
    const { w } = openingWorker();
    const vector = new Uint8Array([1, 2]);
    let version = 'opened';
    const applyUpdate = mock((update: Uint8Array) => { if (update.length > 0) version = 'deleted'; });
    const encodeStateAsUpdate = mock(() => new Uint8Array([0, 0]));
    Object.assign(w.harness.session, {
      applyUpdate, encodeStateAsUpdate,
      encodeStateVector: () => vector,
      proposalEngine: { version: () => version },
    });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1) })).ok).toBe(true);
    expect(await w.send({ type: 'syncUpdate', update: new Uint8Array(), stateVector: vector })).toMatchObject({
      ok: true, version: 'opened', stateVector: vector.buffer,
    });
    expect(await w.send({ type: 'syncUpdate', update: new Uint8Array([9]), stateVector: vector })).toMatchObject({
      ok: true, version: 'deleted', stateVector: vector.buffer,
    });
    expect(applyUpdate).toHaveBeenCalledTimes(1);
    expect(encodeStateAsUpdate).toHaveBeenCalledTimes(2);
  });

  test('syncUpdate reports a worker trap as a terminal failure', async () => {
    const { w } = openingWorker();
    Object.assign(w.harness.session, { applyUpdate: () => { throw new WebAssembly.RuntimeError('unreachable'); } });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1) })).ok).toBe(true);
    expect(await w.send({ type: 'syncUpdate', update: new Uint8Array([1]), stateVector: new Uint8Array([0]) })).toMatchObject({
      ok: false, terminal: true,
    });
  });

  test('save forwards the peer story set, including an empty set, without reading revisions', async () => {
    const { w } = openingWorker();
    const save = mock(async (..._args: Parameters<ResidentEngineSession['save']>) => new ArrayBuffer(4));
    const storiesChangedSince = mock(() => { throw new Error('save must not read revisions'); });
    Object.assign(w.harness.session, { save, storiesChangedSince });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1) })).ok).toBe(true);
    for (const stories of [['hf:rIdH1'], []]) {
      expect((await w.send({ type: 'save', comments: [], stories })).ok).toBe(true);
      expect(save.mock.calls.at(-1)![5]).toEqual(stories);
    }
    expect((await w.send({ type: 'save', comments: [] })).ok).toBe(true);
    expect(save.mock.calls.at(-1)![5]).toBeUndefined();
    expect(storiesChangedSince).not.toHaveBeenCalled();
  });

  test('a preview rejects save as still opening', async () => {
    const { w } = openingWorker();
    Object.assign(w.harness.session, { openDocxPreview: () => '{"host":"preview"}' });
    expect((await w.send({ type: 'open', bytes: new ArrayBuffer(1), previewBlocks: 1 })).ok).toBe(true);
    expect(await w.send({ type: 'save', comments: [] })).toMatchObject({
      ok: false, code: 'save-unavailable', error: 'Document worker is still opening',
    });
  });

  test('opens a package, lays it out without a state to load, and hands its state over', async () => {
    const { w, calls } = openingWorker();
    const opened = await w.send({
      type: 'open',
      bytes: new Uint8Array([1, 2, 3]).buffer,
      digest: 'abc',
      generation: 'opening',
      heapLimitBytes: 1024,
    });
    expect(opened.ok && opened.hostJson).toBe('{"host":1}');
    expect(opened.ok && opened.stateVector).toBeDefined();
    expect(w.harness.directBatches).toEqual([true]);
    expect(opened.memory).toEqual(w.harness.memories);
    const requirements = await w.send({ type: 'fontRequirements', layoutInput: '{"request":1}' });
    expect(requirements.ok && requirements.requirementsJson).toBe('[{"key":"a"}]');
    expect(requirements.memory).toEqual(w.harness.memories);

    const framed = await w.send({
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      layoutExtras: '{}',
      expectedFrameEpoch: 0,
      provisionalPages: 3,
    });
    expect(framed.ok && framed.layoutJson).toBe(provisional);
    expect(framed.ok && framed.layoutProvisional).toBe(true);
    expect((w.harness as { heapLimits?: unknown[] }).heapLimits).toEqual([1024]);
    expect(calls).toEqual([
      'open:1,2,3:abc:opening',
      'requirements:{"request":1}',
      'font',
      'prefix:{"request":1}:3',
      'frame:0',
    ]);

    const state = await w.send({ type: 'encodeState' });
    expect(state.ok && [...new Uint8Array(state.state!)]).toEqual([7, 8]);
    expect(state.ok && state.version).toBe('opened');
    expect(state.ok && state.proposals).toEqual({ previewVersion: 0, entries: [] });
    expect(state.memory).toEqual(w.harness.memories);
    expect(calls[calls.length - 1]).toBe('state');

    const completed = await w.send({
      type: 'completeLayout',
      expectedFrameEpoch: 1,
      paintCaret: false,
      sliceBlocks: 2,
    });
    expect(completed.ok && completed.layoutJson).toBe(full);
    expect(completed.ok && completed.layoutProvisional).toBeUndefined();
    expect(calls.slice(-3)).toEqual(['begin:{"request":1}', 'resume:2', 'frame:1']);
  });

  test('answers a repeated font requirements request from the last answer until the document updates', async () => {
    const { w, calls } = openingWorker();
    const listeners = new Set<() => void>();
    Object.assign(w.harness.session, {
      onUpdate: (listener: () => void) => {
        listeners.add(listener);
        return () => listeners.delete(listener);
      },
    });
    expect((await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer })).ok).toBe(true);
    const ask = async (layoutInput: string) => {
      const answer = await w.send({ type: 'fontRequirements', layoutInput });
      expect(answer.ok && answer.requirementsJson).toBe('[{"key":"a"}]');
    };
    for (const input of ['{"request":1}', '{"request":1}', '{"request":2}', '{"request":2}']) {
      await ask(input);
    }
    for (const listener of [...listeners]) listener();
    expect(listeners.size).toBe(0);
    await ask('{"request":2}');
    await ask('{"request":2}');
    expect(calls.filter((call) => call.startsWith('requirements:'))).toEqual([
      'requirements:{"request":1}',
      'requirements:{"request":2}',
      'requirements:{"request":2}',
    ]);
  });

  test('opens a preview, lays it out, and replaces it with the whole package', async () => {
    const { w, calls } = openingWorker();
    Object.assign(w.harness.session, {
      openDocxPreview: (bytes: Uint8Array, blocks: number) => {
        calls.push(`preview:${bytes.join(',')}:${blocks}`);
        return '{"host":"preview"}';
      },
      destroy: () => calls.push('destroy'),
    });
    const bootstrap = {
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      layoutExtras: '{}',
      expectedFrameEpoch: 0,
      provisionalPages: 3,
    } as const;

    const preview = await w.send({ type: 'open', bytes: new Uint8Array([1, 2]).buffer, previewBlocks: 200 });
    expect(preview.ok && preview.hostJson).toBe('{"host":"preview"}');
    expect(preview.ok && preview.stateVector).toBeDefined();
    expect(w.harness.directBatches).toEqual([]);
    const framed = await w.send(bootstrap);
    expect(framed.ok && framed.layoutJson).toBe(provisional);
    expect(framed.ok && framed.documentPreview).toBe(true);
    expect(framed.ok && framed.documentAsOpened).toBeUndefined();
    // A second preview never replaces the first.
    const again = await w.send({ type: 'open', bytes: new Uint8Array([1, 2]).buffer, previewBlocks: 200 });
    expect(again.ok).toBe(false);

    const opened = await w.send({ type: 'open', bytes: new Uint8Array([3]).buffer, digest: 'abc' });
    expect(opened.ok && opened.hostJson).toBe('{"host":1}');
    expect(w.harness.directBatches).toEqual([true]);
    const full = await w.send({ ...bootstrap, expectedFrameEpoch: 1 });
    expect(full.ok && full.layoutJson).toBe(provisional);
    expect(full.ok && full.documentPreview).toBeUndefined();
    expect(full.ok && full.documentAsOpened).toBe(true);
    expect(calls).toEqual([
      'preview:1,2:200',
      'font',
      'prefix:{"request":1}:3',
      'frame:0',
      'destroy',
      'open:3:abc:undefined',
      'font',
      'prefix:{"request":1}:3',
      'frame:1',
    ]);
    expect(w.harness.sessionsCreated).toBe(2);

    // The whole package is never replaced.
    const replaced = await w.send({ type: 'open', bytes: new Uint8Array([4]).buffer });
    expect(replaced.ok).toBe(false);
    expect(calls).not.toContain('open:4:undefined:undefined');

    // A package that cannot open as a preview opens nothing, and the whole package opens after.
    const refusing = openingWorker();
    Object.assign(refusing.w.harness.session, {
      openDocxPreview: () => null,
      destroy: () => refusing.calls.push('destroy'),
    });
    const refused = await refusing.w.send({ type: 'open', bytes: new Uint8Array([5]).buffer, previewBlocks: 200 });
    expect(refused.ok && refused.previewRefused).toBe(true);
    expect(refused.ok && refused.hostJson).toBeUndefined();
    const fallback = await refusing.w.send({ type: 'open', bytes: new Uint8Array([6]).buffer });
    expect(fallback.ok && fallback.hostJson).toBe('{"host":1}');
    expect(refusing.calls).toEqual(['destroy', 'open:6:undefined:undefined']);
  });

  test('a frame after the document version changes is no longer as opened', async () => {
    const { w } = openingWorker();
    let version = 'opened';
    w.harness.session.proposalEngine.version = () => version;
    expect((await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer })).ok).toBe(true);
    const first = await w.send({
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      layoutExtras: '{}',
      expectedFrameEpoch: 0,
    });
    expect(first.ok && first.documentVersion).toBe('opened');
    expect(first.ok && first.documentAsOpened).toBe(true);

    version = 'changed';
    const changed = await w.send({
      type: 'buildFrame',
      extras: '',
      expectedFrameEpoch: 1,
      paintCaret: false,
    });
    expect(changed.ok && changed.documentVersion).toBe('changed');
    expect(changed.ok && changed.documentAsOpened).toBeUndefined();
  });

  test('an update before the first frame of the whole document leaves that frame not as opened', async () => {
    const { w } = openingWorker();
    let version = 'opened';
    Object.assign(w.harness.session, {
      applyUpdate: () => { version = 'changed'; },
    });
    w.harness.session.proposalEngine.version = () => version;
    expect((await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer })).ok).toBe(true);
    void w.send({ type: 'applyUpdate', update: new Uint8Array([1]), selection: null });
    const first = await w.send({
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      layoutExtras: '{}',
      expectedFrameEpoch: 0,
    });
    expect(first.ok && first.documentVersion).toBe('changed');
    expect(first.ok && first.documentAsOpened).toBeUndefined();
  });

  test('a replica state synced before the first frame of the whole document leaves that frame not as opened', async () => {
    const { w } = openingWorker();
    let version = 'opened';
    Object.assign(w.harness.session, {
      loadState: () => { version = 'changed'; },
    });
    w.harness.session.proposalEngine.version = () => version;
    expect((await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer })).ok).toBe(true);
    const synced = await w.send({
      type: 'sync',
      snapshot,
      extras: '',
      layoutExtras: '{}',
      expectedFrameEpoch: 0,
      paintCaret: false,
    });
    expect(synced.ok && synced.documentVersion).toBe('changed');
    expect(synced.ok && synced.documentAsOpened).toBeUndefined();
  });

  test('proposal requests between open and bootstrap leave the worker registry empty', async () => {
    const { w } = openingWorker();
    expect((await w.send({ type: 'open', bytes: new Uint8Array([4]).buffer })).ok).toBe(true);
    const operations: ResidentProposalOperation[] = [
      {
        kind: 'propose',
        request: {
          expectVersion: 'opened',
          proposals: [
            {
              id: 'too-early',
              paragraph: { kind: 'session', sessionId: 'opened', story: 'body', paraId: 'p1' },
              suggest: { author: 'Host', date: '2026-09-30T00:00:00Z' },
              op: 'insertText',
              at: 'end',
              text: '!',
            },
          ],
        },
      },
      { kind: 'snapshot' },
    ];
    for (const operation of operations) {
      const refused = await w.send({ type: 'proposal', operation });
      expect(refused).toMatchObject({
        ok: false,
        error: 'Document worker has not laid out its document',
      });
      expect(!refused.ok && refused.terminal).toBeUndefined();
    }
    Object.assign(w.harness.session, {
      storiesChangedSince: () => ({ revision: 0, stories: [] }),
      geometryReader: { version: () => 'opened' },
    });
    const bootstrapped = await w.send({
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      expectedFrameEpoch: 0,
    });
    expect(bootstrapped.ok).toBe(true);
    const empty = await w.send({ type: 'proposal', operation: { kind: 'snapshot' } });
    expect(empty.ok && empty.proposal?.mirror).toEqual({
      version: 'opened',
      proposals: { previewVersion: 0, entries: [] },
    });
  });

  test('a snapshot bootstrap lays out the same provisional prefix after loading state', async () => {
    const { w, calls } = openingWorker();
    const framed = await w.send({
      type: 'bootstrap',
      snapshot,
      extras: '',
      layoutExtras: '{}',
      expectedFrameEpoch: 0,
      provisionalPages: 3,
    });
    expect(framed.ok && framed.layoutJson).toBe(provisional);
    expect(framed.ok && framed.layoutProvisional).toBe(true);
    expect(framed.ok && framed.documentAsOpened).toBeUndefined();
    expect(calls).toEqual(['loadState', 'font', 'prefix:{"request":1}:3', 'frame:0']);
  });

  for (const count of [0, 2]) {
    test(`reports ${count} revisions from the opened session`, async () => {
      const { w } = openingWorker();
      w.harness.session.revisionCount = () => count;
      await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer });
      const response = await w.send({ type: 'revisionCount' });
      expect(response.ok && response.revisionCount).toBe(count);
      expect(response.memory).toEqual(w.harness.memories);
    });
  }

  test('revision count requires an initialized session', async () => {
    const { w } = openingWorker();
    const response = await w.send({ type: 'revisionCount' });
    expect(response).toMatchObject({
      ok: false,
      error: 'Document worker is not initialized',
    });
  });

  for (const type of ['open', 'fontRequirements', 'encodeState', 'revisionCount'] as const) {
    test(`${type} attributes an OOM trap and refuses queued requests`, async () => {
      const { w, calls } = openingWorker();
      if (type !== 'open') {
        await w.send({ type: 'open', bytes: new Uint8Array([4]).buffer });
      }
      calls.length = 0;
      w.harness.memories[0].failedAllocationBytes = 64;
      const method = {
        open: 'openDocx',
        fontRequirements: 'layoutFontRequirementsJson',
        encodeState: 'encodeState',
        revisionCount: 'revisionCount',
      }[type];
      Object.assign(w.harness.session, {
        [method]: () => {
          calls.push('trap');
          throw new WebAssembly.RuntimeError('unreachable');
        },
      });
      const failed = w.send(
        type === 'open'
          ? { type, bytes: new Uint8Array([4]).buffer }
          : type === 'fontRequirements'
            ? { type, layoutInput: snapshot.layoutInput }
            : { type }
      );
      const queued = w.send({ type: 'encodeState' });
      for (const reply of await Promise.all([failed, queued])) {
        expect(!reply.ok && reply.terminal && reply.outOfMemory).toBe(true);
        expect(!reply.ok && reply.error).toBe(
          'Document worker ran out of memory allocating 64 bytes: unreachable'
        );
        expect(reply.memory).toEqual(w.harness.memories);
        expect(w.answered.filter((id) => id === reply.id)).toHaveLength(1);
      }
      expect(calls).toEqual(['trap']);
    });
  }

  test('a second open fails and keeps the document the first one opened', async () => {
    const { w, calls } = openingWorker();
    expect((await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer })).ok).toBe(true);
    const second = await w.send({ type: 'open', bytes: new Uint8Array([2]).buffer });
    expect(!second.ok && second.error).toBe('Document worker already holds a document');
    expect(!second.ok && second.terminal).toBeFalsy();
    const framed = await w.send({
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      expectedFrameEpoch: 0,
    });
    expect(framed.ok).toBe(true);
    expect(calls.filter((call) => call.startsWith('open:'))).toEqual(['open:1:undefined:undefined']);
    expect((w.harness as { heapLimits?: unknown[] }).heapLimits).toHaveLength(1);
  });

  test('an opened bootstrap refuses a heap limit other than the one it opened under', async () => {
    const { w } = openingWorker();
    await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer, heapLimitBytes: 1024 });
    const bootstrap = (heapLimitBytes?: number) =>
      w.send({
        type: 'bootstrap',
        opened: true,
        snapshot,
        extras: '',
        expectedFrameEpoch: 0,
        ...(heapLimitBytes !== undefined ? { heapLimitBytes } : {}),
      });
    const refused = await bootstrap(2048);
    expect(!refused.ok && refused.error).toBe(
      'Document worker opened its document under another heap limit'
    );
    expect((await bootstrap(1024)).ok).toBe(true);
  });

  test('a package that fails to open frees its session and leaves the worker able to open', async () => {
    const { w, calls } = openingWorker();
    const { openDocx } = w.harness.session as { openDocx?: unknown };
    Object.assign(w.harness.session, {
      openDocx: () => {
        throw new Error('not a package');
      },
      destroy: () => calls.push('destroy'),
    });
    const failed = await w.send({ type: 'open', bytes: new Uint8Array([1]).buffer });
    expect(!failed.ok && failed.error).toBe('not a package');
    expect(!failed.ok && failed.terminal).toBeFalsy();
    expect(calls).toEqual(['destroy']);
    Object.assign(w.harness.session, { openDocx });
    expect((await w.send({ type: 'open', bytes: new Uint8Array([2]).buffer })).ok).toBe(true);
  });

  test('a bootstrap of an opened document fails, and keeps the worker, when nothing was opened', async () => {
    const { w, calls } = openingWorker();
    const refused = await w.send({
      type: 'bootstrap',
      opened: true,
      snapshot,
      extras: '',
      expectedFrameEpoch: 0,
    });
    expect(refused.ok).toBe(false);
    expect(!refused.ok && refused.terminal).toBeFalsy();
    expect(calls).toEqual([]);
    const opened = await w.send({ type: 'open', bytes: new Uint8Array([4]).buffer });
    expect(opened.ok).toBe(true);
  });
});


test('package_image_remains_decodable_after_edit_on_its_page', async () => {
  const { w, engines, init } = await nativeCommandWorker(false, true);
  const decoded: Uint8Array[] = [];
  w.harness.fetchImage = async (source) => ({ blob: async () => (await fetch(source)).blob() });
  w.harness.decodeImage = async function(blob?: Blob) {
    decoded.push(new Uint8Array(await blob!.arrayBuffer()));
    return new Surface() as unknown as ImageBitmap;
  };
  try {
    const initial = await w.send({ type: 'commandInit', request: init });
    expect(initial.ok).toBe(true);
    if (!initial.ok) throw new Error(initial.error);
    expect(initial.commandInitial?.frame.payload.stagedPresentation?.pages).toHaveLength(1);
    expect(w.harness.resolvedImages.length).toBeGreaterThan(0);
    expect(w.harness.resolvedImages.every((image) => image instanceof Surface)).toBe(true);
    decoded.length = 0;
    w.harness.resolvedImages.length = 0;
    const edited = await w.send({ type: 'edit', command: commandEnvelope(1) });
    if (!edited.ok) throw new Error(edited.error);
    expect(edited.commandAck?.outcomes).toEqual([{ seq: 1, status: 'applied' }]);
    expect(edited.commandAck?.frame?.coversThroughSeq).toBe(1);
    expect(w.harness.resolvedImages.length).toBeGreaterThan(0);
    expect(w.harness.resolvedImages.every((image) => image instanceof Surface)).toBe(true);
    const png = Uint8Array.from(Buffer.from(readFileSync(resolve(import.meta.dir,
      '__fixtures__/seed-parity/images/word/media/image1.png.base64'), 'utf8'), 'base64'));
    expect(decoded).toEqual([png]);
  } finally {
    for (const engine of engines) engine.destroy();
  }
}, 15_000);

describe('slow saves on a slow host', () => {
  async function slowSave(stageMs: number[], reports: boolean) {
    const arm = await commandWorker();
    const realSetTimeout = globalThis.setTimeout;
    const realClearTimeout = globalThis.clearTimeout;
    const budgets = new Map<number, number>();
    const callbacks = new Map<number, () => void>();
    let nextBudget = -1;
    globalThis.setTimeout = ((callback: () => void, ms?: number, ...rest: unknown[]) => {
      if (ms !== RESIDENT_WORKER_SILENCE_MS) return realSetTimeout(callback, ms, ...rest);
      const id = nextBudget--;
      budgets.set(id, ms);
      callbacks.set(id, callback);
      return id;
    }) as typeof setTimeout;
    globalThis.clearTimeout = ((id: number) => {
      if (budgets.delete(id)) callbacks.delete(id);
      else realClearTimeout(id);
    }) as typeof clearTimeout;
    let clock = 0;
    arm.w.harness.now = () => clock;
    const elapse = (ms: number) => {
      clock += ms;
      for (const [id, left] of [...budgets]) {
        if (left > ms) { budgets.set(id, left - ms); continue; }
        const callback = callbacks.get(id)!;
        budgets.delete(id);
        callbacks.delete(id);
        callback();
      }
    };
    Object.assign(arm.w.harness.session, {
      encodeStateVector: () => new Uint8Array([1]),
      save: async () => {
        for (const ms of stageMs) {
          elapse(ms);
          if (reports) (globalThis as { __betterofficeEngineProgress?: () => void }).__betterofficeEngineProgress?.();
          await Promise.resolve();
        }
        return new ArrayBuffer(4);
      },
    });
    try {
      return { arm, saved: await arm.client.save({ comments: [] }).then((value) => value, (error: Error) => error) };
    } finally {
      globalThis.setTimeout = realSetTimeout;
      globalThis.clearTimeout = realClearTimeout;
    }
  }

  test('a save past the silence window resolves while every stage reports progress', async () => {
    const { arm, saved } = await slowSave([20_000, 45_000, 30_000, 55_000, 10_000], true);
    expect(saved).toMatchObject({ bytes: expect.any(ArrayBuffer) });
    expect(arm.terminated).toBe(false);
  });

  test('a save that goes silent past the window still fails', async () => {
    const { arm, saved } = await slowSave([20_000, 45_000, 30_000, 55_000, 10_000], false);
    expect(saved).toBeInstanceOf(Error);
    expect((saved as Error).message).toContain('did not answer save');
    expect(arm.terminated).toBe(true);
  });
});
