import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { resolve } from 'node:path';
import { engineKind } from '../wasm/engine';
import { sessionWasmFactory, type WasmTestWorker } from '@betteroffice/shared/office-session/testing/wasmWorker';
import type { ClientMessage } from '@betteroffice/shared/office-session/protocol';
import type { FontPolicy } from '@betteroffice/shared/pptxDefaultFonts';
import { OFFICE_SESSION_SILENCE_MS } from '@betteroffice/shared/office-session/client';
import { ENGINE_SILENCE_MS, isEngineLoadError } from '@betteroffice/shared/office-session/engineLoad';
import type { PresentationCommandOpenOptions } from './commandProtocol';

type Client = typeof import('./commandSession');
let factory: Awaited<ReturnType<typeof sessionWasmFactory<Client>>>;

beforeAll(async () => {
  factory = await sessionWasmFactory<Client>(resolve(import.meta.dir, 'commandSession.ts'),
    resolve(import.meta.dir, 'commandSessionWasmTestWorker.ts'));
});

function input(worker: WasmTestWorker) {
  const open = worker.requests.find((message) => message.kind === 'call' && message.method === 'openCommandEditor');
  if (!open || open.kind !== 'call') throw new Error('Missing open request');
  return open.args[1] as PresentationCommandOpenOptions;
}

function compileRequests(worker: WasmTestWorker) {
  return worker.requests.filter((message) => message.kind === 'wasm-compile');
}

test.each([
  ['by default', undefined, () => {}, true],
  ['with missing page capabilities', true, undefined, false],
] as const)('the session sends the resolved sliced-font mode %s', async (_, slicedFonts, createImageBitmap, expected) => {
  const globals = { navigator: { userAgent: 'Chrome/149.0' }, OffscreenCanvas: class {}, createImageBitmap,
    HTMLCanvasElement: class { transferControlToOffscreen() {} } };
  const originals = Object.entries(globals).map(([key, value]) => {
    const original = Object.getOwnPropertyDescriptor(globalThis, key);
    Object.defineProperty(globalThis, key, { configurable: true, value });
    return [key, original] as const;
  });
  const h = factory();
  const session = h.client.createPptxWorkerSession(new Uint8Array(), { defaultFonts: false, slicedFonts });
  try {
    await session.ready;
    expect(input(h.workers[0]!)).not.toHaveProperty('fontPolicy');
    expect(input(h.workers[0]!).slicedFonts === true).toBe(expected);
  } finally {
    await session.dispose();
    for (const [key, original] of originals) {
      if (original) Object.defineProperty(globalThis, key, original);
      else Reflect.deleteProperty(globalThis, key);
    }
  }
});

test('the session carries a bundled font policy in its open request', async () => {
  const h = factory();
  const fontPolicy: FontPolicy = { kind: 'bundled', packs: ['latin'], baseUrl: 'https://fonts.example.test/' };
  const session = h.client.createPptxWorkerSession(new Uint8Array(), Object.assign({ slicedFonts: true }, { fontPolicy }));
  try {
    await session.ready;
    expect(input(h.workers[0]!)).toHaveProperty('fontPolicy', fontPolicy);
    expect(input(h.workers[0]!)).not.toHaveProperty('slicedFonts');
  } finally { await session.dispose(); }
});

describe.skipIf(engineKind === 'native')('peerless session wasm reuse', () => {
  test('compiles before payload copying and open, then reuses the advertised module after disposal', async () => {
    const h = factory();
    const bytes = new Uint8Array([1, 2, 3]);
    const first = h.client.createPptxWorkerSession(bytes, { fonts: [{ family: 'test',
      get bytes() { h.trace.push('font-access'); return new Uint8Array([4, 5, 6]); } }] });
    try {
      await first.ready;
      const requests = compileRequests(h.workers[0]!);
      expect(requests[0]).toEqual({ protocol: 1, kind: 'wasm-compile', pending: true });
      expect(requests).toHaveLength(2);
      expect(Boolean((requests[1] as { stream?: unknown }).stream ?? (requests[1] as { bytes?: unknown }).bytes)).toBe(true);
      expect(h.trace.indexOf('post:wasm-compile')).toBeLessThan(h.trace.indexOf('font-access'));
      expect(h.trace.indexOf('post:wasm-compile')).toBeLessThan(h.trace.indexOf('post:openCommandEditor'));
      expect(h.trace.indexOf('page-fetch')).toBeLessThan(h.trace.indexOf('receive:openCommandEditor'));
      expect(h.trace).not.toContain('fetch');
      expect(h.workers[0]!.urls).toEqual([]);
      expect(h.compiles).toBe(1);
      expect(input(h.workers[0]!).wasm).toBeUndefined();
    } finally { await first.dispose(); }
    const fetches = h.trace.filter((event) => event === 'page-fetch' || event === 'fetch').length;
    const second = h.client.createPptxWorkerSession(bytes);
    try {
      const client = await second.ready;
      expect(h.workers[0]!.terminated).toBe(true);
      expect(input(h.workers[1]!).wasm).toBe(h.workers[0]!.modules[0]);
      expect(compileRequests(h.workers[1]!)).toEqual([]);
      expect(h.workers[1]!.sources[0]).toBeInstanceOf(WebAssembly.Module);
      expect(h.workers[1]!.modules).toEqual([]);
      expect(h.compiles).toBe(1);
      expect(h.trace.filter((event) => event === 'page-fetch' || event === 'fetch')).toHaveLength(fetches);
      expect(await client.save()).toEqual(bytes);
    } finally { await second.dispose(); }
  });

  for (const kind of ['module', 'bytes'] as const) test(`explicit wasm ${kind} overrides an empty and populated cache`, async () => {
    const h = factory();
    const wasm = kind === 'module' ? new WebAssembly.Module(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0]))
      : new Uint8Array([7, 8, 9]).buffer;
    for (const warm of [false, true]) {
      if (warm) {
        const session = h.client.createPptxWorkerSession(new Uint8Array());
        await session.ready;
        await session.dispose();
      }
      const session = h.client.createPptxWorkerSession(new Uint8Array(), { wasm });
      try {
        await session.ready;
        const worker = h.workers[h.workers.length - 1]!;
        expect(compileRequests(worker)).toEqual([]);
        if (kind === 'module') expect(input(worker).wasm).toBe(wasm);
        else {
          expect(new Uint8Array(worker.sources[0] as ArrayBuffer)).toEqual(new Uint8Array(wasm as ArrayBuffer));
          expect((wasm as ArrayBuffer).byteLength).toBe(3);
        }
        expect(h.compiles).toBe(warm ? 1 : 0);
      } finally { await session.dispose(); }
    }
    const cached = h.client.createPptxWorkerSession(new Uint8Array());
    try { await cached.ready; expect(input(h.workers[h.workers.length - 1]!).wasm).toBe(h.workers[1]!.modules[0]); expect(h.compiles).toBe(1); }
    finally { await cached.dispose(); }
  });

  test('isolates custom workers from the default cache in both directions', async () => {
    const h = factory();
    for (const custom of [true, true, false, true, false]) {
      const session = h.client.createPptxWorkerSession(new Uint8Array(), custom ? { worker: h.worker } : {});
      try {
        await session.ready;
        const worker = h.workers[h.workers.length - 1]!;
        if (custom) { expect(compileRequests(worker)).toEqual([]); expect(input(worker).wasm).toBeUndefined(); }
      } finally { await session.dispose(); }
    }
    expect(input(h.workers[4]!).wasm).toBe(h.workers[2]!.modules[0]);
    expect(h.compiles).toBe(4);
  });

  test('silence counts as a failed load only while the engine is awaited, which may take five minutes', async () => {
    const h = factory();
    const timer = spyOn(globalThis, 'setTimeout');
    const settle = () => new Promise<void>((resolve) => { setImmediate(resolve); });
    /** Lets the limit that was set last run out, and returns it. */
    const silence = () => {
      const [end, ms] = timer.mock.calls.filter(([, ms]) => ms === OFFICE_SESSION_SILENCE_MS || ms === ENGINE_SILENCE_MS).pop()!;
      (end as () => void)();
      return ms;
    };
    try {
      h.holdCompile();
      const stalled = h.client.createPptxWorkerSession(new Uint8Array()).ready.then(() => undefined, (error: unknown) => error);
      await settle();
      expect(silence()).toBe(ENGINE_SILENCE_MS);
      const unloaded = await stalled;
      expect(unloaded).toMatchObject({ code: 'silence' });
      expect(isEngineLoadError(unloaded)).toBe(true);
      const unstarted = h.client.createPptxWorkerSession(new Uint8Array()).ready.then(() => undefined, (error: unknown) => error);
      h.workers[1]!.terminate();
      await settle();
      expect(silence()).toBe(OFFICE_SESSION_SILENCE_MS);
      expect(isEngineLoadError(await unstarted)).toBe(true);
      const opening = h.client.createPptxWorkerSession(new Uint8Array()).ready.then(() => undefined, (error: unknown) => error);
      const worker = h.workers[2]!;
      (worker as unknown as Worker).addEventListener('message', ({ data }) => { if (data.kind === 'wasm-module') worker.terminate(); });
      while (!worker.terminated) await settle();
      expect(silence()).toBe(OFFICE_SESSION_SILENCE_MS);
      const hung = await opening;
      expect(hung).toMatchObject({ code: 'silence' });
      expect(isEngineLoadError(hung)).toBe(false);
    } finally { timer.mockRestore(); }
  });

  for (const failure of ['compile', 'initialize'] as const) test(`retries after ${failure} fails`, async () => {
    const h = factory();
    if (failure === 'compile') h.rejectCompile(new WebAssembly.CompileError('Compile failed'));
    else h.rejectInitialize(new Error('Initialize failed'));
    const failed = h.client.createPptxWorkerSession(new Uint8Array());
    const error = await failed.ready.then(() => undefined, (error: unknown) => error);
    expect(error).toMatchObject({ name: 'SessionFailure', code: 'crash',
      message: failure === 'compile' ? 'Compile failed' : 'Initialize failed' });
    expect(isEngineLoadError(error)).toBe(true);
    await failed.dispose();
    expect(h.workers[0]!.modules).toEqual([]);
    const retry = h.client.createPptxWorkerSession(new Uint8Array());
    try {
      await retry.ready;
      expect(input(h.workers[1]!).wasm).toBeUndefined();
      expect(compileRequests(h.workers[1]!)).toHaveLength(2);
      expect(h.compiles).toBe(2);
    } finally { await retry.dispose(); }
    const cached = h.client.createPptxWorkerSession(new Uint8Array());
    try { await cached.ready; expect(input(h.workers[2]!).wasm).toBe(h.workers[1]!.modules[0]); expect(h.compiles).toBe(2); }
    finally { await cached.dispose(); }
  });

  test('a failed page fetch hands the engine to the worker, which reports its own error without hanging', async () => {
    const h = factory();
    h.pageFetch = () => Promise.reject(new TypeError('network'));
    const session = h.client.createPptxWorkerSession(new Uint8Array());
    try {
      await session.ready;
      expect(compileRequests(h.workers[0]!).map((request) => Object.keys(request).sort().join())).toEqual([
        'kind,pending,protocol', 'kind,protocol',
      ]);
      expect(h.workers[0]!.urls).toHaveLength(1);
      expect(h.compiles).toBe(1);
    } finally { await session.dispose(); }
    const missing = factory();
    missing.pageFetch = () => Promise.resolve(new Response('', { status: 404 }));
    const fallback = missing.client.createPptxWorkerSession(new Uint8Array());
    try { await fallback.ready; expect(missing.workers[0]!.urls).toHaveLength(1); }
    finally { await fallback.dispose(); }
  });

  test('disposing mid-download aborts the page fetch and posts nothing more', async () => {
    const h = factory();
    let signal: AbortSignal | undefined;
    h.pageFetch = (_input, init) => {
      signal = init?.signal ?? undefined;
      return new Promise<Response>((_resolve, reject) => {
        init?.signal?.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError')));
      });
    };
    const session = h.client.createPptxWorkerSession(new Uint8Array());
    await new Promise((resolve) => setTimeout(resolve, 5));
    await session.dispose();
    await new Promise((resolve) => setTimeout(resolve, 5));
    expect(signal?.aborted).toBe(true);
    expect(compileRequests(h.workers[0]!)).toEqual([{ protocol: 1, kind: 'wasm-compile', pending: true }]);
  });

  test('a worker failing before it accepts the engine aborts the page fetch', async () => {
    const h = factory();
    let signal: AbortSignal | undefined;
    h.pageFetch = (_input, init) => {
      signal = init?.signal ?? undefined;
      return new Promise<Response>((_resolve, reject) => {
        init?.signal?.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError')));
      });
    };
    const session = h.client.createPptxWorkerSession(new Uint8Array());
    await new Promise((resolve) => setTimeout(resolve, 5));
    h.workers[0]!.crash();
    await expect(session.ready).rejects.toThrow();
    expect(signal?.aborted).toBe(true);
    await session.dispose();
  });

  test('keys cached modules by asset URL', async () => {
    const h = factory();
    for (const url of ['https://example.test/first.wasm', 'https://example.test/second.wasm', 'https://example.test/first.wasm']) {
      h.assetUrl = url;
      const session = h.client.createPptxWorkerSession(new Uint8Array());
      await session.ready;
      await session.dispose();
    }
    expect(input(h.workers[2]!).wasm).toBe(h.workers[0]!.modules[0]);
    expect(h.compiles).toBe(2);
  });
});

for (const name of ['PptxResourceLimitError', 'PptxEditDecodeError']) test(`types a host open ${name} without a closed connection`, async () => {
  const h = factory();
  const original = Object.assign(new Error(name === 'PptxResourceLimitError'
    ? 'render resource limit exceeded: more than 256 font faces' : 'invalid presentation'), { name });
  h.rejectInitialize(original);
  const session = h.client.createPptxWorkerSession(new Uint8Array());
  const failures: Error[] = [];
  session.subscribeFailure((error) => failures.push(error));
  try {
    const error = await session.ready.then(() => undefined, (error: unknown) => error);
    if (!(error instanceof Error)) throw new Error('Expected an open error');
    if (name === 'PptxResourceLimitError') expect(error.constructor.name).toBe('PptxResourceLimitError');
    expect(error).toMatchObject(name === 'PptxResourceLimitError' ? { name } : { name: 'SessionFailure', code: 'crash' });
    expect(error.message).toBe(original.message);
    expect(error.message).not.toContain('connection closed');
    expect(session.failure).toBe(error);
    expect(failures).toEqual([error]);
    const late: Error[] = [];
    session.subscribeFailure((failure) => late.push(failure));
    expect(late).toEqual([error]);
  } finally { await session.dispose(); }
  expect(h.workers[0]!.terminated).toBe(true);
});

test('transfers copies of document, font views, fallback fonts, updates and explicit wasm', async () => {
  const h = factory();
  const document = new Uint8Array([0, 1, 2, 3, 4]);
  const fonts = new Uint8Array([5, 6, 7, 8, 9]);
  const fallback = new Uint8Array([10, 11, 12]).buffer;
  const update = new Uint8Array([13, 14, 15]);
  const wasm = new Uint8Array([16, 17, 18]).buffer;
  const worker = h.worker();
  const messages: ClientMessage[] = [];
  const post = worker.postMessage.bind(worker);
  const capture = spyOn(worker, 'postMessage').mockImplementation((message, transfer) => {
    messages.push(structuredClone(message));
    if (Array.isArray(transfer)) post(message, transfer);
    else post(message, transfer);
  });
  const session = h.client.createPptxWorkerSession(document.subarray(1, 4), { worker: () => worker,
    fonts: [{ family: 'test', bytes: fonts.subarray(1, 4) }],
    fallbackFonts: [{ family: 'fallback', bytes: new Uint8Array(fallback) }], initialUpdate: update, wasm });
  try {
    const client = await session.ready;
    const open = messages.find((message) => message.kind === 'call' && message.method === 'openCommandEditor');
    if (!open || open.kind !== 'call') throw new Error('Missing open request');
    const sent = open.args[1] as PresentationCommandOpenOptions;
    expect(new Uint8Array(sent.fonts![0]!.bytes)).toEqual(new Uint8Array([6, 7, 8]));
    expect(new Uint8Array(sent.fallbackFonts![0]!.bytes)).toEqual(new Uint8Array([10, 11, 12]));
    expect(sent.initialUpdate).toEqual(update);
    expect(await client.save()).toEqual(new Uint8Array([1, 2, 3]));
    expect(document).toEqual(new Uint8Array([0, 1, 2, 3, 4]));
    expect(fonts).toEqual(new Uint8Array([5, 6, 7, 8, 9]));
    expect(new Uint8Array(fallback)).toEqual(new Uint8Array([10, 11, 12]));
    expect(update).toEqual(new Uint8Array([13, 14, 15]));
    expect(new Uint8Array(wasm)).toEqual(new Uint8Array([16, 17, 18]));
  } finally { capture.mockRestore(); await session.dispose(); }
});

