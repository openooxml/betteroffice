import { afterEach, describe, expect, it, spyOn } from 'bun:test';
import { createSessionClient, OFFICE_SESSION_SILENCE_MS, supplyWasmFetch, type SessionClientOptions } from './client';
import { ENGINE_SILENCE_MS, isEngineLoadError } from './engineLoad';
import { WASM_RETRY_MS } from './fetchWasm';
import { createSessionHost } from './host';
import type { SessionTransport } from './transport';
import { createWorkerWasmInitializer } from './wasm';

type Methods = { open(): Promise<string> };
const ENGINE = new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0]);
const URL_INPUT = new URL('https://example.test/engine.wasm');
const restorers: (() => void)[] = [];
afterEach(() => { for (const restore of restorers.splice(0)) restore(); });
const settle = (ms = 5) => new Promise((resolve) => setTimeout(resolve, ms));

/** A client whose silence limit runs on a clock that only `pass` moves. */
function session(page: SessionTransport, options: Partial<SessionClientOptions<Methods>> = {}) {
  let now = 0;
  let limit: { at: number; ms: number; end: () => void } | undefined;
  const client = createSessionClient<Methods, {}>(page, {
    methods: { open: true }, now: () => now,
    timer: (end, ms) => {
      const armed = { at: now + ms, ms, end };
      limit = armed;
      return () => { if (limit === armed) limit = undefined; };
    }, ...options,
  });
  const state: { result?: unknown } = {};
  return {
    state,
    get limit() { return limit?.ms; },
    open() { void client.call.open().then((value) => { state.result = value; }, (error) => { state.result = error; }); },
    async pass(ms: number) {
      now += ms;
      if (limit && limit.at <= now) limit.end();
      await settle();
    },
  };
}

function pair(streams: boolean, modules = true): { page: SessionTransport; worker: SessionTransport } {
  const listeners = [new Set<(message: unknown) => void>(), new Set<(message: unknown) => void>()] as const;
  const side = (own: 0 | 1): SessionTransport => ({
    post(message, transfer) {
      if (!streams && transfer?.some((item) => item instanceof ReadableStream)) {
        throw new DOMException('No stream transfer', 'DataCloneError');
      }
      if (!modules && (message as { kind?: unknown }).kind === 'wasm-module') throw new DOMException('No module copy', 'DataCloneError');
      queueMicrotask(() => { for (const listener of [...listeners[own === 0 ? 1 : 0]]) listener(message); });
    },
    listen(listener) { listeners[own].add(listener); return () => { listeners[own].delete(listener); }; },
    onError: () => () => {}, close() {},
  });
  return { page: side(0), worker: side(1) };
}

/** A page and a worker on a line that brings the engine only when told to. */
function line(route: 'worker' | 'stream' | 'bytes', { hangs = false, modules = true } = {}) {
  let body!: ReadableStreamDefaultController<Uint8Array>;
  let down = false;
  let refuse!: (error: Error) => void;
  const lost = new Promise<never>((_, reject) => { refuse = reject; });
  void lost.catch(() => {});
  let answer!: (response: Response) => void;
  const answered = new Promise<Response>((resolve) => { answer = resolve; });
  const fetch = spyOn(globalThis, 'fetch').mockImplementation((async () => {
    if (down) throw new TypeError('Failed to fetch');
    return Promise.race([answered, lost]);
  }) as unknown as typeof globalThis.fetch);
  restorers.push(() => fetch.mockRestore());
  const { page, worker } = pair(route === 'stream', modules);
  const initialize = createWorkerWasmInitializer(worker, URL_INPUT, async () => {});
  const host = { hangs };
  createSessionHost<Methods, {}, null>(worker, {
    context: null, policies: { open: { lane: 'interactive' } },
    handlers: { open: async () => {
      await initialize();
      return host.hangs ? new Promise<string>(() => {}) : 'open';
    } },
  });
  return {
    page, host,
    supply() { if (route !== 'worker') supplyWasmFetch(page, URL_INPUT); },
    async headers() {
      answer(new Response(new ReadableStream<Uint8Array>({ start(controller) { body = controller; } }),
        { headers: { 'Content-Type': 'application/wasm' } }));
      await settle();
    },
    async rest() { body.enqueue(ENGINE.slice()); body.close(); await settle(); },
    async breaks() {
      down = true;
      const error = new TypeError('Failed to fetch');
      if (body) body.error(error); else refuse(error);
      await settle(WASM_RETRY_MS + 100);
    },
  };
}

describe.each([
  ['by the worker', 'worker'], ['by the page as a stream', 'stream'], ['by the page as a whole', 'bytes'],
] as const)('an engine loaded %s', (_, route) => {
  async function open(options?: { hangs?: boolean; modules?: boolean }) {
    const wire = line(route, options), opened = session(wire.page);
    wire.supply();
    opened.open();
    await settle();
    return { ...wire, ...opened };
  }

  it('opens after almost five minutes without a message', async () => {
    const slow = await open();
    await slow.headers();
    await slow.pass(ENGINE_SILENCE_MS - 1);
    expect(slow.state).toEqual({});
    await slow.rest();
    expect(slow.state.result).toBe('open');
  });

  it.each(['never answers', 'stalls half way'])('counts as not loaded after five minutes when the line %s', async (how) => {
    const dead = await open();
    if (how === 'stalls half way') await dead.headers();
    await dead.pass(ENGINE_SILENCE_MS - 1);
    expect(dead.state).toEqual({});
    await dead.pass(1);
    expect(dead.state.result).toMatchObject({ code: 'silence' });
    expect(isEngineLoadError(dead.state.result)).toBe(true);
  });

  it.each(['before the headers', 'half way'])('counts as not loaded at once when the line breaks %s', async (when) => {
    const broken = await open();
    if (when === 'half way') await broken.headers();
    await broken.breaks();
    expect(broken.state.result).toBeInstanceOf(Error);
    expect(isEngineLoadError(broken.state.result)).toBe(true);
  });

  it.each([true, false])('leaves a file that hangs once the engine is there one minute, its module posted: %p', async (modules) => {
    const hung = await open({ hangs: true, modules });
    await hung.headers();
    await hung.pass(ENGINE_SILENCE_MS - 1);
    await hung.rest();
    await hung.pass(OFFICE_SESSION_SILENCE_MS - 1);
    expect(hung.state).toEqual({});
    await hung.pass(1);
    expect(hung.state.result).toMatchObject({ code: 'silence' });
    expect(isEngineLoadError(hung.state.result)).toBe(false);
  });
});

it('a session that takes over a worker waits longer only while the engine is not there yet', async () => {
  const wire = line('worker');
  const early = session(wire.page);
  early.open();
  await settle();
  expect(early.limit).toBe(ENGINE_SILENCE_MS);
  await wire.headers();
  await wire.rest();
  expect(early.state.result).toBe('open');
  wire.host.hangs = true;
  const late = session(wire.page);
  late.open();
  await settle();
  expect(late.limit).toBe(OFFICE_SESSION_SILENCE_MS);
});

describe('the limit', () => {
  function opened(options?: Partial<SessionClientOptions<Methods>>) {
    let send!: (message: unknown) => void;
    const client = session({
      post() {}, listen(listener) { send = listener; return () => {}; }, onError: () => () => {}, close() {},
    }, options);
    client.open();
    return { client, send: (message: object) => { send({ protocol: 1, ...message }); return client.limit; } };
  }

  it('is one minute for a worker that has said nothing', async () => {
    const { client } = opened();
    expect(client.limit).toBe(OFFICE_SESSION_SILENCE_MS);
    await client.pass(OFFICE_SESSION_SILENCE_MS);
    expect(client.state.result).toMatchObject({ code: 'silence' });
    expect(isEngineLoadError(client.state.result)).toBe(false);
  });

  it('is five minutes from the notice of a wait to the first sign of the engine', () => {
    const { send } = opened();
    for (const sign of [{ kind: 'progress', id: 1 }, { kind: 'wasm-module' }]) {
      expect(send({ kind: 'wasm-accept' })).toBe(ENGINE_SILENCE_MS);
      expect(send({ kind: 'reply', id: 99, ok: true, value: undefined })).toBe(ENGINE_SILENCE_MS);
      expect(send({ kind: 'event', name: 'missingFontPack', payload: null })).toBe(ENGINE_SILENCE_MS);
      expect(send(sign)).toBe(OFFICE_SESSION_SILENCE_MS);
    }
  });

  it('stays as set by the caller', () => {
    expect(opened({ silenceMs: 50 }).send({ kind: 'wasm-accept' })).toBe(50);
  });
});
