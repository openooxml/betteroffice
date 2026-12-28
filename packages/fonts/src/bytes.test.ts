import { expect, spyOn, test } from 'bun:test';
import { withinTestBudget } from '@betteroffice/shared/office-session/testing/loadBudget';
import { readFontAsset } from './asset';
import { readFontBytes } from './bytes';
import { spyOnFontFetch } from './fontFetch.test-support';

test('package assets on a Node.js without getBuiltinModule fail loudly instead of fetching', async () => {
  const host = globalThis.process as unknown as { getBuiltinModule?: unknown };
  const original = host.getBuiltinModule;
  const fetch = spyOn(globalThis, 'fetch');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  host.getBuiltinModule = undefined;
  try {
    const url = new URL('../assets/manifest.json', import.meta.url);
    await expect(readFontBytes('manifest.json', url)).rejects.toThrow('needs Node.js 20.16+ or 22.3+');
    await expect(readFontBytes('manifest.json', url)).rejects.toThrow('needs Node.js 20.16+ or 22.3+');
    expect(fetch).not.toHaveBeenCalled();
    expect(warn).toHaveBeenCalledTimes(1);
  } finally {
    host.getBuiltinModule = original;
    fetch.mockRestore();
    warn.mockRestore();
  }
});

test('package assets read from disk when getBuiltinModule exists', async () => {
  const fetch = spyOn(globalThis, 'fetch');
  try {
    const bytes = await readFontBytes('index.ts', new URL('./index.ts', import.meta.url));
    expect(bytes.byteLength).toBeGreaterThan(0);
    expect(fetch).not.toHaveBeenCalled();
  } finally {
    fetch.mockRestore();
  }
});

function deferred<T>() {
  return Promise.withResolvers<T>();
}

test('count proof: three HTTP byte and asset reads fetch once and own their buffers', async () => {
  const url = new URL('https://font-bytes.example/owned.zst');
  const started = deferred<void>();
  const reply = deferred<void>();
  const fetch = spyOnFontFetch(async () => {
    started.resolve();
    await reply.promise;
    return new Response(Uint8Array.of(1, 2, 3));
  });
  const loads = [
    readFontBytes('owned.zst', url),
    readFontBytes('alias.zst', new URL(url.href)),
    readFontAsset('owned.zst', url),
  ];
  const readers = Promise.all(loads);
  try {
    await withinTestBudget(started.promise, 'the HTTP font request');
    reply.resolve();
    const [first, second, third] = await readers;
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(new Set([first, second, third]).size).toBe(3);
    new Uint8Array(first)[0] = 99;
    for (const bytes of [second, third]) expect([...new Uint8Array(bytes)]).toEqual([1, 2, 3]);
    expect([...new Uint8Array(await readFontBytes('owned.zst', url))]).toEqual([1, 2, 3]);
    expect(fetch).toHaveBeenCalledTimes(2);
  } finally {
    reply.resolve();
    await Promise.allSettled(loads);
    fetch.mockRestore();
  }
});

test('caller mutates its URL object after calling: HTTP fetch and concurrent lookup use the original href', async () => {
  const original = 'https://font-bytes.example/original.zst';
  const url = new URL(original);
  const inspect = deferred<void>();
  const requests: string[] = [];
  const fetch = spyOnFontFetch(async (input) => {
    await inspect.promise;
    requests.push(String(input));
    return new Response(Uint8Array.of(String(input) === original ? 42 : 7));
  });
  const first = readFontBytes('font.zst', url);
  url.pathname = '/changed.zst';
  const readers = Promise.all([first, readFontAsset('font.zst', new URL(original))]);
  try {
    inspect.resolve();
    expect((await readers).map((bytes) => new Uint8Array(bytes)[0])).toEqual([42, 42]);
    expect(requests).toEqual([original]);
  } finally {
    await Promise.allSettled([readers]);
    fetch.mockRestore();
  }
});

test('a path-only bundler URL object reaches fetch as it is', async () => {
  const href = '/_next/static/media/font.zst';
  const url = { href, toString: () => href } as unknown as URL;
  const inputs: unknown[] = [];
  const fetch = spyOnFontFetch(async (input) => {
    inputs.push(input);
    return new Response(Uint8Array.of(42));
  });
  try {
    expect(new Uint8Array(await readFontAsset('font.zst', url))[0]).toBe(42);
    expect(inputs).toHaveLength(1);
    expect(inputs[0]).toBe(url);
  } finally {
    fetch.mockRestore();
  }
});

test('HTTP transfer failure: every waiter sees the failure and the next read retries', async () => {
  const url = new URL('https://font-bytes.example/retry.zst');
  const gate = deferred<void>();
  const failure = new TypeError('Offline');
  let offline = true;
  const fetch = spyOnFontFetch(async () => {
    await gate.promise;
    if (offline) throw failure;
    return new Response(Uint8Array.of(42));
  });
  const read = () => readFontBytes('retry.zst', url, 30_000);
  const readers = Promise.allSettled([read(), read(), read()]);
  try {
    gate.resolve();
    for (const result of await readers) expect(result).toEqual({ status: 'rejected', reason: failure });
    expect(fetch).toHaveBeenCalledTimes(1);
    offline = false;
    expect(new Uint8Array(await read())[0]).toBe(42);
    expect(fetch).toHaveBeenCalledTimes(2);
  } finally {
    await readers;
    fetch.mockRestore();
  }
});

test.each([
  ['a reader joins before timeout: the joiner keeps its own budget', 30_000, true, 2],
  ["the shared fetch times out after the joiner's deadline: both reject with a timeout", 60_000, true, 1],
  ['the fetch rejects with an unrelated TimeoutError: both readers get that failure', 30_000, false, 1],
] as const)('in flight x %s', async (_cell, timedOutAt, ownTimeout, fetches) => {
  const url = new URL('https://font-bytes.example/shared-timeout.zst');
  const started = deferred<void>();
  const reply = deferred<Response>();
  const controller = new AbortController();
  const timeoutReason = new DOMException('Timed out', 'TimeoutError');
  const failure = ownTimeout ? timeoutReason : new DOMException('Other timeout', 'TimeoutError');
  const clock = spyOn(performance, 'now').mockReturnValue(0);
  const timeout = spyOn(AbortSignal, 'timeout').mockImplementation(() =>
    controller.signal.aborted ? new AbortController().signal : controller.signal);
  const fetch = spyOnFontFetch(async (_input, options) => {
    const signal = options!.signal!;
    if (signal !== controller.signal) return new Response(Uint8Array.of(42));
    if (ownTimeout) signal.addEventListener('abort', () => reply.reject(signal.reason), { once: true });
    started.resolve();
    return reply.promise;
  });
  const first = Promise.allSettled([readFontBytes('shared-timeout.zst', url, 30_000)]);
  let second: Promise<PromiseSettledResult<ArrayBuffer>[]> | undefined;
  try {
    await withinTestBudget(started.promise, 'the shared font request');
    clock.mockReturnValue(29_900);
    second = Promise.allSettled([readFontAsset('shared-timeout.zst', url, 30_000)]);
    clock.mockReturnValue(timedOutAt);
    controller.abort(timeoutReason);
    if (!ownTimeout) reply.reject(failure);
    expect(await first).toEqual([{ status: 'rejected', reason: failure }]);
    expect(await second).toEqual(fetches === 2
      ? [{ status: 'fulfilled', value: Uint8Array.of(42).buffer }]
      : [{ status: 'rejected', reason: failure }]);
    expect(fetch).toHaveBeenCalledTimes(fetches);
    expect(timeout.mock.calls.map(([ms]) => ms)).toEqual(fetches === 2 ? [30_000, 29_900] : [30_000]);
  } finally {
    controller.abort(timeoutReason);
    reply.resolve(new Response(Uint8Array.of(42)));
    await Promise.all([first, second]);
    fetch.mockRestore();
    timeout.mockRestore();
    clock.mockRestore();
  }
});

function intervalClock() {
  let now = 0;
  let nextId = 0;
  const timers = new Map<number, { at: number; every: number; run: () => void }>();
  const start = spyOn(globalThis, 'setInterval').mockImplementation(((run: () => void, every: number) => {
    timers.set(++nextId, { at: now + every, every, run });
    return nextId;
  }) as unknown as typeof setInterval);
  const stop = spyOn(globalThis, 'clearInterval').mockImplementation(((id: number) => {
    timers.delete(id);
  }) as unknown as typeof clearInterval);
  return {
    timers,
    async advance(ms: number) {
      const end = now + ms;
      for (;;) {
        const [due] = [...timers.values()].sort((a, b) => a.at - b.at);
        if (!due || due.at > end) break;
        now = due.at;
        due.at += due.every;
        due.run();
      }
      now = end;
      await Bun.sleep(0);
    },
    restore() {
      start.mockRestore();
      stop.mockRestore();
    },
  };
}

test.each([['before it answers', 120_000], ['in the middle', 121_000]] as const)(
  "a font from the page's server that falls silent %s ends after two minutes, and the next read fetches again", async (when, ends) => {
    const url = new URL('https://font-bytes.example/silent.zst');
    let silent = true;
    let signal: AbortSignal | null | undefined;
    const fetch = spyOnFontFetch(async (_input, init) => {
      if (!silent) return new Response(Uint8Array.of(42));
      signal = init?.signal;
      const ended = (end: (reason: unknown) => void) => signal?.addEventListener('abort', () => end(signal!.reason));
      if (when === 'before it answers') return new Promise<Response>((_, reject) => ended(reject));
      return new Response(new ReadableStream({ start(body) {
        body.enqueue(Uint8Array.of(1));
        ended((reason) => body.error(reason));
      } }));
    });
    const clock = intervalClock();
    try {
      let outcome: unknown = 'waiting';
      void readFontBytes('silent.zst', url).then(() => { outcome = 'read'; }, (error) => { outcome = error; });
      await clock.advance(0);
      await clock.advance(ends - 1);
      expect(outcome).toBe('waiting');
      await clock.advance(1);
      expect(outcome).toMatchObject({ name: 'TimeoutError', message: 'No font data received for 120 s' });
      expect(signal?.aborted).toBe(true);
      silent = false;
      expect(new Uint8Array(await readFontBytes('silent.zst', url))).toEqual(Uint8Array.of(42));
      expect(clock.timers.size).toBe(0);
    } finally {
      clock.restore();
      fetch.mockRestore();
    }
  });

/** The package's entries are separate bundles, so a page can run several copies of this module. */
async function anotherCopy(): Promise<typeof readFontBytes> {
  const built = await Bun.build({ entrypoints: [new URL('./bytes.ts', import.meta.url).pathname], target: 'bun' });
  const source = Buffer.from(await built.outputs[0]!.text()).toString('base64');
  return (await import(`data:text/javascript;base64,${source}`)).readFontBytes;
}

test.each(['the same entry', 'another entry'] as const)("a slow font from the page's server keeps itself and the fonts waiting behind it in %s alive", async (entry) => {
  const readWaiting = entry === 'another entry' ? await anotherCopy() : readFontBytes;
  let body!: ReadableStreamDefaultController<Uint8Array>;
  const signals = new Map<string, AbortSignal | null | undefined>();
  const fetch = spyOnFontFetch(async (input, init) => {
    const file = String(input).split('/').pop()!;
    const signal = init?.signal;
    signals.set(file, signal);
    if (file === 'waiting.zst') return new Promise<Response>((_, reject) => signal?.addEventListener('abort', () => reject(signal.reason)));
    return new Response(new ReadableStream({ start(stream) {
      body = stream;
      signal?.addEventListener('abort', () => stream.error(signal.reason));
    } }));
  });
  const clock = intervalClock();
  try {
    const slow = readFontBytes('slow.zst', new URL('https://font-bytes.example/slow.zst'));
    const waiting = readWaiting('waiting.zst', new URL('https://font-bytes.example/waiting.zst')).catch((error: unknown) => error);
    await clock.advance(0);
    for (const byte of [1, 2, 3, 4]) {
      await clock.advance(119_000);
      body.enqueue(Uint8Array.of(byte));
      await clock.advance(0);
    }
    body.close();
    expect(new Uint8Array(await slow)).toEqual(Uint8Array.of(1, 2, 3, 4));
    await clock.advance(120_999);
    expect(signals.get('waiting.zst')?.aborted).toBe(false);
    await clock.advance(1);
    expect(await waiting).toMatchObject({ name: 'TimeoutError' });
    expect(clock.timers.size).toBe(0);
  } finally {
    clock.restore();
    fetch.mockRestore();
  }
});

test.each(['no streams', 'streams of another kind'] as const)('a font whose arrival cannot be watched, with %s, is not ended', async (streams) => {
  const { TransformStream } = globalThis;
  let finish!: (bytes: ArrayBuffer) => void;
  let signal: AbortSignal | null | undefined;
  const fetch = spyOnFontFetch(async (_input, init) => {
    signal = init?.signal;
    if (streams === 'no streams') return { ok: true, body: {}, arrayBuffer: () => new Promise<ArrayBuffer>((resolve) => { finish = resolve; }) } as unknown as Response;
    return new Response(new ReadableStream({ start(body) { finish = (bytes) => { body.enqueue(new Uint8Array(bytes)); body.close(); }; } }));
  });
  if (streams !== 'no streams') globalThis.TransformStream = class { readable = {}; writable = {}; } as unknown as typeof TransformStream;
  const clock = intervalClock();
  try {
    const read = readFontBytes('plain.zst', new URL('https://font-bytes.example/plain.zst'));
    await clock.advance(0);
    await clock.advance(300_000);
    expect(signal?.aborted ?? false).toBe(false);
    finish(Uint8Array.of(7).buffer);
    expect(new Uint8Array(await read)).toEqual(Uint8Array.of(7));
  } finally {
    globalThis.TransformStream = TransformStream;
    clock.restore();
    fetch.mockRestore();
  }
});
