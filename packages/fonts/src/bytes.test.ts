import { expect, spyOn, test } from 'bun:test';
import { withinTestBudget } from '../../../shared/office-session/testing/loadBudget';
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
