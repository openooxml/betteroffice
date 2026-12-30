import { afterEach, describe, expect, it, mock, spyOn } from 'bun:test';
import { fetchWasm, WASM_RETRY_MS } from './fetchWasm';

const WASM_BYTES = new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0]);
const ENGINE = new URL('https://example.test/engine.wasm');
const compile = async (response: Response) => WebAssembly.compile(await response.arrayBuffer());
const engine = () => new Response(WASM_BYTES.slice());
const brokenOff = (error: Error) => () => {
  const response = new Response(WASM_BYTES.slice());
  response.arrayBuffer = () => Promise.reject(error);
  return response;
};
const restorers: (() => void)[] = [];
afterEach(() => { for (const restore of restorers.splice(0)) restore(); });

function downloads(...answers: (() => Response | Promise<Response>)[]) {
  const pauses: unknown[] = [];
  const timer = spyOn(globalThis, 'setTimeout').mockImplementation(((callback: () => void, ms?: number) => {
    pauses.push(ms);
    queueMicrotask(callback);
    return 0;
  }) as unknown as typeof setTimeout);
  const realFetch = globalThis.fetch;
  const fetch = mock(async () => (answers.length > 1 ? answers.shift()! : answers[0]!)());
  globalThis.fetch = fetch as unknown as typeof globalThis.fetch;
  restorers.push(() => { timer.mockRestore(); globalThis.fetch = realFetch; });
  return { fetch, pauses };
}

const refused = () => Promise.reject(new TypeError('Load failed'));

describe('engine download', () => {
  it.each([
    ['the request fails', refused],
    ['the body breaks off', brokenOff(new TypeError('Load failed'))],
    ['the body breaks off in Firefox', brokenOff(new DOMException('The operation was aborted.', 'AbortError'))],
  ] as const)(
    'is tried once more after a pause when %s', async (_, first) => {
      const { fetch, pauses } = downloads(first, engine);
      expect(await fetchWasm(ENGINE, compile)).toBeInstanceOf(WebAssembly.Module);
      expect(fetch).toHaveBeenCalledTimes(2);
      expect(pauses).toEqual([WASM_RETRY_MS]);
    });

  it('ends with the error when the second try fails too', async () => {
    const { fetch } = downloads(refused);
    await expect(fetchWasm(ENGINE, compile)).rejects.toThrow('Load failed');
    expect(fetch).toHaveBeenCalledTimes(2);
  });

  it.each([
    ['an HTTP error', ENGINE, () => new Response('', { status: 404 }), () => Promise.reject(new TypeError('HTTP status code is not ok'))],
    ['an invalid module', ENGINE, () => new Response('<html>'), compile],
    ['an aborted request', ENGINE, () => Promise.reject(new DOMException('aborted', 'AbortError')), compile],
    ['a file URL', new URL('file:///engine.wasm'), refused, compile],
  ] as const)('is not repeated for %s', async (_, url, answer, compileAnswer) => {
    const { fetch, pauses } = downloads(answer);
    await expect(fetchWasm(url, compileAnswer)).rejects.toThrow();
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(pauses).toEqual([]);
  });
});
