import { acquire } from './asset-cache';
import type { BundledFontFace } from './manifest';

export class HttpFontError extends Error {
  constructor(file: string, readonly status: number) {
    super(`Failed to fetch bundled font ${file}: HTTP ${status}`);
  }
}

const packRequestsKey = Symbol.for('betteroffice.fonts.pack-requests');
export const packRequests = (globalThis as {
  [packRequestsKey]?: WeakMap<URL, { pack: string; version: string }>;
})[packRequestsKey] ??= new WeakMap();

export function fontRequestKey(url: URL, rejectRedirects = packRequests.has(url)): string {
  return rejectRedirects ? `redirect:error|${url.href}` : url.href;
}

interface NodeFsLike {
  readFileSync(path: string): Uint8Array;
}
interface NodeUrlLike {
  fileURLToPath(url: string): string;
}

function builtinModule<T>(name: string): T | undefined {
  const proc = (
    globalThis as { process?: { getBuiltinModule?: (id: string) => unknown } }
  ).process;
  if (typeof proc?.getBuiltinModule !== 'function') return undefined;
  try {
    return proc.getBuiltinModule(name) as T;
  } catch {
    return undefined;
  }
}

const OLD_NODE =
  'Reading bundled fonts from installed packages needs Node.js 20.16+ or 22.3+ (process.getBuiltinModule); upgrade Node.js or pass a font baseUrl.';
let warnedOldNode = false;

/** Node fetch cannot read file: package assets, so server imports use built-in I/O. */
function readFileAsset(url: URL, rejectRedirects: boolean): ArrayBuffer | undefined {
  if (url.protocol !== 'file:') return undefined;
  const runtime = globalThis as {
    process?: { versions?: { node?: string }; getBuiltinModule?: unknown };
    Deno?: unknown;
  };
  if (runtime.process?.versions?.node !== undefined && runtime.Deno === undefined
    && typeof runtime.process.getBuiltinModule !== 'function') {
    if (!warnedOldNode) {
      warnedOldNode = true;
      console.warn(`[@betteroffice/fonts] ${OLD_NODE}`);
    }
    throw new Error(OLD_NODE);
  }
  const fs = builtinModule<NodeFsLike>('node:fs');
  const nodeUrl = builtinModule<NodeUrlLike>('node:url');
  if (!fs || !nodeUrl) return undefined;
  try {
    // `.href` and not the URL object: fileURLToPath brand-checks its argument.
    const bytes = fs.readFileSync(nodeUrl.fileURLToPath(url.href));
    return bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer;
  } catch (error) {
    if (rejectRedirects && (error as { code?: string } | null)?.code === 'ENOENT') throw error;
    return undefined;
  }
}

function validateByteLength(
  face: BundledFontFace,
  bytes: ArrayBuffer,
): ArrayBuffer {
  if (bytes.byteLength !== face.byteLength) {
    throw new Error(
      `Bundled font ${face.file} has ${bytes.byteLength} bytes; expected ${face.byteLength}`,
    );
  }
  return bytes;
}

const sharedFetchTimeout = Symbol.for('betteroffice.fonts.shared-fetch-timeout');

export async function readFontBytes(
  file: string,
  url: URL,
  timeoutMs?: number,
): Promise<ArrayBuffer> {
  const href = url.href;
  const rejectRedirects = packRequests.has(url);
  const onDisk = readFileAsset(url, rejectRedirects);
  if (onDisk) return onDisk;
  if (url.protocol !== 'https:' && url.protocol !== 'http:') {
    return fetchFontBytes(file, url, rejectRedirects, timeoutMs === undefined ? undefined : AbortSignal.timeout(timeoutMs));
  }
  const lease = acquire(`bytes|${fontRequestKey(url, rejectRedirects)}|${timeoutMs ?? ''}`);
  try {
    if (timeoutMs === undefined) return await lease.read(() => fetchFontBytes(file, new URL(href), rejectRedirects));
    const deadline = performance.now() + timeoutMs;
    let remaining = timeoutMs;
    for (;;) {
      let startedFetch = false;
      try {
        return await lease.read(async () => {
          startedFetch = true;
          const signal = AbortSignal.timeout(remaining);
          try {
            return await fetchFontBytes(file, new URL(href), rejectRedirects, signal);
          } catch (error) {
            if (signal.aborted && error === signal.reason) throw { [sharedFetchTimeout]: error };
            throw error;
          }
        });
      } catch (error) {
        if (typeof error !== 'object' || error === null || !(sharedFetchTimeout in error)) throw error;
        remaining = deadline - performance.now();
        if (startedFetch || remaining <= 0) throw error[sharedFetchTimeout];
      }
    }
  } finally {
    lease.release();
  }
}

async function fetchFontBytes(file: string, url: URL, rejectRedirects: boolean, signal?: AbortSignal): Promise<ArrayBuffer> {
  const redirect = rejectRedirects ? { redirect: 'error' as const } : undefined;
  const response = await fetch(
    url,
    signal === undefined
      ? redirect
      : {
          signal,
          credentials: 'omit',
          referrerPolicy: 'no-referrer',
          ...redirect,
        },
  );
  if (!response.ok) {
    throw new HttpFontError(file, response.status);
  }
  return response.arrayBuffer();
}

const bytesCache = new Map<string, Promise<ArrayBuffer>>();

export function loadFontBytes(
  face: BundledFontFace,
  url: URL,
  timeoutMs?: number,
): Promise<ArrayBuffer> {
  const key = `${fontRequestKey(url)}|${face.byteLength}|${timeoutMs ?? ''}`;
  const cached = bytesCache.get(key);
  if (cached) return cached;
  const promise = (async () => {
    return validateByteLength(face, await readFontBytes(face.file, url, timeoutMs));
  })();
  promise.catch(() => {
    if (bytesCache.get(key) === promise) bytesCache.delete(key);
  });
  bytesCache.set(key, promise);
  return promise;
}
