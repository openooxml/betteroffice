import { numberedRunKey } from '../../../scripts/office-quality/numbered-data.mjs';

export interface Env {
  ASSETS: Fetcher;
  RENDERS?: R2Bucket;
}

const HOST = 'benchmarks.betteroffice.dev';
const LEGACY_HOST = 'fidelity.betteroffice.dev';
const PREFIXES = ['renders/', 'e2e/'];
const IMMUTABLE = 'public, max-age=31536000, immutable';
const POINTER = 'public, max-age=0, must-revalidate';
const LARGE_PAGE = /^\/large\/([a-f0-9]{40})\/([1-9]\d*-[1-9]\d*)\/(docx|pptx|xlsx)\/([a-f0-9]{32})\/page_(\d{4,})\.(?:ours|ref)\.png$/;
const LARGE_HEADERS = { 'x-robots-tag': 'noindex, nofollow', 'cache-control': 'no-store' };

type LargeManifest = { commit?: string; run_url?: string; images?: Record<string, Record<string, { token: string; pages: number }>> };

function allowed(path: string): boolean {
  return (
    PREFIXES.some((prefix) => path.startsWith(prefix)) && !path.includes('..') && !path.includes('//')
  );
}

/** The old host served the page viewer at its root, so its links land on the viewer. */
function moved(url: URL): Response {
  const target = new URL(`https://${HOST}`);
  target.pathname = url.pathname === '/' ? '/compare' : url.pathname;
  target.search = url.search;
  return Response.redirect(target.toString(), 301);
}

async function stored(request: Request, env: Env, path: string, large = false): Promise<Response> {
  const headers = new Headers(large ? LARGE_HEADERS : undefined);
  if (!env.RENDERS) return new Response('Renders are not configured', { status: 503, headers });
  const object = await env.RENDERS.get(path, { onlyIf: request.headers });
  if (!object) return new Response('Not found', { status: 404, headers });
  if (large) headers.set('content-type', 'image/png');
  else {
    object.writeHttpMetadata(headers);
    headers.set('cache-control', path.endsWith('.json') ? POINTER : IMMUTABLE);
  }
  headers.set('etag', object.httpEtag);
  if (!('body' in object)) return new Response(null, { status: 304, headers });
  return new Response(request.method === 'HEAD' ? null : object.body, { headers });
}

async function largePage(request: Request, env: Env, url: URL): Promise<Response> {
  const notFound = () => new Response('Not found', { status: 404, headers: LARGE_HEADERS });
  const match = LARGE_PAGE.exec(url.pathname);
  if (!match || match[0] !== url.pathname || url.search) return notFound();
  const [, sha, run, format, token, digits] = match;
  const page = Number(digits);
  if (!Number.isSafeInteger(page) || page < 1 || String(page).padStart(4, '0') !== digits) return notFound();
  const source = new URL('/large-set-numbered.json', url);
  try {
    const response = await env.ASSETS.fetch(new Request(source.href));
    if (!response.ok) return notFound();
    const manifest = await response.json() as LargeManifest;
    if (manifest?.commit !== sha || numberedRunKey(manifest.run_url) !== run || !Object.values(manifest.images?.[format] ?? {}).some((entry) =>
      entry?.token === token && Number.isSafeInteger(entry.pages) && page <= entry.pages)) return notFound();
  } catch {
    return notFound();
  }
  return stored(request, env, url.pathname.slice(1), true);
}

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    if (request.method !== 'GET' && request.method !== 'HEAD')
      return new Response('Method not allowed', { status: 405 });
    const url = new URL(request.url);
    if (url.hostname === LEGACY_HOST) return moved(url);
    const { pathname } = url;
    if (pathname.startsWith('/large/') && pathname !== '/large/') return largePage(request, env, url);
    if (!PREFIXES.some((prefix) => pathname.startsWith(`/${prefix}`))) return env.ASSETS.fetch(request);
    let path: string;
    try {
      path = decodeURIComponent(pathname.slice(1));
    } catch {
      return new Response('Invalid path', { status: 400 });
    }
    return allowed(path) ? stored(request, env, path) : new Response('Not found', { status: 404 });
  },
};
