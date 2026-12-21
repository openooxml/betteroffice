import { expect, test } from 'bun:test';
import { numberedFixture } from './fixtures/numbered';
import worker, { type Env } from './worker';
import * as entry from './worker';

const HOST = 'benchmarks.betteroffice.dev';

const sha = 'a'.repeat(40);
const page = `renders/${sha}/alpha/page_0001.png`;

function object(body: string | null) {
  return {
    httpEtag: '"etag"',
    writeHttpMetadata: (headers: Headers) => headers.set('content-type', 'image/png'),
    ...(body === null ? {} : { body }),
  };
}

function environment(store: Record<string, unknown> = { [page]: object('png') }): Env {
  return {
    ASSETS: { fetch: async () => new Response('asset', { status: 200 }) },
    RENDERS: { get: async (key: string) => store[key] ?? null },
  } as unknown as Env;
}

const get = (path: string, env = environment(), init?: RequestInit, host = HOST) =>
  worker.fetch(new Request(`https://${host}${path}`, init), env);

test('a malformed escape is a client error, not a crash', async () => {
  const response = await get('/renders/%ZZ');
  expect(response.status).toBe(400);
  expect(await response.text()).toBe('Invalid path');
  expect((await get('/renders/%E0%A4%A')).status).toBe(400);
});

test('traversal and unknown keys are refused without reaching the bucket', async () => {
  let reads = 0;
  const env = {
    ASSETS: { fetch: async () => new Response('asset') },
    RENDERS: {
      get: async () => {
        reads += 1;
        return null;
      },
    },
  } as unknown as Env;
  // The URL parser resolves %2e%2e away; only an encoded slash survives to reach the guard.
  expect((await get('/renders/alpha/%2e%2e%2fsecret', env)).status).toBe(404);
  expect((await get('/renders/%2F%2Fsecret', env)).status).toBe(404);
  expect((await get('/renders//secret', env)).status).toBe(404);
  expect(reads).toBe(0);
  expect((await get(`/renders/${sha}/alpha/page_0009.png`, env)).status).toBe(404);
  expect(reads).toBe(1);
});

test('only safe methods are served', async () => {
  expect((await get('/renders/latest.json', environment(), { method: 'POST' })).status).toBe(405);
  expect((await get('/', environment(), { method: 'DELETE' })).status).toBe(405);
});

test('anything outside the prefix is handed to the assets binding', async () => {
  expect(await (await get('/')).text()).toBe('asset');
  expect(await (await get('/large')).text()).toBe('asset');
  expect(await (await get('/large/')).text()).toBe('asset');
  expect(await (await get('/app.js')).text()).toBe('asset');
  expect(await (await get('/rendersneak')).text()).toBe('asset');
  expect(await (await get('/renders/%2e%2e/secret')).text()).toBe('asset');
});

test('pages are immutable and pointers revalidate', async () => {
  const image = await get(`/${page}`);
  expect(image.status).toBe(200);
  expect(image.headers.get('cache-control')).toBe('public, max-age=31536000, immutable');
  expect(image.headers.get('etag')).toBe('"etag"');
  expect(image.headers.get('content-type')).toBe('image/png');

  const pointer = await get('/renders/latest.json', environment({ 'renders/latest.json': object('{}') }));
  expect(pointer.headers.get('cache-control')).toBe('public, max-age=0, must-revalidate');
});

test('a conditional hit returns 304 and an unbound bucket reports unconfigured', async () => {
  const notModified = await get(`/${page}`, environment({ [page]: object(null) }));
  expect(notModified.status).toBe(304);
  expect(notModified.headers.get('etag')).toBe('"etag"');

  const unbound = { ASSETS: { fetch: async () => new Response('asset') } } as unknown as Env;
  expect((await get(`/${page}`, unbound)).status).toBe(503);
});

test('the old host redirects permanently and keeps viewer links on the viewer', async () => {
  const root = await get('/?report=/r.json', environment(), undefined, 'fidelity.betteroffice.dev');
  expect(root.status).toBe(301);
  expect(root.headers.get('location')).toBe(`https://${HOST}/compare?report=/r.json`);
  const pointer = await get('/renders/latest.json', environment(), undefined, 'fidelity.betteroffice.dev');
  expect(pointer.headers.get('location')).toBe(`https://${HOST}/renders/latest.json`);
  for (const path of ['/large/', `/large/${sha}/123-2/docx/${'b'.repeat(32)}/page_0001.ours.png`]) {
    const response = await get(path, environment(), undefined, 'fidelity.betteroffice.dev');
    expect(response.status).toBe(301);
    expect(response.headers.get('location')).toBe(`https://${HOST}${path}`);
  }
});

test('the redirect never leaves the new host', async () => {
  for (const path of ['//evil.example/x', '/\\evil.example/x', '//evil.example'])
    expect(
      new URL((await get(path, environment(), undefined, 'fidelity.betteroffice.dev')).headers.get('location')!).host
    ).toBe(HOST);
});

test('end-to-end timings share the bucket guards', async () => {
  const key = `e2e/${sha}/docx.json`;
  const response = await get(`/${key}`, environment({ [key]: object('{}') }));
  expect(response.status).toBe(200);
  expect(response.headers.get('cache-control')).toBe('public, max-age=0, must-revalidate');
  expect((await get('/e2e//docx.json')).status).toBe(404);
  expect(await (await get('/e2enope')).text()).toBe('asset');
});

test('large image requests are gated by the deployed manifest before contacting storage', async () => {
  const token = 'b'.repeat(32);
  const withdrawn = 'c'.repeat(32);
  const current = `large/${sha}/123-2/docx/${token}/page_0001.ours.png`;
  const reference = current.replace('.ours.', '.ref.');
  const previous = current.replace('/123-2/', '/123-1/');
  const otherRun = current.replace('/123-2/', '/124-2/');
  const refused = [
    previous,
    otherRun,
    current.replace('/123-2/', '/'),
    current.replace(sha, 'd'.repeat(40)),
    current.replace(token, withdrawn),
    current.replace('0001', '0002'),
    current.replace('docx', 'pptx'),
    current.replace('.ours.', '.diff.'),
    current.replace('0001', '00001'),
    `large/${sha}/123-2/docx/${token}/`,
    `${current}?list-type=2`,
  ];
  const formats = Object.fromEntries(Object.entries(numberedFixture.formats).map(([format, columns]) => {
    const { similarity, pages, reference_pages, timing_ms, status } = columns;
    return [format, { similarity, pages, reference_pages, timing_ms, status }];
  }));
  const published = { schema: 1, commit: sha, run_url: 'https://github.com/openooxml/betteroffice/actions/runs/123/attempts/2',
    formats, images: { docx: { 3: { token, pages: 1 } } } };
  let manifest: unknown = published;
  const reads: string[] = [];
  const store = Object.fromEntries([...refused, current, reference].map((key) => [key, object('png')]));
  const env = {
    ASSETS: { fetch: async (request: Request) =>
      new URL(request.url).pathname === '/large-set-numbered.json' ? Response.json(manifest) : new Response('asset') },
    RENDERS: { get: async (key: string) => { reads.push(key); return store[key] ?? null; } },
  } as unknown as Env;
  for (const key of refused) {
    const response = await get(`/${key}`, env);
    expect(response.status).toBe(404);
    expect(response.headers.get('x-robots-tag')).toBe('noindex, nofollow');
  }
  expect(reads).toEqual([]);
  for (const key of [current, reference]) {
    const response = await get(`/${key}`, env);
    expect(await response.text()).toBe('png');
    expect(response.headers.get('content-type')).toBe('image/png');
    expect(response.headers.get('cache-control')).toBe('no-store');
    expect(response.headers.get('x-robots-tag')).toBe('noindex, nofollow');
  }
  expect(reads).toEqual([current, reference]);
  expect(await (await get(`/${current}`, env, { method: 'HEAD' })).text()).toBe('');
  manifest = { ...published, schema: 2, formats: numberedFixture.formats, run_url: published.run_url.replace('/attempts/2', '/attempts/1') };
  expect((await get(`/${current}`, env)).status).toBe(404);
  expect((await get(`/${previous}`, env)).status).toBe(200);
  for (const run_url of [undefined, published.run_url.replace('/attempts/2', ''), `${published.run_url}?x=1`]) {
    manifest = { ...published, run_url };
    expect((await get(`/${current}`, env)).status).toBe(404);
  }
  for (const schema of [2, 3]) {
    manifest = { ...published, schema };
    expect((await get(`/${current}`, env)).status).toBe(404);
  }
  expect(reads).toEqual([current, reference, current, previous]);
});

test('the entry module exports only its handler, which workerd requires', () => {
  expect(Object.keys(entry)).toEqual(['default']);
});

test('the worker runs before assets, or the old host would serve pages instead of redirecting', async () => {
  const config = JSON.parse(await Bun.file(new URL('../wrangler.jsonc', import.meta.url)).text());
  const hosts = config.routes.map((route: { pattern: string }) => route.pattern);
  expect(hosts).toEqual([HOST, 'fidelity.betteroffice.dev']);
  expect(config.assets.run_worker_first).toBe(true);
});
