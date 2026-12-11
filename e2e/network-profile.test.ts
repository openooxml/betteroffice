import { describe, expect, test } from 'bun:test';

import {
  describeProfile,
  deliveryViolations,
  profileResources,
  type ResourceEntry,
} from './network-profile';

/** A compressed module: 676 kB decoded, 112 kB on the wire. */
const compressed = (url: string, decoded = 676_000): ResourceEntry => ({
  name: url,
  initiatorType: 'script',
  transferSize: Math.round(decoded * 0.17),
  encodedBodySize: Math.round(decoded * 0.17),
  decodedBodySize: decoded,
});

/** The same bytes served identity: transfer and decoded size agree. */
const identity = (url: string, decoded = 676_000): ResourceEntry => ({
  name: url,
  initiatorType: 'script',
  transferSize: decoded + 320,
  encodedBodySize: decoded,
  decodedBodySize: decoded,
});

const small = (url: string): ResourceEntry => ({
  name: url,
  initiatorType: 'fetch',
  transferSize: 1500,
  encodedBodySize: 1200,
  decodedBodySize: 4000,
});

describe('profileResources', () => {
  test('returns a zero profile for empty input', () => {
    expect(profileResources([])).toEqual({
      requests: 0,
      transferBytes: 0,
      cachedRequests: 0,
      cachedBytes: 0,
      revalidatedRequests: 0,
      revalidatedBytes: 0,
      opaqueRequests: 0,
      unknownRequests: 0,
      truncated: false,
      workersIncomplete: false,
      byCategory: {},
      largest: [],
      duplicateRequests: [],
      identityAssets: [],
      sharedModules: [],
    });
  });

  test('sums wire bytes and splits them by category', () => {
    const profile = profileResources([
      compressed('http://127.0.0.1:4186/assets/index-abc.mjs'),
      {
        name: 'http://127.0.0.1:4186/assets/docx_edit_bg.wasm',
        initiatorType: 'fetch',
        transferSize: 6_800_000,
        encodedBodySize: 6_800_000,
        decodedBodySize: 23_000_000,
      },
      {
        name: 'http://127.0.0.1:4186/fonts/Carlito-Regular.ttf',
        initiatorType: 'css',
        transferSize: 200_000,
        encodedBodySize: 200_000,
        decodedBodySize: 1_200_000,
      },
      { name: 'http://127.0.0.1:4186/api/health', initiatorType: 'fetch', transferSize: 120, encodedBodySize: 90, decodedBodySize: 90 },
    ]);

    expect(profile.requests).toBe(4);
    expect(profile.transferBytes).toBe(6_800_000 + 200_000 + 120 + Math.round(676_000 * 0.17));
    expect(profile.byCategory.wasm).toBe(6_800_000);
    expect(profile.byCategory.fonts).toBe(200_000);
    expect(profile.byCategory.js).toBe(Math.round(676_000 * 0.17));
    expect(profile.byCategory.api).toBe(120);
    expect(profile.largest[0]!.url).toContain('docx_edit_bg.wasm');
  });

  test('reports a URL fetched twice, and honours the duplicate allowlist', () => {
    const url = 'http://127.0.0.1:4186/assets/reactstack.mjs';
    const profile = profileResources([compressed(url), compressed(url)]);
    expect(profile.duplicateRequests).toEqual([{ context: 'page', url, count: 2 }]);
    expect(deliveryViolations(profile)).toContain('duplicate request: /assets/reactstack.mjs ×2 (page)');

    const allowed = profileResources([compressed(url), compressed(url)], {
      allowDuplicates: /reactstack/,
    });
    expect(allowed.duplicateRequests).toEqual([]);
  });

  test('counts cached requests and encoded bytes without delivery violations', () => {
    const cached = { ...identity('http://127.0.0.1:4186/assets/bo-frame.js', 36_000), transferSize: 0 };
    const cachedCompressed = {
      ...compressed('http://127.0.0.1:4186/assets/index-abc.mjs', 50_000),
      transferSize: 0,
    };
    const profile = profileResources([cached, cached, cachedCompressed]);

    expect(profile.transferBytes).toBe(0);
    expect(profile.cachedRequests).toBe(3);
    expect(profile.cachedBytes).toBe(36_000 * 2 + 8_500);
    expect(profile.opaqueRequests).toBe(0);
    expect(deliveryViolations(profile)).toEqual([]);
  });

  test('counts cross-origin zero sizes as opaque and same-origin zero sizes as unknown', () => {
    const pageOrigin = 'http://127.0.0.1:4186';
    const opaque = {
      name: 'https://example.com/assets/remote.js',
      initiatorType: 'script',
      transferSize: 0,
      encodedBodySize: 0,
      decodedBodySize: 0,
    };
    const profile = profileResources(
      [opaque, opaque, { ...opaque, name: `${pageOrigin}/assets/local.js` }],
      { pageOrigin }
    );

    expect(profile.opaqueRequests).toBe(2);
    expect(profile.unknownRequests).toBe(1);
    expect(profile.cachedRequests).toBe(0);
    expect(profile.cachedBytes).toBe(0);
    expect(profile.duplicateRequests).toEqual([]);
  });

  test('ignores fragments and preserves queries for duplicate transfers', () => {
    const url = 'http://127.0.0.1:4186/assets/config.json';
    const profile = profileResources([
      small(`${url}?v=1#first`),
      small(`${url}?v=1#second`),
      small(`${url}?v=2`),
    ]);

    expect(profile.duplicateRequests).toEqual([{ context: 'page', url: `${url}?v=1`, count: 2 }]);
  });

  test('excludes blob and data URLs from duplicate, opaque and unknown counts', () => {
    const blob = small('blob:http://127.0.0.1:4186/asset');
    const data = small('data:text/plain,asset');
    const profile = profileResources([
      blob,
      blob,
      data,
      data,
      { name: blob.name, initiatorType: 'fetch' },
      { name: data.name, initiatorType: 'fetch' },
    ]);

    expect(profile.duplicateRequests).toEqual([]);
    expect(profile.opaqueRequests).toBe(0);
    expect(profile.unknownRequests).toBe(0);
  });

  test('treats missing, non-finite and negative sizes as zero', () => {
    const name = 'http://127.0.0.1:4186/assets/bo-frame.js';
    const profile = profileResources([
      { name, initiatorType: 'script' },
      {
        name,
        initiatorType: 'script',
        transferSize: NaN,
        encodedBodySize: Infinity,
        decodedBodySize: -Infinity,
      },
      { name, initiatorType: 'script', transferSize: -1, encodedBodySize: -2, decodedBodySize: -3 },
      small(name),
    ]);

    expect(profile.transferBytes).toBe(1500);
    expect(profile.byCategory.js).toBe(1500);
    expect(profile.largest).toEqual([{ url: name, transferBytes: 1500 }]);
    expect(profile.unknownRequests).toBe(3);
    expect(profile.opaqueRequests).toBe(0);
    expect(profile.cachedRequests).toBe(0);
    expect(deliveryViolations(profile)).toEqual([]);
  });

  test('matches each duplicate against a global allowlist without changing lastIndex', () => {
    const first = small('http://127.0.0.1:4186/api/first');
    const second = small('http://127.0.0.1:4186/api/second');
    const allowDuplicates = /^\/api\//g;
    allowDuplicates.lastIndex = 5;

    const profile = profileResources([first, first, second, second], { allowDuplicates });
    expect(profile.duplicateRequests).toEqual([]);
    expect(allowDuplicates.lastIndex).toBe(5);
  });

  test('reports a shared runtime with the default matcher or a frozen matcher', () => {
    const entries = [
      compressed('http://127.0.0.1:4186/assets/reactstack.mjs'),
      compressed('http://127.0.0.1:4186/node_modules/.vite/deps/reactstack.mjs'),
      compressed('http://127.0.0.1:4186/assets/index-abc.mjs'),
      compressed('http://127.0.0.1:4186/node_modules/.vite/deps/index-abc.mjs'),
    ];
    const { sharedModules } = profileResources(entries);
    expect(sharedModules).toEqual([
      {
        context: 'page',
        name: 'reactstack.mjs',
        urls: [
          'http://127.0.0.1:4186/assets/reactstack.mjs',
          'http://127.0.0.1:4186/node_modules/.vite/deps/reactstack.mjs',
        ],
      },
    ]);
    const sharedRuntime = Object.freeze(/^reactstack\.mjs$/gy);
    expect(profileResources(entries, { sharedRuntime }).sharedModules).toEqual(sharedModules);
  });

  test('checks duplicate transfers and shared runtimes within each context', () => {
    const resource = small('http://127.0.0.1:4186/assets/config.json');
    const pageRuntime = compressed('http://127.0.0.1:4186/assets/reactstack.mjs');
    const workerRuntime = compressed('http://127.0.0.1:4186/worker/reactstack.mjs');
    const profile = profileResources([
      { ...resource, context: 'page' },
      { ...pageRuntime, context: 'page' },
      { ...resource, context: 'worker 1' },
      { ...workerRuntime, context: 'worker 1' },
    ]);

    expect(profile.requests).toBe(4);
    expect(profile.transferBytes).toBe(2 * (1500 + Math.round(676_000 * 0.17)));
    expect(deliveryViolations(profile)).toEqual([]);
  });

  test('uses the encoded body size to flag large uncompressed text assets', () => {
    const big = identity('http://127.0.0.1:4186/assets/bo-frame.js', 35_735);
    const profile = profileResources([
      big,
      { ...big, name: 'http://127.0.0.1:4186/assets/compressed.js', encodedBodySize: 30_000 },
      { ...big, name: 'http://127.0.0.1:4186/assets/empty.js', encodedBodySize: 0 },
      identity('http://127.0.0.1:4186/assets/tiny.js', 4_000),
    ]);
    expect(profile.identityAssets.map((asset) => asset.url)).toEqual([big.name]);
    expect(deliveryViolations(profile)[0]).toStartWith('served uncompressed: /assets/bo-frame.js');
  });

  test('counts a body-less revalidation as reuse, not as a duplicate transfer', () => {
    const revalidated: ResourceEntry = {
      name: 'http://127.0.0.1:4186/assets/index-abc.mjs',
      initiatorType: 'script',
      transferSize: 300,
      encodedBodySize: 115_000,
      decodedBodySize: 676_000,
    };
    const profile = profileResources([revalidated, revalidated]);
    expect(profile.revalidatedRequests).toBe(2);
    expect(profile.revalidatedBytes).toBe(230_000);
    expect(profile.cachedRequests).toBe(0);
    expect(profile.transferBytes).toBe(600);
    expect(profile.duplicateRequests).toEqual([]);

    const identity304 = { ...revalidated, encodedBodySize: 40_000, decodedBodySize: 40_000 };
    expect(profileResources([identity304]).identityAssets).toEqual([]);
  });

  test('reports duplicate transfers and shared runtimes inside one worker', () => {
    const resource = { ...small('http://127.0.0.1:4186/assets/config.json'), context: 'worker 1' };
    const profile = profileResources([
      resource,
      resource,
      { ...compressed('http://127.0.0.1:4186/assets/yjs.mjs'), context: 'worker 1' },
      { ...compressed('http://127.0.0.1:4186/deps/yjs.mjs'), context: 'worker 1' },
    ]);
    expect(profile.duplicateRequests).toEqual([
      { context: 'worker 1', url: 'http://127.0.0.1:4186/assets/config.json', count: 2 },
    ]);
    expect(profile.sharedModules.map(({ context, name }) => ({ context, name }))).toEqual([
      { context: 'worker 1', name: 'yjs.mjs' },
    ]);
    expect(deliveryViolations(profile)).toHaveLength(2);
  });

  test('keeps a sticky allowlist anchored at the start of each path', () => {
    const config = small('http://127.0.0.1:4186/api/config');
    const profile = profileResources([config, config], { allowDuplicates: /config/y });
    expect(profile.duplicateRequests).toEqual([
      { context: 'page', url: 'http://127.0.0.1:4186/api/config', count: 2 },
    ]);
  });

  test('reports a truncated profile as a delivery violation', () => {
    const profile = profileResources([], { truncated: true });
    expect(profile.truncated).toBe(true);
    expect(deliveryViolations(profile)).toContain('resource timing buffer filled; profile truncated');
  });

  test('reports a profile with incomplete worker timings as a delivery violation', () => {
    const profile = profileResources([], { workersIncomplete: true });
    expect(profile.workersIncomplete).toBe(true);
    expect(deliveryViolations(profile)).toContain(
      'a worker timeline could not be read; profile incomplete'
    );
  });

  test('a clean open has no violations', () => {
    const profile = profileResources([
      compressed('http://127.0.0.1:4186/assets/index-abc.mjs'),
      compressed('http://127.0.0.1:4186/assets/reactstack.mjs'),
      {
        name: 'http://127.0.0.1:4186/assets/docx_edit_bg.wasm',
        initiatorType: 'fetch',
        transferSize: 6_800_000,
        encodedBodySize: 6_800_000,
        decodedBodySize: 23_000_000,
      },
    ]);
    expect(deliveryViolations(profile)).toEqual([]);
  });
});

describe('describeProfile', () => {
  test('summarises requests, categories, cache hits, opaque entries and the heaviest files', () => {
    const cached = { ...compressed('http://127.0.0.1:4186/assets/index-abc.mjs'), transferSize: 0 };
    const line = describeProfile(
      profileResources(
        [
          cached,
          cached,
          { name: 'https://example.com/remote.js', initiatorType: 'script' },
          {
            name: 'http://127.0.0.1:4186/assets/docx_edit_bg.wasm',
            initiatorType: 'fetch',
            transferSize: 6_800_000,
            encodedBodySize: 6_800_000,
            decodedBodySize: 23_000_000,
          },
        ],
        { pageOrigin: 'http://127.0.0.1:4186' }
      )
    );
    expect(line).toContain('4 requests');
    expect(line).toContain('wasm 6.48 MB');
    expect(line).toContain('2 cache hits');
    expect(line).toContain('0 revalidated');
    expect(line).toContain('1 opaque');
    expect(line).toContain('docx_edit_bg.wasm 6.48 MB');
  });
});
