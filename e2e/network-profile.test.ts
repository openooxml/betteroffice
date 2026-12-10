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
  transferSize: 900,
  encodedBodySize: 1200,
  decodedBodySize: 4000,
});

describe('profileResources', () => {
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
    expect(profile.duplicateRequests).toEqual([{ url, count: 2 }]);
    expect(deliveryViolations(profile)).toContain('duplicate request: /assets/reactstack.mjs ×2');

    const allowed = profileResources([compressed(url), compressed(url)], {
      allowDuplicates: /reactstack/,
    });
    expect(allowed.duplicateRequests).toEqual([]);
  });

  test('reports one shared runtime reached through two URLs', () => {
    const profile = profileResources([
      compressed('http://127.0.0.1:4186/assets/reactstack.mjs'),
      compressed('http://127.0.0.1:4186/node_modules/.vite/deps/reactstack.mjs'),
      // an unrelated basename collision must not be reported
      compressed('http://127.0.0.1:4186/assets/index-abc.mjs'),
      compressed('http://127.0.0.1:4186/node_modules/.vite/deps/index-def.mjs'),
    ]);
    expect(profile.sharedModules).toEqual([
      {
        name: 'reactstack.mjs',
        urls: [
          'http://127.0.0.1:4186/assets/reactstack.mjs',
          'http://127.0.0.1:4186/node_modules/.vite/deps/reactstack.mjs',
        ],
      },
    ]);
  });

  test('flags a large text asset that crossed the wire identity, not a small one', () => {
    const big = identity('http://127.0.0.1:4186/assets/bo-frame.js', 35_735);
    const profile = profileResources([big, small('http://127.0.0.1:4186/assets/tiny.js')]);
    expect(profile.identityAssets.map((asset) => asset.url)).toEqual([big.name]);
    expect(deliveryViolations(profile)[0]).toStartWith('served uncompressed: /assets/bo-frame.js');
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
  test('summarises requests, categories and the heaviest files', () => {
    const line = describeProfile(
      profileResources([
        compressed('http://127.0.0.1:4186/assets/index-abc.mjs'),
        {
          name: 'http://127.0.0.1:4186/assets/docx_edit_bg.wasm',
          initiatorType: 'fetch',
          transferSize: 6_800_000,
          encodedBodySize: 6_800_000,
          decodedBodySize: 23_000_000,
        },
      ])
    );
    expect(line).toContain('2 requests');
    expect(line).toContain('wasm 6.48 MB');
    expect(line).toContain('docx_edit_bg.wasm 6.48 MB');
  });
});
