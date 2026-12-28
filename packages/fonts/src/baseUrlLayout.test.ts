import { afterEach, beforeEach, describe, expect, mock, test } from 'bun:test';
import { file } from 'bun';
import latin from '../../fonts-latin/assets/manifest.json';
import intl from '../../fonts-intl/assets/manifest.json';
import cjk from '../../fonts-cjk/assets/manifest.json';
import japaneseIndex from '../../fonts-cjk/assets/NotoSansJP-Regular/slices.json';
import { version as latinVersion } from '../../fonts-latin/package.json';
import { version as intlVersion } from '../../fonts-intl/package.json';
import { withinTestBudget } from '@betteroffice/shared/office-session/testing/loadBudget';
import { packRequests, readFontBytes } from './bytes';
import { createFontProvider as createCdnProvider } from './cdn';
import { decodeFontFace, type FontDecoder } from './decode';
import { fontAssetResponse, fontRuntimeWithoutPacks } from './fontAssets.test-support';
import { spyOnFontFetch } from './fontFetch.test-support';
import { FontOptionsError, fontOptionsKey, normalizeFontOptions, resetFontOptionsForTests } from './fontOptions';
import { createFontRuntime } from './fontRuntime';
import {
  BASE_LATIN_FONTS, BUNDLED_FONTS, configureFontCdn, configureFonts, createFontProvider, fontCdnConfiguration,
  isMissingFontAddon, loadBundledFontBytes, resolveBundledFamilyFace, resolveMetricCompatFace, resolveScriptFallbackFace,
  type BundledFontFace, type BundledFontSource, type FontSource,
} from './index';
import { openSlicedFace, sliceSourceOf } from './progressive-entry';

const origin = 'https://font-layout.example';
const originalFetch = globalThis.fetch;
const regular = resolveMetricCompatFace('Calibri', false, false)!;
const thai = resolveScriptFallbackFace('thai', false, false)!;
const japanese = resolveScriptFallbackFace('cjk-jp', false, false)!;
const bold = resolveMetricCompatFace('Cambria', true, false)!;
const faceCases = [
  { face: regular, pack: latin, files: ['Carlito-Regular.ttf.zst'] },
  { face: thai, pack: intl, files: ['NotoSansThai-Regular.ttf.zst'] },
  { face: japanese, pack: cjk, files: ['NotoSansJP-Regular.otf.zst'] },
  { face: bold, pack: latin, files: ['Caladea-Bold.ttf.zst', 'Caladea-Regular.ttf.zst'] },
];
const sliceFiles = ['NotoSansJP-Regular/slices.json', japaneseIndex.skeleton.file, japaneseIndex.core.file];
const decoder: FontDecoder = (bytes, options) => decodeFontFace(bytes, options.dict, options);
const runtime = { decoder, retain: false };
const withoutPacks = fontRuntimeWithoutPacks();
const withInstalledThai = createFontRuntime(async (pack) => ({
  cdn: fontCdnConfiguration(),
  urls: pack === 'intl' ? { [thai.file]: () => new URL(`https://installed-fonts.example/${thai.file}`) } : undefined,
}));

function loadFrom(provider: BundledFontSource, face: BundledFontFace) {
  return provider.resolveFamily(face.family, face.weight === 700, face.style === 'italic')!();
}

async function loadFaces(load: (face: BundledFontFace) => Promise<ArrayBuffer>) {
  for (const { face } of faceCases) expect((await load(face)).byteLength).toBe(face.byteLength);
}

async function openJapanese(provider: BundledFontSource) {
  return openSlicedFace(provider.resolveScriptFallback('cjk-jp', false, false)!.slices!);
}

function versioned(root: string, { pack, version }: { pack: string; version: string }, file: string) {
  return `${root}/${pack}/${version}/${file}`;
}

function bundled(baseUrl: string | URL) {
  return { fontSource: { bundled: { baseUrl } } };
}

function restoreGlobal(key: string | symbol) {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, key);
  return () => {
    if (descriptor) Object.defineProperty(globalThis, key, descriptor);
    else Reflect.deleteProperty(globalThis, key);
  };
}

function setLocation(href: string) {
  Object.defineProperty(globalThis, 'location', { configurable: true, value: { href } });
}

function expectFontError(action: () => void, code: FontOptionsError['code'], message: string) {
  try {
    action();
  } catch (error) {
    if (!(error instanceof FontOptionsError)) throw error;
    expect(error.code).toBe(code);
    expect(error.message).toContain(message);
    return;
  }
  throw new Error(`Expected ${code}`);
}

async function layoutAssetResponse(href: string): Promise<Response> {
  const path = new URL(href).pathname;
  const slice = path.match(/\/(NotoSansJP-Regular\/[^/]+)$/)?.[1];
  if (slice) return new Response(await file(new URL(`../../fonts-cjk/assets/${slice}`, import.meta.url)).arrayBuffer());
  return fontAssetResponse(href);
}

let requests: string[];
let requestOptions: Array<RequestInit | undefined>;
let missing: { href: string; status: number } | undefined;
let restore: Array<() => void>;
beforeEach(() => {
  requests = [];
  requestOptions = [];
  missing = undefined;
  const cooldown = Symbol.for('betteroffice.fonts.cdn.cooldown');
  restore = [
    'location', cooldown, Symbol.for('betteroffice.fonts.cdn'), Symbol.for('betteroffice.fonts.cdn.configured-here'),
  ].map(restoreGlobal);
  const fetch = spyOnFontFetch(async (input, init) => {
    const href = input instanceof Request ? input.url : String(input);
    requests.push(href);
    requestOptions.push(init);
    if (href === missing?.href) return new Response(null, { status: missing.status });
    if (href.startsWith('http://127.0.0.1:')) return originalFetch(input, init);
    return layoutAssetResponse(href);
  });
  restore.push(() => fetch.mockRestore());
  Reflect.set(globalThis, cooldown, new Map());
  configureFontCdn({ baseUrl: false });
});
afterEach(() => {
  for (const reset of restore) reset();
});

function expectPackRequests(expected: string[]) {
  expect(requests.filter((href) => !new URL(href).pathname.endsWith('.wasm')).sort()).toEqual(expected.sort());
}

describe('flat table', () => {
  test.each(['provider', 'bytes', 'cdn'] as const)('%s uses flat pack and decoder URLs', async (entry) => {
    const baseUrl = `${origin}/flat/${entry}/`;
    const provider = entry === 'cdn' ? createCdnProvider({ baseUrl }) : createFontProvider({ baseUrl });
    await loadFaces((face) => entry === 'bytes' ? loadBundledFontBytes(face, { baseUrl }) : loadFrom(provider, face));
    if (entry !== 'bytes') expect((await sliceSourceOf(await openJapanese(provider)))?.rejectRedirects).toBeUndefined();
    const files = faceCases.flatMap(({ files }) => files);
    if (entry !== 'bytes') files.push(...sliceFiles);
    expect(requests.sort()).toEqual([...files, 'decoder/fontpack.wasm'].map((file) => baseUrl + file).sort());
  });

  test('cdn cjkBaseUrl overrides the CJK face and slices', async () => {
    const cjkBaseUrl = `${origin}/flat/cjk/`;
    const provider = createCdnProvider({ cjkBaseUrl }, runtime);
    await loadFaces((face) => loadFrom(provider, face));
    await openJapanese(provider);
    expect(requests.sort()).toEqual([
      `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-latin@${latinVersion}/assets/Carlito-Regular.ttf.zst`,
      `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-latin@${latinVersion}/assets/Caladea-Bold.ttf.zst`,
      `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-latin@${latinVersion}/assets/Caladea-Regular.ttf.zst`,
      `https://cdn.jsdelivr.net/npm/@betteroffice/fonts-intl@${intlVersion}/assets/NotoSansThai-Regular.ttf.zst`,
      `${cjkBaseUrl}NotoSansJP-Regular.otf.zst`,
      ...sliceFiles.map((file) => cjkBaseUrl + file),
    ].sort());
  });

  test('configureFontCdn uses versioned fallback URLs for absent packs', async () => {
    const baseUrl = `${origin}/configured`;
    configureFontCdn({ baseUrl });
    await loadFaces((face) => withoutPacks.loadBundledFontBytes(face, undefined, runtime));
    await openJapanese(withoutPacks.createFontProvider(undefined, runtime));
    expect(requests.sort()).toEqual([
      ...faceCases.flatMap(({ pack, files }) => files.map((file) => versioned(baseUrl, pack, file))),
      ...sliceFiles.map((file) => versioned(baseUrl, cjk, file)),
    ].sort());
  });
});

describe('fontSource.bundled.baseUrl', () => {
  test('uses versioned packs and the same decoder request as a flat provider', async () => {
    const root = `${origin}/versioned/faces`;
    const provider = createFontProvider(bundled(root));
    await loadFaces((face) => loadFrom(provider, face));
    await openJapanese(provider);
    const wasm = `${root}/decoder/fontpack.wasm`;
    expect(requests).toContain(wasm);
    expect(requestOptions[requests.indexOf(wasm)]).toEqual({
      signal: expect.any(AbortSignal), credentials: 'omit', referrerPolicy: 'no-referrer',
    });
    expect(requests.sort()).toEqual([
      ...faceCases.flatMap(({ pack, files }) => files.map((file) => versioned(root, pack, file))),
      ...sliceFiles.map((file) => versioned(root, cjk, file)),
      wasm,
    ].sort());
  });

  test('uses the injected decoder for versioned CJK slices', async () => {
    const baseUrl = `${origin}/versioned/slices`;
    const decode = mock(decoder);
    configureFontCdn({ baseUrl, timeoutMs: 1 });
    const face = await openJapanese(createFontProvider(bundled(baseUrl), { ...runtime, decoder: decode }));
    expect((await sliceSourceOf(face))?.rejectRedirects).toBe(true);
    expect(decode).toHaveBeenCalledTimes(2);
    expect(requests.sort()).toEqual(sliceFiles.map((file) => versioned(baseUrl, cjk, file)).sort());
    expect(requestOptions).toEqual(sliceFiles.map(() => ({ redirect: 'error', signal: expect.any(AbortSignal) })));
  });

  test('a missing root decoder falls back to the packaged decoder', async () => {
    const root = `${origin}/versioned/missing-decoder`;
    missing = { href: `${root}/decoder/fontpack.wasm`, status: 404 };
    expect((await loadFrom(createFontProvider(bundled(root)), regular)).byteLength).toBe(regular.byteLength);
    expect(requests).toEqual([versioned(root, latin, regular.file), missing.href]);
  });

  test('keeps Base Latin on the no-options asset and decoder path', async () => {
    const root = `${origin}/versioned/base-latin`;
    const host = globalThis.process as unknown as { getBuiltinModule?: (id: string) => unknown };
    const original = host.getBuiltinModule;
    host.getBuiltinModule = (id: string) => id === 'node:zlib' ? {} : original?.call(host, id);
    try {
      const provider = createFontProvider(bundled(root));
      const defaults = createFontProvider();
      for (const face of BASE_LATIN_FONTS) {
        expect(await loadFrom(provider, face)).toEqual(await loadFrom(defaults, face));
      }
      expect(requests).toEqual([]);
    } finally {
      host.getBuiltinModule = original;
    }
  });

  test('trailing slash and URL objects preserve URLs', async () => {
    const root = `${origin}/versioned/normalize`;
    const expected = versioned(root, intl, thai.file);
    for (const baseUrl of [root, root + '/', new URL(root), new URL(root + '/')]) {
      await loadFrom(createFontProvider(bundled(baseUrl), runtime), thai);
      expectPackRequests([expected]);
      requests.length = 0;
    }
  });

  test('pins a relative root against the document URL', async () => {
    setLocation('https://app.example/office/index.html');
    const provider = createFontProvider(bundled('fonts'), runtime);
    setLocation('https://later.example/other/index.html');
    await loadFrom(provider, thai);
    await loadFrom(provider, regular);
    const root = 'https://app.example/office/fonts';
    expectPackRequests([versioned(root, intl, thai.file), versioned(root, latin, regular.file)]);
  });

  test.each(['installed', 'absent'] as const)('uses the root with %s packs and a configured CDN', async (availability) => {
    configureFontCdn({ baseUrl: 'https://fallback-fonts.example/', timeoutMs: 1 });
    const fonts = availability === 'installed' ? withInstalledThai : withoutPacks;
    const root = `${origin}/versioned/${availability}`;
    const provider = fonts.createFontProvider({ baseUrl: 'https://flat.example/', ...bundled(root) }, runtime);
    await loadFrom(provider, thai);
    expect(requests).toEqual([versioned(root, intl, thai.file)]);
    expect(requestOptions).toEqual([{ redirect: 'error', signal: expect.any(AbortSignal) }]);
  });

  test.each([false, true])('rejects a 404 without fallback (strict: %s)', async (strict) => {
    configureFontCdn({ baseUrl: 'https://fallback-fonts.example/' });
    const root = `${origin}/versioned/404/${strict}`;
    missing = { href: versioned(root, intl, thai.file), status: 404 };
    const provider = withInstalledThai.createFontProvider(bundled(root), { ...runtime, strict });
    const error = await loadFrom(provider, thai).catch((cause: unknown) => cause);
    expect(error).toBeInstanceOf(Error);
    expect(error).toMatchObject({
      code: 'MissingFontPack',
      name: 'MissingFontPack',
      message: expect.stringContaining(`intl font pack ${intl.version} file ${thai.file}. Copy`),
      cause: expect.objectContaining({ status: 404 }),
    });
    expect(isMissingFontAddon(error)).toBe(false);
    expect(requests).toEqual([missing.href]);
  });

  test('public runtime and slice properties cannot register a missing-pack callback', async () => {
    const root = `${origin}/versioned/ignored-callback`;
    missing = { href: versioned(root, intl, thai.file), status: 404 };
    const onMissingFontPack = mock(() => {});
    const runtimeWithCallback = { ...runtime, onMissingFontPack };
    const provider = createFontProvider(bundled(root), runtimeWithCallback);
    await expect(loadFrom(provider, thai)).rejects.toMatchObject({ code: 'MissingFontPack' });
    const slices = provider.resolveScriptFallback('cjk-jp', false, false)!.slices!;
    missing = { href: versioned(root, cjk, slices.ref.index), status: 404 };
    const locationWithCallback = { ...slices, onMissingFontPack };
    await expect(openSlicedFace(locationWithCallback)).rejects.toMatchObject({ code: 'MissingFontPack' });
    expect(onMissingFontPack).not.toHaveBeenCalled();
  });

  test('a 410 names the missing dictionary file', async () => {
    const root = `${origin}/versioned/missing-dictionary`;
    const dictionary = faceCases[3]!.files[1]!;
    missing = { href: versioned(root, latin, dictionary), status: 410 };
    await expect(loadFrom(createFontProvider(bundled(root), runtime), bold)).rejects.toMatchObject({
      code: 'MissingFontPack',
      message: expect.stringContaining(`latin font pack ${latin.version} file ${dictionary}. Copy`),
      cause: expect.objectContaining({ status: 410 }),
    });
  });

  test.each([[sliceFiles[0]!, 404], [japaneseIndex.skeleton.file, 410]] as const)(
    'reports a missing slice file %s (HTTP %s)', async (file, status) => {
      const root = `${origin}/versioned/missing-slice/${status}`;
      missing = { href: versioned(root, cjk, file), status };
      await expect(openJapanese(createFontProvider(bundled(root), runtime))).rejects.toMatchObject({
        name: 'MissingFontPack',
        code: 'MissingFontPack',
        message: `Missing cjk font pack ${cjk.version} file ${file}. Copy it from @betteroffice/fonts-cjk/assets to ${missing.href}.`,
        cause: expect.objectContaining({ status }),
      });
    },
  );

  test('recognizes a 404 from an error with a different constructor', async () => {
    const cause = Object.assign(new Error('Missing asset'), { status: 404 });
    spyOnFontFetch(async () => { throw cause; });
    const provider = createFontProvider(bundled(`${origin}/versioned/foreign-404`), runtime);
    await expect(loadFrom(provider, thai)).rejects.toMatchObject({ code: 'MissingFontPack', cause });
  });

  test.each(['face', 'slice'] as const)('an absent %s under a file root preserves ENOENT as the cause', async (asset) => {
    const root = new URL('./missing-font-pack-root/', import.meta.url);
    const provider = createFontProvider(bundled(root), runtime);
    const pending = asset === 'face' ? loadFrom(provider, regular) : openJapanese(provider);
    await expect(pending).rejects.toMatchObject({
      code: 'MissingFontPack',
      message: expect.stringContaining(asset === 'face' ? regular.file : sliceFiles[0]!),
      cause: expect.objectContaining({ code: 'ENOENT' }),
    });
    expect(requests).toEqual([]);
  });

  test('versioned providers share one request per face and dictionary file', async () => {
    const root = `${origin}/versioned/shared`;
    const options = bundled(root);
    const [first, second] = await Promise.all([
      loadFrom(createFontProvider(options, runtime), bold),
      loadFrom(createFontProvider(options, runtime), bold),
    ]);
    expect(first).toEqual(second);
    expect(requests.sort()).toEqual(faceCases[3]!.files.map((file) => versioned(root, latin, file)).sort());
  });

  test('checks every bundled face through the family resolver without fetching', () => {
    const provider = createFontProvider(bundled(origin));
    const loaders = new Set();
    for (const face of BUNDLED_FONTS) {
      const family = face.family === 'Selawik' ? face.metricCompatWith! : face.family;
      const bold = face.weight === 700;
      const italic = face.style === 'italic';
      expect(resolveBundledFamilyFace(family, bold, italic)?.file).toBe(face.file);
      const loader = provider.resolveFamily(family, bold, italic);
      expect(loader).toBeFunction();
      loaders.add(loader);
    }
    expect(loaders.size).toBe(new Set(BUNDLED_FONTS.map(({ file }) => file)).size);
    expect(requests).toEqual([]);
  });
});

describe('bundled provider options', () => {
  test('bundled sources without a root behave as no options and ignore configured defaults', async () => {
    configureFonts({ fontSource: { bundled: { baseUrl: 'https://default.example/' } }, fontLoading: 'preload' });
    try {
      const base = BASE_LATIN_FONTS[0]!;
      const expected = await loadFrom(createFontProvider(), base);
      for (const fontSource of ['bundled', { bundled: {} }, { bundled: { packs: ['cjk', 'latin', 'intl'] } }] satisfies FontSource[]) {
        const provider = createFontProvider({ fontSource, baseUrl: 'https://flat.example/' });
        expect(provider.faceUnavailableUntil).toBeFunction();
        expect(await loadFrom(provider, base)).toEqual(expected);
      }
      expect(requests).toEqual([]);
    } finally {
      resetFontOptionsForTests();
    }
  });

  test.each([
    'google', 'backstop', createFontProvider(), { bundled: { packs: ['latin'] } }, { bundled: { packs: [] } },
  ] satisfies FontSource[])('rejects unsupported source %p', (fontSource) => {
    expectFontError(() => createFontProvider({ fontSource }), 'UnsupportedSource', 'full bundled source with all three packs');
  });

  test('uses the normalizer errors for lean and malformed sources', () => {
    expectFontError(() => createFontProvider({ fontSource: { bundled: { profile: 'lean' } } }),
      'UnsupportedProfile', 'fontSource.bundled.profile');
    const invalid = [
      [null, 'fontSource'], ['bogus', 'fontSource'], [{ bundled: null }, 'fontSource.bundled'],
      [{ bundled: { baseUrl: 1 } }, 'fontSource.bundled.baseUrl'],
      [{ bundled: { packs: ['latin', 'latin'] } }, 'fontSource.bundled.packs[1]'],
    ] as const;
    for (const [fontSource, field] of invalid) {
      const options = { fontSource: fontSource as unknown as FontSource };
      expectFontError(() => createFontProvider(options), 'InvalidFontOptions', field);
    }
  });

  test.each([origin + '/fonts?version=1', new URL(origin + '/fonts#pack')])('rejects a root with a query or hash: %s', (root) => {
    expectFontError(() => createFontProvider(bundled(root)), 'InvalidFontOptions', 'query or hash');
  });

  test('rejects a relative root without a document location', () => {
    Reflect.deleteProperty(globalThis, 'location');
    expectFontError(() => createFontProvider(bundled('fonts')), 'InvalidFontOptions', 'fontSource.bundled.baseUrl');
  });

  test('an undefined fontSource leaves the flat baseUrl in place', async () => {
    const baseUrl = `${origin}/flat/undefined-source/`;
    await loadFrom(createFontProvider({ baseUrl, fontSource: undefined }, runtime), thai);
    expectPackRequests([baseUrl + thai.file]);
  });

  test('keeps the existing key for a bundled baseUrl', () => {
    const environment = normalizeFontOptions({ options: bundled('/fonts') });
    expect(fontOptionsKey({ environment })).toBe('[["bundled",["latin","intl","cjk"],"full","/fonts"],"on-demand",[],[]]');
  });
});

describe('pack redirects', () => {
  const outline = japaneseIndex.chunks[0]!;
  test.each([regular.file, sliceFiles[0]!, japaneseIndex.skeleton.file, outline.file])('only the flat form follows redirects for %s', async (redirected) => {
    const main: typeof import('./index') = await import(new URL('../dist/index.js', import.meta.url).href);
    const progressive: typeof import('./progressive-entry') = await import(new URL('../dist/progressive.js', import.meta.url).href);
    const destinations: string[] = [];
    let redirects = 0;
    const target = Bun.serve({
      hostname: '127.0.0.1', port: 0,
      fetch(request) {
        destinations.push(new URL(request.url).pathname);
        return layoutAssetResponse(request.url);
      },
    });
    const root = Bun.serve({
      hostname: '127.0.0.1', port: 0,
      fetch(request) {
        if (!new URL(request.url).pathname.endsWith(`/${redirected}`)) return layoutAssetResponse(request.url);
        redirects++;
        return Response.redirect(new URL(redirected, target.url).href, 302);
      },
    });
    try {
      const load = async (provider: BundledFontSource) => {
        if (redirected === regular.file) return loadFrom(provider, regular);
        const face = await progressive.openSlicedFace(provider.resolveScriptFallback('cjk-jp', false, false)!.slices!);
        if (redirected !== outline.file) return;
        for (let glyph = 0; glyph < 0x10000; glyph++) {
          if (face.chunksOfGlyphs([glyph]).includes(outline.id)) return face.ensureGlyphs([glyph]);
        }
        throw new Error(`No glyph in ${outline.file}`);
      };
      await expect(load(main.createFontProvider(bundled(root.url), runtime))).rejects.toThrow();
      expect(redirects).toBe(1);
      expect(destinations).toEqual([]);
      await load(main.createFontProvider({ baseUrl: root.url }, runtime));
      expect(destinations).toEqual([`/${redirected}`]);
    } finally {
      root.stop(true);
      target.stop(true);
    }
  });

  test.each([undefined, 5_000])('a marked request snapshots the URL at entry (timeout: %s)', async (timeoutMs) => {
    const href = versioned(`${origin}/versioned/mutable-url`, intl, thai.file);
    const url = new URL(href);
    packRequests.set(url, { pack: intl.pack, version: intl.version });
    const pending = readFontBytes(thai.file, url, timeoutMs);
    url.search = '?changed';
    await pending;
    expect(requests).toEqual([href]);
    expect(requestOptions[0]?.redirect).toBe('error');
  });

  test('flat and versioned callers at the same href use separate in-flight requests', async () => {
    const root = `${origin}/versioned/in-flight`;
    const href = versioned(root, latin, regular.file);
    const started = Promise.withResolvers<void>();
    const reply = Promise.withResolvers<void>();
    const fetch = spyOnFontFetch(async (url, init) => {
      expect(String(url)).toBe(href);
      if (init?.redirect === 'error') throw new TypeError('redirect blocked');
      expect(init).toEqual({ signal: expect.any(AbortSignal) });
      started.resolve();
      await reply.promise;
      return layoutAssetResponse(href);
    });
    const flat = loadFrom(createFontProvider({ baseUrl: `${root}/latin/${latin.version}` }, runtime), regular);
    try {
      await withinTestBudget(started.promise, 'flat font request');
      const strict = loadFrom(createFontProvider(bundled(root), runtime), regular);
      await expect(withinTestBudget(strict, 'versioned font rejection')).rejects.toThrow('redirect blocked');
      expect(fetch).toHaveBeenCalledTimes(2);
      reply.resolve();
      expect((await flat).byteLength).toBe(regular.byteLength);
    } finally {
      reply.resolve();
      await Promise.allSettled([flat]);
    }
  });
});
