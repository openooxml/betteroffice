import { expect, mock, spyOn, test } from 'bun:test';
import { createFontProvider, resolveLastResortFace } from '@betteroffice/fonts';
import * as fonts from '@betteroffice/fonts';
import type { SliceLocation } from '@betteroffice/fonts/progressive';
import { configureDefaultFonts, resolveDefaultFontProvider } from './defaultFontProvider';
import { TextMeasureFontRegistry } from './fontRegistry';
import { fontAssetResponse, fontRuntimeWithoutPacks, withBrowserFontGlobals } from '../../../../fonts/src/fontAssets.test-support';
import { spyOnFontFetch } from '../../../../fonts/src/fontFetch.test-support';
import { getFontCdnConfiguration, setFontCdnConfiguration } from '../../../../../shared/office-session/fontCdn';

test("an unknown family asks the provider for Word's last-resort face", async () => {
  const offices: unknown[] = [];
  const registry = new TextMeasureFontRegistry(
    { registerFont: () => 3 },
    {
      bundled: {
        resolve: () => undefined,
        resolveLastResort: (_family, _bold, _italic, office) => {
          offices.push(office);
          return async () => new ArrayBuffer(16);
        },
      },
    }
  );
  expect(await registry.getFontIdChain('Lato', false, false)).toEqual([3]);
  expect(offices).toEqual(['word']);
});

test('DOCX layout uses Base Latin when neither the primary nor the last resort pack is installed', async () => {
  const previous = getFontCdnConfiguration();
  setFontCdnConfiguration(undefined);
  const fetch = spyOnFontFetch(fontAssetResponse);
  const registerFont = mock((_bytes: Uint8Array) => 1);
  const provider = fontRuntimeWithoutPacks().createFontProvider();
  try {
    const registry = new TextMeasureFontRegistry({ registerFont }, { bundled: provider });
    expect(await registry.getFontIdChain('Calibri', false, false)).toEqual([1]);
    expect(registerFont).toHaveBeenCalledWith(new Uint8Array(await provider.resolveBaseLatin!(false, false)!()));
  } finally {
    fetch.mockRestore();
    setFontCdnConfiguration(previous);
  }
});

test('DOCX warns once about the missing Latin pack with the CDN disabled', async () => {
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const runtime = fontRuntimeWithoutPacks(new URL('https://docx-cdn-disabled-base.example/'));
  const create = spyOn(fonts, 'createFontProvider').mockImplementation(runtime.createFontProvider);
  const fetch = spyOnFontFetch(fontAssetResponse);
  try {
    fonts.configureFontCdn({ baseUrl: false });
    const provider = await resolveDefaultFontProvider({});
    const registry = new TextMeasureFontRegistry({ registerFont: () => 1 }, { bundled: provider });
    expect(await registry.getFontIdChain('Calibri', false, false)).toEqual([1]);
    expect(await registry.getFontIdChain('Calibri', false, false)).toEqual([1]);
    expect(fetch.mock.calls.some(([url]) => String(url).includes('cdn.jsdelivr.net'))).toBe(false);
    expect(warn.mock.calls).toEqual([[
      '[fontRegistry] bundled face for "Calibri" failed to load or register; falling back: ' +
      'Bundled font Carlito-Regular.ttf.zst needs @betteroffice/fonts-latin - install @betteroffice/fonts-latin',
    ]]);
  } finally {
    fetch.mockRestore();
    create.mockRestore();
    warn.mockRestore();
    restore();
    setFontCdnConfiguration(previous);
  }
});

test('DOCX substitutes after a slice index 404 and fetches slices again only after cooldown', async () => {
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const now = Date.now();
  const clock = spyOn(Date, 'now').mockReturnValue(now);
  const requests: string[] = [];
  let failed = true;
  const fetch = spyOnFontFetch((input) => {
    const url = String(input);
    if (url.includes('cdn.jsdelivr.net')) {
      requests.push(url);
      if (failed) return Promise.resolve(new Response(null, { status: 404 }));
    }
    return fontAssetResponse(input);
  });
  const installed: number[] = [];
  try {
    setFontCdnConfiguration(undefined);
    const provider = fontRuntimeWithoutPacks().createFontProvider(undefined, { retain: false });
    const load = provider.resolveScriptFallback('cjk-jp', false, false)!;
    const { openSlicedFace } = await import('@betteroffice/fonts/progressive');
    const registry = new TextMeasureFontRegistry({ registerFont: (bytes) => installed.push(bytes.byteLength) }, {
      bundled: provider,
      progressive: (slices) => openSlicedFace(slices as SliceLocation),
    });
    const index = (await load.slices!.url(load.slices!.ref.index)).href;
    expect(await registry.getScriptFallbackIds(['cjk-jp'])).toEqual([]);
    expect(requests).toEqual([index]);
    failed = false;
    clock.mockReturnValue(now + 59_999);
    expect(await registry.getScriptFallbackIds(['cjk-jp'])).toEqual([]);
    expect(installed).toEqual([]);
    expect(requests).toEqual([index]);
    clock.mockReturnValue(now + 60_000);
    expect(await registry.getScriptFallbackIds(['cjk-jp'])).toEqual([1]);
    expect(registry.isProgressive(1)).toBe(true);
    expect(requests.map((url) => url.slice(url.lastIndexOf('/') + 1)).sort()).toEqual([
      'core.zst', 'skeleton.zst', 'slices.json', 'slices.json',
    ]);
  } finally {
    fetch.mockRestore();
    warn.mockRestore();
    clock.mockRestore();
    restore();
    setFontCdnConfiguration(previous);
  }
}, 30_000);

test('DOCX with configured fonts substitutes locally after its first implicit CDN failure', async () => {
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const runtime = fontRuntimeWithoutPacks();
  const requests: string[] = [];
  const fetch = spyOnFontFetch(async (input) => {
    const url = String(input);
    if (url.includes('cdn.jsdelivr.net')) {
      requests.push(url);
      throw new TypeError('Offline');
    }
    return fontAssetResponse(input);
  });
  try {
    setFontCdnConfiguration(undefined);
    configureDefaultFonts({ fonts: runtime });
    const provider = await resolveDefaultFontProvider({});
    const { openSlicedFace } = await import('@betteroffice/fonts/progressive');
    const registry = new TextMeasureFontRegistry({ registerFont: () => 1 }, {
      bundled: provider,
      progressive: (slices) => openSlicedFace(slices as SliceLocation),
    });
    expect(await registry.getFontIdChain('MS Gothic', false, false)).toEqual([1]);
    expect(requests).toEqual([expect.stringMatching(/\/fonts-cjk@.+\/slices\.json$/)]);
  } finally {
    configureDefaultFonts({});
    fetch.mockRestore();
    restore();
    setFontCdnConfiguration(previous);
  }
});

test.each(['script fallback', 'last resort'] as const)('DOCX warns once per CDN cooldown for a failed %s', async (kind) => {
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const runtime = fontRuntimeWithoutPacks(new URL('https://docx-base.example/'));
  const create = spyOn(fonts, 'createFontProvider').mockImplementation(runtime.createFontProvider);
  const fetch = spyOnFontFetch((input) => String(input).includes('cdn.jsdelivr.net')
    ? Promise.resolve(new Response(null, { status: 404 })) : fontAssetResponse(input));
  try {
    configureDefaultFonts({});
    setFontCdnConfiguration(undefined);
    const provider = await resolveDefaultFontProvider({});
    const strict = runtime.createFontProvider(undefined, { strict: true });
    const registry = new TextMeasureFontRegistry({ registerFont: () => 1 }, { bundled: kind === 'script fallback' ? provider : {
      resolve: () => undefined,
      resolveLastResort: () => strict.resolveScriptFallback('arabic', false, false),
      resolveBaseLatin: () => async () => new ArrayBuffer(16),
    } });
    for (let attempt = 0; attempt < 2; attempt++) {
      if (kind === 'script fallback') expect(await registry.getScriptFallbackIds(['arabic'])).toEqual([]);
      else expect(await registry.getFontIdChain('Unknown', false, false)).toEqual([1]);
    }
    expect(warn.mock.calls.map(([message]) => message)).toEqual([expect.stringContaining('cdn.jsdelivr.net')]);
  } finally {
    configureDefaultFonts({});
    fetch.mockRestore();
    create.mockRestore();
    warn.mockRestore();
    restore();
    setFontCdnConfiguration(previous);
  }
});

test.each(['disabled', 'unavailable'] as const)('DOCX leaves an absent script family to browser fallback when the CDN is %s', async (cdn) => {
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const dispatch = globalThis.dispatchEvent;
  const diagnostic = mock((_event: Event) => true);
  globalThis.dispatchEvent = diagnostic;
  const runtime = fontRuntimeWithoutPacks(new URL('https://docx-base.example/'));
  const create = spyOn(fonts, 'createFontProvider').mockImplementation(runtime.createFontProvider);
  const requests: string[] = [];
  const fetch = spyOnFontFetch((input) => {
    const url = String(input);
    if (!url.endsWith('.wasm')) requests.push(url);
    return url.includes('cdn.jsdelivr.net') ? Promise.resolve(new Response(null, { status: 404 })) : fontAssetResponse(input);
  });
  const registerFont = mock(() => 1);
  const family = 'MS Gothic';
  try {
    configureDefaultFonts({});
    setFontCdnConfiguration(cdn === 'disabled' ? { baseUrl: false, timeoutMs: 30_000 } : undefined);
    const provider = await resolveDefaultFontProvider({});
    const registry = new TextMeasureFontRegistry({ registerFont }, { bundled: provider });
    const ids = await registry.getFontIdChain(family, false, false);
    expect(requests).toEqual(cdn === 'disabled' ? [] : [expect.stringContaining('/fonts-cjk@')]);
    expect(diagnostic).toHaveBeenCalledTimes(cdn === 'disabled' ? 0 : 1);
    expect(ids).toEqual([]);
    expect(registerFont).not.toHaveBeenCalled();
  } finally {
    configureDefaultFonts({});
    fetch.mockRestore();
    create.mockRestore();
    warn.mockRestore();
    globalThis.dispatchEvent = dispatch;
    restore();
    setFontCdnConfiguration(previous);
  }
});

test('shared loaders register fresh buffers once across families and script fallbacks', async () => {
  let loads = 0;
  let registrations = 0;
  const load = async () => { loads++; return new ArrayBuffer(16); };
  const views: Array<[number, string]> = [];
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: () => ++registrations,
      registerSubstituteFont: (id, family) => {
        views.push([id, family]);
        return family === 'First' ? 101 : 102;
      },
    },
    {
      bundled: {
        resolve: () => load,
        resolveLastResort: () => load,
        resolveGlyphFallback: () => load,
        resolveScriptFallback: () => load,
      },
    }
  );
  expect(await Promise.all([
    registry.getFontIdChain('First', false, false),
    registry.getFontIdChain('Second', false, false),
    registry.getScriptFallbackIds(['arabic']),
  ])).toEqual([[101], [102], [1]]);
  expect(views).toContainEqual([1, 'First']);
  expect(views).toContainEqual([1, 'Second']);
  expect(loads).toBe(1);
  expect(registrations).toBe(1);
});

test('shared loader registrations retry sink failures and reset with the engine', async () => {
  let loads = 0;
  let registrations = 0;
  const load = async () => { loads++; return new ArrayBuffer(16); };
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: () => {
        registrations++;
        if (registrations === 1) throw new Error('registration unavailable');
        return registrations;
      },
    },
    { bundled: { resolve: () => load } }
  );
  expect(await registry.getFontIdChain('First', false, false)).toEqual([]);
  expect(await registry.getFontIdChain('First', false, false)).toEqual([2]);
  expect(await registry.getFontIdChain('Second', false, false)).toEqual([2]);
  registry.clear();
  expect(await registry.getFontIdChain('First', false, false)).toEqual([3]);
  expect(loads).toBe(3);
  expect(registrations).toBe(3);
});

for (const family of ['Segoe UI Light', 'Segoe UI Semilight', 'Segoe UI', 'Segoe UI Semibold']) {
  for (const bold of [false, true]) {
    test(`${family} ${bold} italic measures and draws the true italic last resort, not Selawik`, async () => {
      const provider = createFontProvider();
      expect(provider.resolve(family, bold, true)).toBeUndefined();
      const registered: Uint8Array[] = [];
      const registry = new TextMeasureFontRegistry(
        { registerFont: bytes => { registered.push(bytes); return registered.length; } },
        { bundled: provider }
      );
      expect(await registry.getFontIdChain(family, bold, true)).toEqual([1]);
      expect(registered).toEqual([new Uint8Array(await provider.resolveLastResort(family, bold, true, 'word')())]);
      expect(resolveLastResortFace(family, bold, true, 'word').style).toBe('italic');
    });
    for (const failPrimary of [false, true]) {
      test(`${family} ${bold} upright uses ${failPrimary ? 'Liberation measurement views' : 'Selawik with its own Segoe UI measurement view'}`, async () => {
        const provider = createFontProvider();
        const primary = provider.resolve(family, bold, false)!;
        const registered: Uint8Array[] = [];
        const substitutes: Array<[number, string]> = [];
        const registry = new TextMeasureFontRegistry(
          {
            registerFont: bytes => { registered.push(bytes); return registered.length; },
            registerSubstituteFont: (id, requested) => {
              substitutes.push([id, requested]);
              return id + 100;
            },
          },
          {
            bundled: {
              ...provider,
              resolve: () => failPrimary ? async () => { throw new Error('primary unavailable'); } : primary,
            },
          }
        );
        const chain = await registry.getFontIdChain(family, bold, false);
        const lastResort = new Uint8Array(await provider.resolveLastResort(family, bold, false, 'word')());
        if (failPrimary) {
          expect(chain).toEqual([101]);
          expect(registered[0]).toEqual(lastResort);
          expect(substitutes).toContainEqual([1, family]);
        } else {
          expect(chain).toEqual([101, 102]);
          expect(registered[0]).toEqual(new Uint8Array(await primary()));
          expect(registered[1]).toEqual(lastResort);
          expect(substitutes).toContainEqual([1, primary.measureAs ?? family]);
          expect(substitutes).toContainEqual([2, family]);
        }
      });
    }
  }
}

for (const failPrimary of [false, true]) {
  test(`Arial ${failPrimary ? 'falls back to another base face' : 'loads only its own base face'}`, async () => {
    const provider = createFontProvider();
    const registered: Uint8Array[] = [];
    const registry = new TextMeasureFontRegistry(
      { registerFont: bytes => { registered.push(bytes); return registered.length; } },
      {
        bundled: {
          ...provider,
          resolve: (family, bold, italic) => failPrimary
            ? async () => { throw new Error('primary unavailable'); }
            : provider.resolve(family, bold, italic),
        },
      }
    );
    const chain = await registry.getFontIdChain('Arial', false, false);
    const primary = new Uint8Array(await provider.resolve('Arial', false, false)!());
    const alternate = new Uint8Array(await provider.resolveLastResort('Arial', false, false, 'word')());
    expect(alternate).not.toEqual(primary);
    expect(chain).toEqual([1]);
    expect(registered).toEqual([failPrimary ? alternate : primary]);
  });
}

test('Lucida Bright keeps its substitute measurement view', async () => {
  const provider = createFontProvider();
  const substitutes: Array<[number, string]> = [];
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: () => 1,
      registerSubstituteFont: (id, family) => { substitutes.push([id, family]); return 2; },
    },
    { bundled: provider }
  );
  expect(await registry.getFontIdChain('Lucida Bright', false, false)).toEqual([2]);
  expect(substitutes).toEqual([[1, 'Lucida Bright']]);
});

test('Japanese requested names keep distinct measurement views of the bundled face', async () => {
  const provider = createFontProvider();
  const registered: Uint8Array[] = [];
  const substitutes: Array<[number, string]> = [];
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: bytes => { registered.push(bytes); return registered.length; },
      registerSubstituteFont: (id, family) => {
        substitutes.push([id, family]);
        return substitutes.length + 100;
      },
    },
    { bundled: { resolve: provider.resolve } }
  );
  const bytes = new Uint8Array(await provider.resolve('MS Gothic', false, false)!());
  for (const family of [
    'MS Mincho', 'ＭＳ 明朝', 'MS Gothic', 'ＭＳ ゴシック',
    'MS PMincho', 'ＭＳ Ｐ明朝', 'MS PGothic', 'ＭＳ Ｐゴシック', 'MS UI Gothic',
  ]) {
    expect(provider.resolve(family, false, false)).toBeDefined();
    const chain = await registry.getFontIdChain(family, false, false);
    expect(chain).toEqual([substitutes.length + 100]);
    expect(substitutes.at(-1)?.[1]).toBe(family);
    expect(registered[substitutes.at(-1)![0] - 1]).toEqual(bytes);
    expect(await registry.getFontIdChain(family, false, false)).toEqual(chain);
  }
  expect(substitutes).toHaveLength(9);
});

test('a rejected primary still measures with real last-resort bytes', async () => {
  const wasm = await import('../wasm');
  await wasm.preloadLayoutWasm();
  const provider = createFontProvider();
  const registered: Uint8Array[] = [];
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: bytes => { registered.push(bytes); return wasm.registerMeasureFont(bytes); },
      registerSubstituteFont: wasm.registerSubstituteMeasureFont,
    },
    {
      bundled: {
        ...provider,
        resolve: () => async () => { throw new Error('primary unavailable'); },
      },
    }
  );
  try {
    const chain = await registry.getFontIdChain('Segoe UI Light', false, false);
    expect(chain.length).toBeGreaterThan(0);
    expect(registered).toEqual([new Uint8Array(await provider.resolveLastResort('Segoe UI Light', false, false, 'word')())]);
    const measured = JSON.parse(wasm.measureParagraphJson(JSON.stringify({
      block: { kind: 'paragraph', runs: [{ kind: 'text', text: 'Real font metrics' }] },
      maxWidth: 200,
      fontChains: { 'segoe ui light|0|0': chain },
      defaults: { fontSize: 12, fontFamily: 'Segoe UI Light' },
      authoritativeShaping: true,
    })));
    expect(measured.kind).toBe('paragraph');
    expect(measured.lines).toHaveLength(1);
    expect(measured.totalHeight).toBeGreaterThan(0);
  } finally {
    wasm.clearMeasureFonts();
  }
});

for (const family of ['Segoe UI Light', 'Segoe UI Semilight', 'Segoe UI']) {
  test(`${family} uses Word line metrics and Segoe UI advances with the real engine`, async () => {
    const wasm = await import('../wasm');
    await wasm.preloadLayoutWasm();
    const provider = createFontProvider();
    const registry = new TextMeasureFontRegistry(
      {
        registerFont: wasm.registerMeasureFont,
        registerSubstituteFont: wasm.registerSubstituteMeasureFont,
      },
      { bundled: provider }
    );
    try {
      const chain = await registry.getFontIdChain(family, false, false);
      const raw = wasm.registerMeasureFont(new Uint8Array(await provider.resolve(family, false, false)!()));
      const measure = (ids: number[]) => JSON.parse(wasm.measureParagraphJson(JSON.stringify({
        block: { kind: 'paragraph', runs: [{ kind: 'text', text: 'Real font metrics' }] },
        maxWidth: 200,
        fontChains: { [`${family.toLowerCase()}|0|0`]: ids },
        defaults: { fontSize: 12, fontFamily: family },
        authoritativeShaping: true,
      })));
      const measured = measure(chain);
      const unscaled = measure([raw]);
      expect(measured.kind).toBe('paragraph');
      expect(measured.lines).toHaveLength(1);
      expect(unscaled.lines).toHaveLength(1);
      expect(measured.lines[0].ascent).toBeCloseTo(2210 / 2048 * 16, 5);
      expect(measured.lines[0].descent).toBeCloseTo(514 / 2048 * 16, 5);
      expect(measured.lines[0].lineHeight).toBeCloseTo((2210 + 514) / 2048 * 16, 5);
      expect(unscaled.lines[0].width).toBeGreaterThan(0);
      const ratio = measured.lines[0].width / unscaled.lines[0].width;
      if (family === 'Segoe UI Semilight') expect(Math.abs(ratio - 1)).toBeLessThan(0.002);
      else expect(ratio).toBeCloseTo(1.0, 5);
    } finally {
      wasm.clearMeasureFonts();
    }
  });
}

test('Selawik Word chains retain Liberation Sans coverage and CJK without missing glyphs', async () => {
  const provider = createFontProvider();
  const registered: Uint8Array[] = [];
  const offices: unknown[] = [];
  const registry = new TextMeasureFontRegistry(
    { registerFont: bytes => { registered.push(bytes); return registered.length; } },
    {
      bundled: {
        ...provider,
        resolveGlyphFallback: (family, bold, italic, office) => {
          offices.push(office);
          return provider.resolveGlyphFallback!(family, bold, italic, office);
        },
      },
    }
  );
  const familyIds = await registry.getFontIdChain('Segoe UI', false, false);
  expect(familyIds).toEqual([1, 2]);
  expect(offices).toEqual(['word']);
  expect(registered[0]).toEqual(new Uint8Array(await provider.resolve('Segoe UI', false, false)!()));
  expect(registered[1]).toEqual(new Uint8Array(await provider.resolve('Arial', false, false)!()));
  const chain = [...familyIds, ...await registry.getScriptFallbackIds(['cjk-sc'])];
  expect(chain).toEqual([1, 2, 3]);
  for (const character of 'Latin ἀ Ӂ 中') {
    expect(chain.some(id => covers(registered[id - 1], character))).toBe(true);
  }
  expect(covers(registered[0], 'L')).toBe(true);
  for (const character of ['ἀ', 'Ӂ']) {
    expect(covers(registered[0], character)).toBe(false);
    expect(covers(registered[1], character)).toBe(true);
  }
  expect(covers(registered[2], '中')).toBe(true);
});

function covers(bytes: Uint8Array, character: string): boolean {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const code = character.codePointAt(0)!;
  for (let table = 12; table < 12 + view.getUint16(4) * 16; table += 16) {
    if (view.getUint32(table) !== 0x636d6170) continue;
    const cmap = view.getUint32(table + 8);
    for (let record = cmap + 4; record < cmap + 4 + view.getUint16(cmap + 2) * 8; record += 8) {
      const platform = view.getUint16(record);
      const encoding = view.getUint16(record + 2);
      if (platform !== 0 && !(platform === 3 && (encoding === 1 || encoding === 10))) continue;
      const subtable = cmap + view.getUint32(record + 4);
      const format = view.getUint16(subtable);
      if (format === 12) {
        const groups = view.getUint32(subtable + 12);
        for (let group = subtable + 16; group < subtable + 16 + groups * 12; group += 12) {
          const start = view.getUint32(group);
          if (code >= start && code <= view.getUint32(group + 4) &&
              view.getUint32(group + 8) + code - start !== 0) return true;
        }
      } else if (format === 4 && code <= 0xffff) {
        const segments = view.getUint16(subtable + 6) / 2;
        const ends = subtable + 14;
        const starts = ends + segments * 2 + 2;
        const deltas = starts + segments * 2;
        const offsets = deltas + segments * 2;
        for (let segment = 0; segment < segments; segment++) {
          const start = view.getUint16(starts + segment * 2);
          if (code < start || code > view.getUint16(ends + segment * 2)) continue;
          const delta = view.getInt16(deltas + segment * 2);
          const address = offsets + segment * 2;
          const offset = view.getUint16(address);
          const glyph = offset ? view.getUint16(address + offset + (code - start) * 2) : code;
          if ((!offset || glyph !== 0) && ((glyph + delta) & 0xffff) !== 0) return true;
        }
      }
    }
  }
  return false;
}

test('progressive registration registers a sliced script face from its skeleton and core, or whole when it cannot open', async () => {
  const whole = new ArrayBuffer(32);
  const sliced = new ArrayBuffer(24);
  const face = {
    revision: 1, bytes: () => sliced.slice(0), ensureGlyphs: async () => 1, prefetch() {},
    onUpdate: () => () => {}, complete: () => false,
  };
  const run = async (progressive: boolean, open: () => Promise<typeof face>) => {
    const lengths: number[] = [];
    const loader = Object.assign(async () => whole, { slices: {} as SliceLocation });
    const registry = new TextMeasureFontRegistry(
      { registerFont: (bytes) => lengths.push(bytes.byteLength) },
      { progressive: progressive ? open : undefined, bundled: { resolve: () => undefined, resolveScriptFallback: () => loader } },
    );
    const ids = await registry.getScriptFallbackIds(['cjk-jp', 'cjk-jp']);
    return { ids, lengths, faces: registry.progressiveFaces(), registry };
  };

  const opened = await run(true, async () => face);
  expect(opened.lengths).toEqual([24]);
  expect([...opened.faces]).toEqual([[opened.ids[0]!, face]]);
  opened.registry.clear();
  expect(opened.registry.progressiveFaces().size).toBe(0);

  const off = await run(false, async () => face);
  expect(off.lengths).toEqual([32]);
  expect(off.faces.size).toBe(0);

  const warn = console.warn;
  const warnings: string[] = [];
  console.warn = (message: string) => warnings.push(message);
  try {
    const failed = await run(true, async () => { throw new Error('index unavailable'); });
    expect(failed.lengths).toEqual([32]);
    expect(failed.faces.size).toBe(0);
    expect(warnings.join('\n')).toContain('loading it whole: index unavailable');
  } finally {
    console.warn = warn;
  }
});

test('a family mapped to a sliced face registers it progressively once, shared with its script fallback', async () => {
  const sliced = new ArrayBuffer(24);
  const face = {
    revision: 1, bytes: () => sliced.slice(0), ensureGlyphs: async () => 1, prefetch() {},
    onUpdate: () => () => {}, complete: () => false,
  };
  const lengths: number[] = [];
  const views: string[] = [];
  const loader = Object.assign(async () => new ArrayBuffer(32), { measureAs: 'MS Gothic', slices: {} as SliceLocation });
  const registry = new TextMeasureFontRegistry(
    {
      registerFont: (bytes) => lengths.push(bytes.byteLength),
      registerSubstituteFont: (id, family) => { views.push(family); return 100 + id; },
    },
    { progressive: async () => face, bundled: { resolve: () => loader, resolveScriptFallback: () => loader } },
  );
  const chain = await registry.getFontIdChain('MS Gothic', false, false);
  const [script] = await registry.getScriptFallbackIds(['cjk-jp']);
  expect(lengths).toEqual([24]);
  expect([...registry.progressiveFaces().keys()]).toEqual([script!]);
  expect(chain[0]).toBe(100 + script!);
  expect(views).toEqual(['MS Gothic']);
});

test('preloading reuses the document’s sliced script slot even with fresh loader wrappers', async () => {
  const slices = {} as SliceLocation;
  const registerFont = mock((_bytes: Uint8Array) => 7);
  const open = mock(async () => ({ bytes: () => new ArrayBuffer(24) }));
  const registry = new TextMeasureFontRegistry({ registerFont }, {
    progressive: open,
    bundled: { resolve: () => undefined,
      resolveScriptFallback: () => Object.assign(async () => new ArrayBuffer(32), { slices }) },
  });
  expect(await registry.getScriptFallbackIds(['cjk-kr'], 'Calibri')).toEqual([7]);
  expect(await registry.getSlicedScriptFallbackIds(['cjk-kr'])).toEqual([7]);
  expect(await registry.getSlicedScriptFallbackIds(['cjk-kr'])).toEqual([7]);
  expect(registerFont).toHaveBeenCalledTimes(1);
  expect(open).toHaveBeenCalledTimes(1);
});

test.each([false, true])('slice-only requests stay independent of whole-face fallback (whole first: %s)', async (wholeFirst) => {
  const opening = Promise.withResolvers<{ bytes(): ArrayBuffer }>();
  const started = Promise.withResolvers<void>();
  const loader = Object.assign(mock(async () => new ArrayBuffer(32)), { slices: {} as SliceLocation });
  const registry = new TextMeasureFontRegistry({ registerFont: bytes => bytes.byteLength }, {
    progressive: () => { started.resolve(); return opening.promise; },
    bundled: { resolve: () => undefined, resolveScriptFallback: () => loader },
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const sliced = () => registry.getSlicedScriptFallbackIds(['cjk-kr']);
  const whole = () => registry.getScriptFallbackIds(['cjk-kr']);
  try {
    if (wholeFirst) {
      const pending = whole();
      await started.promise;
      opening.reject(new Error('index unavailable'));
      expect(await pending).toEqual([32]);
      expect(await sliced()).toEqual([]);
    } else {
      const pending = sliced();
      await started.promise;
      const fallback = whole();
      opening.reject(new Error('index unavailable'));
      expect(await pending).toEqual([]);
      expect(await fallback).toEqual([32]);
    }
    expect(loader).toHaveBeenCalledTimes(1);
  } finally { warn.mockRestore(); }
});

test('script fallbacks resolve and cache per requested family', async () => {
  const families: Array<string | undefined> = [];
  const naskh = async () => new ArrayBuffer(8);
  const sans = async () => new ArrayBuffer(16);
  const registry = new TextMeasureFontRegistry(
    { registerFont: (bytes) => bytes.byteLength },
    {
      bundled: {
        resolve: () => undefined,
        resolveScriptFallback: (_script, _bold, _italic, family) => {
          families.push(family);
          return family?.trim().toLowerCase() === 'simplified arabic' ? naskh : sans;
        },
      },
    }
  );
  expect(await registry.getScriptFallbackIds(['arabic'], 'Simplified Arabic')).toEqual([8]);
  expect(await registry.getScriptFallbackIds(['arabic'], 'Arial')).toEqual([16]);
  expect(registry.getCachedScriptFallbackIds(['arabic'], false, ' simplified ARABIC ')).toEqual([8]);
  expect(registry.getCachedScriptFallbackIds(['arabic'], false, 'Arial')).toEqual([16]);
  expect(families).toEqual(['Simplified Arabic', 'Arial']);
});

for (const [label, getProvider] of [
  ['createFontProvider', async () => createFontProvider()],
  ['resolveDefaultFontProvider', async () => {
    configureDefaultFonts({});
    return (await resolveDefaultFontProvider({}))!;
  }],
] as const) {
  for (const bold of [false, true]) {
    test(`Noto Sans SC (bold=${bold}, italic=true) keeps its upright face ahead of the last resort under ${label}`, async () => {
      const provider = await getProvider();
      const expectedPrimary = new Uint8Array(await provider.resolveFamily!('Noto Sans SC', false, false)!());
      const expectedLastResort = new Uint8Array(await provider.resolveLastResort!('Noto Sans SC', bold, true, 'word')!());
      const registered: Uint8Array[] = [];
      const registry = new TextMeasureFontRegistry(
        { registerFont: (bytes) => { registered.push(bytes); return registered.length; } },
        { bundled: provider }
      );
      expect(await registry.getFontIdChain('Noto Sans SC', bold, true)).toEqual([1, 2]);
      expect(registered[0]).toEqual(expectedPrimary);
      expect(registered[1]).toEqual(expectedLastResort);
    });
  }

  for (const family of ['Segoe UI', 'Selawik']) {
    for (const bold of [false, true]) {
      test(`${family} (bold=${bold}, italic=true) keeps the true italic last resort under ${label}`, async () => {
        const provider = await getProvider();
        const expectedLastResort = new Uint8Array(await provider.resolveLastResort!(family, bold, true, 'word')!());
        const registered: Uint8Array[] = [];
        const registry = new TextMeasureFontRegistry(
          { registerFont: (bytes) => { registered.push(bytes); return registered.length; } },
          { bundled: provider }
        );
        expect(await registry.getFontIdChain(family, bold, true)).toEqual([1]);
        expect(registered).toEqual([expectedLastResort]);
        expect(resolveLastResortFace(family, bold, true, 'word').style).toBe('italic');
      });
    }
  }
}
