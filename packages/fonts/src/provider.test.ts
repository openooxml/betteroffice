import { expect, mock, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { withinTestBudget } from '../../../shared/office-session/testing/loadBudget';
import { createFontProvider as createCdnFontProvider } from './cdn';
import { spyOnFontFetch } from './fontFetch.test-support';
import {
  BASE_LATIN_FONTS, createFontProvider, registerBundledFontFace,
  BUNDLED_FONTS, drawsNamedFamily, resolveBundledFamilyFace, resolveGlyphFallbackFace, resolveLastResortFace,
  resolveLightVariantFace, resolveMetricCompatFace, resolveScriptFallbackFace,
  type BundledFontFace, type FontDecoder,
} from './index';
import { packFor } from './packed';
import { fontProvider, type BundledFontSource } from './provider';

const syntheticFont = Uint8Array.of(0, 1, 0, 0, 42);

async function readSyntheticFont<T>(
  face: BundledFontFace,
  baseUrl: string,
  load: (decoder: FontDecoder, caller: number) => Promise<T>,
) {
  const entry = packFor(face).faces.find(({ file }) => file === face.file)!;
  const originalEntry = { ...entry };
  const originalSize = face.byteLength;
  const encoded = Uint8Array.of(7);
  const url = new URL(face.file, baseUrl).href;
  const started = Promise.withResolvers<void>();
  const reply = Promise.withResolvers<void>();
  const fetch = spyOnFontFetch(async () => {
    started.resolve();
    await reply.promise;
    return new Response(encoded);
  });
  const inputs: (ArrayBuffer | Uint8Array)[] = [];
  const decoded = new Set<ArrayBuffer>();
  let loads: Promise<T>[] = [];
  try {
    Object.assign(entry, {
      dict: null, encodedLength: encoded.byteLength, byteLength: syntheticFont.byteLength,
      sha256: createHash('sha256').update(syntheticFont).digest('hex'),
    });
    face.byteLength = syntheticFont.byteLength;
    loads = Array.from({ length: 3 }, async (_, caller) => load(async (bytes) => {
      inputs.push(bytes);
      expect(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)).toEqual(encoded);
      const font = syntheticFont.slice().buffer;
      decoded.add(font);
      return { font, payload: encoded.slice().buffer };
    }, caller));
    const readers = Promise.all(loads);
    await withinTestBudget(Promise.race([started.promise, readers.then(() => {
      throw new Error('The loaders finished before requesting the font');
    })]), 'the concurrent synthetic font request');
    reply.resolve();
    const results = await readers;
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(String(fetch.mock.calls[0]![0])).toBe(url);
    expect(new Set(inputs).size).toBe(3);
    return { results, decoded };
  } finally {
    reply.resolve();
    await Promise.allSettled(loads);
    fetch.mockRestore();
    Object.assign(entry, originalEntry);
    face.byteLength = originalSize;
  }
}

function expectOwnedSyntheticFonts(buffers: ArrayBuffer[], decoded: ReadonlySet<ArrayBuffer>): void {
  expect(new Set(buffers).size).toBe(3);
  expect(buffers.some((bytes) => decoded.has(bytes))).toBe(false);
  expect(buffers.map((bytes) => new Uint8Array(bytes))).toEqual(Array(3).fill(syntheticFont));
  new Uint8Array(buffers[0]!)[0] = 99;
  expect(buffers.slice(1).map((bytes) => new Uint8Array(bytes))).toEqual(Array(2).fill(syntheticFont));
}

const providerLoads: [string, BundledFontFace, (provider: BundledFontSource) => Promise<ArrayBuffer>][] = [
  ['resolve', resolveMetricCompatFace('Calibri', false, false)!, (provider) => provider.resolve('Calibri', false, false)!()],
  ['resolveFamily', resolveBundledFamilyFace('Gelasio', false, false)!, (provider) => provider.resolveFamily('Gelasio', false, false)!()],
  ['resolveBaseLatin', BASE_LATIN_FONTS.find(({ weight, style }) => weight === 400 && style === 'normal')!,
    (provider) => provider.resolveBaseLatin!(false, false)!()],
  ['resolveScriptFallback', resolveScriptFallbackFace('cjk-jp', false, false)!,
    (provider) => provider.resolveScriptFallback('cjk-jp', false, false)!()],
  ['resolveGlyphFallback', resolveGlyphFallbackFace('Segoe UI', false, false, 'word')!,
    (provider) => provider.resolveGlyphFallback!('Segoe UI', false, false, 'word')!()],
  ['resolveLastResort', resolveLastResortFace('Segoe UI', false, false, 'word'),
    (provider) => provider.resolveLastResort('Segoe UI', false, false, 'word')()],
  ['resolveLightVariant', resolveLightVariantFace('Calibri Light', false, false)!,
    (provider) => provider.resolveLightVariant!('Calibri Light', false, false)!()],
  ['loadWholeForExport', resolveScriptFallbackFace('cjk-jp', false, false)!,
    (provider) => provider.resolveScriptFallback('cjk-jp', false, false)!.slices!.loadWholeForExport!()],
];

for (const [path, face, load] of providerLoads) {
  test(`count proof: three root provider ${path} loaders fetch once and own their buffers`, async () => {
    const baseUrl = `https://concurrent-provider.example/${path}/`;
    const { results, decoded } = await readSyntheticFont(face, baseUrl, (decoder) =>
      load(createFontProvider({ baseUrl }, { decoder, retain: false, strict: true })));
    expectOwnedSyntheticFonts(results, decoded);
  });
}

test('count proof: three root provider readOnlyBytes loaders fetch once across decoder caches', async () => {
  const face = resolveMetricCompatFace('Calibri', false, false)!;
  const baseUrl = 'https://concurrent-provider.example/readOnlyBytes/';
  const { results, decoded } = await readSyntheticFont(face, baseUrl, (decoder) =>
    createFontProvider({ baseUrl }, { decoder, retain: false, strict: true })
      .resolve('Calibri', false, false)!.readOnlyBytes!());
  expect(new Set(results).size).toBe(3);
  expect(results.every((bytes) => decoded.has(bytes))).toBe(true);
  expect(results.map((bytes) => new Uint8Array(bytes))).toEqual(Array(3).fill(syntheticFont));
});

test('count proof: three registerBundledFontFace calls fetch once and register their own faces', async () => {
  class TestFontFace {
    status = 'unloaded';
    constructor(readonly family: string, readonly source: ArrayBuffer, readonly descriptors: FontFaceDescriptors) {}
    async load() {
      this.status = 'loaded';
      return this;
    }
  }

  const added: TestFontFace[] = [];
  const previousDocument = Object.getOwnPropertyDescriptor(globalThis, 'document');
  const previousFontFace = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
  const face = resolveMetricCompatFace('Calibri', false, false)!;
  const baseUrl = 'https://concurrent-registration.example/';
  const families = ['First alias', 'Second alias', 'Third alias'];
  try {
    Object.defineProperty(globalThis, 'document', {
      configurable: true, value: { fonts: { add: (font: TestFontFace) => added.push(font) } },
    });
    Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: TestFontFace });
    const { decoded } = await readSyntheticFont(face, baseUrl, (decoder, caller) =>
      registerBundledFontFace(face, families[caller]!, { baseUrl }, { decoder, retain: false }));
    expect(new Set(added).size).toBe(3);
    expect(added.map(({ family }) => family).sort()).toEqual(families.slice().sort());
    for (const font of added) {
      expect(font.status).toBe('loaded');
      expect(font.descriptors).toEqual({ weight: String(face.weight), style: face.style });
    }
    expectOwnedSyntheticFonts(added.map(({ source }) => source), decoded);
  } finally {
    if (previousDocument) Object.defineProperty(globalThis, 'document', previousDocument);
    else Reflect.deleteProperty(globalThis, 'document');
    if (previousFontFace) Object.defineProperty(globalThis, 'FontFace', previousFontFace);
    else Reflect.deleteProperty(globalThis, 'FontFace');
  }
});

for (const [source, create] of [
  ['bundled', createFontProvider],
  ['CDN', createCdnFontProvider],
] as const) {
  for (const family of ['Segoe UI Light', 'Segoe UI Semilight', 'Segoe UI', 'Segoe UI Semibold']) {
    for (const bold of [false, true]) {
      test(`${source} ${family} ${bold} shares its Word coverage and last-resort loader`, () => {
        const provider = create();
        const lastResort = provider.resolveLastResort(family, bold, false, 'word');
        const coverage = provider.resolveGlyphFallback!(family, bold, false, 'word');
        const coverageBold = / (Light|Semilight)$/.test(family) ? false : bold;
        expect(coverage).toBeDefined();
        expect(lastResort).toBe(coverage!);
        expect(provider.resolve('Arial', coverageBold, false)).toBe(coverage);
        expect(provider.resolveFamily('Liberation Sans', coverageBold, false)).toBe(coverage);
        expect(lastResort.onlyIfPrimaryFails).toBeUndefined();
        expect(provider.resolve(family, bold, false)!.measureAs)
          .toBe(family === 'Segoe UI Semibold' && bold ? 'Segoe UI' : family);
        expect(coverage).not.toBe(provider.resolveGlyphFallback!(family, bold, false, 'powerpoint'));
        expect(coverage).not.toBe(create().resolveGlyphFallback!(family, bold, false, 'word'));
      });
    }
  }
}

test('shared loaders stay lazy and return independently owned buffers after transfer or mutation', async () => {
  const loaded: string[] = [];
  const bytes = new Uint8Array([0, 1, 0, 0, 42]);
  const provider = fontProvider(async (face) => {
    loaded.push(face.file);
    return bytes.slice().buffer;
  });
  const lastResort = provider.resolveLastResort('Segoe UI', false, false, 'word');
  const coverage = provider.resolveGlyphFallback!('Segoe UI', false, false, 'word')!;
  expect(lastResort).toBe(coverage);
  expect(loaded).toEqual([]);
  const [first, second] = await Promise.all([lastResort(), coverage()]);
  expect(first).not.toBe(second);
  expect(new Uint8Array(first)).toEqual(bytes);
  expect(new Uint8Array(second)).toEqual(bytes);
  structuredClone(first, { transfer: [first] });
  new Uint8Array(second).fill(0);
  expect(new Uint8Array(await coverage())).toEqual(bytes);
  expect(loaded).toEqual(Array(3).fill('LiberationSans-Regular.ttf.zst'));
});

test('faces with known coverage expose the shared read, separate from owned copies', async () => {
  const shared = new ArrayBuffer(16);
  const copy = mock(async () => new ArrayBuffer(16));
  const read = mock(async () => shared);
  const loader = fontProvider(copy, read).resolve('Calibri', false, false)!;
  expect(loader.coverage).toBeDefined();
  expect(await loader.readOnlyBytes!()).toBe(shared);
  expect(copy).not.toHaveBeenCalled();
  expect(await loader()).not.toBe(shared);
  expect(fontProvider(copy).resolve('Calibri', false, false)!.readOnlyBytes).toBeUndefined();
});

test('shared face loaders keep conditional fallback and measurement metadata separate', () => {
  const provider = fontProvider(async () => new ArrayBuffer(16));
  const primary = provider.resolve('Calibri', false, false)!;
  const conditional = provider.resolveLastResort('Arial', false, false, 'word');
  expect(conditional.onlyIfPrimaryFails).toBe(true);
  expect(primary.onlyIfPrimaryFails).toBeUndefined();
  expect(conditional).not.toBe(primary);
  expect(provider.resolveLastResort('Arial', false, false, 'word')).toBe(conditional);
  expect(provider.resolve('Calibri', false, false)).toBe(primary);
  const measured = provider.resolve('Segoe UI', false, false)!;
  const raw = provider.resolveFamily('Selawik', false, false)!;
  expect(measured.measureAs).toBe('Segoe UI');
  expect(raw).not.toBe(measured);
  expect(provider.resolveFamily('Selawik', false, false)).toBe(raw);
  expect(provider.resolve('Segoe UI', false, false)).toBe(measured);
});

test('the last resort of a name that leads to a bundled family is marked, for every one of them', () => {
  const provider = fontProvider(async () => new ArrayBuffer(16));
  const names = [...new Set(BUNDLED_FONTS.filter(face => !face.script).flatMap(face => face.metricCompatWith ?? []))];
  expect(names.length).toBeGreaterThan(20);
  let marked = 0;
  for (const name of names) for (const weight of ['Thin', 'Light', 'Medium', 'Black', 'ExtraBold', 'Heavy']) {
    for (const [bold, italic] of [[false, false], [true, false], [false, true], [true, true]] as const) {
      const family = `${name} ${weight}`;
      if (!resolveMetricCompatFace(name, false, italic) || resolveMetricCompatFace(family, bold, italic)) continue;
      expect(drawsNamedFamily(family, bold, italic), family).toBe(true);
      const loader = provider.resolveLastResort(family, bold, italic, 'word');
      expect(loader.ownFamily, family).toBe(true);
      expect(resolveLastResortFace(family, bold, italic, 'word').family, family)
        .toBe(resolveMetricCompatFace(name, false, italic)!.family);
      marked += 1;
    }
  }
  expect(marked).toBeGreaterThan(300);
  expect(provider.resolveLastResort('Verdana', false, false, 'word').ownFamily).toBe(true);
  for (const family of ['Garden', 'Garden Light', 'Garden Black', 'Menlo', 'Wingdings', 'Calibri', 'Arial']) {
    expect(provider.resolveLastResort(family, false, false, 'word').ownFamily, family).toBeUndefined();
  }
  expect(provider.resolveLastResort('Arial Light', false, false, 'word')).not.toBe(provider.resolveLastResort('Garden', false, false, 'word'));
});
