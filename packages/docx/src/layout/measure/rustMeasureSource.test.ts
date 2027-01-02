import { afterEach, expect, mock, spyOn, test } from 'bun:test';
import * as fontManager from '@betteroffice/fonts';
import { DEFAULT_COMPATIBILITY_FLAGS } from '../../docx/settingsParser';
import { coverageBits } from './cmapCoverage';
import { configureDefaultFonts, IMPLICIT_FONT_COVERAGE, IMPLICIT_SYMBOL_SHAPING, PARAGRAPH_MARK_FACE, resolveDefaultFontProvider } from './defaultFontProvider';
import type { EmbeddedFaceInput } from './fontRegistry';
import {
  createRustMeasureSource,
  type ResidentFontRequirement,
} from './rustMeasureSource';

afterEach(() => configureDefaultFonts({}));

function providerFor(data: ArrayBuffer) {
  const load = async () => data;
  return {
    resolve: mock(() => load),
    resolveFamily: () => load,
    resolveScriptFallback: () => undefined,
    resolveLastResort: () => load,
  };
}

const regular: ResidentFontRequirement = {
  key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false,
};

test('hosted families exclude every style from implicit measurement while unhosted families keep it', async () => {
  const resolve = mock((_family: string, _bold: boolean, _italic: boolean) => async () => Uint8Array.of(1, 2).buffer);
  const resolveScriptFallback = mock(() => async () => Uint8Array.of(3, 4).buffer);
  const provider = { ...providerFor(Uint8Array.of(1, 2).buffer), resolve, resolveScriptFallback };
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue(provider);
  const hosted = Object.assign({ resolve: () => undefined }, {
    [Symbol.for('@betteroffice/docx/hostedFontFamilies')]: new Set(['calibri']),
  });
  const requirements = [false, true].flatMap(bold => [false, true].map((italic): ResidentFontRequirement => ({
    key: `calibri|${Number(bold)}|${Number(italic)}`, family: ' Calibri ', bold, italic, scripts: ['arabic'],
  })));
  const cambria = { ...regular, key: 'cambria|0|0', family: 'Cambria' };
  try {
    const source = createRustMeasureSource({ bundled: hosted, engine: { registerFont: () => 7, clearFonts() {} } });
    await source.prepareFontRequirements([...requirements, cambria]);
    expect(source.measurementConfigForRequirements([...requirements, cambria])?.fontChains).toEqual({
      [cambria.key]: [7], [IMPLICIT_FONT_COVERAGE]: [7],
    });
    expect(provider.resolve).toHaveBeenCalledWith('Cambria', false, false);
    expect(provider.resolve.mock.calls.some(([family]) => family.trim().toLowerCase() === 'calibri')).toBe(false);
    expect(resolveScriptFallback).not.toHaveBeenCalled();
  } finally { create.mockRestore(); }
});

test('implicit measurement gives an unknown family the last-resort face, with or without script fallbacks', async () => {
  const registerFont = mock((_bytes: Uint8Array) => 7);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({ engine: { registerFont, clearFonts() {} } });
    const unknown: ResidentFontRequirement = {
      key: 'brand sans|0|0', family: 'Brand Sans', bold: false, italic: false,
    };
    await source.prepareFontRequirements([unknown]);
    expect(source.measurementConfigForRequirements([unknown])?.fontChains).toEqual({
      [unknown.key]: [7], [IMPLICIT_FONT_COVERAGE]: [7],
    });
    const liberation = await fontManager.createFontProvider().resolveLastResort('Brand Sans', false, false, 'word')();
    expect(registerFont.mock.calls.map(([bytes]) => bytes)).toContainEqual(new Uint8Array(liberation));
    unknown.scripts = ['arabic'];
    await source.prepareFontRequirements([unknown]);
    expect(source.measurementConfigForRequirements([unknown])?.fontChains[unknown.key]).toContain(7);
    const standIns = warn.mock.calls.map(([message]) => String(message)).filter(message => message.includes('stands in'));
    expect(standIns).toHaveLength(1);
    expect(standIns[0]).toContain('"Brand Sans"');
    await source.prepareFontRequirements([regular]);
    const carlito = await fontManager.createFontProvider().resolve('Calibri', false, false)!();
    expect(registerFont).toHaveBeenCalledWith(new Uint8Array(carlito));
    expect(warn.mock.calls.filter(([message]) => String(message).includes('stands in'))).toHaveLength(1);
  } finally { warn.mockRestore(); }
});

test('without stand-ins implicit measurement leaves unknown families absent even with script fallbacks', async () => {
  const registerFont = mock((_bytes: Uint8Array) => 7);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({ engine: { registerFont, clearFonts() {} }, standIns: false });
    const unknown: ResidentFontRequirement = {
      key: 'brand sans|0|0', family: 'Brand Sans', bold: false, italic: false,
    };
    await source.prepareFontRequirements([unknown]);
    expect(source.measurementConfigForRequirements([unknown])?.fontChains).toEqual({});
    expect(registerFont).not.toHaveBeenCalled();
    unknown.scripts = ['arabic'];
    await source.prepareFontRequirements([unknown]);
    expect(source.measurementConfigForRequirements([unknown])?.fontChains).toEqual({});
    const liberation = await fontManager.createFontProvider().resolveLastResort('Brand Sans', false, false, 'word')();
    expect(registerFont.mock.calls.map(([bytes]) => bytes)).not.toContainEqual(new Uint8Array(liberation));
    await source.prepareFontRequirements([regular]);
    const carlito = await fontManager.createFontProvider().resolve('Calibri', false, false)!();
    expect(registerFont).toHaveBeenCalledWith(new Uint8Array(carlito));
    expect(warn.mock.calls.some(([message]) => String(message).includes('stands in'))).toBe(false);
  } finally { warn.mockRestore(); }
});

test('a stand-in that cannot load leaves the family absent with one warning', async () => {
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue({
    resolve: () => undefined, resolveFamily: () => undefined, resolveScriptFallback: () => undefined,
    resolveLastResort: () => async () => { throw new Error('font fetch blocked'); },
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({ engine: { registerFont: () => 7, clearFonts() {} } });
    const unknown: ResidentFontRequirement = {
      key: 'brand sans|0|0', family: 'Brand Sans', bold: false, italic: false,
    };
    for (let pass = 0; pass < 2; pass++) {
      await source.prepareFontRequirements([unknown]);
      expect(source.measurementConfigForRequirements([unknown])?.fontChains).toEqual({});
      await Promise.resolve();
    }
    expect(warn).toHaveBeenCalledTimes(1);
    expect(String(warn.mock.calls[0]![0])).toContain('falling back');
  } finally { create.mockRestore(); warn.mockRestore(); }
});

test('a stand-in that never loads gives up at the font fetch deadline, leaving the family absent with one warning', async () => {
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue({
    resolve: () => undefined, resolveFamily: () => undefined, resolveScriptFallback: () => undefined,
    resolveLastResort: () => () => new Promise<ArrayBuffer>(() => {}),
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const delays: Array<number | undefined> = [];
  const timeout = globalThis.setTimeout;
  const timer = spyOn(globalThis, 'setTimeout').mockImplementation(((callback: TimerHandler, delay?: number, ...args: unknown[]) => {
    delays.push(delay);
    return timeout(callback, delay === 30_000 ? 10 : delay, ...args);
  }) as typeof setTimeout);
  try {
    const source = createRustMeasureSource({ engine: { registerFont: () => 7, clearFonts() {} } });
    const unknown: ResidentFontRequirement = {
      key: 'brand sans|0|0', family: 'Brand Sans', bold: false, italic: false,
    };
    await source.prepareFontRequirements([unknown]);
    expect(source.measurementConfigForRequirements([unknown])?.fontChains).toEqual({});
    expect(delays).toContain(30_000);
    expect(warn).toHaveBeenCalledTimes(1);
    expect(String(warn.mock.calls[0]![0])).toContain('falling back');
  } finally { timer.mockRestore(); create.mockRestore(); warn.mockRestore(); }
});

async function measurementConfig(
  requirements: ResidentFontRequirement[],
  standIns: boolean | undefined,
  faces?: { embedded?: EmbeddedFaceInput[]; app?: EmbeddedFaceInput[] },
) {
  const registered: Uint8Array[] = [];
  const source = createRustMeasureSource({
    engine: {
      registerFont(bytes) { registered.push(bytes); return registered.length; },
      clearFonts() {},
    },
    ...(standIns !== undefined && { standIns }),
  });
  if (faces) source.setEmbeddedFaces(faces.embedded ?? [], faces.app);
  await source.prepareFontRequirements(requirements);
  return { config: source.measurementConfigForRequirements(requirements), registered };
}

test('a family the default fonts carry measures exactly as without stand-ins', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const requirements: ResidentFontRequirement[] = [
      regular,
      { key: 'calibri|1|1', family: 'Calibri', bold: true, italic: true, characters: ['A', 'z', '€'] },
      { key: 'arial|0|0', family: 'Arial', bold: false, italic: false, scripts: ['arabic'] },
      { key: 'cambria|0|0', family: 'Cambria', bold: false, italic: false },
    ];
    await measurementConfig(requirements, false);
    const without = await measurementConfig(requirements, false);
    const fallback = await measurementConfig(requirements, undefined);
    expect(without.config).toBeDefined();
    expect(fallback.config).toEqual(without.config);
    expect(fallback.registered).toEqual(without.registered);
    expect(fallback.config!.fontChains[IMPLICIT_SYMBOL_SHAPING]).toBeUndefined();
    expect(warn.mock.calls.some(([message]) => String(message).includes('stands in'))).toBe(false);
  } finally { warn.mockRestore(); }
});

test('a private-use character in a carried family keeps the shaping it has without stand-ins', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const requirements: ResidentFontRequirement[] = [{ ...regular, characters: ['a', '', ''] }];
    await measurementConfig(requirements, false);
    const without = await measurementConfig(requirements, false);
    const fallback = await measurementConfig(requirements, undefined);
    expect(fallback.config).toEqual(without.config);
    expect(Object.keys(fallback.config!.fontChains).sort()).toEqual([IMPLICIT_FONT_COVERAGE, PARAGRAPH_MARK_FACE, regular.key].sort());
  } finally { warn.mockRestore(); }
});

for (const origin of ['embedded', 'app'] as const) {
  test(`a family the default fonts do not carry but ${origin} bytes resolve gets no stand-in`, async () => {
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const data = Uint8Array.of(11, 12, 13).buffer;
      const face: EmbeddedFaceInput = { family: 'Brand Sans', weight: 'normal', style: 'normal', data, subsetted: false };
      const faces = origin === 'embedded' ? { embedded: [face] } : { app: [face] };
      const requirements: ResidentFontRequirement[] = [
        { key: 'brand sans|0|0', family: 'Brand Sans', bold: false, italic: false },
      ];
      const without = await measurementConfig(requirements, false, faces);
      const fallback = await measurementConfig(requirements, undefined, faces);
      expect(fallback.config).toEqual(without.config);
      expect(fallback.registered).toEqual([new Uint8Array(data)]);
      expect(fallback.config!.fontChains['brand sans|0|0']).toEqual([1]);
      expect(warn.mock.calls.some(([message]) => String(message).includes('stands in'))).toBe(false);
    } finally { warn.mockRestore(); }
  });
}

test('explicit stand-ins keep the last-resort tail after embedded bytes for a family the default fonts do not carry', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const data = Uint8Array.of(11, 12, 13).buffer;
    const face: EmbeddedFaceInput = { family: 'Brand Sans', weight: 'normal', style: 'normal', data, subsetted: false };
    const requirements: ResidentFontRequirement[] = [
      { key: 'brand sans|0|0', family: 'Brand Sans', bold: false, italic: false },
    ];
    const explicit = await measurementConfig(requirements, true, { embedded: [face] });
    const liberation = await fontManager.createFontProvider().resolveLastResort('Brand Sans', false, false, 'word')();
    expect(explicit.registered).toEqual([new Uint8Array(data), new Uint8Array(liberation)]);
    expect(explicit.config).toEqual({
      fontChains: {
        'brand sans|0|0': [1, 2],
        [IMPLICIT_FONT_COVERAGE]: [1, 2],
        [IMPLICIT_SYMBOL_SHAPING]: [1, 2],
      },
      defaults: { fontSize: 11, fontFamily: 'Calibri' },
      compat: { compatibilityMode: 12, noLeading: false, doNotExpandShiftReturn: false },
      authoritativeShaping: true,
    });
    expect(warn.mock.calls.some(([message]) => String(message).includes('stands in'))).toBe(false);
  } finally { warn.mockRestore(); }
});

test('unconfigured measurement lazily resolves faces through the fonts manager', async () => {
  const data = new Uint8Array([1, 2, 3]).buffer;
  const provider = providerFor(data);
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue(provider);
  const registerFont = mock(() => 7);
  try {
    const source = createRustMeasureSource({ engine: { registerFont, clearFonts() {} } });
    expect(create).not.toHaveBeenCalled();
    expect(source.measurementConfigForRequirements([regular])).toBeUndefined();
    await source.prepareFontRequirements([regular]);
    expect(create).toHaveBeenCalledTimes(1);
    expect(provider.resolve).toHaveBeenCalledWith('Calibri', false, false);
    expect(registerFont).toHaveBeenCalledWith(new Uint8Array(data));
    expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({
      [regular.key]: [7],
      [IMPLICIT_FONT_COVERAGE]: [7],
      [PARAGRAPH_MARK_FACE]: [7],
    });
  } finally { create.mockRestore(); }
});

for (const configured of ['module', 'loader', 'explicit'] as const) {
  test(`${configured} font configuration wins over the fonts manager`, async () => {
    const data = new Uint8Array([4, 5, 6]).buffer;
    const provider = providerFor(data);
    const module = { createFontProvider: mock(() => provider) };
    const loader = mock(async () => module);
    const create = spyOn(fontManager, 'createFontProvider').mockImplementation(() => {
      throw new Error('unexpected manager default');
    });
    const registerFont = mock(() => 9);
    try {
      configureDefaultFonts(configured === 'module' ? { fonts: module, load: loader } : { load: loader });
      const source = createRustMeasureSource({
        engine: { registerFont, clearFonts() {} },
        ...(configured === 'explicit' && { bundled: provider }),
      });
      await source.prepareFontRequirements([regular]);
      expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({
        [regular.key]: [9],
        [PARAGRAPH_MARK_FACE]: [9],
      });
      expect(registerFont).toHaveBeenCalledWith(new Uint8Array(data));
      expect(create).not.toHaveBeenCalled();
      expect(loader).toHaveBeenCalledTimes(configured === 'loader' ? 1 : 0);
      expect(module.createFontProvider).toHaveBeenCalledTimes(configured === 'explicit' ? 0 : 1);
    } finally { create.mockRestore(); }
  });
}

for (const configured of ['default', 'configured', 'explicit'] as const) {
  test(`embedded faces precede the ${configured} font provider`, async () => {
    const embedded = new Uint8Array([7, 8]).buffer;
    const bundled = new Uint8Array([9, 10]).buffer;
    const provider = providerFor(bundled);
    const create = spyOn(fontManager, 'createFontProvider').mockReturnValue(provider);
    const registered: Uint8Array[] = [];
    try {
      if (configured === 'configured') configureDefaultFonts({ fonts: { createFontProvider: () => provider } });
      const source = createRustMeasureSource({
        engine: {
          registerFont(bytes) { registered.push(bytes); return registered.length; },
          clearFonts() {},
        },
        ...(configured === 'explicit' && { bundled: provider }),
      });
      source.setEmbeddedFaces([{
        family: 'Calibri', weight: 'normal', style: 'normal', data: embedded, subsetted: false,
      }]);
      await source.prepareFontRequirements([regular]);
      expect(registered).toEqual([new Uint8Array(embedded), new Uint8Array(bundled)]);
      expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({
        [regular.key]: [1, 2],
        ...(configured === 'default' && { [IMPLICIT_FONT_COVERAGE]: [1, 2] }),
        [PARAGRAPH_MARK_FACE]: [1],
      });
      expect(create).toHaveBeenCalledTimes(configured === 'default' ? 1 : 0);
    } finally { create.mockRestore(); }
  });
}

test('a failed default manager load settles to approximate metrics and retries', async () => {
  const provider = providerFor(new ArrayBuffer(4));
  const failure = new Error('manager unavailable');
  const create = spyOn(fontManager, 'createFontProvider')
    .mockImplementationOnce(() => { throw failure; })
    .mockReturnValue(provider);
  const registerFont = mock(() => 3);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({ engine: { registerFont, clearFonts() {} } });
    await source.prepareFontRequirements([regular]);
    expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({});
    expect(registerFont).not.toHaveBeenCalled();
    expect(warn).toHaveBeenCalledWith(
      '[configureDefaultFonts] the configured font source failed to load', failure,
    );
    expect(warn.mock.calls.some(([message]) => String(message).includes('approximate fallback metrics'))).toBe(true);
    await Promise.resolve();
    await source.prepareFontRequirements([regular]);
    expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({
      [regular.key]: [3],
      [IMPLICIT_FONT_COVERAGE]: [3],
      [PARAGRAPH_MARK_FACE]: [3],
    });
    expect(create).toHaveBeenCalledTimes(2);
    expect(warn).toHaveBeenCalledTimes(2);
  } finally { create.mockRestore(); warn.mockRestore(); }
});

test('a failed default manager face remains retryable', async () => {
  let unavailable = true;
  const data = new ArrayBuffer(4);
  const load = mock(async () => {
    if (unavailable) throw new Error('face unavailable');
    return data;
  });
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue({
    resolve: () => load, resolveFamily: () => load,
    resolveScriptFallback: () => undefined, resolveLastResort: () => load,
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({ engine: { registerFont: () => 5, clearFonts() {} } });
    await source.prepareFontRequirements([regular]);
    expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({});
    expect(warn).toHaveBeenCalledTimes(1);
    expect(String(warn.mock.calls[0]![0])).toContain('falling back');
    unavailable = false;
    await Promise.resolve();
    await source.prepareFontRequirements([regular]);
    expect(source.measurementConfigForRequirements([regular])?.fontChains).toEqual({
      [regular.key]: [5],
      [IMPLICIT_FONT_COVERAGE]: [5],
      [PARAGRAPH_MARK_FACE]: [5],
    });
    expect(create).toHaveBeenCalledTimes(1);
    expect(warn).toHaveBeenCalledTimes(1);
  } finally { create.mockRestore(); warn.mockRestore(); }
});

test('a base URL configures the default manager without a source warning', async () => {
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue(providerFor(new ArrayBuffer(4)));
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    configureDefaultFonts({ baseUrl: 'https://example.test/fonts/' });
    expect(create).not.toHaveBeenCalled();
    const source = createRustMeasureSource({ engine: { registerFont: () => 1, clearFonts() {} } });
    await source.prepareFontRequirements([regular]);
    expect(create).toHaveBeenCalledWith({ baseUrl: new URL('https://example.test/fonts/') }, expect.objectContaining({ decoder: expect.any(Function) }));
    expect(warn).not.toHaveBeenCalled();
  } finally { create.mockRestore(); warn.mockRestore(); }
});

test('default providers retain the decoder of each editor runtime', async () => {
  const first = { decoder: async () => ({ font: new ArrayBuffer(4) }) };
  const second = { decoder: async () => ({ font: new ArrayBuffer(8) }) };
  const seen: unknown[] = [];
  configureDefaultFonts({ fonts: { createFontProvider(_options, runtime) {
    seen.push(runtime);
    return { resolve: () => async () => (await runtime!.decoder!(new ArrayBuffer(0), { codec: 'zstd' })).font };
  } } });
  const a = await resolveDefaultFontProvider(first);
  const b = await resolveDefaultFontProvider(second);
  expect(await resolveDefaultFontProvider(first)).toBe(a);
  expect(a).not.toBe(b);
  expect((await a!.resolve('Arial', false, false)!()).byteLength).toBe(4);
  expect((await b!.resolve('Arial', false, false)!()).byteLength).toBe(8);
  expect(seen).toEqual([first, second]);
});

test('a Japanese preflight settles atomically when font sources are unavailable', async () => {
  configureDefaultFonts({
    load: async () => {
      throw new Error('offline');
    },
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({
      engine: { registerFont: () => 1, clearFonts() {} },
    });
    const requirements: ResidentFontRequirement[] = [
      'Century',
      'MS Mincho',
      'Calibri',
    ].map((family) => ({
      key: `${family}|0|0`,
      family,
      bold: false,
      italic: false,
      scripts: ['cjk-jp'],
    }));
    expect(
      source.measurementConfigForRequirements(requirements),
    ).toBeUndefined();
    await source.prepareFontRequirements(requirements);
    const settled = source.measurementConfigForRequirements(requirements);
    expect(settled).toBeDefined();
    expect(settled?.fontChains).toEqual({});
    await Promise.resolve();
    await source.prepareFontRequirements(requirements);
    expect(source.measurementConfigForRequirements(requirements)).toBeDefined();
  } finally {
    warn.mockRestore();
  }
});

test('partial cache reads do not consume a failed family before other fonts settle', async () => {
  let release: ((bytes: ArrayBuffer) => void) | undefined;
  const pending = new Promise<ArrayBuffer>((resolve) => {
    release = resolve;
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const source = createRustMeasureSource({
      engine: { registerFont: () => 7, clearFonts() {} },
      bundled: {
        resolve: (family) =>
          family === 'Slow'
            ? () => pending
            : async () => {
                throw new Error('missing');
              },
      },
    });
    const fast = { key: 'fast', family: 'Fast', bold: false, italic: false };
    const slow = { key: 'slow', family: 'Slow', bold: false, italic: false };
    await source.prepareFontRequirements([fast]);
    expect(
      source.measurementConfigForRequirements([fast, slow]),
    ).toBeUndefined();
    await Promise.resolve();
    const preparing = source.prepareFontRequirements([slow]);
    release!(new ArrayBuffer(4));
    await preparing;
    expect(
      source.measurementConfigForRequirements([fast, slow])?.fontChains,
    ).toEqual({ slow: [7] });
  } finally {
    warn.mockRestore();
  }
});

test('rejecting font loads settle to fallback metrics and warn once across passes', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const reject = async (): Promise<ArrayBuffer> => {
    throw new Error('font CDN blocked');
  };
  const source = createRustMeasureSource({
    engine: { registerFont: () => { throw new Error('unexpected font bytes'); }, clearFonts() {} },
    bundled: { resolve: () => reject, resolveLastResort: () => reject },
  });
  const requirements = ['Arial', 'Calibri'].map(family => ({
    key: `${family.toLowerCase()}|0|0`, family, bold: false, italic: false,
  }));
  try {
    for (let pass = 0; pass < 2; pass++) {
      await source.prepareFontRequirements(requirements);
      expect(source.measurementConfigForRequirements(requirements)?.fontChains).toEqual({});
      await Promise.resolve();
    }
    expect(warn).toHaveBeenCalledTimes(1);
    expect(String(warn.mock.calls[0]![0])).toContain('falling back');
  } finally {
    source.clear();
    warn.mockRestore();
  }
});

test('measurement forwards the document compatibility mode and defaults to 12', () => {
  const source = createRustMeasureSource({
    engine: { registerFont: () => 1, clearFonts() {} },
  });
  expect(source.measurementConfigForRequirements([])?.compat.compatibilityMode).toBe(12);
  for (const compatibilityMode of [11, 12, 14, 15, 16]) {
    source.setCompat({ ...DEFAULT_COMPATIBILITY_FLAGS, compatibilityMode });
    expect(source.measurementConfigForRequirements([])?.compat.compatibilityMode).toBe(
      compatibilityMode,
    );
  }
});

test('the shared read of an implicit script fallback passes the same presence check as its copy', async () => {
  const latin = Uint8Array.of(1, 2).buffer;
  const wrong = Uint8Array.of(3, 4, 5).buffer;
  const fallback = Object.assign(async () => wrong.slice(0), { readOnlyBytes: async () => wrong });
  const provider = { ...providerFor(latin), resolveScriptFallback: () => fallback };
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue(provider);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const registered: Uint8Array[] = [];
  try {
    const source = createRustMeasureSource({ engine: { registerFont: (bytes) => registered.push(bytes) - 1, clearFonts() {} } });
    const requirement: ResidentFontRequirement = { ...regular, scripts: ['cjk-jp'] };
    await source.prepareFontRequirements([requirement]);
    expect(registered.map((bytes) => [...bytes])).toEqual([[1, 2]]);
  } finally { create.mockRestore(); warn.mockRestore(); }
});

test('Arabic runs in Arial and Arabic families chain Noto Naskh Arabic', async () => {
  const registered: Uint8Array[] = [];
  const source = createRustMeasureSource({
    bundled: fontManager.createFontProvider(),
    engine: { registerFont: (bytes) => registered.push(bytes) - 1, clearFonts() {} },
  });
  const runs: Array<{ family: string; bold: boolean }> = [
    { family: 'Simplified Arabic', bold: false },
    { family: 'Simplified Arabic', bold: true },
    { family: 'Traditional Arabic', bold: false },
    { family: 'Arial', bold: false },
    { family: 'Times New Roman', bold: true },
  ];
  const requirements = runs.map(({ family, bold }): ResidentFontRequirement => ({
    key: `${family.toLowerCase()}|${Number(bold)}|0`, family, bold, italic: false, scripts: ['arabic'],
  }));
  await source.prepareFontRequirements(requirements);
  const chains = source.measurementConfigForRequirements(requirements)!.fontChains;
  const naskh = fontManager.BUNDLED_FONTS.find((face) => face.family === 'Noto Naskh Arabic')!.byteLength;
  const sans = fontManager.BUNDLED_FONTS.filter((face) => face.family === 'Noto Sans Arabic').map((face) => face.byteLength);
  for (const requirement of requirements) {
    const lengths = chains[requirement.key]!.map((id) => registered[id]!.byteLength);
    expect(lengths).toContain(naskh);
    for (const face of sans) expect(lengths).not.toContain(face);
  }
});

test('fill scripts register their sliced faces outside every chain and mark them to load whole in the worker', async () => {
  const { decodeFontFace } = await import('../../../../fonts/src/decode');
  const runtime = {
    decoder: (bytes: ArrayBuffer, options: { dict?: ArrayBuffer; codec?: 'zstd' | 'brotli'; maxOutput?: number }) =>
      decodeFontFace(bytes, options.dict, { codec: options.codec, maxOutput: options.maxOutput }),
  } as Parameters<typeof createRustMeasureSource>[0]['runtime'];
  const cjk = fontManager.createFontProvider({ baseUrl: new URL('../../../../fonts-cjk/assets/', import.meta.url) }, runtime)
    .resolveScriptFallback('cjk-kr', false, false)!;
  expect(cjk.slices).toBeDefined();
  const provider = { ...providerFor(Uint8Array.of(1, 2).buffer), resolveScriptFallback: (script: string) => script === 'cjk-kr' ? cjk : undefined };
  const [filled, plain] = [true, false].map((fill) => {
    const registered: number[] = [];
    const source = createRustMeasureSource({
      bundled: provider, progressive: true, standIns: false, runtime, ...(fill ? { fill: ['cjk-kr'] as const } : {}),
      engine: { registerFont: (bytes) => registered.push(bytes.byteLength) - 1, clearFonts() {} },
    });
    return { source, registered };
  });
  for (const { source } of [filled!, plain!]) await source.prepareFontRequirements([regular]);
  const chains = filled!.source.measurementConfigForRequirements([regular])!.fontChains;
  expect(chains).toEqual(plain!.source.measurementConfigForRequirements([regular])!.fontChains);
  const specs = await filled!.source.progressiveFonts!();
  expect(specs.map((spec) => spec.fill)).toEqual([true]);
  expect(Object.values(chains).flat()).not.toContain(specs[0]!.slot);
  expect(filled!.registered).toHaveLength(plain!.registered.length + 1);
  expect(await plain!.source.progressiveFonts!()).toEqual([]);
  filled!.source.clear();
  expect(await filled!.source.progressiveFonts!()).toEqual([]);
});

test('fill scripts never load a face whole: a fallback that is not sliced, or whose slices do not open, is skipped', async () => {
  let whole = 0;
  const load = async () => {
    whole += 1;
    return Uint8Array.of(5, 6).buffer;
  };
  const fallbacks: Record<string, (() => Promise<ArrayBuffer>) & { slices?: object }> = {
    arabic: load,
    'cjk-kr': Object.assign(async () => load(), { slices: {} }),
  };
  const [filled, plain] = [true, false].map((fill) => {
    const registered: number[] = [];
    const source = createRustMeasureSource({
      bundled: { ...providerFor(Uint8Array.of(1, 2).buffer), resolveScriptFallback: (script: string) => fallbacks[script] },
      progressive: true, standIns: false, ...(fill ? { fill: ['arabic', 'cjk-kr'] as const } : {}),
      engine: { registerFont: (bytes) => registered.push(bytes.byteLength) - 1, clearFonts() {} },
    });
    return { source, registered };
  });
  for (const { source } of [filled!, plain!]) await source.prepareFontRequirements([regular]);
  expect(whole).toBe(0);
  expect(filled!.registered).toEqual(plain!.registered);
  expect(await filled!.source.progressiveFonts!()).toEqual([]);
});

const face = (family: string, ...bytes: number[]): EmbeddedFaceInput =>
  ({ family, weight: 'normal', style: 'normal', data: Uint8Array.of(...bytes).buffer, subsetted: false });
const missing = (family: string, alternates?: string[], exactAlternates?: boolean): ResidentFontRequirement => ({
  key: `${family.toLowerCase()}|0|0`, family, bold: false, italic: false,
  ...(alternates && { alternates }), ...(exactAlternates && { exactAlternates }),
});

/** The bytes a chain draws with first, through the measurement view the default fonts give a stand-in. */
async function drawnWith(requirements: ResidentFontRequirement[], faces: EmbeddedFaceInput[] = [], origin: 'embedded' | 'app' = 'app') {
  const registered: { bytes: Uint8Array; measuredAs?: string }[] = [];
  const source = createRustMeasureSource({ engine: {
    registerFont: (bytes) => registered.push({ bytes }) - 1,
    registerSubstituteFont: (id, family) => registered.push({ bytes: registered[id]!.bytes, measuredAs: family }) - 1,
    clearFonts() {},
  } });
  source.setEmbeddedFaces(origin === 'embedded' ? faces : [], origin === 'app' ? faces : []);
  await source.prepareFontRequirements(requirements);
  const chains = source.measurementConfigForRequirements(requirements)!.fontChains;
  return { source, chains, head: (key: string) => registered[chains[key]![0]!]! };
}

async function silently(run: () => Promise<void>) {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try { await run(); } finally { warn.mockRestore(); }
}

test('a missing family with a condensed hint is measured as the default fonts measure the hinted one', () => silently(async () => {
  const calibri = (await drawnWith([regular])).head(regular.key);
  const plain = (await drawnWith([missing('Garden')])).head('garden|0|0');
  expect(plain.bytes).not.toEqual(calibri.bytes);
  const hinted = await drawnWith([missing('Garden', ['Willow', 'Calibri'])]);
  expect(hinted.head('garden|0|0')).toEqual(calibri);
  expect(Object.keys(hinted.chains).sort()).toEqual([IMPLICIT_FONT_COVERAGE, 'garden|0|0']);
}));

test('a hint works when the last-resort face of the missing family is also the own face of another', () => silently(async () => {
  const { chains } = await drawnWith([missing('Arial'), regular, missing('Garden', ['Calibri'])]);
  expect(chains['garden|0|0']![0]).toBe(chains[regular.key]![0]);
  expect(chains['garden|0|0']![0]).not.toBe(chains['arial|0|0']![0]);
}));

test('a metric-compatible stand-in is kept against an alternate the app supplies', () => silently(async () => {
  const kept = (await drawnWith([regular])).head(regular.key);
  const arial = face('Arial', 31, 32, 33);
  const { head } = await drawnWith([{ ...regular, alternates: ['Arial'] }, missing('Arial')], [arial]);
  expect(head(regular.key)).toEqual(kept);
  expect(head('arial|0|0').bytes).toEqual(new Uint8Array(arial.data));
}));

for (const origin of ['embedded', 'app'] as const) {
  test(`an ${origin} face is kept against an alternate and serves as one`, () => silently(async () => {
    const garden = face('Garden', 41, 42, 43);
    const kept = await drawnWith([missing('Garden', ['Calibri'])], [garden], origin);
    expect(kept.head('garden|0|0').bytes).toEqual(new Uint8Array(garden.data));
    const orchard = face('Orchard', 51, 52, 53);
    const used = await drawnWith([missing('Garden', ['Willow', 'Orchard', 'Calibri'])], [orchard], origin);
    expect(used.head('garden|0|0').bytes).toEqual(new Uint8Array(orchard.data));
  }));
}

test('a face the name itself leads to is kept against an alternate', () => silently(async () => {
  for (const family of ['Montserrat Light', 'Poppins Medium', 'Inter Black', 'DM Sans-ExtraBold', 'Calibri Thin', 'Verdana', 'Noto Naskh Arabic', 'DM Serif Display']) {
    for (const [bold, italic] of [[false, false], [true, false], [false, true]] as const) {
      const plain = { ...missing(family), key: `${family.toLowerCase()}|${Number(bold)}|${Number(italic)}`, bold, italic };
      const hinted = { ...plain, alternates: ['Times New Roman', 'Arial'] };
      expect((await drawnWith([hinted])).head(plain.key), plain.key).toEqual((await drawnWith([plain])).head(plain.key));
    }
  }
  for (const family of ['Montserrat Light,Bold', '"Poppins Medium", serif', 'Verdana,Italic']) {
    const plain = missing(family);
    expect((await drawnWith([{ ...plain, alternates: ['Times New Roman'] }])).head(plain.key), family).toEqual((await drawnWith([plain])).head(plain.key));
  }
  const times = (await drawnWith([missing('Times New Roman')])).head('times new roman|0|0');
  for (const family of ['Garden Light', 'Garden Black', 'Garden']) {
    expect((await drawnWith([missing(family, ['Times New Roman'])])).head(`${family.toLowerCase()}|0|0`).bytes).toEqual(times.bytes);
  }
}));

test('a fonts package that does not tell a general fallback leaves every font as it is', () => silently(async () => {
  const { isGeneralFallback, ...older } = fontManager.createFontProvider();
  expect(isGeneralFallback!('Garden', false, false)).toBe(true);
  for (const [provider, moved] of [[older, false], [{ ...older, isGeneralFallback }, true]] as const) {
    for (const family of ['Garden', 'Montserrat Light']) {
      const drawn = async (requirement: ResidentFontRequirement) => {
        const faces: Uint8Array[] = [];
        const source = createRustMeasureSource({ bundled: provider, engine: { registerFont: bytes => faces.push(bytes) - 1, clearFonts() {} } });
        await source.prepareFontRequirements([requirement]);
        return faces[source.measurementConfigForRequirements([requirement])!.fontChains[requirement.key]![0]!]!;
      };
      const [plain, hinted] = [await drawn(missing(family)), await drawn(missing(family, ['Times New Roman']))];
      expect(Bun.deepEquals(plain, hinted), family).toBe(!(moved && family === 'Garden'));
    }
  }
}));

test('a family that is there in another style takes no alternate', () => silently(async () => {
  const bold = { ...face('Garden', 71, 72, 73), weight: 'bold' as const };
  const plain = (await drawnWith([missing('Garden')], [bold])).head('garden|0|0');
  expect((await drawnWith([missing('Garden', ['Times New Roman'])], [bold])).head('garden|0|0')).toEqual(plain);
}));

test('an exact alternate takes a supplied face and never a stand-in for it', () => silently(async () => {
  const plain = (await drawnWith([missing('Aptos Narrow')])).head('aptos narrow|0|0');
  const narrow = missing('Aptos Narrow', ['Calibri'], true);
  expect((await drawnWith([narrow])).head(narrow.key)).toEqual(plain);
  const calibri = face('Calibri', 61, 62, 63);
  expect((await drawnWith([narrow], [calibri])).head(narrow.key).bytes).toEqual(new Uint8Array(calibri.data));
}));

test('bold Aptos Narrow takes only a supplied bold Calibri', async () => {
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, clearFonts() {} },
    bundled: { resolve: () => undefined, resolveLastResort: () => async () => Uint8Array.of(1).buffer },
  });
  const plain = { ...missing('Aptos Narrow'), key: 'aptos narrow|1|0', bold: true };
  const narrow = { ...plain, alternates: ['Calibri'], exactAlternates: true };
  const calibri = face('Calibri', 2);
  source.setEmbeddedFaces([], [calibri]);
  await source.prepareFontRequirements([plain]);
  const before = source.measurementConfigForRequirements([plain])!.fontChains[plain.key]!;
  await source.prepareFontRequirements([narrow]);
  expect(source.measurementConfigForRequirements([narrow])!.fontChains[narrow.key]).toEqual(before);
  source.setEmbeddedFaces([], [calibri, { ...face('Calibri', 3), weight: 'bold' }]);
  await source.prepareFontRequirements([narrow]);
  expect(source.measurementConfigForRequirements([narrow])!.fontChains[narrow.key]).toEqual([3, ...before]);
});

test('Aptos Narrow keeps its Japanese fallback behind hosted Calibri', () => silently(async () => {
  const japanese = fontManager.resolveScriptFallbackFace('cjk-jp', false, false)!.byteLength;
  const resolveScriptFallback = mock(() => async () => new ArrayBuffer(japanese));
  const create = spyOn(fontManager, 'createFontProvider').mockReturnValue({
    ...providerFor(new ArrayBuffer(2)), resolveScriptFallback,
  });
  const hosted = Object.assign({ resolve: () => undefined }, {
    [Symbol.for('@betteroffice/docx/hostedFontFamilies')]: new Set(['calibri']),
  });
  try {
    const source = createRustMeasureSource({
      bundled: hosted, engine: { registerFont: bytes => bytes.byteLength, clearFonts() {} },
    });
    const narrow = missing('Aptos Narrow', ['Calibri'], true);
    narrow.scripts = ['cjk-jp'];
    narrow.characters = ['日'];
    source.setEmbeddedFaces([], [face('Calibri', 1)]);
    await source.prepareFontRequirements([narrow, regular]);
    const chains = source.measurementConfigForRequirements([narrow, regular])!.fontChains;
    expect(chains[narrow.key]).toEqual([1, 2, japanese]);
    expect(chains[regular.key]).toEqual([1]);
    expect(resolveScriptFallback).toHaveBeenCalledWith('cjk-jp', false, false, narrow.family);
  } finally { create.mockRestore(); }
}));

test('sharing a Calibri face keeps Japanese and Chinese fallbacks in their own chains', async () => {
  const load = (id: number, covered: string) => Object.assign(async () => Uint8Array.of(id).buffer, {
    coverage: coverageBits(character => character === covered),
  });
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, clearFonts() {} },
    bundled: {
      resolve: family => family === 'Calibri' ? load(1, 'A') : undefined,
      resolveLastResort: family => family === 'Calibri' ? load(2, 'B') : load(3, 'C'),
      resolveScriptFallback: script => script === 'cjk-jp' ? load(4, 'D') : load(5, 'E'),
      isGeneralFallback: () => true,
    },
  });
  const japanese: ResidentFontRequirement = { ...regular, scripts: ['cjk-jp'], characters: ['日'] };
  const chinese: ResidentFontRequirement = { ...missing('Garden'), scripts: ['cjk-sc'], characters: ['中'] };
  const plain = [japanese, chinese];
  await source.prepareFontRequirements(plain);
  const before = source.measurementConfigForRequirements(plain)!.fontChains;
  expect(before[japanese.key]).toEqual([1, 2, 4]);
  expect(before[chinese.key]).toEqual([3, 5]);
  const hinted = [japanese, { ...chinese, alternates: ['Calibri'] }];
  expect(source.measurementConfigForRequirements(hinted)).toBeUndefined();
  await source.prepareFontRequirements(hinted);
  const after = source.measurementConfigForRequirements(hinted)!.fontChains;
  expect(after[japanese.key]).toEqual(before[japanese.key]!);
  expect(after[chinese.key]).toEqual([1, ...before[chinese.key]!]);
  const covers = source.coverageCheck(hinted);
  expect(covers([{ ...chinese, characters: ['A', 'C', 'E'] }])).toBe(true);
  expect(covers([{ ...chinese, characters: ['D'] }])).toBe(false);
  expect(covers([{ ...japanese, characters: ['E'] }])).toBe(false);
});

test('only the requested family asks for last-resort and glyph fallbacks', async () => {
  const resolveLastResort = mock((_family: string) => async () => Uint8Array.of(2).buffer);
  const resolveGlyphFallback = mock((_family: string) => async () => Uint8Array.of(3).buffer);
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, clearFonts() {} },
    bundled: {
      resolve: family => family === 'Cambria' ? async () => Uint8Array.of(1).buffer : undefined,
      resolveLastResort, resolveGlyphFallback, isGeneralFallback: () => true,
    },
  });
  const garden = missing('Garden', ['Willow', 'Cambria']);
  await source.prepareFontRequirements([garden]);
  expect(source.measurementConfigForRequirements([garden])?.fontChains[garden.key]).toEqual([1, 2, 3]);
  expect(resolveLastResort.mock.calls.map(([family]) => family)).toEqual(['Garden']);
  expect(resolveGlyphFallback.mock.calls.map(([family]) => family)).toEqual(['Garden']);
});

test('a family requested after serving as an alternate shares its measurement view and gets its full chain', async () => {
  const load = mock(async () => Uint8Array.of(1).buffer);
  const measure = mock((id: number, family: string) => family === 'Cambria Math' ? 5 : id);
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, registerSubstituteFont: measure, clearFonts() {} },
    bundled: {
      resolve: family => family === 'Cambria' ? Object.assign(() => load(), { measureAs: 'Cambria Math' }) : undefined,
      resolveLastResort: family => async () => Uint8Array.of(family === 'Garden' ? 2 : 3).buffer,
      resolveGlyphFallback: family => family === 'Cambria' ? async () => Uint8Array.of(4).buffer : undefined,
      isGeneralFallback: () => true,
    },
  });
  const garden = missing('Garden', ['Cambria']);
  const cambria = missing('Cambria');
  await source.prepareFontRequirements([garden]);
  expect(source.measurementConfigForRequirements([cambria])).toBeUndefined();
  await source.prepareFontRequirements([garden, cambria]);
  expect(source.measurementConfigForRequirements([garden, cambria])?.fontChains).toEqual({
    [garden.key]: [5, 2], [cambria.key]: [5, 3, 4],
  });
  expect(load).toHaveBeenCalledTimes(1);
  expect(measure.mock.calls.filter(([id]) => id === 1)).toEqual([[1, 'Cambria Math']]);
});

test('a failed alternate skips base Latin, uses the next supplied face and retries', () => silently(async () => {
  let attempts = 0;
  const load = async () => {
    if (++attempts === 1) throw new Error('offline');
    return Uint8Array.of(1).buffer;
  };
  const resolve = mock((family: string) => family === 'Cambria' ? load : undefined);
  const resolveBaseLatin = mock(() => async () => Uint8Array.of(4).buffer);
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, clearFonts() {} },
    bundled: {
      resolve, resolveBaseLatin,
      resolveLastResort: family => family === 'Garden' ? async () => Uint8Array.of(2).buffer : undefined,
      isGeneralFallback: () => true,
    },
  });
  source.setEmbeddedFaces([], [face('Willow', 3)]);
  const garden = missing('Garden', ['Cambria', 'Willow']);
  for (const head of [3, 1]) {
    await source.prepareFontRequirements([garden]);
    expect(source.measurementConfigForRequirements([garden])?.fontChains[garden.key]).toEqual([head, 2]);
    await Promise.resolve();
  }
  expect(resolveBaseLatin).not.toHaveBeenCalled();
  expect(resolve.mock.calls.map(([family]) => family)).toEqual(['Garden', 'Cambria', 'Cambria']);
}));

test('an unsupplied exact alternate never asks the provider for that family', async () => {
  const resolve = mock((family: string) => family === 'Calibri' ? async () => Uint8Array.of(1).buffer : undefined);
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, clearFonts() {} },
    bundled: { resolve, resolveLastResort: () => async () => Uint8Array.of(2).buffer },
  });
  const narrow = missing('Aptos Narrow', ['Calibri'], true);
  await source.prepareFontRequirements([narrow]);
  expect(source.measurementConfigForRequirements([narrow])?.fontChains[narrow.key]).toEqual([2]);
  expect(resolve.mock.calls.map(([family]) => family)).toEqual([narrow.family]);
  source.setEmbeddedFaces([face('Calibri', 3)]);
  expect(source.measurementConfigForRequirements([narrow])).toBeUndefined();
  await source.prepareFontRequirements([narrow]);
  expect(source.measurementConfigForRequirements([narrow])?.fontChains[narrow.key]).toEqual([3, 2]);
});

test('a slow alternate does not delay another requested family', async () => {
  let start!: () => void;
  let release!: (bytes: ArrayBuffer) => void;
  const started = new Promise<void>(resolve => { start = resolve; });
  const slow = new Promise<ArrayBuffer>(resolve => { release = resolve; });
  const other = mock(async () => Uint8Array.of(1).buffer);
  const source = createRustMeasureSource({
    engine: { registerFont: bytes => bytes[0]!, clearFonts() {} },
    bundled: {
      resolve(family) {
        if (family === 'Slow') return () => { start(); return slow; };
        return family === 'Calibri' ? other : undefined;
      },
      resolveLastResort: () => async () => Uint8Array.of(2).buffer,
      isGeneralFallback: () => true,
    },
  });
  const requirements = [missing('Garden', ['Slow']), regular];
  const preparing = source.prepareFontRequirements(requirements);
  await started;
  try {
    expect(other).toHaveBeenCalledTimes(1);
    expect(source.measurementConfigForRequirements(requirements)).toBeUndefined();
  } finally {
    release(Uint8Array.of(3).buffer);
    await preparing;
  }
  expect(source.measurementConfigForRequirements(requirements)?.fontChains['garden|0|0']).toEqual([3, 2]);
});

test('an alternate that is missing itself is not replaced by its own alternate', () => silently(async () => {
  const zeta = face('Zeta', 71, 72, 73);
  const { head } = await drawnWith([missing('Alpha', ['Mid']), missing('Mid', ['Zeta']), missing('Zulu', ['Mid'])], [zeta]);
  const plain = (await drawnWith([missing('Alpha')])).head('alpha|0|0');
  expect(head('mid|0|0').bytes).toEqual(new Uint8Array(zeta.data));
  expect(head('alpha|0|0').bytes).toEqual(plain.bytes);
  expect(head('zulu|0|0').bytes).toEqual(plain.bytes);
}));

test('the paragraph mark face is not taken from a family only used as an alternate', () => silently(async () => {
  expect((await drawnWith([regular])).chains[PARAGRAPH_MARK_FACE]).toBeDefined();
  expect((await drawnWith([missing('Garden', ['Calibri'])])).chains[PARAGRAPH_MARK_FACE]).toBeUndefined();
}));

test('coverage of a family drawn with an alternate is judged on the faces of the alternate', () => silently(async () => {
  const garden = { ...missing('Garden', ['Calibri']), characters: ['a'] };
  const { source } = await drawnWith([garden]);
  const covers = source.coverageCheck([garden]);
  expect(covers([{ ...garden, characters: ['a', 'é'] }])).toBe(true);
  expect(covers([missing('Willow', ['Calibri'])])).toBe(false);
}));

test('an alternate that fails to load is tried again', () => silently(async () => {
  let fail = true;
  const load = async () => {
    if (fail) throw new Error('offline');
    return Uint8Array.of(81, 82, 83).buffer;
  };
  const lastResort = async () => Uint8Array.of(91, 92, 93).buffer;
  const source = createRustMeasureSource({
    engine: { registerFont: (bytes) => bytes[0]!, clearFonts() {} },
    bundled: {
      resolve: (family) => family === 'Orchard' ? load : undefined, resolveLastResort: () => lastResort,
      isGeneralFallback: () => true,
    },
  });
  const garden = missing('Garden', ['Orchard']);
  await source.prepareFontRequirements([garden]);
  expect(source.measurementConfigForRequirements([garden])?.fontChains).toEqual({ [garden.key]: [91] });
  fail = false;
  await Promise.resolve();
  await source.prepareFontRequirements([garden]);
  expect(source.measurementConfigForRequirements([garden])?.fontChains).toEqual({ [garden.key]: [81, 91] });
}));
