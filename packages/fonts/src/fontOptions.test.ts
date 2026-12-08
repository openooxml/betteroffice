import { afterEach, expect, spyOn, test } from 'bun:test';
import { runInNewContext } from 'node:vm';
import {
  configureFonts, type FontDefinition, type FontOptions, type FontPack, type FontProvider, type FontSource,
} from './index';
import {
  FontOptionsError, normalizeFontOptions, resetFontOptionsForTests, toFontWorkerOptions,
  type FontEnvironment, type FontOptionsErrorCode,
} from './fontOptions';

const arial = { family: 'Arial', data: new ArrayBuffer(1) };

afterEach(resetFontOptionsForTests);

function expectFontError(action: () => void, code: FontOptionsErrorCode, field: string): void {
  try {
    action();
  } catch (error) {
    if (!(error instanceof FontOptionsError)) throw error;
    expect(error.code).toBe(code);
    expect(error.message).toContain(field);
    return;
  }
  throw new Error(`Expected ${code} for ${field}`);
}

test('resolves defaults, configuration, aliases, and options per field', () => {
  const defaults = normalizeFontOptions({});
  expect(defaults).toEqual({
    source: { kind: 'bundled', packs: ['latin', 'intl', 'cjk'], profile: 'full' },
    loading: 'on-demand',
    faces: [],
  });
  configureFonts({ fontSource: 'google', fontLoading: 'preload', fonts: [arial] });
  const input = {
    aliases: { fontSource: 'backstop', fontLoading: 'on-demand', fonts: [{ ...arial, family: 'Alias' }] },
    aliasNames: { fontSource: 'oldSource', fontLoading: 'oldLoading', fonts: 'oldFaces' },
  } satisfies Parameters<typeof normalizeFontOptions>[0];

  expect(normalizeFontOptions({})).toMatchObject({
    source: { kind: 'google' }, loading: 'preload', faces: [{ family: 'Arial' }],
  });
  expect(normalizeFontOptions(input)).toMatchObject({
    source: { kind: 'backstop' }, loading: 'on-demand', faces: [{ family: 'Alias' }],
  });
  expect(normalizeFontOptions({ ...input, options: { fontSource: 'bundled', fontLoading: 'preload', fonts: [] } }))
    .toEqual({ ...defaults, loading: 'preload' });
  expect(normalizeFontOptions({ options: { fonts: [] }, aliases: { fontLoading: 'on-demand' } })).toEqual({
    source: { kind: 'google' }, loading: 'on-demand', faces: [],
  });
  expect(normalizeFontOptions({ options: { fontLoading: 'on-demand' } }).loading).toBe('on-demand');
  expect(defaults.loading).toBe('on-demand');
});

test('accepts readonly fonts in options and aliases', () => {
  const fonts: readonly FontDefinition[] = [{ ...arial, weight: 600 }];
  const expected = [{ family: 'Arial', weight: 600, bold: true }];

  expect(normalizeFontOptions({ options: { fonts } }).faces).toMatchObject(expected);
  expect(normalizeFontOptions({ aliases: { fonts } }).faces).toMatchObject(expected);
});

test('snapshots configured arrays and replaces fontSource as a whole', () => {
  const packs: FontPack[] = ['cjk', 'latin'];
  const fonts: FontDefinition[] = [{ ...arial }];
  const baseUrl = new URL('https://example.test/fonts/');
  configureFonts({ fontSource: { bundled: { packs, baseUrl } }, fontLoading: 'preload', fonts });
  packs.reverse();
  fonts[0].family = 'Changed';
  fonts.length = 0;
  baseUrl.pathname = '/changed/';

  const configured = normalizeFontOptions({});
  expect(configured).toMatchObject({
    source: { kind: 'bundled', packs: ['cjk', 'latin'], profile: 'full', baseUrl: 'https://example.test/fonts/' },
    loading: 'preload', faces: [{ family: 'Arial' }],
  });
  if (configured.source.kind === 'bundled') configured.source.packs.length = 0;
  configured.faces[0].family = 'Changed';
  expect(normalizeFontOptions({})).toMatchObject({
    source: { packs: ['cjk', 'latin'] }, faces: [{ family: 'Arial' }],
  });

  configureFonts({ fontSource: { bundled: { packs: [] } }, fontLoading: undefined });
  expect(normalizeFontOptions({})).toMatchObject({ loading: 'preload', faces: [{ family: 'Arial' }] });
  expect(normalizeFontOptions({}).source).toEqual({ kind: 'bundled', packs: [], profile: 'full' });
  expect(normalizeFontOptions({ options: { fontSource: { bundled: { baseUrl: '../fonts' } } } }).source)
    .toEqual({ kind: 'bundled', packs: ['latin', 'intl', 'cjk'], profile: 'full', baseUrl: '../fonts' });
});

test('configuration owns exactly the bytes of each input face', () => {
  const backing = new Uint8Array([0, 7, 8, 0]);
  const buffer = new Uint8Array([9]).buffer;
  configureFonts({ fonts: [
    { family: 'Arial', data: backing.subarray(1, 3) },
    { family: 'Georgia', data: buffer },
  ] });
  backing.fill(0);
  new Uint8Array(buffer).fill(0);

  const { faces } = normalizeFontOptions({});
  for (const [index, expected] of [[7, 8], [9]].entries()) {
    const data = faces[index].data as Uint8Array;
    expect(data).toBeInstanceOf(Uint8Array);
    expect(data.buffer).toBeInstanceOf(ArrayBuffer);
    expect(data.byteOffset).toBe(0);
    expect(data.buffer.byteLength).toBe(expected.length);
    expect([...data]).toEqual(expected);
  }
});

test('each normalization owns its copy of configured bytes', () => {
  configureFonts({ fonts: [{ family: 'Arial', data: new Uint8Array([7, 8]) }] });
  const first = normalizeFontOptions({}).faces[0].data as Uint8Array;
  const second = normalizeFontOptions({}).faces[0].data as Uint8Array;
  first.fill(0);

  expect(second.buffer).not.toBe(first.buffer);
  expect([...second]).toEqual([7, 8]);
  expect(normalizeFontOptions({}).faces[0].data).toEqual(new Uint8Array([7, 8]));
});

test('keeps the original byte references in explicit options and aliases', () => {
  const view = new Uint8Array([0, 7, 8, 0]).subarray(1, 3);
  const fonts = [arial, { family: 'Georgia', data: view }];
  for (const input of [{ options: { fonts } }, { aliases: { fonts } }]) {
    const { faces } = normalizeFontOptions(input);
    expect(faces[0].data).toBe(arial.data);
    expect(faces[1].data).toBe(view);
  }
});

test('rejects invalid configurations without changing previous defaults', () => {
  configureFonts({ fontSource: 'bundled', fonts: [{ family: 'Arial', src: './arial.ttf' }] });
  const before = normalizeFontOptions({});
  expectFontError(() => configureFonts({ fontSource: 'backstop', fontLoading: 'preload' }),
    'InvalidFontOptions', 'fonts[0].src');
  expectFontError(() => configureFonts({ fontSource: { bundled: { profile: 'lean' } }, fonts: [] }),
    'UnsupportedProfile', 'fontSource.bundled.profile');
  expect(normalizeFontOptions({})).toEqual(before);
});

test('rejects configuration with inherited options without changing defaults', () => {
  const before = normalizeFontOptions({});
  expectFontError(() => configureFonts(Object.create({ fontSource: 'backstop' })), 'InvalidFontOptions', 'options');
  expect(normalizeFontOptions({})).toEqual(before);
});

const invalidOptions: [string, unknown, string][] = [
  ['unknown source', { fontSource: 'unknown' }, 'fontSource'],
  ['extra source key', { fontSource: { bundled: {}, other: true } }, 'fontSource.other'],
  ['non-object bundled value', { fontSource: { bundled: [] } }, 'fontSource.bundled'],
  ['non-plain source', { fontSource: Object.setPrototypeOf({ bundled: {} }, {}) }, 'fontSource'],
  ['non-plain bundled value', { fontSource: { bundled: Object.create({}) } }, 'fontSource.bundled'],
  ['extra bundled key', { fontSource: { bundled: { other: true } } }, 'fontSource.bundled.other'],
  ['incomplete provider', { fontSource: { resolve() {}, resolveLastResort() {} } }, 'fontSource'],
  ['unknown pack', { fontSource: { bundled: { packs: ['international'] } } }, 'packs[0]'],
  ['duplicate pack', { fontSource: { bundled: { packs: ['latin', 'latin'] } } }, 'packs[1]'],
  ['unknown profile', { fontSource: { bundled: { profile: 'custom' } } }, 'profile'],
  ['invalid base URL', { fontSource: { bundled: { baseUrl: 7 } } }, 'baseUrl'],
  ['empty base URL', { fontSource: { bundled: { baseUrl: '' } } }, 'baseUrl'],
  ['whitespace-only base URL', { fontSource: { bundled: { baseUrl: ' \u2003\t' } } }, 'baseUrl'],
  ['invalid loading', { fontLoading: null }, 'fontLoading'],
  ['non-array fonts', { fonts: {} }, 'fonts'],
  ['blank family', { fonts: [{ ...arial, family: ' \u2003 ' }] }, 'fonts[0].family'],
  ['both src and data', { fonts: [{ ...arial, src: './arial.ttf' }] }, 'fonts[0]'],
  ['neither src nor data', { fonts: [{ family: 'Arial' }] }, 'fonts[0]'],
  ['invalid src', { fonts: [{ family: 'Arial', src: 7 }] }, 'fonts[0].src'],
  ['URL prototype as src', { fonts: [{ family: 'Arial', src: URL.prototype }] }, 'fonts[0].src'],
  ['empty src', { fonts: [{ family: 'Arial', src: '' }] }, 'fonts[0].src'],
  ['whitespace-only src', { fonts: [{ family: 'Arial', src: ' \u0085\t' }] }, 'fonts[0].src'],
  ['invalid data', { fonts: [{ family: 'Arial', data: new Int8Array(1) }] }, 'fonts[0].data'],
  ['fractional weight', { fonts: [{ ...arial, weight: 1.5 }] }, 'fonts[0].weight'],
  ['zero weight', { fonts: [{ ...arial, weight: 0 }] }, 'fonts[0].weight'],
  ['negative weight', { fonts: [{ ...arial, weight: -1 }] }, 'fonts[0].weight'],
  ['NaN weight', { fonts: [{ ...arial, weight: NaN }] }, 'fonts[0].weight'],
  ['out-of-range weight', { fonts: [{ ...arial, weight: 1001 }] }, 'fonts[0].weight'],
  ['invalid style', { fonts: [{ ...arial, style: 'oblique' }] }, 'fonts[0].style'],
  ['duplicate face', { fonts: [arial, { ...arial, family: ' arial ', weight: 599 }] }, 'fonts[1].key'],
  ['duplicate bold faces', { fonts: [{ ...arial, weight: 600 }, { ...arial, weight: 700 }] }, 'fonts[1].key'],
  ['backstop with src', { fontSource: 'backstop', fonts: [{ family: 'Arial', src: './arial.ttf' }] }, 'fonts[0].src'],
];

test.each(invalidOptions)('rejects %s', (_name, options, field) => {
  expectFontError(() => normalizeFontOptions({ options: options as FontOptions }), 'InvalidFontOptions', field);
});

test.each(['options', 'aliases'] as const)('rejects non-plain %s', (field) => {
  for (const value of ['bundled', [], Object.create({}), null]) {
    expectFontError(() => normalizeFontOptions({ [field]: value as FontOptions }), 'InvalidFontOptions', field);
  }
});

test('accepts null-prototype options, aliases, and bundled source objects', () => {
  const bundled = Object.setPrototypeOf({ packs: ['cjk'] as FontPack[] }, null);
  const fontSource = Object.setPrototypeOf({ bundled }, null);
  const options = Object.setPrototypeOf({ fontSource }, null);
  const aliases = Object.setPrototypeOf({ fonts: [arial] }, null);
  expect(normalizeFontOptions({ options, aliases })).toMatchObject({
    source: { kind: 'bundled', packs: ['cjk'], profile: 'full' }, faces: [{ family: 'Arial' }],
  });
});

test('accepts foreign plain options and bundled source objects', () => {
  const options: FontOptions = runInNewContext('({ fontSource: { bundled: { packs: ["cjk"] } } })');
  const source: FontEnvironment['source'] = { kind: 'bundled', packs: ['cjk'], profile: 'full' };
  expect(normalizeFontOptions({ options }).source).toEqual(source);
  configureFonts(options);
  expect(normalizeFontOptions({}).source).toEqual(source);
});

test('reports throwing option accessors as invalid options', () => {
  const thrown = Proxy.revocable({}, {});
  thrown.revoke();
  const options = { get fontSource(): FontSource { throw thrown.proxy; } };
  expectFontError(() => configureFonts(options), 'InvalidFontOptions', 'options');
  expectFontError(() => normalizeFontOptions({ options }), 'InvalidFontOptions', 'options');
  expectFontError(() => normalizeFontOptions({ get options(): FontOptions { throw new Error('unreadable'); } }),
    'InvalidFontOptions', 'options');
});

test('rejects detached buffers and views during validation', () => {
  const buffer = new ArrayBuffer(4);
  const view = new Uint8Array(buffer, 1, 2);
  structuredClone(buffer, { transfer: [buffer] });

  for (const data of [buffer, view]) {
    const options = { fonts: [{ family: 'Arial', data }] };
    expectFontError(() => normalizeFontOptions({ options }), 'InvalidFontOptions', 'fonts[0].data');
    expectFontError(() => configureFonts(options), 'InvalidFontOptions', 'fonts[0].data');
  }
});

test('rejects empty and forged font data during validation', () => {
  for (const data of [
    new ArrayBuffer(0), new Uint8Array(0), ArrayBuffer.prototype,
    { [Symbol.toStringTag]: 'Uint8Array' }, { [Symbol.toStringTag]: 'ArrayBuffer' },
  ]) {
    const options = { fonts: [{ family: 'Arial', data }] } as FontOptions;
    expectFontError(() => normalizeFontOptions({ options }), 'InvalidFontOptions', 'fonts[0].data');
    expectFontError(() => configureFonts(options), 'InvalidFontOptions', 'fonts[0].data');
  }
});

test.skipIf(!('resize' in ArrayBuffer.prototype))('rejects an out-of-bounds view over a shrunk buffer', () => {
  const buffer = Reflect.construct(ArrayBuffer, [4, { maxByteLength: 4 }]) as ArrayBuffer & { resize(size: number): void };
  const data = new Uint8Array(buffer, 2, 2);
  buffer.resize(1);

  const options = { fonts: [{ family: 'Arial', data }] };
  expectFontError(() => normalizeFontOptions({ options }), 'InvalidFontOptions', 'fonts[0].data');
  expectFontError(() => configureFonts(options), 'InvalidFontOptions', 'fonts[0].data');
});

test('accepts foreign buffers and offset views and copies them for workers', () => {
  const buffer: ArrayBuffer = runInNewContext('new Uint8Array([7, 8]).buffer');
  const view: Uint8Array = runInNewContext('new Uint8Array([0, 9, 0]).subarray(1, 2)');
  expect(buffer instanceof ArrayBuffer).toBe(false);
  expect(view instanceof Uint8Array).toBe(false);
  const env = normalizeFontOptions({ options: { fonts: [
    { ...arial, data: buffer }, { family: 'Georgia', data: view },
  ] } });
  expect(env.faces[0].data).toBe(buffer);
  expect(env.faces[1].data).toBe(view);
  const worker = toFontWorkerOptions(env);
  expect([...new Uint8Array(worker.faces[0].data!)]).toEqual([7, 8]);
  expect([...new Uint8Array(worker.faces[1].data!)]).toEqual([9]);
});

test('uses href from a URL-tagged object for src and baseUrl', () => {
  const url = { [Symbol.toStringTag]: 'URL', href: 'https://example.test/fonts/' } as unknown as URL;
  expect(normalizeFontOptions({ options: {
    fontSource: { bundled: { baseUrl: url } }, fonts: [{ family: 'Arial', src: url }],
  } })).toMatchObject({ source: { baseUrl: url.href }, faces: [{ src: url.href }] });
});

test('rejects Google fonts outside a browser and accepts backstop data faces', () => {
  expectFontError(() => normalizeFontOptions({ options: { fontSource: 'google' }, browser: false }),
    'UnsupportedSource', 'fontSource');
  expect(normalizeFontOptions({ options: { fontSource: 'backstop', fonts: [arial] }, browser: false }))
    .toMatchObject({ source: { kind: 'backstop' }, faces: [{ family: 'Arial', data: arial.data }] });
});

test('retains the BOM while trimming Unicode White_Space from family names', () => {
  const family = '\uFEFFArial\uFEFF';
  const { faces } = normalizeFontOptions({ options: { fonts: [{ ...arial, family: `\u0085${family}\u2003` }] } });
  expect(faces[0]).toMatchObject({ family, key: '\uFEFFarial\uFEFF|false|false' });
});

test('accepts boundary weights and distinct italic slots', () => {
  const { faces } = normalizeFontOptions({ options: { fonts: [
    { ...arial, weight: 1 }, { ...arial, weight: 1, style: 'italic' }, { ...arial, weight: 1000 },
  ] } });
  expect(faces.map(({ weight, key }) => [weight, key])).toEqual([
    [1, 'arial|false|false'], [1, 'arial|false|true'], [1000, 'arial|true|false'],
  ]);
});

test('normalizes family keys, weights, and styles', () => {
  const { faces } = normalizeFontOptions({ options: { fonts: [
    { ...arial, family: '\u0085A\u030Angstro\u0308m\u2003', weight: 599 },
    { ...arial, family: 'Ångström', weight: 600 },
    { ...arial, family: 'ångström', weight: 'normal' },
    { ...arial, weight: 'bold', style: 'italic' },
    { ...arial },
  ] } });
  expect(faces).toMatchObject([
    { family: 'A\u030Angstro\u0308m', weight: 599, bold: false, italic: false, style: 'normal' },
    { family: 'Ångström', weight: 600, bold: true, italic: false, style: 'normal' },
    { family: 'ångström', weight: 400, bold: false, italic: false, style: 'normal' },
    { family: 'Arial', weight: 700, bold: true, italic: true, style: 'italic' },
    { family: 'Arial', weight: 400, bold: false, italic: false, style: 'normal' },
  ]);
  expect(new Set(faces.map(({ key }) => key)).size).toBe(faces.length);
  expectFontError(() => normalizeFontOptions({ options: { fonts: [
    { ...arial, family: 'A\u030ANGSTRO\u0308M' },
    { ...arial, family: 'ÅngstrÖm' },
  ] } }), 'InvalidFontOptions', 'fonts[1].key');
});

test('warns once per alias name in development, even when the new prop wins', () => {
  const previous = process.env.NODE_ENV;
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const input = {
    options: { fontSource: 'bundled' },
    aliases: { fontSource: 'backstop', fontLoading: 'preload' },
    aliasNames: { fontSource: 'legacySource', fontLoading: 'legacyLoad' },
  } satisfies Parameters<typeof normalizeFontOptions>[0];
  try {
    process.env.NODE_ENV = 'production';
    normalizeFontOptions(input);
    expect(warn).not.toHaveBeenCalled();

    process.env.NODE_ENV = 'development';
    normalizeFontOptions(input);
    normalizeFontOptions(input);
    expect(warn.mock.calls).toEqual([
      ['legacySource is deprecated; use fontSource (fontSource wins when both are given)'],
      ['legacyLoad is deprecated; use fontLoading'],
    ]);
  } finally {
    warn.mockRestore();
    if (previous === undefined) delete process.env.NODE_ENV;
    else process.env.NODE_ENV = previous;
  }
});

function expectNoFunction(value: unknown): void {
  expect(typeof value).not.toBe('function');
  if (value !== null && typeof value === 'object') {
    for (const child of Object.values(value)) expectNoFunction(child);
  }
}

class TestFontProvider implements FontProvider {
  resolve() { return undefined; }
  resolveFamily() { return undefined; }
  resolveScriptFallback() { return undefined; }
  resolveLastResort() { return async () => new ArrayBuffer(0); }
}

test('accepts a provider instance with a function and an undefined optional method', () => {
  const provider = Object.assign(new TestFontProvider(), {
    resolveBaseLatin: () => undefined, resolveGlyphFallback: undefined,
  });
  const { source } = normalizeFontOptions({ options: { fontSource: provider } });
  expect(source.kind).toBe('provider');
  if (source.kind === 'provider') expect(source.provider).toBe(provider);
});

test.each(['resolveBaseLatin', 'resolveGlyphFallback', 'resolveLightVariant'] as const)(
  'rejects a non-function inherited %s on a provider', (method) => {
    const fontSource: FontProvider = Object.create(Object.assign(new TestFontProvider(), { [method]: null }));
    expectFontError(() => normalizeFontOptions({ options: { fontSource } }),
      'InvalidFontOptions', `fontSource.${method}`);
  },
);

test('projects provider options to structured-cloneable options with owned bytes', () => {
  const provider = new TestFontProvider();
  const backing = new Uint8Array([0, 7, 8, 0]);
  const buffer = new Uint8Array([9]).buffer;
  const env = normalizeFontOptions({ options: { fontSource: provider, fonts: [
    { family: 'Arial', data: backing.subarray(1, 3) },
    { family: 'Georgia', data: buffer },
    { family: 'Courier', src: new URL('https://example.test/courier.ttf') },
  ] } });
  const worker = toFontWorkerOptions({ ...env, faces: env.faces.map((face) => ({ ...face, extra: () => {} })) });
  expect(env.source).toEqual({ kind: 'provider', provider });
  expect(worker.source).toEqual({ kind: 'provider' });
  expectNoFunction(worker);
  expect(structuredClone(worker)).toEqual(worker);
  expect(worker.faces[2]).toEqual({
    family: 'Courier', key: 'courier|false|false', bold: false, italic: false, weight: 400, style: 'normal',
    src: 'https://example.test/courier.ttf',
  });

  const [offsetFace, bufferFace] = worker.faces;
  expect(offsetFace.data).toBeInstanceOf(ArrayBuffer);
  expect(offsetFace.data).not.toBe(backing.buffer);
  expect(bufferFace.data).not.toBe(buffer);
  backing.fill(0);
  new Uint8Array(buffer).fill(0);
  expect(Array.from(new Uint8Array(offsetFace.data!))).toEqual([7, 8]);
  expect(Array.from(new Uint8Array(bufferFace.data!))).toEqual([9]);
});

test('projects a shared offset view to an owned ArrayBuffer with exactly the view bytes', () => {
  if (typeof SharedArrayBuffer !== 'undefined') {
    const backing = new Uint8Array(new SharedArrayBuffer(4));
    backing.set([0, 7, 8, 0]);
    const data = backing.subarray(1, 3);
    const env = normalizeFontOptions({ options: { fonts: [{ family: 'Arial', data }] } });
    const projected = toFontWorkerOptions(env).faces[0].data!;
    expect(Object.getPrototypeOf(projected)).toBe(ArrayBuffer.prototype);
    expect(projected.byteLength).toBe(2);
    backing.fill(0);
    expect([...new Uint8Array(projected)]).toEqual([7, 8]);

    const options = { fonts: [{ family: 'Arial', data: backing.buffer }] };
    expectFontError(() => normalizeFontOptions({ options: options as unknown as FontOptions }),
      'InvalidFontOptions', 'fonts[0].data');
  }
});

test('projects built-in sources to cloneable fields', () => {
  const sources: FontSource[] = [
    { bundled: { packs: ['latin'], baseUrl: new URL('https://example.test/fonts/') } }, 'google', 'backstop',
  ];
  for (const fontSource of sources) {
    const env = normalizeFontOptions({ options: { fontSource } });
    const source = { ...env.source, extra: () => {} };
    const worker = toFontWorkerOptions({ ...env, source });
    expect(worker.source).toEqual(env.source);
    expect(structuredClone(worker)).toEqual(worker);
  }
});
