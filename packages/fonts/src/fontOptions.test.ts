import { afterEach, expect, spyOn, test } from 'bun:test';
import {
  configureFonts, FontOptionsError, normalizeFontOptions, toFontWorkerOptions,
  type FontDefinition, type FontOptions, type FontOptionsErrorCode, type FontPack, type FontProvider,
} from './index';
import { resetFontOptionsForTests } from './fontOptions';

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

test('rejects invalid configurations without changing previous defaults', () => {
  configureFonts({ fontSource: 'bundled', fonts: [{ family: 'Arial', src: './arial.ttf' }] });
  const before = normalizeFontOptions({});
  expectFontError(() => configureFonts({ fontSource: 'backstop', fontLoading: 'preload' }),
    'InvalidFontOptions', 'fonts[0].src');
  expectFontError(() => configureFonts({ fontSource: { bundled: { profile: 'lean' } }, fonts: [] }),
    'UnsupportedProfile', 'fontSource.bundled.profile');
  expect(normalizeFontOptions({})).toEqual(before);
});

const invalidOptions: [string, unknown, string][] = [
  ['unknown source', { fontSource: 'unknown' }, 'fontSource'],
  ['extra source key', { fontSource: { bundled: {}, other: true } }, 'fontSource.other'],
  ['non-object bundled value', { fontSource: { bundled: [] } }, 'fontSource.bundled'],
  ['incomplete provider', { fontSource: { resolve() {}, resolveLastResort() {} } }, 'fontSource'],
  ['unknown pack', { fontSource: { bundled: { packs: ['international'] } } }, 'packs[0]'],
  ['duplicate pack', { fontSource: { bundled: { packs: ['latin', 'latin'] } } }, 'packs[1]'],
  ['unknown profile', { fontSource: { bundled: { profile: 'custom' } } }, 'profile'],
  ['invalid base URL', { fontSource: { bundled: { baseUrl: 7 } } }, 'baseUrl'],
  ['invalid loading', { fontLoading: null }, 'fontLoading'],
  ['non-array fonts', { fonts: {} }, 'fonts'],
  ['blank family', { fonts: [{ ...arial, family: ' \u2003 ' }] }, 'fonts[0].family'],
  ['both src and data', { fonts: [{ ...arial, src: './arial.ttf' }] }, 'fonts[0]'],
  ['neither src nor data', { fonts: [{ family: 'Arial' }] }, 'fonts[0]'],
  ['invalid src', { fonts: [{ family: 'Arial', src: 7 }] }, 'fonts[0].src'],
  ['invalid data', { fonts: [{ family: 'Arial', data: new Int8Array(1) }] }, 'fonts[0].data'],
  ['fractional weight', { fonts: [{ ...arial, weight: 599.5 }] }, 'fonts[0].weight'],
  ['out-of-range weight', { fonts: [{ ...arial, weight: 1001 }] }, 'fonts[0].weight'],
  ['invalid style', { fonts: [{ ...arial, style: 'oblique' }] }, 'fonts[0].style'],
  ['duplicate face', { fonts: [arial, { ...arial, family: ' arial ', weight: 599 }] }, 'fonts[1].key'],
  ['backstop with src', { fontSource: 'backstop', fonts: [{ family: 'Arial', src: './arial.ttf' }] }, 'fonts[0].src'],
];

test.each(invalidOptions)('rejects %s', (_name, options, field) => {
  expectFontError(() => normalizeFontOptions({ options: options as FontOptions }), 'InvalidFontOptions', field);
});

test('rejects Google fonts outside a browser and accepts backstop data faces', () => {
  expectFontError(() => normalizeFontOptions({ options: { fontSource: 'google' }, browser: false }),
    'UnsupportedSource', 'fontSource');
  expect(normalizeFontOptions({ options: { fontSource: 'backstop', fonts: [arial] }, browser: false }))
    .toMatchObject({ source: { kind: 'backstop' }, faces: [{ family: 'Arial', data: arial.data }] });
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

test('projects provider options to structured-cloneable options with owned bytes', () => {
  const provider: FontProvider = {
    resolve: () => undefined,
    resolveFamily: () => undefined,
    resolveScriptFallback: () => undefined,
    resolveLastResort: () => async () => new ArrayBuffer(0),
  };
  const backing = new Uint8Array([0, 7, 8, 0]);
  const buffer = new Uint8Array([9]).buffer;
  const env = normalizeFontOptions({ options: { fontSource: provider, fonts: [
    { family: 'Arial', data: backing.subarray(1, 3) },
    { family: 'Georgia', data: buffer },
    { family: 'Courier', src: new URL('https://example.test/courier.ttf') },
  ] } });
  const worker = toFontWorkerOptions(env);
  expect(env.source).toEqual({ kind: 'provider', provider });
  expect(worker.source).toEqual({ kind: 'provider' });
  expectNoFunction(worker);
  expect(structuredClone(worker)).toEqual(worker);
  expect(worker.faces[2].src).toBe('https://example.test/courier.ttf');

  const [offsetFace, bufferFace] = worker.faces;
  expect(offsetFace.data).toBeInstanceOf(ArrayBuffer);
  expect(offsetFace.data).not.toBe(backing.buffer);
  expect(bufferFace.data).not.toBe(buffer);
  backing.fill(0);
  new Uint8Array(buffer).fill(0);
  expect(Array.from(new Uint8Array(offsetFace.data!))).toEqual([7, 8]);
  expect(Array.from(new Uint8Array(bufferFace.data!))).toEqual([9]);
});
