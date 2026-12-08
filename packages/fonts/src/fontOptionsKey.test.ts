import { afterEach, expect, spyOn, test } from 'bun:test';
import {
  configureFonts, fontOptionsKey, normalizeFontOptions, resetFontOptionsForTests,
  type FontDefinition, type FontEnvironment, type FontOptions, type FontProvider,
} from './fontOptions';

afterEach(resetFontOptionsForTests);

function key(options?: FontOptions, aliases?: Record<string, unknown>): string {
  return fontOptionsKey({ environment: normalizeFontOptions({ options }), aliases });
}

const aliasCases: [string, Record<string, unknown>, Record<string, unknown>, boolean][] = [
  ['inline functions by presence', { loadFontFace: () => 1 }, { loadFontFace: () => 2 }, true],
  ['missing functions', { loadFontFace: () => 1 }, {}, false],
  ['functions and booleans', { loadFontFace: () => 1 }, { loadFontFace: true }, false],
  ['equal JSON', { remoteFonts: { mode: 'off' } }, { remoteFonts: { mode: 'off' } }, true],
  ['changed JSON', { remoteFonts: { mode: 'off' } }, { remoteFonts: { mode: 'google' } }, false],
  ['toJSON', { remoteFonts: { toJSON: () => ({ mode: 'off' }) } }, { remoteFonts: { mode: 'off' } }, true],
  ['nested functions', { remoteFonts: { callback: () => 1 } }, { remoteFonts: {} }, true],
  ['sorted names', { remoteFonts: {}, defaultFonts: true }, { defaultFonts: true, remoteFonts: {} }, true],
  ['undefined aliases', { remoteFonts: undefined }, {}, true],
  ['inherited aliases', Object.create({ defaultFonts: true }), {}, true],
];

test.each(aliasCases)('keys %s', (_name, first, second, equal) => {
  expect(key(undefined, first) === key(undefined, second)).toBe(equal);
});

const cyclic: { self?: unknown } = {};
cyclic.self = cyclic;
const unreadableAliases: [string, Record<string, unknown>][] = [
  ['throwing getter', { get remoteFonts() { throw new Error('unreadable'); } }],
  ['throwing toJSON', { remoteFonts: { toJSON() { throw new Error('unreadable'); } } }],
  ['cycle', { remoteFonts: cyclic }],
  ['BigInt', { remoteFonts: 1n }],
  ['throwing ownKeys', new Proxy({}, { ownKeys() { throw new Error('unreadable'); } })],
];

test.each(unreadableAliases)('keys a %s without throwing', (_name, aliases) => {
  const result = key(undefined, aliases);
  expect(typeof result).toBe('string');
  expect(result).toBe(key(undefined, aliases));
  expect(result).not.toBe(key());
});

const srcFace: Extract<FontDefinition, { src: string | URL }> = {
  family: 'Arial', weight: 400, style: 'normal', src: './arial.ttf',
};
const faceChanges: [string, Partial<typeof srcFace>][] = [
  ['family', { family: 'Georgia' }], ['weight', { weight: 500 }],
  ['style', { style: 'italic' }], ['src', { src: './other.ttf' }],
];

test.each(faceChanges)('keys the face %s', (_name, change) => {
  expect(key({ fonts: [{ ...srcFace, ...change }] })).not.toBe(key({ fonts: [srcFace] }));
});

const dataKinds: [string, (bytes: number[]) => Uint8Array | ArrayBuffer][] = [
  ['Uint8Array', (bytes) => new Uint8Array(bytes)],
  ['ArrayBuffer', (bytes) => new Uint8Array(bytes).buffer],
];

test.each(dataKinds)('keys %s face and legacy bytes by reference', (_name, bytes) => {
  const faceKey = (data: Uint8Array | ArrayBuffer) => key({ fonts: [{ family: 'Arial', data }] });
  const aliasKey = (data: Uint8Array | ArrayBuffer) => key(undefined, { fonts: [{ family: 'Arial', bytes: data }] });
  const original = bytes([7, 8]);
  for (const dataKey of [faceKey, aliasKey]) {
    expect(dataKey(original)).toBe(dataKey(original));
    expect(dataKey(original)).not.toBe(dataKey(bytes([7, 8])));
    expect(dataKey(original)).not.toBe(dataKey(bytes([7])));
  }
  expect(key(undefined, { fonts: [original, null] })).not.toBe(key(undefined, { fonts: [null, original] }));
  expect(key(undefined, { fonts: { callback: () => 1, bytes: original } }))
    .toBe(key(undefined, { fonts: { bytes: original } }));
});

test.skipIf(!('resize' in ArrayBuffer.prototype))('keys byte length for the same buffer', () => {
  const data = Reflect.construct(ArrayBuffer, [4, { maxByteLength: 4 }]) as ArrayBuffer & { resize(size: number): void };
  const options = { fonts: [{ family: 'Arial', data }] };
  const aliases = { fonts: [{ family: 'Arial', bytes: data }] };
  const original = [key(options), key(undefined, aliases)];
  data.resize(2);
  expect(key(options)).not.toBe(original[0]);
  expect(key(undefined, aliases)).not.toBe(original[1]);
});

test('keys providers by reference', () => {
  const provider = {
    resolve() { return undefined; }, resolveFamily() { return undefined; },
    resolveScriptFallback() { return undefined; },
    resolveLastResort() { return async () => new ArrayBuffer(0); },
  } satisfies FontProvider;
  expect(key({ fontSource: provider })).toBe(key({ fontSource: provider }));
  expect(key({ fontSource: provider })).not.toBe(key({ fontSource: { ...provider } }));
});

test('keys configured defaults across copies of face data', () => {
  const before = key();
  const options = { fonts: [{ family: 'Arial', data: new Uint8Array([7, 8]) }] };
  configureFonts(options);
  const first = key();
  expect(first).not.toBe(before);
  expect(first).toBe(key());
  expect(first).toBe(key(options));
});

const source = { kind: 'bundled', packs: ['latin', 'intl', 'cjk'], profile: 'full' } satisfies FontEnvironment['source'];
const bundled: FontEnvironment = { source, loading: 'on-demand', faces: [] };
const environmentChanges: [string, FontEnvironment][] = [
  ['google source', normalizeFontOptions({ options: { fontSource: 'google' } })],
  ['backstop source', normalizeFontOptions({ options: { fontSource: 'backstop' } })],
  ['packs', { ...bundled, source: { ...source, packs: ['latin'] } }],
  ['profile', { ...bundled, source: { ...source, profile: 'lean' } as unknown as FontEnvironment['source'] }],
  ['baseUrl', { ...bundled, source: { ...source, baseUrl: '/fonts' } }],
  ['loading', { ...bundled, loading: 'preload' }],
];

test.each(environmentChanges)('keys %s', (_name, environment) => {
  expect(fontOptionsKey({ environment })).not.toBe(fontOptionsKey({ environment: bundled }));
});

test('distinguishes google and backstop sources', () => {
  expect(key({ fontSource: 'google' })).not.toBe(key({ fontSource: 'backstop' }));
});

test('does not fetch when keying font options', () => {
  const fetch = spyOn(globalThis, 'fetch').mockImplementation(() => { throw new Error('unexpected fetch'); });
  try {
    expect(typeof key({ fonts: [srcFace] }, { remoteFonts: { mode: 'google' } })).toBe('string');
    expect(fetch).not.toHaveBeenCalled();
  } finally {
    fetch.mockRestore();
  }
});
