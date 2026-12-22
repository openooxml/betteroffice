import { afterEach, expect, spyOn, test } from 'bun:test';
import {
  configureFonts, fontOptionsKey, fontPropsKey, hasConfiguredFontDefaults, normalizeFontOptions, resetFontOptionsForTests,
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
  ['non-enumerable and Symbol-valued members', {
    remoteFonts: Object.defineProperty({ mode: 'off', marker: Symbol() }, 'hidden', { value: true }),
  }, { remoteFonts: { mode: 'off' } }, true],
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

test('keys an alias when an array toJSON throws', () => {
  const original = Object.getOwnPropertyDescriptor(Array.prototype, 'toJSON');
  const aliases = {
    get remoteFonts() {
      Object.defineProperty(Array.prototype, 'toJSON', {
        configurable: true,
        value() { throw new Error('unreadable'); },
      });
      throw new Error('unreadable');
    },
  };
  let result: string;
  try {
    result = key(undefined, aliases);
  } finally {
    if (original === undefined) Reflect.deleteProperty(Array.prototype, 'toJSON');
    else Object.defineProperty(Array.prototype, 'toJSON', original);
  }
  expect(typeof result).toBe('string');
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

test('reads a nested alias getter once per key', () => {
  let reads = 0;
  const aliases = { remoteFonts: { get mode() { reads++; return 'off'; } } };
  const first = key(undefined, aliases);
  expect(reads).toBe(1);
  expect(key(undefined, aliases)).toBe(first);
  expect(reads).toBe(2);
});

test('keys the byte identity returned by a nested alias getter', () => {
  const seen: Uint8Array[] = [];
  const alias = () => ({
    get data() {
      const data = new Uint8Array([7, 8]);
      seen.push(data);
      return data;
    },
  });
  const aliasKey = (remoteFonts: { data: Uint8Array }) => key(undefined, { remoteFonts });
  const first = aliasKey(alias());
  const second = aliasKey(alias());
  expect(first).toBe(aliasKey({ data: seen[0] }));
  expect(second).toBe(aliasKey({ data: seen[1] }));
  expect(first).not.toBe(second);
});

test('keys legacy bytes by their toJSON output', () => {
  const toJSON = () => ({ type: 'Buffer', data: [7, 8] });
  const bytes = () => Object.assign(new Uint8Array([7, 8]), { toJSON });
  const aliasKey = (data: unknown) => key(undefined, { remoteFonts: { data } });
  const first = aliasKey(bytes());
  expect(first).toBe(aliasKey(bytes()));
  expect(first).toBe(aliasKey(toJSON()));
});

const aliasDataKinds: [string, () => DataView | SharedArrayBuffer][] = [
  ['DataView', () => new DataView(new ArrayBuffer(2))],
];
if (typeof SharedArrayBuffer !== 'undefined') {
  aliasDataKinds.push(['SharedArrayBuffer', () => new SharedArrayBuffer(2)]);
}

test.each(aliasDataKinds)('keys legacy %s bytes by reference', (_name, bytes) => {
  const aliasKey = (data: unknown) => key(undefined, { remoteFonts: { data } });
  const original = bytes();
  expect(aliasKey(original)).toBe(aliasKey(original));
  expect(aliasKey(original)).not.toBe(aliasKey(bytes()));
});

test.skipIf(!('resize' in ArrayBuffer.prototype))('keys byte length for the same buffer', () => {
  const data = Reflect.construct(ArrayBuffer, [4, { maxByteLength: 4 }]) as ArrayBuffer & { resize(size: number): void };
  const options = { fonts: [{ family: 'Arial', data }] };
  const aliases = { fonts: [{ family: 'Arial', bytes: data }] };
  const viewAliases = { fonts: [{ family: 'Arial', bytes: new DataView(data) }] };
  const original = [key(options), key(undefined, aliases), key(undefined, viewAliases)];
  data.resize(2);
  expect(key(options)).not.toBe(original[0]);
  expect(key(undefined, aliases)).not.toBe(original[1]);
  expect(key(undefined, viewAliases)).not.toBe(original[2]);
});

test.skipIf(typeof SharedArrayBuffer === 'undefined' || !('grow' in SharedArrayBuffer.prototype))(
  'keys byte length for the same shared buffer', () => {
    const data = Reflect.construct(SharedArrayBuffer, [2, { maxByteLength: 4 }]) as SharedArrayBuffer & {
      grow(size: number): void;
    };
    const aliases = { fonts: [{ family: 'Arial', bytes: data }] };
    const original = key(undefined, aliases);
    data.grow(4);
    expect(key(undefined, aliases)).not.toBe(original);
  },
);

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
  expect(first).not.toBe(key(options));
  const [{ data }] = normalizeFontOptions({}).faces;
  expect(first).not.toBe(key({ fonts: [{ family: 'Arial', data: data! }] }));
});

test('changes the configured key after reconfiguring mutated bytes', () => {
  const data = new Uint8Array([7, 8]);
  const options = { fonts: [{ family: 'Arial', data }] };
  configureFonts(options);
  const first = key();
  data[0] = 9;
  expect(key()).toBe(first);
  configureFonts(options);
  expect(key()).not.toBe(first);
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
  const fetch = spyOn(globalThis, 'fetch').mockImplementation(
    (() => { throw new Error('unexpected fetch'); }) as unknown as typeof globalThis.fetch,
  );
  try {
    expect(typeof key({ fonts: [srcFace] }, { remoteFonts: { mode: 'google' } })).toBe('string');
    expect(fetch).not.toHaveBeenCalled();
  } finally {
    fetch.mockRestore();
  }
});

type FontPropsComparison = [first: object, second: object, equal: boolean, verify?: () => void];
type FontPropsCase = [string, ...FontPropsComparison] | [string, () => FontPropsComparison];
const propsBytes = new Uint8Array([7, 8]);
const propsProvider = {
  resolve() { return undefined; }, resolveFamily() { return undefined; },
  resolveScriptFallback() { return undefined; },
  resolveLastResort() { return async () => new ArrayBuffer(0); },
} satisfies FontProvider;
const bundledProps = (change: Record<string, unknown> = {}) => ({
  fontSource: { bundled: { packs: ['latin', 'intl'], profile: 'full', baseUrl: new URL('https://example.test/fonts'), ...change } },
});
const dataProps = (data: ArrayBuffer | Uint8Array) => ({ fonts: [{ family: 'Georgia', data }] });

const configuredDefaultsCases: [string, boolean, (() => void)?][] = [
  ['runtime defaults', false],
  ['empty options', false, () => configureFonts({})],
  ['a custom provider', true, () => configureFonts({ fontSource: propsProvider })],
  ['a data face', true, () => configureFonts(dataProps(propsBytes))],
  ['a src face', true, () => configureFonts({ fonts: [srcFace] })],
  ['Google', true, () => configureFonts({ fontSource: 'google' })],
  ['backstop', true, () => configureFonts({ fontSource: 'backstop' })],
  ['a subset of packs', true, () => configureFonts({ fontSource: { bundled: { packs: ['latin'] } } })],
  ['a base URL', true, () => configureFonts({ fontSource: { bundled: { baseUrl: '/fonts' } } })],
  ['preload', true, () => configureFonts({ fontLoading: 'preload' })],
  ['omitted fields after configuration', true, () => {
    configureFonts({ fontLoading: 'preload' });
    configureFonts({});
  }],
  ['explicit runtime defaults', false, () => {
    configureFonts({ fontSource: 'google', fontLoading: 'preload', fonts: [srcFace] });
    configureFonts({ fontSource: 'bundled', fontLoading: 'on-demand', fonts: [] });
  }],
  ['reordered default packs', false, () => {
    configureFonts({ fontSource: 'google' });
    configureFonts({ fontSource: { bundled: { packs: ['cjk', 'latin', 'intl'], profile: 'full' } } });
  }],
  ['reset', false, () => {
    configureFonts({ fontSource: 'google' });
    resetFontOptionsForTests();
  }],
  ['a failed configuration from runtime defaults', false, () => {
    expect(hasConfiguredFontDefaults()).toBe(false);
    expect(() => configureFonts({ fontSource: 'backstop', fonts: [srcFace] })).toThrow('incompatible');
  }],
  ['a failed configuration from changed defaults', true, () => {
    configureFonts({ fontSource: 'google' });
    expect(hasConfiguredFontDefaults()).toBe(true);
    const options = { fontSource: 'bundled', fonts: [{ ...srcFace, family: null }] };
    expect(() => configureFonts(options as unknown as FontOptions)).toThrow('fonts[0].family');
  }],
];

test.each(configuredDefaultsCases)('reports configured font defaults for %s', (_name, expected, setup) => {
  setup?.();
  expect(hasConfiguredFontDefaults()).toBe(expected);
});

const providerProps = () => ({
  fontSource: propsProvider, fontLoading: 'on-demand', fonts: [{ ...srcFace }, ...dataProps(propsBytes).fonts],
});
const latinBundle = { bundled: { packs: ['latin'] } };
const providerWithBundle = { ...propsProvider, ...latinBundle };
const otherProviderWithBundle = { ...propsProvider, ...latinBundle };
const emptyBundle = { fontSource: { bundled: {} } };
const urlWithoutHref = { [Symbol.toStringTag]: 'URL' };
const functionProps = () => ({ fonts: [{ family: 'Arial', src: () => { throw new Error('unexpected call'); } }] });
const throwingSource = { get bundled() { throw new Error('unreadable'); } };
const throwingFace = { ...srcFace, get src() { throw new Error('unreadable'); } };
const revokedFonts = Proxy.revocable([srcFace], {});
const revokedSource = Proxy.revocable({ bundled: {} }, {});
revokedFonts.revoke();
revokedSource.revoke();
const cyclicFonts: unknown[] = [];
cyclicFonts.push(cyclicFonts);

const fontPropsCases: FontPropsCase[] = [
  ['explicit undefined', {}, { fontSource: undefined, fontLoading: undefined, fonts: undefined }, true],
  ['given source', {}, { fontSource: 'bundled' }, false],
  ['given loading', {}, { fontLoading: 'on-demand' }, false],
  ['given fonts', {}, { fonts: [] }, false],
  ['source strings', { fontSource: 'google' }, { fontSource: 'backstop' }, false],
  ['loading values', { fontLoading: 'on-demand' }, { fontLoading: 'preload' }, false],
  ['bundle packs', bundledProps(), bundledProps({ packs: ['latin'] }), false],
  ['bundle pack order', bundledProps(), bundledProps({ packs: ['intl', 'latin'] }), false],
  ['bundle profile', bundledProps(), bundledProps({ profile: 'lean' }), false],
  ['bundle baseUrl', bundledProps(), bundledProps({ baseUrl: 'https://example.test/other' }), false],
  ['bundle baseUrl as href', bundledProps(), bundledProps({ baseUrl: 'https://example.test/fonts' }), true],
  ['bundle baseUrl with no href', { fontSource: { bundled: { baseUrl: urlWithoutHref } } }, emptyBundle, false],
  ['inline bundles', bundledProps(), bundledProps(), true],
  ['bundled source with extra keys', { fontSource: { bundled: {}, extra: true } }, emptyBundle, false],
  ['array with a bundled member', { fontSource: Object.assign([], { bundled: {} }) }, emptyBundle, false],
  ['class instance with a bundled member', { fontSource: new class { bundled = {}; }() }, emptyBundle, false],
  ['non-plain bundled member', { fontSource: { bundled: new Date() } }, emptyBundle, false],
  ['bundled member with extra keys', { fontSource: { bundled: { extra: true } } }, emptyBundle, false],
  ...faceChanges.map(([field, change]): FontPropsCase => [
    `font ${field}`, { fonts: [srcFace] }, { fonts: [{ ...srcFace, ...change }] }, false,
  ]),
  ['raw font weight', { fonts: [srcFace] }, { fonts: [{ ...srcFace, weight: 'normal' }] }, false],
  ['font src as href', { fonts: [{ ...srcFace, src: new URL('https://example.test/arial.ttf') }] },
    { fonts: [{ ...srcFace, src: 'https://example.test/arial.ttf' }] }, true],
  ['font src with no href', { fonts: [{ family: 'Arial', src: urlWithoutHref }] },
    { fonts: [{ family: 'Arial' }] }, false],
  ['inline faces with the same provider and bytes', providerProps(), providerProps(), true],
  ['different buffers with equal bytes', dataProps(propsBytes), dataProps(new Uint8Array([7, 8])), false],
  ['different providers with equal methods', { fontSource: propsProvider }, { fontSource: { ...propsProvider } }, false],
  ['different providers with the same bundle', { fontSource: providerWithBundle },
    { fontSource: otherProviderWithBundle }, false],
  ['first provider versus its bundle', { fontSource: providerWithBundle }, { fontSource: latinBundle }, false],
  ['second provider versus its bundle', { fontSource: otherProviderWithBundle }, { fontSource: latinBundle }, false],
  ['provider with a bundled getter', () => {
    let reads = 0;
    const props = { fontSource: { ...propsProvider, get bundled() { reads++; return latinBundle.bundled; } } };
    return [props, props, true, () => expect(reads).toBe(0)];
  }],
  ['different callable providers', { fontSource: () => propsProvider }, { fontSource: () => propsProvider }, false],
  ['inline function members', functionProps(), functionProps(), true],
  ['presence of a function member', functionProps(), { fonts: [{ family: 'Arial' }] }, false],
  ['deprecated aliases', {}, { remoteFonts: { mode: 'google' }, loadFontFace: () => {} }, true],
  ['throwing source getter', {}, { fontSource: throwingSource }, false],
  ['throwing face getter', { fonts: [throwingFace] }, { fonts: [throwingFace] }, true],
  ['readable props alongside a throwing getter', { fonts: [throwingFace] },
    { fonts: [throwingFace], fontLoading: 'preload' }, false],
  ['revoked fonts proxy', {}, { fonts: revokedFonts.proxy }, false],
  ['revoked source proxy', {}, { fontSource: revokedSource.proxy }, false],
  ['cyclic fonts', { fonts: cyclicFonts }, { fonts: cyclicFonts }, true],
];

if ('resize' in ArrayBuffer.prototype) {
  fontPropsCases.push(['byte length of the same buffer', () => {
    const data = Reflect.construct(ArrayBuffer, [4, { maxByteLength: 4 }]) as ArrayBuffer & { resize(size: number): void };
    return [dataProps(data), {
      get fonts() {
        data.resize(2);
        return dataProps(data).fonts;
      },
    }, false];
  }]);
}

test.each(fontPropsCases)('keys raw font props for %s without fetching', (_name, ...row) => {
  const [first, second, equal, verify]: FontPropsComparison = row.length === 1 ? (row[0] as () => FontPropsComparison)() : row as FontPropsComparison;
  const fetch = spyOn(globalThis, 'fetch').mockImplementation(
    (() => { throw new Error('unexpected fetch'); }) as unknown as typeof globalThis.fetch,
  );
  try {
    const firstKey = fontPropsKey(first as Parameters<typeof fontPropsKey>[0]);
    const secondKey = fontPropsKey(second as Parameters<typeof fontPropsKey>[0]);
    expect(typeof firstKey).toBe('string');
    expect(typeof secondKey).toBe('string');
    expect(firstKey === secondKey).toBe(equal);
    verify?.();
    expect(fetch).not.toHaveBeenCalled();
  } finally {
    fetch.mockRestore();
  }
});
