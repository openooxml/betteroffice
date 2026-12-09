/**
 * @packageDocumentation
 * @internal
 */
import type { BundledFontSource } from './provider';

export type FontPack = 'latin' | 'intl' | 'cjk';
export type FontLoading = 'on-demand' | 'preload';
export type FontSource =
  | 'bundled'
  | { bundled: { packs?: FontPack[]; profile?: 'full' | 'lean'; baseUrl?: string | URL } }
  | 'google'
  | 'backstop'
  | FontProvider;
export type FontDefinition = { family: string; weight?: number | 'normal' | 'bold'; style?: 'normal' | 'italic' }
  & ({ src: string | URL } | { data: ArrayBuffer | Uint8Array });
export type FontOptions = { fontSource?: FontSource; fontLoading?: FontLoading; fonts?: FontDefinition[] };
export type FontProvider = BundledFontSource;

type AppFontFace = {
  family: string;
  key: string;
  bold: boolean;
  italic: boolean;
  weight: number;
  style: 'normal' | 'italic';
  src?: string;
  data?: ArrayBuffer | Uint8Array;
};

type BundledSource = { kind: 'bundled'; packs: FontPack[]; profile: 'full'; baseUrl?: string };
type BuiltInSource = BundledSource | { kind: 'google' } | { kind: 'backstop' };

/** @internal */
export type FontEnvironment = {
  source: BuiltInSource | { kind: 'provider'; provider: FontProvider };
  loading: FontLoading;
  faces: AppFontFace[];
};

/** @internal */
export type FontWorkerOptions = {
  source: BuiltInSource | { kind: 'provider' };
  loading: FontLoading;
  faces: (Omit<AppFontFace, 'data'> & { data?: ArrayBuffer })[];
};

/** @internal */
export type FontOptionsErrorCode = 'InvalidFontOptions' | 'UnsupportedProfile' | 'UnsupportedSource';

const fontOptionsErrors = new WeakSet<FontOptionsError>();

/**
 * Reports `InvalidFontOptions` for invalid values or combinations, including `src` with `'backstop'`.
 * `UnsupportedProfile` reports the bundled `'lean'` profile.
 * `UnsupportedSource` reports `'google'` when `browser` is `false`.
 *
 * @internal
 */
export class FontOptionsError extends Error {
  constructor(readonly code: FontOptionsErrorCode, message: string) {
    super(message);
    this.name = 'FontOptionsError';
    fontOptionsErrors.add(this);
  }
}

const allPacks: FontPack[] = ['latin', 'intl', 'cjk'];
const runtimeDefaults: FontEnvironment = {
  source: { kind: 'bundled', packs: allPacks, profile: 'full' },
  loading: 'on-demand',
  faces: [],
};
const optionFields = ['fontSource', 'fontLoading', 'fonts'] as const;
const warnedAliases = new Set<string>();
const referenceIds = new WeakMap<object, number>();
const copiedFaceDataIds = new WeakMap<AppFontFace, { data: Uint8Array; id: number }>();
let nextReferenceId = 0;
let configured = runtimeDefaults;
let configuredDefaultsChanged = false;

/**
 * Sets defaults for subsequent normalization. Omitted fields retain their current defaults.
 * A supplied `fontSource` replaces the entire source.
 *
 * @throws An error for invalid or unsupported options. Match on the error's `code` property.
 */
export function configureFonts(options: FontOptions): void {
  validateOptions(() => {
    if (!isPlainObject(options)) invalid('options', options);
    const resolved = resolveOptions(options, {}, true);
    if (resolved.faces !== configured.faces) resolved.faces = resolved.faces.map((face) => copyFace(face, false));
    const { source, loading, faces } = resolved;
    configuredDefaultsChanged = source.kind !== 'bundled'
      || source.profile !== 'full'
      || source.baseUrl !== undefined
      || !allPacks.every((pack) => source.packs.includes(pack))
      || loading !== runtimeDefaults.loading
      || faces.length !== 0;
    configured = resolved;
  });
}

/** @internal */
export function resetFontOptionsForTests(): void {
  configured = runtimeDefaults;
  configuredDefaultsChanged = false;
  warnedAliases.clear();
}

/**
 * Resolves each field from explicit options, deprecated aliases, {@link configureFonts} defaults,
 * then runtime defaults (`'bundled'`, `'on-demand'`, `[]`). `fontSource` is replaced as a whole.
 * A weight of at least 600 selects the bold slot.
 *
 * The `'backstop'` source contributes no external faces. Every path using that environment, including
 * measurement, painting, and PNG export, makes zero font, CSS, or decoder requests.
 *
 * @throws {@link FontOptionsError} for invalid or unsupported options.
 * @internal
 */
export function normalizeFontOptions(input: {
  options?: { fontSource?: FontSource; fontLoading?: FontLoading; fonts?: readonly FontDefinition[] };
  aliases?: { fontSource?: FontSource; fontLoading?: FontLoading; fonts?: readonly FontDefinition[] };
  aliasNames?: Partial<Record<keyof FontOptions, string>>;
  browser?: boolean;
}): FontEnvironment {
  return validateOptions(() => {
    const { options = {}, aliases = {}, aliasNames, browser = true } = input;
    if (!isPlainObject(options)) invalid('options', options);
    if (!isPlainObject(aliases)) invalid('aliases', aliases);
    if (typeof process !== 'undefined' && process.env?.NODE_ENV !== 'production') {
      for (const field of optionFields) {
        if (aliases[field] === undefined) continue;
        const name = aliasNames?.[field] ?? `aliases.${field}`;
        if (warnedAliases.has(name)) continue;
        warnedAliases.add(name);
        const suffix = options[field] === undefined ? '' : ` (${field} wins when both are given)`;
        console.warn(`${name} is deprecated; use ${field}${suffix}`);
      }
    }
    const resolved = resolveOptions(options, aliases, browser);
    if (resolved.faces === configured.faces) resolved.faces = resolved.faces.map((face) => copyFace(face, true));
    return resolved;
  });
}

/**
 * Returns whether the configured font defaults differ from the runtime defaults.
 * It reflects {@link configureFonts} only, regardless of an editor's props.
 *
 * @internal
 */
export function hasConfiguredFontDefaults(): boolean {
  return configuredDefaultsChanged;
}

/**
 * Editors read font props at the start of each document open. A change during or after an open
 * triggers one development warning and applies at the next open without automatically reopening the document.
 * Pass a stable custom provider, which is keyed by reference identity.
 *
 * @internal
 */
export function fontOptionsKey(input: { environment: FontEnvironment; aliases?: Record<string, unknown> }): string {
  try {
    const { environment: { source, loading, faces }, aliases } = input;
    const sourceKey = source.kind === 'bundled' ? [source.kind, source.packs, source.profile, source.baseUrl]
      : source.kind === 'provider' ? [source.kind, referenceId(source.provider)] : [source.kind];
    const faceKeys = faces.map((face) => {
      const { family, weight, style, src, data } = face;
      return [family, weight, style, src, data === undefined ? undefined : [byteLength(data), faceDataId(face, data)]];
    });
    return JSON.stringify([sourceKey, loading, faceKeys, aliasKeys(aliases)]);
  } catch {
    return fallbackKey(input);
  }
}

/**
 * Editors store this key of their three raw font props at open and warn once in development
 * if a later render has a different key while a document is open.
 * Deprecated aliases and {@link configureFonts} defaults are excluded.
 *
 * @internal
 */
export function fontPropsKey(props: {
  fontSource?: FontSource;
  fontLoading?: FontLoading;
  fonts?: readonly FontDefinition[];
}): string {
  const valueKey = (value: unknown) => typeof value === 'function' ? 'function' : fallbackKey(value);
  const memberKey = (owner: object, name: PropertyKey, project: (value: unknown) => unknown = valueKey): unknown => {
    let value: unknown = owner;
    try {
      value = Reflect.get(owner, name);
      return project(value);
    } catch {
      return ['unreadable', fallbackKey(value)];
    }
  };
  const hrefKey = (value: unknown) => {
    if (isObject(value) && ((typeof URL !== 'undefined' && value instanceof URL)
      || Object.prototype.toString.call(value) === '[object URL]')) {
      return memberKey(value, 'href', (href) => fallbackKey(typeof href === 'string' ? href : value));
    }
    return valueKey(value);
  };
  const arrayKey = (value: unknown, project: (entry: unknown) => unknown) => {
    if (!Array.isArray(value)) return valueKey(value);
    const length = value.length;
    if (!Number.isInteger(length) || length < 0 || length > 0xffffffff) return fallbackKey(value);
    return Array.from({ length }, (_, index) => memberKey(value, index, project));
  };

  try {
    const source = memberKey(props, 'fontSource', (value) => {
      if (isProvider(value) || !isPlainObject(value) || findExtraSourceKey(value) !== undefined) return fallbackKey(value);
      const { bundled } = value;
      if (!isPlainObject(bundled) || findExtraBundledKey(bundled) !== undefined) return fallbackKey(value);
      return ['bundled', [
        memberKey(bundled, 'packs', (packs) => arrayKey(packs, valueKey)),
        memberKey(bundled, 'profile'),
        memberKey(bundled, 'baseUrl', hrefKey),
      ]];
    });
    const loading = memberKey(props, 'fontLoading');
    const fonts = memberKey(props, 'fonts', (value) => arrayKey(value, (face) => isObject(face) ? [
      memberKey(face, 'family'),
      memberKey(face, 'weight'),
      memberKey(face, 'style'),
      memberKey(face, 'src', hrefKey),
      memberKey(face, 'data', (data) => {
        if (typeof data !== 'object' || data === null) return valueKey(data);
        const length = byteLength(data);
        return length === undefined ? fallbackKey(data) : [length, referenceId(data)];
      }),
    ] : valueKey(face)));
    return JSON.stringify([source, loading, fonts]) ?? fallbackKey(props);
  } catch {
    return fallbackKey(props);
  }
}

/**
 * Creates structured-cloneable options for a worker. The provider stays on the calling side,
 * and its source is marked as `{ kind: 'provider' }` in the worker options.
 *
 * @internal
 */
export function toFontWorkerOptions({ source, loading, faces }: FontEnvironment): FontWorkerOptions {
  return {
    source: source.kind === 'provider' ? { kind: 'provider' } : copySource(source),
    loading,
    faces: faces.map(({ family, key, bold, italic, weight, style, src, data }) => {
      const face: FontWorkerOptions['faces'][number] = { family, key, bold, italic, weight, style };
      if (src !== undefined) face.src = src;
      if (data !== undefined) face.data = copyBytes(data).buffer;
      return face;
    }),
  };
}

type FontOptionsInput = NonNullable<Parameters<typeof normalizeFontOptions>[0]['options']>;

function referenceId(value: object): number {
  let id = referenceIds.get(value);
  if (id === undefined) {
    id = ++nextReferenceId;
    referenceIds.set(value, id);
  }
  return id;
}

function fallbackKey(value: unknown): string {
  try {
    if ((typeof value === 'object' && value !== null) || typeof value === 'function') {
      return 'reference:' + referenceId(value);
    }
    return 'primitive:' + typeof value + ':' + String(value);
  } catch {
    return 'unreadable:' + typeof value;
  }
}

function aliasKeys(aliases: Record<string, unknown> | undefined): unknown[] {
  if (aliases === undefined) return [];
  let names: string[];
  try {
    names = Object.keys(aliases).sort();
  } catch {
    return [fallbackKey(aliases)];
  }
  return names.flatMap<unknown[]>((name) => {
    let value: unknown;
    try {
      value = aliases[name];
    } catch {
      return [[name, ['unreadable', referenceId(aliases)]]];
    }
    if (value === undefined) return [];
    if (typeof value === 'function') return [[name, true]];
    try {
      return [[name, stringifyAlias(value)]];
    } catch {
      return [[name, fallbackKey(value)]];
    }
  });
}

function stringifyAlias(value: unknown): unknown {
  const byteRefs: [position: number, length: number, id: number][] = [];
  let position = 0;
  const json = JSON.stringify(value, function (this: unknown, _key: string, member: unknown) {
    const length = aliasByteLength(member);
    if (length !== undefined) {
      byteRefs.push([position++, length, referenceId(member as object)]);
      return null;
    }
    if ((member !== undefined && typeof member !== 'function' && typeof member !== 'symbol') || Array.isArray(this)) {
      position++;
    }
    return member;
  });
  return byteRefs.length === 0 ? json : [json, byteRefs];
}

function aliasByteLength(value: unknown): number | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  try {
    if (ArrayBuffer.isView(value)) {
      const getter = typedArrayTag?.call(value) === undefined ? dataViewByteLength : typedArrayByteLength;
      return getter?.call(value);
    }
    try {
      return arrayBufferByteLength?.call(value);
    } catch {
      return sharedArrayBufferByteLength?.call(value);
    }
  } catch {
    return undefined;
  }
}

function validateOptions<T>(validate: () => T): T {
  try {
    return validate();
  } catch (error) {
    if (fontOptionsErrors.has(error as FontOptionsError) && Object.getPrototypeOf(error) === FontOptionsError.prototype) {
      throw error;
    }
    throw new FontOptionsError('InvalidFontOptions', 'Invalid options');
  }
}

function resolveOptions(options: FontOptionsInput, aliases: FontOptionsInput, browser: boolean): FontEnvironment {
  const fontSource = options.fontSource === undefined ? aliases.fontSource : options.fontSource;
  const fontLoading = options.fontLoading === undefined ? aliases.fontLoading : options.fontLoading;
  const fonts = options.fonts === undefined ? aliases.fonts : options.fonts;

  const source = fontSource === undefined ? copySource(configured.source) : normalizeSource(fontSource);
  if (source.kind === 'google' && browser === false) {
    throw new FontOptionsError('UnsupportedSource', 'fontSource "google" requires a browser');
  }
  const loading = fontLoading === undefined ? configured.loading : fontLoading;
  if (loading !== 'on-demand' && loading !== 'preload') invalid('fontLoading', loading);
  const faces = fonts === undefined ? configured.faces : normalizeFaces(fonts);
  if (source.kind === 'backstop') {
    const index = faces.findIndex((face) => face.src !== undefined);
    if (index !== -1) {
      throw new FontOptionsError('InvalidFontOptions', `fonts[${index}].src is incompatible with fontSource "backstop"`);
    }
  }
  return { source, loading, faces };
}

function copySource(source: BuiltInSource): BuiltInSource;
function copySource(source: FontEnvironment['source']): FontEnvironment['source'];
function copySource(source: FontEnvironment['source']): FontEnvironment['source'] {
  if (source.kind === 'provider') return { kind: 'provider', provider: source.provider };
  if (source.kind !== 'bundled') return { kind: source.kind };
  const { packs, profile, baseUrl } = source;
  const copy: BundledSource = { kind: 'bundled', packs: [...packs], profile };
  if (baseUrl !== undefined) copy.baseUrl = baseUrl;
  return copy;
}

function isObject(value: unknown): value is Record<PropertyKey, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isPlainObject(value: unknown): value is Record<PropertyKey, unknown> {
  if (!isObject(value) || Object.prototype.toString.call(value) !== '[object Object]') return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === null || Object.getPrototypeOf(prototype) === null;
}

function isProvider(value: unknown): value is FontProvider {
  return isObject(value)
    && typeof value.resolve === 'function'
    && typeof value.resolveFamily === 'function'
    && typeof value.resolveScriptFallback === 'function'
    && typeof value.resolveLastResort === 'function';
}

function findExtraSourceKey(value: object): PropertyKey | undefined {
  return Reflect.ownKeys(value).find((key) => key !== 'bundled');
}

function findExtraBundledKey(value: object): PropertyKey | undefined {
  return Reflect.ownKeys(value).find((key) => key !== 'packs' && key !== 'profile' && key !== 'baseUrl');
}

function invalid(field: string, value: unknown): never {
  let description: string;
  try {
    description = typeof value === 'string' ? JSON.stringify(value)
      : typeof value === 'object' && value !== null ? Object.prototype.toString.call(value) : String(value);
  } catch {
    description = typeof value;
  }
  throw new FontOptionsError('InvalidFontOptions', `Invalid ${field}: ${description}`);
}

function urlString(value: unknown, field: string): string {
  let url = value;
  try {
    if ((typeof URL !== 'undefined' && value instanceof URL)
      || (typeof value === 'object' && value !== null && Object.prototype.toString.call(value) === '[object URL]')) {
      url = (value as URL).href;
    }
  } catch {
    return invalid(field, value);
  }
  if (typeof url === 'string' && /[^\s\p{White_Space}]/u.test(url)) return url;
  return invalid(field, value);
}

function normalizeSource(value: unknown): FontEnvironment['source'] {
  if (value === 'google' || value === 'backstop') return { kind: value };
  if (value === 'bundled') return { kind: 'bundled', packs: [...allPacks], profile: 'full' };
  if (isProvider(value)) {
    for (const method of ['resolveBaseLatin', 'resolveGlyphFallback', 'resolveLightVariant'] as const) {
      const member = value[method];
      if (member !== undefined && typeof member !== 'function') invalid(`fontSource.${method}`, member);
    }
    return { kind: 'provider', provider: value };
  }
  if (!isPlainObject(value)) return invalid('fontSource', value);
  const extraKey = findExtraSourceKey(value);
  if (extraKey !== undefined) invalid(`fontSource.${String(extraKey)}`, value[extraKey]);

  const { bundled } = value;
  if (!isPlainObject(bundled)) return invalid('fontSource.bundled', bundled);
  const extraBundledKey = findExtraBundledKey(bundled);
  if (extraBundledKey !== undefined) invalid(`fontSource.bundled.${String(extraBundledKey)}`, bundled[extraBundledKey]);
  const { packs, profile = 'full', baseUrl } = bundled;
  if (profile === 'lean') {
    throw new FontOptionsError('UnsupportedProfile', 'fontSource.bundled.profile "lean" is unsupported');
  }
  if (profile !== 'full') invalid('fontSource.bundled.profile', profile);
  const source: BundledSource = { kind: 'bundled', packs: normalizePacks(packs), profile };
  if (baseUrl !== undefined) source.baseUrl = urlString(baseUrl, 'fontSource.bundled.baseUrl');
  return source;
}

function normalizePacks(value: unknown): FontPack[] {
  if (value === undefined) return [...allPacks];
  if (!Array.isArray(value)) return invalid('fontSource.bundled.packs', value);
  const packs: FontPack[] = [];
  for (const [index, pack] of value.entries()) {
    const field = `fontSource.bundled.packs[${index}]`;
    if (pack !== 'latin' && pack !== 'intl' && pack !== 'cjk') invalid(field, pack);
    if (packs.includes(pack)) invalid(field, pack);
    packs.push(pack);
  }
  return packs;
}

function normalizeFaces(value: unknown): AppFontFace[] {
  if (!Array.isArray(value)) return invalid('fonts', value);
  const faces: AppFontFace[] = [];
  const keys = new Set<string>();
  for (const [index, definition] of value.entries()) {
    const field = `fonts[${index}]`;
    const face = normalizeFace(definition, field);
    if (keys.has(face.key)) invalid(`${field}.key`, face.key);
    keys.add(face.key);
    faces.push(face);
  }
  return faces;
}

function faceKey(family: string, bold: boolean, italic: boolean): string {
  const name = family.normalize('NFC').replace(/[A-Z]/g, (letter) => letter.toLowerCase());
  return `${name}|${bold}|${italic}`;
}

const typedArrayPrototype = Object.getPrototypeOf(Uint8Array.prototype);
const typedArrayByteLength = Object.getOwnPropertyDescriptor(typedArrayPrototype, 'byteLength')?.get;
const typedArrayTag = Object.getOwnPropertyDescriptor(typedArrayPrototype, Symbol.toStringTag)?.get;
const arrayBufferByteLength = Object.getOwnPropertyDescriptor(ArrayBuffer.prototype, 'byteLength')?.get;
const dataViewByteLength = Object.getOwnPropertyDescriptor(DataView.prototype, 'byteLength')?.get;
const sharedArrayBufferByteLength = typeof SharedArrayBuffer === 'undefined' ? undefined
  : Object.getOwnPropertyDescriptor(SharedArrayBuffer.prototype, 'byteLength')?.get;

function byteLength(value: unknown): number | undefined {
  try {
    const tag = value instanceof Uint8Array ? '[object Uint8Array]'
      : value instanceof ArrayBuffer ? '[object ArrayBuffer]' : Object.prototype.toString.call(value);
    if (tag === '[object Uint8Array]') {
      const length = typedArrayByteLength?.call(value);
      return typedArrayTag?.call(value) === 'Uint8Array' ? length : undefined;
    }
    if (tag === '[object ArrayBuffer]') return arrayBufferByteLength?.call(value);
  } catch {
    return undefined;
  }
}

function copyBytes(data: ArrayBuffer | Uint8Array): Uint8Array<ArrayBuffer> {
  const bytes = ArrayBuffer.isView(data) ? data : new Uint8Array(data);
  return new Uint8Array(bytes);
}

function faceDataId(face: AppFontFace, data: ArrayBuffer | Uint8Array): number {
  const copied = copiedFaceDataIds.get(face);
  return copied?.data === data ? copied.id : referenceId(data);
}

function copyFace({ data, ...face }: AppFontFace, preserveDataId: boolean): AppFontFace {
  if (data === undefined) return face;
  const copy = { ...face, data: copyBytes(data) };
  if (preserveDataId) copiedFaceDataIds.set(copy, { data: copy.data, id: referenceId(data) });
  return copy;
}

function normalizeFace(value: unknown, field: string): AppFontFace {
  if (!isObject(value)) return invalid(field, value);
  const { family: rawFamily, weight: rawWeight, style = 'normal', src, data } = value;
  if (typeof rawFamily !== 'string') return invalid(`${field}.family`, rawFamily);
  const family = rawFamily.replace(/^\p{White_Space}+|\p{White_Space}+$/gu, '');
  if (family === '') invalid(`${field}.family`, rawFamily);

  const weight = rawWeight === undefined || rawWeight === 'normal' ? 400 : rawWeight === 'bold' ? 700 : rawWeight;
  if (typeof weight !== 'number' || !Number.isInteger(weight) || weight < 1 || weight > 1000) {
    invalid(`${field}.weight`, rawWeight);
  }
  if (style !== 'normal' && style !== 'italic') invalid(`${field}.style`, style);
  const bold = weight >= 600;
  const italic = style === 'italic';
  const face: AppFontFace = { family, key: faceKey(family, bold, italic), bold, italic, weight, style };

  if ((src === undefined) === (data === undefined)) {
    throw new FontOptionsError('InvalidFontOptions', `${field} must have exactly one of src and data`);
  }
  if (src !== undefined) return { ...face, src: urlString(src, `${field}.src`) };
  if (!byteLength(data)) return invalid(`${field}.data`, data);
  return { ...face, data: data as ArrayBuffer | Uint8Array };
}
