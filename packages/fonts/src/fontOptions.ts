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

/**
 * Reports `InvalidFontOptions` for invalid values or combinations, including `src` with `'backstop'`.
 * `UnsupportedProfile` reports the bundled `'lean'` profile.
 * `UnsupportedSource` reports `'google'` when `browser` is `false`.
 */
export class FontOptionsError extends Error {
  constructor(readonly code: FontOptionsErrorCode, message: string) {
    super(message);
    this.name = 'FontOptionsError';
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
let configured = runtimeDefaults;

/**
 * Sets defaults for subsequent normalization. Omitted fields retain their current defaults.
 * A supplied `fontSource` replaces the entire source.
 *
 * @throws {@link FontOptionsError} for invalid or unsupported options.
 */
export function configureFonts(options: FontOptions): void {
  if (!isObject(options)) invalid('options', options);
  const resolved = resolveOptions(options, {}, true);
  if (resolved.faces !== configured.faces) resolved.faces = resolved.faces.map(copyFace);
  configured = resolved;
}

/** @internal */
export function resetFontOptionsForTests(): void {
  configured = runtimeDefaults;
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
 */
export function normalizeFontOptions({ options = {}, aliases = {}, aliasNames, browser = true }: {
  options?: { fontSource?: FontSource; fontLoading?: FontLoading; fonts?: readonly FontDefinition[] };
  aliases?: { fontSource?: FontSource; fontLoading?: FontLoading; fonts?: readonly FontDefinition[] };
  aliasNames?: Partial<Record<keyof FontOptions, string>>;
  browser?: boolean;
}): FontEnvironment {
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
  if (resolved.faces === configured.faces) resolved.faces = resolved.faces.map(copyFace);
  return resolved;
}

/**
 * Creates structured-cloneable options for a worker. The provider stays on the calling side,
 * and its source is marked as `{ kind: 'provider' }` in the worker options.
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
  if (!isObject(value)) return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function isProvider(value: unknown): value is FontProvider {
  return isObject(value)
    && typeof value.resolve === 'function'
    && typeof value.resolveFamily === 'function'
    && typeof value.resolveScriptFallback === 'function'
    && typeof value.resolveLastResort === 'function';
}

function invalid(field: string, value: unknown): never {
  const description = typeof value === 'string' ? JSON.stringify(value)
    : typeof value === 'object' && value !== null ? Object.prototype.toString.call(value) : String(value);
  throw new FontOptionsError('InvalidFontOptions', `Invalid ${field}: ${description}`);
}

function urlString(value: unknown, field: string): string {
  const url = isObject(value) && Object.prototype.toString.call(value) === '[object URL]' ? value.href : value;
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
  const extraKey = Reflect.ownKeys(value).find((key) => key !== 'bundled');
  if (extraKey !== undefined) invalid(`fontSource.${String(extraKey)}`, value[extraKey]);

  const { bundled } = value;
  if (!isPlainObject(bundled)) return invalid('fontSource.bundled', bundled);
  const extraBundledKey = Reflect.ownKeys(bundled).find((key) => key !== 'packs' && key !== 'profile' && key !== 'baseUrl');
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

function isUint8Array(value: unknown): value is Uint8Array {
  return Object.prototype.toString.call(value) === '[object Uint8Array]';
}

function isArrayBuffer(value: unknown): value is ArrayBuffer {
  return Object.prototype.toString.call(value) === '[object ArrayBuffer]';
}

function isDetached(buffer: ArrayBufferLike): boolean {
  if ('detached' in buffer) return buffer.detached === true;
  if (buffer.byteLength !== 0) return false;
  try {
    new Uint8Array(buffer, 0, 0);
    return false;
  } catch {
    return true;
  }
}

function copyBytes(data: ArrayBuffer | Uint8Array): Uint8Array<ArrayBuffer> {
  const bytes = isUint8Array(data) ? data : new Uint8Array(data);
  return new Uint8Array(bytes);
}

function copyFace({ data, ...face }: AppFontFace): AppFontFace {
  return data === undefined ? face : { ...face, data: copyBytes(data) };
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
  const isView = isUint8Array(data);
  if (!isView && !isArrayBuffer(data)) return invalid(`${field}.data`, data);
  if (isDetached(isView ? data.buffer : data)) invalid(`${field}.data`, data);
  return { ...face, data };
}
