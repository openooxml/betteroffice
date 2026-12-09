import latinManifest from '../../fonts-latin/assets/manifest.json';
import intlManifest from '../../fonts-intl/assets/manifest.json';
import cjkManifest from '../../fonts-cjk/assets/manifest.json';
import baseLatinManifest from '../assets/base-latin.json';
import { readFontAsset } from './asset';
import { fontRequestKey, HttpFontError, packRequests } from './bytes';
import type { FontDecoder } from './decode';
import type { FontRequestPolicy } from './fontCdn';
import type { BundledFontFace } from './manifest';
import type { SliceRef } from './progressive';
import { sha256 } from './sha256';

interface PackFace {
  file: string;
  source: string;
  family: string;
  codec: 'zstd' | 'woff2t+zstd';
  dict: string | null;
  encodedLength: number;
  byteLength: number;
  sha256: string;
  slices?: SliceRef;
}

interface PackManifest {
  format: number;
  schema?: number;
  pack: string;
  version: string;
  faces: PackFace[];
}

export function readPackManifest(value: unknown): PackManifest {
  const manifest = value as PackManifest | null;
  if (manifest?.format !== 1 || (manifest.schema !== undefined && manifest.schema !== 1)
    || !Array.isArray(manifest.faces)) {
    throw new Error('Unsupported font pack manifest');
  }
  for (const face of manifest.faces) {
    if (face.codec !== 'zstd' && face.codec !== 'woff2t+zstd') {
      throw new Error(`Unsupported font face codec: ${face.codec}`);
    }
  }
  return manifest;
}

const latin = readPackManifest(latinManifest);
const intl = readPackManifest(intlManifest);
const cjk = readPackManifest(cjkManifest);
const baseLatin = readPackManifest(baseLatinManifest);
const baseLatinFiles = new Set(baseLatin.faces.map((face) => face.file));
const latinFiles = new Set(latin.faces.map((face) => face.file));
const cjkFiles = new Set(cjk.faces.map((face) => face.file));

export function isLatinFont(file: string): boolean {
  return latinFiles.has(file);
}

export function isBaseLatinFont(file: string): boolean {
  return baseLatinFiles.has(file);
}

export function isCjkFont(file: string): boolean {
  return cjkFiles.has(file);
}

type DecodedFace = Awaited<ReturnType<FontDecoder>>;
const decodedCache = new Map<string, Promise<DecodedFace>>();
const engineCaches = new WeakMap<FontDecoder, Map<string, Promise<DecodedFace>>>();

async function loadFace(
  face: BundledFontFace,
  manifest: PackManifest,
  resolveUrl: (face: BundledFontFace) => Promise<URL>,
  policy?: FontRequestPolicy | ((url: URL) => FontRequestPolicy | undefined),
  wasmUrl?: URL,
  runtime?: { decoder?: FontDecoder; /** @internal Entries this call creates are dropped once settled; concurrent requests still share one decode. */ retain?: boolean },
  resolvedUrl?: URL,
): Promise<DecodedFace> {
  const decoder = runtime?.decoder;
  let cache = decodedCache;
  if (decoder !== undefined) {
    cache = engineCaches.get(decoder) ?? new Map();
    engineCaches.set(decoder, cache);
  }
  const url = resolvedUrl ?? await resolveUrl(face);
  const request = typeof policy === 'function' ? policy(url) : policy;
  const entry = manifest.faces.find((entry) => entry.file === face.file);
  if (entry === undefined) throw new Error(`Unknown bundled font asset: ${face.file}`);
  const policyKey = typeof request === 'object' ? 'implicit' : request ?? '';
  const key = `${manifest.pack}|${manifest.version}|${fontRequestKey(url)}|${entry.codec}|${entry.dict}|${entry.encodedLength}|${face.byteLength}|${entry.sha256}|${policyKey}|${wasmUrl?.href ?? ''}`;
  let pending = cache.get(key);
  if (pending === undefined) {
    pending = (async () => {
      const regular = entry.dict === null ? undefined
        : manifest.faces.find((candidate) => candidate.file === entry.dict);
      if (entry.dict !== null && (regular === undefined || regular.dict !== null
        || regular.codec !== entry.codec || regular.family !== entry.family)) {
        throw new Error(`Missing bundled font dictionary for ${face.file}`);
      }
      const dictionary = regular && { ...face, file: regular.file, byteLength: regular.byteLength };
      const dictionaryUrl = dictionary && await resolveUrl(dictionary);
      const dictionaryRequest = dictionaryUrl && (typeof policy === 'function' ? policy(dictionaryUrl) : policy);
      const checkDictionary = dictionaryUrl && typeof dictionaryRequest === 'object'
        ? () => dictionaryRequest.check(dictionaryUrl) : undefined;
      const loadDictionary = () => dictionary && loadFace(
        dictionary, manifest, resolveUrl, policy, wasmUrl, runtime, dictionaryUrl,
      );
      const checkLength = (encoded: ArrayBuffer) => {
        if (encoded.byteLength !== entry.encodedLength) {
          throw new Error(`Bundled font ${face.file} has ${encoded.byteLength} encoded bytes; expected ${entry.encodedLength}`);
        }
        return encoded;
      };
      const decode = async (encoded: ArrayBuffer, prerequisite: DecodedFace | undefined) => {
        const dictionary = prerequisite === undefined ? undefined
          : (prerequisite.payload ?? prerequisite.font).slice(0);
        const decoded = await decodeWith(wasmUrl, decoder)(encoded,
          { codec: entry.codec, dict: dictionary, maxOutput: 64 * 1024 * 1024 });
        if (decoded.font.byteLength !== face.byteLength) {
          throw new Error(`Bundled font ${face.file} has ${decoded.font.byteLength} bytes; expected ${face.byteLength}`);
        }
        if (await sha256(decoded.font) !== entry.sha256) {
          throw new Error(`Bundled font ${face.file} SHA-256 mismatch`);
        }
        if (entry.codec === 'woff2t+zstd' && decoded.payload === undefined) {
          throw new Error(`Missing bundled font dictionary payload for ${face.file}`);
        }
        return decoded;
      };
      if (typeof request === 'object') {
        return request.load(face.file, url, async (encoded, check) => {
          await check(() => checkLength(encoded));
          const prerequisite = await loadDictionary();
          return check(() => decode(encoded, prerequisite));
        }, checkDictionary);
      }
      checkDictionary?.();
      let read = readFontAsset(face.file, url, request);
      if (packRequests.get(url) === 'face') {
        read = read.catch((cause: unknown) => {
          const missing = cause instanceof HttpFontError ? cause.status === 404 || cause.status === 410
            : url.protocol === 'file:' && (cause as { code?: string } | null)?.code === 'ENOENT';
          if (!missing) throw cause;
          throw Object.assign(new Error(
            `Missing ${manifest.pack} font pack ${manifest.version} file ${face.file}. Copy it from @betteroffice/fonts-${manifest.pack}/assets to ${url.href}.`,
          ), { name: 'MissingFontPack', code: 'MissingFontPack', cause });
        });
      }
      const [encoded, prerequisite] = await Promise.all([read.then(checkLength), loadDictionary()]);
      return decode(encoded, prerequisite);
    })();
    cache.set(key, pending);
    const current = pending;
    const forget = () => {
      if (cache.get(key) === current) cache.delete(key);
    };
    pending.then(runtime?.retain === false ? forget : undefined, forget);
  }
  const shared = pending;
  return shared.then((decoded) => intact(decoded, face) ? decoded : (cache.get(key) === shared && cache.delete(key),
    loadFace(face, manifest, resolveUrl, policy, wasmUrl, runtime)));
}

function intact(decoded: DecodedFace, face: BundledFontFace): boolean {
  return decoded.font.byteLength === face.byteLength && decoded.payload?.byteLength !== 0;
}

/** @internal */
export function packFor(face: BundledFontFace): PackManifest {
  return isBaseLatinFont(face.file) ? baseLatin : isLatinFont(face.file) ? latin : isCjkFont(face.file) ? cjk : intl;
}

/** The host's decoder when it has one, else the bundled one at `wasmUrl`. */
function decodeWith(wasmUrl?: URL, decoder?: FontDecoder): FontDecoder {
  return decoder ?? (async (bytes, options) => (await import('./decode')).decodeFontFace(bytes, options.dict, { ...options, wasmUrl }));
}

/** @internal Decodes slice files the way a provider decodes its whole faces. */
export function sliceDecoder(wasmUrl?: URL, decoder?: FontDecoder) {
  const decode = decodeWith(wasmUrl, decoder);
  return async (encoded: ArrayBuffer, maxOutput: number): Promise<ArrayBuffer> => (await decode(encoded, { codec: 'zstd', maxOutput })).font;
}

/** @internal The slice pointer of a sliced pack face. */
export function sliceRefOf(file: string): SliceRef | undefined {
  return cjk.faces.find((entry) => entry.file === file)?.slices;
}

export async function loadPackedFontBytes(
  face: BundledFontFace,
  resolveUrl: (face: BundledFontFace) => Promise<URL>,
  policy?: FontRequestPolicy | ((url: URL) => FontRequestPolicy | undefined),
  wasmUrl?: URL,
  manifest: PackManifest = packFor(face),
  runtime?: { decoder?: FontDecoder; /** @internal Entries this call creates are dropped once settled; concurrent requests still share one decode. */ retain?: boolean },
): Promise<ArrayBuffer> {
  return (await loadFace(face, manifest, resolveUrl, policy, wasmUrl, runtime)).font.slice(0);
}

/** @internal The cached decoded face, shared with every caller: read it, never change or transfer it. */
export async function readPackedFontBytes(
  ...args: Parameters<typeof loadPackedFontBytes>
): Promise<ArrayBuffer> {
  const [face, resolveUrl, policy, wasmUrl, manifest = packFor(face), runtime] = args;
  return (await loadFace(face, manifest, resolveUrl, policy, wasmUrl, runtime)).font;
}
