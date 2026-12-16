import { compileSessionWasm } from '@betteroffice/shared/office-session/wasm';
import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import { metafileWasmAssetUrl } from '../wasm/asset';
import { metafileSvgBindings } from '../wasm/engine';

const MAX_SOURCE_BYTES = 16 * 1024 * 1024;
const RETRY_DELAYS_MS = [5_000, 30_000, 120_000];

/** @internal */
export function isMetafileSource(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4 || bytes.byteLength > MAX_SOURCE_BYTES) return false;
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const header = data.getUint32(0, true);
  return header === 0x9ac6cdd7 || header === 0x00090001 || header === 0x00090002 ||
    (header === 1 && data.byteLength >= 44 && data.getUint32(40, true) === 0x464d4520);
}

/** @internal */
export interface MetafileSvgModule {
  MetafileConverter: new () => {
    toSvg(bytes: Uint8Array): Uint8Array | undefined;
    free?(): void;
  };
}

export type MetafileSvgModuleLoader = () => Promise<MetafileSvgModule>;

export const commandMetafileSvgModule = {
  async load(): Promise<MetafileSvgModule> {
    const module = await metafileSvgBindings();
    const url = metafileWasmAssetUrl();
    await module.default({ module_or_path: url.protocol === 'file:' ? await compileSessionWasm(url) : url });
    return module;
  },
};

function contentKey(assetId: string, bytes: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (const byte of bytes) hash = Math.imul(hash ^ byte, 0x01000193) >>> 0;
  return JSON.stringify([assetId, bytes.byteLength, hash]);
}

export function createMetafileSvg(
  load: MetafileSvgModuleLoader = () => commandMetafileSvgModule.load(),
  now: () => number = Date.now,
) {
  let Converter: MetafileSvgModule['MetafileConverter'] | undefined;
  let converter: InstanceType<MetafileSvgModule['MetafileConverter']> | undefined;
  let loading: Promise<void> | undefined;
  let attempts = 0;
  let retryAt: number | undefined;
  const cache = new Map<string, Uint8Array | { error: unknown } | undefined>();
  return {
    start(): Promise<void> {
      if (loading && (retryAt === undefined || now() < retryAt)) return loading;
      const delay = RETRY_DELAYS_MS[attempts++];
      retryAt = undefined;
      loading = Promise.resolve().then(load).then(({ MetafileConverter }) => {
        converter = new MetafileConverter();
        Converter = MetafileConverter;
      }).catch((error) => {
        if (delay !== undefined) retryAt = now() + delay;
        throw error;
      });
      return loading;
    },
    retryIn(): number | undefined {
      if (retryAt !== undefined) return Math.max(0, retryAt - now());
      return loading ? undefined : 0;
    },
    ready(): boolean { return converter !== undefined; },
    convertForExport(bytes: Uint8Array): Uint8Array | undefined {
      if (!Converter || bytes.byteLength > MAX_SOURCE_BYTES) return undefined;
      const exportConverter = new Converter();
      try {
        const output = exportConverter.toSvg(bytes);
        return output && new Uint8Array(output);
      } finally {
        exportConverter.free?.();
      }
    },
    convert(assetId: string, bytes: Uint8Array): Uint8Array | undefined {
      if (!converter || bytes.byteLength > MAX_SOURCE_BYTES) return undefined;
      const key = contentKey(assetId, bytes);
      if (cache.has(key)) {
        const cached = cache.get(key);
        if (cached && 'error' in cached) throw cached.error;
        return cached;
      }
      let svg: Uint8Array | undefined;
      try {
        const output = converter.toSvg(bytes);
        if (output) svg = new Uint8Array(output);
      } catch (error) {
        if (isEngineTrap(error)) {
          cache.set(key, { error });
          throw error;
        }
      }
      cache.set(key, svg);
      return svg;
    },
  };
}

export type MetafileSvg = ReturnType<typeof createMetafileSvg>;
