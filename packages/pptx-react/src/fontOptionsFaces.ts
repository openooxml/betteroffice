import { HOST_FONT_MAX_BYTES } from '../../../shared/pptxDefaultFonts';
import { decodeWoff2AppFace } from '../../../shared/woff2AppFace';

export { isWoff2 } from '../../../shared/woff2AppFace';

export const fontOptionsDeadline = {
  start(ms: number, expire: () => void) {
    const timer = setTimeout(expire, ms);
    return () => clearTimeout(timer);
  },
};

export class UnsupportedAppFont extends Error {
  constructor(format: string) { super(`PptxEditor does not support ${format} fonts yet.`); }
}

export function appFontError(data: ArrayBuffer | Uint8Array): Error | undefined {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  const signature = String.fromCharCode(...bytes.subarray(0, 4));
  if (signature === 'wOFF') return new UnsupportedAppFont('WOFF');
  if (signature !== '\x00\x01\x00\x00' && signature !== 'OTTO' && signature !== 'true' && signature !== 'wOF2') {
    return new Error('Invalid TTF or OTF font signature');
  }
}

export function sfntAppFace<T extends ArrayBuffer | Uint8Array>(family: string, data: T): Promise<T | ArrayBuffer> {
  return decodeWoff2AppFace(family, data, (bytes, options) =>
    import('@betteroffice/pptx').then(({ decodeFontFace }) => decodeFontFace(bytes, options)));
}

export function untilAborted<T>(work: Promise<T>, signal: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    const abort = () => reject(signal.reason);
    if (signal.aborted) abort();
    else signal.addEventListener('abort', abort, { once: true });
    void work.then(resolve, reject).finally(() => signal.removeEventListener('abort', abort));
  });
}

export function createAppFontLoader() {
  const requests = new Map<string, { bytes: Promise<ArrayBuffer>; signal: AbortSignal; loaded?: boolean }>();
  return (family: string, src: string, owner: AbortSignal, wait?: number): Promise<ArrayBuffer> => {
    owner.throwIfAborted();
    const existing = requests.get(src);
    if (existing && (existing.loaded || !existing.signal.aborted)) return existing.bytes;
    const controller = new AbortController();
    const { signal } = controller;
    const abort = () => controller.abort(owner.reason);
    owner.addEventListener('abort', abort, { once: true });
    const stop = wait === undefined ? undefined
      : fontOptionsDeadline.start(wait, () => controller.abort(new Error(`Timed out loading font ${src}`)));
    const bytes = untilAborted((async () => {
      const response = await fetch(src, { signal });
      if (!response.ok) throw new Error(`Failed to fetch font ${src}: HTTP ${response.status}`);
      const data = await response.arrayBuffer();
      if (!data.byteLength || data.byteLength > HOST_FONT_MAX_BYTES) throw new Error(`Invalid font size for ${src}`);
      return data;
    })(), signal).finally(() => {
      stop?.();
      owner.removeEventListener('abort', abort);
    }).then(async (data) => {
      const font = await sfntAppFace(family, data);
      const error = appFontError(font);
      if (error) throw error;
      return font;
    });
    const entry = { bytes, signal, loaded: false };
    requests.set(src, entry);
    void bytes.then(() => { entry.loaded = true; }, () => { if (requests.get(src) === entry) requests.delete(src); });
    return bytes;
  };
}
