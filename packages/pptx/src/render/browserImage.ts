import { isTiff } from '@betteroffice/shared/media';
import { keepQuarterTurn, quarterTurnOf, storedPicture } from '@betteroffice/shared/cameraTag';
import { rasterImageSize, type ImageSize } from './imageSize';

/** @internal */
export const MAX_BITMAP_PIXELS = 33_554_432;
const SVG_MEDIA_TYPE = 'image/svg+xml';
/** @internal */
export const MAX_SVG_BYTES = 4_194_304;
/** @internal */
export const MAX_IMAGE_DIMENSION = 4096;
const decodeScales = new WeakMap<CanvasImageSource, { x: number; y: number }>();
type BrowserImage = ImageBitmap | HTMLImageElement | HTMLCanvasElement | OffscreenCanvas;

export interface PresentationImageDecodeOptions {
  maxDimension?: number;
}

export function imageDecodeScale(source: CanvasImageSource): { x: number; y: number } {
  return decodeScales.get(source) ?? { x: 1, y: 1 };
}

export function setImageDecodeScale(source: CanvasImageSource, scale: { x: number; y: number }): void {
  decodeScales.set(source, scale);
}

export function browserPresentationImageBlob(bytes: Uint8Array): Blob {
  if (isTiff(bytes)) {
    throw new Error('TIFF images require worker conversion');
  }
  const bitmap = wmfBitmap(bytes) ?? emfBitmap(bytes);
  if (bitmap) return new Blob([bitmap], { type: 'image/bmp' });
  return svgBlob(bytes) ?? new Blob([bytes.slice()]);
}

export function needsElementDecode(blob: Blob): boolean {
  return blob.type === SVG_MEDIA_TYPE;
}

/** @internal */
export function isSvgImage(bytes: Uint8Array): boolean {
  return looksLikeSvg(new TextDecoder().decode(bytes.subarray(0, 4096)));
}

/** @internal */
export async function decodeSvgImage(bytes: Uint8Array, signal: AbortSignal): Promise<HTMLImageElement> {
  const blob = svgBlob(bytes);
  if (!blob) throw new Error('SVG could not decode');
  return decodeImageElement(blob, 'SVG could not decode', signal);
}

export async function decodeBrowserPresentationImage(
  bytes: Uint8Array,
  errorMessage: string,
  options: PresentationImageDecodeOptions = {}
): Promise<CanvasImageSource> {
  const blob = browserPresentationImageBlob(bytes);
  return decodeBrowserImageBlob(blob, errorMessage, options);
}

export async function decodeBrowserImageBlob(
  blob: Blob,
  errorMessage: string,
  options: PresentationImageDecodeOptions = {}
): Promise<CanvasImageSource> {
  const maximum = options.maxDimension ?? MAX_IMAGE_DIMENSION;
  if (!Number.isSafeInteger(maximum) || maximum < 1) throw new Error('invalid image dimension limit');
  if (needsElementDecode(blob)) {
    const source = await decodeImageElement(blob, errorMessage);
    return boundImage(source, { width: source.naturalWidth, height: source.naturalHeight }, maximum);
  }
  const bytes = new Uint8Array(await blob.arrayBuffer());
  const stored = storedPicture(bytes, blob.type);
  return keepQuarterTurn(await decodeRaster(stored?.blob ?? blob, bytes, errorMessage, maximum), stored?.quarterTurn);
}

async function decodeRaster(blob: Blob, bytes: Uint8Array, errorMessage: string, maximum: number): Promise<CanvasImageSource> {
  if (typeof createImageBitmap === 'function') {
    const original = rasterImageSize(bytes);
    if (original && Math.max(original.width, original.height) > maximum) {
      const factor = maximum / Math.max(original.width, original.height);
      const source = await createImageBitmap(blob, {
        resizeWidth: Math.max(1, Math.floor(original.width * factor)),
        resizeHeight: Math.max(1, Math.floor(original.height * factor)),
      });
      return boundImage(source, original, maximum);
    }
    const source = await createImageBitmap(blob);
    return boundImage(source, { width: source.width, height: source.height }, maximum);
  }
  const source = await decodeImageElement(blob, errorMessage);
  return boundImage(source, { width: source.naturalWidth, height: source.naturalHeight }, maximum);
}

async function decodeImageElement(blob: Blob, errorMessage: string, signal?: AbortSignal): Promise<HTMLImageElement> {
  signal?.throwIfAborted();
  const image = new Image();
  const url = URL.createObjectURL(blob);
  let abort: (() => void) | undefined;
  try {
    const source = await new Promise<HTMLImageElement>((resolve, reject) => {
      image.onload = () => resolve(image);
      image.onerror = () => reject(new Error(errorMessage));
      abort = () => reject(signal?.reason);
      signal?.addEventListener('abort', abort, { once: true });
      image.src = url;
    });
    signal?.throwIfAborted();
    return source;
  } finally {
    if (abort) signal?.removeEventListener('abort', abort);
    image.onload = image.onerror = null;
    URL.revokeObjectURL(url);
  }
}

/** @internal */
export function rasterizeImage(source: CanvasImageSource, width: number, height: number): OffscreenCanvas | HTMLCanvasElement | undefined {
  let canvas: OffscreenCanvas | HTMLCanvasElement | undefined;
  let ctx: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null | undefined;
  try {
    if (typeof OffscreenCanvas === 'function') {
      canvas = new OffscreenCanvas(width, height);
      ctx = canvas.getContext('2d');
    }
  } catch {
    canvas = undefined;
  }
  if (!ctx && typeof document !== 'undefined') {
    try {
      canvas = document.createElement('canvas');
      canvas.width = width;
      canvas.height = height;
      ctx = canvas.getContext('2d');
    } catch {
      canvas = undefined;
    }
  }
  if (!canvas || !ctx) return undefined;
  ctx.drawImage(source, 0, 0, width, height);
  return canvas;
}

/** @internal */
export function rasterizeAndCloseBitmap(bitmap: ImageBitmap): OffscreenCanvas | HTMLCanvasElement | undefined {
  try {
    const canvas = rasterizeImage(bitmap, bitmap.width, bitmap.height);
    if (canvas) keepQuarterTurn(canvas, quarterTurnOf(bitmap));
    if (canvas) setImageDecodeScale(canvas, imageDecodeScale(bitmap));
    return canvas;
  } finally {
    bitmap.close();
  }
}

async function boundImage(
  source: ImageBitmap | HTMLImageElement,
  natural: ImageSize,
  maximum: number,
): Promise<BrowserImage> {
  const width = 'naturalWidth' in source ? source.naturalWidth : source.width;
  const height = 'naturalHeight' in source ? source.naturalHeight : source.height;
  let result: BrowserImage = source;
  if (Math.max(width, height) > maximum) {
    const factor = maximum / Math.max(width, height);
    const canvas = rasterizeImage(source, Math.max(1, Math.floor(width * factor)), Math.max(1, Math.floor(height * factor)));
    if (canvas) {
      if ('close' in source && typeof source.close === 'function') source.close();
      try {
        result = typeof createImageBitmap === 'function' ? await createImageBitmap(canvas) : canvas;
      } catch {
        result = canvas;
      }
    }
  }
  const actualWidth = 'naturalWidth' in result ? result.naturalWidth : result.width;
  const actualHeight = 'naturalHeight' in result ? result.naturalHeight : result.height;
  if (natural.width !== actualWidth || natural.height !== actualHeight)
    setImageDecodeScale(result, { x: natural.width / actualWidth, y: natural.height / actualHeight });
  return result;
}

function looksLikeSvg(text: string): boolean {
  return /^\s*</.test(text) && text.slice(0, 1024).includes('<svg');
}

function svgBlob(bytes: Uint8Array): Blob | undefined {
  if (bytes.byteLength > MAX_SVG_BYTES) return;
  let text: string;
  try {
    text = new TextDecoder('utf-8', { fatal: true }).decode(bytes).replace(/^\ufeff/, '');
  } catch {
    return;
  }
  if (!looksLikeSvg(text)) return;
  return new Blob([withIntrinsicSize(text)], { type: SVG_MEDIA_TYPE });
}

function withIntrinsicSize(text: string): string {
  const tag = rootTag(text);
  if (!tag || /\s(?:width|height)\s*=/.test(text.slice(tag.start, tag.end))) return text;
  const box = text
    .slice(tag.start, tag.end)
    .match(/\sviewBox\s*=\s*(["'])\s*[-+.\deE]+[\s,]+[-+.\deE]+[\s,]+([-+.\deE]+)[\s,]+([-+.\deE]+)\s*\1/);
  const [width, height] = [Number(box?.[2]), Number(box?.[3])];
  if (!(width > 0) || !(height > 0)) return text;
  const at = tag.start + 4;
  return `${text.slice(0, at)} width="${width}" height="${height}"${text.slice(at)}`;
}

function rootTag(text: string): { start: number; end: number } | undefined {
  let start = 0;
  while (start < text.length) {
    if (/\s/.test(text[start])) start += 1;
    else if (text.startsWith('<!--', start)) start = past(text.indexOf('-->', start + 4), 3);
    else if (text.startsWith('<?', start)) start = past(text.indexOf('?>', start + 2), 2);
    else if (text.startsWith('<!', start)) start = past(declarationEnd(text, start + 2), 1);
    else break;
    if (start < 0) return;
  }
  if (!/^<svg[\s/>]/.test(text.slice(start, start + 5))) return;
  const end = declarationEnd(text, start + 4);
  return end < 0 ? undefined : { start, end };
}

function past(at: number, length: number): number {
  return at < 0 ? -1 : at + length;
}

function declarationEnd(text: string, from: number): number {
  let quote = '';
  let subset = false;
  for (let index = from; index < text.length; index += 1) {
    const character = text[index];
    if (quote) {
      if (character === quote) quote = '';
    } else if (subset && text.startsWith('<!--', index)) {
      index = past(text.indexOf('-->', index + 4), 2);
      if (index < 0) return -1;
    } else if (subset && text.startsWith('<?', index)) {
      index = past(text.indexOf('?>', index + 2), 1);
      if (index < 0) return -1;
    } else if (character === '"' || character === "'") quote = character;
    else if (character === '[') subset = true;
    else if (character === ']') subset = false;
    else if (character === '>' && !subset) return index;
  }
  return -1;
}

/**
 * A metafile's display bytes: `resolve`'s replay of it, unless the browser
 * path already draws it (a plain bitmap wrapper). Other images are unchanged.
 * @internal
 */
export function metafileImageBytes(bytes: Uint8Array, resolve?: () => Uint8Array | undefined): Uint8Array {
  if (!resolve || !isVectorMetafile(bytes)) return bytes;
  return resolve() ?? new Uint8Array();
}

/** @internal */
export function isVectorMetafile(bytes: Uint8Array): boolean {
  return !!(emfData(bytes) || wmfStart(bytes) >= 0) && !wmfBitmap(bytes, true) && !emfBitmap(bytes, true);
}

function emfData(bytes: Uint8Array): DataView | undefined {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  return data.byteLength >= 44 && data.getUint32(0, true) === 1 && data.getUint32(40, true) === 0x464d4520 ? data : undefined;
}

/** Where a WMF's header starts after an optional placeable header, or -1. */
function wmfStart(bytes: Uint8Array): number {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const start = data.byteLength >= 4 && data.getUint32(0, true) === 0x9ac6cdd7 ? 22 : 0;
  return data.byteLength >= start + 18 && [1, 2].includes(data.getUint16(start, true)) &&
    data.getUint16(start + 2, true) === 9 && data.getUint16(start + 4, true) === 0x0300 ? start : -1;
}

function emfBitmap(bytes: Uint8Array, check?: boolean): Uint8Array<ArrayBuffer> | undefined {
  const data = emfData(bytes);
  if (!data || data.byteLength < 108) return;
  const header = data.getUint32(4, true);
  if (header < 88 || header % 4 || header > data.byteLength - 8) return;
  const width = data.getInt32(16, true) - data.getInt32(8, true) + 1;
  const height = data.getInt32(20, true) - data.getInt32(12, true) + 1;
  const size = data.getUint32(header + 4, true);
  if (
    data.getUint32(header, true) !== 81 ||
    size < 80 ||
    size > data.byteLength - header - 8
  ) return;
  const at = (offset: number) => data.getInt32(header + offset, true);
  const bmi = data.getUint32(header + 48, true);
  const bits = data.getUint32(header + 56, true);
  const bitsBytes = data.getUint32(header + 60, true);
  if (
    at(24) !== data.getInt32(8, true) || at(28) !== data.getInt32(12, true) ||
    at(72) !== width || at(76) !== height ||
    at(32) !== 0 || at(36) !== 0 || at(40) !== width || at(44) !== height ||
    data.getUint32(header + 64, true) !== 0 ||
    data.getUint32(header + 68, true) !== 0x00cc0020 ||
    bmi < 80 || bmi + data.getUint32(header + 52, true) !== bits ||
    bits + bitsBytes !== size
  ) return;
  const end = header + size;
  if (
    data.getUint32(end, true) !== 14 ||
    data.getUint32(end + 4, true) !== data.byteLength - end
  ) return;
  return dibBitmap(bytes.subarray(header + bmi, end), width, height, check);
}

function wmfBitmap(bytes: Uint8Array, check?: boolean): Uint8Array<ArrayBuffer> | undefined {
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const start = wmfStart(bytes);
  if (start < 0 || data.getUint32(start + 6, true) * 2 !== data.byteLength - start) return;
  let originX = 0;
  let originY = 0;
  let windowWidth = 0;
  let windowHeight = 0;
  let anisotropic = false;
  let bitmap: Uint8Array<ArrayBuffer> | undefined;
  for (let offset = start + 18; offset + 6 <= data.byteLength;) {
    const size = data.getUint32(offset, true) * 2;
    const command = data.getUint16(offset + 4, true);
    if (size < 6 || size > data.byteLength - offset) return;
    if (command === 0) return size === 6 && offset + size === data.byteLength ? bitmap : undefined;
    if (bitmap) return;
    if (command === 0x0103) {
      if (size < 8 || data.getUint16(offset + 6, true) !== 8) return;
      anisotropic = true;
    } else if (command === 0x0107) {
      if (size < 8 || ![1, 2, 3, 4].includes(data.getUint16(offset + 6, true))) return;
    } else if (command === 0x020b || command === 0x020c) {
      if (size !== 10) return;
      const y = data.getInt16(offset + 6, true);
      const x = data.getInt16(offset + 8, true);
      if (command === 0x020b) {
        originX = x;
        originY = y;
      } else {
        if (!anisotropic) return;
        windowWidth = x;
        windowHeight = y;
      }
    } else if (command === 0x0b41) {
      if (
        size < 66 ||
        data.getUint32(offset + 6, true) !== 0x00cc0020 ||
        data.getInt16(offset + 14, true) !== 0 ||
        data.getInt16(offset + 16, true) !== 0 ||
        data.getInt16(offset + 18, true) !== windowHeight ||
        data.getInt16(offset + 20, true) !== windowWidth ||
        data.getInt16(offset + 22, true) !== originY ||
        data.getInt16(offset + 24, true) !== originX ||
        !windowWidth || !windowHeight
      ) return;
      bitmap = dibBitmap(
        bytes.subarray(offset + 26, offset + size),
        data.getInt16(offset + 12, true),
        data.getInt16(offset + 10, true),
        check
      );
      if (!bitmap) return;
    } else return;
    offset += size;
  }
}

function dibBitmap(
  bytes: Uint8Array,
  sourceWidth: number,
  sourceHeight: number,
  check?: boolean
): Uint8Array<ArrayBuffer> | undefined {
  if (bytes.length < 40) return;
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const width = data.getInt32(4, true);
  const height = data.getInt32(8, true);
  const bits = data.getUint16(14, true);
  if (
    data.getUint32(0, true) !== 40 ||
    width < 1 || !height || width * Math.abs(height) > MAX_BITMAP_PIXELS ||
    sourceWidth !== width || sourceHeight !== Math.abs(height) ||
    data.getUint16(12, true) !== 1 ||
    ![24, 32].includes(bits) ||
    data.getUint32(16, true) !== 0 ||
    data.getUint32(32, true) !== 0
  ) return;
  const pixelBytes = Math.ceil(width * bits / 32) * 4 * Math.abs(height);
  if (40 + pixelBytes !== bytes.length || ![0, pixelBytes].includes(data.getUint32(20, true))) return;
  if (check) return bytes as Uint8Array<ArrayBuffer>;
  const bitmap = new Uint8Array(14 + bytes.length);
  const header = new DataView(bitmap.buffer);
  header.setUint16(0, 0x4d42, true);
  header.setUint32(2, bitmap.length, true);
  header.setUint32(10, 54, true);
  bitmap.set(bytes, 14);
  return bitmap;
}
