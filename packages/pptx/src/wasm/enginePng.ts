import { beforePictureDeadline, canvasPngAvailable, canvasUnavailable, pictureUnavailable, slideListToPng, slidePngRequest, type PptxPngBackground } from '../render/png';
import {
  browserPresentationImageBlob, decodeBrowserPresentationImage, isSvgImage, MAX_BITMAP_PIXELS, MAX_SVG_BYTES,
  needsElementDecode, rasterizeAndCloseBitmap,
} from '../render/browserImage';
import { clampCrop } from '../render/canvas';
import type { SvgDecodeSize } from '../session/commandSvgDecoding';
import { frameAssetIds, frameImages } from '../session/frame';
import type { PptxFontFace, SlideDisplayList } from '../types';
import type { FontPolicyOption, HostFontFaceLoader } from '@betteroffice/shared/pptxDefaultFonts';

const MAX_WORKER_SVG_REQUESTS = 64;
const PICTURE_DEADLINE_MS = 20_000;

/** What an engine needs to draw one slide. The presentation handle builds it; each engine reads what it uses. */
export interface PptxPngEngine extends FontPolicyOption {
  loadHostFontFace?: HostFontFaceLoader;
  /** The slide laid out for export, leaving hit testing on the slide it had. */
  displayList(slide: number): SlideDisplayList;
  /** A picture's display bytes, after TIFF and metafile conversion, or undefined. */
  media(assetId: string, deadline: number): Uint8Array | undefined | Promise<Uint8Array | undefined>;
  decodeSvg?(assetId: string, bytes: Uint8Array, pixels: number, size: SvgDecodeSize, deadline: number):
    Promise<ImageBitmap | OffscreenCanvas | HTMLCanvasElement | null>;
  pictureProgress?(): void;
  /** The faces layout measured with, by the engine's id for each. */
  fonts(): Array<PptxFontFace & { id: number; fallback?: boolean }>;
  /** The engine document and renderer, for engines that render PNG themselves. */
  doc: unknown;
  renderer: unknown;
}

export interface PptxEnginePngOptions {
  scale?: number;
  background?: PptxPngBackground;
  maxShadowPixels?: number;
  signal?: AbortSignal;
  fonts?: ReadonlyArray<PptxFontFace>;
}

/** Which engine this module draws with; the native package swaps in its own. */
export const engineKind: 'wasm' | 'native' = 'wasm';

let fontLayout: typeof import('./enginePngFonts') | undefined;

/** Frees the export renderer an export kept for `document`. */
export function releasePng(document: object): void {
  fontLayout?.releaseDefaultFontLayout(document);
}

function decodesOnlyWithDocument(bytes: Uint8Array): boolean {
  try { return needsElementDecode(browserPresentationImageBlob(bytes)); } catch { return false; }
}

function closeImage(image: CanvasImageSource | null): void {
  (image as { close?: () => void } | null)?.close?.();
}

function pictureSizes(list: SlideDisplayList, scale: number): Map<string, SvgDecodeSize> {
  const sizes = new Map<string, SvgDecodeSize>();
  const scaled = (value: number) => Number.isFinite(value * scale) ? Math.max(0, value * scale) : 0;
  for (const image of frameImages(list.primitives)) {
    if (!image.assetId) continue;
    const size = sizes.get(image.assetId) ?? { width: 0, height: 0, tileScaleX: 0, tileScaleY: 0 };
    if (image.tile) {
      size.tileScaleX = Math.max(size.tileScaleX, scaled(image.tile.scaleX));
      size.tileScaleY = Math.max(size.tileScaleY, scaled(image.tile.scaleY));
    } else {
      const { w, h } = image.destination ?? image;
      const { crop } = image;
      const keptX = 1 - clampCrop(crop?.left) - clampCrop(crop?.right);
      const keptY = 1 - clampCrop(crop?.top) - clampCrop(crop?.bottom);
      if (keptX > 0 && keptY > 0) {
        size.width = Math.max(size.width, scaled(w / keptX));
        size.height = Math.max(size.height, scaled(h / keptY));
      }
    }
    sizes.set(image.assetId, size);
  }
  return sizes;
}

/**
 * Paints a slide through the canvas. With a document and the slide's ID it lays that slide out again with the faces the presentation
 * registered, any new family in `options.fonts`, and the bundled faces for the rest, as the native export does.
 */
export async function renderPng(engine: PptxPngEngine, target: { slide: number; id?: string }, options: PptxEnginePngOptions): Promise<Uint8Array> {
  if (!canvasPngAvailable()) throw canvasUnavailable();
  let list: SlideDisplayList;
  let fonts: ReadonlyArray<PptxFontFace>;
  if (engine.doc && target.id !== undefined) {
    const measured = engine.fonts();
    fontLayout ??= await import('./enginePngFonts');
    const layout = await fontLayout.defaultFontLayout(
      engine.doc as Parameters<typeof fontLayout.defaultFontLayout>[0], target.id, measured, options.fonts, options.signal,
      engine.fontPolicy, engine.loadHostFontFace, engine.appFontFaces);
    list = layout.list;
    fonts = [...layout.fonts, ...(options.fonts ?? [])];
  } else {
    list = engine.displayList(target.slide);
    fonts = [...engine.fonts(), ...(options.fonts ?? [])];
  }
  const sizes = engine.decodeSvg && pictureSizes(list, slidePngRequest(list, options).scale);
  const deadline = Date.now() + PICTURE_DEADLINE_MS;
  const images = new Map<string, CanvasImageSource>();
  const workerSignal = engine.decodeSvg && options.signal;
  const progress = engine.pictureProgress;
  const progressTimer = sizes?.size && progress && !workerSignal?.aborted ? setInterval(() => {
    if (Date.now() < deadline) progress();
    else clearInterval(progressTimer);
  }, 1000) : undefined;
  const closeImages = () => {
    clearInterval(progressTimer);
    for (const image of images.values()) closeImage(image);
    images.clear();
  };
  workerSignal?.addEventListener('abort', closeImages, { once: true });
  let remainingRequests = MAX_WORKER_SVG_REQUESTS;
  let remainingPixels = MAX_BITMAP_PIXELS;
  try {
    for (const assetId of sizes?.keys() ?? frameAssetIds(list)) {
      options.signal?.throwIfAborted();
      if (sizes && Date.now() >= deadline) break;
      const source = engine.media(assetId, deadline);
      const bytes = source instanceof Promise ? await source : source;
      if (sizes && Date.now() >= deadline) break;
      if (!bytes?.byteLength) continue;
      if (engine.decodeSvg && sizes && isSvgImage(bytes)) {
        if (bytes.byteLength > MAX_SVG_BYTES || !remainingRequests || !remainingPixels) continue;
        remainingRequests--;
        const image = await engine.decodeSvg(assetId, bytes, remainingPixels, sizes.get(assetId)!, deadline);
        if (!image) continue;
        if (options.signal?.aborted || Date.now() >= deadline) {
          closeImage(image);
          continue;
        }
        images.set(assetId, image);
        remainingPixels -= image.width * image.height;
      } else {
        if (!engine.decodeSvg && typeof Image === 'undefined' && decodesOnlyWithDocument(bytes)) {
          throw pictureUnavailable('svg');
        }
        const decoded = decodeBrowserPresentationImage(bytes, 'image could not decode').catch(() => null);
        const image = sizes ? await beforePictureDeadline(deadline, decoded, closeImage) : await decoded;
        if (!image) continue;
        if (options.signal?.aborted) {
          closeImage(image);
          options.signal.throwIfAborted();
        }
        const drawable = sizes && typeof ImageBitmap === 'function' && image instanceof ImageBitmap
          ? rasterizeAndCloseBitmap(image) : image;
        if (drawable) images.set(assetId, drawable);
      }
    }
    clearInterval(progressTimer);
    return await slideListToPng(list, {
      ...options, fonts, resolveImage: (assetId) => images.get(assetId) ?? null,
    });
  } finally {
    workerSignal?.removeEventListener('abort', closeImages);
    closeImages();
  }
}

export default renderPng;
