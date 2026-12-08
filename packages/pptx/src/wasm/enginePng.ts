import { canvasPngAvailable, canvasUnavailable, MAX_SLIDE_PNG_PIXELS, MAX_SLIDE_PNG_SIDE, slideListToPng, type PptxPngBackground } from '../render/png';
import { decodeBrowserPresentationImage, isSvgImage, MAX_IMAGE_DIMENSION, MAX_SVG_BYTES } from '../render/browserImage';
import { frameAssetIds } from '../session/frame';
import type { PptxFontFace, SlideDisplayList } from '../types';

const MAX_WORKER_SVG_BITMAPS = (MAX_SLIDE_PNG_SIDE / MAX_IMAGE_DIMENSION) ** 2;

/** What an engine needs to draw one slide. The presentation handle builds it; each engine reads what it uses. */
export interface PptxPngEngine {
  /** The slide laid out for export, leaving hit testing on the slide it had. */
  displayList(slide: number): SlideDisplayList;
  /** A picture's display bytes, after TIFF and metafile conversion, or undefined. */
  media(assetId: string): Uint8Array | undefined | Promise<Uint8Array | undefined>;
  decodeSvg?(assetId: string, bytes: Uint8Array, pixels: number): Promise<ImageBitmap | null>;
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
      engine.doc as Parameters<typeof fontLayout.defaultFontLayout>[0], target.id, measured, options.fonts, options.signal);
    list = layout.list;
    fonts = [...layout.fonts, ...(options.fonts ?? [])];
  } else {
    list = engine.displayList(target.slide);
    fonts = [...engine.fonts(), ...(options.fonts ?? [])];
  }
  const images = new Map<string, CanvasImageSource>();
  const closeImages = () => {
    for (const image of images.values()) (image as { close?: () => void }).close?.();
    images.clear();
  };
  const workerSignal = engine.decodeSvg && options.signal;
  workerSignal?.addEventListener('abort', closeImages, { once: true });
  let remainingBitmaps = MAX_WORKER_SVG_BITMAPS;
  let remainingPixels = MAX_SLIDE_PNG_PIXELS;
  try {
    for (const assetId of frameAssetIds(list)) {
      options.signal?.throwIfAborted();
      const source = engine.media(assetId);
      const bytes = source instanceof Promise ? await source : source;
      if (!bytes?.byteLength) continue;
      const svg = isSvgImage(bytes);
      if (bytes.byteLength > MAX_SVG_BYTES && (svg || /\.svg$/i.test(assetId))) continue;
      if (svg && engine.decodeSvg) {
        if (!remainingBitmaps || !remainingPixels) continue;
        const bitmap = await engine.decodeSvg(assetId, bytes, remainingPixels);
        if (!bitmap) continue;
        images.set(assetId, bitmap);
        remainingBitmaps--;
        remainingPixels -= bitmap.width * bitmap.height;
      } else if (!svg || typeof Image !== 'undefined') {
        const image = await decodeBrowserPresentationImage(bytes, 'image could not decode').catch(() => null);
        if (image) images.set(assetId, image);
      }
    }
    return await slideListToPng(list, {
      ...options, fonts, resolveImage: (assetId) => images.get(assetId) ?? null,
    });
  } finally {
    workerSignal?.removeEventListener('abort', closeImages);
    closeImages();
  }
}

export default renderPng;
