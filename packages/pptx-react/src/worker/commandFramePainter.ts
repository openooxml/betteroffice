import { frameAssetIds, browserFrameImages, prepareTextFamilies } from '@betteroffice/pptx/worker';
import { paintSlide, sizeCanvasForSlide } from '@betteroffice/pptx';
import type { PaintFontCoverage, PaintSlideOptions } from '@betteroffice/pptx';
import type { SlideDisplayList } from '@betteroffice/pptx';
import type { PresentationCommandFrame } from '@betteroffice/pptx/worker';
import { buildCompositeRaster, buildRaster, createSlideRasterImages, slideRasterCache, zero,
  type MediaLease, type RasterEntry, type SlideComposite } from '../../../../shared/office-session/render/pptxSlideRaster';
import { invalidateCommandFrameCanvas, rasters, lease, type CommandFrameLease, type CommandFrameRaster } from './commandFrameRasters';
import type { PeerlessConfirmedFrame, PeerlessPaintCheckpoint, PeerlessViewPainters, PeerlessViewSnapshot } from './peerlessViewStore';

export { commandFrameRaster, retainCommandFrameRaster } from './commandFrameRasters';
export type { CommandFrameRaster, CommandFrameLease } from './commandFrameRasters';
export { applyPrimitiveTransform } from '../../../../shared/office-session/render/pptxSlideRaster';
export { decodeCommandDisplayList } from '@betteroffice/pptx/worker';

export function createCommandFrameImages(options: { maxDimension?: number; reuse?: object } = {}) {
  return createSlideRasterImages<HTMLCanvasElement, SlideDisplayList>({
    images: () => browserFrameImages({ maxDimension: options.maxDimension }), frameAssetIds, reuse: options.reuse });
}
export type CommandFrameImages = ReturnType<typeof createCommandFrameImages>;
type CommandFrameComposite = SlideComposite<HTMLCanvasElement>;
type FrameRasters<R extends CommandFrameComposite> = WeakMap<PeerlessConfirmedFrame, Map<number, RasterEntry<HTMLCanvasElement, R>>>;
const composites = new WeakMap<CommandFrameImages, FrameRasters<CommandFrameComposite>>();

export interface CommandFramePainterOptions {
  scale?: number;
  dpr?: number;
  images?: CommandFrameImages;
  retainLayers?: boolean;
  current?(frame?: PeerlessConfirmedFrame): boolean;
  beforeCommit?(current: () => boolean): Promise<void>;
  compose?(raster: CommandFrameRaster, frame: PeerlessConfirmedFrame, view: PeerlessViewSnapshot): {
    canvas: HTMLCanvasElement; release(): void;
  } | undefined;
  onCommit?(frame: PeerlessConfirmedFrame, view: PeerlessViewSnapshot): void;
  onAdopt?(frame: PeerlessConfirmedFrame): void;
  fontCoverage?: PaintFontCoverage;
}

export function createCommandFramePainter(
  canvas: HTMLCanvasElement, options: CommandFramePainterOptions = {},
): Pick<PeerlessViewPainters, 'paintFrame'> & {
  checkpoint(pixels?: boolean): PeerlessPaintCheckpoint;
  whenPainted(): Promise<boolean>;
  resync?(): void;
  cancel(): void;
  freeze(): void;
  dispose(): void;
} {
  const scale = options.scale ?? 1;
  const dpr = options.dpr ?? canvas.ownerDocument.defaultView?.devicePixelRatio ?? 1;
  const images = options.images ?? createCommandFrameImages();
  const compositeCache: FrameRasters<CommandFrameComposite> | undefined =
    options.retainLayers === false ? composites.get(images) ?? new WeakMap() : undefined;
  if (compositeCache) {
    composites.set(images, compositeCache);
  }
  let disposed = false;
  let paintId = 0;
  let displayed: CommandFrameLease<CommandFrameComposite> | undefined;
  let activeMedia: MediaLease | undefined;
  let pending: { lease: CommandFrameLease<CommandFrameComposite>; frame: PeerlessConfirmedFrame; view: PeerlessViewSnapshot;
    media: PresentationCommandFrame['media']; cancel(): void } | undefined;
  const checkpoints = new Set<() => void>();
  let completion = Promise.resolve(false);
  const current = (frame?: PeerlessConfirmedFrame) => !disposed && (options.current?.(frame) ?? true);
  const cancel = () => { paintId += 1; pending?.cancel(); pending = undefined; };
  const painter: ReturnType<typeof createCommandFramePainter> = {
    checkpoint(includePixels = true) {
      const savedPaintId = paintId;
      const savedPending = pending && { ...pending, lease: pending.lease.retain() };
      const savedLease = displayed?.retain();
      const savedCompletion = completion;
      const savedMedia = activeMedia?.retain();
      let pixels: HTMLCanvasElement | undefined;
      if (includePixels && displayed) {
        pixels = canvas.ownerDocument.createElement('canvas');
        pixels.width = canvas.width;
        pixels.height = canvas.height;
        try {
          const ctx = pixels.getContext('2d');
          if (!ctx) throw new Error('Slide canvas is unavailable');
          ctx.drawImage(canvas, 0, 0);
        } catch (error) {
          savedLease?.release(); savedPending?.lease.release(); savedMedia?.release();
          zero(pixels); throw error;
        }
      }
      const width = canvas.style.width;
      const height = canvas.style.height;
      let settled = false;
      const finish = () => {
        if (settled) return;
        settled = true;
        checkpoints.delete(finish);
        savedLease?.release(); savedPending?.lease.release(); savedMedia?.release();
        if (pixels) zero(pixels);
      };
      checkpoints.add(finish);
      return Object.assign(() => {
        if (settled) return;
        if (!current() || paintId > savedPaintId + 1) { finish(); return; }
        cancel();
        try {
          displayed?.release();
          displayed = savedLease?.retain();
          activeMedia?.release(); activeMedia = savedMedia?.retain();
          completion = savedCompletion;
          if (pixels) {
            invalidateCommandFrameCanvas(canvas);
            canvas.width = pixels.width;
            canvas.height = pixels.height;
            canvas.style.width = width;
            canvas.style.height = height;
            canvas.getContext('2d')?.drawImage(pixels, 0, 0);
          }
          if (savedPending) painter.paintFrame(savedPending.frame, savedPending.view, savedPending.media);
        } finally { finish(); }
      }, { commit: finish });
    },
    paintFrame(frame, view, suppliedMedia = []) {
      if (!current(frame) || scale <= 0 || dpr <= 0) return;
      cancel();
      const id = paintId;
      const valid = () => current(frame) && paintId === id;
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new Error('Slide canvas is unavailable');
      const nextMedia = images.pin(frame, suppliedMedia);
      activeMedia?.release();
      activeMedia = nextMedia;
      const factor = scale * dpr;
      const factory = () => canvas.ownerDocument.createElement('canvas');
      const fontCoverage = options.fontCoverage;
      function cachedRaster<R extends CommandFrameComposite>(
        cache: FrameRasters<R>,
        build: (heldMedia: MediaLease, jobs: Promise<void>[], remove: () => void) => RasterEntry<HTMLCanvasElement, R>,
      ): RasterEntry<HTMLCanvasElement, R> {
        let byFactor = cache.get(frame);
        if (!byFactor) { byFactor = new Map(); cache.set(frame, byFactor); }
        let entry = byFactor.get(factor);
        if (entry) return entry;
        const heldMedia = nextMedia.retain();
        const jobs = [heldMedia.ready];
        try {
          entry = build(heldMedia, jobs, () => {
            if (byFactor!.get(factor) !== entry) return;
            byFactor!.delete(factor);
            if (!byFactor!.size) cache.delete(frame);
          });
          byFactor.set(factor, entry);
          return entry;
        } catch (error) {
          activeMedia?.release(); activeMedia = undefined;
          heldMedia.release();
          completion = Promise.allSettled(jobs).then(() => false);
          throw error;
        }
      }
      const retained = compositeCache ? undefined : cachedRaster(rasters, (heldMedia, jobs, remove) => {
        const { byKey, pool } = slideRasterCache<HTMLCanvasElement>(images);
        return buildRaster(factory, frame.displayList, dpr, scale, heldMedia, byKey, pool, jobs, remove,
          { sizeCanvasForSlide, paintSlide: (context, list: SlideDisplayList, ratio, zoom, paint) =>
            paintSlide(context, list, ratio, zoom, { ...paint, fontCoverage }) });
      });
      const entry = retained ?? cachedRaster(compositeCache!, (heldMedia, jobs, remove) => {
        const { pool } = slideRasterCache<HTMLCanvasElement>(images);
        let fontFamily: PaintSlideOptions['fontFamily'];
        if (fontCoverage) jobs.push(prepareTextFamilies(frame.displayList, fontCoverage).then((families) => {
          fontFamily = ({ family, bold, italic }) => {
            const prepared = families(family, bold, italic);
            return prepared === family ? undefined : prepared;
          };
        }));
        return buildCompositeRaster(factory, frame.displayList, dpr, scale, heldMedia, pool, jobs, remove,
          { sizeCanvasForSlide, paintSlide: (context, list: SlideDisplayList, ratio, zoom, paint) =>
            paintSlide(context, list, ratio, zoom, { ...paint, fontFamily }) });
      });
      const candidate = lease(entry);
      let settle!: (painted: boolean) => void;
      let reject!: (error: unknown) => void;
      let finished = false;
      completion = new Promise<boolean>((done, fail) => { settle = done; reject = fail; });
      const job = { lease: candidate, frame, view, media: suppliedMedia, cancel() {
        if (finished) return;
        finished = true;
        candidate.release();
        if (pending === job) {
          pending = undefined;
          activeMedia?.release(); activeMedia = undefined;
        }
        void candidate.ready.then(() => settle(false), () => settle(false));
      } };
      pending = job;
      void candidate.ready.then(async () => {
        if (!valid() || finished || (compositeCache && !candidate.raster.ready)) { job.cancel(); return; }
        if (options.beforeCommit) await options.beforeCommit(valid);
        if (!valid() || finished) { job.cancel(); return; }
        const composed = retained && options.compose?.(retained.raster, frame, view);
        try {
          if (!valid() || finished) { job.cancel(); return; }
          invalidateCommandFrameCanvas(canvas);
          sizeCanvasForSlide(canvas, frame.displayList, dpr, scale);
          ctx.save();
          ctx.setTransform(1, 0, 0, 1, 0, 0);
          ctx.clearRect(0, 0, canvas.width, canvas.height);
          ctx.drawImage(composed?.canvas ?? candidate.raster.canvas, 0, 0);
          ctx.restore();
          const previous = displayed;
          displayed = candidate;
          pending = undefined;
          finished = true;
          try { options.onCommit?.(frame, view); } finally { previous?.release(); }
        } finally { composed?.release(); }
        settle(true);
      }).catch((error: unknown) => {
        if (finished) { if (valid()) reject(error); else settle(false); return; }
        finished = true;
        candidate.release();
        if (pending === job) {
          pending = undefined;
          activeMedia?.release(); activeMedia = undefined;
        }
        if (valid()) reject(error); else settle(false);
      });
    },
    whenPainted: () => completion,
    resync() {},
    cancel,
    freeze() {
      cancel();
      for (const finish of checkpoints) finish();
      activeMedia?.release(); activeMedia = undefined;
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      cancel();
      for (const finish of checkpoints) finish();
      displayed?.release(); displayed = undefined;
      activeMedia?.release(); activeMedia = undefined;
      if (!options.images) images.dispose();
    },
  };
  return painter;
}
