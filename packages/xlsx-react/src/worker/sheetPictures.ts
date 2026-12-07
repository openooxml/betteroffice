import type { PictureSource } from '@betteroffice/xlsx';
import { readImageHeader } from './imageHeader';

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
};
const MAX_BITMAP_BYTES = 256 * 1024 * 1024;
const MAX_DECODED_PICTURE_BYTES = 64 * 1024 * 1024;
const MAX_PART_BYTES = 64 * 1024 * 1024;
const MAX_CONCURRENT_READS = 4;

/**
 * Resolves PNG and JPEG pictures within a 256 MiB bitmap budget and repaints when they are ready.
 * `dispose` closes the decoded pictures.
 */
export function sheetPictures(
  read: (assetId: string) => Promise<ArrayBuffer>,
  repaint: () => void,
): ((assetId: string) => PictureSource | null) & { dispose(): void } {
  const images = new Map<string, ImageBitmap>();
  const requests = new Map<string, 'pending' | 'retry' | 'failed'>();
  const queue = new Map<string, { type: string; retried: boolean }>();
  let bitmapBytes = 0;
  let reservedBytes = 0;
  let activeReads = 0;
  let repaintPending = false;
  let disposed = false;

  function scheduleRepaint(): void {
    if (repaintPending) return;
    repaintPending = true;
    const flush = () => {
      repaintPending = false;
      if (!disposed) repaint();
    };
    if (typeof requestAnimationFrame === 'function') requestAnimationFrame(flush);
    else queueMicrotask(flush);
  }

  async function load(assetId: string, type: string, retried: boolean): Promise<void> {
    let bytes: ArrayBuffer;
    try {
      bytes = await read(assetId);
    } catch {
      if (!disposed) requests.set(assetId, retried ? 'failed' : 'retry');
      return;
    }
    if (disposed) return;
    if (bytes.byteLength > MAX_PART_BYTES) {
      requests.set(assetId, 'failed');
      return;
    }
    const header = readImageHeader(bytes);
    if (!header || header.type !== type) {
      requests.set(assetId, 'failed');
      return;
    }
    const estimatedBytes = header.width * header.height * 4;
    if (estimatedBytes > Math.min(MAX_DECODED_PICTURE_BYTES, MAX_BITMAP_BYTES - bitmapBytes - reservedBytes)) {
      requests.set(assetId, 'failed');
      return;
    }

    let bitmap: ImageBitmap;
    reservedBytes += estimatedBytes;
    try {
      bitmap = await createImageBitmap(new Blob([bytes], { type: header.type }));
    } catch {
      if (!disposed) requests.set(assetId, 'failed');
      return;
    } finally {
      if (!disposed) reservedBytes -= estimatedBytes;
    }

    const size = bitmap.width * bitmap.height * 4;
    if (disposed || bitmapBytes + reservedBytes + size > MAX_BITMAP_BYTES) {
      bitmap.close?.();
      if (!disposed) requests.set(assetId, 'failed');
      return;
    }
    images.set(assetId, bitmap);
    bitmapBytes += size;
    requests.delete(assetId);
    scheduleRepaint();
  }

  function drainReads(): void {
    for (const [assetId, { type, retried }] of queue) {
      if (disposed || activeReads >= MAX_CONCURRENT_READS) break;
      queue.delete(assetId);
      activeReads++;
      void load(assetId, type, retried).finally(() => {
        activeReads--;
        drainReads();
      });
    }
  }

  const resolve = (assetId: string): PictureSource | null => {
    if (disposed) return null;
    const image = images.get(assetId);
    if (image) return image;
    const status = requests.get(assetId);
    if (status === 'pending' || status === 'failed') return null;
    const extension = assetId.slice(assetId.lastIndexOf('.') + 1).toLowerCase();
    if (!Object.prototype.hasOwnProperty.call(IMAGE_TYPES, extension) || typeof createImageBitmap !== 'function') {
      requests.set(assetId, 'failed');
      return null;
    }
    requests.set(assetId, 'pending');
    queue.set(assetId, { type: IMAGE_TYPES[extension]!, retried: status === 'retry' });
    drainReads();
    return null;
  };
  return Object.assign(resolve, {
    dispose() {
      disposed = true;
      queue.clear();
      requests.clear();
      for (const bitmap of images.values()) bitmap.close?.();
      images.clear();
      bitmapBytes = 0;
      reservedBytes = 0;
    },
  });
}
