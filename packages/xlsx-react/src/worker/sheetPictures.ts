import type { PictureSource } from '@betteroffice/xlsx';

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp',
};
const MAX_BITMAP_BYTES = 256 * 1024 * 1024;
const MAX_PART_BYTES = 64 * 1024 * 1024;
const MAX_CONCURRENT_READS = 4;

export function sheetPictures(
  read: (assetId: string) => Promise<ArrayBuffer>,
  repaint: () => void,
): ((assetId: string) => PictureSource | null) & { dispose(): void } {
  const images = new Map<string, { bitmap: ImageBitmap; bytes: number }>();
  const requests = new Map<string, 'pending' | 'retry' | 'failed'>();
  const queue = new Map<string, { type: string; retried: boolean }>();
  let bitmapBytes = 0;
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

  async function decode(assetId: string, type: string, bytes: ArrayBuffer): Promise<void> {
    let bitmap: ImageBitmap;
    try {
      bitmap = await createImageBitmap(new Blob([bytes], { type }));
    } catch {
      if (!disposed) requests.set(assetId, 'failed');
      return;
    }

    const size = bitmap.width * bitmap.height * 4;
    if (disposed || size > MAX_BITMAP_BYTES) {
      bitmap.close?.();
      if (!disposed) requests.set(assetId, 'failed');
      return;
    }
    for (const [oldest, image] of images) {
      if (bitmapBytes + size <= MAX_BITMAP_BYTES) break;
      images.delete(oldest);
      bitmapBytes -= image.bytes;
      image.bitmap.close?.();
    }
    images.set(assetId, { bitmap, bytes: size });
    bitmapBytes += size;
    requests.delete(assetId);
    scheduleRepaint();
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
    void decode(assetId, type, bytes);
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
    if (image) {
      images.delete(assetId);
      images.set(assetId, image);
      return image.bitmap;
    }
    const status = requests.get(assetId);
    if (status === 'pending' || status === 'failed') return null;
    const extension = assetId.slice(assetId.lastIndexOf('.') + 1).toLowerCase();
    if (!Object.hasOwn(IMAGE_TYPES, extension) || typeof createImageBitmap !== 'function') {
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
      for (const { bitmap } of images.values()) bitmap.close?.();
      images.clear();
      bitmapBytes = 0;
    },
  });
}
