import { ownedBuffer } from '../../../../shared/collaboration-pipe/protocol';
import { readImageHeader } from './imageHeader';

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
};
const MAX_BITMAP_BYTES = 256 * 1024 * 1024;
const MAX_DECODED_PICTURE_BYTES = 64 * 1024 * 1024;
const MAX_SOURCE_PICTURE_BYTES = 512 * 1024 * 1024;
const MAX_PART_BYTES = 64 * 1024 * 1024;
const MAX_CONCURRENT_READS = 4;

type PictureBytes = ArrayBuffer | Uint8Array;
type PictureResolver = (assetId: string) => ImageBitmap | null;

/**
 * The width that keeps a picture within the decoded limit. Only one side is set: the browser may turn a photo by its
 * orientation tag, and then keeps the proportions by itself.
 */
function reducedWidth(width: number, height: number): number {
  const ratio = Math.max(width, height) / Math.min(width, height);
  return Math.max(1, Math.floor(Math.sqrt(MAX_DECODED_PICTURE_BYTES / 4 / ratio)));
}

export function createSheetPictures(
  read: (assetId: string) => PictureBytes | Promise<PictureBytes>,
  repaint?: () => void,
): PictureResolver & { loadAll(assetIds: Iterable<string>): Promise<PictureResolver>; dispose(): void } {
  const images = new Map<string, ImageBitmap>();
  const requests = new Map<string, Promise<void> | 'retry' | 'failed'>();
  const queue = new Map<string, { type: string; retried: boolean; complete: () => void }>();
  const activeReads = new Set<() => void>();
  let bitmapBytes = 0;
  let reservedBytes = 0;
  let largeDecodes = Promise.resolve();
  let repaintPending = false;
  let disposed = false;

  function scheduleRepaint(): void {
    if (!repaint || repaintPending) return;
    repaintPending = true;
    const flush = () => {
      repaintPending = false;
      if (!disposed) repaint();
    };
    if (typeof requestAnimationFrame === 'function') requestAnimationFrame(flush);
    else queueMicrotask(flush);
  }

  async function load(assetId: string, type: string, retried: boolean): Promise<void> {
    let bytes: PictureBytes;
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
    const buffer = bytes instanceof Uint8Array ? ownedBuffer(bytes) : bytes;
    const header = readImageHeader(buffer);
    if (!header || header.type !== type) {
      requests.set(assetId, 'failed');
      return;
    }
    const blob = new Blob([buffer], { type: header.type });
    const sourceBytes = header.width * header.height * 4;
    if (sourceBytes <= MAX_DECODED_PICTURE_BYTES) return decode(assetId, blob, sourceBytes);
    if (sourceBytes > MAX_SOURCE_PICTURE_BYTES) {
      requests.set(assetId, 'failed');
      return;
    }
    const resizeWidth = reducedWidth(header.width, header.height);
    largeDecodes = largeDecodes.then(() => decode(assetId, blob, MAX_DECODED_PICTURE_BYTES, { resizeWidth }));
    return largeDecodes;
  }

  async function decode(
    assetId: string,
    blob: Blob,
    estimatedBytes: number,
    options?: ImageBitmapOptions,
  ): Promise<void> {
    if (disposed) return;
    if (estimatedBytes > MAX_BITMAP_BYTES - bitmapBytes - reservedBytes) {
      requests.set(assetId, 'failed');
      return;
    }

    let bitmap: ImageBitmap;
    reservedBytes += estimatedBytes;
    try {
      bitmap = await createImageBitmap(blob, options);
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
    for (const [assetId, { type, retried, complete }] of queue) {
      if (disposed || activeReads.size >= MAX_CONCURRENT_READS) break;
      queue.delete(assetId);
      activeReads.add(complete);
      void load(assetId, type, retried).finally(() => {
        activeReads.delete(complete);
        complete();
        drainReads();
      });
    }
  }

  function request(assetId: string): Promise<void> | undefined {
    if (disposed || images.has(assetId)) return;
    const status = requests.get(assetId);
    if (status === 'failed') return;
    if (status && status !== 'retry') return status;
    const extension = assetId.slice(assetId.lastIndexOf('.') + 1).toLowerCase();
    if (!Object.prototype.hasOwnProperty.call(IMAGE_TYPES, extension) || typeof createImageBitmap !== 'function') {
      requests.set(assetId, 'failed');
      return;
    }
    const pending = new Promise<void>((complete) => {
      queue.set(assetId, { type: IMAGE_TYPES[extension]!, retried: status === 'retry', complete });
    });
    requests.set(assetId, pending);
    drainReads();
    return pending;
  }

  const cached: PictureResolver = (assetId) => images.get(assetId) ?? null;
  const resolve: PictureResolver = (assetId) => {
    const image = cached(assetId);
    if (!image) request(assetId);
    return image;
  };
  return Object.assign(resolve, {
    async loadAll(assetIds: Iterable<string>) {
      await Promise.all(Array.from(new Set(assetIds), request));
      return cached;
    },
    dispose() {
      disposed = true;
      for (const complete of activeReads) complete();
      activeReads.clear();
      for (const { complete } of queue.values()) complete();
      queue.clear();
      requests.clear();
      for (const bitmap of images.values()) bitmap.close?.();
      images.clear();
      bitmapBytes = 0;
      reservedBytes = 0;
    },
  });
}
