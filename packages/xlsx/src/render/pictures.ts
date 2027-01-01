import { keepQuarterTurn, storedPicture, type StoredPicture } from '@betteroffice/shared/cameraTag';
import { readImageHeader } from '@betteroffice/shared/clipboard-picture/imageHeader';
import { ownedBuffer } from '@betteroffice/shared/collaboration-pipe/protocol';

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
 * Bounds the shorter side so that the decoded picture stays within the limit, and of a photo stored a quarter turn off the
 * longer one: with four of them on a sheet, all four are drawn. Only one side is set: the browser derives the other side
 * itself, rounded up.
 */
function reducedSize(width: number, height: number, quarterTurned: boolean): ImageBitmapOptions {
  const ratio = Math.max(width, height) / Math.min(width, height);
  const side = Math.max(1, Math.floor(Math.sqrt(MAX_DECODED_PICTURE_BYTES / 4 / ratio)) - 1);
  return width > height !== quarterTurned ? { resizeHeight: side } : { resizeWidth: side };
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
    const picture = storedPicture(new Uint8Array(buffer), type) ?? { blob: new Blob([buffer], { type }) };
    const sourceBytes = header.width * header.height * 4;
    if (sourceBytes <= MAX_DECODED_PICTURE_BYTES) return decode(assetId, picture, sourceBytes);
    if (sourceBytes > MAX_SOURCE_PICTURE_BYTES) {
      requests.set(assetId, 'failed');
      return;
    }
    const reduced = reducedSize(header.width, header.height, Boolean(picture.quarterTurn));
    largeDecodes = largeDecodes.then(() => decode(assetId, picture, MAX_DECODED_PICTURE_BYTES, reduced));
    return largeDecodes;
  }

  async function decode(
    assetId: string,
    { blob, quarterTurn }: StoredPicture,
    estimatedBytes: number,
    options?: ImageBitmapOptions,
  ): Promise<void> {
    if (disposed) return;
    // Nothing is evicted while the workbook is open, so a large picture leaves room for an ordinary one.
    const kept = options ? MAX_DECODED_PICTURE_BYTES : 0;
    if (estimatedBytes + kept > MAX_BITMAP_BYTES - bitmapBytes - reservedBytes) {
      requests.set(assetId, 'failed');
      return;
    }

    let bitmap: ImageBitmap;
    reservedBytes += estimatedBytes;
    try {
      bitmap = keepQuarterTurn(await (options ? createImageBitmap(blob, options) : createImageBitmap(blob)), quarterTurn);
    } catch {
      if (!disposed) requests.set(assetId, 'failed');
      return;
    } finally {
      if (!disposed) reservedBytes -= estimatedBytes;
    }

    const size = bitmap.width * bitmap.height * 4;
    const unreduced = options !== undefined && size > MAX_DECODED_PICTURE_BYTES;
    if (disposed || unreduced || bitmapBytes + reservedBytes + size > MAX_BITMAP_BYTES) {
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
