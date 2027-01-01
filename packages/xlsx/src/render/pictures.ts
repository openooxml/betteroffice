import { keepQuarterTurn, storedPicture } from '@betteroffice/shared/cameraTag';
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
/** A picture of up to this size is decoded whole, however small it is drawn. */
const WHOLE_PICTURE_BYTES = 8 * 1024 * 1024;
/** What a picture in sight gets when those beside it leave nothing. */
const LEAST_PICTURE_BYTES = 1024 * 1024;
/** A picture stays in sight for this many paints: an echo of what is typed paints only the pictures beside it. */
const PAINTS_IN_SIGHT = 8;

type PictureBytes = ArrayBuffer | Uint8Array;
/** The size a whole picture is painted at, in the canvas's own pixels. */
interface DrawnSize { width: number; height: number }
type PictureResolver = (assetId: string, drawn?: DrawnSize) => ImageBitmap | null;

interface SheetPicture {
  type: string;
  state: 'idle' | 'waiting' | 'failed';
  retried: boolean;
  pending?: Promise<void>;
  /** The paint that last asked for it, and the largest size it was drawn at there. */
  paint: number;
  drawn?: DrawnSize;
  stored?: DrawnSize;
  bitmap?: ImageBitmap;
  /** The part of its stored side length that was asked for when `bitmap` was decoded. */
  detail: number;
  /** How many pictures were in sight when `bitmap` had to be smaller than asked for. */
  crowd: number;
}

const bytesOf = ({ width, height }: DrawnSize) => width * height * 4;

/**
 * The part of its stored side length that a photo drawn this large needs, in halves: a small zoom decodes nothing anew.
 * Any other picture is needed whole: no browser saves work by making it smaller.
 */
function neededDetail({ type, stored, drawn }: SheetPicture): number {
  if (!stored || !drawn || type !== 'image/jpeg' || bytesOf(stored) <= WHOLE_PICTURE_BYTES) return 1;
  const part = Math.max(Math.max(drawn.width, drawn.height) / Math.max(stored.width, stored.height),
    Math.min(drawn.width, drawn.height) / Math.min(stored.width, stored.height));
  return part > 0 && part < 1 ? Math.max(1 / 8, 2 ** -Math.floor(-Math.log2(part))) : 1;
}

interface DecodedSize { options?: ImageBitmapOptions; bytes: number; eighths?: DrawnSize }

/**
 * The size to decode to so that the picture stays within `limit`: a photo that need not be whole, or has to share, in
 * eighths of its own size. In the options only the shorter side is set: the browser derives the other one, rounded up.
 */
function decodedSize({ type, stored }: { type: string; stored: DrawnSize }, detail: number, limit: number): DecodedSize {
  const [short, long] = [Math.min(stored.width, stored.height), Math.max(stored.width, stored.height)];
  const smaller = (side: number): ImageBitmapOptions =>
    ({ resizeQuality: 'high', ...stored.width > stored.height ? { resizeHeight: side } : { resizeWidth: side } });
  const alone = detail === 1 && (bytesOf(stored) <= limit || limit >= MAX_DECODED_PICTURE_BYTES);
  for (let parts = Math.min(7, detail * 8); type === 'image/jpeg' && !alone && parts > 0; parts -= 1) {
    const eighths = { width: Math.ceil((stored.width * parts) / 8), height: Math.ceil((stored.height * parts) / 8) };
    if (bytesOf(eighths) <= limit) {
      return { options: smaller(Math.min(eighths.width, eighths.height)), bytes: bytesOf(eighths), eighths };
    }
  }
  const fitting = Math.floor(Math.sqrt(limit / 4 / (long / short))) - 1;
  const side = Math.max(1, Math.min(Math.ceil(short * detail), bytesOf(stored) * detail * detail <= limit ? short : fitting));
  if (side >= short) return { bytes: bytesOf(stored) };
  return { options: smaller(side), bytes: side * Math.ceil((long * side) / short) * 4 };
}

/** A photo in eighths of its size by the browser's own decoder, which makes it smaller while it reads and leaves the page alone. */
async function decodedInEighths(blob: Blob, { width, height }: DrawnSize): Promise<ImageBitmap | undefined> {
  if (typeof ImageDecoder !== 'function') return;
  let decoder: ImageDecoder | undefined;
  try {
    decoder = new ImageDecoder({ data: blob.stream(), type: blob.type, desiredWidth: width, desiredHeight: height });
    const { image } = await decoder.decode();
    try {
      if (image.displayWidth === width && image.displayHeight === height) return await createImageBitmap(image);
    } finally { image.close(); }
  } catch { /* It is decoded like any other picture. */ } finally { decoder?.close(); }
}

/**
 * The pictures of a workbook as bitmaps, each decoded as large as it is drawn and no larger. Those out of sight make room
 * for those in sight, and when even these are too many, each gets a smaller bitmap: none is left out.
 */
export function createSheetPictures(
  read: (assetId: string) => PictureBytes | Promise<PictureBytes>,
  repaint?: () => void,
): PictureResolver & {
  loadAll(assetIds: Iterable<string>, drawn?: ReadonlyMap<string, DrawnSize>): Promise<PictureResolver>;
  dispose(): void;
} {
  const pictures = new Map<string, SheetPicture>();
  const queue = new Map<string, { picture: SheetPicture; complete: () => void }>();
  const activeReads = new Set<() => void>();
  let bitmapBytes = 0;
  let reservedBytes = 0;
  let largeDecodes = Promise.resolve();
  let repaintPending = false;
  let disposed = false;
  let paint = 0;
  let painting = false;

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

  const isInSight = ({ paint: seen }: SheetPicture) => paint - seen < PAINTS_IN_SIGHT;
  const inSight = () => [...pictures.values()].filter(isInSight).length;

  function release(picture: SheetPicture): void {
    if (!picture.bitmap) return;
    bitmapBytes -= bytesOf(picture.bitmap);
    picture.bitmap.close?.();
    picture.bitmap = undefined;
  }

  /** What may be decoded beside the pictures in sight, after letting go of others, those longest out of sight first. */
  function room(bytes: number): number {
    const others = [...pictures.values()].filter((picture) => picture.bitmap && !isInSight(picture))
      .sort((one, other) => one.paint - other.paint);
    while (bitmapBytes + reservedBytes + bytes > MAX_BITMAP_BYTES && others.length) release(others.shift()!);
    return MAX_BITMAP_BYTES - bitmapBytes - reservedBytes;
  }

  async function load(assetId: string, picture: SheetPicture): Promise<void> {
    const { retried } = picture;
    picture.state = 'failed';
    let bytes: PictureBytes;
    try {
      bytes = await read(assetId);
    } catch {
      if (!retried) Object.assign(picture, { state: 'idle', retried: true });
      return;
    }
    if (disposed || bytes.byteLength > MAX_PART_BYTES) return;
    const buffer = bytes instanceof Uint8Array ? ownedBuffer(bytes) : bytes;
    const header = readImageHeader(buffer);
    if (!header || header.type !== picture.type || bytesOf(header) > MAX_SOURCE_PICTURE_BYTES) return;
    picture.stored = { width: header.width, height: header.height };
    if (bytesOf(header) <= WHOLE_PICTURE_BYTES) return decode(picture, buffer);
    // One after another, with a pause: a browser decodes parts of them on the page's own thread.
    const decoded = largeDecodes.then(() => decode(picture, buffer));
    largeDecodes = decoded.then(() => new Promise((next) => { setTimeout(next); }));
    return decoded;
  }

  async function decode(picture: SheetPicture, buffer: ArrayBuffer): Promise<void> {
    if (disposed) return;
    const stored = picture.stored!;
    const detail = neededDetail(picture);
    const crowd = inSight();
    const share = Math.min(MAX_DECODED_PICTURE_BYTES, Math.floor(MAX_BITMAP_BYTES / Math.max(1, crowd)));
    const source = { type: picture.type, stored };
    const wanted = decodedSize(source, detail, share);
    const left = room(wanted.bytes);
    const size = left < wanted.bytes ? decodedSize(source, detail, Math.max(left, LEAST_PICTURE_BYTES)) : wanted;
    const { blob, quarterTurn } = storedPicture(new Uint8Array(buffer), picture.type) ?? { blob: new Blob([buffer], { type: picture.type }) };
    let bitmap: ImageBitmap;
    reservedBytes += size.bytes;
    try {
      const photo = size.eighths && await decodedInEighths(blob, size.eighths);
      bitmap = keepQuarterTurn(photo ?? await (size.options ? createImageBitmap(blob, size.options) : createImageBitmap(blob)), quarterTurn);
    } catch {
      return;
    } finally {
      if (!disposed) reservedBytes -= size.bytes;
    }
    // A browser that knows no smaller size would hold far more than was made room for.
    const held = bytesOf(bitmap);
    const tooLarge = size.options ? held > Math.max(size.bytes * 1.1, LEAST_PICTURE_BYTES)
      : held > size.bytes && bitmapBytes + reservedBytes + held > MAX_BITMAP_BYTES;
    if (disposed || tooLarge) {
      bitmap.close?.();
      return;
    }
    release(picture);
    bitmapBytes += held;
    const smaller = size.bytes < bytesOf(stored) * detail * detail * 0.9;
    Object.assign(picture, { bitmap, detail, crowd: smaller ? crowd : 0, state: 'idle' });
    scheduleRepaint();
  }

  function drainReads(): void {
    for (const [assetId, { picture, complete }] of queue) {
      if (disposed || activeReads.size >= MAX_CONCURRENT_READS) break;
      queue.delete(assetId);
      activeReads.add(complete);
      void load(assetId, picture).finally(() => {
        activeReads.delete(complete);
        picture.pending = undefined;
        complete();
        drainReads();
      });
    }
  }

  function see(assetId: string, drawn: DrawnSize | undefined): SheetPicture | undefined {
    let picture = pictures.get(assetId);
    if (!picture) {
      const extension = assetId.slice(assetId.lastIndexOf('.') + 1).toLowerCase();
      const type = Object.prototype.hasOwnProperty.call(IMAGE_TYPES, extension) ? IMAGE_TYPES[extension] : undefined;
      if (!type || typeof createImageBitmap !== 'function') return;
      picture = { type, state: 'idle', retried: false, paint, detail: 0, crowd: 0 };
      pictures.set(assetId, picture);
    }
    const larger = picture.paint === paint && picture.drawn && (!drawn || bytesOf(picture.drawn) > bytesOf(drawn));
    if (!larger) picture.drawn = drawn;
    picture.paint = paint;
    return picture;
  }

  function request(assetId: string, picture: SheetPicture | undefined): Promise<void> | undefined {
    if (!picture || disposed || picture.pending || picture.state === 'failed') return picture?.pending;
    if (picture.bitmap && neededDetail(picture) <= picture.detail &&
      (!picture.crowd || inSight() * 2 > picture.crowd)) return;
    picture.pending = new Promise<void>((complete) => { queue.set(assetId, { picture, complete }); });
    picture.state = 'waiting';
    const { pending } = picture;
    drainReads();
    return pending;
  }

  const cached: PictureResolver = (assetId) => pictures.get(assetId)?.bitmap ?? null;
  const resolve: PictureResolver = (assetId, drawn) => {
    if (disposed) return null;
    if (!painting) {
      painting = true;
      paint += 1;
      queueMicrotask(() => { painting = false; });
    }
    const picture = see(assetId, drawn);
    void request(assetId, picture);
    return picture?.bitmap ?? null;
  };
  return Object.assign(resolve, {
    async loadAll(assetIds: Iterable<string>, drawn?: ReadonlyMap<string, DrawnSize>) {
      const wanted = [...new Set(assetIds)];
      if (!disposed) {
        paint += 1;
        const seen = wanted.map((assetId) => see(assetId, drawn?.get(assetId)));
        await Promise.all(wanted.map((assetId, index) => request(assetId, seen[index])));
      }
      return cached;
    },
    dispose() {
      disposed = true;
      for (const complete of activeReads) complete();
      activeReads.clear();
      for (const { complete } of queue.values()) complete();
      queue.clear();
      for (const picture of pictures.values()) release(picture);
      pictures.clear();
      bitmapBytes = 0;
      reservedBytes = 0;
    },
  });
}
