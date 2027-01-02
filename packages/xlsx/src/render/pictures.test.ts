import { afterEach, expect, mock, test } from 'bun:test';
import { createSheetPictures } from './pictures';

const png = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='),
  (char) => char.charCodeAt(0),
);
const originalDecoder = Object.getOwnPropertyDescriptor(globalThis, 'createImageBitmap');

function stubDecoder(decode: (blob: Blob) => Promise<ImageBitmap>): void {
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
}

afterEach(() => {
  if (originalDecoder) Object.defineProperty(globalThis, 'createImageBitmap', originalDecoder);
  else Reflect.deleteProperty(globalThis, 'createImageBitmap');
});

test('skips a PNG in a part above the byte cap before decoding', async () => {
  const bytes = new Uint8Array(64 * 1024 * 1024 + 1);
  bytes.set(png);
  const decode = mock(async () => ({ width: 1, height: 1, close() {} }));
  stubDecoder(decode);
  const pictures = createSheetPictures(() => bytes);
  try {
    const resolve = await pictures.loadAll(['large.png']);
    expect(resolve('large.png')).toBeNull();
    expect(decode).not.toHaveBeenCalled();
  } finally { pictures.dispose(); }
});

function pngOf(width: number, height: number): Uint8Array {
  const bytes = png.slice();
  const header = new DataView(bytes.buffer);
  header.setUint32(16, width);
  header.setUint32(20, height);
  return bytes;
}

/** The size a browser decodes to: one given side sets the other, rounded up. */
function decodedSize(width: number, height: number, options?: ImageBitmapOptions): { width: number; height: number } {
  const { resizeWidth, resizeHeight } = options ?? {};
  if (resizeWidth) return { width: resizeWidth, height: Math.ceil((height * resizeWidth) / width) };
  if (resizeHeight) return { width: Math.ceil((width * resizeHeight) / height), height: resizeHeight };
  return { width, height };
}

test.each([
  [4096, 4095, [], 4096, 4095],
  [4096, 4096, [], 4096, 4096],
  [4097, 4096, [{ resizeHeight: 4094, resizeQuality: 'high' as const }], 4095, 4094],
  [8064, 6048, [{ resizeHeight: 3546, resizeQuality: 'high' as const }], 4728, 3546],
  [6048, 8064, [{ resizeWidth: 3546, resizeQuality: 'high' as const }], 3546, 4728],
  [8000, 13_107, [{ resizeWidth: 3199, resizeQuality: 'high' as const }], 3199, 5242],
  [16_384, 1100, [{ resizeHeight: 1060, resizeQuality: 'high' as const }], 15_789, 1060],
  [1100, 16_384, [{ resizeWidth: 1060, resizeQuality: 'high' as const }], 1060, 15_789],
])('decodes a %d x %d picture within the decoded limit', async (width, height, options, decodedWidth, decodedHeight) => {
  const decode = mock(async (_blob: Blob, ...given: ImageBitmapOptions[]) =>
    ({ ...decodedSize(width, height, given[0]), close() {} }));
  stubDecoder(decode);
  const pictures = createSheetPictures(() => pngOf(width, height));
  try {
    const resolve = await pictures.loadAll(['picture.png']);
    expect(resolve('picture.png')).toMatchObject({ width: decodedWidth, height: decodedHeight });
    expect(decode.mock.calls.map(([, ...given]) => given)).toEqual([options]);
  } finally { pictures.dispose(); }
});

test('skips a picture above the source limit before decoding', async () => {
  const decode = mock(async () => ({ width: 1, height: 1, close() {} }));
  stubDecoder(decode);
  const pictures = createSheetPictures(() => pngOf(16_385, 8192));
  try {
    const resolve = await pictures.loadAll(['huge.png']);
    expect(resolve('huge.png')).toBeNull();
    expect(decode).not.toHaveBeenCalled();
  } finally { pictures.dispose(); }
});

test('copies no picture that is too large to be drawn', async () => {
  const copies = mock((_parts?: BlobPart[], _options?: BlobPropertyBag) => {});
  const original = globalThis.Blob;
  globalThis.Blob = class extends original {
    constructor(parts?: BlobPart[], options?: BlobPropertyBag) { super(parts, options); copies(parts, options); }
  };
  stubDecoder(async () => ({ width: 1, height: 1, close() {} }) as ImageBitmap);
  const pictures = createSheetPictures((assetId) => assetId === 'small.png' ? png : pngOf(16_385, 8192));
  try {
    const resolve = await pictures.loadAll(['large.png']);
    expect(resolve('large.png')).toBeNull();
    expect(copies).not.toHaveBeenCalled();
    await pictures.loadAll(['small.png']);
    expect(copies).toHaveBeenCalledTimes(1);
  } finally {
    globalThis.Blob = original;
    pictures.dispose();
  }
});

test('drops a large picture that the browser decodes at full size', async () => {
  const close = mock(() => {});
  stubDecoder(async () => ({ width: 8064, height: 6048, close }));
  const pictures = createSheetPictures(() => pngOf(8064, 6048));
  try {
    const resolve = await pictures.loadAll(['photo.png']);
    expect(resolve('photo.png')).toBeNull();
    expect(close).toHaveBeenCalledTimes(1);
  } finally { pictures.dispose(); }
});

test('decodes pictures above the decoded limit one at a time and draws every one', async () => {
  let running = 0;
  let most = 0;
  let decodes = 0;
  stubDecoder(async (_blob: Blob, options?: ImageBitmapOptions) => {
    most = Math.max(most, ++running);
    await new Promise((resolve) => setTimeout(resolve, 0));
    running--;
    if (++decodes === 1) throw new Error('undecodable');
    return { ...decodedSize(8064, 6048, options), close() {} };
  });
  const pictures = createSheetPictures(() => pngOf(8064, 6048));
  const assetIds = Array.from({ length: 6 }, (_, index) => `photo${index}.png`);
  try {
    const resolve = await pictures.loadAll(assetIds);
    expect(assetIds.map((assetId) => resolve(assetId) !== null)).toEqual([false, true, true, true, true, true]);
    expect(most).toBe(1);
    expect(heldBytes(assetIds.map((assetId) => resolve(assetId)))).toBeLessThanOrEqual(MAX_BITMAP_BYTES);
  } finally { pictures.dispose(); }
});

test('makes phone photos ready one after another and lets the page go on between two; small pictures need not wait', async () => {
  for (const [width, height, atOnce] of [[4000, 3000, 1], [1000, 1000, 4]] as const) {
    const events: string[] = [];
    let running = 0;
    let most = 0;
    stubDecoder(async (_blob: Blob, options?: ImageBitmapOptions) => {
      most = Math.max(most, ++running);
      events.push('decode');
      await new Promise((resolve) => setTimeout(resolve, 0));
      setTimeout(() => events.push('page'), 0);
      running--;
      return { ...decodedSize(width, height, options), close() {} };
    });
    const pictures = createSheetPictures(() => pngOf(width, height));
    try {
      await pictures.loadAll(Array.from({ length: 4 }, (_, index) => `photo${index}.png`));
      expect(most).toBe(atOnce);
      if (atOnce === 1) expect(events).toEqual(['decode', 'page', 'decode', 'page', 'decode', 'page', 'decode']);
    } finally { pictures.dispose(); }
  }
});

const MAX_BITMAP_BYTES = 256 * 1024 * 1024;
const heldBytes = (bitmaps: (ImageBitmap | null)[]) => bitmaps.reduce((sum, bitmap) => sum + (bitmap ? bitmap.width * bitmap.height * 4 : 0), 0);
const settle = async () => { for (let turn = 0; turn < 40; turn += 1) await new Promise((resolve) => setTimeout(resolve, 0)); };

/** A store of phone photos that counts what is decoded, held and let go. */
function phonePhotos(width = 4000, height = 3000) {
  const decoded: (ImageBitmapOptions | undefined)[] = [];
  let held = 0;
  let most = 0;
  stubDecoder(async (_blob: Blob, options?: ImageBitmapOptions) => {
    decoded.push(options);
    const size = decodedSize(width, height, options);
    held += size.width * size.height * 4;
    most = Math.max(most, held);
    return { ...size, close() { held -= size.width * size.height * 4; } };
  });
  const pictures = createSheetPictures(() => photoOf(width, height, 1));
  return { pictures, decoded, held: () => held, most: () => most };
}

test.each([5, 6, 8, 40])('draws %d phone photos at their own size, none left out', async (count) => {
  const { pictures, most, decoded } = phonePhotos();
  const assetIds = Array.from({ length: count }, (_, index) => `photo${index}.jpeg`);
  try {
    const resolve = await pictures.loadAll(assetIds);
    expect(assetIds.filter((assetId) => !resolve(assetId))).toEqual([]);
    expect(most()).toBeLessThanOrEqual(MAX_BITMAP_BYTES);
    if (count === 5) expect(decoded).toEqual(Array(5).fill(undefined));
  } finally { pictures.dispose(); }
});

test('decodes a photo as large as it is drawn, larger when it is zoomed in, and nothing anew for a small step', async () => {
  const { pictures, decoded } = phonePhotos();
  const drawn = (width: number) => pictures('photo.jpeg', { width, height: width * 0.75 });
  try {
    for (const [width, side] of [[800, 750], [900, 750], [500, 750], [1100, 1500], [2100, 3000], [9000, 3000], [300, 3000]] as const) {
      drawn(width);
      await settle();
      expect(drawn(width)?.height, `drawn ${width} wide`).toBe(side);
    }
    expect(decoded).toEqual([{ resizeHeight: 750, resizeQuality: 'high' }, { resizeHeight: 1500, resizeQuality: 'high' }, undefined]);
  } finally { pictures.dispose(); }
});

const ownDecoder = Object.getOwnPropertyDescriptor(globalThis, 'ImageDecoder');
afterEach(() => {
  if (ownDecoder) Object.defineProperty(globalThis, 'ImageDecoder', ownDecoder);
  else Reflect.deleteProperty(globalThis, 'ImageDecoder');
});

/** A browser with a decoder of its own; `frame` is the size it makes of the one asked for. */
function stubFrames(frame: (width: number, height: number) => { width: number; height: number }) {
  const asked: string[] = [];
  let open = 0;
  Object.defineProperty(globalThis, 'ImageDecoder', { configurable: true, value: class {
    constructor(private readonly init: ImageDecoderInit) { open += 1; }
    async decode() {
      const { desiredWidth = 0, desiredHeight = 0, type } = this.init;
      asked.push(`${type} ${desiredWidth}x${desiredHeight}`);
      const { width, height } = frame(desiredWidth, desiredHeight);
      open += 1;
      return { image: { displayWidth: width, displayHeight: height, close() { open -= 1; } } };
    }
    close() { open -= 1; }
  } });
  const resized: (ImageBitmapOptions | undefined)[] = [];
  stubDecoder(async (source: Blob, options?: ImageBitmapOptions) => {
    const { displayWidth: width, displayHeight: height } = source as unknown as VideoFrame;
    if (width) return { width, height, close() {} } as ImageBitmap;
    resized.push(options);
    return { ...decodedSize(4001, 3000, options), close() {} } as ImageBitmap;
  });
  return { asked, resized, open: () => open };
}

test('a photo is made smaller by the decoder of the browser, in eighths of its size; any other picture stays whole', async () => {
  const { asked, resized, open } = stubFrames((width, height) => ({ width, height }));
  const store = () => createSheetPictures((assetId) => assetId.endsWith('.png') ? pngOf(4001, 3000) : photoOf(4001, 3000, 1));
  const [pictures, crowded] = [store(), store()];
  const many = Array.from({ length: 8 }, (_, index) => `photo${index}.jpeg`);
  try {
    for (const width of [300, 800, 2000, 4001]) {
      pictures('photo.jpeg', { width, height: width * 0.75 });
      await settle();
    }
    expect(asked).toEqual(['image/jpeg 501x375', 'image/jpeg 1001x750', 'image/jpeg 2001x1500']);
    expect(resized).toEqual([undefined]);
    await pictures.loadAll(['scan.png'], new Map([['scan.png', { width: 300, height: 225 }]]));
    expect(resized).toEqual([undefined, undefined]);
    asked.length = 0;
    const resolve = await crowded.loadAll(many);
    expect(asked).toEqual(Array(8).fill('image/jpeg 3001x2250'));
    expect(heldBytes(many.map((assetId) => resolve(assetId)))).toBeLessThanOrEqual(MAX_BITMAP_BYTES);
    expect(open()).toBe(0);
  } finally {
    pictures.dispose();
    crowded.dispose();
  }
});

test('a photo that the decoder of the browser refuses, or makes another size of, is decoded like any other', async () => {
  for (const frame of [() => ({ width: 4001, height: 3000 }), () => { throw new Error('undecodable'); }]) {
    const { asked, resized, open } = stubFrames(frame);
    const pictures = createSheetPictures(() => photoOf(4001, 3000, 1));
    try {
      const resolve = await pictures.loadAll(['photo.jpeg'], new Map([['photo.jpeg', { width: 800, height: 600 }]]));
      expect(resolve('photo.jpeg')?.height).toBe(750);
      expect(asked).toHaveLength(1);
      expect(resized).toEqual([{ resizeHeight: 750, resizeQuality: 'high' }]);
      expect(open()).toBe(0);
    } finally { pictures.dispose(); }
  }
});

test('shows the smaller bitmap until the larger one is there', async () => {
  const { pictures } = phonePhotos();
  try {
    pictures('photo.jpeg', { width: 400, height: 300 });
    await settle();
    expect(pictures('photo.jpeg', { width: 4000, height: 3000 })?.height).toBe(375);
    await settle();
    expect(pictures('photo.jpeg', { width: 4000, height: 3000 })?.height).toBe(3000);
  } finally { pictures.dispose(); }
});

test('what is typed beside one photo leaves the others on the sheet, and nothing is read again', async () => {
  const { pictures, decoded } = phonePhotos();
  const size = { width: 4000, height: 3000 };
  const assetIds = Array.from({ length: 8 }, (_, index) => `photo${index}.jpeg`);
  const shown = (ids: string[]) => ids.filter((assetId) => pictures(assetId, size)).length;
  try {
    shown(assetIds);
    await settle();
    expect(shown(assetIds)).toBe(8);
    const before = decoded.length;
    for (let key = 0; key < 20; key += 1) {
      for (let echo = 0; echo < 3; echo += 1) { shown([assetIds[0]!]); await settle(); }
      expect(shown(assetIds)).toBe(8);
      await settle();
    }
    expect(decoded.length).toBe(before);
  } finally { pictures.dispose(); }
});

test('photos scrolled out of sight make room, and come back', async () => {
  const { pictures, held, most } = phonePhotos();
  const size = { width: 4000, height: 3000 };
  try {
    for (let index = 0; index < 12; index += 1) {
      // Each photo is in sight for some frames, as when somebody scrolls.
      for (let frame = 0; frame < 8; frame += 1) {
        pictures(`photo${index}.jpeg`, size);
        await settle();
      }
      expect(pictures(`photo${index}.jpeg`, size)?.height).toBe(3000);
    }
    expect(most()).toBeLessThanOrEqual(MAX_BITMAP_BYTES);
    expect(pictures('photo0.jpeg', size)).toBeNull();
    await settle();
    expect(pictures('photo0.jpeg', size)?.height).toBe(3000);
    expect(held()).toBeLessThanOrEqual(MAX_BITMAP_BYTES);
  } finally { pictures.dispose(); }
  expect(held()).toBe(0);
}, 30_000);

/** The head of a photo of this size, its camera tag set. */
function photoOf(width: number, height: number, orientation: number): Uint8Array {
  const exif = [0xff, 0xe1, 0, 34, ...new TextEncoder().encode('Exif\0\0MM'), 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0];
  const frame = [0xff, 0xc0, 0, 11, 8, height >> 8, height & 255, width >> 8, width & 255, 1, 1, 0x11, 0];
  return new Uint8Array([0xff, 0xd8, ...exif, ...frame, 0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, 0xff, 0xd9]);
}

test('disposing settles large pictures that wait for their decode', async () => {
  let finish = (_bitmap: ImageBitmap) => {};
  const close = mock(() => {});
  const decode = mock(() => new Promise<ImageBitmap>((resolve) => { finish = resolve; }));
  stubDecoder(decode);
  const pictures = createSheetPictures(() => pngOf(8064, 6048));
  const loading = pictures.loadAll(['first.png', 'second.png']);
  await new Promise((resolve) => setTimeout(resolve, 0));
  pictures.dispose();
  await loading;
  finish({ width: 4728, height: 3546, close });
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(close).toHaveBeenCalledTimes(1);
  expect(decode).toHaveBeenCalledTimes(1);
});

test('returns null for invalid headers and undecodable PNG bytes', async () => {
  const invalid = png.slice();
  invalid[41] = 0;
  const decode = mock(async () => { throw new Error('Cannot decode'); });
  stubDecoder(decode);
  const pictures = createSheetPictures((assetId) => assetId === 'corrupt.png' ? invalid : new Uint8Array([0]));
  try {
    const resolve = await pictures.loadAll(['corrupt.png', 'invalid.png']);
    expect(resolve('corrupt.png')).toBeNull();
    expect(resolve('invalid.png')).toBeNull();
    expect(decode).toHaveBeenCalledTimes(1);
  } finally { pictures.dispose(); }
});

test('awaits one read and decode per asset across overlapping loads', async () => {
  const close = mock(() => {});
  const decode = mock(async () => ({ width: 1, height: 1, close }));
  stubDecoder(decode);
  const read = mock((_assetId: string) => png);
  const pictures = createSheetPictures(read);
  try {
    const [resolve, overlapping] = await Promise.all([
      pictures.loadAll(['first.png', 'second.png', 'first.png']),
      pictures.loadAll(['second.png']),
    ]);
    expect(read.mock.calls).toEqual([['first.png'], ['second.png']]);
    expect(decode).toHaveBeenCalledTimes(2);
    expect(resolve('first.png')).not.toBeNull();
    expect(resolve('second.png')).not.toBeNull();
    expect(resolve('second.png')).toBe(overlapping('second.png'));
  } finally { pictures.dispose(); }
  expect(close).toHaveBeenCalledTimes(2);
});

test('disposing settles overlapping loads for an in-flight read', async () => {
  stubDecoder(mock(async () => ({ width: 1, height: 1, close() {} })));
  const read = mock((_assetId: string) => new Promise<Uint8Array>(() => {}));
  const pictures = createSheetPictures(read);
  const assetId = 'stalled.png';
  const first = pictures.loadAll([assetId]);
  const second = pictures.loadAll([assetId]);
  pictures.dispose();

  expect(read.mock.calls).toEqual([[assetId]]);
  const loaded = Promise.all([first, second]).then((resolvers) => resolvers.map((resolve) => resolve(assetId)));
  const pending = new Promise((resolve) => setTimeout(() => resolve('still loading'), 0));
  expect(await Promise.race([loaded, pending])).toEqual([null, null]);
});
