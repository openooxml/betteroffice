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
  [4097, 4096, [{ resizeHeight: 4094 }], 4095, 4094],
  [8064, 6048, [{ resizeHeight: 3546 }], 4728, 3546],
  [6048, 8064, [{ resizeWidth: 3546 }], 3546, 4728],
  [8000, 13_107, [{ resizeWidth: 3199 }], 3199, 5242],
  [16_384, 1100, [{ resizeHeight: 1060 }], 15_789, 1060],
  [1100, 16_384, [{ resizeWidth: 1060 }], 1060, 15_789],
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

test('decodes large pictures one at a time until the bitmap budget is used', async () => {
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
    expect(assetIds.map((assetId) => resolve(assetId) !== null)).toEqual([false, true, true, true, false, false]);
    expect(most).toBe(1);
    expect(decodes).toBe(4);
  } finally { pictures.dispose(); }
});

/** The head of a photo of this size, its camera tag set. */
function photoOf(width: number, height: number, orientation: number): Uint8Array {
  const exif = [0xff, 0xe1, 0, 34, ...new TextEncoder().encode('Exif\0\0MM'), 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0];
  const frame = [0xff, 0xc0, 0, 11, 8, height >> 8, height & 255, width >> 8, width & 255, 1, 1, 0x11, 0];
  return new Uint8Array([0xff, 0xd8, ...exif, ...frame, 0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, 0xff, 0xd9]);
}

test.each([[5000, 4000, 3662, 2930], [4000, 5000, 2930, 3662]])(
  'photos of %d x %d stored a quarter turn off take no more memory than upright ones',
  async (width, height, decodedWidth, decodedHeight) => {
    stubDecoder(async (_blob: Blob, options?: ImageBitmapOptions) => ({ ...decodedSize(width, height, options), close() {} }));
    const pictures = createSheetPictures(() => photoOf(width, height, 6));
    const assetIds = Array.from({ length: 8 }, (_, index) => `photo${index}.jpeg`);
    try {
      const four = await pictures.loadAll(assetIds.slice(0, 4));
      for (const assetId of assetIds.slice(0, 4)) expect(four(assetId)).toMatchObject({ width: decodedWidth, height: decodedHeight });
      const all = await pictures.loadAll(assetIds);
      expect(assetIds.map((assetId) => all(assetId) !== null)).toEqual([true, true, true, true, false, false, false, false]);
    } finally { pictures.dispose(); }
  },
);

test('large pictures leave room for an ordinary one', async () => {
  stubDecoder(async (_blob: Blob, options?: ImageBitmapOptions) => {
    const size = options ? decodedSize(8064, 6048, options) : { width: 4096, height: 4096 };
    return { ...size, close() {} };
  });
  const pictures = createSheetPictures((assetId) => assetId === 'logo.png' ? pngOf(4096, 4096) : pngOf(8064, 6048));
  try {
    await pictures.loadAll(['photo0.png', 'photo1.png', 'photo2.png', 'photo3.png']);
    const resolve = await pictures.loadAll(['logo.png']);
    expect(resolve('photo2.png')).not.toBeNull();
    expect(resolve('photo3.png')).toBeNull();
    expect(resolve('logo.png')).not.toBeNull();
  } finally { pictures.dispose(); }
});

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
