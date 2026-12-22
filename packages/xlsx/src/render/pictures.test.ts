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

test.each([
  [4096, 4096, undefined],
  [4097, 4096, { resizeWidth: 4095 }],
  [8064, 6048, { resizeWidth: 3547 }],
  [6048, 8064, { resizeWidth: 3547 }],
  [16_384, 8192, { resizeWidth: 2896 }],
])('decodes a %d x %d picture within the decoded limit', async (width, height, options) => {
  const decode = mock(async (_blob: Blob, _options?: ImageBitmapOptions) => ({ width: 1, height: 1, close() {} }));
  stubDecoder(decode);
  const pictures = createSheetPictures(() => pngOf(width, height));
  try {
    const resolve = await pictures.loadAll(['picture.png']);
    expect(resolve('picture.png')).not.toBeNull();
    expect(decode.mock.calls.map(([, given]) => given)).toEqual([options]);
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

test('decodes large pictures one at a time until the bitmap budget is used', async () => {
  let running = 0;
  let most = 0;
  stubDecoder(async () => {
    most = Math.max(most, ++running);
    await new Promise((resolve) => setTimeout(resolve, 0));
    running--;
    return { width: 3547, height: 2661, close() {} };
  });
  const pictures = createSheetPictures(() => pngOf(8064, 6048));
  const assetIds = Array.from({ length: 7 }, (_, index) => `photo${index}.png`);
  try {
    const resolve = await pictures.loadAll(assetIds);
    expect(assetIds.map((assetId) => resolve(assetId) !== null)).toEqual([true, true, true, true, true, true, false]);
    expect(most).toBe(1);
  } finally { pictures.dispose(); }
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
