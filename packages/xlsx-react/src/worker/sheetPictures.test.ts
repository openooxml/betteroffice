import { afterEach, beforeEach, expect, mock, test } from 'bun:test';
import { sheetPictures } from './sheetPictures';

const decodeImage = globalThis.createImageBitmap;
const requestFrame = Object.getOwnPropertyDescriptor(globalThis, 'requestAnimationFrame');
const PNG_HEADER_BYTES = 33;

function pngHeader(width = 2, height = 2, trailingBytes = 0): ArrayBuffer {
  const bytes = new Uint8Array(PNG_HEADER_BYTES + trailingBytes);
  bytes.set([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]);
  const header = new DataView(bytes.buffer);
  header.setUint32(16, width);
  header.setUint32(20, height);
  return bytes.buffer;
}

function jpegHeader(width: number, height: number): ArrayBuffer {
  const bytes = new Uint8Array([
    0xff, 0xd8, 0xff, 0xff, 0x01, 0xff, 0xd0,
    0xff, 0xc4, 0, 4, 0xff, 0xc0,
    0xff, 0xc2, 0, 11, 8, 0, 0, 0, 0, 1, 1, 0x11, 0,
  ]);
  const header = new DataView(bytes.buffer);
  header.setUint16(18, height);
  header.setUint16(20, width);
  return bytes.buffer;
}

function gifHeader(width: number, height: number, signature: string): ArrayBuffer {
  const bytes = new Uint8Array(13);
  bytes.set(new TextEncoder().encode(signature));
  const header = new DataView(bytes.buffer);
  header.setUint16(6, width, true);
  header.setUint16(8, height, true);
  return bytes.buffer;
}

function bmpHeader(width: number, height: number, core: boolean): ArrayBuffer {
  const dibSize = core ? 12 : 40;
  const bytes = new Uint8Array(14 + dibSize);
  bytes.set([0x42, 0x4d]);
  const header = new DataView(bytes.buffer);
  header.setUint32(2, bytes.length, true);
  header.setUint32(10, bytes.length, true);
  header.setUint32(14, dibSize, true);
  if (core) {
    header.setUint16(18, width, true);
    header.setUint16(20, height, true);
    header.setUint16(22, 1, true);
    header.setUint16(24, 24, true);
  } else {
    header.setInt32(18, width, true);
    header.setInt32(22, -height, true);
    header.setUint16(26, 1, true);
    header.setUint16(28, 24, true);
  }
  return bytes.buffer;
}

function webpHeader(width: number, height: number, chunk: 'VP8 ' | 'VP8L' | 'VP8X'): ArrayBuffer {
  const chunkSize = chunk === 'VP8L' ? 5 : 10;
  const bytes = new Uint8Array(20 + chunkSize + (chunkSize % 2));
  const encoder = new TextEncoder();
  bytes.set(encoder.encode('RIFF'));
  bytes.set(encoder.encode(`WEBP${chunk}`), 8);
  const header = new DataView(bytes.buffer);
  header.setUint32(4, bytes.length - 8, true);
  header.setUint32(16, chunkSize, true);
  switch (chunk) {
    case 'VP8 ':
      bytes.set([0x9d, 0x01, 0x2a], 23);
      header.setUint16(26, width, true);
      header.setUint16(28, height, true);
      break;
    case 'VP8L':
      bytes[20] = 0x2f;
      header.setUint32(21, ((height - 1) << 14) | (width - 1), true);
      break;
    case 'VP8X': {
      const canvasWidth = width - 1;
      const canvasHeight = height - 1;
      bytes.set([canvasWidth & 0xff, (canvasWidth >>> 8) & 0xff, canvasWidth >>> 16,
        canvasHeight & 0xff, (canvasHeight >>> 8) & 0xff, canvasHeight >>> 16], 24);
      break;
    }
  }
  return bytes.buffer;
}

const pictureHeaders = [
  { extension: 'png', type: 'image/png', max: 100_000, truncatedLength: 23, make: pngHeader },
  { extension: 'jpg', type: 'image/jpeg', max: 65_535, truncatedLength: 21, make: jpegHeader },
  { extension: 'gif', type: 'image/gif', max: 65_535, truncatedLength: 9,
    make: (width: number, height: number) => gifHeader(width, height, 'GIF87a') },
  { extension: 'gif', type: 'image/gif', max: 65_535, truncatedLength: 9,
    make: (width: number, height: number) => gifHeader(width, height, 'GIF89a') },
  { extension: 'bmp', type: 'image/bmp', max: 65_535, truncatedLength: 21,
    make: (width: number, height: number) => bmpHeader(width, height, true) },
  { extension: 'bmp', type: 'image/bmp', max: 100_000, truncatedLength: 25,
    make: (width: number, height: number) => bmpHeader(width, height, false) },
  { extension: 'webp', type: 'image/webp', max: 16_383, truncatedLength: 29,
    make: (width: number, height: number) => webpHeader(width, height, 'VP8 ') },
  { extension: 'webp', type: 'image/webp', max: 16_384, truncatedLength: 24,
    make: (width: number, height: number) => webpHeader(width, height, 'VP8L') },
  { extension: 'webp', type: 'image/webp', max: 100_000, truncatedLength: 29,
    make: (width: number, height: number) => webpHeader(width, height, 'VP8X') },
];

function stubDecoder(decode: (blob: Blob) => Promise<ImageBitmap>): void {
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
}

function stubRequestFrame(request?: typeof requestAnimationFrame): void {
  Object.defineProperty(globalThis, 'requestAnimationFrame', { configurable: true, writable: true, value: request });
}

function settlePictures(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

async function expectRejectedHeaders(headers: Map<string, ArrayBuffer>): Promise<void> {
  const read = mock(async (assetId: string) => headers.get(assetId)!);
  const decode = mock(async () => ({ width: 2, height: 2, close() {} }));
  const repaint = mock(() => {});
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, repaint);

  for (const assetId of headers.keys()) expect(resolveImage(assetId)).toBeNull();
  await settlePictures();
  for (const assetId of headers.keys()) expect(resolveImage(assetId)).toBeNull();
  await settlePictures();

  expect(read.mock.calls).toEqual([...headers.keys()].map((assetId) => [assetId]));
  expect(decode).not.toHaveBeenCalled();
  expect(repaint).not.toHaveBeenCalled();
  resolveImage.dispose();
}

beforeEach(() => stubRequestFrame());

afterEach(() => {
  stubDecoder(decodeImage);
  if (requestFrame) Object.defineProperty(globalThis, 'requestAnimationFrame', requestFrame);
  else Reflect.deleteProperty(globalThis, 'requestAnimationFrame');
});

test('caches oversized picture headers as failed without decoding', async () => {
  await expectRejectedHeaders(new Map<string, ArrayBuffer>(pictureHeaders.map(({ extension, max, make }, index) =>
    [`picture-${index}.${extension}`, make(max, max)])));
});

test('caches truncated picture headers as failed without decoding', async () => {
  await expectRejectedHeaders(new Map<string, ArrayBuffer>(pictureHeaders.map(({ extension, truncatedLength, make }, index) =>
    [`picture-${index}.${extension}`, make(2, 3).slice(0, truncatedLength)])));
});

test('decodes and paints supported picture headers', async () => {
  for (const { extension, type, make } of pictureHeaders) {
    const bitmap = { width: 2, height: 3, close() {} };
    const decode = mock(async (_blob: Blob) => bitmap);
    const repaint = mock(() => {});
    stubDecoder(decode);
    const resolveImage = sheetPictures(async () => make(2, 3), repaint);
    const assetId = `picture.${extension}`;

    expect(resolveImage(assetId)).toBeNull();
    await settlePictures();

    expect(decode).toHaveBeenCalledTimes(1);
    expect(decode.mock.calls[0]![0].type).toBe(type);
    expect(repaint).toHaveBeenCalledTimes(1);
    expect(resolveImage(assetId)).toBe(bitmap);
    resolveImage.dispose();
  }
});

test('refuses a picture exceeding the remaining bitmap budget without eviction', async () => {
  const assets = ['one.png', 'two.png', 'three.png', 'four.png'];
  const bitmap = { width: 4096, height: 3584, close: mock(() => {}) };
  const decode = mock(async () => bitmap);
  const repaint = mock(() => {});
  const read = mock(async (assetId: string) =>
    assetId === 'large.png' ? pngHeader(4096, 4096) : pngHeader(bitmap.width, bitmap.height));
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, repaint);
  for (const assetId of assets) resolveImage(assetId);
  await settlePictures();
  decode.mockClear();
  repaint.mockClear();

  expect(resolveImage('large.png')).toBeNull();
  await settlePictures();
  expect(resolveImage('large.png')).toBeNull();
  for (const assetId of assets) expect(resolveImage(assetId)).toBe(bitmap);
  expect(read).toHaveBeenCalledTimes(5);
  expect(decode).not.toHaveBeenCalled();
  expect(repaint).not.toHaveBeenCalled();
  expect(bitmap.close).not.toHaveBeenCalled();
  resolveImage.dispose();
});

test('rejects mismatched signatures and zero dimensions without decoding', async () => {
  await expectRejectedHeaders(new Map([
    ['mismatch.jpg', pngHeader()],
    ['unknown.png', new ArrayBuffer(PNG_HEADER_BYTES)],
    ['zero-width.png', pngHeader(0, 2)],
    ['zero-height.png', pngHeader(2, 0)],
  ]));
});

test('a picture part is read once, decoded, and resolved on the repaint', async () => {
  const bitmap = { width: 2, height: 2 } as ImageBitmap;
  const decode = mock(async (_blob: Blob) => bitmap);
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
  const read = mock(async (_assetId: string) => pngHeader());
  let repainted!: () => void;
  const ready = new Promise<void>((resolve) => { repainted = resolve; });
  const repaint = mock(() => repainted());
  const resolveImage = sheetPictures(read, repaint);
  expect(resolveImage('xl/media/image1.png')).toBeNull();
  expect(resolveImage('xl/media/image1.png')).toBeNull();
  await ready;
  expect(resolveImage('xl/media/image1.png')).toBe(bitmap);
  expect(read.mock.calls).toEqual([['xl/media/image1.png']]);
  expect(decode.mock.calls[0]![0].type).toBe('image/png');
  expect(repaint).toHaveBeenCalledTimes(1);
});

test('a picture a canvas cannot decode is never read', () => {
  const read = mock(async (_assetId: string) => new ArrayBuffer(0));
  const resolveImage = sheetPictures(read, () => {});
  expect(resolveImage('xl/media/image1.emf')).toBeNull();
  expect(read).not.toHaveBeenCalled();
});

test('dispose closes the decoded pictures, and one decoded after it', async () => {
  const closed: string[] = [];
  const bitmap = (name: string) => ({ width: 2, height: 2, close: () => { closed.push(name); } }) as unknown as ImageBitmap;
  let late!: (image: ImageBitmap) => void;
  const decode = mock(async (blob: Blob) => blob.size === PNG_HEADER_BYTES ? bitmap('first')
    : new Promise<ImageBitmap>((resolve) => { late = resolve; }));
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
  let repainted!: () => void;
  const ready = new Promise<void>((resolve) => { repainted = resolve; });
  const resolveImage = sheetPictures(async (assetId) => pngHeader(2, 2, assetId.endsWith('1.png') ? 0 : 1),
    () => repainted());
  resolveImage('xl/media/image1.png');
  resolveImage('xl/media/image2.png');
  await ready;
  await new Promise((resolve) => setTimeout(resolve, 0));
  resolveImage.dispose();
  expect(closed).toEqual(['first']);
  late(bitmap('second'));
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(closed).toEqual(['first', 'second']);
  expect(resolveImage('xl/media/image1.png')).toBeNull();
});

test('repainting an over-budget visible set does not read any picture again', async () => {
  const frames: FrameRequestCallback[] = [];
  stubRequestFrame((callback) => frames.push(callback));
  const assets = ['first.png', 'second.png', 'third.png'];
  const first = { width: 8192, height: 4096, close: mock(() => {}) };
  const second = { width: 8192, height: 4096, close: mock(() => {}) };
  const third = { width: 8192, height: 4096, close: mock(() => {}) };
  const bitmaps = [first, second, third];
  stubDecoder(async (blob) => bitmaps[blob.size - PNG_HEADER_BYTES]!);
  const read = mock(async (assetId: string) => pngHeader(2, 2, assets.indexOf(assetId)));
  const repaint = () => {
    for (const asset of assets) resolveImage(asset);
  };
  const resolveImage = sheetPictures(read, repaint);

  repaint();
  await settlePictures();
  expect(frames).toHaveLength(1);
  frames.shift()!(0);
  repaint();
  repaint();
  await settlePictures();

  expect(read.mock.calls).toEqual(assets.map((asset) => [asset]));
  expect(frames).toHaveLength(0);
  expect(third.close).toHaveBeenCalledTimes(1);
  expect(first.close).not.toHaveBeenCalled();
  expect(second.close).not.toHaveBeenCalled();
  expect(resolveImage('first.png')).toBe(first);
  expect(resolveImage('second.png')).toBe(second);
  expect(resolveImage('third.png')).toBeNull();
  resolveImage.dispose();
});

test('closes a bitmap that exceeds the entire cache budget', async () => {
  const bitmap = { width: 8192, height: 8193, close: mock(() => {}) };
  stubDecoder(async () => bitmap);
  const read = mock(async (_assetId: string) => pngHeader());
  const repaint = mock(() => {});
  const resolveImage = sheetPictures(read, repaint);
  resolveImage('large.png');
  await settlePictures();

  expect(bitmap.close).toHaveBeenCalledTimes(1);
  expect(resolveImage('large.png')).toBeNull();
  expect(read).toHaveBeenCalledTimes(1);
  expect(repaint).not.toHaveBeenCalled();
  resolveImage.dispose();
});

test('caches an oversized part as failed without decoding it', async () => {
  const decode = mock(async () => ({ width: 2, height: 2, close() {} }));
  stubDecoder(decode);
  const read = mock(async (_assetId: string) => new ArrayBuffer(64 * 1024 * 1024 + 1));
  const repaint = mock(() => {});
  const resolveImage = sheetPictures(read, repaint);
  resolveImage('large.png');
  await settlePictures();

  expect(resolveImage('large.png')).toBeNull();
  expect(read).toHaveBeenCalledTimes(1);
  expect(decode).not.toHaveBeenCalled();
  expect(repaint).not.toHaveBeenCalled();
  resolveImage.dispose();
});

test('coalesces repaint by animation frame and suppresses it after disposal', async () => {
  const frames: FrameRequestCallback[] = [];
  stubRequestFrame((callback) => frames.push(callback));
  stubDecoder(async () => ({ width: 2, height: 2, close() {} }));
  const repaint = mock(() => {});
  const resolveImage = sheetPictures(async () => pngHeader(), repaint);
  resolveImage('first.png');
  resolveImage('second.png');
  await settlePictures();
  expect(repaint).not.toHaveBeenCalled();
  expect(frames).toHaveLength(1);
  frames.shift()!(0);
  expect(repaint).toHaveBeenCalledTimes(1);

  resolveImage('third.png');
  await settlePictures();
  expect(frames).toHaveLength(1);
  resolveImage.dispose();
  frames.shift()!(0);
  expect(repaint).toHaveBeenCalledTimes(1);
});

test('coalesces repaint in a microtask without animation frames', async () => {
  stubDecoder(async () => ({ width: 2, height: 2, close() {} }));
  const repaint = mock(() => {});
  const resolveImage = sheetPictures(async () => pngHeader(), repaint);
  resolveImage('first.png');
  resolveImage('second.png');
  await settlePictures();
  expect(repaint).toHaveBeenCalledTimes(1);
  resolveImage.dispose();
});

test('queues reads in request order and drops queued reads on disposal', async () => {
  const pending = new Map<string, () => void>();
  const read = mock((assetId: string) => new Promise<ArrayBuffer>((resolve) => {
    pending.set(assetId, () => resolve(pngHeader()));
  }));
  const decode = mock(async () => ({ width: 2, height: 2, close() {} }));
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, () => {});
  const assets = ['one.png', 'two.png', 'three.png', 'four.png', 'five.png', 'six.png', 'seven.png'];
  for (const asset of assets) resolveImage(asset);
  expect(read.mock.calls.map(([asset]) => asset)).toEqual(assets.slice(0, 4));

  pending.get('three.png')!();
  pending.get('one.png')!();
  await settlePictures();
  expect(read.mock.calls.map(([asset]) => asset)).toEqual(assets.slice(0, 6));
  expect(decode).toHaveBeenCalledTimes(2);
  resolveImage.dispose();
  for (const finish of pending.values()) finish();
  await settlePictures();
  expect(read).toHaveBeenCalledTimes(6);
  expect(decode).toHaveBeenCalledTimes(2);
});

test('keeps at most four picture decodes outstanding', async () => {
  const pending: Array<() => void> = [];
  stubDecoder(() => new Promise<ImageBitmap>((resolve) => {
    pending.push(() => resolve({ width: 2, height: 2, close() {} }));
  }));
  const read = mock(async (_assetId: string) => pngHeader());
  const resolveImage = sheetPictures(read, () => {});
  const assets = ['one.png', 'two.png', 'three.png', 'four.png', 'five.png'];
  for (const asset of assets) resolveImage(asset);
  await settlePictures();
  expect(pending).toHaveLength(4);
  expect(read).toHaveBeenCalledTimes(4);

  pending.shift()!();
  await settlePictures();
  expect(pending).toHaveLength(4);
  expect(read).toHaveBeenCalledTimes(5);

  for (const finish of pending) finish();
  await settlePictures();
  resolveImage.dispose();
});

test('retries a rejected read once on demand and caches decode failures', async () => {
  const bitmap = { width: 2, height: 2, close() {} };
  stubDecoder(async (blob) => {
    if (blob.size > PNG_HEADER_BYTES) throw new Error('Cannot decode');
    return bitmap;
  });
  let transientAttempts = 0;
  const read = mock(async (assetId: string) => {
    if (assetId === 'permanent.png' || (assetId === 'transient.png' && transientAttempts++ === 0)) {
      throw new Error('Cannot read');
    }
    return pngHeader(2, 2, assetId === 'decode.png' ? 1 : 0);
  });
  const resolveImage = sheetPictures(read, () => {});
  const assets = ['transient.png', 'permanent.png', 'decode.png'];
  for (const asset of assets) expect(resolveImage(asset)).toBeNull();
  await settlePictures();
  expect(read.mock.calls.map(([asset]) => asset)).toEqual(assets);

  for (const asset of assets) expect(resolveImage(asset)).toBeNull();
  await settlePictures();
  expect(resolveImage('transient.png')).toBe(bitmap);
  expect(resolveImage('permanent.png')).toBeNull();
  expect(resolveImage('decode.png')).toBeNull();
  expect(read.mock.calls.map(([asset]) => asset)).toEqual([...assets, 'transient.png', 'permanent.png']);
  resolveImage.dispose();
});
