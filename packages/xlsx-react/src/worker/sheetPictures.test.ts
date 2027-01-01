import { afterEach, beforeEach, expect, mock, test } from 'bun:test';
import { sheetPictures } from './sheetPictures';

const decodeImage = globalThis.createImageBitmap;
const requestFrame = Object.getOwnPropertyDescriptor(globalThis, 'requestAnimationFrame');
const PNG_HEADER_BYTES = 45;
const PNG_CHUNK_LENGTHS = { acTL: 8, fcTL: 26, tEXt: 3 };

function pngHeader(width = 2, height = 2, idatBytes = 0, chunk?: keyof typeof PNG_CHUNK_LENGTHS): ArrayBuffer {
  const idatOffset = chunk ? PNG_HEADER_BYTES + PNG_CHUNK_LENGTHS[chunk] : 33;
  const bytes = new Uint8Array(idatOffset + 12 + idatBytes);
  bytes.set([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]);
  const header = new DataView(bytes.buffer);
  header.setUint32(16, width);
  header.setUint32(20, height);
  bytes.set([8, 6], 24);
  if (chunk) {
    header.setUint32(33, PNG_CHUNK_LENGTHS[chunk]);
    bytes.set(new TextEncoder().encode(chunk), 37);
  }
  header.setUint32(idatOffset, idatBytes);
  bytes.set([73, 68, 65, 84], idatOffset + 4);
  return bytes.buffer;
}

function jpegFrame(width: number, height: number, marker: number): Uint8Array {
  const bytes = new Uint8Array([0xff, marker, 0, 11, 8, 0, 0, 0, 0, 1, 1, 0x11, 0]);
  const header = new DataView(bytes.buffer);
  header.setUint16(5, height);
  header.setUint16(7, width);
  return bytes;
}

function jpegHeader(width: number, height: number, marker = 0xc0, afterScan: Uint8Array = new Uint8Array()): ArrayBuffer {
  return new Uint8Array([
    0xff, 0xd8,
    0xff, 0xe1, 0, 10, 0x45, 0x78, 0x69, 0x66, 0, 0, 0xff, 0xc0,
    ...jpegFrame(width, height, marker),
    0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0,
    0x11, 0xff, 0, 0xc0, 0xff, 0xd0, 0x22,
    ...afterScan,
    0xff, 0xd9,
  ]).buffer;
}

const pictureHeaders = [
  { extension: 'png', type: 'image/png', max: 100_000, truncatedLength: 23,
    make: (width: number, height: number) => pngHeader(width, height, 0, 'tEXt') },
  { extension: 'jpg', type: 'image/jpeg', max: 65_535, truncatedLength: 21, make: jpegHeader },
];

function stubDecoder(decode: (blob: Blob, options?: ImageBitmapOptions) => Promise<ImageBitmap | { width: number; height: number; close(): void }>): void {
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
}

function stubRequestFrame(request?: typeof requestAnimationFrame): void {
  Object.defineProperty(globalThis, 'requestAnimationFrame', { configurable: true, writable: true, value: request });
}

async function settlePictures(): Promise<void> {
  for (let turn = 0; turn < 12; turn += 1) await new Promise((resolve) => setTimeout(resolve, 0));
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

test('decodes and paints PNG and baseline JPEG pictures', async () => {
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

test('rejects animated PNG chunks and invalid PNG chunk boundaries before decoding', async () => {
  const missingIhdr = pngHeader();
  new Uint8Array(missingIhdr).set([116, 69, 88, 116], 12);
  await expectRejectedHeaders(new Map([
    ['animation.png', pngHeader(2, 2, 0, 'acTL')],
    ['frame.png', pngHeader(2, 2, 0, 'fcTL')],
    ['missing-ihdr.png', missingIhdr],
    ['missing-idat.png', pngHeader().slice(0, 33)],
    ['truncated-idat.png', pngHeader(2, 2, 1).slice(0, -1)],
  ]));
});

test('rejects JPEGs with a second frame after SOS, SOF3, or DNL height before decoding', async () => {
  await expectRejectedHeaders(new Map([
    ['second-frame.jpg', jpegHeader(2, 2, 0xc0, jpegFrame(2, 2, 0xc1))],
    ['lossless.jpg', jpegHeader(2, 2, 0xc3)],
    ['dnl.jpg', jpegHeader(2, 0, 0xc0, new Uint8Array([0xff, 0xdc, 0, 4, 0, 2]))],
    ['truncated-scan.jpg', jpegHeader(2, 2).slice(0, -1)],
  ]));
});

test('decodes a picture smaller when those in sight hold the bitmap budget, and lets go of none', async () => {
  const assets = ['one.png', 'two.png', 'three.png', 'four.png'];
  const bitmap = { width: 4096, height: 3584, close: mock(() => {}) };
  const smaller = { width: 1000, height: 1000, close: mock(() => {}) };
  const decode = mock(async (_blob: Blob, options?: ImageBitmapOptions) => options ? smaller : bitmap);
  const repaint = mock(() => {});
  const read = mock(async (assetId: string) =>
    assetId === 'large.png' ? pngHeader(4096, 4096) : pngHeader(bitmap.width, bitmap.height));
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, repaint);
  for (const assetId of assets) resolveImage(assetId);
  await settlePictures();
  decode.mockClear();

  expect(resolveImage('large.png')).toBeNull();
  await settlePictures();
  expect(resolveImage('large.png')).toBe(smaller as never);
  for (const assetId of assets) expect(resolveImage(assetId)).toBe(bitmap);
  expect(read).toHaveBeenCalledTimes(5);
  const [[, options]] = decode.mock.calls;
  expect(options!.resizeWidth! ** 2 * 4).toBeLessThanOrEqual(256 * 1024 * 1024 - 4 * bitmap.width * bitmap.height * 4);
  expect(bitmap.close).not.toHaveBeenCalled();
  resolveImage.dispose();
});

test('shares the bitmap budget between the pictures in sight, four reads and one decode at a time', async () => {
  const pending: Array<() => void> = [];
  let held = 0;
  const decode = mock((_blob: Blob, options?: ImageBitmapOptions) => new Promise<ImageBitmap>((resolve) => pending.push(() => {
    const side = options?.resizeWidth ?? 4096;
    held += side * side * 4;
    resolve({ width: side, height: side, close() {} } as ImageBitmap);
  })));
  const read = mock(async (_assetId: string) => pngHeader(4096, 4096));
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, () => {});
  const assets = ['one.png', 'two.png', 'three.png', 'four.png', 'five.png'];
  for (const asset of assets) expect(resolveImage(asset)).toBeNull();
  await settlePictures();
  expect(decode).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledTimes(4);

  while (pending.length) { pending.shift()!(); await settlePictures(); }
  expect(read.mock.calls.map(([asset]) => asset)).toEqual(assets);
  for (const asset of assets) expect(resolveImage(asset)).not.toBeNull();
  expect(held).toBeLessThanOrEqual(256 * 1024 * 1024);
  await settlePictures();
  expect(read).toHaveBeenCalledTimes(5);
  resolveImage.dispose();
});

test('releases the bitmap reservation after a decode failure', async () => {
  let failDecode!: (reason: Error) => void;
  const sides: number[] = [];
  const decode = mock(async (blob: Blob, options?: ImageBitmapOptions) => {
    if (blob.size > PNG_HEADER_BYTES) {
      return new Promise<ImageBitmap>((_, reject) => { failDecode = reject; });
    }
    const side = options?.resizeWidth ?? 4096;
    sides.push(side);
    return { width: side, height: side, close() {} } as ImageBitmap;
  });
  const read = mock(async (assetId: string) => pngHeader(4096, 4096, assetId === 'failure.png' ? 1 : 0));
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, () => {});
  for (const asset of ['one.png', 'two.png', 'three.png']) resolveImage(asset);
  await settlePictures();
  expect(sides).toEqual([4096, 4096, 4096]);

  resolveImage('failure.png');
  await settlePictures();
  failDecode(new Error('Cannot decode'));
  await settlePictures();

  resolveImage('next.png');
  await settlePictures();
  expect(sides[3]! ** 2 * 4).toBeGreaterThan(50 * 1024 * 1024);
  expect(resolveImage('next.png')).not.toBeNull();
  expect(resolveImage('failure.png')).toBeNull();
  await settlePictures();
  expect(read).toHaveBeenCalledTimes(5);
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

test('never reads or decodes GIF, BMP, WebP, or EMF pictures', async () => {
  const read = mock(async (_assetId: string) => new ArrayBuffer(0));
  const decode = mock(async () => ({ width: 2, height: 2, close() {} }));
  stubDecoder(decode);
  const resolveImage = sheetPictures(read, () => {});
  const assets = ['image.gif', 'image.bmp', 'image.webp', 'image.emf'];
  for (const asset of assets) expect(resolveImage(asset)).toBeNull();
  await settlePictures();
  for (const asset of assets) expect(resolveImage(asset)).toBeNull();
  expect(read).not.toHaveBeenCalled();
  expect(decode).not.toHaveBeenCalled();
  resolveImage.dispose();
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
  const first = { width: 8192, height: 4095, close: mock(() => {}) };
  const second = { width: 8192, height: 4095, close: mock(() => {}) };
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
