import { afterEach, beforeEach, expect, mock, test } from 'bun:test';
import { sheetPictures } from './sheetPictures';

const decodeImage = globalThis.createImageBitmap;
const requestFrame = Object.getOwnPropertyDescriptor(globalThis, 'requestAnimationFrame');

function stubDecoder(decode: (blob: Blob) => Promise<ImageBitmap>): void {
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
}

function stubRequestFrame(request?: typeof requestAnimationFrame): void {
  Object.defineProperty(globalThis, 'requestAnimationFrame', { configurable: true, writable: true, value: request });
}

function settlePictures(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}

beforeEach(() => stubRequestFrame());

afterEach(() => {
  stubDecoder(decodeImage);
  if (requestFrame) Object.defineProperty(globalThis, 'requestAnimationFrame', requestFrame);
  else Reflect.deleteProperty(globalThis, 'requestAnimationFrame');
});

test('a picture part is read once, decoded, and resolved on the repaint', async () => {
  const bitmap = { width: 2, height: 2 } as ImageBitmap;
  const decode = mock(async (_blob: Blob) => bitmap);
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
  const read = mock(async (_assetId: string) => new Uint8Array([137, 80, 78, 71]).buffer);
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
  const decode = mock(async (blob: Blob) => blob.size === 4 ? bitmap('first')
    : new Promise<ImageBitmap>((resolve) => { late = resolve; }));
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decode });
  let repainted!: () => void;
  const ready = new Promise<void>((resolve) => { repainted = resolve; });
  const resolveImage = sheetPictures(async (assetId) => new ArrayBuffer(assetId.endsWith('1.png') ? 4 : 8),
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
  stubDecoder(async (blob) => bitmaps[blob.size - 1]!);
  const read = mock(async (assetId: string) => new ArrayBuffer(assets.indexOf(assetId) + 1));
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
  const read = mock(async (_assetId: string) => new ArrayBuffer(1));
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
  const resolveImage = sheetPictures(async () => new ArrayBuffer(1), repaint);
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
  const resolveImage = sheetPictures(async () => new ArrayBuffer(1), repaint);
  resolveImage('first.png');
  resolveImage('second.png');
  await settlePictures();
  expect(repaint).toHaveBeenCalledTimes(1);
  resolveImage.dispose();
});

test('queues reads in request order and drops queued reads on disposal', async () => {
  const pending = new Map<string, () => void>();
  const read = mock((assetId: string) => new Promise<ArrayBuffer>((resolve) => {
    pending.set(assetId, () => resolve(new ArrayBuffer(1)));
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
  const read = mock(async (_assetId: string) => new ArrayBuffer(1));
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
    if (blob.size === 2) throw new Error('Cannot decode');
    return bitmap;
  });
  let transientAttempts = 0;
  const read = mock(async (assetId: string) => {
    if (assetId === 'permanent.png' || (assetId === 'transient.png' && transientAttempts++ === 0)) {
      throw new Error('Cannot read');
    }
    return new ArrayBuffer(assetId === 'decode.png' ? 2 : 1);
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
