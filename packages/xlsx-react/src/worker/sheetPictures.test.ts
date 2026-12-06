import { afterEach, expect, mock, test } from 'bun:test';
import { sheetPictures } from './sheetPictures';

const decodeImage = globalThis.createImageBitmap;

afterEach(() => {
  Object.defineProperty(globalThis, 'createImageBitmap', { configurable: true, writable: true, value: decodeImage });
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
