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
