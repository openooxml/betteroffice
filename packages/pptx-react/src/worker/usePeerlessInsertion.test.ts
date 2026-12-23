import { expect, spyOn, test } from 'bun:test';
import { peerlessImagePreparation } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

test('picture picker refuses empty, oversized and unsupported files', async () => {
  for (const [size, type] of [[0, 'image/png'], [8 * 1024 * 1024 + 1, 'image/png'], [1, 'image/unknown']] as const) {
    const file = new File([new Uint8Array(size)], 'picture.png', { type });
    await expect(peerlessImagePreparation.prepare(file, {} as PeerlessPresentation))
      .rejects.toThrow('Unsupported picture type or size');
  }
});

test('picture picker accepts small files and exactly 8 MiB', async () => {
  const original = Object.getOwnPropertyDescriptor(globalThis, 'Image');
  class LoadedImage {
    naturalWidth = 400;
    naturalHeight = 200;
    onload?: () => void;
    set src(_url: string) { this.onload?.(); }
  }
  const create = spyOn(URL, 'createObjectURL').mockReturnValue('blob:picture');
  const revoke = spyOn(URL, 'revokeObjectURL').mockImplementation(() => {});
  try {
    Object.defineProperty(globalThis, 'Image', { configurable: true, value: LoadedImage });
    for (const size of [1, 8 * 1024 * 1024]) {
      const file = new File([new Uint8Array(size)], 'picture.png', { type: 'image/png' });
      const result = await peerlessImagePreparation.prepare(file, {} as PeerlessPresentation);
      expect(result.bytes.byteLength).toBe(size);
      expect(result).toMatchObject({ contentType: 'image/png', width: 400, height: 200 });
    }
  } finally {
    create.mockRestore();
    revoke.mockRestore();
    if (original) Object.defineProperty(globalThis, 'Image', original);
    else Reflect.deleteProperty(globalThis, 'Image');
  }
});
