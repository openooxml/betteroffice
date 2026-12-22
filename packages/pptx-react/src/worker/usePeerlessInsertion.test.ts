import { expect, test } from 'bun:test';
import { peerlessImagePreparation } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

test('picture picker refuses empty, oversized and unsupported files', async () => {
  for (const [size, type] of [[0, 'image/png'], [8 * 1024 * 1024 + 1, 'image/png'], [1, 'image/unknown']] as const) {
    const file = new File([new Uint8Array(size)], 'picture.png', { type });
    await expect(peerlessImagePreparation.prepare(file, {} as PeerlessPresentation))
      .rejects.toThrow('Unsupported picture type or size');
  }
});
