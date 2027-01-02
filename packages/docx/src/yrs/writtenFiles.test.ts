import { expect, test } from 'bun:test';
import { fileDigest, keepWrittenFile, writtenFiles } from './writtenFiles';

test('a session knows a copy of the file it wrote, also without SubtleCrypto', async () => {
  const session = {}, bytes = Uint8Array.of(1, 2, 3);
  const digest = await fileDigest(bytes.buffer);
  Object.defineProperty(globalThis.crypto, 'subtle', { value: undefined, configurable: true });
  try {
    await keepWrittenFile(session, { bytes });
    expect(writtenFiles(session)).toEqual(new Set([digest]));
    expect(await fileDigest(bytes.slice().buffer)).toBe(digest);
  } finally { Reflect.deleteProperty(globalThis.crypto, 'subtle'); }
});
