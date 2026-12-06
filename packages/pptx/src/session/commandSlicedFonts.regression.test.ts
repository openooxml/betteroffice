import { expect, mock, test } from 'bun:test';
import { createSlicedFontFaces, type SlicedFontFace } from './commandSlicedFonts';

test('disposing during a worker chunk request preserves whole-face fallback and diagnostics', async () => {
  const originals = ['fonts', 'FontFace'].map((key) => [key, Object.getOwnPropertyDescriptor(globalThis, key)] as const);
  const add = mock((_face: FontFace) => {});
  const loadFace = mock((_family: string) => {});
  Object.defineProperty(globalThis, 'fonts', { configurable: true, value: { add, delete() {} } });
  Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: class {
    constructor(readonly family: string) {}
    async load() { loadFace(this.family); return this; }
  } });
  const sliced = createSlicedFontFaces();
  try {
    let releaseChunk!: () => void;
    const chunk = new Promise<void>((resolve) => { releaseChunk = resolve; });
    const face: SlicedFontFace = {
      revision: 1,
      bytes: () => new ArrayBuffer(8),
      prefetch() {},
      chunksOf: () => [1],
      loadedChunks: () => new Set<number>(),
      async ensureText() {
        await chunk;
        throw new Error('Chunk unavailable');
      },
    };
    const cdnFailure = Object.assign(new Error('CDN unavailable'), {
      diagnostic: { pack: 'cjk', reason: 'cdn-unavailable', detail: 'Whole face unavailable' } as const,
    });
    const reportCdnFailure = mock((_error: unknown) => {});
    const failedWhole = Object.assign(mock(async () => { throw cdnFailure; }), { reportCdnFailure });
    const successfulWhole = mock(async () => new ArrayBuffer(8));
    sliced.add('Noto Sans JP', face, failedWhole);
    sliced.add('MS Gothic', face, successfulWhole);
    const settled = mock((_families: string[]) => {});
    const paints = Promise.all([sliced.coverage.prepare('Noto Sans JP', '日'), sliced.coverage.prepare('MS Gothic', '本')]);
    void paints.then(settled);

    sliced.dispose();
    await new Promise((resolve) => setTimeout(resolve, 0));
    const settledBeforeChunk = settled.mock.calls.length;
    releaseChunk();
    expect(await paints).toEqual(['Noto Sans JP', 'MS Gothic']);
    expect(failedWhole).toHaveBeenCalledTimes(1);
    expect(reportCdnFailure.mock.calls).toEqual([[cdnFailure]]);
    expect(successfulWhole).toHaveBeenCalledTimes(1);
    expect(loadFace.mock.calls).toEqual([['MS Gothic whole']]);
    expect(add).not.toHaveBeenCalled();
    expect(settledBeforeChunk).toBe(0);
  } finally {
    for (const [key, original] of originals) {
      if (original) Object.defineProperty(globalThis, key, original);
      else Reflect.deleteProperty(globalThis, key);
    }
  }
});
