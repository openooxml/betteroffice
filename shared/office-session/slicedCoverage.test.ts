import { afterEach, beforeEach, expect, mock, test } from 'bun:test';
import { createSlicedCoverage, WHOLE_FONT_REVISION } from './slicedCoverage';

let fontFace: PropertyDescriptor | undefined;
beforeEach(() => {
  fontFace = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
  Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: class {
    constructor(readonly family: string) {}
    async load() { return this; }
  } });
});
afterEach(() => {
  if (fontFace) Object.defineProperty(globalThis, 'FontFace', fontFace);
  else Reflect.deleteProperty(globalThis, 'FontFace');
});

function deferred() {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => { resolve = done; });
  return { promise, resolve };
}

const key = 'face:400:normal';

function fixture(load: (chunks: number[]) => Promise<void> = async () => {}) {
  const batches: number[][] = [];
  const loaded = new Set([0]);
  let revision = 1;
  const add = mock((_face: FontFace) => {});
  const remove = mock((_face: FontFace) => {});
  const onRevision = mock((_key: string, _revision: number) => {});
  const open = mock(async () => ({
    get revision() { return revision; },
    bytes: () => Uint8Array.of(revision).buffer,
    chunksOf: (text: string) => [...text].map((character) => Number(character)),
    loadedChunks: () => loaded,
    async ensureChunks(chunks: Iterable<number>) {
      const batch = [...chunks];
      if (!batch.length) return revision;
      batches.push(batch);
      await load(batch);
      for (const chunk of batch) loaded.add(chunk);
      return ++revision;
    },
  }));
  const wholeLoad = mock(async (_key: string) => Uint8Array.of(99).buffer);
  const coverage = createSlicedCoverage({
    fontSet: () => ({ add, delete: remove }),
    revisionFamily: (family, number) => number === WHOLE_FONT_REVISION ? `${family} whole` : `${family} r${number}`,
    open, wholeLoad, onRevision,
  });
  coverage.add(key, 'Test Face');
  return { coverage, batches, add, remove, onRevision, wholeLoad, open };
}

test('one loop per face batches the chunk ids requested during a load', async () => {
  const started = deferred();
  const release = deferred();
  const next = deferred();
  const { coverage, batches, open } = fixture(async (chunks) => {
    if (chunks.includes(1)) {
      started.resolve();
      await release.promise;
    } else await next.promise;
  });
  const first = coverage.prepare(key, '1');
  await started.promise;
  coverage.request(key, '1122');
  const later = coverage.prepare(key, '323');
  expect(batches).toEqual([[1]]);
  release.resolve();
  await first;
  expect(coverage.covers(key, '1')).toBe(true);
  expect(coverage.covers(key, '23')).toBe(false);
  expect(batches).toEqual([[1], [2, 3]]);
  next.resolve();
  await later;
  expect(coverage.covers(key, '123')).toBe(true);
  expect(open).toHaveBeenCalledTimes(1);
});

test('uses the source revision numbers for installation and transport and keeps two faces', async () => {
  const { coverage, add, remove, onRevision } = fixture();
  await coverage.prepare(key, '0');
  expect(coverage.paintFamily(key)).toBe('Test Face r1');
  expect(await coverage.read(key, '1', 1)).toEqual({ revision: 2, bytes: Uint8Array.of(2).buffer });
  expect(await coverage.read(key, '1', 2)).toEqual({ revision: 2 });
  await coverage.prepare(key, '2');
  expect(coverage.paintFamily(key)).toBe('Test Face r3');
  expect(add.mock.calls.map(([face]) => face.family)).toEqual(['Test Face r1', 'Test Face r2', 'Test Face r3']);
  expect(remove.mock.calls.map(([face]) => face.family)).toEqual(['Test Face r1']);
  expect(onRevision.mock.calls).toEqual([[key, 1], [key, 2], [key, 3]]);
  coverage.dispose();
  expect(remove.mock.calls.map(([face]) => face.family)).toEqual(['Test Face r1', 'Test Face r2', 'Test Face r3']);
});

test('a chunk failure installs the whole face once for every alias of the key', async () => {
  const { coverage, wholeLoad, batches, onRevision } = fixture(async () => { throw new Error('Chunk unavailable'); });
  const resolver = () => ({ key, family: 'Test Face' });
  const alias = coverage.resolve('Alias', false, false, resolver)!;
  await coverage.prepare(alias, '1');
  expect(coverage.paintFamily(alias)).toBe('Test Face whole');
  expect(coverage.covers(key, '2')).toBe(true);
  expect(await coverage.read(key, '2', null)).toEqual({ revision: WHOLE_FONT_REVISION, bytes: Uint8Array.of(99).buffer });
  expect(batches).toEqual([[1]]);
  expect(onRevision.mock.calls).toEqual([[key, WHOLE_FONT_REVISION]]);
  expect(wholeLoad.mock.calls).toEqual([[key]]);
});

test('a later prepare retries a failed chunk and its failed whole-face fallback', async () => {
  const { coverage, batches, wholeLoad, onRevision } = fixture(async () => { throw new Error('Chunk unavailable'); });
  wholeLoad.mockRejectedValueOnce(new Error('Whole face unavailable'));

  await coverage.prepare(key, '1');
  expect(coverage.paintFamily(key)).toBe('Test Face');
  expect(coverage.covers(key, '1')).toBe(false);
  expect(onRevision).not.toHaveBeenCalled();

  await coverage.prepare(key, '1');
  expect(batches).toEqual([[1], [1]]);
  expect(wholeLoad.mock.calls).toEqual([[key], [key]]);
  expect(coverage.paintFamily(key)).toBe('Test Face whole');
  expect(onRevision.mock.calls).toEqual([[key, WHOLE_FONT_REVISION]]);
});

test('disposing during a chunk load resolves prepare and drops the late revision', async () => {
  const started = deferred();
  const release = deferred();
  const { coverage, add, remove, onRevision } = fixture(async () => {
    started.resolve();
    await release.promise;
  });
  await coverage.prepare(key, '0');
  const painting = coverage.prepare(key, '1');
  await started.promise;
  const expectOnlyInitialRevision = () => {
    expect(add.mock.calls.map(([face]) => face.family)).toEqual(['Test Face r1']);
    expect(onRevision.mock.calls).toEqual([[key, 1]]);
  };
  coverage.dispose();
  expectOnlyInitialRevision();
  await painting;
  expectOnlyInitialRevision();
  expect(remove.mock.calls.map(([face]) => face.family)).toEqual(['Test Face r1']);
  release.resolve();
  await new Promise((resolve) => setTimeout(resolve, 0));
  expectOnlyInitialRevision();
});

test('disposing in a revision liveness check prevents installation and notification', async () => {
  const { coverage, add, onRevision } = fixture();
  const entry = coverage.get(key)!;
  const installed = await entry.install(1, Uint8Array.of(1).buffer, undefined, 'Test Face', () => {
    coverage.dispose();
    expect(add).not.toHaveBeenCalled();
    expect(onRevision).not.toHaveBeenCalled();
    return true;
  });
  expect(installed).toBeUndefined();
  expect(add).not.toHaveBeenCalled();
  expect(onRevision).not.toHaveBeenCalled();
});
