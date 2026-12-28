import { afterAll, afterEach, beforeEach, expect, jest, spyOn, test } from 'bun:test';
import { configureFontCdn } from '@betteroffice/fonts';
import { getFontCdnConfiguration, setFontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { spyOnFontFetch } from '../../../fonts/src/fontFetch.test-support';
import { decodeFontFace } from '../../../fonts/src/decode';
import { parseSkeleton } from '../../../fonts/src/slices';
import {
  NATIVE_ENGINE_OBJECT_FAILED,
  NATIVE_MEMORY_BUDGET_EXCEEDED,
  NATIVE_PANIC_CODE,
} from '@betteroffice/shared/office-session/trap';
import { createRustMeasureSource, type ResidentFontRequirement } from '../layout/measure/rustMeasureSource';
import * as wasm from '../layout/wasm';
import {
  FILL_DELAY_MS, FILL_QUIET_MS, glyphsByFont, ResidentProgressiveFonts, type ProgressiveFontSpec, type SharedOutlineFaces,
} from './residentProgressiveFonts';

const assets = new URL('../../../fonts-cjk/assets/', import.meta.url);
const manifest = JSON.parse(readFileSync(new URL('manifest.json', assets), 'utf8')) as {
  faces: Array<{ file: string; slices?: ProgressiveFontSpec['source']['ref'] }>;
};
const ref = manifest.faces.find((face) => face.file === 'NotoSansJP-Regular.otf.zst')!.slices!;
const index = JSON.parse(readFileSync(new URL(ref.index, assets), 'utf8')) as {
  skeleton: { file: string };
  core: { file: string };
  chunks: Array<{ id: number; file: string }>;
};
const chunkFile = (id: number) => index.chunks.find((chunk) => chunk.id === id)!.file;

const hits = new Map<string, number>();
const failing = new Set<string>();
const residents: ResidentProgressiveFonts[] = [];
let generation = 0;
let assetBase: URL;
let gate: (ReturnType<typeof Promise.withResolvers<void>> & { onChunk?: () => void }) | null = null;
let restoreFillTest: (() => void) | undefined;
const server = Bun.serve({
  port: 0,
  async fetch(request) {
    const path = new URL(request.url).pathname;
    if (!path.startsWith(assetBase.pathname)) return new Response(null, { status: 410 });
    const file = decodeURIComponent(path.slice(assetBase.pathname.length));
    hits.set(file, (hits.get(file) ?? 0) + 1);
    if (failing.delete(file)) return new Response('unavailable', { status: 503 });
    if (gate && index.chunks.some((chunk) => chunk.file === file)) {
      gate.onChunk?.();
      await gate.promise;
    }
    return new Response(Bun.file(new URL(file, assets)));
  },
});
afterAll(() => server.stop(true));

const files = [ref.index, index.skeleton.file, index.core.file, ...index.chunks.map((chunk) => chunk.file)];
let spec: ProgressiveFontSpec;
let filling: ProgressiveFontSpec;
beforeEach(() => {
  hits.clear();
  failing.clear();
  assetBase = new URL(`${++generation}/`, server.url);
  spec = { slot: 0, source: { ref, urls: Object.fromEntries(files.map((file) => [file, new URL(file, assetBase).href])), timeoutMs: 5_000 } };
  filling = { ...spec, fill: true };
});
afterEach(() => {
  for (const resident of residents.splice(0)) resident.dispose();
  gate?.resolve();
  gate = null;
  restoreFillTest?.();
  restoreFillTest = undefined;
});

const decode = async (encoded: ArrayBuffer, maxOutput: number) => (await decodeFontFace(encoded, undefined, { maxOutput })).font;

const skeleton = new DataView(await decode(await Bun.file(new URL(index.skeleton.file, assets)).arrayBuffer(), 64 << 20));
const glyphIn = (chunk: number) => {
  const glyphs = skeleton.getUint32(8);
  for (let glyph = 0; glyph < glyphs; glyph += 1) if (skeleton.getUint16(32 + glyph * 2) === chunk) return glyph;
  throw new Error(`no glyph in chunk ${chunk}`);
};

function createResident(...args: ConstructorParameters<typeof ResidentProgressiveFonts>) {
  const resident = new ResidentProgressiveFonts(...args);
  residents.push(resident);
  return resident;
}

function fonts(engine: (fontId: number, bytes: Uint8Array) => void = () => {},
  specs: ProgressiveFontSpec[] = [spec], ids: number[] = [10, 11], substituteOf: (number | undefined)[] = [undefined, 0],
  shared?: SharedOutlineFaces) {
  const logs: string[] = [];
  const updates: Array<{ fontId: number; length: number }> = [];
  const resident = createResident(specs, ids, substituteOf, {
    updateFontOutlines(fontId, bytes) {
      engine(fontId, bytes);
      updates.push({ fontId, length: bytes.byteLength });
    },
  }, decode, (message) => logs.push(message), undefined, shared);
  return { resident, logs, updates };
}

const chunkHits = () => index.chunks.filter((chunk) => hits.has(chunk.file)).length;
const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

function syntheticSlices(name: string) {
  const glyphCount = 3;
  const prefixOffset = 32 + glyphCount * 2;
  const prefixLength = 56;
  const skeleton = new DataView(new ArrayBuffer(prefixOffset + prefixLength));
  skeleton.setUint32(0, 0x424f534b);
  skeleton.setUint16(4, 1);
  skeleton.setUint32(8, glyphCount);
  skeleton.setUint32(12, 12);
  skeleton.setUint32(16, prefixLength);
  skeleton.setUint32(20, 44);
  skeleton.setUint32(24, prefixLength);
  skeleton.setUint16(34, 1);
  skeleton.setUint16(36, 2);
  skeleton.setUint32(prefixOffset, 0x4f54544f);
  skeleton.setUint16(prefixOffset + 4, 2);
  skeleton.setUint32(prefixOffset + 12, 0x43464620);
  skeleton.setUint32(prefixOffset + 20, prefixLength);
  skeleton.setUint32(prefixOffset + 28, 0x68656164);
  skeleton.setUint32(prefixOffset + 36, 44);
  skeleton.setUint32(prefixOffset + 40, 12);

  const chunk = (glyph: number) => {
    const bytes = new Uint8Array(15);
    const view = new DataView(bytes.buffer);
    view.setUint32(0, 1);
    view.setUint32(4, glyph);
    view.setUint32(8, 3);
    bytes.set([0x8b, 0x16, 0x0e], 12);
    return bytes.buffer;
  };
  const assets = new Map([
    ['skeleton.bin', skeleton.buffer], ['core.bin', new ArrayBuffer(4)], ['one.bin', chunk(1)], ['two.bin', chunk(2)],
  ]);
  const sha256 = (bytes: ArrayBuffer) => createHash('sha256').update(new Uint8Array(bytes)).digest('hex');
  const entry = (file: string) => {
    const bytes = assets.get(file)!;
    return { file, encodedLength: bytes.byteLength, byteLength: bytes.byteLength, sha256: sha256(bytes) };
  };
  const indexFile = `${name}.json`;
  const index = new TextEncoder().encode(JSON.stringify({ format: 1, skeleton: entry('skeleton.bin'), core: entry('core.bin'),
    chunks: [{ id: 1, ...entry('one.bin') }, { id: 2, ...entry('two.bin') }] }));
  assets.set(indexFile, index.buffer);
  const source: ProgressiveFontSpec['source'] = {
    ref: { format: 1, index: indexFile, indexSha256: sha256(index.buffer) },
    urls: Object.fromEntries([...assets.keys()].map(file => [file, `https://${name}.example/${file}`])),
  };
  return { assets, source, coreFace: new Uint8Array(parseSkeleton(new Uint8Array(skeleton.buffer)).reassemble(new Map())) };
}

const decodeSynthetic = async (bytes: ArrayBuffer) => bytes;

test('a page walk collects the glyph ids of every run, including nested regions', () => {
  const page = {
    items: [{ kind: 'glyphRun', fontId: 10, glyphs: [{ id: 5 }, { id: 6 }] }],
    regions: [{ notes: [{ kind: 'glyphRun', fontId: 11, glyphs: [{ id: 7 }] }] }],
  };
  expect(glyphsByFont(page)).toEqual(new Map([[10, new Set([5, 6])], [11, new Set([7])]]));
});

test('outlines a frame draws install before it paints, one fetch per chunk across concurrent frames and substitutes', async () => {
  const { resident, updates } = fonts();
  const glyph = glyphIn(41);
  const [first, second] = await Promise.all([
    resident.ensure(new Map([[10, new Set([glyph])]])),
    resident.ensure(new Map([[11, new Set([glyph])]])),
  ]);
  expect(new Set([...first, ...second])).toEqual(new Set([10]));
  expect(updates.map((update) => update.fontId)).toEqual([10]);
  expect(hits.get(chunkFile(41))).toBe(1);
  expect([ref.index, index.skeleton.file, index.core.file].map((file) => hits.get(file))).toEqual([1, 1, 1]);
  expect(resident.fontIdsOf(new Set([10]))).toEqual(new Set([10, 11]));

  expect(await resident.ensure(new Map([[10, new Set([glyph, glyphIn(0)])]]))).toEqual(new Set());
  expect(updates).toHaveLength(1);
  expect(hits.get(chunkFile(41))).toBe(1);
  expect(await resident.ensure(new Map([[99, new Set([glyph])]]))).toEqual(new Set());
});

test.each([false, true])('an unmarked face does not report another frame’s install for an unchanged glyph (timed out: %s)', async (timedOut) => {
  const { source } = syntheticSlices('concurrent-frames');
  const frameStarted = Promise.withResolvers<void>();
  const frameReady = Promise.withResolvers<void>();
  const unchangedGlyph = timedOut ? 2 : 0;
  const loaded = new Set([0]);
  const face = {
    get revision() { return loaded.size; },
    bytes: () => new ArrayBuffer(0),
    complete: () => false,
    loadedChunks: () => loaded,
    chunksOfGlyphs: (ids: Iterable<number>) => [...ids],
    async ensureGlyphs(ids: Iterable<number>) {
      if ([...ids].includes(unchangedGlyph)) {
        frameStarted.resolve();
        await frameReady.promise;
      } else {
        loaded.add(1);
      }
      return loaded.size;
    },
  };
  const resident = createResident([{ slot: 0, source }], [10], [], { updateFontOutlines() {} },
    decodeSynthetic, () => {}, async () => ({ openProgressiveFace: async () => face, readFontAsset: async () => new ArrayBuffer(0) }));
  try {
    const frame = resident.ensure(new Map([[10, new Set([unchangedGlyph])]]), timedOut ? 0 : undefined);
    await frameStarted.promise;
    expect(await resident.ensure(new Map([[10, new Set([1])]]))).toEqual(new Set([10]));
    if (timedOut) await frame;
    frameReady.resolve();
    expect(await frame).toEqual(new Set());
    await resident.whenInstalled();
    expect(resident.lateInstalls).toBe(0);
  } finally {
    frameReady.resolve();
    resident.dispose();
  }
});

test('a frame stops waiting at the guard, logs once, and repaints when the outlines arrive', async () => {
  const { resident, logs, updates } = fonts();
  const held = gate = Promise.withResolvers<void>();
  let repaints = 0;
  resident.onLateInstall(() => {
    repaints += 1;
  });
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(50)])]]), 30)).toEqual(new Set());
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(51)])]]), 30)).toEqual(new Set());
  expect(logs.filter((message) => message.includes('still loading after 30 ms'))).toHaveLength(1);
  expect(updates).toHaveLength(0);
  held.resolve();
  await resident.whenInstalled();
  expect(repaints).toBeGreaterThanOrEqual(1);
  expect(resident.lateInstalls).toBe(repaints);
  expect(updates.length).toBeGreaterThanOrEqual(1);
  expect([chunkFile(50), chunkFile(51)].map((file) => hits.get(file))).toEqual([1, 1]);
});

test('frames arriving during the progressive module import share it before waiting for outlines', async () => {
  const module = await import('@betteroffice/fonts/progressive');
  let arrive!: (value: typeof module) => void;
  const imported = new Promise<typeof module>((resolve) => { arrive = resolve; });
  let loads = 0;
  let updates = 0;
  let framesFinished = 0;
  const resident = createResident([spec], [10, 11], [undefined, 0], {
    updateFontOutlines() { updates++; },
  }, decode, () => {}, () => { loads++; return imported; });
  try {
    const frames = [resident.ensure(new Map([[10, new Set([glyphIn(41)])]]), 10),
      resident.ensure(new Map([[11, new Set([glyphIn(42)])]]), 10)]
      .map((frame) => frame.then(() => { framesFinished++; }));
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(framesFinished).toBe(0);
    expect(loads).toBe(1);
    expect(updates).toBe(0);
    arrive(module);
    await Promise.all(frames);
    await resident.whenInstalled();
    expect(updates).toBeGreaterThanOrEqual(1);
    expect([ref.index, chunkFile(41), chunkFile(42)].map((file) => hits.get(file))).toEqual([1, 1, 1]);
    expect(loads).toBe(1);
  } finally { resident.dispose(); }
});

test('a chunk that fails to load is fetched again', async () => {
  const { resident, updates, logs } = fonts();
  failing.add(chunkFile(60));
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(60)])]]))).toEqual(new Set([10]));
  expect(hits.get(chunkFile(60))).toBe(2);
  expect(updates).toHaveLength(1);
  expect(logs).toEqual([]);
});

test('resident outlines retry after an implicit CDN failure without refusing the face', async () => {
  const previous = getFontCdnConfiguration();
  configureFontCdn({ baseUrl: false });
  const base = 'https://docx-cooldown.example/npm/@betteroffice/fonts-cjk@1/assets/';
  const urls = Object.fromEntries(files.map((file) => [file, new URL(file, base).href]));
  const source = { ref, urls, implicitCdnFiles: files };
  const { resident, updates } = fonts(undefined, [{ slot: 0, source }]);
  const now = Date.now();
  const clock = spyOn(Date, 'now').mockReturnValue(now);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  let offline = true;
  let requests = 0;
  const file = chunkFile(60);
  const fetch = spyOnFontFetch(async (input) => {
    const path = String(input).slice(base.length);
    if (path === file) {
      requests += 1;
      if (offline) throw new TypeError('Offline');
    }
    return new Response(Bun.file(new URL(path, assets)));
  });
  const refused: number[] = [];
  resident.onRefused((id) => refused.push(id));
  const wanted = new Map([[10, new Set([glyphIn(60)])]]);
  try {
    expect(await resident.ensure(wanted)).toEqual(new Set());
    await resident.whenInstalled();
    expect(requests).toBe(1);
    expect(refused).toEqual([]);
    expect(await resident.ensure(wanted)).toEqual(new Set());
    await resident.whenInstalled();
    expect(requests).toBe(1);

    offline = false;
    clock.mockReturnValue(now + 60_000);
    await resident.ensure(wanted);
    await resident.whenInstalled();
    expect(requests).toBe(2);
    expect(updates).toHaveLength(1);
  } finally {
    resident.dispose();
    fetch.mockRestore();
    warn.mockRestore();
    clock.mockRestore();
    configureFontCdn({ baseUrl: false });
    setFontCdnConfiguration(previous);
  }
});

test('an engine refusal is reported for a whole-face reload and is never retried with sliced outlines', async () => {
  let calls = 0;
  const { resident, logs } = fonts(() => {
    calls += 1;
    throw new Error('tables differ');
  });
  const refused: number[] = [];
  resident.onRefused((fontId) => refused.push(fontId));
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(70)])]]))).toEqual(new Set());
  expect(await resident.ensure(new Map([[11, new Set([glyphIn(71)])]]))).toEqual(new Set());
  expect(refused).toEqual([10]);
  expect(calls).toBe(1);
  expect(logs.some((message) => message.includes('refused the outlines') && message.includes('tables differ'))).toBe(true);
  expect(hits.get(chunkFile(71))).toBeUndefined();
});

test.each([
  ['a WebAssembly trap', () => new WebAssembly.RuntimeError('unreachable')],
  ['a native budget failure', () => new Error(`${NATIVE_MEMORY_BUDGET_EXCEEDED} (64 bytes over a 0-byte budget)`)],
  ['a native panic', () => Object.assign(new Error('panicked at engine'), { code: NATIVE_PANIC_CODE })],
  ['a native failed object', () => new Error(NATIVE_ENGINE_OBJECT_FAILED)],
] as const)('an engine trap from installing outlines (%s) is rethrown, not taken as a refusal', async (_, trap) => {
  const thrown = trap();
  const { resident } = fonts(() => {
    throw thrown;
  });
  const refused: number[] = [];
  resident.onRefused((fontId) => refused.push(fontId));
  await expect(resident.ensure(new Map([[10, new Set([glyphIn(72)])]]))).rejects.toBe(thrown);
  expect(refused).toEqual([]);
});

test('slots registered with the same sliced face share one outline state and install to every slot', async () => {
  const { resident, updates } = fonts(undefined, [spec, { ...spec, slot: 1 }], [10, 20], [undefined, undefined]);
  const [first, second] = [glyphIn(41), glyphIn(42)];
  await Promise.all([
    resident.ensure(new Map([[10, new Set([first])]])),
    resident.ensure(new Map([[20, new Set([second])]])),
  ]);
  expect(hits.get(ref.index)).toBe(1);
  expect([chunkFile(41), chunkFile(42)].map((file) => hits.get(file))).toEqual([1, 1]);
  const last = new Map(updates.map((update) => [update.fontId, update.length]));
  expect([...last.keys()].sort()).toEqual([10, 20]);
  expect(last.get(10)).toBe(last.get(20));
  expect(updates.at(-1)!.length).toBe(Math.max(...updates.map((update) => update.length)));
  expect(resident.fontIdsOf(new Set([10]))).toEqual(new Set([10, 20]));
  expect(resident.size).toBe(1);
});

test('fonts that were replaced never install outlines that arrive later', async () => {
  const { resident, updates } = fonts();
  const held = gate = Promise.withResolvers<void>();
  let repaints = 0;
  resident.onLateInstall(() => {
    repaints += 1;
  });
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(52)])]]), 20)).toEqual(new Set());
  resident.dispose();
  held.resolve();
  await resident.whenInstalled();
  expect(updates).toEqual([]);
  expect(repaints).toBe(0);
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(53)])]]))).toEqual(new Set());
  expect(hits.get(chunkFile(53))).toBeUndefined();
});

test('a worker that cannot load the progressive module has the face reloaded whole instead of retrying', async () => {
  const logs: string[] = [];
  let loads = 0;
  const resident = createResident([spec], [10, 11], [undefined, 0], {
    updateFontOutlines() {
      throw new Error('no outlines expected');
    },
  }, decode, (message) => logs.push(message), async () => {
    loads += 1;
    throw new TypeError('Failed to resolve module specifier "@betteroffice/fonts/progressive"');
  });
  const refused: number[] = [];
  resident.onRefused((fontId) => refused.push(fontId));
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(41)])]]))).toEqual(new Set());
  expect(await resident.ensure(new Map([[11, new Set([glyphIn(42)])]]))).toEqual(new Set());
  expect(refused).toEqual([10]);
  expect(loads).toBe(1);
  expect(hits.size).toBe(0);
  expect(logs.filter((message) => message.includes('progressive font module is unavailable'))).toHaveLength(1);
});

test('a fill loads every chunk of a marked face once frames are quiet, installs it once, and later frames fetch nothing', async () => {
  const { resident, updates, logs } = fonts(undefined, [filling]);
  const filled: number[][] = [];
  resident.onFilled((owners) => filled.push([...owners]));
  resident.scheduleFill();
  resident.scheduleFill();
  await resident.whenFilled();
  expect(index.chunks.every((chunk) => hits.get(chunk.file) === 1)).toBe(true);
  expect(updates.map((update) => update.fontId)).toEqual([10]);
  expect(filled).toEqual([[10]]);
  expect(logs).toEqual([]);
  hits.clear();
  expect(await resident.ensure(new Map([[11, new Set([glyphIn(41), glyphIn(97)])]]))).toEqual(new Set());
  expect(hits.size).toBe(0);
  expect(updates).toHaveLength(1);
});

test('an engine trap while a fill installs its face reaches the trap listeners, not the log', async () => {
  const thrown = new WebAssembly.RuntimeError('unreachable');
  const { resident, logs } = fonts(() => {
    throw thrown;
  }, [filling]);
  const trapped: Error[] = [];
  resident.onTrapped((error) => trapped.push(error));
  resident.scheduleFill();
  await resident.whenFilled();
  expect(trapped).toEqual([thrown]);
  expect(logs).toEqual([]);
});

test.each(['core.bin', 'one.bin'])('a fill decoding %s still reports an engine trap after disposal', async (target) => {
  const { assets, source } = syntheticSlices('disposed-fill');
  const { openProgressiveFace } = await import('@betteroffice/fonts/progressive');
  const decoding = Promise.withResolvers<void>();
  const blocked = Promise.withResolvers<ArrayBuffer>();
  const thrown = new WebAssembly.RuntimeError('unreachable');
  const trapped: Error[] = [];
  const logs: string[] = [];
  const targetBytes = new Uint8Array(assets.get(target)!);
  const resident = createResident([{ slot: 0, source, fill: true }], [10], [], { updateFontOutlines() {} },
    async (bytes) => {
      const matches = bytes.byteLength === targetBytes.byteLength &&
        new Uint8Array(bytes).every((byte, index) => byte === targetBytes[index]);
      if (!matches) return bytes;
      decoding.resolve();
      return blocked.promise;
    }, (message) => logs.push(message), async () => ({ openProgressiveFace,
      async readFontAsset(file: string) { return assets.get(file)!.slice(0); },
    }));
  resident.onTrapped((error) => trapped.push(error));
  resident.scheduleFill();
  await decoding.promise;
  const filled = resident.whenFilled();
  resident.dispose();
  blocked.reject(thrown);
  await filled;
  expect(trapped).toEqual([thrown]);
  expect(logs).toEqual([]);
});

test('a face not marked to fill loads only as frames need it', async () => {
  const { resident } = fonts();
  resident.scheduleFill();
  await resident.whenFilled();
  expect(hits.size).toBe(0);
});

test('a fill waits while frames draw, so no frame waits for it', async () => {
  const { resident, updates } = fonts(undefined, [{ ...filling, source: { ...filling.source, timeoutMs: undefined } }]);
  const wanted = new Map([[10, new Set([glyphIn(41)])]]);
  const base = assetBase.href;
  expect(await resident.ensure(wanted)).toEqual(new Set([10]));

  const immediate = setImmediate;
  let now = -10_000;
  jest.useFakeTimers();
  const clock = spyOn(performance, 'now').mockImplementation(() => now);
  const fetch = spyOn(globalThis, 'fetch');
  restoreFillTest = () => {
    fetch.mockRestore();
    clock.mockRestore();
    jest.useRealTimers();
  };
  // The fill gets its turn after each step, before the next frame draws.
  const advance = async (ms: number) => {
    now += ms;
    jest.advanceTimersByTime(ms);
    await new Promise<void>((resolve) => immediate(resolve));
  };

  resident.scheduleFill();
  const fillRequested = Promise.withResolvers<void>();
  gate = { ...Promise.withResolvers<void>(), onChunk: fillRequested.resolve };
  const step = FILL_QUIET_MS / 3;
  for (let elapsed = step; elapsed <= FILL_DELAY_MS + 2 * FILL_QUIET_MS; elapsed += step) {
    await advance(step);
    expect(await resident.ensure(wanted)).toEqual(new Set());
  }
  expect(fetch.mock.calls.filter(([url]) => String(url).startsWith(base))).toHaveLength(0);
  expect(chunkHits()).toBe(1);
  expect(updates).toHaveLength(1);

  await advance(FILL_QUIET_MS);
  const filled = resident.whenFilled();
  await Promise.race([fillRequested.promise, filled]);
  expect(chunkHits()).toBeGreaterThan(1);
  expect(await resident.ensure(wanted)).toEqual(new Set());
  restoreFillTest();
  restoreFillTest = undefined;
  gate.resolve();
  gate = null;
  await filled;
  expect(chunkHits()).toBe(index.chunks.length);
});

test('frames during a fill rebuild the face only for a glyph whose outline the engine lacks', async () => {
  const { resident, updates } = fonts(undefined, [filling]);
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(41)])]]))).toEqual(new Set([10]));
  expect(updates).toHaveLength(1);
  // Each batch's chunks arrive only once the next frame has drawn, as over a slow network: a quiet stretch between
  // frames otherwise lets the fill load every batch and install the whole face.
  gate = Promise.withResolvers<void>();
  resident.scheduleFill();
  // Frames a quiet stretch apart let the fill load a batch between them; each draws only the installed glyph.
  while (chunkHits() < 17) {
    await sleep(FILL_QUIET_MS + 50);
    expect(await resident.ensure(new Map([[10, new Set([glyphIn(41)])]]))).toEqual(new Set());
    const held = gate;
    gate = Promise.withResolvers<void>();
    held.resolve();
  }
  expect(updates).toHaveLength(1);
  // A glyph the fill loaded but has not installed yet still reaches the engine before its frame paints.
  const loadedByFill = index.chunks.map((chunk) => chunk.id).find((id) => id !== 41)!;
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(loadedByFill)])]]))).toEqual(new Set([10]));
  expect(updates).toHaveLength(2);
  gate.resolve();
  gate = null;
  await resident.whenFilled();
  expect(updates).toHaveLength(3);
  expect(await resident.ensure(new Map([[11, new Set([glyphIn(41), glyphIn(loadedByFill)])]]))).toEqual(new Set());
  expect(updates).toHaveLength(3);
}, 20_000);

test('a fill that fails logs and leaves the face loading as frames need it', async () => {
  const { resident, logs, updates } = fonts(undefined, [filling]);
  failing.add(chunkFile(41));
  resident.scheduleFill();
  await resident.whenFilled();
  expect(logs.filter((message) => message.includes('could not load whole'))).toHaveLength(1);
  expect(updates).toEqual([]);
  expect(await resident.ensure(new Map([[10, new Set([glyphIn(41)])]]))).toEqual(new Set([10]));
  expect(hits.get(chunkFile(41))).toBe(2);
});

test('a face refused during its fill does not stop the next face from filling', async () => {
  const first = syntheticSlices('refused-fill');
  const second = syntheticSlices('next-fill');
  const { openProgressiveFace } = await import('@betteroffice/fonts/progressive');
  const started = Promise.withResolvers<void>();
  const release = Promise.withResolvers<void>();
  const refused: number[] = [];
  const filled: number[] = [];
  const resident = createResident([
    { slot: 0, source: first.source, fill: true }, { slot: 1, source: second.source, fill: true },
  ], [10, 20], [], {
    updateFontOutlines(id) { if (id === 10) throw new Error('tables differ'); },
  }, decodeSynthetic, () => {}, async () => ({ openProgressiveFace,
    async readFontAsset(file: string, url: URL) {
      if (url.hostname === 'refused-fill.example' && file === 'one.bin') {
        started.resolve();
        await release.promise;
      }
      return (url.hostname === 'refused-fill.example' ? first : second).assets.get(file)!.slice(0);
    },
  }));
  resident.onRefused((owner) => refused.push(owner));
  resident.onFilled((owners) => filled.push(...owners));
  resident.scheduleFill();
  try {
    await started.promise;
    await resident.ensure(new Map([[10, new Set([2])]]));
    expect(refused).toEqual([10]);
    release.resolve();
    await resident.whenFilled();
    expect(filled).toEqual([20]);
  } finally {
    release.resolve();
    resident.dispose();
  }
});

test('a face filled under one font environment draws under the next without fetching again', async () => {
  const shared: SharedOutlineFaces = new Map();
  const first = fonts(undefined, [filling], undefined, undefined, shared);
  first.resident.scheduleFill();
  await first.resident.whenFilled();
  first.resident.dispose();
  hits.clear();
  const next = fonts(undefined, [{ ...spec, slot: 1 }], [20, 21], [undefined, undefined], shared);
  expect(await next.resident.ensure(new Map([[21, new Set([glyphIn(41)])]]))).toEqual(new Set([21]));
  expect(hits.size).toBe(0);
  expect(next.updates.map((update) => update.fontId)).toEqual([21]);
});

test.each(['chunk URL', 'timeout'] as const)('a replacement uses the new outline source when its %s changes', async (changed) => {
  const { assets, source } = syntheticSlices('worker-source');
  const replacement = changed === 'chunk URL'
    ? { ...source, urls: { ...source.urls, 'two.bin': 'https://replacement.example/two.bin' } }
    : { ...source, timeoutMs: 1_000 };
  const { openProgressiveFace } = await import('@betteroffice/fonts/progressive');
  const reads: Array<{ file: string; url: string; timeoutMs?: number }> = [];
  const load = async () => ({ openProgressiveFace,
    async readFontAsset(file: string, url: URL, timeoutMs?: number) {
      reads.push({ file, url: url.href, timeoutMs });
      return assets.get(file)!.slice(0);
    },
  });
  const shared: SharedOutlineFaces = new Map();
  const open = (source: ProgressiveFontSpec['source']) => createResident([{ slot: 0, source }], [10], [],
    { updateFontOutlines() {} }, decodeSynthetic, () => {}, load, shared);
  const first = open(source);
  try {
    await first.ensure(new Map([[10, new Set([1])]]));
    await first.whenInstalled();
    expect(reads.map(read => read.file).sort()).toEqual([source.ref.index, 'skeleton.bin', 'core.bin', 'one.bin'].sort());
  } finally { first.dispose(); }
  const next = open(replacement);
  try {
    await next.ensure(new Map([[10, new Set([2])]]));
    await next.whenInstalled();
    expect(reads.filter(read => read.file === 'two.bin')).toEqual([
      { file: 'two.bin', url: replacement.urls['two.bin'], timeoutMs: replacement.timeoutMs },
    ]);
    expect(shared.size).toBe(1);
  } finally { next.dispose(); }
});

test('slots with the same slice index retain and use their own outline sources', async () => {
  const { assets, source } = syntheticSlices('distinct-sources');
  const replacement = { ...source, urls: { ...source.urls, 'two.bin': 'https://replacement.example/two.bin' }, timeoutMs: 1_000 };
  const { openProgressiveFace } = await import('@betteroffice/fonts/progressive');
  const reads: Array<{ file: string; url: string; timeoutMs?: number }> = [];
  const load = async () => ({ openProgressiveFace,
    async readFontAsset(file: string, url: URL, timeoutMs?: number) {
      reads.push({ file, url: url.href, timeoutMs });
      return assets.get(file)!.slice(0);
    },
  });
  const shared: SharedOutlineFaces = new Map();
  const open = (specs: ProgressiveFontSpec[]) => createResident(specs, specs.map(({ slot }) => 10 + slot), [],
    { updateFontOutlines() {} }, decodeSynthetic, () => {}, load, shared);
  const previous = open([{ slot: 0, source: replacement }]);
  await previous.ensure(new Map([[10, new Set([1])]]));
  previous.dispose();
  reads.length = 0;
  const resident = open([{ slot: 0, source }, { slot: 1, source: replacement }]);
  try {
    expect(await resident.ensure(new Map([[11, new Set([2])]]))).toEqual(new Set([11]));
    expect(reads).toEqual([{ file: 'two.bin', url: replacement.urls['two.bin'], timeoutMs: 1_000 }]);
    expect(resident.fontIdsOf(new Set([11]))).toEqual(new Set([11]));
    expect(await resident.ensure(new Map([[10, new Set([2])]]))).toEqual(new Set([10]));
    expect(shared.size).toBe(2);
  } finally { resident.dispose(); }
});

test('default document fonts register and request only what the document draws', async () => {
  const { assets, source, coreFace } = syntheticSlices('ordinary-document');
  const regular = Uint8Array.of(1, 2);
  const loadRegular = async () => regular.buffer;
  const sliced = (face: ProgressiveFontSpec['source']) => Object.assign(
    async () => { throw new Error('the whole face was requested'); },
    { slices: { ref: face.ref, base: new URL('.', face.urls[face.ref.index]!).href,
      url: async (file: string) => new URL(face.urls[file]!), decode: decodeSynthetic, retain: false } },
  );
  const japanese = sliced(source);
  const korean = sliced(syntheticSlices('unused-korean').source);
  const registered: Uint8Array[] = [];
  const measurement = createRustMeasureSource({ progressive: true, standIns: false,
    bundled: { resolve: () => loadRegular,
      resolveScriptFallback: script => script === 'cjk-jp' ? japanese : script === 'cjk-kr' ? korean : undefined },
    engine: { registerFont: bytes => registered.push(bytes) - 1, clearFonts() {} },
  });
  const requested: string[] = [];
  const fetch = spyOnFontFetch(async (input) => {
    const url = new URL(String(input));
    requested.push(url.href);
    return new Response(assets.get(url.pathname.slice(1)) ?? null);
  });
  const requirements: ResidentFontRequirement[] = [{ key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false, scripts: ['cjk-jp'] }];
  const urls = (files: string[]) => files.map(file => source.urls[file]).sort();
  try {
    await measurement.prepareFontRequirements(requirements);
    const specs = await measurement.progressiveFonts!();
    const chain = measurement.measurementConfigForRequirements(requirements)?.fontChains['calibri|0|0'];
    expect(registered).toHaveLength(2);
    expect(chain?.map(slot => registered[slot])).toEqual([regular, coreFace]);
    expect(specs).toEqual([{ slot: chain![1], source }]);
    const opening = [source.ref.index, 'skeleton.bin', 'core.bin'];
    expect(requested.sort()).toEqual(urls(opening));
    requested.length = 0;

    const resident = createResident(specs, registered.map((_, id) => id), [],
      { updateFontOutlines() {} }, decodeSynthetic, () => {});
    try {
      resident.scheduleFill();
      await resident.ensure(glyphsByFont({ primitives: [
        { kind: 'glyphRun', fontId: chain![0], glyphs: [{ id: 1 }] },
        { kind: 'glyphRun', fontId: chain![1], glyphs: [{ id: 0 }, { id: 1 }] },
      ] }));
      await resident.whenInstalled();
      await resident.whenFilled();
      expect(requested.sort()).toEqual(urls([...opening, 'one.bin']));
    } finally { resident.dispose(); }
  } finally {
    measurement.clear();
    fetch.mockRestore();
  }
});

test('a tracked paragraph mark in Japanese text with no default face fetches no outline chunk and draws as text', async () => {
  await wasm.preloadLayoutWasm();
  const base = assetBase;
  const slices = { ref, base: base.href, url: async (file: string) => new URL(file, base), decode, timeoutMs: 5_000 };
  const loader = Object.assign(async (): Promise<ArrayBuffer> => {
    throw new Error('the whole face was requested');
  }, { slices });
  const source = createRustMeasureSource({
    engine: { registerFont: wasm.registerMeasureFont, registerSubstituteFont: wasm.registerSubstituteMeasureFont, clearFonts() {} },
    bundled: { resolve: () => undefined, resolveScriptFallback: (script) => script === 'cjk-jp' ? loader : undefined },
    progressive: true,
  });
  const text = 'あいう';
  const requirements: ResidentFontRequirement[] = [{
    key: 'calibri|0|0', family: 'Calibri', bold: false, italic: false, scripts: ['cjk-jp'], characters: [...text],
  }];
  const warn = console.warn;
  console.warn = () => {};
  try { await source.prepareFontRequirements(requirements); } finally { console.warn = warn; }
  const config = source.measurementConfigForRequirements(requirements)!;
  const specs = await source.progressiveFonts!();
  expect(specs).toHaveLength(1);
  const block = (marked: boolean) => ({
    kind: 'paragraph', id: 'japanese', runs: [{ kind: 'text', text, pmStart: 1, pmEnd: 4 }],
    ...(marked ? { attrs: { pPrIns: { revisionId: 1, author: 'Ada', date: '2026-01-01T00:00:00Z' } } } : {}),
  });
  const drawn = async (marked: boolean) => {
    const measure = JSON.parse(wasm.measureParagraphJson(JSON.stringify({ ...config, block: block(marked), maxWidth: 400 })));
    const page = JSON.parse(wasm.buildDisplayListJson(JSON.stringify({
      measured: [{ block: block(marked), measure }],
      fontChains: config.fontChains,
      options: {},
      layout: { pages: [{
        size: { w: 816, h: 1056 }, margins: { top: 96, right: 96, bottom: 96, left: 96 }, number: 1,
        fragments: [{ kind: 'paragraph', blockId: 'japanese', x: 96, y: 96, width: 624, height: measure.totalHeight,
          fromLine: 0, toLine: measure.lines.length }],
      }] },
    }))).pages[0] as { primitives: Array<{ kind: string; text?: string; structuralRevision?: { scope?: string } }> };
    const ids = Array.from({ length: Math.max(...specs.map((spec) => spec.slot)) + 1 }, (_, id) => id);
    const resident = createResident(specs, ids, [], { updateFontOutlines() {} }, decode, () => {});
    hits.clear();
    try {
      await resident.ensure(glyphsByFont(page));
      await resident.whenInstalled();
    } finally { resident.dispose(); }
    return { page, chunks: index.chunks.map((chunk) => chunk.file).filter((file) => hits.has(file)) };
  };
  const plain = await drawn(false);
  const marked = await drawn(true);
  const marks = marked.page.primitives.filter((primitive) => primitive.structuralRevision?.scope === 'pmark');

  expect(marks.filter((primitive) => primitive.kind === 'glyphRun'),
    'the guard: no glyph run for the mark, so its outline is never requested, whatever chunk holds it').toEqual([]);
  expect(marks.filter((primitive) => primitive.kind === 'text' && primitive.text === '¶'),
    'the guard: the mark is still drawn, as a text item').toHaveLength(1);
  expect(glyphsByFont(marked.page)).toEqual(glyphsByFont(plain.page));
  expect(marked.chunks, 'catches a fetch only when the pilcrow lies outside the core').toEqual(plain.chunks);
});
