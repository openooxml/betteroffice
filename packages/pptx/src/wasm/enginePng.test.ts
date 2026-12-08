import { afterEach, describe, expect, mock, spyOn, test } from 'bun:test';
import type { ImagePrimitive, SlideDisplayList } from '../types';
import { engineKind, renderPng } from './enginePng';
import { createCommandSvgDecoder } from '../session/commandSvgDecoding';

const picture = {
  kind: 'image', objectId: 1, shapeId: 'shape:1', name: 'Logo', x: 10, y: 10, w: 100, h: 50, assetId: 'media:logo',
} as unknown as ImagePrimitive;

const list = { contractVersion: 1, width: 320, height: 180, background: { kind: 'solid', color: '#ffffff' }, primitives: [picture] } as SlideDisplayList;
const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10"/></svg>');

let restore: (() => void) | undefined;
afterEach(() => { restore?.(); restore = undefined; });

function workerScope() {
  const calls = { encoded: 0, decoded: 0, drawn: [] as CanvasImageSource[], failEncode: false };
  class Canvas {
    getContext() {
      return new Proxy({}, { get: (_, key) => key === 'drawImage'
        ? (source: CanvasImageSource) => calls.drawn.push(source) : () => undefined });
    }
    convertToBlob() {
      calls.encoded++;
      return calls.failEncode ? Promise.reject(new Error('encoding failed')) : Promise.resolve(new Blob(['png']));
    }
  }
  const scope = globalThis as Record<string, unknown>;
  const saved = { OffscreenCanvas: scope.OffscreenCanvas, Image: scope.Image, createImageBitmap: scope.createImageBitmap };
  Object.assign(scope, {
    OffscreenCanvas: Canvas, Image: undefined,
    createImageBitmap: () => { calls.decoded++; return Promise.reject(new Error('no decoder in this test')); },
  });
  restore = () => { Object.assign(scope, saved); };
  return calls;
}

function engineWithPictures(count: number) {
  const primitives = Array.from({ length: count }, (_, index) => ({ ...picture, assetId: `${index}` }));
  return { displayList: () => ({ ...list, primitives }), media: () => svg, fonts: () => [], doc: null, renderer: null };
}

describe.skipIf(engineKind === 'native')('canvas renderPng pictures', () => {
  test('simultaneous PNG exports keep SVG replies matched to the request and asset', async () => {
    const calls = workerScope();
    class Bitmap {
      width = 10;
      height = 10;
      close = mock(() => {});
    }
    const prior = globalThis.ImageBitmap;
    globalThis.ImageBitmap = Bitmap as unknown as typeof ImageBitmap;
    type Request = Parameters<Parameters<typeof createCommandSvgDecoder>[0]>[0];
    const pending: Request[] = [];
    const decoder = createCommandSvgDecoder((request) => { pending.push(request); });
    const reply = (request: Request, bitmap: Bitmap) => decoder.receive({ protocol: 1, kind: 'svg-decoded',
      id: request.id, assetId: request.assetId, bitmap, scale: { x: 1, y: 1 } });
    try {
      const engine = { ...engineWithPictures(1), decodeSvg: decoder.decode };
      const first = renderPng(engine, { slide: 0 }, {});
      const second = renderPng(engine, { slide: 0 }, {});
      const wrong = new Bitmap();
      const a = new Bitmap();
      const b = new Bitmap();
      reply({ ...pending[0]!, assetId: 'other-picture' }, wrong);
      reply(pending[1]!, b);
      await second;
      expect(calls.drawn).toEqual([b]);
      reply(pending[0]!, a);
      await first;
      expect(calls.drawn).toEqual([b, a]);
      for (const bitmap of [wrong, a, b]) expect(bitmap.close).toHaveBeenCalledTimes(1);
    } finally { decoder.dispose(); globalThis.ImageBitmap = prior; }
  });

  test('a direct PNG export without Image rejects an SVG picture', async () => {
    const calls = workerScope();
    await expect(renderPng(engineWithPictures(1), { slide: 0 }, {})).rejects.toMatchObject({
      name: 'PngExportError', code: 'canvas-unavailable', message: expect.stringContaining('@betteroffice/pptx-native'),
    });
    expect(calls.encoded).toBe(0);
    expect(calls.decoded).toBe(0);
    expect(calls.drawn).toEqual([]);
  });

  test('worker PNG caps transferred bitmap count and total pixels per export', async () => {
    const calls = workerScope();
    const bitmap = (width: number, height: number) => ({ width, height, close: mock(() => {}) });
    const small = Array.from({ length: 32 }, () => bitmap(1, 1));
    const decodeSvg = mock(async (id: string, _bytes: Uint8Array, pixels: number) =>
      (Number(id) % 2 === 0 || !pixels ? null : small[Math.floor(Number(id) / 2)]) as unknown as ImageBitmap | null);
    await renderPng({ ...engineWithPictures(66), decodeSvg }, { slide: 0 }, {});
    expect(decodeSvg.mock.calls.map(([id]) => id)).toEqual(Array.from({ length: 64 }, (_, index) => `${index}`));
    expect(calls.drawn).toEqual(small);
    for (const image of small) expect(image.close).toHaveBeenCalledTimes(1);

    calls.drawn.length = 0;
    const halves = [bitmap(4096, 4096), bitmap(4096, 4096)];
    const large = mock(async (id: string, _bytes: Uint8Array, _pixels: number) => halves[Number(id)] as unknown as ImageBitmap);
    await renderPng({ ...engineWithPictures(3), decodeSvg: large }, { slide: 0 }, {});
    expect(large.mock.calls.map(([, , pixels]) => pixels)).toEqual([33_554_432, 16_777_216]);
    expect(calls.drawn).toEqual(halves);
    for (const image of halves) expect(image.close).toHaveBeenCalledTimes(1);
  });

  test('worker PNG sizes a 45%-per-edge crop for the full source at scale two', async () => {
    workerScope();
    const cropped = { ...picture, w: 400, h: 400, crop: { left: 0.45, top: 0.45, right: 0.45, bottom: 0.45 } };
    const decodeSvg = mock(async (_id: string, _bytes: Uint8Array, _pixels: number, _size: { width: number; height: number }) => null);
    await renderPng({ ...engineWithPictures(1), displayList: () => ({ ...list, primitives: [cropped] }), decodeSvg },
      { slide: 0 }, { scale: 2 });
    const size = decodeSvg.mock.calls[0]?.[3];
    expect(size?.width).toBeCloseTo(8000);
    expect(size?.height).toBeCloseTo(8000);
  });

  test('timed-out SVG requests share one 20-second picture deadline', async () => {
    const calls = workerScope();
    let now = Date.now();
    const clock = spyOn(Date, 'now').mockImplementation(() => now);
    const realTimer = setTimeout;
    const timer = spyOn(globalThis, 'setTimeout').mockImplementation(((fn: () => void, ms: number) =>
      realTimer(() => { now += ms; fn(); }, 0)) as typeof setTimeout);
    const send = mock(() => {});
    const decoder = createCommandSvgDecoder(send);
    const started = now;
    try {
      await renderPng({ ...engineWithPictures(13), decodeSvg: decoder.decode }, { slide: 0 }, {});
      expect(send).toHaveBeenCalledTimes(4);
      expect(now - started).toBe(20_000);
      expect(calls.drawn).toEqual([]);
      expect(calls.encoded).toBe(1);
    } finally { decoder.dispose(); timer.mockRestore(); clock.mockRestore(); }
  });

  test('a stalled worker raster decode leaves the remaining pictures blank and closes its late bitmap', async () => {
    const calls = workerScope();
    const png = Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10);
    const media = mock(() => png);
    const bitmap = { width: 1, height: 1, close: mock(() => {}) };
    let finish!: (bitmap: unknown) => void;
    const stall = new Promise((resolve) => { finish = resolve; });
    Object.assign(globalThis, { createImageBitmap: () => stall });
    const realTimer = setTimeout;
    let now = Date.now();
    const clock = spyOn(Date, 'now').mockImplementation(() => now);
    const timer = spyOn(globalThis, 'setTimeout').mockImplementation(((fn: () => void, ms: number) =>
      realTimer(() => { now += ms; fn(); }, 0)) as typeof setTimeout);
    try {
      await renderPng({ ...engineWithPictures(2), media, decodeSvg: async () => null }, { slide: 0 }, {});
      expect(media).toHaveBeenCalledTimes(1);
      expect(calls.encoded).toBe(1);
      expect(calls.drawn).toEqual([]);
      finish(bitmap);
      await new Promise((resolve) => realTimer(resolve, 0));
      expect(bitmap.close).toHaveBeenCalledTimes(1);
    } finally { finish(bitmap); timer.mockRestore(); clock.mockRestore(); }
  });

  test('worker PNG closes decoded bitmaps on encoding failure', async () => {
    const calls = workerScope();
    calls.failEncode = true;
    const bitmap = { width: 10, height: 10, close: mock(() => {}) };
    const engine = { ...engineWithPictures(1), decodeSvg: async () => bitmap as unknown as ImageBitmap };
    await expect(renderPng(engine, { slide: 0 }, {})).rejects.toThrow('encoding failed');
    expect(calls.drawn).toEqual([bitmap]);
    expect(bitmap.close).toHaveBeenCalledTimes(1);
  });

  test('worker PNG closes an owned bitmap when the document is retired during another decode', async () => {
    const calls = workerScope();
    const controller = new AbortController();
    const bitmap = { width: 10, height: 10, close: mock(() => {}) };
    let start!: () => void;
    const second = new Promise<void>((resolve) => { start = resolve; });
    let finish!: (image: null) => void;
    const waiting = new Promise<null>((resolve) => { finish = resolve; });
    const engine = { ...engineWithPictures(2), decodeSvg: async (id: string) => {
      if (id === '0') return bitmap as unknown as ImageBitmap;
      start();
      return waiting;
    } };
    const rendered = renderPng(engine, { slide: 0 }, { signal: controller.signal });
    try {
      await second;
      controller.abort();
      expect(bitmap.close).toHaveBeenCalledTimes(1);
    } finally { finish(null); }
    await expect(rendered).rejects.toMatchObject({ name: 'AbortError' });
    expect(bitmap.close).toHaveBeenCalledTimes(1);
    expect(calls.encoded).toBe(0);
  });
});
