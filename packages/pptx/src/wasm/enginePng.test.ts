import { afterEach, describe, expect, mock, test } from 'bun:test';
import type { SlideDisplayList, SlidePrimitive } from '../types';
import { engineKind, renderPng } from './enginePng';
import { createCommandSvgDecoder } from '../session/commandSvgDecoding';

const picture = {
  kind: 'image', objectId: 1, shapeId: 'shape:1', name: 'Logo', x: 10, y: 10, w: 100, h: 50, assetId: 'media:logo',
} as unknown as SlidePrimitive;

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

  test('an SVG with no decoder leaves its picture blank and the PNG still encodes', async () => {
    const calls = workerScope();
    await renderPng(engineWithPictures(1), { slide: 0 }, {});
    expect(calls.encoded).toBe(1);
    expect(calls.decoded).toBe(0);
    expect(calls.drawn).toEqual([]);
  });

  test('worker PNG caps transferred bitmap count and total pixels per export', async () => {
    const calls = workerScope();
    const bitmap = (width: number, height: number) => ({ width, height, close: mock(() => {}) });
    const small = Array.from({ length: 16 }, () => bitmap(1, 1));
    const decodeSvg = mock(async (id: string, _bytes: Uint8Array, pixels: number) =>
      (id === '0' && pixels === 16_777_216 ? null : small[Number(id) - 1]) as unknown as ImageBitmap | null);
    await renderPng({ ...engineWithPictures(18), decodeSvg }, { slide: 0 }, {});
    expect(decodeSvg.mock.calls.map(([id]) => id)).toEqual(Array.from({ length: 17 }, (_, index) => `${index}`));
    expect(calls.drawn).toEqual(small);
    for (const image of small) expect(image.close).toHaveBeenCalledTimes(1);

    calls.drawn.length = 0;
    const halves = [bitmap(4096, 2048), bitmap(4096, 2048)];
    const large = mock(async (id: string, _bytes: Uint8Array, _pixels: number) => halves[Number(id)] as unknown as ImageBitmap);
    await renderPng({ ...engineWithPictures(3), decodeSvg: large }, { slide: 0 }, {});
    expect(large.mock.calls.map(([, , pixels]) => pixels)).toEqual([16_777_216, 8_388_608]);
    expect(calls.drawn).toEqual(halves);
    for (const image of halves) expect(image.close).toHaveBeenCalledTimes(1);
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
