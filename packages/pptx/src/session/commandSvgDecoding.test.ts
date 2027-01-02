import { afterEach, expect, mock, spyOn, test } from 'bun:test';
import type { SessionTransport } from '@betteroffice/shared/office-session/transport';
import { imageDecodeScale } from '../render/browserImage';
import { createCommandSvgDecoder, withCommandSvgDecoding } from './commandSvgDecoding';
import { createPresentationSessionHost } from './host';

const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16"/>');
const size = { width: 600, height: 600, tileScaleX: 0, tileScaleY: 0 };
const scope = globalThis as Record<string, unknown>;
let restoreImages: (() => void) | undefined;
afterEach(() => { restoreImages?.(); restoreImages = undefined; });

class Bitmap {
  close = mock(() => {});
  constructor(readonly width: number, readonly height: number) {}
}

function fakeImages(naturalSize = 16) {
  const saved = { Image: scope.Image, ImageBitmap: scope.ImageBitmap, OffscreenCanvas: scope.OffscreenCanvas,
    createImageBitmap: scope.createImageBitmap };
  restoreImages = () => { Object.assign(scope, saved); };
  const opens = mock(() => {});
  const drawImage = mock((_source: unknown, _x: number, _y: number, _w: number, _h: number) => {});
  const bitmaps: Bitmap[] = [];
  Object.assign(scope, {
    Image: class {
      naturalWidth = naturalSize;
      naturalHeight = naturalSize;
      onload?: () => void;
      set src(_url: string) { opens(); queueMicrotask(() => this.onload?.()); }
    },
    ImageBitmap: Bitmap,
    OffscreenCanvas: class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return { drawImage }; }
    },
    createImageBitmap: mock(async (source: { width: number; height: number }) => {
      const bitmap = new Bitmap(source.width, source.height);
      bitmaps.push(bitmap);
      return bitmap;
    }),
  });
  return { opens, bitmaps, drawImage };
}

function bridge() {
  type Request = Parameters<Parameters<typeof createCommandSvgDecoder>[0]>[0];
  const posted: Request[] = [];
  const decoder = createCommandSvgDecoder((request) => { posted.push(request); });
  const send = (request: Request, bitmap: Bitmap) => decoder.receive({ protocol: 1, kind: 'svg-decoded',
    id: request.id, assetId: request.assetId, bitmap, scale: { x: 2, y: 2 } });
  return { posted, decoder, send };
}

test('SVG page decoding rasterizes at device placement size and exposes liveness to the RPC listener', async () => {
  const { opens, bitmaps, drawImage } = fakeImages();
  const { decoder, posted } = bridge();
  const replies: { message: unknown; transfer?: Transferable[] }[] = [];
  let deliver!: (message: unknown) => void;
  const transport: SessionTransport = {
    post(message, transfer) { replies.push({ message, transfer }); decoder.receive(message); },
    listen(listener) { deliver = listener; return () => {}; }, onError: () => () => {}, close() {},
  };
  const receipt = mock((_message: unknown) => {});
  const stop = withCommandSvgDecoding(transport).listen(receipt);
  try {
    const deadline = Date.now() + 20_000;
    const result = decoder.decode('picture', svg, 33_554_432, size, deadline);
    const event = (request: typeof posted[number]) => ({ protocol: 1, kind: 'event', name: 'svg-decode', payload: request });
    deliver(event(posted[0]!));
    const decoded = await result;
    expect(receipt).toHaveBeenCalledWith(event(posted[0]!));
    expect(decoded).toBe(bitmaps[0] as unknown as ImageBitmap);
    expect([decoded?.width, decoded?.height]).toEqual([600, 600]);
    expect(imageDecodeScale(decoded!)).toEqual({ x: 16 / 600, y: 16 / 600 });
    expect(drawImage).toHaveBeenCalledWith(expect.anything(), 0, 0, 600, 600);
    expect(replies[0]?.transfer).toEqual([decoded!]);
    decoded!.close();

    const clamped = decoder.decode('clamped', svg, 33_554_432, { ...size, width: 8192, height: 4096 }, deadline);
    deliver(event(posted[1]!));
    const large = await clamped;
    expect([large?.width, large?.height]).toEqual([4096, 4096]);
    large?.close();
    const overBudget = decoder.decode('over-budget', svg, 1_048_576, { ...size, width: 8192, height: 8192 }, deadline);
    deliver(event(posted[2]!));
    const budgeted = await overBudget;
    expect([budgeted?.width, budgeted?.height]).toEqual([1024, 1024]);
    budgeted?.close();
    const oversized = new Uint8Array(4_194_305);
    oversized.set(svg);
    const refused = decoder.decode('oversized', oversized, 33_554_432, size, deadline);
    expect(await refused).toBeNull();
    expect(posted).toHaveLength(3);
    deliver(event({ ...posted[2]!, bytes: oversized.buffer }));
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(replies[3]?.transfer).toEqual([]);
    expect(opens).toHaveBeenCalledTimes(3);
    for (const bitmap of bitmaps) expect(bitmap.close).toHaveBeenCalledTimes(1);
  } finally { stop(); decoder.dispose(); }
});

test('SVG decoding clamps cropped picture dimensions independently', async () => {
  const { drawImage } = fakeImages();
  const { decoder, posted } = bridge();
  let deliver!: (message: unknown) => void;
  const stop = withCommandSvgDecoding({
    post(message) { decoder.receive(message); },
    listen(listener) { deliver = listener; return () => {}; }, onError: () => () => {}, close() {},
  }).listen(() => {});
  try {
    const deadline = Date.now() + 20_000;
    for (const [width, height] of [[4_000_000, 400], [8000, 800]] as const) {
      const result = decoder.decode('picture', svg, 33_554_432, { ...size, width, height }, deadline);
      deliver({ protocol: 1, kind: 'event', name: 'svg-decode', payload: posted[posted.length - 1]! });
      (await result)?.close();
    }
    expect(drawImage.mock.calls.map(([, , , width, height]) => [width, height])).toEqual([[4096, 400], [4096, 800]]);
  } finally { stop(); decoder.dispose(); }
});

test('SVGs with zero natural dimensions still draw at the device placement size', async () => {
  const { drawImage } = fakeImages(0);
  const { decoder, posted } = bridge();
  let deliver!: (message: unknown) => void;
  const stop = withCommandSvgDecoding({
    post(message) { decoder.receive(message); },
    listen(listener) { deliver = listener; return () => {}; }, onError: () => () => {}, close() {},
  }).listen(() => {});
  try {
    const deadline = Date.now() + 20_000;
    for (const [width, height, expectedWidth, expectedHeight] of [
      [600, 600, 600, 600],
      [5120, 2880, 4096, 2304],
      [8192, 4096, 4096, 2048],
    ] as const) {
      const result = decoder.decode('unsized', svg, 33_554_432, { ...size, width, height }, deadline);
      deliver({ protocol: 1, kind: 'event', name: 'svg-decode', payload: posted[posted.length - 1]! });
      const bitmap = await result;
      expect([bitmap?.width, bitmap?.height]).toEqual([expectedWidth, expectedHeight]);
      expect(drawImage).toHaveBeenCalledWith(expect.anything(), 0, 0, expectedWidth, expectedHeight);
      bitmap?.close();
    }
  } finally { stop(); decoder.dispose(); }
});

test('late SVG replies after timeout or disposal close once and drop', async () => {
  fakeImages();
  const old = bridge();
  const realTimer = globalThis.setTimeout;
  const timers = spyOn(globalThis, 'setTimeout').mockImplementation(((fn: () => void) => realTimer(fn, 0)) as typeof setTimeout);
  try {
    const deadline = Date.now() + 20_000;
    const timedOut = old.decoder.decode('picture', svg, 33_554_432, size, deadline);
    expect(await timedOut).toBeNull();
    const late = new Bitmap(1, 1);
    old.send(old.posted[0]!, late);
    expect(late.close).toHaveBeenCalledTimes(1);

    const disposed = old.decoder.decode('picture', svg, 33_554_432, size, deadline);
    old.decoder.dispose();
    expect(await disposed).toBeNull();
    const stale = new Bitmap(1, 1);
    old.send(old.posted[1]!, stale);
    expect(stale.close).toHaveBeenCalledTimes(1);
  } finally { timers.mockRestore(); old.decoder.dispose(); }
});

test('a failed session host closes every transferred SVG bitmap still in flight', () => {
  fakeImages();
  const incoming = new Set<(message: unknown) => void>();
  const hostPost = mock((_message: unknown, _transfer?: Transferable[]) => {});
  createPresentationSessionHost({
    post: hostPost,
    listen(listener) { incoming.add(listener); return () => { incoming.delete(listener); }; },
    onError: () => () => {}, close() { incoming.clear(); },
  });
  const send = (message: unknown) => { for (const listener of [...incoming]) listener(message); };
  send({ kind: 'malformed' });
  expect(hostPost).toHaveBeenCalledWith(expect.objectContaining({ kind: 'failure', code: 'message' }), undefined);
  for (const id of [1, 2]) {
    const bitmap = new Bitmap(600, 600);
    send({ protocol: 1, kind: 'svg-decoded', id, assetId: 'picture', bitmap, scale: { x: 1, y: 1 } });
    expect(bitmap.close).toHaveBeenCalledTimes(1);
  }
});

test('the page closes an SVG bitmap that finishes after retirement or fails to transfer', async () => {
  fakeImages();
  for (const retire of [true, false]) {
    let start!: () => void;
    const decoding = new Promise<void>((resolve) => { start = resolve; });
    let finish!: (bitmap: Bitmap) => void;
    scope.createImageBitmap = () => {
      start();
      return new Promise<Bitmap>((resolve) => { finish = resolve; });
    };
    const { decoder, posted } = bridge();
    let deliver!: (message: unknown) => void;
    const post = mock(() => { throw new Error('transfer failed'); });
    const transport: SessionTransport = {
      post, listen(listener) { deliver = listener; return () => {}; }, onError: () => () => {}, close() {},
    };
    const stop = withCommandSvgDecoding(transport).listen(() => {});
    try {
      const request = decoder.decode('picture', svg, 33_554_432, size, Date.now() + 20_000);
      deliver({ protocol: 1, kind: 'event', name: 'svg-decode', payload: posted[0]! });
      await decoding;
      if (retire) stop();
      const bitmap = new Bitmap(600, 600);
      finish(bitmap);
      await new Promise((resolve) => setTimeout(resolve, 0));
      expect(bitmap.close).toHaveBeenCalledTimes(1);
      expect(post).toHaveBeenCalledTimes(retire ? 0 : 1);
      decoder.dispose();
      expect(await request).toBeNull();
    } finally { stop(); decoder.dispose(); }
  }
});
