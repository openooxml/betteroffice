import { afterEach, expect, mock, spyOn, test } from 'bun:test';
import type { SessionTransport } from '../../../../shared/office-session/transport';
import { decodeBrowserPresentationImage, imageDecodeScale } from '../render/browserImage';
import { createCommandSvgDecoder, withCommandSvgDecoding } from './commandSvgDecoding';

const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="8192" height="4096"/>');
const scope = globalThis as Record<string, unknown>;
let restoreImages: (() => void) | undefined;
afterEach(() => { restoreImages?.(); restoreImages = undefined; });

class Bitmap {
  close = mock(() => {});
  constructor(readonly width: number, readonly height: number) {}
}

function fakeImages() {
  const saved = { Image: scope.Image, ImageBitmap: scope.ImageBitmap, OffscreenCanvas: scope.OffscreenCanvas,
    createImageBitmap: scope.createImageBitmap };
  restoreImages = () => { Object.assign(scope, saved); };
  const opens = mock(() => {});
  const bitmaps: Bitmap[] = [];
  Object.assign(scope, {
    Image: class {
      naturalWidth = 8192;
      naturalHeight = 4096;
      onload?: () => void;
      set src(_url: string) { opens(); queueMicrotask(() => this.onload?.()); }
    },
    ImageBitmap: Bitmap,
    OffscreenCanvas: class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return { drawImage() {} }; }
    },
    createImageBitmap: mock(async (source: { width: number; height: number }) => {
      const bitmap = new Bitmap(source.width, source.height);
      bitmaps.push(bitmap);
      return bitmap;
    }),
  });
  return { opens, bitmaps };
}

function bridge() {
  type Request = Parameters<Parameters<typeof createCommandSvgDecoder>[0]>[0];
  const posted: Request[] = [];
  const decoder = createCommandSvgDecoder((request) => { posted.push(request); });
  const send = (request: Request, bitmap: Bitmap) => decoder.receive({ protocol: 1, kind: 'svg-decoded',
    id: request.id, assetId: request.assetId, bitmap, scale: { x: 2, y: 2 } });
  return { posted, decoder, send };
}

test('SVG page decoding uses the in-thread dimensions and scale and rejects the byte cap before Image', async () => {
  const { opens, bitmaps } = fakeImages();
  const { decoder, posted } = bridge();
  const replies: { message: unknown; transfer?: Transferable[] }[] = [];
  let deliver!: (message: unknown) => void;
  const transport: SessionTransport = {
    post(message, transfer) { replies.push({ message, transfer }); decoder.receive(message); },
    listen(listener) { deliver = listener; return () => {}; }, onError: () => () => {}, close() {},
  };
  const stop = withCommandSvgDecoding(transport).listen(() => { throw new Error('Private event leaked'); });
  try {
    const direct = await decodeBrowserPresentationImage(svg, 'invalid SVG') as ImageBitmap;
    const result = decoder.decode('picture', svg, 16_777_216);
    const event = (request: typeof posted[number]) => ({ protocol: 1, kind: 'event', name: 'svg-decode', payload: request });
    deliver(event(posted[0]!));
    const decoded = await result;
    expect(decoded).toBe(bitmaps[1] as unknown as ImageBitmap);
    expect([decoded?.width, decoded?.height]).toEqual([direct.width, direct.height]);
    expect([decoded?.width, decoded?.height]).toEqual([4096, 2048]);
    expect(imageDecodeScale(decoded!)).toEqual(imageDecodeScale(direct));
    expect(imageDecodeScale(decoded!)).toEqual({ x: 2, y: 2 });
    expect(replies[0]?.transfer).toEqual([decoded!]);
    direct.close();
    decoded!.close();

    const overBudget = decoder.decode('over-budget', svg, 1);
    deliver(event(posted[1]!));
    expect(await overBudget).toBeNull();
    const oversized = new Uint8Array(4_194_305);
    oversized.set(svg);
    const refused = decoder.decode('oversized', oversized, 16_777_216);
    expect(await refused).toBeNull();
    expect(posted).toHaveLength(2);
    deliver(event({ ...posted[1]!, bytes: oversized.buffer }));
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(replies[2]?.transfer).toEqual([]);
    expect(opens).toHaveBeenCalledTimes(3);
    for (const bitmap of bitmaps) expect(bitmap.close).toHaveBeenCalledTimes(1);
  } finally { stop(); decoder.dispose(); }
});

test('late SVG replies after timeout, disposal or document replacement close once and drop', async () => {
  fakeImages();
  const old = bridge();
  const replacement = bridge();
  const realTimer = globalThis.setTimeout;
  const timers = spyOn(globalThis, 'setTimeout').mockImplementation(((fn: () => void) => realTimer(fn, 0)) as typeof setTimeout);
  try {
    const timedOut = old.decoder.decode('picture', svg, 16_777_216);
    expect(await timedOut).toBeNull();
    const late = new Bitmap(1, 1);
    old.send(old.posted[0]!, late);
    expect(late.close).toHaveBeenCalledTimes(1);

    const disposed = old.decoder.decode('picture', svg, 16_777_216);
    old.decoder.dispose();
    expect(await disposed).toBeNull();
    const stale = new Bitmap(1, 1);
    const current = new Bitmap(1, 1);
    const next = replacement.decoder.decode('picture', svg, 16_777_216);
    old.send(old.posted[1]!, stale);
    replacement.send(replacement.posted[0]!, current);
    expect(await next).toBe(current as unknown as ImageBitmap);
    (await next)?.close();
    expect(stale.close).toHaveBeenCalledTimes(1);
    expect(current.close).toHaveBeenCalledTimes(1);
  } finally { timers.mockRestore(); old.decoder.dispose(); replacement.decoder.dispose(); }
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
      const request = decoder.decode('picture', svg, 16_777_216);
      deliver({ protocol: 1, kind: 'event', name: 'svg-decode', payload: posted[0]! });
      await decoding;
      if (retire) stop();
      const bitmap = new Bitmap(4096, 2048);
      finish(bitmap);
      await new Promise((resolve) => setTimeout(resolve, 0));
      expect(bitmap.close).toHaveBeenCalledTimes(1);
      expect(post).toHaveBeenCalledTimes(retire ? 0 : 1);
      decoder.dispose();
      expect(await request).toBeNull();
    } finally { stop(); decoder.dispose(); }
  }
});
