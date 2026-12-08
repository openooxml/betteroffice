import { isHostMessage } from '../../../../shared/office-session/protocol';
import type { SessionTransport } from '../../../../shared/office-session/transport';
import { decodeSvgImage, imageDecodeScale, MAX_IMAGE_DIMENSION, MAX_SVG_BYTES, setImageDecodeScale } from '../render/browserImage';

const DECODE_TIMEOUT_MS = 5000;

interface SvgDecodeRequest {
  id: number;
  assetId: string;
  bytes: ArrayBuffer;
  pixels: number;
}

interface SvgDecodeReply {
  protocol: 1;
  kind: 'svg-decoded';
  id: number;
  assetId: string;
  bitmap: ImageBitmap | null;
  scale?: ReturnType<typeof imageDecodeScale>;
}

function bitmapFits(width: number, height: number, pixels: number): boolean {
  return width > 0 && height > 0 && width <= MAX_IMAGE_DIMENSION && height <= MAX_IMAGE_DIMENSION && width * height <= pixels;
}

/** @internal */
export function createCommandSvgDecoder(send: (request: SvgDecodeRequest) => void) {
  let nextId = 0;
  const lifetime = new AbortController();
  const pending = new Map<number, { assetId: string; pixels: number; finish(bitmap: ImageBitmap | null): void }>();
  return {
    signal: lifetime.signal,
    decode(assetId: string, bytes: Uint8Array, pixels: number): Promise<ImageBitmap | null> {
      if (lifetime.signal.aborted || bytes.byteLength > MAX_SVG_BYTES || pixels <= 0) return Promise.resolve(null);
      return new Promise((resolve) => {
        const id = ++nextId;
        const finish = (bitmap: ImageBitmap | null) => {
          pending.delete(id);
          clearTimeout(timer);
          resolve(bitmap);
        };
        const timer = setTimeout(() => finish(null), DECODE_TIMEOUT_MS);
        pending.set(id, { assetId, pixels, finish });
        try { send({ id, assetId, bytes: bytes.slice().buffer, pixels }); }
        catch { finish(null); }
      });
    },
    receive(message: unknown): boolean {
      if (!message || typeof message !== 'object' || !('kind' in message) || message.kind !== 'svg-decoded') return false;
      const { id, assetId, bitmap, scale } = message as SvgDecodeReply;
      const request = pending.get(id);
      const image = typeof ImageBitmap === 'function' && bitmap instanceof ImageBitmap ? bitmap : null;
      if (!request || assetId !== request.assetId) {
        image?.close();
      } else if (image && scale && Number.isFinite(scale.x) && scale.x > 0 && Number.isFinite(scale.y) && scale.y > 0 &&
        bitmapFits(image.width, image.height, request.pixels)) {
        setImageDecodeScale(image, scale);
        request.finish(image);
      } else {
        image?.close();
        request.finish(null);
      }
      return true;
    },
    dispose(): void {
      lifetime.abort();
      for (const { finish } of pending.values()) finish(null);
    },
  };
}

async function replyWithBitmap(transport: SessionTransport, request: SvgDecodeRequest, signal: AbortSignal): Promise<void> {
  const { id, assetId, bytes, pixels } = request;
  let bitmap: ImageBitmap | null = null;
  let scale: SvgDecodeReply['scale'];
  try {
    if (typeof Image === 'function' && typeof createImageBitmap === 'function') {
      const source = await decodeSvgImage(new Uint8Array(bytes), signal);
      const width = 'naturalWidth' in source ? source.naturalWidth : source.width;
      const height = 'naturalHeight' in source ? source.naturalHeight : source.height;
      if (bitmapFits(width, height, pixels) && !signal.aborted) {
        scale = imageDecodeScale(source);
        bitmap = await createImageBitmap(source, { resizeWidth: width, resizeHeight: height });
        if (!bitmapFits(bitmap.width, bitmap.height, pixels)) {
          bitmap.close();
          bitmap = null;
        }
      }
    }
  } catch {}
  try {
    if (signal.aborted) return;
    const reply: SvgDecodeReply = { protocol: 1, kind: 'svg-decoded', id, assetId, bitmap, scale };
    transport.post(reply, bitmap ? [bitmap] : []);
    bitmap = null;
  } catch {} finally { bitmap?.close(); }
}

/** @internal */
export function withCommandSvgDecoding(transport: SessionTransport): SessionTransport {
  return {
    ...transport,
    listen(listener) {
      const pending = new Set<AbortController>();
      const stop = transport.listen((message) => {
        if (!isHostMessage(message) || message.kind !== 'event' || message.name !== 'svg-decode') {
          listener(message);
          return;
        }
        const request = message.payload as SvgDecodeRequest | null;
        if (!(request?.bytes instanceof ArrayBuffer) || !Number.isSafeInteger(request.id) ||
          typeof request.assetId !== 'string' || !Number.isSafeInteger(request.pixels) || request.pixels <= 0) return;
        const controller = new AbortController();
        pending.add(controller);
        const timer = setTimeout(() => controller.abort(), DECODE_TIMEOUT_MS);
        void replyWithBitmap(transport, request, controller.signal).finally(() => {
          pending.delete(controller);
          clearTimeout(timer);
        });
      });
      return () => {
        stop();
        for (const controller of pending) controller.abort();
        pending.clear();
      };
    },
  };
}
