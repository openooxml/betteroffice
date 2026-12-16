import { isHostMessage } from '@betteroffice/shared/office-session/protocol';
import type { SessionTransport } from '@betteroffice/shared/office-session/transport';
import {
  decodeSvgImage, MAX_IMAGE_DIMENSION, MAX_SVG_BYTES, rasterizeAndCloseBitmap, rasterizeImage, setImageDecodeScale,
} from '../render/browserImage';

const DECODE_TIMEOUT_MS = 5000;

/** @internal */
export interface SvgDecodeSize {
  width: number;
  height: number;
  tileScaleX: number;
  tileScaleY: number;
}

interface SvgDecodeRequest {
  id: number;
  assetId: string;
  bytes: ArrayBuffer;
  pixels: number;
  size: SvgDecodeSize;
  expiresAt: number;
}

interface SvgDecodeReply {
  protocol: 1;
  kind: 'svg-decoded';
  id: number;
  assetId: string;
  bitmap: ImageBitmap | null;
  scale?: { x: number; y: number };
}

function bitmapFits(width: number, height: number, pixels: number): boolean {
  return width > 0 && height > 0 && width <= MAX_IMAGE_DIMENSION && height <= MAX_IMAGE_DIMENSION && width * height <= pixels;
}

/** @internal */
export function createCommandSvgDecoder(send: (request: SvgDecodeRequest) => void) {
  let nextId = 0;
  const lifetime = new AbortController();
  const pending = new Map<number, { assetId: string; pixels: number; expiresAt: number; finish(bitmap: ImageBitmap | null): void }>();
  function decode(assetId: string, bytes: Uint8Array, pixels: number, size: SvgDecodeSize, deadline: number): Promise<ImageBitmap | null> {
    const now = Date.now();
    const expiresAt = Math.min(now + DECODE_TIMEOUT_MS, deadline);
    if (lifetime.signal.aborted || bytes.byteLength > MAX_SVG_BYTES || pixels <= 0 || expiresAt <= now) return Promise.resolve(null);
    return new Promise((resolve) => {
      const id = ++nextId;
      const finish = (bitmap: ImageBitmap | null) => {
        pending.delete(id);
        clearTimeout(timer);
        resolve(bitmap);
      };
      const timer = setTimeout(() => finish(null), expiresAt - now);
      pending.set(id, { assetId, pixels, expiresAt, finish });
      try { send({ id, assetId, bytes: bytes.slice().buffer, pixels, size, expiresAt }); }
      catch { finish(null); }
    });
  }
  return {
    signal: lifetime.signal,
    decode,
    async decodeCanvas(...args: Parameters<typeof decode>) {
      const bitmap = await decode(...args);
      if (!bitmap) return null;
      if (lifetime.signal.aborted) {
        bitmap.close();
        return null;
      }
      return rasterizeAndCloseBitmap(bitmap) ?? null;
    },
    receive(message: unknown): boolean {
      if (!message || typeof message !== 'object' || !('kind' in message) || message.kind !== 'svg-decoded') return false;
      const { id, assetId, bitmap, scale } = message as SvgDecodeReply;
      const request = pending.get(id);
      const image = typeof ImageBitmap === 'function' && bitmap instanceof ImageBitmap ? bitmap : null;
      if (!request || assetId !== request.assetId) {
        image?.close();
      } else if (image && scale && Number.isFinite(scale.x) && scale.x >= 0 && Number.isFinite(scale.y) && scale.y >= 0 &&
        Date.now() < request.expiresAt && bitmapFits(image.width, image.height, request.pixels)) {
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
  const { id, assetId, bytes, pixels, size } = request;
  let bitmap: ImageBitmap | null = null;
  let scale: SvgDecodeReply['scale'];
  try {
    if (typeof Image === 'function' && typeof createImageBitmap === 'function') {
      const image = await decodeSvgImage(new Uint8Array(bytes), signal);
      const naturalWidth = image.naturalWidth;
      const naturalHeight = image.naturalHeight;
      const sized = naturalWidth > 0 && naturalHeight > 0;
      const targetWidth = Math.max(size.width, sized ? naturalWidth * size.tileScaleX : 0);
      const targetHeight = Math.max(size.height, sized ? naturalHeight * size.tileScaleY : 0);
      const factor = sized ? 1 : Math.min(1, MAX_IMAGE_DIMENSION / Math.max(targetWidth, targetHeight));
      let width = Math.max(1, Math.ceil(sized ? Math.min(targetWidth, MAX_IMAGE_DIMENSION) : targetWidth * factor));
      let height = Math.max(1, Math.ceil(sized ? Math.min(targetHeight, MAX_IMAGE_DIMENSION) : targetHeight * factor));
      if (width * height > pixels) {
        const budgetScale = Math.min(Math.sqrt(pixels / (width * height)), pixels / Math.max(width, height));
        width = Math.max(1, Math.floor(width * budgetScale));
        height = Math.max(1, Math.floor(height * budgetScale));
      }
      if (bitmapFits(width, height, pixels) && !signal.aborted) {
        const source = rasterizeImage(image, width, height);
        if (source) {
          bitmap = await createImageBitmap(source);
          if (bitmap.width === width && bitmap.height === height) {
            scale = sized ? { x: naturalWidth / width, y: naturalHeight / height } : { x: 0, y: 0 };
          } else {
            bitmap.close();
            bitmap = null;
          }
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
      let retired = false;
      const pending = new Map<AbortController, ReturnType<typeof setTimeout>>();
      const stop = transport.listen((message) => {
        if (retired) return;
        listener(message);
        if (retired || !isHostMessage(message) || message.kind !== 'event' || message.name !== 'svg-decode') return;
        const request = message.payload as SvgDecodeRequest | null;
        if (!(request?.bytes instanceof ArrayBuffer) || !Number.isSafeInteger(request.id) ||
          typeof request.assetId !== 'string' || !Number.isSafeInteger(request.pixels) || request.pixels <= 0 ||
          !Number.isFinite(request.expiresAt)) return;
        const size = request.size;
        const timeout = Math.min(request.expiresAt - Date.now(), DECODE_TIMEOUT_MS);
        if (!size || ![size.width, size.height, size.tileScaleX, size.tileScaleY].every((value) => Number.isFinite(value) && value >= 0) ||
          timeout <= 0) return;
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), timeout);
        pending.set(controller, timer);
        void replyWithBitmap(transport, request, controller.signal).finally(() => {
          pending.delete(controller);
          clearTimeout(timer);
        });
      });
      return () => {
        retired = true;
        for (const [controller, timer] of pending) {
          clearTimeout(timer);
          controller.abort();
        }
        pending.clear();
        stop();
      };
    },
  };
}
