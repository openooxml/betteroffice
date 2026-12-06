import type { PptxFontFace } from '../types';

const typedArrayTag = Object.getOwnPropertyDescriptor(
  Object.getPrototypeOf(Uint8Array.prototype), Symbol.toStringTag
)!.get!;

const bufferByteLength = [globalThis.ArrayBuffer, globalThis.SharedArrayBuffer]
  .filter((ctor) => typeof ctor === 'function')
  .map((ctor) => Object.getOwnPropertyDescriptor(ctor.prototype, 'byteLength')!.get!);

function isByteBuffer(value: unknown): value is ArrayBufferLike {
  return bufferByteLength.some((byteLength) => {
    try { byteLength.call(value); return true; } catch { return false; }
  });
}

export function fontFaceBytes(face: PptxFontFace): Uint8Array {
  const bytes = (face as { bytes?: unknown } | null | undefined)?.bytes;
  if (ArrayBuffer.isView(bytes)) {
    const tag = typedArrayTag.call(bytes);
    if (tag === 'Uint8Array' && bytes instanceof Uint8Array) return bytes;
    if (tag === 'Uint8Array' || tag === 'Int8Array' || tag === 'Uint8ClampedArray') {
      return new Uint8Array(bytes as unknown as ArrayLike<number>);
    }
  } else if (isByteBuffer(bytes)) {
    return new Uint8Array(bytes);
  }
  const family = typeof face?.family === 'string' && face.family ? face.family : 'unnamed';
  throw new TypeError(`font face ${JSON.stringify(family)} has no \`bytes\`: pass a Uint8Array of the decoded font file`);
}
