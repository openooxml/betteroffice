import { FontOptionsError } from '@betteroffice/fonts/options';
import type { FontDecoder } from './office-session/fontDecoder';

const MAX_APP_FACE_BYTES = 64 * 1024 * 1024;

export function isWoff2(data: ArrayBuffer | Uint8Array): boolean {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  return bytes[0] === 0x77 && bytes[1] === 0x4f && bytes[2] === 0x46 && bytes[3] === 0x32;
}

export async function decodeWoff2AppFace<T extends ArrayBuffer | Uint8Array>(
  family: string, data: T, decode: FontDecoder,
): Promise<T | ArrayBuffer> {
  if (data.byteLength > MAX_APP_FACE_BYTES || !isWoff2(data)) return data;
  try {
    return (await decode(data, { codec: 'woff2' })).font;
  } catch (error) {
    throw new FontOptionsError('InvalidFontOptions',
      `fonts: "${family}" could not be decoded as WOFF2: ${error instanceof Error ? error.message : String(error)}`);
  }
}
