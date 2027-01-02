import type { ChartResizeEdges } from './charts';

export interface XlsxPictureDraft {
  contentType: 'image/png' | 'image/jpeg';
  bytes: Uint8Array;
  width?: number;
  height?: number;
  altText?: string;
}

export interface PictureInfo {
  id: string;
  altText: string | null;
  anchorRange: string | null;
  /** Whether `movePicture` can move it. */
  editable: boolean;
}

/** `instanceof` is false for the bytes of another frame, their name is not. */
export const isPictureBytes = (value: unknown): value is Uint8Array =>
  Object.prototype.toString.call(value) === '[object Uint8Array]';

/** What both sides of a session read of a draft, with bytes of its own. */
export function ownPictureDraft({ contentType, bytes, width, height, altText }: XlsxPictureDraft): XlsxPictureDraft {
  return {
    contentType, bytes: isPictureBytes(bytes) ? new Uint8Array(bytes) : bytes, ...(width == null ? {} : { width }),
    ...(height == null ? {} : { height }), ...(altText == null ? {} : { altText }),
  };
}

/** The four edges and nothing else the caller's object holds; an edge left out stays put. */
export function ownEdges({ left = 0, top = 0, right = 0, bottom = 0 }: ChartResizeEdges): ChartResizeEdges {
  return { left, top, right, bottom };
}

export const replayPictureId = Symbol('pictureId');

export function newPictureId(): string {
  const bytes = globalThis.crypto.getRandomValues(new Uint8Array(16));
  return Array.from(bytes, byte => byte.toString(16).padStart(2, '0')).join('');
}
