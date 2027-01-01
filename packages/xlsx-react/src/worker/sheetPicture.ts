import { clipboardPictureFiles, MAX_PICTURE_BYTES, pictureFileType } from '../../../../shared/clipboard-picture';
import { readImageHeader } from '../../../../shared/clipboard-picture/imageHeader';

/** A picture as the workbook stores it. */
export interface SheetPicture {
  contentType: 'image/png' | 'image/jpeg';
  bytes: Uint8Array;
}

/** What the browser can draw; the workbook gets anything but PNG and JPEG as a PNG. */
export const SHEET_PICTURE_ACCEPT = 'image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml';

/** The most points of one picture a workbook takes. */
const MAX_PICTURE_POINTS = 16_777_216;

export class SheetPictureRefusal extends Error {
  override name = 'SheetPictureRefusal';
  constructor(readonly reason: 'too-large' | 'unsupported') { super(`Picture refused: ${reason}`); }
  get messageKey() { return this.reason === 'too-large' ? 'commands.reasons.imageTooLarge' as const : 'commands.reasons.imageUnsupported' as const; }
}

async function drawn(file: Blob): Promise<Blob> {
  const url = URL.createObjectURL(file);
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const canvas = document.createElement('canvas');
    if (image.naturalWidth * image.naturalHeight > MAX_PICTURE_POINTS) throw new Error('Too many points');
    canvas.width = image.naturalWidth;
    canvas.height = image.naturalHeight;
    canvas.getContext('2d')!.drawImage(image, 0, 0);
    const png = await new Promise<Blob | null>((resolve) => { canvas.toBlob(resolve, 'image/png'); });
    if (!png) throw new Error('Nothing was drawn');
    return png;
  } finally { URL.revokeObjectURL(url); }
}

/** Reads a picked or pasted file; refuses with a reason what is no picture or too large for a workbook. */
export async function readSheetPicture(file: File): Promise<SheetPicture> {
  const within = (blob: Blob) => {
    if (!blob.size) throw new SheetPictureRefusal('unsupported');
    if (blob.size > MAX_PICTURE_BYTES) throw new SheetPictureRefusal('too-large');
    return blob.arrayBuffer();
  };
  const bytes = await within(file);
  const header = readImageHeader(bytes);
  if (header && header.width * header.height > MAX_PICTURE_POINTS) throw new SheetPictureRefusal('unsupported');
  if (header) return { contentType: header.type as SheetPicture['contentType'], bytes: new Uint8Array(bytes) };
  if (!pictureFileType(file)) throw new SheetPictureRefusal('unsupported');
  let png: Blob;
  try { png = await drawn(file); } catch { throw new SheetPictureRefusal('unsupported'); }
  return { contentType: 'image/png', bytes: new Uint8Array(await within(png)) };
}

const DATA_IMAGE = /^data:(image\/(?:png|jpeg|gif|webp));base64,([a-z0-9+/=\s]+)$/i;

/** The one picture a paste holds, as a file or as nothing but an image in its HTML; copied cells hold none. */
export function pastedPicture(data: DataTransfer | null): File | null {
  if (!data) return null;
  if (data.files?.length) return clipboardPictureFiles(data)[0] ?? null;
  if (data.getData('text/plain').trim()) return null;
  const html = data.getData('text/html');
  if (!html) return null;
  const { body } = new DOMParser().parseFromString(html, 'text/html');
  const images = body.querySelectorAll('img');
  if (images.length !== 1 || body.textContent?.trim()) return null;
  const [, type, encoded] = DATA_IMAGE.exec(images[0]!.getAttribute('src') ?? '') ?? [];
  if (!type || !encoded || encoded.length > MAX_PICTURE_BYTES * 1.4) return null;
  return new File([Uint8Array.from(atob(encoded.replace(/\s/g, '')), (byte) => byte.charCodeAt(0))], 'image', { type });
}
