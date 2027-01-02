import { clipboardPictureFiles, MAX_PICTURE_BYTES, pictureFileType } from '../../../../shared/clipboard-picture';
import { readImageHeader } from '../../../../shared/clipboard-picture/imageHeader';
import { MAX_CLIPBOARD_BYTES } from '../clipboard';

/** A picture as the workbook stores it. */
export interface SheetPicture {
  contentType: 'image/png' | 'image/jpeg';
  bytes: Uint8Array;
  /** Its width on the sheet; without one it takes its own size. */
  width?: number;
}

/** What the browser can draw; the workbook gets anything but PNG and JPEG as a PNG. */
export const SHEET_PICTURE_ACCEPT = 'image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml';

/** The most points of one picture a workbook takes. */
const MAX_PICTURE_POINTS = 16_777_216;

/** The file is no picture the browser can draw. */
export class SheetPictureRefusal extends Error {
  override name = 'SheetPictureRefusal';
  readonly messageKey = 'commands.reasons.imageUnsupported';
}

/** Whether a photo lies turned or mirrored in its file, to be set upright when it is shown (EXIF orientation 2 to 8). */
export function liesTurned(bytes: ArrayBuffer): boolean {
  const jpeg = new DataView(bytes);
  try {
    for (let at = 2; jpeg.getUint8(at) === 0xff && jpeg.getUint8(at + 1) !== 0xda; at += 2 + jpeg.getUint16(at + 2)) {
      while (jpeg.getUint8(at + 1) === 0xff) at++;
      if (jpeg.getUint8(at + 1) !== 0xe1 || jpeg.getUint32(at + 4) !== 0x45786966 || jpeg.getUint16(at + 8) !== 0) continue;
      const exif = new DataView(bytes, at + 10, jpeg.getUint16(at + 2) - 8);
      const little = exif.getUint16(0) === 0x4949;
      const directory = exif.getUint32(4, little);
      for (let entry = 0; entry < exif.getUint16(directory, little); entry++) {
        const field = directory + 2 + entry * 12;
        if (exif.getUint16(field, little) !== 0x0112) continue;
        const orientation = exif.getUint16(field + 8, little);
        return orientation > 1 && orientation <= 8;
      }
    }
  } catch { /* Broken off: it says nothing of a turn. */ }
  return false;
}

/** The picture drawn anew, upright and no larger than a workbook takes. */
async function drawn(file: Blob, type: SheetPicture['contentType']) {
  const url = URL.createObjectURL(file);
  try {
    const image = new Image();
    image.src = url;
    await image.decode();
    const { naturalWidth: width, naturalHeight: height } = image;
    if (!width || !height) throw new Error('The picture has no size');
    const canvas = document.createElement('canvas');
    let scale = Math.min(1, Math.sqrt(MAX_PICTURE_POINTS / (width * height)));
    while (true) {
      canvas.width = Math.max(1, Math.floor(width * scale));
      canvas.height = Math.max(1, Math.floor(height * scale));
      const context = canvas.getContext('2d')!;
      context.imageSmoothingQuality = 'high';
      context.drawImage(image, 0, 0, canvas.width, canvas.height);
      const picture = await new Promise<Blob | null>((resolve) => { canvas.toBlob(resolve, type, 0.92); });
      if (!picture) throw new Error('Nothing was drawn');
      if (picture.size <= MAX_PICTURE_BYTES) return { bytes: await picture.arrayBuffer(), width: canvas.width, height: canvas.height };
      scale *= 0.95 * Math.sqrt(MAX_PICTURE_BYTES / picture.size);
    }
  } finally { URL.revokeObjectURL(url); }
}

/**
 * Reads a picked or pasted file. A PNG or JPEG the workbook takes as it is keeps its bytes; one that is too large or lies
 * turned, and any other picture, is drawn anew. On the sheet it is no larger than `room`. Refuses what cannot be drawn.
 */
export async function readSheetPicture(file: File, room = { width: Infinity, height: Infinity }): Promise<SheetPicture> {
  const bytes = await file.arrayBuffer().catch(() => { throw new SheetPictureRefusal(); });
  const header = readImageHeader(bytes);
  // By its bytes, never by its name: a see-through picture called .jpg stays see-through.
  const jpeg = bytes.byteLength > 1 && new DataView(bytes).getUint16(0) === 0xffd8;
  const contentType = jpeg ? 'image/jpeg' : 'image/png';
  const placed = ({ bytes, width, height }: { bytes: ArrayBuffer; width: number; height: number }): SheetPicture => {
    const scale = Math.min(room.width / width, room.height / height);
    return { contentType, bytes: new Uint8Array(bytes), ...scale < 1 && { width: Math.max(width * scale, 1, width / height) } };
  };
  if (header && bytes.byteLength <= MAX_PICTURE_BYTES && header.width * header.height <= MAX_PICTURE_POINTS &&
    !(jpeg && liesTurned(bytes))) return placed({ ...header, bytes });
  if (!header && !pictureFileType(file)) throw new SheetPictureRefusal();
  try { return placed(await drawn(file, contentType)); } catch { throw new SheetPictureRefusal(); }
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
  if (!type || !encoded || encoded.length > MAX_CLIPBOARD_BYTES) return null;
  return new File([Uint8Array.from(atob(encoded.replace(/\s/g, '')), (byte) => byte.charCodeAt(0))], 'image', { type });
}
