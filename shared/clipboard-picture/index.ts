import { readImageHeader } from './imageHeader';

export const MAX_PICTURE_BYTES = 8 * 1024 * 1024;
export const MAX_PICTURE_PIXELS = 16_777_216;
export const MAX_CLIPBOARD_PICTURES = 8;

const imageTypes: Readonly<Record<string, string>> = Object.freeze({
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif',
  bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp', svg: 'image/svg+xml',
});
export const PICTURE_FILE_ACCEPT = Object.values(imageTypes).join(',');

export type ClipboardPicture = {
  bytes: ArrayBuffer;
  type: 'image/png' | 'image/jpeg';
  name: string;
};
export type PictureRefusal = 'too-large' | 'unsupported' | 'too-many';

export function pictureFileType(file: Pick<File, 'name' | 'type'>): string | undefined {
  const type = file.type === 'image/jpg' ? 'image/jpeg'
    : file.type || imageTypes[file.name.split('.').pop()?.toLowerCase() ?? ''];
  return Object.values(imageTypes).includes(type) ? type : undefined;
}

// Safari's Copy Image pairs the source URL with a file named image.png.
export function isWebImageAddress(text: string): boolean {
  if (/^data:image\//i.test(text)) return !/\s/.test(text);
  if (!/^https?:\S+$/i.test(text)) return false;
  let url: URL;
  try { url = new URL(text); } catch { return false; }
  return /\.(png|jpe?g|gif|webp|bmp|tiff?|svg|avif)$/i.test(url.pathname);
}

function matchedFileName(line: string, names: Set<string>): string | null {
  if (names.has(line)) return line;
  let path: string;
  if (/^(?:\/|[a-z]:[\\/]|\\\\)/i.test(line)) {
    path = line;
  } else {
    if (/\s/.test(line)) return null;
    let url: URL;
    try { url = new URL(line); } catch { return null; }
    if (!['http:', 'https:', 'file:'].includes(url.protocol)) return null;
    path = url.pathname;
  }
  let name = path.slice(Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1);
  if (names.has(name)) return name;
  try { name = decodeURIComponent(name); } catch { return null; }
  return names.has(name) ? name : null;
}

export function clipboardPictureFiles<T extends { type: string; name?: string }>(
  data: { files: ArrayLike<T>; getData(type: string): string } | null,
): T[] {
  if (!data) return [];
  const files = Array.from(data.files);
  let pictures = files.filter(({ type }) => type === 'image/png' || type === 'image/jpeg' || type === 'image/jpg');
  if (!pictures.length) return [];

  const text = data.getData('text/plain').trim();
  if (text && !isWebImageAddress(text)) {
    const names = new Set(files.map(file => file.name).filter(name => name !== undefined));
    if (!names.size) return [];
    const matched = new Set<string>();
    for (const raw of text.split(/[\r\n]/)) {
      const line = raw.trim();
      if (!line) continue;
      const name = matchedFileName(line, names);
      if (name === null) return [];
      matched.add(name);
    }
    pictures = pictures.filter((file) => file.name !== undefined && matched.has(file.name));
  }
  const html = data.getData('text/html').trim();
  if (html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    if (doc.querySelector('table') || !doc.querySelector('img')) return [];
    doc.querySelectorAll('style, script, template').forEach((node) => node.remove());
    if (doc.body.textContent?.trim()) return [];
  }
  return pictures;
}

export async function readClipboardPictures(files: readonly File[]): Promise<{
  pictures: ClipboardPicture[];
  refused: PictureRefusal[];
}> {
  const pictures: ClipboardPicture[] = [];
  const refused: PictureRefusal[] = [];
  for (const file of files.slice(0, MAX_CLIPBOARD_PICTURES)) {
    if (file.size > MAX_PICTURE_BYTES) {
      refused.push('too-large');
      continue;
    }
    let bytes: ArrayBuffer;
    try {
      bytes = await file.arrayBuffer();
    } catch {
      refused.push('unsupported');
      continue;
    }
    const header = readImageHeader(bytes);
    if (!header || (header.type !== 'image/png' && header.type !== 'image/jpeg')) {
      refused.push('unsupported');
    } else if (header.width * header.height > MAX_PICTURE_PIXELS) {
      refused.push('too-large');
    } else {
      pictures.push({ bytes, type: header.type, name: file.name });
    }
  }
  if (files.length > MAX_CLIPBOARD_PICTURES) refused.push('too-many');
  return { pictures, refused };
}
