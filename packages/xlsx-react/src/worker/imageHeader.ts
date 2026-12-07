interface ImageHeader {
  type: string;
  width: number;
  height: number;
}

function matchesAscii(header: DataView, offset: number, tag: string): boolean {
  for (let index = 0; index < tag.length; index++) {
    if (header.getUint8(offset + index) !== tag.charCodeAt(index)) return false;
  }
  return true;
}

function readPng(header: DataView): ImageHeader | null {
  if (header.byteLength < 33 || header.getUint32(0) !== 0x89504e47 || header.getUint32(4) !== 0x0d0a1a0a
    || header.getUint32(8) !== 13 || !matchesAscii(header, 12, 'IHDR')) return null;
  return { type: 'image/png', width: header.getUint32(16), height: header.getUint32(20) };
}

function readJpeg(header: DataView): ImageHeader | null {
  let offset = 2;
  while (offset < header.byteLength) {
    if (header.getUint8(offset++) !== 0xff) return null;
    while (offset < header.byteLength && header.getUint8(offset) === 0xff) offset++;
    if (offset === header.byteLength) return null;

    const marker = header.getUint8(offset++);
    if (marker === 0 || marker === 0xd9 || marker === 0xda) return null;
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) continue;
    if (offset + 2 > header.byteLength) return null;

    const length = header.getUint16(offset);
    if (length < 2 || offset + length > header.byteLength) return null;
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      if (length < 8) return null;
      const components = header.getUint8(offset + 7);
      if (components === 0 || length !== 8 + 3 * components) return null;
      return { type: 'image/jpeg', width: header.getUint16(offset + 5), height: header.getUint16(offset + 3) };
    }
    offset += length;
  }
  return null;
}

function readGif(header: DataView): ImageHeader | null {
  if (header.byteLength < 13 || (!matchesAscii(header, 0, 'GIF87a') && !matchesAscii(header, 0, 'GIF89a'))) {
    return null;
  }
  return { type: 'image/gif', width: header.getUint16(6, true), height: header.getUint16(8, true) };
}

function readBmp(header: DataView): ImageHeader | null {
  if (header.byteLength < 18) return null;
  const dibSize = header.getUint32(14, true);
  if (14 + dibSize > header.byteLength) return null;
  if (dibSize === 12) {
    return { type: 'image/bmp', width: header.getUint16(18, true), height: header.getUint16(20, true) };
  }
  if (dibSize >= 40) {
    return { type: 'image/bmp', width: header.getInt32(18, true), height: Math.abs(header.getInt32(22, true)) };
  }
  return null;
}

function readUint24LE(header: DataView, offset: number): number {
  return header.getUint16(offset, true) + header.getUint8(offset + 2) * 0x10000;
}

function readWebp(header: DataView): ImageHeader | null {
  if (header.byteLength < 20 || !matchesAscii(header, 0, 'RIFF') || !matchesAscii(header, 8, 'WEBP')) return null;
  const chunkBytes = Math.min(header.byteLength - 20, header.getUint32(4, true) - 12, header.getUint32(16, true));

  if (matchesAscii(header, 12, 'VP8 ')) {
    if (chunkBytes < 10 || (header.getUint8(20) & 1) !== 0
      || header.getUint8(23) !== 0x9d || header.getUint16(24) !== 0x012a) return null;
    const width = header.getUint16(26, true) & 0x3fff;
    const height = header.getUint16(28, true) & 0x3fff;
    return { type: 'image/webp', width, height };
  }
  if (matchesAscii(header, 12, 'VP8L')) {
    if (chunkBytes < 5 || header.getUint8(20) !== 0x2f) return null;
    const dimensions = header.getUint32(21, true);
    return { type: 'image/webp', width: (dimensions & 0x3fff) + 1, height: ((dimensions >>> 14) & 0x3fff) + 1 };
  }
  if (matchesAscii(header, 12, 'VP8X')) {
    if (chunkBytes < 10) return null;
    return { type: 'image/webp', width: readUint24LE(header, 24) + 1, height: readUint24LE(header, 27) + 1 };
  }
  return null;
}

export function readImageHeader(bytes: ArrayBuffer): ImageHeader | null {
  const header = new DataView(bytes);
  if (header.byteLength < 2) return null;
  let image: ImageHeader | null;
  switch (header.getUint16(0)) {
    case 0x8950: image = readPng(header); break;
    case 0xffd8: image = readJpeg(header); break;
    case 0x4749: image = readGif(header); break;
    case 0x424d: image = readBmp(header); break;
    case 0x5249: image = readWebp(header); break;
    default: return null;
  }
  return image && image.width > 0 && image.height > 0 ? image : null;
}
