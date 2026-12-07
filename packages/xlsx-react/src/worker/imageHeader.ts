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

  let offset = 33;
  while (offset + 12 <= header.byteLength) {
    const next = offset + 12 + header.getUint32(offset);
    if (next > header.byteLength) return null;
    const type = offset + 4;
    if (matchesAscii(header, type, 'IDAT')) {
      return { type: 'image/png', width: header.getUint32(16), height: header.getUint32(20) };
    }
    if (matchesAscii(header, type, 'acTL') || matchesAscii(header, type, 'fcTL')
      || matchesAscii(header, type, 'IHDR') || matchesAscii(header, type, 'IEND')) return null;
    offset = next;
  }
  return null;
}

function readJpeg(header: DataView): ImageHeader | null {
  let image: ImageHeader | null = null;
  let inScan = false;
  let offset = 2;
  while (offset < header.byteLength) {
    if (header.getUint8(offset++) !== 0xff) {
      if (inScan) continue;
      return null;
    }
    while (offset < header.byteLength && header.getUint8(offset) === 0xff) offset++;
    if (offset === header.byteLength) return null;

    const marker = header.getUint8(offset++);
    if ((inScan && marker === 0) || (marker >= 0xd0 && marker <= 0xd7)) continue;
    inScan = marker === 0xda;
    if (marker === 0xd9) return image;
    if (marker === 0 || marker === 0xd8 || (inScan && !image)) return null;
    if (marker === 0x01) continue;
    if (offset + 2 > header.byteLength) return null;

    const length = header.getUint16(offset);
    if (length < 2 || offset + length > header.byteLength) return null;
    if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) {
      if (image || marker > 0xc2 || length < 8) return null;
      const components = header.getUint8(offset + 7);
      if (components === 0 || length !== 8 + 3 * components) return null;
      const height = header.getUint16(offset + 3);
      if (height === 0) return null;
      image = { type: 'image/jpeg', width: header.getUint16(offset + 5), height };
    }
    offset += length;
  }
  return image;
}

export function readImageHeader(bytes: ArrayBuffer): ImageHeader | null {
  if (bytes.byteLength < 2) return null;
  const header = new DataView(bytes);
  let image: ImageHeader | null;
  switch (header.getUint16(0)) {
    case 0x8950: image = readPng(header); break;
    case 0xffd8: image = readJpeg(header); break;
    default: return null;
  }
  return image && image.width > 0 && image.height > 0 ? image : null;
}
