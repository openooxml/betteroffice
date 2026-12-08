import { deflateSync, inflateSync } from 'node:zlib';
import { isLargeImageWidth } from './large-images-scope.mjs';

const SIGNATURE = Buffer.from('89504e470d0a1a0a', 'hex');
const KEPT = new Set(['IHDR', 'PLTE', 'tRNS', 'IDAT', 'IEND']);
const CHANNELS = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
const DEPTHS = { 0: [1, 2, 4, 8, 16], 2: [8, 16], 3: [1, 2, 4, 8], 4: [8, 16], 6: [8, 16] };
const ADAM7 = [[0, 0, 8, 8], [4, 0, 8, 8], [0, 4, 4, 8], [2, 0, 4, 4], [0, 2, 2, 4], [1, 0, 2, 2], [0, 1, 1, 2]];
const MAX_RASTER_BYTES = 256 * 1024 * 1024;
const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, value) => {
  for (let bit = 0; bit < 8; bit++) value = (value >>> 1) ^ (value & 1 ? 0xedb88320 : 0);
  return value;
});

function crc(bytes) {
  let value = -1;
  for (let index = 0; index < bytes.length; index++)
    value = (value >>> 8) ^ CRC_TABLE[(value ^ bytes[index]) & 255];
  return ~value >>> 0;
}

function invalid() {
  throw new Error('Invalid PNG structure or pixel data');
}

function chunk(type, data) {
  const result = Buffer.allocUnsafe(data.length + 12);
  result.writeUInt32BE(data.length);
  result.write(type, 4, 4, 'ascii');
  data.copy(result, 8);
  result.writeUInt32BE(crc(result.subarray(4, -4)), result.length - 4);
  return result;
}

function readChunks(bytes) {
  if (!bytes.subarray(0, 8).equals(SIGNATURE)) throw new Error('Expected a PNG signature');
  const chunks = new Map();
  const compressed = [];
  let offset = 8;
  while (offset + 12 <= bytes.length) {
    const length = bytes.readUInt32BE(offset);
    const type = bytes.toString('latin1', offset + 4, offset + 8);
    const end = offset + 8 + length;
    if (end + 4 > bytes.length || !/^[A-Za-z]{4}$/.test(type) ||
        (offset === 8 && type !== 'IHDR') || crc(bytes.subarray(offset + 4, end)) !== bytes.readUInt32BE(end)) invalid();
    const data = bytes.subarray(offset + 8, end);
    offset = end + 4;
    if (!KEPT.has(type)) continue;
    if (type === 'IDAT') {
      compressed.push(data);
    } else {
      if (chunks.has(type) || (compressed.length && type !== 'IEND')) invalid();
      chunks.set(type, data);
    }
    if (type === 'IEND') break;
  }
  if (offset !== bytes.length || chunks.get('IHDR')?.length !== 13 ||
      chunks.get('IEND')?.length !== 0 || !compressed.length) invalid();
  return { chunks, compressed: Buffer.concat(compressed) };
}

function paeth(left, above, diagonal) {
  const estimate = left + above - diagonal;
  const a = Math.abs(estimate - left);
  const b = Math.abs(estimate - above);
  const c = Math.abs(estimate - diagonal);
  if (a <= b && a <= c) return left;
  return b <= c ? above : diagonal;
}

function unfilter(row, previous, filter, pixelBytes) {
  for (let index = 0; index < row.length; index++) {
    const left = index >= pixelBytes ? row[index - pixelBytes] : 0;
    const above = previous[index];
    const diagonal = index >= pixelBytes ? previous[index - pixelBytes] : 0;
    switch (filter) {
      case 1: row[index] += left; break;
      case 2: row[index] += above; break;
      case 3: row[index] += (left + above) >>> 1; break;
      case 4: row[index] += paeth(left, above, diagonal); break;
    }
  }
}

function readSample(row, column, depth) {
  const bit = column * depth;
  return (row[Math.floor(bit / 8)] >>> (8 - depth - (bit & 7))) & ((1 << depth) - 1);
}

function copyPixel(from, x, to, targetX, bits) {
  if (bits >= 8) {
    const bytes = bits / 8;
    from.copy(to, targetX * bytes, x * bytes, (x + 1) * bytes);
    return;
  }
  const targetBit = targetX * bits;
  to[Math.floor(targetBit / 8)] |= readSample(from, x, bits) << (8 - bits - (targetBit & 7));
}

export function sanitizePng(bytes, maxWidth) {
  if (!isLargeImageWidth(maxWidth)) throw new Error('Invalid PNG width cap');
  const { chunks, compressed } = readChunks(bytes);
  const header = Buffer.from(chunks.get('IHDR'));
  const width = header.readUInt32BE(0);
  const height = header.readUInt32BE(4);
  const [depth, color, compression, filtering, interlace] = header.subarray(8);
  const palette = chunks.get('PLTE');
  const transparency = chunks.get('tRNS');
  if (!width || !height || width > 0x7fffffff || height > 0x7fffffff ||
      !DEPTHS[color]?.includes(depth) || compression !== 0 || filtering !== 0 || interlace > 1 ||
      (palette && (palette.length < 3 || palette.length > 768 || palette.length % 3 || color === 0 || color === 4)) ||
      (color === 3 && (!palette || palette.length / 3 > 2 ** depth))) invalid();
  if (transparency) {
    const valid = color === 3
      ? transparency.length >= 1 && transparency.length <= palette.length / 3
      : (color === 0 && transparency.length === 2) || (color === 2 && transparency.length === 6);
    if (!valid) invalid();
  }
  const bits = depth * CHANNELS[color];
  const rowBytes = (pixels) => Math.ceil(pixels * bits / 8);
  const passes = (interlace ? ADAM7 : [[0, 0, 1, 1]]).filter(([x, y]) => x < width && y < height)
    .map(([x, y, dx, dy]) => {
      const pixels = Math.ceil((width - x) / dx);
      return { x, y, dx, dy, pixels, rows: Math.ceil((height - y) / dy), bytes: rowBytes(pixels) };
    });
  const size = passes.reduce((total, { rows, bytes }) => total + rows * (bytes + 1), 0);
  if (size > MAX_RASTER_BYTES) invalid();
  let raw;
  try {
    raw = inflateSync(compressed, { maxOutputLength: size });
  } catch {
    invalid();
  }
  if (raw.length !== size) invalid();

  const resize = maxWidth !== null && maxWidth < width;
  const targetWidth = resize ? maxWidth : width;
  const targetHeight = resize ? Math.max(1, Math.round(height * targetWidth / width)) : height;
  const stride = rowBytes(targetWidth) + 1;
  const packed = bits < 8;
  const paletteSize = color === 3 ? palette.length / 3 : 0;
  const decode = resize || packed || color === 3;
  const pixelBytes = Math.ceil(bits / 8);
  const raster = resize ? Buffer.alloc(stride * targetHeight) : packed ? Buffer.alloc(size) : raw;
  let offset = 0;
  for (const { x, y, dx, dy, pixels, rows, bytes } of passes) {
    let previous = decode ? Buffer.alloc(bytes) : null;
    for (let index = 0; index < rows; index++) {
      const start = offset;
      const filter = raw[start];
      if (filter > 4) invalid();
      offset += bytes + 1;
      if (previous === null) continue;
      const row = raw.subarray(start + 1, offset);
      unfilter(row, previous, filter, pixelBytes);
      previous = row;
      if (paletteSize) {
        for (let column = 0; column < pixels; column++)
          if (readSample(row, column, depth) >= paletteSize) invalid();
      }
      if (!resize) {
        raster[start] = 0;
        if (packed) {
          const target = raster.subarray(start + 1, offset);
          for (let column = 0; column < pixels; column++) copyPixel(row, column, target, column, bits);
        }
        continue;
      }
      const sourceY = y + index * dy;
      const targetY = Math.ceil(sourceY * targetHeight / height);
      if (targetY >= targetHeight || Math.floor(targetY * height / targetHeight) !== sourceY) continue;
      const target = raster.subarray(targetY * stride + 1, (targetY + 1) * stride);
      for (let column = 0; column < targetWidth; column++) {
        const sourceX = Math.floor(column * width / targetWidth);
        if (sourceX >= x && (sourceX - x) % dx === 0) copyPixel(row, (sourceX - x) / dx, target, column, bits);
      }
    }
  }
  if (resize) {
    header.writeUInt32BE(targetWidth, 0);
    header.writeUInt32BE(targetHeight, 4);
    header[12] = 0;
  }
  const colors = ['PLTE', 'tRNS'].filter((type) => chunks.has(type)).map((type) => chunk(type, chunks.get(type)));
  return Buffer.concat([SIGNATURE, chunk('IHDR', header), ...colors,
    chunk('IDAT', deflateSync(raster, { level: 3 })), chunk('IEND', chunks.get('IEND'))]);
}
