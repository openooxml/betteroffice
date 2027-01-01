/** A box or a photo whose sides differ by less, as a ratio, neither stands nor lies. */
const SQUARE = 0.02;
const QUARTER_TURN = Symbol.for('betteroffice.quarterTurn');

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

interface Crop {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
}

/** A photo whose camera tag asks for a quarter turn: the EXIF orientation, 5 to 8, and the stored size. */
interface QuarterTurn {
  orientation: number;
  width: number;
  height: number;
}

export interface StoredPicture {
  blob: Blob;
  quarterTurn?: QuarterTurn;
}

interface Orientation {
  value: number;
  /** Where the value starts. */
  at: number;
  little: boolean;
}

function readOrientation(data: DataView, start: number, end: number): Orientation | undefined {
  if (start + 14 > end) return;
  const little = data.getUint16(start) === 0x4949;
  if ((!little && data.getUint16(start) !== 0x4d4d) || data.getUint16(start + 2, little) !== 42) return;
  const directory = start + data.getUint32(start + 4, little);
  if (directory + 2 > end) return;
  for (let index = data.getUint16(directory, little), entry = directory + 2; index > 0; index -= 1, entry += 12) {
    if (entry + 12 > end) return;
    if (data.getUint16(entry, little) !== 0x0112) continue;
    if (data.getUint16(entry + 2, little) !== 3 || data.getUint32(entry + 4, little) !== 1) return;
    return { value: data.getUint16(entry + 8, little), at: entry + 8, little };
  }
  return;
}

function storedJpeg(bytes: Uint8Array<ArrayBuffer>, data: DataView, type: string): StoredPicture | undefined {
  const turned: Orientation[] = [];
  let size: { width: number; height: number } | undefined;
  for (let offset = 2; offset + 4 <= bytes.length;) {
    if (bytes[offset++] !== 0xff) break;
    while (bytes[offset] === 0xff) offset += 1;
    const marker = bytes[offset++]!;
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) continue;
    if (marker === 0xd9 || marker === 0xda || offset + 2 > bytes.length) break;
    const length = data.getUint16(offset);
    const end = offset + length;
    if (length < 2 || end > bytes.length) break;
    if (marker === 0xe1 && length >= 8 && data.getUint32(offset + 2) === 0x45786966 && data.getUint16(offset + 6) === 0) {
      const orientation = readOrientation(data, offset + 8, end);
      if (orientation) turned.push(orientation);
    } else if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker) && length >= 7) {
      size ??= { height: data.getUint16(offset + 3), width: data.getUint16(offset + 5) };
    }
    offset = end;
  }
  const tags = turned.filter(({ value }) => value >= 2 && value <= 8);
  if (!tags.length) return;
  const parts: BlobPart[] = [];
  let from = 0;
  for (const { at, little } of tags) {
    parts.push(bytes.subarray(from, at), new Uint8Array(little ? [1, 0] : [0, 1]));
    from = at + 2;
  }
  parts.push(bytes.subarray(from));
  const orientation = turned[0]!.value;
  const quarter = orientation >= 5 && orientation <= 8 && size && size.width > 0 && size.height > 0;
  return { blob: new Blob(parts, { type }), quarterTurn: quarter ? { orientation, ...size! } : undefined };
}

function storedPng(bytes: Uint8Array<ArrayBuffer>, data: DataView, type: string): StoredPicture | undefined {
  for (let offset = 8; offset + 12 <= bytes.length;) {
    const end = offset + 12 + data.getUint32(offset);
    const chunk = data.getUint32(offset + 4);
    if (end > bytes.length || chunk === 0x49454e44) return;
    if (chunk === 0x65584966) {
      const value = readOrientation(data, offset + 8, end - 4)?.value ?? 1;
      if (value < 2 || value > 8) return;
      return { blob: new Blob([bytes.subarray(0, offset), bytes.subarray(end)], { type }) };
    }
    offset = end;
  }
  return;
}

/**
 * A picture of a file whose camera tag would make a browser turn it, without that tag: Office paints the pixels as they
 * are stored. Undefined for every other picture; `bytes` stay as they are.
 */
export function storedPicture(bytes: Uint8Array<ArrayBuffer>, type = ''): StoredPicture | undefined {
  if (bytes.length < 16) return;
  const data = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (data.getUint16(0) === 0xffd8) return storedJpeg(bytes, data, type);
  return data.getUint32(0) === 0x89504e47 ? storedPng(bytes, data, type) : undefined;
}

/** How much of a picture is read for its camera tag, which stands at the start of a photo. */
export const TAG_BYTES = 192 * 1024;

/** A picture of a file without what would make a browser turn it; only one that has it is read whole. */
export async function storedBlob(blob: Blob): Promise<StoredPicture> {
  if (!storedPicture(new Uint8Array(await blob.slice(0, TAG_BYTES).arrayBuffer()))) return { blob };
  return storedPicture(new Uint8Array(await blob.arrayBuffer()), blob.type) ?? { blob };
}

/** Notes the quarter turn on what was decoded, for the painter; a symbol, as painter and decoder ship apart. */
export function keepQuarterTurn<T extends CanvasImageSource>(source: T, quarterTurn: QuarterTurn | undefined): T {
  if (quarterTurn) Object.defineProperty(source, QUARTER_TURN, { value: quarterTurn, configurable: true });
  return source;
}

export function quarterTurnOf(source: CanvasImageSource): QuarterTurn | undefined {
  return (source as { [QUARTER_TURN]?: QuarterTurn })[QUARTER_TURN];
}

/**
 * Draws a picture's stored pixels into its box. Office turns them by the box alone. The one exception is a photo stored
 * a quarter turn off in a box that stands where the stored photo lies, or the other way round: that box was measured on
 * the upright photo. The box's own rotation and flip apply on top of either.
 */
export function drawStored(
  ctx: CanvasRenderingContext2D,
  quarterTurn: QuarterTurn | undefined,
  box: Box,
  crop: Crop | undefined,
  draw: (box: Box, crop: Crop | undefined) => void,
): void {
  const upright = quarterTurn && uprightPhoto(quarterTurn, box, crop);
  if (!upright) return draw(box, crop);
  ctx.save();
  ctx.transform(...upright.matrix);
  draw(upright.box, crop && upright.crop);
  ctx.restore();
}

/** @internal */
export function uprightPhoto({ orientation, width, height }: QuarterTurn, { x, y, w, h }: Box, crop: Crop = {}) {
  const { left = 0, top = 0, right = 0, bottom = 0 } = crop;
  const shape = Math.log((w / (1 - left - right)) / (h / (1 - top - bottom)));
  const stored = Math.log(width / height);
  const crossed = (shape > SQUARE && stored < -SQUARE) || (shape < -SQUARE && stored > SQUARE);
  if (!crossed || !Number.isFinite(shape)) return;
  const [centerX, centerY] = [x + w / 2, y + h / 2];
  const b = orientation === 5 || orientation === 6 ? 1 : -1;
  const c = orientation === 5 || orientation === 8 ? 1 : -1;
  const matrix: [number, number, number, number, number, number] = [0, b, c, 0, centerX - c * centerY, centerY - b * centerX];
  return {
    matrix,
    box: { x: centerX - h / 2, y: centerY - w / 2, w: h, h: w },
    crop: {
      left: b > 0 ? top : bottom, right: b > 0 ? bottom : top,
      top: c > 0 ? left : right, bottom: c > 0 ? right : left,
    },
  };
}
