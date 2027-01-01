import { describe, expect, test } from 'bun:test';
import { drawStored, keepQuarterTurn, quarterTurnOf, storedBlob, storedPicture, TAG_BYTES, uprightPhoto } from './cameraTag';

const quarters = new Uint8Array(await Bun.file(`${import.meta.dir}/../crates/ooxml-raster/tests/fixtures/quarters.jpg`).arrayBuffer());
const TAG = 30;

function photo(orientation: number): Uint8Array<ArrayBuffer> {
  const bytes = quarters.slice();
  bytes[TAG] = orientation;
  return bytes;
}

function png(...chunks: [string, number[]][]): Uint8Array<ArrayBuffer> {
  const bytes = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  for (const [type, data] of [['IHDR', Array(13).fill(0)], ...chunks, ['IDAT', [1, 2]], ['IEND', []]] as [string, number[]][]) {
    bytes.push(0, 0, 0, data.length, ...[...type].map((char) => char.charCodeAt(0)), ...data, 0, 0, 0, 0);
  }
  return new Uint8Array(bytes);
}

const exif = (orientation: number) => [0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0];

describe('storedPicture', () => {
  test.each([2, 3, 4, 5, 6, 7, 8])('takes camera tag %d out of a photo and nothing else', async (orientation) => {
    const bytes = photo(orientation);
    const stored = storedPicture(bytes, 'image/jpeg')!;
    expect(stored.blob.type).toBe('image/jpeg');
    expect(new Uint8Array(await stored.blob.arrayBuffer())).toEqual(photo(1));
    expect(bytes[TAG]).toBe(orientation);
    expect(stored.quarterTurn).toEqual(orientation < 5 ? undefined : { orientation, width: 240, height: 120 });
  });

  test('leaves every picture without a turn to the browser', () => {
    for (const bytes of [photo(0), photo(1), photo(9), png(), png(['eXIf', exif(1)]), new Uint8Array(), new Uint8Array(64)]) {
      expect(storedPicture(bytes)).toBeUndefined();
    }
  });

  test('takes the turn out of a PNG', async () => {
    const stored = storedPicture(png(['gAMA', [0, 0, 1, 1]], ['eXIf', exif(6)]), 'image/png')!;
    expect(new Uint8Array(await stored.blob.arrayBuffer())).toEqual(png(['gAMA', [0, 0, 1, 1]]));
    expect(stored.quarterTurn).toBeUndefined();
  });

  test('takes a tag out that stands behind the size of the photo', async () => {
    const segment = quarters.subarray(2, 38);
    const at = quarters.findIndex((byte, index) => byte === 0xff && quarters[index + 1] === 0xda);
    const late = new Uint8Array([...quarters.subarray(0, 2), ...quarters.subarray(38, at), ...segment, ...quarters.subarray(at)]);
    const plain = late.slice();
    late[at - segment.length + TAG - 2] = 6;
    const stored = storedPicture(late)!;
    expect(new Uint8Array(await stored.blob.arrayBuffer())).toEqual(plain);
    expect(stored.quarterTurn).toEqual({ orientation: 6, width: 240, height: 120 });
  });

  test('reads only a turned picture whole', async () => {
    const whole: number[] = [];
    const blob = (orientation: number) => {
      const file = new Blob([photo(orientation), new Uint8Array(2 * TAG_BYTES)], { type: 'image/jpeg' });
      const read = file.arrayBuffer.bind(file);
      return Object.assign(file, { arrayBuffer: () => { whole.push(orientation); return read(); } });
    };
    const plain = blob(1);
    expect((await storedBlob(plain)).blob).toBe(plain);
    const turned = await storedBlob(blob(6));
    expect(turned.quarterTurn).toEqual({ orientation: 6, width: 240, height: 120 });
    expect([turned.blob.size, turned.blob.type]).toEqual([plain.size, 'image/jpeg']);
    expect(whole).toEqual([6]);
  });

  test('reads a cut photo to its end', async () => {
    for (let end = 0; end < 400; end += 1) {
      const stored = storedPicture(photo(6).slice(0, end));
      if (stored) expect(new Uint8Array(await stored.blob.arrayBuffer())).toEqual(photo(1).slice(0, end));
    }
  });
});

describe('uprightPhoto', () => {
  const turn = (orientation: number, width = 240, height = 120) => ({ orientation, width, height });
  const standing = { x: 10, y: 20, w: 60, h: 120 };

  test.each([
    [60, 120, true], [60, 70, true], [60, 300, true], [60, 60.5, false], [60, 60, false],
    [120, 60, false], [70, 60, false], [0, 0, false], [0, 60, false],
  ])('a box of %d by %d', (w, h, upright) => {
    expect(Boolean(uprightPhoto(turn(6), { ...standing, w, h }))).toBe(upright);
    expect(Boolean(uprightPhoto(turn(8, 120, 240), { ...standing, w: h, h: w }))).toBe(upright);
  });

  test('a nearly square photo and a cropped one', () => {
    expect(uprightPhoto(turn(6, 101, 100), standing)).toBeUndefined();
    expect(uprightPhoto(turn(6), { ...standing, w: 30 }, { left: 0.25, right: 0.25 })).toBeDefined();
    expect(uprightPhoto(turn(6), { ...standing, h: 108 }, { left: 0.25, right: 0.25 })).toBeUndefined();
  });

  test.each([
    [5, [10, 20], { left: 0.2, top: 0.1, right: 0.4, bottom: 0.3 }],
    [6, [46, 20], { left: 0.2, top: 0.3, right: 0.4, bottom: 0.1 }],
    [7, [46, 68], { left: 0.4, top: 0.3, right: 0.2, bottom: 0.1 }],
    [8, [10, 68], { left: 0.4, top: 0.1, right: 0.2, bottom: 0.3 }],
  ] as const)('puts the stored corner of camera tag %d in its place', (orientation, corner, crop) => {
    const upright = uprightPhoto(turn(orientation), { x: 10, y: 20, w: 36, h: 48 }, { left: 0.1, top: 0.2, right: 0.3, bottom: 0.4 })!;
    const [a, b, c, d, e, f] = upright.matrix;
    const { x, y, w, h } = upright.box;
    expect([w, h]).toEqual([48, 36]);
    expect(a * x + c * y + e).toBeCloseTo(corner[0]);
    expect(b * x + d * y + f).toBeCloseTo(corner[1]);
    expect(upright.crop).toEqual(crop);
  });

  test('turns the canvas for the photo and puts it back', () => {
    const calls: unknown[] = [];
    const ctx = { save: () => calls.push('save'), transform: (...matrix: number[]) => calls.push(matrix), restore: () => calls.push('restore') };
    const plain = { width: 240, height: 120 } as ImageBitmap;
    for (const source of [plain, keepQuarterTurn({ ...plain }, turn(6))]) {
      drawStored(ctx as unknown as CanvasRenderingContext2D, quarterTurnOf(source), standing, undefined, (box, crop) => calls.push([box, crop]));
    }
    expect(calls).toEqual([
      [standing, undefined],
      'save', [0, 1, -1, 0, 120, 40], [{ x: -20, y: 50, w: 120, h: 60 }, undefined], 'restore',
    ]);
  });
});
