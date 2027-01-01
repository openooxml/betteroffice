import { afterEach, beforeEach, expect, spyOn, test } from 'bun:test';
import { MAX_PICTURE_BYTES } from '../../../../shared/clipboard-picture';
import { MAX_CLIPBOARD_BYTES } from '../clipboard';
import { liesTurned, pastedPicture, readSheetPicture, SheetPictureRefusal } from './sheetPicture';

const POINTS = 16_777_216;

/** The head of a JPEG of this size; with an orientation, as a camera writes it. */
function photo(width: number, height: number, orientation?: number, { little = true, before = [] as number[], length = 0 } = {}) {
  const exif = new Uint8Array(36);
  exif.set([0xff, 0xe1, 0, 34, 0x45, 0x78, 0x69, 0x66, 0, 0, ...little ? [0x49, 0x49] : [0x4d, 0x4d]]);
  const view = new DataView(exif.buffer, 10);
  view.setUint16(2, 42, little);
  view.setUint32(4, 8, little);
  view.setUint16(8, 1, little);
  view.setUint16(10, 0x0112, little);
  view.setUint16(12, 3, little);
  view.setUint32(14, 1, little);
  view.setUint16(18, orientation ?? 1, little);
  const frame = [0xff, 0xc0, 0, 11, 8, height >> 8, height & 255, width >> 8, width & 255, 1, 1, 0x11, 0];
  const scan = [0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0];
  return new Uint8Array([0xff, 0xd8, ...before, ...orientation === undefined ? [] : exif, ...frame, ...scan, ...new Uint8Array(length), 0xff, 0xd9]);
}

function png(width: number, height: number) {
  const bytes = new Uint8Array(45);
  bytes.set([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]);
  const view = new DataView(bytes.buffer);
  view.setUint32(16, width);
  view.setUint32(20, height);
  bytes.set([73, 68, 65, 84], 37);
  return bytes;
}

const globals = ['Image', 'document', 'DOMParser'] as const;
const before = globals.map((name) => Object.getOwnPropertyDescriptor(globalThis, name));
const drawings: [type: string, width: number, height: number][] = [];
/** What the browser shows of the file, and how many bytes a drawing of it takes. */
let shown: { width: number; height: number } | null;
let weigh: (width: number, height: number) => number;
let unreadable = false;

beforeEach(() => {
  drawings.length = 0;
  shown = { width: 60, height: 120 };
  weigh = () => 10;
  unreadable = false;
  class Shown {
    src = '';
    naturalWidth = shown?.width ?? 0;
    naturalHeight = shown?.height ?? 0;
    decode() { return shown ? Promise.resolve() : Promise.reject(new Error('No picture')); }
  }
  const document = { createElement: () => ({
    width: 0, height: 0, getContext: () => ({ drawImage() {} }),
    toBlob(done: (blob: Blob) => void, type: string) {
      drawings.push([type, this.width, this.height]);
      const blob = new Blob([new Uint8Array(weigh(this.width, this.height))], { type });
      if (unreadable) Object.defineProperty(blob, 'arrayBuffer', { value: () => Promise.reject(new Error('Gone')) });
      done(blob);
    },
  }) };
  Object.defineProperty(globalThis, 'Image', { configurable: true, value: Shown });
  Object.defineProperty(globalThis, 'document', { configurable: true, value: document });
});

afterEach(() => {
  for (const [index, name] of globals.entries()) {
    if (before[index]) Object.defineProperty(globalThis, name, before[index]!);
    else Reflect.deleteProperty(globalThis, name);
  }
});

const read = (bytes: Uint8Array, type = 'image/jpeg') => readSheetPicture(new File([bytes.slice()], 'photo', { type }));

test('keeps the bytes of a picture that fits and stands upright', async () => {
  for (const [bytes, type] of [[photo(4096, 4096), 'image/jpeg'], [photo(120, 60, 1), 'image/jpeg'], [png(4096, 4096), 'image/png']] as const) {
    expect(await read(bytes, type)).toEqual({ contentType: type, bytes });
  }
  expect(drawings).toEqual([]);
});

test('sets a photo upright that lies turned or mirrored in its file', async () => {
  for (let orientation = 2; orientation <= 8; orientation++) expect((await read(photo(120, 60, orientation))).contentType).toBe('image/jpeg');
  expect(drawings).toEqual(Array.from({ length: 7 }, () => ['image/jpeg', 60, 120]));
});

test('reads the turn in either byte order, behind other segments and filling, and none from a broken one', () => {
  const other = [0xff, 0xe0, 0, 4, 1, 2, 0xff, 0xff, 0xe1, 0, 8, 0x68, 0x74, 0x74, 0x70, 0, 0, 0xff];
  for (const little of [true, false]) {
    expect(liesTurned(photo(120, 60, 6, { little, before: other }).buffer)).toBe(true);
    for (const orientation of [0, 1, 9]) expect(liesTurned(photo(120, 60, orientation, { little }).buffer)).toBe(false);
  }
  expect(liesTurned(photo(120, 60).buffer)).toBe(false);
  for (let end = 0; end < 30; end++) expect(liesTurned(photo(120, 60, 6).slice(0, end).buffer)).toBe(false);
  const astray = photo(120, 60, 6);
  astray[16] = 200;
  expect(liesTurned(astray.buffer)).toBe(false);
});

test('draws a picture with too many points as large as the workbook takes it, in its own kind', async () => {
  for (const [width, height] of [[6000, 4000], [4000, 6000], [20_000, 100], [60_000, 300]] as const) {
    shown = { width, height };
    await read(photo(width, height));
    await read(png(width, height), 'image/png');
    for (const [, w, h] of drawings) {
      expect(w * h).toBeLessThanOrEqual(POINTS);
      expect(Math.abs(w / h / (width / height) - 1)).toBeLessThan(0.01);
      if (width * height > POINTS) expect(w * h).toBeGreaterThan(POINTS * 0.99);
    }
    expect(drawings.map(([type]) => type)).toEqual(width * height > POINTS ? ['image/jpeg', 'image/png'] : []);
    drawings.length = 0;
  }
});

test('draws a picture with too many bytes smaller until it fits', async () => {
  shown = { width: 4000, height: 3000 };
  weigh = (width, height) => Math.round(width * height * 1.5);
  const { bytes } = await read(photo(4000, 3000, undefined, { length: MAX_PICTURE_BYTES }));
  expect(drawings[0]).toEqual(['image/jpeg', 4000, 3000]);
  expect(drawings.length).toBeLessThanOrEqual(3);
  expect(bytes.length).toBeLessThanOrEqual(MAX_PICTURE_BYTES);
  expect(bytes.length).toBeGreaterThan(MAX_PICTURE_BYTES * 0.8);
});

test('takes any other picture as a PNG, and refuses what cannot be read or drawn', async () => {
  for (const type of ['image/gif', 'image/jpeg']) expect((await read(new TextEncoder().encode('GIF89a'), type)).contentType).toBe('image/png');
  expect(drawings).toEqual([['image/png', 60, 120], ['image/png', 60, 120]]);
  unreadable = true;
  expect(await read(photo(6000, 4000)).catch((error) => error)).toBeInstanceOf(SheetPictureRefusal);
  unreadable = false;
  const gone = new File([], 'photo.jpg', { type: 'image/jpeg' });
  Object.defineProperty(gone, 'arrayBuffer', { value: () => Promise.reject(new Error('The file has moved')) });
  expect(await readSheetPicture(gone).catch((error) => error)).toBeInstanceOf(SheetPictureRefusal);
  for (const size of [null, { width: 0, height: 0 }]) {
    shown = size;
    expect(await read(new Uint8Array(), 'image/png').catch((error) => error)).toBeInstanceOf(SheetPictureRefusal);
  }
  shown = { width: 1, height: 1 };
  expect(await read(new TextEncoder().encode('text'), 'text/plain').catch((error) => error)).toBeInstanceOf(SheetPictureRefusal);
});

test('gives a picture larger than the room on the sheet the width that shows all of it', async () => {
  const room = { width: 800, height: 400 };
  const width = async (bytes: Uint8Array) => (await readSheetPicture(new File([bytes.slice()], 'photo'), room)).width;
  expect(await width(png(1600, 400))).toBe(800);
  expect(await width(png(1600, 1600))).toBe(400);
  expect(await width(png(800, 400))).toBeUndefined();
  expect(await width(png(1, 8192))).toBe(1);
  expect(await width(png(8192, 1))).toBe(8192);
  shown = { width: 3000, height: 4000 };
  expect(await width(photo(4000, 3000, 6))).toBe(300);
  expect((await read(png(4000, 4000), 'image/png')).width).toBeUndefined();
});

test('takes a picture out of pasted HTML, and decodes none longer than the clipboard takes', () => {
  let src = '';
  const body = { querySelectorAll: () => [{ getAttribute: () => src }], textContent: '' };
  Object.defineProperty(globalThis, 'DOMParser', { configurable: true, value: class { parseFromString() { return { body }; } } });
  const pasted = () => pastedPicture({ files: [], getData: (type: string) => type === 'text/html' ? '<img>' : '' } as never);
  src = `data:image/png;base64,${btoa('picture')}`;
  expect(pasted()).toMatchObject({ type: 'image/png', size: 7 });
  const decode = spyOn(globalThis, 'atob');
  src = `data:image/png;base64,${'A'.repeat(MAX_CLIPBOARD_BYTES + 4)}`;
  expect(pasted()).toBeNull();
  expect(decode).not.toHaveBeenCalled();
  decode.mockRestore();
});
