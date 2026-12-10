import { readFile, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { expect, test, type BrowserContext, type Page } from 'playwright/test';

const deltaLimit = 32;
const tileSize = 40;
const tileMismatchLimit = 8;
const baselineFile = new URL('./native-pixels-baseline.json', import.meta.url);
const update = process.env.BETTEROFFICE_RENDER_PARITY_UPDATE === '1';
if (update && process.env.CI !== undefined) throw new Error('Render parity baseline updates are disabled in CI');

function configureFonts(binding: {
  configureFontPacks(latin: string, intl: string, cjk: string): boolean;
  fontPackDiagnosticsJson(): string;
}) {
  const directory = (pack: string) => fileURLToPath(new URL(`../../packages/fonts-${pack}/assets/`, import.meta.url));
  const configured = binding.configureFontPacks(directory('latin'), directory('intl'), directory('cjk'));
  const diagnostics = binding.fontPackDiagnosticsJson();
  expect(configured, `Native font pack configuration failed (${diagnostics})`).toBe(true);
  expect(JSON.parse(diagnostics), 'Unusable native font packs').toEqual([]);
}

async function localFonts(context: BrowserContext) {
  await context.route(/^https?:\/\//, route => {
    const { hostname } = new URL(route.request().url());
    return hostname === '127.0.0.1' || hostname === 'localhost' ? route.continue() : route.abort();
  });
}

interface Raster {
  width: number;
  height: number;
  rgba: Uint8Array;
}

type Counts = { failedTiles: number; over32: number };
type Format = 'docx' | 'pptx' | 'xlsx' | 'vsdx';
type Baseline = Record<Format, Record<string, Counts>>;

async function decodePng(page: Page, png: string | Uint8Array): Promise<Raster> {
  const { width, height, rgba } = await page.evaluate(async (base64) => {
    const bytes = Uint8Array.from(atob(base64), char => char.charCodeAt(0));
    const image = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
    const { width, height } = image;
    const context = new OffscreenCanvas(width, height).getContext('2d')!;
    context.drawImage(image, 0, 0);
    image.close();
    const pixels = context.getImageData(0, 0, width, height).data;
    const rgba = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve((reader.result as string).split(',')[1]!);
      reader.onerror = reject;
      reader.readAsDataURL(new Blob([pixels]));
    });
    return { width, height, rgba };
  }, typeof png === 'string' ? png.split(',')[1]! : Buffer.from(png).toString('base64'));
  return { width, height, rgba: Buffer.from(rgba, 'base64') };
}

function crop(raster: Raster, width: number, height: number, label: string): Raster {
  if (raster.width === width && raster.height === height) return raster;
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < raster.height; y++) {
    const offset = y * raster.width * 4;
    for (let x = y < height ? width : 0; x < raster.width; x++) {
      if (inkDelta(raster.rgba, offset + x * 4) > deltaLimit) {
        throw new Error(`${label}: cropped pixel (${x}, ${y}) differs from white by more than ${deltaLimit}`);
      }
    }
    if (y < height) rgba.set(raster.rgba.subarray(offset, offset + width * 4), y * width * 4);
  }
  return { width, height, rgba };
}

function overWhiteChannel(rgba: Uint8Array, offset: number, channel: number) {
  return 255 - Math.round((255 - rgba[offset + channel]!) * rgba[offset + 3]! / 255);
}

function regionDelta({ width, height, rgba }: Raster, baseline: Raster, region: {
  left: number;
  right: number;
  top: number;
  bottom: number;
}) {
  const right = Math.min(width, region.right);
  const bottom = Math.min(height, region.bottom);
  let over32 = 0;
  for (let y = Math.max(0, region.top); y < bottom; y++) {
    for (let x = Math.max(0, region.left); x < right; x++) {
      const offset = (y * width + x) * 4;
      let delta = 0;
      for (let channel = 0; channel < 3; channel++) {
        delta = Math.max(delta, Math.abs(overWhiteChannel(rgba, offset, channel) - overWhiteChannel(baseline.rgba, offset, channel)));
      }
      if (delta > deltaLimit) over32++;
    }
  }
  return over32;
}

function inkDelta(rgba: Uint8Array, offset: number) {
  return 255 - Math.min(overWhiteChannel(rgba, offset, 0), overWhiteChannel(rgba, offset, 1), overWhiteChannel(rgba, offset, 2));
}

function compare(displayed: Raster, native: Raster) {
  const { width, height } = displayed;
  const counts = { failedTiles: 0, over32: 0, displayedInk: 0, nativeInk: 0 };
  for (let top = 0; top < height; top += tileSize) {
    const bottom = Math.min(height, top + tileSize);
    for (let left = 0; left < width; left += tileSize) {
      const right = Math.min(width, left + tileSize);
      let over32 = 0;
      for (let y = top; y < bottom; y++) {
        for (let x = left; x < right; x++) {
          const offset = (y * width + x) * 4;
          let delta = 0;
          let displayedInk = false;
          let nativeInk = false;
          for (let channel = 0; channel < 3; channel++) {
            const a = overWhiteChannel(displayed.rgba, offset, channel);
            const b = overWhiteChannel(native.rgba, offset, channel);
            displayedInk ||= a < 255;
            nativeInk ||= b < 255;
            delta = Math.max(delta, Math.abs(a - b));
          }
          if (displayedInk) counts.displayedInk++;
          if (nativeInk) counts.nativeInk++;
          if (delta > deltaLimit) over32++;
        }
      }
      counts.over32 += over32;
      if (over32 > tileMismatchLimit) counts.failedTiles++;
    }
  }
  return counts;
}

function shifted({ width, height, rgba }: Raster): Raster {
  const pixels = new Uint8Array(rgba.length);
  const stride = width * 4;
  for (let row = 0; row < rgba.length; row += stride) {
    pixels.set(rgba.subarray(row, row + 4), row);
    pixels.set(rgba.subarray(row, row + stride - 4), row + 4);
  }
  return { width, height, rgba: pixels };
}

function recolored(displayed: Raster, native: Raster): Raster {
  const { width, height } = displayed;
  const block = 120;
  expect(Math.min(width, height), 'Recolor control raster size').toBeGreaterThanOrEqual(block);
  const stride = width + 1;
  const ink = new Uint32Array(stride * (height + 1));
  for (let y = 1; y <= height; y++) {
    let row = 0;
    for (let x = 1; x <= width; x++) {
      row += Number(inkDelta(displayed.rgba, ((y - 1) * width + x - 1) * 4) > 0);
      ink[y * stride + x] = ink[(y - 1) * stride + x]! + row;
    }
  }
  let mostInk = -1;
  let left = 0;
  let top = 0;
  for (let y = block; y <= height; y++) {
    for (let x = block; x <= width; x++) {
      const count = ink[y * stride + x]! - ink[(y - block) * stride + x]!
        - ink[y * stride + x - block]! + ink[(y - block) * stride + x - block]!;
      if (count > mostInk) {
        mostInk = count;
        left = x - block;
        top = y - block;
      }
    }
  }
  let dark = 0;
  for (let y = top; y < top + block; y++) {
    for (let x = left; x < left + block; x++) {
      if (overWhiteChannel(displayed.rgba, (y * width + x) * 4, 0) < 128) dark++;
    }
  }
  const color = dark >= block * block / 2 ? [255, 0, 255, 255] : [0, 255, 0, 255];
  const rgba = new Uint8Array(native.rgba);
  for (let y = top; y < top + block; y++) {
    for (let x = left; x < left + block; x++) rgba.set(color, (y * width + x) * 4);
  }
  return { ...native, rgba };
}

function check(label: string, actual: Counts, base: Counts) {
  const tiles = base.failedTiles + Math.max(1, Math.ceil(base.failedTiles * 0.05));
  const pixels = base.over32 + Math.max(50, Math.ceil(base.over32 * 0.05));
  if (actual.failedTiles > tiles || actual.over32 > pixels) {
    throw new Error(`${label} pixel baseline exceeded (failedTiles ${actual.failedTiles}/${tiles}, over32 ${actual.over32}/${pixels})`);
  }
}

async function parity(format: Format) {
  const readBaseline = async () => JSON.parse(await readFile(baselineFile, 'utf8')) as Baseline;
  const baseline = (await readBaseline())[format];
  const measured: Record<string, Counts> = {};
  return {
    check(name: string, displayed: Raster, native: Raster, modifiedNative?: Raster) {
      const label = `${format.toUpperCase()} NATIVE PIXELS ${name}`;
      expect([native.width, native.height], `${name} raster dimensions`).toEqual([displayed.width, displayed.height]);
      const { failedTiles, over32, displayedInk, nativeInk } = compare(displayed, native);
      console.log(`${label} failedTiles=${failedTiles} over32=${over32} displayedInk=${displayedInk} nativeInk=${nativeInk}`);
      expect(displayedInk, `${name} displayed ink`).toBeGreaterThanOrEqual(500);
      expect(nativeInk, `${name} native ink`).toBeGreaterThanOrEqual(500);

      const counts = { failedTiles, over32 };
      const base = update ? counts : baseline?.[name];
      if (!base) throw new Error(`${name}: no baseline: run with BETTEROFFICE_RENDER_PARITY_UPDATE=1`);
      check(label, counts, base);
      expect(() => check(label, compare(displayed, shifted(native)), base), `${name} one-pixel shift control`)
        .toThrow(/pixel baseline exceeded/);
      const rectangle = modifiedNative ?? recolored(displayed, native);
      const control = modifiedNative ? 'modified native rectangle' : '120x120 recolor control';
      expect([rectangle.width, rectangle.height], `${name} ${control} raster dimensions`).toEqual([displayed.width, displayed.height]);
      expect(() => check(label, compare(displayed, rectangle), base), `${name} ${control}`).toThrow(/pixel baseline exceeded/);
      if (update) measured[name] = counts;
    },
    async save() {
      if (!update || test.info().errors.length > 0) return;
      const current = await readBaseline();
      current[format] = measured;
      await writeFile(baselineFile, JSON.stringify(current, null, 2) + '\n');
    },
  };
}

export default { configureFonts, localFonts, crop, decodePng, parity, regionDelta };
