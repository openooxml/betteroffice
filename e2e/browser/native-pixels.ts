import { readFile, writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { expect, type BrowserContext, type Page } from 'playwright/test';

const deltaLimit = 32;
const tileSize = 40;
const tileMismatchLimit = 8;
const baselineFile = new URL('./native-pixels-baseline.json', import.meta.url);
const update = process.env.BETTEROFFICE_RENDER_PARITY_UPDATE === '1';

function configureFonts(configure: (latin: string, intl: string, cjk: string) => boolean) {
  const directory = (pack: string) => fileURLToPath(new URL(`../../packages/fonts-${pack}/assets/`, import.meta.url));
  configure(directory('latin'), directory('intl'), directory('cjk'));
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
type Format = 'xlsx' | 'pptx';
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

function crop(raster: Raster, width: number, height: number): Raster {
  if (raster.width === width && raster.height === height) return raster;
  const rgba = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    const offset = y * raster.width * 4;
    rgba.set(raster.rgba.subarray(offset, offset + width * 4), y * width * 4);
  }
  return { width, height, rgba };
}

function overWhiteChannel(rgba: Uint8Array, offset: number, channel: number) {
  return 255 - Math.round((255 - rgba[offset + channel]!) * rgba[offset + 3]! / 255);
}

function compare(displayed: Raster, native: Raster) {
  const { width, height } = displayed;
  const counts = { failedTiles: 0, over32: 0, displayedInk: 0, nativeInk: 0 };
  let passingTile: { left: number; top: number } | undefined;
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
      else if (right - left === tileSize && bottom - top === tileSize) passingTile ??= { left, top };
    }
  }
  return { ...counts, passingTile };
}

function shifted({ width, height, rgba }: Raster, dx: number, dy: number): Raster {
  const pixels = new Uint8Array(rgba.length).fill(255);
  const left = Math.max(0, -dx);
  const right = width - Math.max(0, dx);
  for (let y = Math.max(0, -dy); y < height - Math.max(0, dy); y++) {
    pixels.set(rgba.subarray((y * width + left) * 4, (y * width + right) * 4),
      ((y + dy) * width + left + dx) * 4);
  }
  return { width, height, rgba: pixels };
}

function recolored(displayed: Raster, native: Raster, { left, top }: { left: number; top: number }): Raster {
  const rgba = new Uint8Array(native.rgba);
  let dark = 0;
  for (let y = top; y < top + tileSize; y++) {
    for (let x = left; x < left + tileSize; x++) {
      if (overWhiteChannel(displayed.rgba, (y * native.width + x) * 4, 0) < 128) dark++;
    }
  }
  const color = dark >= tileSize * tileSize / 2 ? [255, 0, 255, 255] : [0, 255, 0, 255];
  for (let y = top; y < top + tileSize; y++) {
    for (let x = left; x < left + tileSize; x++) rgba.set(color, (y * native.width + x) * 4);
  }
  return { ...native, rgba };
}

async function parity(format: Format) {
  const readBaseline = async () => JSON.parse(await readFile(baselineFile, 'utf8')) as Baseline;
  const baseline = (await readBaseline())[format];
  const measured: Record<string, Counts> = {};
  return {
    check(name: string, displayed: Raster, native: Raster) {
      const label = `${format.toUpperCase()} NATIVE PIXELS ${name}`;
      expect([native.width, native.height], `${name} raster dimensions`).toEqual([displayed.width, displayed.height]);
      const { failedTiles, over32, displayedInk, nativeInk, passingTile } = compare(displayed, native);
      console.log(`${label} failedTiles=${failedTiles} over32=${over32} displayedInk=${displayedInk} nativeInk=${nativeInk}`);
      expect.soft(displayedInk, `${name} displayed ink`).toBeGreaterThan(0);
      expect.soft(nativeInk, `${name} native ink`).toBeGreaterThan(0);

      const shifts = [[1, 0], [-1, 0], [0, 1], [0, -1]] as const;
      const shiftedTiles = shifts.map(([dx, dy]) => compare(displayed, shifted(native, dx, dy)).failedTiles);
      expect.soft(Math.max(...shiftedTiles), `${name} one-pixel shift failed tiles (right, left, down, up: ${shiftedTiles.join(', ')})`)
        .toBeGreaterThan(failedTiles);
      expect.soft(passingTile, `${name} requires a passing 40x40 tile for the recolor control`).toBeDefined();
      if (passingTile) {
        expect.soft(compare(displayed, recolored(displayed, native, passingTile)).failedTiles, `${name} recolor failed tiles`)
          .toBeGreaterThan(failedTiles);
      }

      if (update) measured[name] = { failedTiles, over32 };
      else {
        const previous = baseline[name];
        expect.soft(previous, `${name}: no baseline: run with BETTEROFFICE_RENDER_PARITY_UPDATE=1`).toBeDefined();
        if (previous) {
          expect.soft(failedTiles, `${name} failed tiles vs baseline ${previous.failedTiles}`).toBeLessThanOrEqual(previous.failedTiles * 1.1 + 2);
          expect.soft(over32, `${name} pixels over delta 32 vs baseline ${previous.over32}`).toBeLessThanOrEqual(previous.over32 * 1.1 + 200);
        }
      }
    },
    async save() {
      if (!update) return;
      const current = await readBaseline();
      current[format] = { ...current[format], ...measured };
      await writeFile(baselineFile, JSON.stringify(current, null, 2) + '\n');
    },
  };
}

export default { configureFonts, localFonts, crop, decodePng, parity };
