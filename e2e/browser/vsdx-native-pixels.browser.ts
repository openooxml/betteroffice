import { readFile } from 'node:fs/promises';
import { extname, resolve } from 'node:path';
import { expect, test, type Page } from 'playwright/test';
import baseline from './vsdx-native-pixels.baseline.json' with { type: 'json' };

const root = resolve(import.meta.dirname, '../..');
const fixtureDir = resolve(root, 'crates/vsdx-raster/tests/fixtures/parity');
const nativeDir = resolve(root, process.env.BETTEROFFICE_VSDX_NATIVE_PNG_DIR ?? 'target/vsdx-parity-png');
const fontPath = resolve(root, 'packages/fonts/assets/ComicRelief-Regular.ttf');
const contentTypes: Record<string, string> = { '.js': 'text/javascript', '.wasm': 'application/wasm' };
const scale = 2;
const deltaLimit = 32;
const tileSize = 40;
const tileMismatchLimit = 8;

interface Raster {
  width: number;
  height: number;
  rgba: Buffer;
}

async function capture(page: Page, name: string, renderBrowser: boolean) {
  const png = await readFile(resolve(nativeDir, `${name}.png`));
  if (renderBrowser) {
    const [fixture, font] = await Promise.all([readFile(resolve(fixtureDir, `${name}.vsdx`)), readFile(fontPath)]);
    await page.route('**/__vsdx/**', async (route) => {
      const path = new URL(route.request().url()).pathname.slice('/__vsdx/'.length);
      await route.fulfill({ body: await readFile(resolve(root, 'packages/vsdx/dist', path)), contentType: contentTypes[extname(path)] ?? 'application/octet-stream' });
    });
    await page.route('**/__fixture/parity.vsdx', route => route.fulfill({ body: fixture }));
    await page.route('**/__fixture/parity.ttf', route => route.fulfill({ body: font }));
  }
  await page.goto('/');
  const { native, browser } = await page.evaluate(async ({ nativePng, scale, renderBrowser }) => {
    async function decode(bytes: Uint8Array<ArrayBuffer>) {
      const bitmap = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
      const { width, height } = bitmap;
      const ctx = new OffscreenCanvas(width, height).getContext('2d')!;
      try { ctx.drawImage(bitmap, 0, 0); } finally { bitmap.close(); }
      const pixels = ctx.getImageData(0, 0, width, height).data;
      const rgba = await new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result).split(',')[1]!);
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(new Blob([pixels]));
      });
      return { width, height, rgba };
    }

    const native = await decode(Uint8Array.from(atob(nativePng), char => char.charCodeAt(0)));
    if (!renderBrowser) return { native };
    const vsdx = await import(`${location.origin}/__vsdx/index.js`) as typeof import('../../packages/vsdx/src/index');
    await vsdx.initWasm();
    const bytes = new Uint8Array(await (await fetch('/__fixture/parity.vsdx')).arrayBuffer());
    const font = new Uint8Array(await (await fetch('/__fixture/parity.ttf')).arrayBuffer());
    const diagram = vsdx.openDiagram(bytes, { clientId: 1, fonts: [{ family: 'Arial', bytes: font }] });
    try {
      const png = await diagram.renderPng({ page: 0 }, { scale });
      return { native, browser: await decode(png.slice()) };
    } finally { diagram.dispose(); }
  }, { nativePng: png.toString('base64'), scale, renderBrowser });
  const raster = (source: typeof native): Raster => ({ ...source, rgba: Buffer.from(source.rgba, 'base64') });
  return { native: raster(native), browser: browser && raster(browser) };
}

function compare(expected: Raster, actual: Raster) {
  const { width, height } = expected;
  expect([actual.width, actual.height]).toEqual([width, height]);
  let failedTiles = 0;
  let worstTile = { left: 0, top: 0, mismatches: 0 };
  for (let top = 0; top < height; top += tileSize) {
    const bottom = Math.min(top + tileSize, height);
    for (let left = 0; left < width; left += tileSize) {
      const right = Math.min(left + tileSize, width);
      let mismatches = 0;
      for (let y = top; y < bottom; y++) {
        for (let x = left; x < right; x++) {
          const offset = (y * width + x) * 4;
          for (let channel = 0; channel < 4; channel++) {
            if (Math.abs(expected.rgba[offset + channel] - actual.rgba[offset + channel]) <= deltaLimit) continue;
            mismatches++;
            break;
          }
        }
      }
      if (mismatches > tileMismatchLimit) failedTiles++;
      if (mismatches > worstTile.mismatches) worstTile = { left, top, mismatches };
    }
  }
  return { failedTiles, worstTile };
}

test.describe('VSDX native pixel parity', () => {
  test.skip(process.env.BETTEROFFICE_RENDER_PARITY !== '1', 'Requires BETTEROFFICE_RENDER_PARITY=1');

  for (const [name, { allowedFailedTiles }] of Object.entries(baseline)) {
    test(name, async ({ page }) => {
      const { native, browser } = await capture(page, name, true);
      for (const raster of [native, browser!]) {
        expect([...raster.rgba.subarray(0, 4)], `${name} has an opaque white corner`).toEqual([255, 255, 255, 255]);
        const ink = raster.rgba.some((channel, index) => index % 4 === 3 && channel === 255 && raster.rgba[index - 3] < 223);
        expect(ink, `${name} paints ink`).toBe(true);
      }
      const { failedTiles, worstTile } = compare(native, browser!);
      const message = `${name} measured ${failedTiles} failing tiles (allowed ${allowedFailedTiles}). Worst tile ${JSON.stringify(worstTile)}`;
      console.log(message);
      expect(failedTiles, message).toBeLessThanOrEqual(allowedFailedTiles);
    });
  }

  test('a one-pixel shift fails the tile tolerance', async ({ page }) => {
    const { native } = await capture(page, 'parity-shapes', false);
    const rgba = Buffer.alloc(native.rgba.length, 255);
    const stride = native.width * 4;
    for (let row = 0; row < rgba.length; row += stride) {
      native.rgba.copy(rgba, row + 4, row, row + stride - 4);
    }
    expect(compare(native, { ...native, rgba }).failedTiles).toBeGreaterThan(0);
  });

  test('recolouring nine rectangle pixels fails exactly one tile', async ({ page }) => {
    const { native } = await capture(page, 'parity-shapes', false);
    const rgba = Buffer.from(native.rgba);
    for (let y = 280; y < 283; y++) {
      for (let x = 200; x < 203; x++) {
        const offset = (y * native.width + x) * 4;
        expect([...rgba.subarray(offset, offset + 4)]).toEqual([48, 120, 190, 255]);
        rgba.set([255, 0, 255, 255], offset);
      }
    }
    expect(compare(native, { ...native, rgba })).toEqual({ failedTiles: 1, worstTile: { left: 200, top: 280, mismatches: 9 } });
  });
});
