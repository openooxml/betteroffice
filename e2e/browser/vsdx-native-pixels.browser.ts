import { readFile } from 'node:fs/promises';
import { extname, resolve } from 'node:path';
import { expect, test, type Page } from 'playwright/test';
import pixels from './native-pixels';

const root = resolve(import.meta.dirname, '../..');
const fixtureDir = resolve(root, 'crates/vsdx-raster/tests/fixtures/parity');
const nativeDir = resolve(root, process.env.BETTEROFFICE_VSDX_NATIVE_PNG_DIR ?? 'target/vsdx-parity-png');
const fontPath = resolve(root, 'packages/fonts/assets/ComicRelief-Regular.ttf');
const contentTypes: Record<string, string> = { '.js': 'text/javascript', '.wasm': 'application/wasm' };
const fixtures = ['parity-shapes', 'parity-connectors', 'parity-picture', 'parity-text'];
const scale = 2;

async function paint(page: Page, name: string) {
  const [fixture, font] = await Promise.all([readFile(resolve(fixtureDir, `${name}.vsdx`)), readFile(fontPath)]);
  await page.route('**/__vsdx/**', async (route) => {
    const path = new URL(route.request().url()).pathname.slice('/__vsdx/'.length);
    await route.fulfill({ body: await readFile(resolve(root, 'packages/vsdx/dist', path)), contentType: contentTypes[extname(path)] ?? 'application/octet-stream' });
  });
  await page.route('**/__fixture/parity.vsdx', route => route.fulfill({ body: fixture }));
  await page.route('**/__fixture/parity.ttf', route => route.fulfill({ body: font }));
  await page.goto('/');
  try {
    return await page.evaluate(async (scale) => {
      const vsdx = await import(`${location.origin}/__vsdx/index.js`) as typeof import('../../packages/vsdx/src/index');
      await vsdx.initWasm();
      const bytes = new Uint8Array(await (await fetch('/__fixture/parity.vsdx')).arrayBuffer());
      const font = new Uint8Array(await (await fetch('/__fixture/parity.ttf')).arrayBuffer());
      const fallbacks: string[] = [];
      const contexts = [OffscreenCanvasRenderingContext2D.prototype, CanvasRenderingContext2D.prototype];
      const originals = contexts.map(context => context.fillText);
      for (const [index, context] of contexts.entries()) {
        context.fillText = function (this: never, text: string, ...rest: [number, number, number?]) {
          fallbacks.push(text);
          originals[index].call(this, text, ...rest);
        };
      }
      const diagram = vsdx.openDiagram(bytes, { clientId: 1, fonts: [{ family: 'Arial', bytes: font }] });
      try {
        const png = await diagram.renderPng({ page: 0 }, { scale });
        const url = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(reader.result as string);
          reader.onerror = () => reject(reader.error);
          reader.readAsDataURL(new Blob([png.slice()], { type: 'image/png' }));
        });
        return { url, fallbacks };
      } finally {
        diagram.dispose();
        for (const [index, context] of contexts.entries()) context.fillText = originals[index];
      }
    }, scale);
  } finally {
    await page.unrouteAll({ behavior: 'wait' });
  }
}

test.use({ deviceScaleFactor: 1 });

test('VSDX page painter pixels stay within native raster baselines', async ({ page }) => {
  const parity = await pixels.parity('vsdx');
  for (const name of fixtures) await test.step(name, async () => {
    const native = await readFile(resolve(nativeDir, `${name}.png`));
    const { url, fallbacks } = await paint(page, name);
    expect(fallbacks, `${name} paints registered text from engine outlines`).toEqual([]);
    parity.check(`${name}.vsdx`, await pixels.decodePng(page, url), await pixels.decodePng(page, native));
  });
  await parity.save();
});
