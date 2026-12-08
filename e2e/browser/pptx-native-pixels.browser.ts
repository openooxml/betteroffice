import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { expect, test, type Page } from 'playwright/test';
import pixels from './native-pixels';

const fixtures = [
  { name: 'betteroffice-demo.pptx', path: '../../apps/demo/public/betteroffice-demo.pptx' },
  { name: 'text-overflow.pptx', path: '../../crates/pptx-render/tests/fixtures/text-overflow.pptx' },
];

async function displayedSlide(page: Page, name: string, buffer: Buffer) {
  await page.goto('/?format=pptx');
  await page.locator('input[type=file]').last().setInputFiles({
    name, mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer,
  });
  const editor = page.getByTestId('pptx-worker-editor');
  const canvas = editor.getByTestId('pptx-slide-canvas');
  await expect(canvas).toHaveAttribute('data-pptx-input-ready', 'true', { timeout: 60_000 });
  await expect(canvas).toBeVisible();
  await expect(editor.locator('[data-pptx-slide-strip] button[data-slide-id]').first()).toHaveAttribute('aria-current', 'page');
  await page.evaluate(async () => { await document.fonts.ready; });
  return canvas.evaluate((surface: HTMLCanvasElement) => ({
    width: surface.width, height: surface.height, dpr: devicePixelRatio,
    cssWidth: Number.parseFloat(surface.style.width), cssHeight: Number.parseFloat(surface.style.height),
    png: surface.toDataURL(),
  }));
}

test.use({ deviceScaleFactor: 1 });

test('PPTX worker slide pixels stay within native raster baselines', async ({ context }) => {
  const require = createRequire(import.meta.url);
  const binding = require('../../bindings/pptx-native/index.js') as typeof import('../../bindings/pptx-native/index.js');
  expect(binding.__napiBindingTarget).toBe('native');
  pixels.configureFonts(binding.configureFontPacks);
  await pixels.localFonts(context);
  const parity = await pixels.parity('pptx');
  const slide = 0;
  for (const { name, path } of fixtures) await test.step(name, async () => {
    const bytes = await readFile(new URL(path, import.meta.url));
    const page = await context.newPage();
    try {
      const capture = await displayedSlide(page, name, bytes);
      const document = binding.PptxDocument.openCollaborative(bytes, 1);
      const renderer = new binding.PptxRenderer();
      try {
        renderer.registerDefaultFonts(document, slide);
        const slideSize = JSON.parse(renderer.layoutSlideJson(document, slide)) as { width: number; height: number };
        const scale = capture.cssWidth * capture.dpr / slideSize.width;
        expect(capture.dpr).toBe(1);
        expect(Math.abs(capture.cssWidth * capture.dpr - capture.width)).toBeLessThanOrEqual(1);
        expect(Math.abs(capture.cssHeight * capture.dpr - capture.height)).toBeLessThanOrEqual(1);
        expect(Math.abs(slideSize.height * scale - capture.height)).toBeLessThanOrEqual(1);
        const png = renderer.renderPngTarget(document, JSON.stringify({ slide }), JSON.stringify({ scale }));
        const displayed = await pixels.decodePng(page, capture.png);
        const native = await pixels.decodePng(page, png);
        expect([displayed.width, displayed.height]).toEqual([capture.width, capture.height]);
        expect(Math.abs(displayed.width - native.width)).toBeLessThanOrEqual(1);
        expect(Math.abs(displayed.height - native.height)).toBeLessThanOrEqual(1);
        const width = Math.min(displayed.width, native.width);
        const height = Math.min(displayed.height, native.height);
        parity.check(name, pixels.crop(displayed, width, height), pixels.crop(native, width, height));
      } finally {
        renderer.free();
        document.free();
      }
    } finally {
      await page.close();
    }
  });
  await parity.save();
});
