import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { expect, test } from 'playwright/test';
import { PNG_FONT_FACES, pngFontsWorkbook } from '../../xlsx-png-fonts';
import { pinnedEvaluate } from '../pinned-evaluate';

declare global {
  interface Window {
    renderAppFacePngs(family: string): Promise<Record<'control' | 'data' | 'src' | 'reference', Uint8Array>>;
  }
}

test('XlsxEditor worker PNG export paints the app font from data and src', async ({ page }) => {
  const family = 'App Face Probe';
  const workbook = await pngFontsWorkbook({ family, latinOnly: true });
  const face = await readFile(resolve(import.meta.dirname, '../../..', PNG_FONT_FACES.regular));
  await page.route('**/__xlsx_app_face_workbook', (route) => route.fulfill({ body: Buffer.from(workbook) }));
  await page.route('**/__xlsx_app_face_data.ttf', (route) => route.fulfill({ body: face, contentType: 'font/ttf' }));
  let srcRequests = 0;
  await page.route('**/__xlsx_app_face_src.ttf', (route) => {
    srcRequests++;
    return route.fulfill({ body: face, contentType: 'font/ttf' });
  });

  await page.goto('/xlsx-app-face-png.html');
  await page.waitForFunction(() => 'renderAppFacePngs' in window);
  const result = await pinnedEvaluate(page, async (family) => {
    async function decode(png: Uint8Array) {
      const bitmap = await createImageBitmap(new Blob([new Uint8Array(png)], { type: 'image/png' }));
      const { width, height } = bitmap;
      const context = new OffscreenCanvas(width, height).getContext('2d')!;
      try { context.drawImage(bitmap, 0, 0); } finally { bitmap.close(); }
      const pixels = context.getImageData(0, 0, width, height).data;
      let ink = 0;
      for (let i = 0; i < pixels.length; i += 4) {
        if (pixels[i] < 128 && pixels[i + 1] < 128 && pixels[i + 2] < 128 && pixels[i + 3] === 255) ink++;
      }
      return { size: { width, height }, ink, pixels };
    }

    const pngs = await window.renderAppFacePngs(family);
    const control = await decode(pngs.control);
    const reference = await decode(pngs.reference);
    const supplied = await Promise.all((['data', 'src'] as const).map(async (source) => {
      const { size, ink, pixels } = await decode(pngs[source]);
      return {
        source, size, ink,
        differsFromControl: pixels.some((channel, i) => channel !== control.pixels[i]),
        matchesReference: pixels.every((channel, i) => channel === reference.pixels[i]),
      };
    }));
    return { controlSize: control.size, controlInk: control.ink, referenceSize: reference.size, referenceInk: reference.ink, supplied };
  }, family);

  await expect(page.locator('canvas[data-paint-source="worker"]')).toHaveCount(3);
  expect(srcRequests).toBeGreaterThan(0);
  expect(result.controlInk, 'control glyph ink').toBeGreaterThan(20);
  expect(result.referenceInk, 'reference glyph ink').toBeGreaterThan(20);
  expect(result.controlSize).toEqual(result.referenceSize);
  for (const { source, size, ink, differsFromControl, matchesReference } of result.supplied) {
    expect(size, `${source} image size`).toEqual(result.referenceSize);
    expect(ink, `${source} glyph ink`).toBeGreaterThan(20);
    expect(differsFromControl, `${source} pixels differ from the no-fonts control`).toBe(true);
    expect(matchesReference, `${source} pixels match the explicitly supplied core font`).toBe(true);
  }
});
