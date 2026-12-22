import { expect, test } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import { crc32, deflateSync } from 'node:zlib';
import { pngPicturesFixture } from '../../../packages/pptx/test/__fixtures__/pngPicturesFixture';
import type {} from './pptx-png-export-probe';

const svg = (color: string) => `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16"><rect width="16" height="16" fill="${color}"/></svg>`;

function largePng() {
  const width = 1280;
  const height = 1200;
  const chunk = (type: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(type), data]);
    const length = Buffer.alloc(4);
    length.writeUInt32BE(data.length);
    const checksum = Buffer.alloc(4);
    checksum.writeUInt32BE(crc32(body));
    return Buffer.concat([length, body, checksum]);
  };
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  header[8] = 8;
  header[9] = 2;
  const row = Buffer.alloc(1 + width * 3);
  row.fill(Buffer.from([151, 32, 89]), 1);
  const scanlines = Buffer.alloc(row.length * height, row);
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header),
    chunk('IDAT', deflateSync(scanlines, { level: 0 })), chunk('IEND', Buffer.alloc(0))]);
}

test('both React handleAsync adapters match direct PNG picture regions including PNG bytes under an SVG part name', async ({ page }) => {
  const png = largePng();
  expect(png.byteLength).toBeGreaterThan(4_194_304);
  const bytes = await pngPicturesFixture([
    { name: 'small.svg', bytes: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 16 16"><path d="M1 1L15 15M1 3L13 15M3 1L15 13" stroke="#154293" stroke-width=".6"/></svg>' },
    { name: 'photo.svg', bytes: png, contentType: 'image/png' },
    { name: 'vector.emf', bytes: await readFile(new URL('../../../crates/ooxml-metafile/tests/fixtures/shapes.emf', import.meta.url)) },
    { name: 'vector.wmf', bytes: await readFile(new URL('../../../crates/ooxml-metafile/tests/fixtures/shapes.wmf', import.meta.url)) },
  ]);
  await page.route('**/__pictures', (route) => route.fulfill({ body: Buffer.from(bytes) }));
  await page.goto('/pptx-png-export.html');
  await page.waitForFunction(() => !!window.pptxPngProbe);
  const regions = await page.evaluate(() => window.pptxPngProbe.pictureRegions());
  expect(regions.map(({ name }) => name).sort()).toEqual(['photo.svg', 'small.svg', 'vector.emf', 'vector.wmf']);
  for (const { name, ink, match } of regions) {
    expect(ink).toHaveLength(4);
    expect(match).toHaveLength(3);
    for (const share of ink) expect(share, name).toBeGreaterThan(0.02);
    for (const share of match) expect(share, `${name} within 8 per channel`).toBeGreaterThanOrEqual(0.95);
  }
});

test('replacing a React editor document retires its worker SVG decoder and page listener during export', async ({ page }) => {
  const original = await pngPicturesFixture([{ name: 'first.svg', bytes: svg('#a02c7a') }, { name: 'second.svg', bytes: svg('#2ca07a') }]);
  const replacement = await pngPicturesFixture([{ name: 'replacement.svg', bytes: svg('#246ba4') }]);
  await page.route('**/__pictures', (route) => route.fulfill({ body: Buffer.from(original) }));
  await page.route('**/__replacement', (route) => route.fulfill({ body: Buffer.from(replacement) }));
  await page.goto('/pptx-png-export.html');
  await page.waitForFunction(() => !!window.pptxPngProbe);
  expect(await page.evaluate(() => window.pptxPngProbe.replaceDuringExport())).toEqual({
    workerClosedBitmaps: 1, pageBitmapClosed: true, listeners: 0, oldExportRejected: true, newPixel: [36, 107, 164, 255],
  });
});
