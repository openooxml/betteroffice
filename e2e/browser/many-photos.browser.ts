import { expect, test, type Locator, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { photoFile, type Photo } from '../photo-files';

const COUNT = 8;
const SURFACES = {
  docx: 'canvas[data-page-index="0"]',
  pptx: '[data-testid="pptx-slide-canvas"]',
  xlsx: '[data-testid="xlsx-scroll"] canvas',
};

/** Photos of a phone, 4000 by 3000 points, each in a color of its own with some grain. */
async function phonePhotos(page: Page): Promise<Buffer[]> {
  const photos: Buffer[] = [];
  for (let index = 0; index < COUNT; index += 1) {
    photos.push(Buffer.from(await page.evaluate(async (index) => {
      const canvas = new OffscreenCanvas(4000, 3000);
      const context = canvas.getContext('2d')!;
      context.fillStyle = `hsl(${index * 45} 90% 45%)`;
      context.fillRect(0, 0, 4000, 3000);
      for (let line = 0; line < 3000; line += 24) {
        context.fillStyle = `hsl(${index * 45} 90% ${43 + line % 5}%)`;
        context.fillRect(0, line, 4000, 12);
      }
      return Array.from(new Uint8Array(await (await canvas.convertToBlob({ type: 'image/jpeg', quality: 0.8 })).arrayBuffer()));
    }, index)));
  }
  return photos;
}

/** How many of the photos a surface shows, by their colors. */
async function shown(page: Page, surface: Locator): Promise<number> {
  const shot = [...await surface.screenshot()];
  return page.evaluate(async ([bytes, count]) => {
    const image = await createImageBitmap(new Blob([Uint8Array.from(bytes)], { type: 'image/png' }));
    const context = new OffscreenCanvas(image.width, image.height).getContext('2d')!;
    context.drawImage(image, 0, 0);
    const { data } = context.getImageData(0, 0, image.width, image.height);
    const points = Array<number>(count).fill(0);
    for (let at = 0; at < data.length; at += 4) {
      const [red, green, blue] = [data[at]! / 255, data[at + 1]! / 255, data[at + 2]! / 255];
      const [high, low] = [Math.max(red, green, blue), Math.min(red, green, blue)];
      if (high - low < 0.5) continue;
      const hue = 60 * (high === red ? ((green - blue) / (high - low) + 6) % 6 : high === green ? (blue - red) / (high - low) + 2 : (red - green) / (high - low) + 4);
      const nearest = Math.round(hue / 45) % count;
      if (Math.abs(((hue - nearest * 45 + 540) % 360) - 180) < 8) points[nearest]! += 1;
    }
    return points.filter((seen) => seen > 500).length;
  }, [shot, COUNT] as const);
}

for (const editor of ['docx', 'pptx', 'xlsx'] as const) {
  test(`${editor}: shows all of ${COUNT} phone photos`, async ({ page }) => {
    await page.goto(`/?format=${editor}`);
    const photos = await phonePhotos(page);
    const boxes: Photo[] = photos.map(() => [1, [80, 60], 0, '']);
    const zip = await JSZip.loadAsync(await photoFile(editor, boxes, 96));
    const media = { docx: 'word/media', pptx: 'ppt/media', xlsx: 'xl/media' }[editor];
    for (const [index, photo] of photos.entries()) zip.file(`${media}/photo${index}.jpeg`, photo);
    await page.locator('input[type=file]').last().setInputFiles({
      name: `photos.${editor}`, mimeType: 'application/octet-stream', buffer: await zip.generateAsync({ type: 'nodebuffer' }),
    });
    await expect.poll(() => shown(page, page.locator(SURFACES[editor]).first()), { timeout: 60_000 }).toBe(COUNT);
  });
}
