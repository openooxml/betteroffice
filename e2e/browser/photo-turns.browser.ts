import { expect, test, type Locator, type Page } from 'playwright/test';
import { photoFile, PHOTOS, STANDING, STEP, type Photo } from '../photo-files';

/** The quarters of each photo in a surface, from left to right; a line in one of the four colors, as of a frame, is none. */
async function seen(page: Page, surface: Locator): Promise<string[]> {
  const shot = [...await surface.screenshot()];
  return page.evaluate(async (bytes) => {
    const image = await createImageBitmap(new Blob([Uint8Array.from(bytes)], { type: 'image/png' }));
    const context = new OffscreenCanvas(image.width, image.height).getContext('2d')!;
    context.drawImage(image, 0, 0);
    const { data, width, height } = context.getImageData(0, 0, image.width, image.height);
    /** Which channels are bright tells the four colors apart, also under the tint of a selected picture; gray has none. */
    const names: Record<string, string> = { '100': 'R', '010': 'G', '001': 'B', '110': 'Y' };
    const at = (x: number, y: number) => {
      const color = [0, 1, 2].map((channel) => data[(y * width + x) * 4 + channel]!);
      return Math.max(...color) - Math.min(...color) < 80 ? undefined : names[color.map((value) => value > 128 ? 1 : 0).join('')];
    };
    const photos: { left: number; right: number; top: number; bottom: number }[] = [];
    for (let x = 0; x < width; x += 1) {
      const rows = Array.from({ length: height }, (_, y) => y).filter((y) => at(x, y));
      if (rows.length < 20) continue;
      const last = photos.at(-1);
      if (!last || x - last.right > 4) photos.push({ left: x, right: x, top: rows[0]!, bottom: rows.at(-1)! });
      else last.right = x;
    }
    return photos.filter(({ left, right }) => right - left > 20).map(({ left, right, top, bottom }) => [[0.25, 0.25], [0.75, 0.25], [0.25, 0.75], [0.75, 0.75]]
      .map(([x, y]) => at(Math.round(left + (right - left) * x!), Math.round(top + (bottom - top) * y!)) ?? '?').join(''));
  }, shot);
}

const SURFACES = {
  docx: 'canvas[data-page-index="0"]',
  pptx: '[data-testid="pptx-slide-canvas"]',
  xlsx: '[data-testid="xlsx-scroll"] canvas',
};

async function open(page: Page, editor: keyof typeof SURFACES, photos: readonly Photo[], query = '') {
  await page.goto(`/?format=${editor}${query}`);
  await page.locator('input[type=file]').last().setInputFiles({
    name: `photos.${editor}`, mimeType: 'application/octet-stream', buffer: await photoFile(editor, photos),
  });
  const surface = page.locator(SURFACES[editor]).first();
  const shows = (quarters: readonly string[]) =>
    expect.poll(() => seen(page, surface), { timeout: 60_000 }).toEqual(quarters);
  await shows(photos.map(([, , , quarters]) => quarters));
  return { surface, shows };
}

/** Nothing here turns a picture of a sheet, so a turn in one is Excel's and shows the photo as it is stored. */
const IN_A_SHEET = PHOTOS.map(([orientation, box, rotation, quarters]): Photo =>
  [orientation, box, rotation, box === STANDING && rotation ? 'BRYG' : quarters]);

for (const [editor, mode, query] of [
  ['docx', 'worker', '&peerless=1'], ['docx', 'page', '&peerless=0'], ['pptx', 'worker', ''], ['xlsx', 'worker', ''],
] as const) {
  test(`${editor} (${mode}): a photo of a file is turned by its box and never by its camera tag`, async ({ page }) => {
    await open(page, editor, editor === 'xlsx' ? IN_A_SHEET : PHOTOS, query);
  });
}

/** Pulls the right edge of the selected picture by `distance`; `held` runs before the button is let go. */
async function pull(page: Page, handle: Locator, distance: number, held: () => Promise<void> = async () => {}) {
  const box = (await handle.boundingBox())!;
  const [x, y] = [box.x + box.width / 2, box.y + box.height / 2];
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + distance, y, { steps: 8 });
  await held();
  await page.mouse.up();
}

for (const editor of ['docx', 'pptx'] as const) {
  test(`${editor}: a photo in a box measured upright keeps standing while somebody turns and pulls it`, async ({ page }) => {
    await page.setViewportSize({ width: 2200, height: 1100 });
    const { surface, shows } = await open(page, editor, [[6, [80, 160], 0, 'BRYG']]);
    const box = (await surface.boundingBox())!;
    const scale = box.width / (editor === 'docx' ? 816 : 1280);
    await page.mouse.click(box.x + (STEP / 2 + 20) * scale, box.y + (editor === 'docx' ? 200 : 300) * scale);
    const edge = editor === 'docx' ? page.locator('.canvas-image-selection-overlay [data-handle="e"]') : page.getByTestId('pptx-resize-e');
    await expect(edge).toBeVisible();
    if (editor === 'docx') {
      for (const [action, quarters] of [['rotateCW', 'YBGR'], ['rotateCCW', 'BRYG'], ['flipH', 'RBGY'], ['flipH', 'BRYG'],
        ['rotateCW', 'YBGR'], ['rotateCW', 'GYRB'], ['rotateCCW', 'YBGR'], ['rotateCCW', 'BRYG']] as const) {
        await page.getByTestId('toolbar-image-transform').click();
        await page.getByTestId(`toolbar-image-transform-${action}`).click();
        await shows([quarters]);
      }
    }
    await pull(page, edge, 30 * scale);
    await shows(['BRYG']);
    await pull(page, edge, 120 * scale, () => shows(['BRYG']));
    await shows(['RGBY']);
    await page.keyboard.press('ControlOrMeta+z');
    await shows(['BRYG']);
  });
}
