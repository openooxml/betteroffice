import { resolve } from 'node:path';
import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';
import { sheetKeyboard } from '../xlsx-keyboard';

const sample = resolve(import.meta.dirname, '../../../apps/demo/public/showcase.xlsx');
const mod = 'ControlOrMeta';

/** A real 120 by 60 PNG, drawn by the browser itself. */
const drawnPng = async (page: Page) => Buffer.from(await page.evaluate(async () => {
  const canvas = document.createElement('canvas');
  canvas.width = 120;
  canvas.height = 60;
  const context = canvas.getContext('2d')!;
  context.fillStyle = '#c2410c';
  context.fillRect(0, 0, 120, 60);
  const blob = await new Promise<Blob>((done) => { canvas.toBlob((value) => done(value!), 'image/png'); });
  return Array.from(new Uint8Array(await blob.arrayBuffer()));
}));

const selection = (page: Page) => page.getByTestId('xlsx-picture-selection');
const box = async (page: Page) => (await selection(page).boundingBox())!;

async function open(page: Page, file: string | { name: string; mimeType: string; buffer: Buffer } = sample) {
  const ready = await page.evaluate(() => window.__editorFile?.ready ?? 0).catch(() => 0);
  if (!ready) await page.goto('/editor-file.html?editor=xlsx');
  await page.getByLabel('Choose file', { exact: true }).setInputFiles(file);
  await expect.poll(() => page.evaluate(() => window.__editorFile.ready), { timeout: 120_000 }).toBe(ready + 1);
  await page.getByTestId('xlsx-scroll').click({ position: { x: 12, y: 12 } });
  await expect(sheetKeyboard(page)).toHaveCount(1);
}

async function insert(page: Page, bytes: Buffer) {
  const chooser = page.waitForEvent('filechooser');
  await page.getByTestId('xlsx-insert-image').click();
  await (await chooser).setFiles({ name: 'logo.png', mimeType: 'image/png', buffer: bytes });
  await expect(selection(page)).toBeVisible();
}

/** Selects A1 of the sample's long sheet and scrolls it out of sight. */
async function leaveCell(page: Page) {
  const scroll = page.getByTestId('xlsx-scroll');
  await page.getByRole('tab').last().click();
  await scroll.click({ position: { x: 12, y: 12 } });
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  await scroll.evaluate((element) => { element.scrollTop = 2000; });
  await expect.poll(() => scroll.evaluate(({ scrollTop }) => scrollTop)).toBeGreaterThan(1000);
  return scroll;
}

async function save(page: Page) {
  const before = await page.evaluate(() => window.__editorFile.saves.length);
  await page.keyboard.press(`${mod}+s`);
  await expect.poll(() => page.evaluate(() => window.__editorFile.saves.length)).toBe(before + 1);
  const buffer = Buffer.from(await page.evaluate(() => window.__editorFile.saves.at(-1)!));
  const zip = await JSZip.loadAsync(buffer);
  const media = await Promise.all(zip.file(/^xl\/media\//).map((entry) => entry.async('nodebuffer')));
  const drawings = (await Promise.all(zip.file(/^xl\/drawings\/drawing\d+\.xml$/).map((entry) => entry.async('string')))).join('');
  const cells = (await Promise.all(zip.file(/^xl\/worksheets\/sheet\d+\.xml$/).map((entry) => entry.async('string'))))
    .map((sheet) => sheet.slice(sheet.indexOf('<sheetData'), sheet.indexOf('</sheetData>')));
  return { buffer, media, cells, pictures: drawings.match(/<xdr:pic[ >]/g)?.length ?? 0 };
}

test('inserts a picture, moves, resizes and removes it, one undo step each, and reopens it', async ({ page }) => {
  await open(page);
  const untouched = await save(page);
  const png = await drawnPng(page);
  await insert(page, png);
  const placed = await box(page);
  expect(placed.width).toBeCloseTo(120, 0);
  expect(placed.height).toBeCloseTo(60, 0);
  // The first edit also writes the results the sample's formulas come without.
  const saved = await save(page);
  expect(saved.pictures).toBe(untouched.pictures + 1);
  expect(saved.media.some((bytes) => bytes.equals(png))).toBe(true);

  await page.mouse.move(placed.x + 60, placed.y + 30);
  await page.mouse.down();
  await page.mouse.move(placed.x + 160, placed.y + 90, { steps: 5 });
  await page.mouse.up();
  await expect.poll(async () => Math.round((await box(page)).x - placed.x)).toBe(100);
  expect(Math.round((await box(page)).y - placed.y)).toBe(60);

  const moved = await box(page);
  await page.mouse.move(moved.x + moved.width, moved.y + moved.height);
  await page.mouse.down();
  await page.mouse.move(moved.x + moved.width + 60, moved.y + moved.height + 4, { steps: 5 });
  await page.mouse.up();
  await expect.poll(async () => Math.round((await box(page)).width)).toBe(180);
  expect(Math.round((await box(page)).height)).toBe(90);

  await page.keyboard.press(`${mod}+z`);
  await expect.poll(async () => Math.round((await box(page)).width)).toBe(120);
  await page.keyboard.press(`${mod}+z`);
  await expect.poll(async () => Math.round((await box(page)).x)).toBe(Math.round(placed.x));

  /** Marks cells of the table below its header, which cannot be emptied. */
  const mark = async () => {
    await page.mouse.click(placed.x + 400, placed.y + 200);
    await expect(selection(page)).toHaveCount(0);
    for (let row = 0; row < 5; row++) await page.keyboard.press('Shift+ArrowUp');
    for (let col = 0; col < 4; col++) await page.keyboard.press('Shift+ArrowLeft');
  };
  await mark();
  await page.mouse.click(placed.x + 60, placed.y + 30);
  await expect(selection(page)).toBeVisible();
  for (let held = 0; held < 4; held++) await page.keyboard.down('Delete');
  await page.keyboard.up('Delete');
  await expect(selection(page)).toBeVisible();
  const kept = await save(page);
  expect(kept.pictures).toBe(untouched.pictures + 1);
  expect(kept.cells).toEqual(saved.cells);
  await page.mouse.click(placed.x + 60, placed.y + 30, { button: 'right' });
  await page.getByRole('menuitem', { name: 'Remove image', exact: true }).click();
  await expect(selection(page)).toHaveCount(0);
  const removed = await save(page);
  expect(removed.pictures).toBe(untouched.pictures);
  expect(removed.cells).toEqual(saved.cells);
  await mark();
  await page.keyboard.press('Delete');
  expect((await save(page)).cells).not.toEqual(saved.cells);
  await page.keyboard.press(`${mod}+z`);
  expect((await save(page)).cells).toEqual(saved.cells);
  await page.keyboard.press(`${mod}+z`);
  const back = await save(page);
  expect(back.pictures).toBe(untouched.pictures + 1);

  await open(page, { name: 'saved.xlsx', mimeType: 'application/octet-stream', buffer: back.buffer });
  await page.mouse.click(placed.x + 60, placed.y + 30);
  await expect(selection(page)).toBeVisible();
  await page.getByTestId('xlsx-remove-image').click();
  await expect(selection(page)).toHaveCount(0);
  expect((await save(page)).pictures).toBe(untouched.pictures);
  expect(await page.evaluate(() => window.__editorFile.errors)).toEqual([]);
});

test('pastes a screenshot with the keyboard and from the menu; undo takes the picture and its frame away', async ({ page, context, browserName }) => {
  test.skip(browserName !== 'chromium', 'only Chromium lets a test fill the clipboard with an image');
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page);
  const before = await save(page);
  const png = await drawnPng(page);
  await page.evaluate(async (bytes) => {
    await navigator.clipboard.write([new ClipboardItem({ 'image/png': new Blob([Uint8Array.from(bytes)], { type: 'image/png' }) })]);
  }, [...png]);
  const scroll = page.getByTestId('xlsx-scroll');
  for (const way of ['keyboard', 'keyboard, scrolled away', 'menu']) {
    if (way.endsWith('away')) await leaveCell(page);
    if (way !== 'menu') {
      await page.keyboard.down(mod);
      await page.keyboard.press('v', { delay: 30 });
      await page.waitForTimeout(100);
      await page.keyboard.up(mod);
    }
    else {
      await page.getByTestId('xlsx-scroll').click({ button: 'right', position: { x: 12, y: 12 } });
      await page.getByRole('menuitem', { name: 'Paste', exact: true }).click();
    }
    await expect(selection(page)).toBeVisible();
    expect((await box(page)).y).toBeLessThan((await scroll.boundingBox())!.y + 100);
    expect((await save(page)).pictures).toBe(before.pictures + 1);
    await page.keyboard.press(`${mod}+z`);
    await expect(selection(page)).toHaveCount(0);
    expect((await save(page)).pictures).toBe(before.pictures);
  }
});

/** A JPEG in four colours, red and green over blue and yellow, marked to be shown turned as a camera marks it. */
const photo = async (page: Page, width: number, height: number, orientation = 1) => {
  const bytes = Buffer.from(await page.evaluate(async ([width, height]) => {
    const canvas = document.createElement('canvas');
    canvas.width = width!;
    canvas.height = height!;
    const context = canvas.getContext('2d')!;
    for (const [index, color] of ['#f00', '#0f0', '#00f', '#ff0'].entries()) {
      context.fillStyle = color;
      context.fillRect(index % 2 * width! / 2, Math.floor(index / 2) * height! / 2, width! / 2, height! / 2);
    }
    const blob = await new Promise<Blob>((done) => { canvas.toBlob((value) => done(value!), 'image/jpeg'); });
    return Array.from(new Uint8Array(await blob.arrayBuffer()));
  }, [width, height]));
  const exif = [0xff, 0xe1, 0, 34, ...Buffer.from('Exif\0\0II*\0'), 8, 0, 0, 0, 1, 0, 0x12, 1, 3, 0, 1, 0, 0, 0, orientation, 0, 0, 0, 0, 0, 0, 0];
  return Buffer.concat([bytes.subarray(0, 2), Buffer.from(exif), bytes.subarray(2)]);
};

/** Size and colours of a JPEG as a program shows it that knows nothing of a turn. */
const stored = (page: Page, bytes: Buffer) => page.evaluate(async (bytes) => {
  const picture = await createImageBitmap(new Blob([Uint8Array.from(bytes)], { type: 'image/jpeg' }), { imageOrientation: 'none' } as never);
  const canvas = document.createElement('canvas');
  canvas.width = canvas.height = 4;
  const context = canvas.getContext('2d')!;
  context.drawImage(picture, 0, 0, 4, 4);
  const colors = [[1, 1], [2, 1], [1, 2], [2, 2]].map(([x, y]) => {
    const [red, green, blue] = context.getImageData(x! === 1 ? 0 : 3, y! === 1 ? 0 : 3, 1, 1).data;
    return red! > 128 ? green! > 128 ? 'yellow' : 'red' : green! > 128 ? 'green' : blue! > 128 ? 'blue' : 'none';
  });
  return { width: picture.width, height: picture.height, colors };
}, [...bytes]);

test('puts a photo on the sheet upright, and one too large for a workbook as large as it takes', async ({ page }) => {
  await open(page);
  const known = (await save(page)).media;
  const added = async () => (await save(page)).media.find((bytes) => !known.some((other) => other.equals(bytes)))!;
  const upright = await photo(page, 120, 60);
  await insert(page, upright);
  expect((await added()).equals(upright)).toBe(true);
  await page.keyboard.press(`${mod}+z`);
  for (const [orientation, width, height, colors] of [
    [3, 120, 60, ['yellow', 'blue', 'green', 'red']],
    [6, 60, 120, ['blue', 'red', 'yellow', 'green']],
    [8, 60, 120, ['green', 'yellow', 'red', 'blue']],
  ] as const) {
    await insert(page, await photo(page, 120, 60, orientation));
    const placed = await box(page);
    expect([Math.round(placed.width), Math.round(placed.height)]).toEqual([width, height]);
    expect(await stored(page, await added())).toEqual({ width, height, colors });
    await page.keyboard.press(`${mod}+z`);
    await expect(selection(page)).toHaveCount(0);
  }
  await insert(page, await photo(page, 6000, 4000));
  const shown = await box(page);
  const visible = await page.getByTestId('xlsx-scroll').evaluate(({ clientWidth, clientHeight }) => ({ width: clientWidth, height: clientHeight }));
  expect(Math.min(visible.width - shown.width, visible.height - shown.height)).toBeCloseTo(0, 0);
  expect(shown.width / shown.height).toBeCloseTo(1.5, 2);
  const large = await stored(page, await added());
  expect(large.width * large.height).toBeGreaterThan(16_000_000);
  expect(large.width / large.height).toBeCloseTo(1.5, 2);
  expect(large.colors).toEqual(['red', 'green', 'blue', 'yellow']);
  await page.keyboard.press(`${mod}+z`);
  await expect(selection(page)).toHaveCount(0);
  const scroll = await leaveCell(page);
  await insert(page, upright);
  const [inside, found] = [(await scroll.boundingBox())!, await box(page)];
  expect(found.y).toBeGreaterThanOrEqual(inside.y - 2);
  expect(found.y + found.height).toBeLessThanOrEqual(inside.y + inside.height);
});

test('says that a file is no image and leaves the sheet as it is', async ({ page }) => {
  await open(page);
  const chooser = page.waitForEvent('filechooser');
  await page.getByTestId('xlsx-insert-image').click();
  await (await chooser).setFiles({ name: 'notes.png', mimeType: 'image/png', buffer: Buffer.from('not an image') });
  await expect(page.getByText("This image can't be inserted.")).toBeVisible();
  await expect(selection(page)).toHaveCount(0);
});
