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
  for (const way of ['keyboard', 'menu']) {
    if (way === 'keyboard') await page.keyboard.press(`${mod}+v`);
    else {
      await page.getByTestId('xlsx-scroll').click({ button: 'right', position: { x: 12, y: 12 } });
      await page.getByRole('menuitem', { name: 'Paste', exact: true }).click();
    }
    await expect(selection(page)).toBeVisible();
    expect((await save(page)).pictures).toBe(before.pictures + 1);
    await page.keyboard.press(`${mod}+z`);
    await expect(selection(page)).toHaveCount(0);
    expect((await save(page)).pictures).toBe(before.pictures);
  }
});

test('says that a file is no image and leaves the sheet as it is', async ({ page }) => {
  await open(page);
  const chooser = page.waitForEvent('filechooser');
  await page.getByTestId('xlsx-insert-image').click();
  await (await chooser).setFiles({ name: 'notes.png', mimeType: 'image/png', buffer: Buffer.from('not an image') });
  await expect(page.getByText("This image can't be inserted.")).toBeVisible();
  await expect(selection(page)).toHaveCount(0);
});
