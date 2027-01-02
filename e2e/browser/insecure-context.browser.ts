import { expect, test, type Page, type TestInfo } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';

const marker = 'InsecureContextProbe';
const demo = resolve(import.meta.dirname, '../../apps/demo/public');

// Plain HTTP on an address that is not loopback: no crypto.randomUUID, crypto.subtle or navigator.clipboard.
test.use({
  baseURL: 'http://192.0.2.1:4186',
  launchOptions: { args: ['--host-resolver-rules=MAP 192.0.2.1 127.0.0.1'] },
});

async function open(page: Page, format: 'docx' | 'xlsx' | 'pptx', file: string) {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto(`/?format=${format}`);
  expect(await page.evaluate(() => [isSecureContext, typeof crypto.randomUUID, typeof crypto.subtle, typeof navigator.clipboard]))
    .toEqual([false, 'undefined', 'undefined', 'undefined']);
  await page.locator('input[type=file]').last().setInputFiles(resolve(demo, file));
  await expect(page.locator('.editor-stage canvas').first()).toBeVisible({ timeout: 60_000 });
  await expect(page.locator('.notice')).toHaveCount(0);
  return errors;
}

async function savedXml(page: Page, info: TestInfo) {
  const path = info.outputPath('saved');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const parts = Object.values((await JSZip.loadAsync(await readFile(path))).files).filter((part) => part.name.endsWith('.xml'));
  return (await Promise.all(parts.map((part) => part.async('string')))).join('\n');
}

test('docx opens, edits and saves twice without a secure context', async ({ page }, info) => {
  const errors = await open(page, 'docx', 'betteroffice-demo.docx');
  const input = page.locator('[data-testid=yrs-input], .paged-editor__input');
  await page.locator('.canvas-page').first().click({ position: { x: 150, y: 150 } });
  await expect(input).toBeEditable();
  for (const text of [marker, 'Again']) {
    await input.press('ControlOrMeta+Home');
    await page.keyboard.insertText(text);
    await expect(page.locator('.canvas-page-mirror').first()).toContainText(text);
    expect(await savedXml(page, info)).toContain(text);
  }
  expect(errors).toEqual([]);
});

test('pptx opens, edits and saves without a secure context', async ({ page }, info) => {
  const errors = await open(page, 'pptx', 'betteroffice-demo.pptx');
  await page.getByTestId('pptx-tool-text-box').click();
  const box = (await page.getByTestId('pptx-slide-canvas').boundingBox())!;
  await page.mouse.move(box.x + box.width * 0.1, box.y + box.height * 0.65);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width * 0.6, box.y + box.height * 0.85, { steps: 5 });
  await page.mouse.up();
  await page.keyboard.type(marker);
  expect(await savedXml(page, info)).toContain(marker);
  expect(errors).toEqual([]);
});

test('xlsx edits and saves without a secure context, and says that the clipboard is unavailable', async ({ page }, info) => {
  const errors = await open(page, 'xlsx', 'showcase.xlsx');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
  const grid = page.getByTestId('xlsx-scroll');
  await grid.press('F2');
  const input = page.getByTestId('xlsx-cell-editor');
  await input.press('ControlOrMeta+A');
  await input.pressSequentially(marker);
  await input.press('Enter');
  await expect(page.getByRole('gridcell').filter({ hasText: marker })).toHaveCount(1);
  expect(await savedXml(page, info)).toContain(marker);
  await grid.press('ControlOrMeta+c');
  await expect(page.getByTestId('xlsx-input-refusal')).toHaveText('The browser did not allow access to the clipboard.');
  expect(errors).toEqual([]);
});
