import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { showInsertButton, tableDocx } from './docx-table-insert-button';

async function open(page: Page, lock?: string) {
  await page.goto('/?format=docx&peerless=0');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'table.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await tableDocx(lock) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(page.locator('.layout-table-row-resize-handle').first()).toBeAttached();
  return input;
}

/** Each row as its texts, with the lines around the table. */
async function saved(page: Page, path: string) {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => {
    const text = (node: Element) => node.textContent ?? '';
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    const rows = Array.from(document.getElementsByTagNameNS('*', 'tr'), (row) => Array.from(row.getElementsByTagNameNS('*', 'tc'), text));
    return { first: text(document.getElementsByTagNameNS('*', 'p')[0]!), rows };
  }, xml);
}

async function clickFirstLine(page: Page) {
  const sheet = (await page.locator('canvas[data-page-index]').first().boundingBox())!;
  await page.mouse.click(sheet.x + 98, sheet.y + 104);
}

for (const column of [false, true]) {
  const name = column ? 'above the second column adds one behind it' : 'beside the second row adds one below it';
  const added = column ? [['A', 'B', ''], ['C', 'D', '']] : [['A', 'B'], ['C', 'D'], ['', '']];

  test(`the button ${name} after typing above the table`, async ({ page }, info) => {
    const input = await open(page);
    await clickFirstLine(page);
    const button = await showInsertButton(page, column);
    await input.pressSequentially('xx');
    await expect(page.locator('.canvas-page-mirror').first()).toContainText('xx');
    await button.dispatchEvent('mousedown');
    await expect.poll(async () => (await saved(page, info.outputPath('added.docx'))).rows).toEqual(added);
  });
}

test('the button beside a row of a locked table leaves the table and the caret as they are', async ({ page }, info) => {
  const input = await open(page, 'contentLocked');
  await clickFirstLine(page);
  await (await showInsertButton(page)).dispatchEvent('mousedown');
  await input.pressSequentially('x');
  await expect.poll(async () => (await saved(page, info.outputPath('locked.docx'))).first).toContain('x');
  expect((await saved(page, info.outputPath('locked.docx'))).rows).toEqual([['A', 'B'], ['C', 'D']]);
});

test('the button beside a row of a locked table leaves the selected cells selected', async ({ page }) => {
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
  const input = await open(page, 'contentLocked');
  const sheet = (await page.locator('canvas[data-page-index]').first().boundingBox())!;
  const [above, below] = await page.locator('.layout-table-row-resize-handle').evaluateAll((handles) => handles.map((handle) => handle.getBoundingClientRect().y));
  const y = (above! + below!) / 2;
  await page.mouse.move(sheet.x + 116, y);
  await page.mouse.down();
  await page.mouse.move(sheet.x + 330, y, { steps: 8 });
  await page.mouse.up();
  const copied = async () => {
    await page.evaluate(() => navigator.clipboard.writeText('nothing copied'));
    await input.press('ControlOrMeta+c');
    await page.waitForTimeout(200);
    return (await page.evaluate(() => navigator.clipboard.readText())).trim();
  };
  await expect.poll(copied).toBe('C\tD');
  await (await showInsertButton(page)).dispatchEvent('mousedown');
  await expect.poll(copied).toBe('C\tD');
});
