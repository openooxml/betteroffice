import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';
import { sheetKeyboard } from '../xlsx-keyboard';

const cells = (page: Page) =>
  pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1:B4', 0));

/** Presses the middle of a cell, as a person does. */
async function press(page: Page, row: number, col: number) {
  const [cell] = (await page.evaluate((at) => window.__xlsxWorkerEditor.peerless!.cellRects([at]), [row, col] as [number, number]))!.rects;
  const grid = (await page.getByTestId('xlsx-scroll').boundingBox())!;
  await page.mouse.click(grid.x + cell!.x + cell!.width / 2, grid.y + cell!.y + cell!.height / 2);
}

async function compose(page: Page, where: 'the cell' | 'the formula bar') {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1&headers=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await press(page, 1, 0);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A2');
  const input = page.getByTestId(where === 'the cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input');
  if (where === 'the cell') await page.keyboard.press('F2');
  else await input.click();
  await expect(input).toBeFocused();
  const cdp = await page.context().newCDPSession(page);
  for (const text of ['か', 'かん', 'かんじ']) {
    await cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  }
  await expect(input).toHaveValue('かんじ');
}

for (const where of ['the cell', 'the formula bar'] as const) {
  test(`text composed in ${where} stays when another cell is pressed, and typing goes on there`, async ({ page }) => {
    await compose(page, where);
    await press(page, 3, 1);
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B4');
    await expect(sheetKeyboard(page)).toHaveCount(1);
    await page.keyboard.type('next');
    await page.keyboard.press('Enter');
    await expect.poll(() => cells(page)).toEqual([['initial', '1'], ['かんじ', ''], ['', ''], ['', 'next']]);
  });

  test(`text composed in ${where} stays when a column header is pressed`, async ({ page }) => {
    await compose(page, where);
    await page.locator('[data-testid="xlsx-column-headers"] [data-col="1"]').click();
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('B1');
    await expect(sheetKeyboard(page)).toHaveCount(1);
    await page.keyboard.type('next');
    await page.keyboard.press('Enter');
    await expect.poll(() => cells(page)).toEqual([['initial', 'next'], ['かんじ', ''], ['', ''], ['', '']]);
  });
}
