import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';

async function open(page: Page) {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await page.evaluate(() => window.__xlsxWorkerEditor.holdCellInputs());
}

/** Moves with an arrow key, opens the cell and saves while its content is still held back. */
async function saveWhileLoading(page: Page, arrow: string) {
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press(arrow);
  await scroll.press('F2');
  await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.heldCellInputs())).toBeGreaterThan(0);
  await page.keyboard.press('ControlOrMeta+s');
}

const saves = (page: Page) => page.evaluate(() => window.__xlsxWorkerEditor.saves.length);

async function savedSheet(page: Page, index: number) {
  const { default: JSZip } = await import('jszip');
  const bytes = await page.evaluate((index) => window.__xlsxWorkerEditor.saves[index]!, index);
  return (await JSZip.loadAsync(new Uint8Array(bytes))).file('xl/worksheets/sheet1.xml')!.async('string');
}

for (const leave of ['Enter', 'a click on another cell'] as const) {
  test(`Ctrl+S in a cell that still loads leaves the editor alive when typing goes on, left by ${leave}`, async ({ page }) => {
    await open(page);
    await saveWhileLoading(page, 'ArrowDown');
    await page.keyboard.type('712');
    if (leave === 'Enter') await page.keyboard.press('Enter');
    else {
      const [cell] = (await page.evaluate(() => window.__xlsxWorkerEditor.peerless!.cellRects([[0, 0]])))!.rects;
      const grid = (await page.getByTestId('xlsx-scroll').boundingBox())!;
      await page.mouse.click(grid.x + cell!.x + cell!.width / 2, grid.y + cell!.y + cell!.height / 2);
    }
    await page.evaluate(() => window.__xlsxWorkerEditor.releaseCellInputs());
    await expect.poll(() => saves(page)).toBe(1);
    await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1:A3', 0)))
      .toEqual([['initial'], ['712'], ['']]);
    expect(await savedSheet(page, 0)).not.toContain('<v>712</v>');

    await page.getByTestId('xlsx-scroll').focus();
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => saves(page)).toBe(2);
    expect(await savedSheet(page, 1)).toContain('<v>712</v>');
    expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
  });
}

test('Ctrl+S in a cell that still loads keeps every digit typed while its content arrives', async ({ page }) => {
  await open(page);
  await saveWhileLoading(page, 'ArrowRight');
  await page.keyboard.type('7');
  await page.evaluate(() => window.__xlsxWorkerEditor.releaseCellInputs());
  await expect.poll(() => saves(page)).toBe(1);
  await page.keyboard.type('7');
  await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('177');
  await page.keyboard.press('Enter');
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'B1', 0))).toEqual([['177']]);
});
