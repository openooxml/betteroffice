import { expect, test, type Locator } from 'playwright/test';
import { showInsertButton, tableDocx } from '../docx-table-insert-button';
import type {} from './docx-peerless-collab-probe';

for (const column of [false, true]) {
  const name = column ? 'above the second column adds one behind it' : 'beside the second row adds one below it';
  const added = column ? [['A', 'B', ''], ['C', 'D', '']] : [['A', 'B'], ['C', 'D'], ['', '']];

  test(`the button ${name} after someone else typed above the table`, async ({ page }) => {
    await page.goto('/docx-peerless-collab.html?mixed=1');
    await page.waitForFunction(() => '__docxPeerlessCollab' in window);
    await page.evaluate(() => window.__docxPeerlessCollab.ready);
    await page.evaluate((bytes) => window.__docxPeerlessCollab.load(bytes), [...await tableDocx()]);
    const [theirs, mine] = [0, 1].map((index) => page.locator(`[data-editor="${index}"]`)) as [Locator, Locator];
    await expect(mine.locator('.layout-table-row-resize-handle')).toHaveCount(2);
    const button = await showInsertButton(page, column, mine);
    await theirs.locator('textarea.paged-editor__input').press('ControlOrMeta+Home');
    await theirs.locator('textarea.paged-editor__input').pressSequentially('xx');
    await expect(mine.locator('.canvas-page-mirror').first()).toContainText('xxBefore');
    await button.dispatchEvent('mousedown');
    await expect.poll(() => mine.locator('.canvas-page-mirror .layout-table-row').evaluateAll((rows) => rows.map((row) =>
      Array.from(row.querySelectorAll('.layout-table-cell'), (cell) => (cell.textContent ?? '').trim())))).toEqual(added);
    expect(await page.evaluate(() => window.__docxPeerlessCollab.errors)).toEqual([]);
  });
}
