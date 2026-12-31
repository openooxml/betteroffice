import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';

const cell = (page: Page) => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1'));

test('printing goes on after a command the engine refused', async ({ page }) => {
  await page.addInitScript(() => {
    const probe = window as unknown as { prints: number };
    probe.prints = 0;
    window.print = () => { probe.prints += 1; };
  });
  await page.goto('/xlsx-worker-editor.html?asyncApi=1&headers=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  const formula = page.getByTestId('xlsx-formula-input');
  await formula.fill('kept');
  await formula.press('Enter');
  await expect.poll(() => cell(page)).toEqual([['kept']]);

  await page.getByTestId('xlsx-column-headers').locator('[data-col="0"]').first().click();
  await page.getByRole('button', { name: 'Bold', exact: true }).first().click();
  await expect(page.getByTestId('xlsx-input-refusal')).toBeVisible();
  await page.getByRole('button', { name: 'Print', exact: true }).first().click();
  await expect.poll(() => page.evaluate(() => (window as unknown as { prints: number }).prints)).toBe(1);
  await expect(page.getByTestId('xlsx-error')).toHaveCount(0);
  expect(await cell(page)).toEqual([['kept']]);
});
