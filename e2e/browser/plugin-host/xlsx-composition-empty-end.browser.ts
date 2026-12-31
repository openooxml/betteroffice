import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';

const cells = (page: Page) =>
  pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1:A3', 0));

/** Opens A2 with F2 and returns the browser's own input method commands. */
async function openEmptyCell(page: Page) {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('ArrowDown');
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A2');
  await scroll.press('F2');
  await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
  const cdp = await page.context().newCDPSession(page);
  const compose = (text: string) =>
    cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  return { compose, insert: (text: string) => cdp.send('Input.insertText', { text }) };
}

test('syllables an input method inserts after its composition ended empty arrive in the cell', async ({ page }) => {
  const { compose, insert } = await openEmptyCell(page);
  for (const [parts, syllable] of [[['ㅎ', '하', '한'], '한'], [['ㄱ', '그', '글'], '글']] as const) {
    for (const part of parts) await compose(part);
    await compose('');
    await insert(syllable);
  }
  await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('한글');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['한글'], ['']]);
});

test('a composition taken back leaves the keyboard in the cell', async ({ page }) => {
  const { compose } = await openEmptyCell(page);
  await compose('か');
  await compose('');
  await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
  await page.keyboard.type('7');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['initial'], ['7'], ['']]);
});
