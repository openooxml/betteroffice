import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';
import { sheetKeyboard } from '../xlsx-keyboard';

async function open(page: Page) {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await page.getByTestId('xlsx-scroll').focus();
}

const saves = (page: Page) => page.evaluate(() => window.__xlsxWorkerEditor.saves.length);
const cell = async (page: Page, at: string) =>
  (await pinnedEvaluate(page, (at) => window.__xlsxWorkerEditor.peerless!.cells(0, at, 0), at))[0]![0];

for (const [next, at] of [
  ['Escape', 'A1'],
  ['ArrowDown', 'A2'],
  ['Enter', 'A2'],
  ['Tab', 'B1'],
] as const) {
  test(`what is typed after a save out of an open cell arrives, ${next} first`, async ({ page }) => {
    await open(page);
    await page.keyboard.type('typed');
    await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => saves(page)).toBe(1);
    await expect(sheetKeyboard(page)).toHaveCount(1);
    await page.keyboard.press(next);
    await page.keyboard.type('after');
    await page.keyboard.press('Enter');
    await expect.poll(() => cell(page, at)).toBe('after');
    if (at !== 'A1') expect(await cell(page, 'A1')).toBe('typed');
  });
}

test('what is typed after a save right after composed input arrives', async ({ page }) => {
  await open(page);
  await page.keyboard.press('F2');
  await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('initial');
  const cdp = await page.context().newCDPSession(page);
  await cdp.send('Input.imeSetComposition', { text: 'かんじ', selectionStart: 3, selectionEnd: 3 });
  await cdp.send('Input.insertText', { text: '漢字' });
  await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('initial漢字');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => saves(page)).toBe(1);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('after');
  await page.keyboard.press('Enter');
  await expect.poll(() => cell(page, 'A2')).toBe('after');
  expect(await cell(page, 'A1')).toBe('initial漢字');
});

test('undo and a second save work after a save out of an open cell', async ({ page }) => {
  await open(page);
  await page.keyboard.type('typed');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => saves(page)).toBe(1);
  await page.keyboard.press('ControlOrMeta+z');
  await expect.poll(() => cell(page, 'A1')).toBe('initial');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => saves(page)).toBe(2);
});

test('a dialog the host opens in onSave keeps the keyboard', async ({ page }) => {
  await open(page);
  await page.evaluate(() => {
    window.__xlsxWorkerEditor.saves.push = () => {
      const dialog = document.createElement('dialog');
      dialog.innerHTML = '<input id="host-field">';
      document.body.append(dialog);
      dialog.showModal();
      return 0;
    };
  });
  await page.keyboard.type('typed');
  await page.keyboard.press('ControlOrMeta+s');
  await expect(page.locator('#host-field')).toBeFocused();
  await page.waitForTimeout(500);
  await page.keyboard.type('mine');
  await expect(page.locator('#host-field')).toHaveValue('mine');
  await expect.poll(() => cell(page, 'A1')).toBe('typed');
});

test('the formula bar keeps the keyboard after a save', async ({ page }) => {
  await open(page);
  const formula = page.getByTestId('xlsx-formula-input');
  await formula.click();
  await page.keyboard.type('!');
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => saves(page)).toBe(1);
  await expect(formula).toBeFocused();
});
