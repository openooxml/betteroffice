import { expect, test, type Page } from 'playwright/test';
import { sheetKeyboard } from '../xlsx-keyboard';

const EDITORS = {
  'the default editor': '/xlsx-worker-editor.html?asyncApi=1',
  'the editor without a worker': '/xlsx.html',
} as const;

/** Types in a cell and leaves it open; `sheet` clicks that cell again and `stored` reads it. */
async function typeInCell(page: Page, url: string) {
  await page.goto(url);
  const scroll = page.getByTestId('xlsx-scroll');
  await expect(scroll).toBeVisible({ timeout: 60_000 });
  await expect(page.getByTestId('xlsx-formula-input')).toBeEnabled();
  await page.waitForTimeout(1_000);
  await page.evaluate(() => {
    const host = document.body.appendChild(document.createElement('div'));
    host.style.cssText = 'position: fixed; right: 0; bottom: 0; z-index: 99; background: white';
    host.innerHTML = '<input id="host-field"> <button id="host-button">Host</button> <span id="host-text">Text</span>';
  });
  const box = (await scroll.boundingBox())!;
  const sheet = () => page.mouse.click(box.x + 250, box.y + 150);
  await sheet();
  await page.keyboard.type('first');
  await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
  return { sheet, stored: page.getByTestId('xlsx-formula-input') };
}

for (const [editor, url] of Object.entries(EDITORS)) {
  test.describe(editor, () => {
    test('a click from an open cell into a field of the host moves the keyboard there and keeps the cell', async ({ page }) => {
      const { sheet, stored } = await typeInCell(page, url);
      const field = page.locator('#host-field');
      for (const text of ['first', 'second']) {
        await field.click();
        await page.waitForTimeout(300);
        await expect(field).toBeFocused();
        await page.keyboard.type('mine');
        await expect(field).toHaveValue(/mine$/);
        await sheet();
        await expect(sheetKeyboard(page)).toHaveCount(1);
        await expect(stored).toHaveValue(text);
        if (text === 'first') await page.keyboard.type('second');
      }
    });

    test('a button of the host is pressed and keeps the keyboard', async ({ page }) => {
      const { sheet, stored } = await typeInCell(page, url);
      await page.locator('#host-button').click();
      await expect(page.locator('#host-button')).toBeFocused();
      await sheet();
      await expect(stored).toHaveValue('first');
    });

    for (const [name, selector] of [['plain text of the host', '#host-text'], ['a toolbar button', 'button[aria-label="Bold"]']] as const) {
      test(`a click from an open cell on ${name} leaves the keyboard in the sheet`, async ({ page }) => {
        const { stored } = await typeInCell(page, url);
        await page.locator(selector).first().click();
        await expect(sheetKeyboard(page)).toHaveCount(1);
        await expect(stored).toHaveValue('first');
      });
    }
  });
}
