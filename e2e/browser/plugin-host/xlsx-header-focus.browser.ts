import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';
import { sheetKeyboard } from '../xlsx-keyboard';

const grid = (page: Page) => page.getByTestId('xlsx-scroll');
const editor = (page: Page) => page.getByTestId('xlsx-cell-editor');
const column = (page: Page, col: number) => page.getByTestId('xlsx-column-headers').locator(`[data-col="${col}"]`).first();
const row = (page: Page, index: number) => page.getByTestId('xlsx-row-headers').locator(`[data-row="${index}"]`).first();
const corner = (page: Page) => page.getByTestId('xlsx-grid-corner');

const targets = [
  { name: 'column header', locate: (page: Page) => column(page, 1), cell: 'B1' },
  { name: 'row header', locate: (page: Page) => row(page, 2), cell: 'A3' },
  { name: 'select-all corner', locate: corner, cell: 'A1' },
];

async function typeInto(page: Page, cell: string) {
  await page.keyboard.type('x');
  await expect(editor(page)).toHaveValue('x', { timeout: 3_000 });
  await page.keyboard.press('Enter');
  await expect(editor(page)).toHaveCount(0);
  await expect.poll(() => pinnedEvaluate(page, (range) =>
    window.__xlsxWorkerEditor.peerless!.cells(0, range), cell)).toEqual([['x']]);
}

test.beforeEach(async ({ page }) => {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1&headers=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
  await expect(column(page, 0)).toBeVisible();
});

for (const { name, locate, cell } of targets) {
  test(`typing after a ${name} click edits the active cell`, async ({ page }) => {
    await locate(page).click();
    await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
    await typeInto(page, cell);
  });

  test(`typing after a read-only ${name} click opens no editor`, async ({ page }) => {
    await page.evaluate(() => window.__xlsxWorkerEditor.setReadOnly(true));
    await locate(page).click();
    await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
    await page.keyboard.type('x');
    await page.waitForTimeout(300);
    await expect(editor(page)).toHaveCount(0);
  });
}

test('typing after keyboard navigation edits the active cell', async ({ page }) => {
  await grid(page).focus();
  await page.keyboard.press('ControlOrMeta+Home');
  await page.keyboard.press('ArrowDown');
  await typeInto(page, 'A2');
});

test('a header click commits the open cell draft and keeps the keyboard', async ({ page }) => {
  await grid(page).focus();
  await page.keyboard.press('ControlOrMeta+Home');
  await page.keyboard.type('draft');
  await expect(editor(page)).toHaveValue('draft');
  await column(page, 1).click();
  await expect(editor(page)).toHaveCount(0);
  await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
  await typeInto(page, 'B1');
  expect(await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.cells(0, 'A1'))).toEqual([['draft']]);
});

test('a drag across the headers selects the run and keeps the keyboard', async ({ page }) => {
  const from = (await column(page, 0).boundingBox())!;
  const to = (await column(page, 1).boundingBox())!;
  await page.mouse.move(from.x + from.width / 2, from.y + from.height / 2);
  await page.mouse.down();
  await page.mouse.move(to.x + to.width / 2, to.y + to.height / 2, { steps: 5 });
  await page.mouse.up();
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.selection()))
    .toMatchObject({ cells: { anchor: { row: 0, col: 0 }, focus: { col: 1 } } });
  await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
});

for (const { name, locate, axis, choice } of [
  { name: 'column', locate: (page: Page) => column(page, 0), axis: 'width' as const, choice: 'Insert columns left' },
  { name: 'row', locate: (page: Page) => row(page, 1), axis: 'height' as const, choice: 'Insert rows above' },
]) {
  test(`a ${name} resize drag resizes, opens no editor and keeps the keyboard`, async ({ page }) => {
    await grid(page).focus();
    const box = (await locate(page).boundingBox())!;
    const wide = axis === 'width';
    const x = wide ? box.x + box.width - 1 : box.x + box.width / 2;
    const y = wide ? box.y + box.height / 2 : box.y + box.height - 1;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + (wide ? 40 : 0), y + (wide ? 0 : 40), { steps: 5 });
    await page.mouse.up();
    await expect.poll(async () => (await locate(page).boundingBox())![axis]).toBeGreaterThan(box[axis] + 30);
    await expect(editor(page)).toHaveCount(0);
    await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
  });

  test(`a ${name} header right click opens its menu and Escape returns to the grid`, async ({ page }) => {
    await locate(page).click({ button: 'right' });
    const menu = page.getByTestId(`xlsx-${name}-header-menu`);
    await expect(menu).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(menu).toHaveCount(0);
    await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
  });

  test(`a ${name} header menu choice returns to the grid`, async ({ page }) => {
    await locate(page).click({ button: 'right' });
    const menu = page.getByTestId(`xlsx-${name}-header-menu`);
    await menu.getByRole('menuitem', { name: choice }).click();
    await expect(menu).toHaveCount(0);
    await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
  });
}

test.describe('touch', () => {
  test.use({ hasTouch: true });
  for (const { name, locate, cell } of targets) {
    test(`typing after a ${name} tap edits the active cell`, async ({ page }) => {
      await locate(page).tap();
      await expect(sheetKeyboard(page)).toHaveCount(1, { timeout: 3_000 });
      await typeInto(page, cell);
    });
  }
});
