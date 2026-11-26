import { test, expect, type Page, type TestInfo } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '../..');

async function open(page: Page, arm: string) {
  await page.goto('/?format=docx' + arm);
  await page
    .locator('input[type=file]')
    .last()
    .setInputFiles(resolve(root, 'apps/demo/public/betteroffice-demo.docx'));
  await expect(page.locator('.editor-stage canvas').first()).toBeVisible({
    timeout: 60_000,
  });
  await expect(page.getByTestId('formatting-bar')).toBeVisible();
}

async function focusDocument(page: Page) {
  await page.locator('.canvas-page canvas, .paged-editor__page canvas').first().click({
    position: { x: 150, y: 150 },
  });
  const input = page.locator('[data-testid=yrs-input], .paged-editor__input');
  await expect(input).toBeEditable();
  await input.press('ControlOrMeta+Home');
}

async function savedTableShape(page: Page, info: TestInfo) {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const file = info.outputPath('inserted-table.docx');
  await (await downloading).saveAs(file);
  const zip = await JSZip.loadAsync(await readFile(file));
  const xml = await zip.file('word/document.xml')!.async('string');
  return page.evaluate((source) => {
    const document = new DOMParser().parseFromString(source, 'application/xml');
    const table = document.getElementsByTagNameNS('*', 'tbl')[0];
    if (!table) return null;
    return Array.from(table.getElementsByTagNameNS('*', 'tr')).map((row) =>
      row.getElementsByTagNameNS('*', 'tc').length
    );
  }, xml);
}

function insertTrigger(page: Page) {
  return page.getByRole('menubar').getByRole('menuitem', { name: 'Insert' });
}

for (const arm of ['&peerless=0', '']) {
const label = arm ? 'hybrid' : 'default';

test(`docx Insert menu opens from Enter, Space, ArrowDown, and ArrowUp (${label})`, async ({ page }) => {
  await open(page, arm);
  const trigger = insertTrigger(page);
  const menu = page.getByRole('menu', { name: 'Insert' });
  await expect(page.getByRole('menubar').getByRole('menuitem', { name: 'Help' })).toHaveCount(1);
  await trigger.click();
  await expect(menu.getByRole('menuitem', { name: 'Table', exact: true })).toBeVisible();
  await expect(menu.getByRole('menuitem', { name: 'Table of contents' })).toHaveCount(0);
  await page.keyboard.press('Escape');

  for (const key of ['Enter', 'Space', 'ArrowDown', 'ArrowUp']) {
    await trigger.focus();
    await page.keyboard.press(key);
    await expect(menu).toBeVisible();
    await expect(
      key === 'ArrowUp' ? menu.getByRole('menuitem').last() : menu.getByRole('menuitem').first()
    ).toBeFocused();
    await page.keyboard.press('Escape');
    await expect(menu).toBeHidden();
  }
});

test(`docx Insert table grid supports keyboard navigation and inserts its dimensions (${label})`, async ({
  page,
}, info) => {
  await open(page, arm);
  await focusDocument(page);
  const trigger = insertTrigger(page);
  await trigger.focus();
  await page.keyboard.press('Enter');

  const menu = page.getByRole('menu', { name: 'Insert' });
  const tableItem = menu.getByRole('menuitem', { name: 'Table', exact: true });
  await expect(tableItem).toBeEnabled();
  await tableItem.focus();
  await page.keyboard.press('ArrowRight');

  const grid = page.getByRole('grid', { name: 'Table size selector' });
  await expect(grid).toBeVisible();
  const cells = grid.getByRole('gridcell');
  await expect(cells.first()).toBeFocused();

  await page.keyboard.press('ArrowRight');
  await page.getByText('2 × 1', { exact: true }).waitFor();
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('ArrowRight');
  await page.getByText('3 × 2', { exact: true }).waitFor();
  await page.keyboard.press('Enter');
  await expect(menu).toBeHidden();

  expect(await savedTableShape(page, info)).toEqual([3, 3]);
});

test(`docx Break submenu supports keyboard opening and arrow navigation (${label})`, async ({ page }) => {
  await open(page, arm);
  const trigger = insertTrigger(page);
  const menu = page.getByRole('menu', { name: 'Insert' });
  const submenu = page.getByRole('menu', { name: 'Break' });

  await trigger.focus();
  await page.keyboard.press('Enter');
  const breakItem = menu.getByRole('menuitem', { name: 'Break' });
  await breakItem.focus();
  await page.keyboard.press('ArrowRight');
  await expect(submenu).toBeVisible();

  const choices = submenu.getByRole('menuitem');
  await expect(choices.first()).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(choices.nth(1)).toBeFocused();
  await page.keyboard.press('ArrowUp');
  await expect(choices.first()).toBeFocused();

  await page.keyboard.press('Escape');
  await expect(submenu).toBeHidden();
  await expect(menu).toBeVisible();
  await expect(breakItem).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(menu).toBeHidden();
  await expect(trigger).toBeFocused();
});

test(`docx Insert submenus continue to open on mouse hover (${label})`, async ({ page }) => {
  await open(page, arm);
  await insertTrigger(page).click();
  const menu = page.getByRole('menu', { name: 'Insert' });
  const grid = page.getByRole('grid', { name: 'Table size selector' });
  const breakMenu = page.getByRole('menu', { name: 'Break' });

  const tableItem = menu.getByRole('menuitem', { name: 'Table', exact: true });
  await expect(tableItem).toBeEnabled();
  await tableItem.hover();
  await expect(grid).toBeVisible();
  await page.mouse.move(0, 0);
  await expect(grid).toBeHidden();

  await menu.getByRole('menuitem', { name: 'Break' }).hover();
  await expect(breakMenu).toBeVisible();
});

test(`docx menubar arrows move between triggers with a single tab stop (${label})`, async ({ page }) => {
  await open(page, arm);
  const menubar = page.getByRole('menubar');
  const triggers = menubar.getByRole('menuitem');
  await expect(menubar.locator('[tabindex="0"]')).toHaveCount(1);
  await insertTrigger(page).focus();
  await page.keyboard.press('ArrowLeft');
  await expect(menubar.getByRole('menuitem', { name: 'Format', exact: true })).toBeFocused();
  await page.keyboard.press('ArrowRight');
  await expect(insertTrigger(page)).toBeFocused();
  await expect(page.getByRole('menu')).toHaveCount(0);
  await page.keyboard.press('Home');
  await expect(triggers.first()).toBeFocused();
  await page.keyboard.press('ArrowLeft');
  await expect(triggers.last()).toBeFocused();
  await expect(menubar.locator('[tabindex="0"]')).toHaveCount(1);
});

test(`docx table grid keeps row and boundary navigation inside the picker (${label})`, async ({ page }) => {
  await open(page, arm);
  await insertTrigger(page).focus();
  await page.keyboard.press('Enter');
  const menu = page.getByRole('menu', { name: 'Insert' });
  const table = menu.getByRole('menuitem', { name: 'Table', exact: true });
  await expect(table).toBeEnabled();
  await table.focus();
  await page.keyboard.press('Space');
  const grid = page.getByRole('grid', { name: 'Table size selector' });
  const cells = grid.getByRole('gridcell');
  await expect(grid.getByRole('row')).toHaveCount(6);
  await page.keyboard.press('ArrowLeft');
  await page.keyboard.press('ArrowUp');
  await expect(cells.first()).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('End');
  await expect(cells.nth(11)).toBeFocused();
  await page.keyboard.press('ArrowRight');
  await expect(cells.nth(11)).toBeFocused();
  await page.keyboard.press('Home');
  await expect(cells.nth(6)).toBeFocused();
  await page.keyboard.press('Control+End');
  await expect(cells.last()).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await expect(cells.last()).toBeFocused();
  await page.keyboard.press('Control+Home');
  await expect(cells.first()).toBeFocused();
  await expect(grid.locator('[tabindex="0"]')).toHaveCount(1);
  await page.keyboard.press('Escape');
  await expect(grid).toBeHidden();
  await expect(menu).toBeVisible();
  await expect(table).toBeFocused();
});

test(`docx Tab and Shift+Tab leave Insert submenus and close the menu tree (${label})`, async ({ page }) => {
  await open(page, arm);
  for (const key of ['Tab', 'Shift+Tab']) {
    await insertTrigger(page).focus();
    await page.keyboard.press('Enter');
    const menu = page.getByRole('menu', { name: 'Insert' });
    await menu.getByRole('menuitem', { name: 'Break', exact: true }).focus();
    await page.keyboard.press('Enter');
    await expect(page.getByRole('menu', { name: 'Break' })).toBeVisible();
    await page.keyboard.press(key);
    await expect(menu).toBeHidden();
    await expect(page.getByRole('menubar').locator(':focus')).toHaveCount(0);
  }
});
}

async function placeInsertOnShortViewport(page: Page, width = 360) {
  await page.setViewportSize({ width, height: 230 });
  const trigger = insertTrigger(page);
  await trigger.evaluate((element) => {
    Object.assign(element.style, { position: 'fixed', left: '150px', top: '38px' });
  });
  return trigger;
}

test('docx Insert can be dismissed by clicking its trigger after hovering Break on a short viewport', async ({
  page,
}) => {
  await open(page, '&peerless=0');
  const trigger = await placeInsertOnShortViewport(page);

  await trigger.click();
  const menu = page.getByRole('menu', { name: 'Insert' });
  const breakItem = menu.getByRole('menuitem', { name: 'Break', exact: true });
  await breakItem.hover();
  const submenu = menu.getByRole('menu', { name: 'Break' });
  await expect(submenu).toBeVisible();
  const row = (await breakItem.boundingBox())!;
  expect((await submenu.boundingBox())!.y).toBeGreaterThanOrEqual(row.y + row.height);

  const box = (await trigger.boundingBox())!;
  const point = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  const hitsTrigger = await trigger.evaluate(
    (element, { x, y }) => element.contains(document.elementFromPoint(x, y)),
    point
  );
  expect(hitsTrigger).toBe(true);
  await page.mouse.move(point.x, point.y);
  await expect(submenu).toBeHidden();
  await expect(menu).toBeVisible();
  await page.mouse.click(point.x, point.y);
  await expect(menu).toBeHidden();
  await expect(trigger).toHaveAttribute('aria-expanded', 'false');
});

test('docx Insert keeps inline Break choices open while scrolling to the last choice', async ({ page }) => {
  await open(page, '&peerless=0');
  await focusDocument(page);
  const trigger = await placeInsertOnShortViewport(page);
  await page.addStyleTag({
    content: '[role="menu"][aria-label="Insert"]::-webkit-scrollbar { width: 12px; }',
  });
  await trigger.click();

  const menu = page.getByRole('menu', { name: 'Insert' });
  await menu.getByRole('menuitem', { name: 'Break', exact: true }).hover();
  const submenu = menu.getByRole('menu', { name: 'Break' });
  await expect(submenu).toHaveCSS('position', 'static');
  await expect(menu.locator(':focus')).toHaveCount(0);
  const lastChoice = submenu.getByRole('menuitem').last();
  await expect(lastChoice).toHaveAccessibleName('Section break (continuous)');
  await expect(lastChoice).not.toBeInViewport({ ratio: 1 });

  const popup = (await menu.boundingBox())!;
  await page.mouse.move(popup.x + popup.width - 4, popup.y + 3);
  await expect(submenu).toBeVisible();
  for (const panel of [menu, submenu]) {
    expect(await panel.evaluate((element) => element.scrollWidth - element.clientWidth)).toBe(0);
  }
  await page.mouse.wheel(0, 400);
  await expect(lastChoice).toBeInViewport({ ratio: 1 });
  await lastChoice.click();
  await expect(menu).toBeHidden();
});

test.describe(() => {
  test.use({
    launchOptions: { executablePath: process.env.CHROME || undefined, ignoreDefaultArgs: ['--hide-scrollbars'] },
  });

  test('docx Insert keeps the Table flyout reachable across the scrollbar gutter', async ({ page }) => {
    await open(page, '&peerless=0');
    const trigger = await placeInsertOnShortViewport(page, 900);
    await page.addStyleTag({
      content: `
        [role="menu"][aria-label="Insert"] {
          height: 78px !important;
          scrollbar-width: auto;
          scrollbar-color: auto;
        }
        [role="menu"][aria-label="Insert"]::-webkit-scrollbar { width: 12px; }
      `,
    });
    await trigger.click();

    const menu = page.getByRole('menu', { name: 'Insert' });
    const table = menu.getByRole('menuitem', { name: 'Table', exact: true });
    await table.hover();
    const submenu = menu.getByRole('dialog', { name: 'Table' });
    await expect(submenu).toBeVisible();
    await expect(menu.locator(':focus')).toHaveCount(0);
    const { scrollbarWidth, scrollHeight, clientHeight } = await menu.evaluate((element) => {
      const { borderLeftWidth, borderRightWidth } = getComputedStyle(element);
      const borderWidth = parseFloat(borderLeftWidth) + parseFloat(borderRightWidth);
      return {
        scrollbarWidth: element.offsetWidth - element.clientWidth - borderWidth,
        scrollHeight: element.scrollHeight,
        clientHeight: element.clientHeight,
      };
    });
    expect(scrollHeight).toBeGreaterThan(clientHeight);
    expect(scrollbarWidth).toBe(12);
    const row = (await table.boundingBox())!;
    const popup = (await menu.boundingBox())!;
    const flyout = (await submenu.boundingBox())!;
    const gutter = { x: popup.x + popup.width - 6, y: row.y + row.height / 2 };
    expect(gutter.x).toBeGreaterThan(row.x + row.width);
    expect(flyout.x).toBeGreaterThanOrEqual(popup.x + popup.width);

    await page.mouse.move(gutter.x, gutter.y, { steps: 5 });
    await expect(submenu).toBeVisible();
    await page.mouse.move(flyout.x + 12, gutter.y, { steps: 5 });
    const cell = submenu.getByRole('gridcell').first();
    await cell.hover();
    await expect(cell).toHaveAttribute('aria-selected', 'true');

    await page.mouse.move(gutter.x, gutter.y);
    await expect(submenu).toBeVisible();
    const hitsScrollbar = await menu.evaluate(
      (element, { x, y }) => document.elementFromPoint(x, y) === element,
      gutter
    );
    expect(hitsScrollbar).toBe(true);
    const scrollTop = await menu.evaluate((element) => element.scrollTop);
    await page.mouse.wheel(0, 12);
    await expect.poll(() => menu.evaluate((element) => element.scrollTop)).toBeGreaterThan(scrollTop);
    await expect(submenu).toBeVisible();
    await page.mouse.move(0, 0);
    await expect(submenu).toBeHidden();
  });
});

test('docx Insert restores focus when the Break opener exactly meets the scrollport edge', async ({ page }) => {
  await open(page, '&peerless=0');
  await page.addStyleTag({
    content: `
      [role="menu"][aria-label="Insert"] { height: 32px; }
      [role="menu"][aria-label="Insert"] > div > button { height: 30px; }
    `,
  });

  const trigger = insertTrigger(page);
  await trigger.focus();
  await page.keyboard.press('Enter');
  const menu = page.getByRole('menu', { name: 'Insert' });
  const breakItem = menu.getByRole('menuitem', { name: 'Break', exact: true });
  await breakItem.focus();
  await expect(breakItem).toBeInViewport();
  await page.keyboard.press('ArrowRight');

  const submenu = menu.getByRole('menu', { name: 'Break' });
  await expect(submenu).toHaveCSS('position', 'fixed');
  await expect(submenu.getByRole('menuitem').first()).toBeFocused();
  const { openerTop, scrollportBottom, popupBottom } = await breakItem.evaluate((element) => {
    const popup = element.closest<HTMLElement>('[role="menu"]')!;
    const row = element.parentElement!;
    const { top, bottom } = popup.getBoundingClientRect();
    const scrollportBottom = top + popup.clientTop + popup.clientHeight;
    popup.scrollTop += row.getBoundingClientRect().top - scrollportBottom;
    return { openerTop: row.getBoundingClientRect().top, scrollportBottom, popupBottom: bottom };
  });
  expect(openerTop).toBe(scrollportBottom);
  expect(openerTop).toBeLessThan(popupBottom);
  await expect(breakItem).not.toBeInViewport();
  await expect(submenu).toBeHidden();
  await expect(menu).toBeVisible();
  await expect(trigger).toBeFocused();
  await expect(trigger).toBeInViewport({ ratio: 1 });
});
