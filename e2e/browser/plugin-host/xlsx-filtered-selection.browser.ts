import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';
import { clipboardWorkbook, selectCell, workbookXml } from '../xlsx-async-clipboard-helpers';

type Harness = typeof window & {
  __shortcuts: {
    load(shortcuts: object, bytes: number[]): Promise<void>;
    commands: { execute(id: string, args: null): Promise<{ ok: boolean }> };
  };
};

async function filteredWorkbook() {
  const zip = await JSZip.loadAsync((await clipboardWorkbook()).buffer);
  const data = [['Item', 'Team', 'Units'], ['pen', 'X', '5'], ['ink', 'Y', '2'], ['pad', 'X', '8'], ['box', 'X', '9']]
    .map((row, i) => {
      const cells = row.map((value, col) => {
        const ref = 'ABC'[col] + String(i + 1);
        return col === 2 && i > 0 ? `<c r="${ref}"><v>${value}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`;
      });
      return `<row r="${i + 1}"${i === 2 ? ' hidden="1"' : ''}>${cells.join('')}</row>`;
    }).join('');
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <sheetPr filterMode="1"/><dimension ref="A1:C5"/><sheetData>${data}</sheetData>
    <autoFilter ref="A1:C5"><filterColumn colId="1"><filters><filter val="X"/></filters></filterColumn></autoFilter>
    </worksheet>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function deleteRows(page: Page, worker: boolean) {
  if (!worker) {
    expect(await page.evaluate(() => (window as Harness).__shortcuts.commands.execute('deleteRows', null)))
      .toMatchObject({ ok: true });
    return;
  }
  await page.getByTestId('xlsx-scroll').press('Shift+F10');
  const menu = page.getByRole('menu', { name: 'Cell menu', exact: true });
  await menu.getByRole('menuitem', { name: 'Delete', exact: true }).hover();
  await page.getByRole('menu', { name: 'Delete', exact: true }).getByRole('menuitem', { name: 'Delete rows', exact: true }).click();
}

for (const worker of [true, false]) {
  const route = worker ? 'worker' : 'in-thread';
  for (const action of ['Delete rows', 'Delete', 'Backspace']) {
    test(`${route} ${action} skips the hidden row in a filtered selection`, async ({ page }) => {
      await page.goto(`/xlsx-shortcuts.html?mode=${worker ? 'async' : 'legacy'}`);
      await page.evaluate((bytes) => (window as Harness).__shortcuts.load({}, bytes), Array.from(await filteredWorkbook()));
      const grid = page.getByTestId('xlsx-scroll');
      await expect(grid.locator('canvas').first()).toBeVisible({ timeout: 120_000 });
      await expect(page.getByTestId('xlsx-formula-input')).toHaveValue('Item');
      await selectCell(page, 1, 0);
      await grid.press('Shift+ArrowDown');
      await grid.press('Shift+ArrowRight');
      await grid.press('Shift+ArrowRight');
      await expect(page.getByRole('gridcell', { selected: true })).toHaveCount(6);

      if (action === 'Delete rows') await deleteRows(page, worker);
      else await grid.press(action);

      const download = page.waitForEvent('download');
      await page.getByRole('button', { name: 'Save', exact: true }).first().click();
      const saved = await workbookXml(page, await readFile(await (await download).path()));
      const cells = saved['xl/worksheets/sheet1.xml'].cells;
      const rows = [1, 2, 3, 4, 5].map((row) => ['A', 'B', 'C'].map((col) => cells[col + row]?.value ?? ''));
      const header = ['Item', 'Team', 'Units'], ink = ['ink', 'Y', '2'], box = ['box', 'X', '9'], blank = ['', '', ''];
      expect(rows).toEqual(action === 'Delete rows' ? [header, ink, box, blank, blank]
        : [header, blank, ink, blank, box]);
    });
  }
}
