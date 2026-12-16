import { readFile } from 'node:fs/promises';
import { expect, test, type Page } from 'playwright/test';
import { clipboardWorkbook, selectCell, workbookXml } from '../xlsx-async-clipboard-helpers';

type Harness = typeof window & {
  __shortcuts: {
    load(shortcuts: object, bytes: number[]): Promise<void>;
    commands: { execute(id: string, args: null): Promise<{ ok: boolean }> };
  };
};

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
  for (const action of ['Delete rows', 'Delete', 'Backspace', 'cut', 'copy']) {
    test(`${route} ${action} skips the hidden row in a filtered selection`, async ({ page, context }) => {
      await context.grantPermissions(['clipboard-read', 'clipboard-write']);
      await page.goto(`/xlsx-shortcuts.html?mode=${worker ? 'async' : 'legacy'}`);
      const file = await clipboardWorkbook(true);
      await page.evaluate((bytes) => (window as Harness).__shortcuts.load({}, bytes), Array.from(file.buffer));
      const grid = page.getByTestId('xlsx-scroll');
      await expect(grid.locator('canvas').first()).toBeVisible({ timeout: 120_000 });
      await expect(page.getByTestId('xlsx-formula-input')).toHaveValue('Item');
      await page.evaluate(() => navigator.clipboard.writeText('sentinel'));
      await selectCell(page, 1, 0);
      await grid.press('Shift+ArrowDown');
      await grid.press('Shift+ArrowRight');
      await grid.press('Shift+ArrowRight');
      await expect(page.getByRole('gridcell', { selected: true })).toHaveCount(6);

      if (action === 'Delete rows') await deleteRows(page, worker);
      else if (action === 'cut' || action === 'copy') {
        await grid.press(action === 'cut' ? 'ControlOrMeta+x' : 'ControlOrMeta+c');
        await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('pen\tX\t5\r\npad\tX\t8');
        if (action === 'copy') {
          const html = await page.evaluate(async () => {
            const [item] = await navigator.clipboard.read();
            return (await item.getType('text/html')).text();
          });
          expect(html).toContain('pen');
          expect(html).toContain('pad');
          expect(html).not.toContain('ink');
          const name = page.getByTestId('xlsx-name-box');
          await name.fill('E6');
          await name.press('Enter');
          await expect(name).toHaveValue('E6');
          await grid.press('ControlOrMeta+v');
          await expect(page.locator('[role="row"][aria-rowindex="7"] [aria-colindex="6"]')).toContainText('pen');
        }
      } else await grid.press(action);

      const download = page.waitForEvent('download');
      await page.getByRole('button', { name: 'Save', exact: true }).first().click();
      const saved = await workbookXml(page, await readFile(await (await download).path()));
      const cells = saved['xl/worksheets/sheet1.xml'].cells;
      if (action === 'copy') {
        expect([6, 7, 8].map((row) => ['E', 'F', 'G'].map((col) => cells[col + row]?.value ?? '')))
          .toEqual([['pen', 'X', '5'], ['pad', 'X', '8'], ['', '', '']]);
      }
      const rows = [1, 2, 3, 4, 5].map((row) => ['A', 'B', 'C'].map((col) => cells[col + row]?.value ?? ''));
      const header = ['Item', 'Team', 'Units'], ink = ['ink', 'Y', '2'], box = ['box', 'X', '9'], blank = ['', '', ''];
      expect(rows).toEqual(action === 'Delete rows' ? [header, ink, box, blank, blank]
        : action === 'copy' ? [header, ['pen', 'X', '5'], ink, ['pad', 'X', '8'], box]
        : [header, blank, ink, blank, box]);
    });
  }
}
