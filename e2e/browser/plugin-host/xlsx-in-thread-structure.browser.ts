import { expect, test } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type { WorkerEditorApiProbe } from './xlsx-worker-editor-probe';

declare global {
  interface Window {
    __xlsxInThreadEditor?: Pick<WorkerEditorApiProbe, 'readCells'> & {
      commands: { execute(id: string, args: object | null): Promise<unknown> };
    };
  }
}

test('executes structure commands through the in-thread editor API', async ({ page }) => {
  await page.goto('/xlsx-worker-editor.html?inThread=1');
  await page.waitForFunction(() => !!window.__xlsxInThreadEditor);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.mainThreadEngines())).toBeGreaterThan(0);
  const execute = (id: string, args: object | null) =>
    pinnedEvaluate(page, ([command, params]) => window.__xlsxInThreadEditor!.commands.execute(command, params), [id, args] as const);
  const edit = async (id: string, args: object | null) => {
    expect(await execute(id, args)).toEqual({ ok: true, status: 'executed' });
  };
  const read = (a1: string, sheetName = 'Review') => pinnedEvaluate(page, async ({ a1, sheetName }) => {
    const api = window.__xlsxInThreadEditor!;
    const catalog = await api.readCells({ ranges: [] });
    if (!catalog.ok) throw new Error(catalog.failure.message);
    const sheet = catalog.sheets.find(({ name }) => name === sheetName);
    if (!sheet) throw new Error(`Missing sheet ${sheetName}`);
    const result = await api.readCells({ ranges: [{ sheetId: sheet.sheetId, range: { kind: 'a1', a1 } }] });
    if (!result.ok) throw new Error(result.failure.message);
    return result.ranges[0].cells.map((row) => row.map((cell) => cell.displayText));
  }, { a1, sheetName });
  const tabs = page.getByTestId('xlsx-sheet-tabs');
  const expectTabs = async (names: string[], selected: string) => {
    await expect(tabs.getByRole('tab')).toHaveText(names);
    await expect(tabs.getByRole('tab', { selected: true })).toHaveText(selected);
  };

  await expectTabs(['Review', 'Other'], 'Review');
  expect(await read('B3:C4')).toEqual([['100', ''], ['', '']]);
  await edit('insertRows', { position: 'below' });
  expect(await read('B3:C4')).toEqual([['', ''], ['100', '']]);
  await edit('deleteRows', null);
  expect(await read('B3:C4')).toEqual([['100', ''], ['', '']]);
  await edit('insertColumns', { position: 'right' });
  expect(await read('B3:C4')).toEqual([['', '100'], ['', '']]);
  await edit('deleteColumns', null);
  expect(await read('B3:C4')).toEqual([['100', ''], ['', '']]);

  await edit('insertSheet', null);
  await expectTabs(['Sheet3', 'Review', 'Other'], 'Sheet3');
  expect(await read('B3', 'Sheet3')).toEqual([['']]);
  expect(await read('B3')).toEqual([['100']]);
  expect(await execute('renameSheet', null)).toEqual({ ok: true, status: 'opened' });
  const input = page.getByTestId('xlsx-sheet-rename');
  await expect(input).toBeVisible();
  await expect(input).toHaveValue('Sheet3');
  await input.press('Escape');
  await edit('renameSheet', { name: 'Renamed' });
  await expectTabs(['Renamed', 'Review', 'Other'], 'Renamed');
  await edit('moveSheet', { direction: 'right' });
  await expectTabs(['Review', 'Renamed', 'Other'], 'Renamed');
  expect(await read('B3')).toEqual([['100']]);
  expect(await read('B3', 'Renamed')).toEqual([['']]);
  await edit('deleteSheet', null);
  await expectTabs(['Review', 'Other'], 'Other');
  expect(await read('B3')).toEqual([['100']]);

  for (const id of ['cut', 'copy', 'paste', 'pastePlainText', 'clearContents'] as const) {
    expect(await execute(id, null)).toMatchObject({ ok: false, failure: { code: 'unsupported-command' } });
  }
});
