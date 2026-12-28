import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';

async function open(page: Page, shadow: boolean) {
  await page.goto(`/xlsx-worker-editor.html?asyncApi=1${shadow ? '&shadow=1' : ''}`);
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
}

const cells = (page: Page, range: string) =>
  pinnedEvaluate(page, (range) => window.__xlsxWorkerEditor.peerless!.cells(0, range, 0), range);

test('typing, formulas and shortcuts work inside a shadow root', async ({ page }) => {
  await open(page, true);
  expect(await page.evaluate(() => document.querySelector('[data-testid="xlsx-scroll"]'))).toBeNull();

  await page.getByTestId('xlsx-scroll').focus();
  await page.keyboard.type('712');
  await page.keyboard.press('Enter');
  await page.keyboard.type('=A1+1');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('F2');
  await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('=A1+1');
  await page.keyboard.type('0');
  await page.keyboard.press('Enter');
  await page.keyboard.type('open');
  await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
  await page.keyboard.press('ControlOrMeta+s');
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.saves.length)).toBe(1);
  await page.keyboard.press('ArrowDown');
  await page.keyboard.type('after');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page, 'A1:A5')).toEqual([['712'], ['=A1+10'], ['open'], ['after'], ['']]);

  const { default: JSZip } = await import('jszip');
  const saved = await JSZip.loadAsync(new Uint8Array(await page.evaluate(() => window.__xlsxWorkerEditor.saves[0]!)));
  const sheet = await saved.file('xl/worksheets/sheet1.xml')!.async('string');
  expect(sheet).toContain('<v>712</v>');
  expect(sheet).toMatch(/<f>A1\+10<\/f><v>722<\/v>/);
  expect(sheet).toContain('open');
});

for (const [name, shadow, kind] of [
  ['a web component in the toolbar', false, 'component'],
  ['a web component in the toolbar, inside a shadow root', true, 'component'],
  ['a slot in the toolbar, inside a shadow root', true, 'slot'],
] as const) {
  test(`a field of the host in ${name} keeps its own undo`, async ({ page }) => {
    await open(page, shadow);
    await page.getByTestId('xlsx-scroll').focus();
    await page.keyboard.type('typed');
    await page.keyboard.press('Enter');
    await expect.poll(() => cells(page, 'A1')).toEqual([['typed']]);
    await page.getByRole('toolbar').first().evaluate((toolbar, kind) => {
      const field = document.createElement('input');
      field.setAttribute('aria-label', 'Host field');
      if (kind === 'component') {
        toolbar.appendChild(document.createElement('div')).attachShadow({ mode: 'open' }).append(field);
      } else {
        toolbar.appendChild(document.createElement('slot'));
        document.getElementById('worker-editor-root')!.append(field);
      }
    }, kind);
    await page.getByLabel('Host field').focus();
    await page.keyboard.type('mine');
    await page.keyboard.press('ControlOrMeta+z');
    await page.waitForTimeout(500);
    expect(await cells(page, 'A1')).toEqual([['typed']]);
    await expect(page.getByLabel('Host field')).toBeFocused();
  });
}
