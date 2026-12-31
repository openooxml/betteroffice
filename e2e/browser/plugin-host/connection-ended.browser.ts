import { expect, test, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import { renderedBox } from '../rendered-box';
import { inputReady } from '../pptx-async-helpers';
import type {} from './connection-ended-probe';

const formats = {
  docx: { toolbar: 'editor-toolbar', workspace: '.docx-editor__dock-area' },
  xlsx: { toolbar: 'xlsx-toolbar', workspace: '[data-testid="xlsx-workspace"]' },
  pptx: { toolbar: 'pptx-editor-toolbar', workspace: '[role="application"]' },
};
type Format = keyof typeof formats;
const first = 'You are no longer connected.';
const warning = first + ' What you type now is not shared with the others.';
const status = (page: Page) => page.evaluate(() => window.__connectionEnded.status());
const text = (page: Page) => pinnedEvaluate(page, () => window.__connectionEnded.text());
const localClock = (page: Page) => pinnedEvaluate(page, () => window.__connectionEnded.localClock());
const relayClock = (page: Page) => page.evaluate(() => window.__connectionEnded.relayClock());

async function clickTarget(page: Page, format: Format, step: 0 | 1 | 2) {
  if (format === 'docx') {
    const run = page.locator('.canvas-page-mirror .layout-run-text').filter({ hasText: ['MMMMMM', 'OOOOOO', 'HHHHHH'][step]! });
    const box = await renderedBox(run);
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
    await expect(page.locator('textarea.paged-editor__input')).toBeFocused();
  } else if (format === 'xlsx') {
    const row = [2, 4, 6][step]!;
    const columnBox = await renderedBox(page.getByTestId('xlsx-column-headers').locator('[data-col="0"]'));
    const rowBox = await renderedBox(page.getByTestId('xlsx-row-headers').locator(`[data-row="${row - 1}"]`));
    await page.mouse.click(columnBox.x + columnBox.width / 2, rowBox.y + rowBox.height / 2);
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue(`A${row}`);
  } else {
    await inputReady(page);
    const point = await page.evaluate(index => window.__connectionEnded.slidePoint(index), step);
    await page.mouse.click(point.x, point.y);
    await expect(page.getByRole('textbox', { name: 'Slide text', exact: true })).toBeFocused();
  }
}

async function commit(page: Page, format: Format, step: 0 | 1 | 2) {
  if (format === 'xlsx') {
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('xlsx-cell-editor')).toHaveCount(0);
  }
  const expected = format === 'xlsx'
    ? ['seed', 'edit', '', step >= 1 ? 'x' : '', '', step === 2 ? 'y' : '']
    : ['MMMeditMMM', step >= 1 ? 'OOOxOOO' : 'OOOOOO', step === 2 ? 'HHHyHHH' : 'HHHHHH'];
  await expect.poll(() => text(page)).toEqual(expected);
}

async function checkNarrowLine(page: Page, message: string, reloads = true) {
  const line = page.getByTestId('connection-ended');
  await expect(line.locator('span')).toBeVisible();
  await expect(line.locator('span')).toHaveText(message);
  const reload = line.getByRole('button', { name: 'Reload page', exact: true });
  await expect(reload).toBeVisible({ visible: reloads });
  await expect(line.getByRole('button')).toHaveCount(reloads ? 1 : 0);
  await expect.poll(() => line.evaluate(element => {
    const textRects = (node: Element) => {
      const range = document.createRange();
      range.selectNodeContents(node);
      return [...range.getClientRects()].filter(rect => rect.width > 0);
    };
    const lines = textRects(element.querySelector('span')!);
    const button = element.querySelector('button');
    const editor = element.parentElement!.getBoundingClientRect();
    const bounds = element.getBoundingClientRect();
    const inside = (rect: DOMRect, container: DOMRect) => rect.width > 0 && rect.height > 0 &&
      rect.left >= container.left && rect.right <= container.right &&
      rect.top >= container.top && rect.bottom <= container.bottom;
    return innerWidth === 360 && inside(bounds, new DOMRect(0, 0, innerWidth, innerHeight)) &&
      inside(bounds, editor) && lines.length > 0 &&
      [...lines, ...(button ? [button.getBoundingClientRect(), ...textRects(button)] : [])].every(rect => inside(rect, bounds));
  })).toBe(true);
}

for (const format of ['docx', 'xlsx', 'pptx'] as const) {
  test(`${format} keeps typing and hit testing intact through connection loss, retry and a full room`, async ({ page }) => {
    await page.goto(`/connection-ended.html?format=${format}`);
    await page.waitForFunction(() => '__connectionEnded' in window);
    await expect.poll(() => status(page)).toEqual({ status: 'connected', synced: true, connects: 1 });
    const line = page.getByTestId('connection-ended');
    const toolbar = page.getByTestId(formats[format].toolbar);
    const workspace = page.locator(formats[format].workspace);
    await expect(toolbar).toBeVisible();
    await expect(workspace).toBeVisible();
    await expect.poll(() => text(page)).toEqual(format === 'xlsx'
      ? ['seed', '', '', '', '', ''] : ['MMMMMM', 'OOOOOO', 'HHHHHH']);
    await expect(line).toHaveCount(0);

    await clickTarget(page, format, 0);
    await page.keyboard.type('ed');
    if (format === 'xlsx') {
      await expect(page.getByTestId('xlsx-cell-editor')).toBeFocused();
      await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('ed');
    }
    const keptFocus = await page.evaluateHandle(() => {
      const input = document.activeElement!;
      let blurred = false;
      input.addEventListener('blur', () => { blurred = true; }, { once: true });
      return () => !blurred && input === document.activeElement;
    });
    await page.evaluate(() => window.__connectionEnded.end(false));
    await expect(line).toBeVisible();
    await expect(line.locator('span')).toBeVisible();
    await expect(line.locator('span')).toHaveText(warning);
    const retry = line.getByRole('button', { name: 'Connect again', exact: true });
    await expect(retry).toBeVisible();
    const top = await renderedBox(toolbar);
    const bar = await renderedBox(line);
    const body = await renderedBox(workspace);
    expect(bar.y).toBeGreaterThanOrEqual(top.y + top.height);
    expect(bar.y + bar.height).toBeLessThanOrEqual(body.y);
    expect(await keptFocus.evaluate(check => check())).toBe(true);
    await keptFocus.dispose();
    await page.keyboard.type('it');
    await commit(page, format, 0);

    const before = await localClock(page);
    const retained = await relayClock(page);
    await expect(line).toBeVisible();
    await clickTarget(page, format, 1);
    await page.keyboard.type('x');
    await commit(page, format, 1);
    const offline = await localClock(page);
    expect(offline).toBeGreaterThan(before);
    expect(retained).toBeLessThan(offline);
    expect(await status(page)).toEqual({ status: 'disconnected', synced: false, connects: 1 });

    await retry.click();
    await expect.poll(() => status(page)).toEqual({ status: 'connecting', synced: false, connects: 2 });
    await expect(line).toHaveCount(0);
    expect(await relayClock(page)).toBe(retained);
    await page.evaluate(() => window.__connectionEnded.open());
    await expect.poll(() => status(page)).toEqual({ status: 'connected', synced: true, connects: 2 });
    await expect.poll(() => relayClock(page)).toBe(offline);
    await expect(line).toHaveCount(0);
    await clickTarget(page, format, 2);
    await page.keyboard.type('y');
    await commit(page, format, 2);

    await page.setViewportSize({ width: 360, height: 800 });
    await page.evaluate(() => window.__connectionEnded.end(true));
    await checkNarrowLine(page, warning + ' Save a copy first.');
    await page.evaluate(() => window.__connectionEnded.readOnly());
    await checkNarrowLine(page, first + ' Save a copy first.', false);
    await page.emulateMedia({ media: 'print' });
    await expect(page.getByTestId('connection-ended')).toBeHidden();
    await page.emulateMedia({ media: null });
    await expect(page.getByTestId('connection-ended')).toBeVisible();
  });
}
