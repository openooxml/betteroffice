import { readFile } from 'node:fs/promises';
import { test, expect, type Page } from 'playwright/test';
import { pinnedEvaluate } from '../pinned-evaluate';
import type {} from './xlsx-worker-editor-probe';

const pageErrors = new WeakMap<Page, string[]>();

async function open(page: Page, query = 'asyncApi=1') {
  await page.goto(`/xlsx-worker-editor.html?${query}`);
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
}

async function cells(page: Page, range = 'A1', sheet = 0) {
  return pinnedEvaluate(page, ({ range, sheet }) => window.__xlsxWorkerEditor.peerless!.cells(sheet, range), { range, sheet });
}

async function selection(page: Page, row: number, col: number, sheetIndex = 0) {
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.selection())).toMatchObject({
    sheetIndex, cells: { anchor: { row, col }, focus: { row, col } },
  });
}

async function edit(page: Page, value: string, commit = 'Enter') {
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('F2');
  const input = page.getByTestId('xlsx-cell-editor');
  await input.press('ControlOrMeta+A');
  await input.press('Delete');
  await input.pressSequentially(value);
  await expect(input).toHaveValue(value);
  await expect(input).toBeFocused();
  expect(await input.evaluate((element) => (element as HTMLInputElement).selectionStart)).toBe(value.length);
  await input.press(commit);
  await expect(input).toHaveCount(0);
}

test.beforeEach(async ({ page }) => {
  const errors: string[] = [];
  pageErrors.set(page, errors);
  page.on('pageerror', (error) => errors.push(error.message));
});

test.afterEach(async ({ page }) => {
  expect(pageErrors.get(page)).toEqual([]);
  if (!new URL(page.url()).searchParams.has('asyncApi')) return;
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.mainThreadEngines())).toBe(0);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.peerEntries)).toEqual([]);
  await expect(page.getByTestId('xlsx-input-refusal')).toHaveCount(0);
});

test('asyncApi mounts a peer-less editor without a main-thread engine', async ({ page }) => {
  await open(page);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.mainThreadEngines())).toBe(0);
  expect(await cells(page)).toEqual([['initial']]);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.hydrated())).toBe(true);
  await expect(page.locator('[data-paint-source="worker"]')).toBeVisible();
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('a full-height loading indicator in a fixed-height parent leaves the grid its height', async ({ page }) => {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1&fixedIndicator=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await expect.poll(() => page.evaluate(() =>
    document.querySelector('[data-testid="xlsx-workspace"]')?.getBoundingClientRect().height ?? 0)).toBeGreaterThan(0);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
  await expect(page.locator('#worker-editor-root')).toHaveAttribute('data-indicator-shown', 'true');
  await expect(page.locator('#worker-editor-root')).toHaveAttribute('data-indicator-with-workspace', 'true');
  await expect(page.locator('#worker-editor-root')).toHaveAttribute('data-indicator-in-layer', 'true');
  await expect(page.getByTestId('harness-loading')).toHaveCount(0);
  await expect(page.getByTestId('xlsx-loading')).toHaveCount(0);
  const layout = await page.evaluate(() => {
    const height = (id: string) => document.querySelector(`[data-testid="${id}"]`)?.getBoundingClientRect().height ?? 0;
    const canvas = document.querySelector<HTMLCanvasElement>('[data-paint-source="worker"]');
    return { parent: height('harness-fixed-parent'), toolbar: height('xlsx-toolbar'), workspace: height('xlsx-workspace'),
      tabs: height('xlsx-sheet-tabs'), canvas: canvas ? [canvas.width, canvas.height] : null };
  });
  expect(layout.parent).toBe(600);
  expect(layout.workspace).toBeGreaterThan(0);
  expect(Math.abs(layout.workspace - (layout.parent - layout.toolbar - layout.tabs))).toBeLessThan(1);
  expect(layout.canvas).not.toBeNull();
  expect(layout.canvas).not.toEqual([300, 150]);
  expect(Math.min(...layout.canvas!)).toBeGreaterThan(0);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.peerless!.failure())).toBeNull();
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('a loading layer stays on the workspace when the host style makes the editor root static', async ({ page }) => {
  await page.goto('/xlsx-worker-editor.html?asyncApi=1&fixedIndicator=1&staticRoot=1');
  await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
  const harness = page.locator('#worker-editor-root');
  await expect(harness).toHaveAttribute('data-indicator-in-layer', 'true');
  expect(await page.getByRole('application').evaluate((element) => element.style.position)).toBe('static');
  expect(await page.getByTestId('harness-host-panel').evaluate((element) => element.getBoundingClientRect().height)).toBe(800);
  const anchor = JSON.parse(await harness.getAttribute('data-layer-anchor') ?? 'null') as
    { inside: boolean; layer: number[]; editor: number[]; workspace: number[] } | null;
  expect(anchor).not.toBeNull();
  expect(anchor!.inside).toBe(true);
  expect(Math.abs(anchor!.editor[3]! - 600)).toBeLessThan(1);
  expect(anchor!.workspace[3]).toBeGreaterThan(0);
  anchor!.layer.forEach((value, index) => expect(Math.abs(value - anchor!.workspace[index]!)).toBeLessThan(1));
  await expect(page.getByTestId('xlsx-loading')).toHaveCount(0);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('a host grid style on the editor root lays out the editor alike with and without an indicator while the file opens and once it has loaded', async ({ page }) => {
  const measure = (ids: string[]) => page.evaluate((testIds) => {
    const root = document.querySelector<HTMLElement>('[role="application"]')!;
    const parts = testIds.map((id) => document.querySelector<HTMLElement>(`[data-testid="${id}"]`)!);
    return {
      held: window.__xlsxWorkerEditor.openHeld(),
      readyCount: window.__xlsxWorkerEditor.readyCount(),
      indicator: document.querySelector('[data-testid="harness-loading"]') !== null,
      layer: document.querySelector('[data-testid="xlsx-loading"]') !== null,
      shape: {
        style: [root.style.position, root.style.display, root.style.gap],
        direct: parts.map((part) => part.parentElement === root),
        boxes: [root, ...parts].map((part) => {
          const { top, bottom, left, right } = part.getBoundingClientRect();
          return [top, bottom, left, right];
        }),
      },
    };
  }, ids);
  const opening = async (query: string) => {
    await page.goto(`/xlsx-worker-editor.html?asyncApi=1&gridRoot=1&holdOpen=1${query}`);
    await page.waitForFunction(() => '__xlsxWorkerEditor' in window);
    await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.openHeld())).toBe(true);
    await expect(page.getByTestId('xlsx-workspace')).toHaveCount(1);
    await expect(page.getByTestId('xlsx-toolbar')).toHaveCount(1);
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    return measure(['xlsx-toolbar', 'xlsx-workspace']);
  };
  const loaded = async () => {
    await page.evaluate(() => window.__xlsxWorkerEditor.releaseOpen());
    await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.ready);
    await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
    await expect(page.getByTestId('xlsx-loading')).toHaveCount(0);
    return measure(['xlsx-toolbar', 'xlsx-workspace', 'xlsx-sheet-tabs']);
  };
  const gap = (boxes: number[][]) => boxes[2]![0]! - boxes[1]![1]!;
  const plainOpening = await opening('');
  expect(plainOpening.held).toBe(true);
  expect(plainOpening.readyCount).toBe(0);
  expect(plainOpening.indicator).toBe(false);
  expect(plainOpening.layer).toBe(false);
  expect(plainOpening.shape.style).toEqual(['static', 'grid', '8px']);
  expect(plainOpening.shape.direct).toEqual([true, true]);
  expect(Math.abs(gap(plainOpening.shape.boxes) - 8)).toBeLessThan(0.5);
  const plainLoaded = await loaded();
  const indicatedOpening = await opening('&fixedIndicator=1');
  expect(indicatedOpening.held).toBe(true);
  expect(indicatedOpening.readyCount).toBe(0);
  expect(indicatedOpening.indicator).toBe(true);
  expect(indicatedOpening.shape).toEqual(plainOpening.shape);
  expect(Math.abs(gap(indicatedOpening.shape.boxes) - 8)).toBeLessThan(0.5);
  expect(indicatedOpening.layer).toBe(true);
  const indicatedLoaded = await loaded();
  await expect(page.locator('#worker-editor-root')).toHaveAttribute('data-indicator-in-layer', 'true');
  expect(plainLoaded.shape.style).toEqual(['static', 'grid', '8px']);
  expect(plainLoaded.shape.direct).toEqual([true, true, true]);
  expect(indicatedLoaded.indicator).toBe(false);
  expect(indicatedLoaded.layer).toBe(false);
  expect(indicatedLoaded.shape).toEqual(plainLoaded.shape);
  expect(Math.abs(gap(plainLoaded.shape.boxes) - 8)).toBeLessThan(0.5);
  const workspace = plainLoaded.shape.boxes[2]!;
  expect(workspace[1]! - workspace[0]!).toBeGreaterThan(0);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('hybrid control still creates a main-thread engine', async ({ page }) => {
  await open(page, '');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.mainThreadEngines())).toBeGreaterThan(0);
  expect(await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.cell())).toBe('initial');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('autosave leaves the next cell draft cancellable', async ({ page }) => {
  await page.clock.install();
  await open(page, 'asyncApi=1&autosave=1');
  await page.clock.pauseAt(await page.evaluate(() => Date.now() + 1_000));
  const saves = () => page.evaluate(() => window.__xlsxWorkerEditor.saves.length);
  const scroll = page.getByTestId('xlsx-scroll');
  const input = page.getByTestId('xlsx-cell-editor');
  await scroll.press('a');
  await input.press('Enter');
  await expect.poll(() => cells(page)).toEqual([['a']]);
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A2');
  await scroll.press('x');
  await expect(input).toHaveValue('x');
  await page.clock.fastForward(2_001);
  await expect(input).toBeFocused();
  await expect(input).toHaveValue('x');
  expect(await saves()).toBe(0);
  await input.press('Escape');
  await expect(input).toHaveCount(0);
  expect(await cells(page, 'A2')).toEqual([['']]);
  await page.clock.fastForward(2_001);
  await expect.poll(saves).toBe(1);
  await scroll.press('b');
  await input.press('Enter');
  await expect.poll(() => cells(page, 'A2')).toEqual([['b']]);
  await page.clock.fastForward(2_001);
  await expect.poll(saves).toBe(2);
});

test('peer-less typing commits the cell and formula bar before navigation', async ({ page }) => {
  await open(page);
  await edit(page, 'worker edit', 'Tab');
  await expect.poll(() => cells(page)).toEqual([['worker edit']]);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('worker edit');
  await selection(page, 0, 1);
  const formula = page.getByTestId('xlsx-formula-input');
  await formula.fill('=24');
  await formula.press('Enter');
  await expect.poll(() => cells(page, 'B1')).toEqual([['=24']]);
  await selection(page, 1, 1);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('24');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

for (const route of ['select', 'execCommand', 'none'] as const) {
  test(`peer-less ${
    route === 'none' ? 'typing without selection appends to' : `native select-all via ${route} replaces`
  } a delayed prefill`, async ({ page }) => {
    await open(page);
    await expect(page.getByTestId('xlsx-formula-input')).toHaveValue('initial');
    await page.evaluate(() => window.__xlsxWorkerEditor.holdCellInputs());
    await page.getByTestId('xlsx-scroll').focus();
    await page.getByTestId('xlsx-scroll').press('F2');
    const input = page.getByTestId('xlsx-cell-editor');
    await expect(input).toBeFocused();
    await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.heldCellInputs())).toBeGreaterThan(0);
    await input.evaluate((element, route) => {
      if (route === 'select') (element as HTMLInputElement).select();
      else if (route === 'execCommand') document.execCommand('selectAll');
    }, route);
    await input.pressSequentially('replacement');
    await page.evaluate(async () => {
      await new Promise((resolve) => setTimeout(resolve, 1000));
      window.__xlsxWorkerEditor.releaseCellInputs();
    });
    await expect(input).not.toHaveValue('');
    await expect(input).not.toHaveValue('initial');
    const expected = route === 'none' ? 'initialreplacement' : 'replacement';
    expect(await input.inputValue()).toBe(expected);
    await input.press('Enter');
    await expect.poll(() => cells(page)).toEqual([[expected]]);
    expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
  });
}

for (const route of ['keyboard', 'native', 'paste', 'unicode'] as const) {
  test(`peer-less uncached pending prefill keeps native input for ${route}`, async ({ page, context }) => {
    await open(page);
    await expect(page.getByTestId('xlsx-formula-input')).toHaveValue('initial');
    await page.evaluate(() => window.__xlsxWorkerEditor.holdCellInputs());
    const scroll = page.getByTestId('xlsx-scroll');
    await scroll.focus();
    await scroll.press('ArrowRight');
    await selection(page, 0, 1);
    await scroll.press('F2');
    const input = page.getByTestId('xlsx-cell-editor');
    await expect(input).toBeFocused();
    await expect(input).toHaveValue('');
    await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.heldCellInputs())).toBeGreaterThan(0);
    if (route === 'keyboard') await input.press('ControlOrMeta+A');
    if (route === 'native') await input.evaluate((element) => (element as HTMLInputElement).select());
    if (route === 'paste') {
      await context.grantPermissions(['clipboard-read', 'clipboard-write']);
      await pinnedEvaluate(page, () => navigator.clipboard.writeText('replacement'));
      await input.press('ControlOrMeta+v');
    } else if (route === 'unicode') await page.keyboard.insertText('😀');
    else await input.pressSequentially('replacement');
    await page.evaluate(async () => {
      await new Promise((resolve) => setTimeout(resolve, 1000));
      window.__xlsxWorkerEditor.releaseCellInputs();
    });
    const expected = route === 'keyboard' ? 'replacement' : route === 'unicode' ? '1😀' : '1replacement';
    await expect(input).toHaveValue(expected);
    await input.press('Enter');
    await expect.poll(() => cells(page, 'B1')).toEqual([[expected]]);
  });
}

for (const release of ['F2', 'select all', 'Delete', 'typing'] as const) {
  test(`peer-less F2 keeps the edit keys when its held seed arrives after ${release}`, async ({ page }) => {
    await open(page);
    const text = 'held edit';
    const releaseAfter = async (step: typeof release) => {
      if (step !== release) return;
      expect(await page.evaluate(() => window.__xlsxWorkerEditor.heldCellInputs())).toBeGreaterThan(0);
      await page.evaluate(() => window.__xlsxWorkerEditor.releaseCellInputs());
    };
    await page.evaluate(() => window.__xlsxWorkerEditor.holdCellInputs());
    const scroll = page.getByTestId('xlsx-scroll');
    await scroll.focus();
    await scroll.press('F2');
    const input = page.getByTestId('xlsx-cell-editor');
    await expect(input).toBeFocused();
    await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.heldCellInputs())).toBeGreaterThan(0);
    await releaseAfter('F2');
    await input.press('ControlOrMeta+A');
    await releaseAfter('select all');
    await input.press('Delete');
    await releaseAfter('Delete');
    await input.pressSequentially(text);
    await releaseAfter('typing');
    await expect(input).toHaveValue(text);
    expect(await input.evaluate((element) => (element as HTMLInputElement).selectionStart)).toBe(text.length);
    await input.press('Enter');
    await expect(input).toHaveCount(0);
    await expect.poll(() => cells(page)).toEqual([[text]]);
    expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
  });
}

test('peer-less keyboard navigation and sheet tabs update the selection and canvas', async ({ page }) => {
  await open(page);
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('ArrowRight');
  await selection(page, 0, 1);
  await scroll.press('ArrowDown');
  await selection(page, 1, 1);
  await scroll.press('ArrowLeft');
  await selection(page, 1, 0);
  await page.getByRole('tab', { name: 'Other' }).click();
  await selection(page, 0, 0, 1);
  await expect(page.getByRole('tab', { name: 'Other' })).toHaveAttribute('aria-selected', 'true');
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('other');
  await page.getByRole('tab', { name: 'Sheet', exact: true }).click();
  await selection(page, 1, 0);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('peer-less undo and redo restore cell inputs and painted values', async ({ page }) => {
  await open(page);
  await edit(page, 'history value');
  await expect.poll(() => cells(page)).toEqual([['history value']]);
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('ControlOrMeta+z');
  await expect.poll(() => cells(page)).toEqual([['initial']]);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('initial');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).not.toContain('history value');
  await scroll.press('ControlOrMeta+Shift+z');
  await expect.poll(() => cells(page)).toEqual([['history value']]);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('history value');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('peer-less clipboard pastes, copies and cuts a rectangular range', async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await open(page);
  const text = 'paste one\tpaste two\r\npaste three\tpaste four';
  await pinnedEvaluate(page, (value) => navigator.clipboard.writeText(value), text);
  const scroll = page.getByTestId('xlsx-scroll');
  await scroll.focus();
  await scroll.press('ControlOrMeta+v');
  await expect.poll(() => cells(page, 'A1:B2')).toEqual([['paste one', 'paste two'], ['paste three', 'paste four']]);
  await expect.poll(() => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.selection())).toMatchObject({
    cells: { anchor: { row: 0, col: 0 }, focus: { row: 1, col: 1 } },
  });
  await pinnedEvaluate(page, () => navigator.clipboard.writeText('copy sentinel'));
  await scroll.press('ControlOrMeta+c');
  await expect.poll(() => pinnedEvaluate(page, () => navigator.clipboard.readText())).toBe(text);
  expect(await cells(page, 'A1:B2')).toEqual([['paste one', 'paste two'], ['paste three', 'paste four']]);
  await pinnedEvaluate(page, () => navigator.clipboard.writeText('cut sentinel'));
  await scroll.press('ControlOrMeta+x');
  await expect.poll(() => pinnedEvaluate(page, () => navigator.clipboard.readText())).toBe(text);
  await expect.poll(() => cells(page, 'A1:B2')).toEqual([['', ''], ['', '']]);
  await scroll.press('ControlOrMeta+z');
  await expect.poll(() => cells(page, 'A1:B2')).toEqual([['paste one', 'paste two'], ['paste three', 'paste four']]);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('peer-less plugin reads, edits and navigation survive save and reopen', async ({ page }) => {
  await open(page);
  await edit(page, 'saved edit');
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.pluginRoutes());
  await expect.poll(() => cells(page, 'A4')).toEqual([['plugin']]);
  await selection(page, 0, 0);
  const generation = await page.evaluate(() => window.__xlsxWorkerEditor.generation());
  expect(await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.saveAndReopen())).toBeGreaterThan(0);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.generation())).toBeGreaterThan(generation);
  expect(await cells(page)).toEqual([['saved edit']]);
  expect(await cells(page, 'A4')).toEqual([['plugin']]);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('saved edit');
  await edit(page, 'reopened edit');
  await expect.poll(() => cells(page)).toEqual([['reopened edit']]);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('peer-less recovery replays edits in a new worker after termination', async ({ page }) => {
  await open(page);
  await edit(page, 'recovered edit');
  await expect.poll(() => cells(page)).toEqual([['recovered edit']]);
  await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.pluginRoutes());
  await expect.poll(() => cells(page, 'A4')).toEqual([['plugin']]);
  const workers = await page.evaluate(() => window.__xlsxWorkerEditor.peerless!.workerCount());
  await page.evaluate(() => window.__xlsxWorkerEditor.fail());
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.peerless!.failure())).toContain('Browser worker failure');
  await expect(page.getByTestId('xlsx-error')).toBeVisible();
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toHaveLength(1);
  expect(await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.recoverAndReopen())).toBeGreaterThan(0);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.peerless!.workerCount())).toBeGreaterThan(workers);
  await expect(page.getByTestId('xlsx-error')).toHaveCount(0);
  expect(await cells(page)).toEqual([['recovered edit']]);
  expect(await cells(page, 'A4')).toEqual([['plugin']]);
  await expect.poll(() => page.evaluate(() => window.__xlsxWorkerEditor.paintedTexts())).toContain('recovered edit');
  await edit(page, 'after recovery');
  await expect.poll(() => cells(page)).toEqual([['after recovery']]);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toHaveLength(1);
});

test('a long session comes back from its checkpoint and the edits since', async ({ page }) => {
  await open(page);
  const checkpoint = () => pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.checkpoint());
  const values = Array.from({ length: 70 }, (_, row) => `edit ${row + 1}`);
  await page.getByTestId('xlsx-scroll').focus();
  for (const value of values) {
    await page.keyboard.type(value);
    await page.keyboard.press('Enter');
  }
  await expect.poll(() => cells(page, 'A1:A70')).toEqual(values.map((value) => [value]));
  await expect.poll(async () => (await checkpoint()).throughSeq).toBeGreaterThanOrEqual(64);
  await page.keyboard.type('since');
  await page.keyboard.press('Enter');
  await expect.poll(() => cells(page, 'A71')).toEqual([['since']]);
  expect((await checkpoint()).retainedCommands).toBeGreaterThan(0);
  await page.evaluate(() => window.__xlsxWorkerEditor.fail());
  await expect(page.getByTestId('xlsx-error')).toBeVisible();
  expect(await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.recoverAndReopen())).toBeGreaterThan(0);
  expect(await cells(page, 'A1:A71')).toEqual([...values, 'since'].map((value) => [value]));
  await edit(page, 'after recovery');
  await expect.poll(() => cells(page)).toEqual([['after recovery']]);
});

test('a stopped workbook is downloaded with its edits and the text not entered yet', async ({ page }, info) => {
  await open(page);
  await edit(page, 'kept');
  await expect.poll(() => cells(page)).toEqual([['kept']]);
  await selection(page, 1, 0);
  await page.getByTestId('xlsx-scroll').focus();
  await page.keyboard.type('left open');
  await expect(page.getByTestId('xlsx-cell-editor')).toHaveValue('left open');
  await page.evaluate(() => window.__xlsxWorkerEditor.fail());
  const banner = page.getByTestId('xlsx-error');
  await expect(banner).toContainText('Download the recovered workbook to keep your changes.');
  const downloading = page.waitForEvent('download');
  await banner.getByRole('button', { name: 'Download recovered workbook', exact: true }).click();
  const recovered = info.outputPath('recovered.xlsx');
  await (await downloading).saveAs(recovered);
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(await readFile(recovered));
  const texts = (await Promise.all(Object.values(zip.files).filter(({ name }) => name.endsWith('.xml'))
    .map((entry) => entry.async('string')))).join('\n');
  expect(texts).toContain('kept');
  expect(texts).toContain('left open');
  await expect(banner).not.toContainText('may be missing');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toHaveLength(1);
});

test('a workbook nobody edited stops without a download', async ({ page }) => {
  await open(page);
  await page.getByTestId('xlsx-scroll').focus();
  await page.keyboard.press('ArrowDown');
  await selection(page, 1, 0);
  await page.evaluate(() => window.__xlsxWorkerEditor.fail());
  await expect(page.getByTestId('xlsx-error')).toContainText('Reopen the workbook to keep editing.');
  await expect(page.getByTestId('xlsx-error').getByRole('button')).toHaveCount(0);
});

test('autosave retries an undelivered workbook when the host restores onSave', async ({ page }) => {
  await page.clock.install();
  await open(page, 'asyncApi=1&dropOnSave=1');
  const states = () => page.evaluate(() => window.__xlsxWorkerEditor.saveStates);
  await edit(page, 'autosaved');
  await expect.poll(states).toEqual(['idle', 'dirty']);
  await page.clock.fastForward(30_000);
  await expect.poll(states).toEqual(['idle', 'dirty', 'saving', 'dirty']);
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.saves.length)).toBe(0);

  await page.evaluate(() => window.__xlsxWorkerEditor.restoreOnSave());
  await page.clock.fastForward(1);
  await expect.poll(states).toEqual(['idle', 'dirty', 'saving', 'dirty', 'saving', 'saved']);
  const saves = await page.evaluate(() => window.__xlsxWorkerEditor.saves);
  expect(saves).toHaveLength(1);
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(new Uint8Array(saves[0]!));
  expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('autosaved');
  expect(await page.evaluate(() => window.__xlsxWorkerEditor.errors)).toEqual([]);
});

test('onReady host methods commit drafts and save edited workbook bytes', async ({ page }) => {
  const downloads: string[] = [];
  page.on('download', (download) => downloads.push(download.suggestedFilename()));
  await open(page);
  const initial = await pinnedEvaluate(page, async () => {
    const api = window.__xlsxWorkerEditor.peerless!.editor;
    return { version: await api.version(), cells: await api.readCells({ ranges: [{
      sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' },
    }] }) };
  });
  expect(initial.version).toBeTruthy();
  expect(initial.cells).toMatchObject({ ok: true });
  await page.getByTestId('xlsx-scroll').focus();
  await page.getByTestId('xlsx-scroll').press('F2');
  await page.getByTestId('xlsx-cell-editor').fill('pending host draft');
  const draft = await pinnedEvaluate(page, () => window.__xlsxWorkerEditor.peerless!.editor.readCells({
    ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }],
  }));
  expect(JSON.stringify(draft)).toContain('pending host draft');
  const result = await pinnedEvaluate(page, async () => {
    const api = window.__xlsxWorkerEditor.peerless!.editor;
    const applied = await api.applyEdits({ expectVersion: await api.version(), steps: [{ op: 'setCellInputs',
      target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }, inputs: [['host batch text']] }] });
    const found = await api.findText({ text: 'host batch text' });
    const bytes = await api.save();
    return { applied, found, bytes: Array.from(bytes), saved: window.__xlsxWorkerEditor.saves.at(-1)?.length };
  });
  expect(result.applied).toMatchObject({ ok: true });
  expect(JSON.stringify(result.found)).toContain('host batch text');
  expect(result.saved).toBe(result.bytes.length);
  expect(downloads).toEqual([]);
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(new Uint8Array(result.bytes));
  expect(await zip.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('host batch text');
});
