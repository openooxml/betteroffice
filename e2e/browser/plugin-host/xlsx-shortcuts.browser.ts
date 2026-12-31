import { test, expect, type Page } from 'playwright/test';
import { sheetKeyboard } from '../xlsx-keyboard';

type Probe = {
  issues: { code: string; id: string; chord?: string; other?: string }[];
  hostKeys: { key: string; prevented: boolean }[];
  pluginRuns: number;
  changes: number;
  version(): Promise<string>;
  load(shortcuts: unknown): Promise<void>;
  bold(): boolean | 'mixed' | null;
  italic(): boolean | 'mixed' | null;
};

const read = <T>(page: Page, pick: (probe: Probe) => T) =>
  page.evaluate((source) => new Function('probe', `return (${source})(probe)`)(
    (window as unknown as { __shortcuts: Probe }).__shortcuts), pick.toString()) as Promise<T>;

async function load(page: Page, mode: string, shortcuts: unknown) {
  await page.goto(`/xlsx-shortcuts.html?mode=${mode}`);
  await page.evaluate((map) => (window as unknown as { __shortcuts: Probe }).__shortcuts.load(map), shortcuts);
  const grid = page.getByTestId('xlsx-scroll');
  await expect(grid.locator('canvas').first()).toBeVisible({ timeout: 120_000 });
  await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1', { timeout: 60_000 });
  await expect.poll(() => read(page, (probe) => probe.bold()), { timeout: 60_000 }).not.toBeNull();
  return grid;
}

async function open(page: Page, mode: string, shortcuts: unknown) {
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
  const grid = await load(page, mode, shortcuts);
  await grid.focus();
  return grid;
}

for (const scenario of ['default', 'disabled', 'cancelled', 'key cancelled', 'outside selection']) {
  test(`xlsx keyboard paste after clicking a cell, ${scenario}`, async ({ page, context }) => {
    await context.grantPermissions(['clipboard-write']);
    if (scenario === 'cancelled') await page.addInitScript(() => {
      window.addEventListener('paste', (event) => event.preventDefault(), true);
    });
    await load(page, 'async', scenario === 'disabled' ? { paste: null } : {});
    await page.evaluate(() => navigator.clipboard.writeText('outside text'));
    await page.evaluate((mode) => {
      document.addEventListener('paste', (event) => { document.body.dataset.paste = String(event.defaultPrevented); });
      if (mode === 'key cancelled') document.addEventListener('keydown', (event) =>
        (event.ctrlKey || event.metaKey) && event.key === 'v' && event.preventDefault());
      if (mode !== 'outside selection' && mode !== 'key cancelled') return;
      const paragraph = document.createElement('p');
      paragraph.style.cssText = 'position:fixed;top:0;right:0';
      paragraph.textContent = 'page selection';
      paragraph.addEventListener('paste', () => { paragraph.dataset.pasted = 'true'; });
      document.body.append(paragraph);
      if (mode === 'outside selection') document.getSelection()!.selectAllChildren(paragraph);
    }, scenario);
    if (scenario === 'outside selection') expect(await page.evaluate(() => document.getSelection()?.toString())).toBe('page selection');
    const a1 = (await page.getByTestId('xlsx-selection').boundingBox())!;
    await page.mouse.click(a1.x + 8, a1.y + a1.height + 5);
    await expect(sheetKeyboard(page)).toHaveCount(1);
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A2');
    const version = () => read(page, (probe) => probe.version());
    const before = await version();
    await page.keyboard.press('ControlOrMeta+v');
    if (scenario === 'key cancelled') {
      expect(await version()).toBe(before);
      await expect(sheetKeyboard(page)).toHaveCount(1);
      await page.getByText('page selection').evaluate((p) => {
        const clipboardData = new DataTransfer();
        clipboardData.setData('text/plain', 'unrelated');
        p.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData }));
      });
      await expect(page.locator('p[data-pasted]')).toHaveCount(1);
    }
    if (scenario === 'disabled' || scenario === 'cancelled' || scenario === 'key cancelled') {
      await expect(page.locator('body')).toHaveAttribute('data-paste', String(scenario === 'cancelled'));
      expect(await version()).toBe(before);
      expect(await read(page, (probe) => probe.changes)).toBe(0);
    } else {
      await expect(page.getByTestId('xlsx-formula-input')).toHaveValue('outside text');
      expect(await version()).not.toBe(before);
      expect(await read(page, (probe) => probe.changes)).toBe(1);
      await expect(page.locator('p[data-pasted]')).toHaveCount(0);
    }
  });
}

const cellMenu = (page: Page) => page.getByRole('menu', { name: 'Cell menu', exact: true });

for (const mode of ['async', 'legacy', 'legacy-worker']) {
  test.describe(`xlsx host shortcuts, ${mode}`, () => {
    test('moving bold frees its chord for another command', async ({ page }) => {
      const grid = await open(page, mode, { bold: 'Mod+Alt+B', italic: 'Mod+B' });
      expect(await read(page, (probe) => probe.issues)).toEqual([]);
      const italic = await read(page, (probe) => probe.italic());
      const bold = await read(page, (probe) => probe.bold());
      await grid.press('Control+B');
      await expect.poll(() => read(page, (probe) => probe.italic())).toBe(!italic);
      expect(await read(page, (probe) => probe.bold())).toBe(bold);
      await grid.press('Control+Alt+B');
      await expect.poll(() => read(page, (probe) => probe.bold())).toBe(!bold);
      const button = page.getByRole('button', { name: 'Bold', exact: true }).first();
      await expect(button).toHaveAttribute('title', /Ctrl\+Alt\+B/);
      await expect(button).toHaveAttribute('aria-keyshortcuts', 'Control+Alt+B');
    });

    test('a disabled chord passes through to the host', async ({ page }) => {
      const grid = await open(page, mode, { bold: null });
      const bold = await read(page, (probe) => probe.bold());
      await grid.press('Control+B');
      await page.waitForTimeout(300);
      expect(await read(page, (probe) => probe.bold())).toBe(bold);
      expect((await read(page, (probe) => probe.hostKeys)).at(-1)).toEqual({ key: 'b', prevented: false });
      await expect(page.getByRole('button', { name: 'Bold', exact: true }).first()).not.toHaveAttribute('aria-keyshortcuts');
    });

    test('a remapped paste leaves the old chord to the host and shows in the cell menu', async ({ page }) => {
      const grid = await open(page, mode, { paste: 'Mod+Alt+V', copy: null });
      await page.evaluate(() => navigator.clipboard.writeText('RICH'));
      const before = await page.getByTestId('xlsx-formula-input').inputValue();
      await grid.press('Control+V');
      await page.waitForTimeout(400);
      await expect(page.getByTestId('xlsx-formula-input')).toHaveValue(before);
      expect((await read(page, (probe) => probe.hostKeys)).at(-1)).toEqual({ key: 'v', prevented: false });
      await grid.press('Control+Alt+V');
      await expect(page.getByTestId('xlsx-formula-input')).toHaveValue('RICH');
      if (mode !== 'async') return;
      await grid.press('Shift+F10');
      const menu = cellMenu(page);
      await expect(menu).toBeVisible();
      const paste = menu.getByRole('menuitem', { name: 'Paste', exact: true });
      await expect(paste).toContainText('Ctrl+Alt+V');
      await expect(paste).toHaveAttribute('aria-keyshortcuts', 'Control+Alt+V');
      await expect(menu.getByRole('menuitem', { name: 'Copy', exact: true })).not.toContainText('Ctrl');
    });

    test('a released chord reaches the host from the cell editor and chrome', async ({ page }) => {
      const grid = await open(page, mode, { save: null, copy: 'Mod+Alt+C' });
      await grid.press('x');
      const editor = page.getByTestId('xlsx-cell-editor');
      await expect(editor).toBeFocused();
      await editor.press('Control+S');
      expect((await read(page, (probe) => probe.hostKeys)).at(-1)).toEqual({ key: 's', prevented: false });
      await editor.press('Escape');
      await page.getByRole('button', { name: 'Bold', exact: true }).first().focus();
      await page.keyboard.press('Control+Alt+C');
      const last = (await read(page, (probe) => probe.hostKeys)).at(-1);
      expect(last?.key).toBe('c');
      if (mode !== 'async') expect(last?.prevented).toBe(false);
    });

    test('refused entries are reported and plugin chords follow the map', async ({ page }) => {
      const grid = await open(page, mode, {
        bold: 'Mod+ArrowLeft',
        nope: 'Mod+J',
        'plugin:acme.keys/run': 'Mod+Alt+K',
      });
      expect((await read(page, (probe) => probe.issues)).map(({ code, id }) => [code, id])).toEqual([
        ['reserved-chord', 'bold'],
        ['unknown-id', 'nope'],
      ]);
      await grid.press('Control+Shift+K');
      await page.waitForTimeout(300);
      expect(await read(page, (probe) => probe.pluginRuns)).toBe(0);
      await grid.press('Control+Alt+K');
      await expect.poll(() => read(page, (probe) => probe.pluginRuns)).toBe(1);
    });
  });
}
