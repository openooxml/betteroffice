import { resolve } from 'node:path';
import { expect, test, type Page } from 'playwright/test';
import { inputReady, slideCanvas } from '../pptx-async-helpers';
import { sheetKeyboard } from '../xlsx-keyboard';

declare global {
  interface Window {
    __editorFile: {
      ready: number;
      errors: { message: string; name: string; args: number; recoverable?: boolean }[];
      saves: number[][];
      nextRead: 'wait' | 'reject' | null;
      releases: (() => void)[];
      failSave: boolean;
    };
  }
}

const editors = {
  docx: {
    sample: 'betteroffice-demo.docx', prompt: 'No document loaded', original: 'Welcome to BetterOffice', commit: null,
    surface: (page: Page) => page.locator('canvas[data-page-index="0"]'),
    mirror: (page: Page) => page.locator('.canvas-page-mirror').first(),
    async focus(page: Page) {
      const box = (await this.surface(page).boundingBox())!;
      await page.mouse.click(box.x + 150, box.y + 150);
      await expect(page.locator('.paged-editor__input')).toBeFocused();
      await page.keyboard.press('ControlOrMeta+Home');
    },
  },
  xlsx: {
    sample: 'showcase.xlsx', prompt: 'Open an XLSX file', original: 'Q3 Sales Dashboard', commit: 'Enter',
    surface: (page: Page) => page.getByTestId('xlsx-scroll'),
    mirror: (page: Page) => page.getByRole('gridcell', { name: /^A1,/ }),
    async focus(page: Page) {
      await this.surface(page).click({ position: { x: 12, y: 12 } });
      await expect(sheetKeyboard(page)).toHaveCount(1);
    },
  },
  pptx: {
    sample: 'betteroffice-demo.pptx', prompt: 'Open a PPTX file', original: 'Office files,', commit: null,
    surface: slideCanvas,
    mirror: (page: Page) => page.getByTestId('pptx-slide-mirror'),
    async focus(page: Page) {
      await inputReady(page);
      const box = (await slideCanvas(page).boundingBox())!;
      await page.mouse.click(box.x + box.width * 0.15, box.y + box.height * 0.24);
      await expect(page.getByRole('textbox', { name: 'Slide text' })).toBeFocused();
    },
  },
};

for (const format of ['docx', 'xlsx', 'pptx'] as const) {
  const editor = editors[format];
  const sample = resolve(import.meta.dirname, '../../../apps/demo/public', editor.sample);
  const picker = (page: Page) => page.getByLabel('Choose file', { exact: true });
  const ready = (page: Page) => page.evaluate(() => window.__editorFile.ready);
  const errors = (page: Page) => page.evaluate(() => window.__editorFile.errors);

  async function opened(page: Page, count: number, text = editor.original) {
    await expect.poll(() => ready(page), { timeout: 120_000 }).toBe(count);
    await expect(page.getByText('Reading file…', { exact: true })).toBeHidden();
    await expect(editor.surface(page)).toBeVisible();
    await expect(editor.mirror(page)).toContainText(text);
  }

  async function editAndSave(page: Page, word: string) {
    await editor.focus(page);
    await page.keyboard.type(word);
    if (editor.commit) await page.keyboard.press(editor.commit);
    await expect(editor.mirror(page)).toContainText(word);
    await page.keyboard.press('ControlOrMeta+s');
    await expect.poll(() => page.evaluate(() => window.__editorFile.saves.length)).toBe(1);
    const buffer = Buffer.from(await page.evaluate(() => window.__editorFile.saves[0]!));
    expect(buffer.length).toBeGreaterThan(0);
    return { name: `saved.${format}`, mimeType: 'application/octet-stream', buffer };
  }

  test(`${format}: opens a picked File, reopens saved edits and ignores a late read`, async ({ page }) => {
    await page.goto(`/editor-file.html?editor=${format}`);
    await expect(page.getByText(editor.prompt, { exact: true })).toBeVisible();
    expect(await ready(page)).toBe(0);
    expect(await errors(page)).toEqual([]);
    await picker(page).setInputFiles(sample);
    await opened(page, 1);
    const saved = await editAndSave(page, 'quartz');
    await picker(page).setInputFiles(saved);
    await opened(page, 2, 'quartz');

    async function slow(file: string | typeof saved, count: number) {
      const index = await page.evaluate(() => {
        window.__editorFile.nextRead = 'wait';
        return window.__editorFile.releases.length;
      });
      await picker(page).setInputFiles(file);
      await page.waitForFunction((i) => !!window.__editorFile.releases[i], index);
      await expect(page.getByText('Reading file…', { exact: true })).toBeVisible();
      await expect(editor.surface(page)).toBeHidden();
      expect(await ready(page)).toBe(count);
      return () => page.evaluate((i) => window.__editorFile.releases[i]!(), index);
    }
    const release = await slow(sample, 2);
    await release();
    await opened(page, 3);
    await expect(editor.mirror(page)).not.toContainText('quartz');

    const first = await slow(sample, 3);
    const second = await slow(saved, 3);
    await second();
    await opened(page, 4, 'quartz');
    await first();
    await page.evaluate(() => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    await opened(page, 4, 'quartz');
    expect(await errors(page)).toEqual([]);
  });

  test(`${format}: reports a failed read once and keeps editing after a failed save request`, async ({ page }) => {
    await page.goto(`/editor-file.html?editor=${format}`);
    await expect(page.getByText(editor.prompt, { exact: true })).toBeVisible();
    await page.evaluate(() => { window.__editorFile.nextRead = 'reject'; });
    await picker(page).setInputFiles(sample);
    const failure = page.getByText(/^Couldn't open this (document|workbook|presentation)$/);
    await expect(failure).toBeVisible();
    const readError = { message: 'Cannot read file', name: 'NotReadableError', args: 1 };
    await expect.poll(() => errors(page)).toEqual([readError]);
    expect(await ready(page)).toBe(0);
    await picker(page).setInputFiles(sample);
    await opened(page, 1);
    await expect(failure).toBeHidden();

    await editor.focus(page);
    await page.evaluate(() => { window.__editorFile.failSave = true; });
    await page.keyboard.press('ControlOrMeta+s');
    const saveError = { message: 'Save request failed', name: 'Error', args: 2, recoverable: true };
    await expect.poll(() => errors(page)).toEqual([readError, saveError]);
    expect(await page.evaluate(() => window.__editorFile.saves.length)).toBe(0);
    await picker(page).setInputFiles(await editAndSave(page, 'kept'));
    await opened(page, 2, 'kept');
    expect(await errors(page)).toEqual([readError, saveError]);
  });
}
