import { resolve } from 'node:path';
import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';
import { inputReady, slideCanvas } from '../pptx-async-helpers';

declare global {
  interface Window { __hiddenEditor: { ready: number; errors: string[]; saves: number[][]; workers: number; order: string[]; hideOnEdit: boolean } }
}

const editors = {
  docx: {
    sample: 'betteroffice-demo.docx', original: 'Welcome to BetterOffice', commit: null,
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
    sample: 'showcase.xlsx', original: 'Q3 Sales Dashboard', commit: 'Enter',
    surface: (page: Page) => page.getByTestId('xlsx-scroll'),
    mirror: (page: Page) => page.getByRole('gridcell', { name: /^A1,/ }),
    async focus(page: Page) {
      await this.surface(page).click({ position: { x: 12, y: 12 } });
      await expect(page.locator('[data-testid="xlsx-scroll"]:focus, [data-testid="xlsx-keyboard-field"]:focus')).toHaveCount(1);
    },
  },
  pptx: {
    sample: 'betteroffice-demo.pptx', original: 'Office files,', commit: null,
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

type Format = keyof typeof editors;

/** Whether the canvas on screen holds a picture rather than one empty bitmap. */
const painted = (page: Page, format: Format) => page.evaluate((selector) => {
  const canvas = document.querySelector<HTMLCanvasElement>(selector);
  if (!canvas?.width || !canvas.height) return false;
  const empty = document.createElement('canvas');
  empty.width = canvas.width;
  empty.height = canvas.height;
  return canvas.toDataURL() !== empty.toDataURL();
}, { docx: 'canvas[data-page-index="0"]', xlsx: 'canvas[data-painted-sheet]', pptx: '[data-testid="pptx-slide-canvas"]' }[format]);

async function open(page: Page, format: Format, query = '') {
  await page.goto(`/hidden-editor.html?editor=${format}${query}`);
  await page.getByLabel('Choose file', { exact: true })
    .setInputFiles(resolve(import.meta.dirname, '../../../apps/demo/public', editors[format].sample));
  await expect.poll(() => page.evaluate(() => window.__hiddenEditor.ready), { timeout: 120_000 }).toBeGreaterThan(0);
  await expect(editors[format].mirror(page)).toContainText(editors[format].original);
}

async function savedText(page: Page) {
  const saved = await page.evaluate(() => window.__hiddenEditor.saves.at(-1));
  if (!saved) return '';
  const { files } = await JSZip.loadAsync(new Uint8Array(saved));
  return (await Promise.all(Object.values(files).filter(({ name }) => name.endsWith('.xml')).map((part) => part.async('string')))).join('');
}

async function type(page: Page, format: Format) {
  const editor = editors[format];
  await editor.focus(page);
  await page.keyboard.type('quartz');
  if (editor.commit) await page.keyboard.press(editor.commit);
  await expect(editor.mirror(page)).toContainText('quartz');
}

for (const format of ['docx', 'xlsx', 'pptx'] as const) {
  const editor = editors[format];

  for (const [how, query, panels] of [
    ['never', '', []], ['once', '', ['Comments']], ['twice, with autosave', '&autosave', ['Comments', 'History']],
    ['in StrictMode', '&strict', ['Comments']], ['in a shared document', '&shared', ['Comments']],
  ] as const) {
    test(`${format}: an editor that Suspense hides ${how} keeps the edits`, async ({ page }) => {
      await open(page, format, query);
      const before = await page.evaluate(() => window.__hiddenEditor.ready);
      await type(page, format);

      for (const name of panels) {
        await page.getByRole('button', { name: `Open ${name}`, exact: true }).click();
        await expect(page.getByText('Loading panel', { exact: true })).toBeVisible();
        await expect(page.getByText(`${name} panel`, { exact: true })).toBeVisible();
      }
      await page.waitForTimeout(4_000);
      const text = await editor.mirror(page).textContent({ timeout: 2_000 }).catch(() => 'NOTHING SHOWN');
      console.log(`HIDDEN ${format} ${how}: ready ${before} -> ${await page.evaluate(() => window.__hiddenEditor.ready)}, painted ${await painted(page, format)}, shows ${JSON.stringify(text?.slice(0, 50))}`);
      expect.soft(text).toContain('quartz');
      expect.soft(await painted(page, format)).toBe(true);

      const problems: string[] = [];
      const step = async (name: string, act: () => Promise<unknown>) => {
        try { await act(); } catch (error) { problems.push(`${name}: ${String(error).split('\n')[0]}`); }
      };
      await step('focus', () => editor.focus(page));
      await page.keyboard.press('ControlOrMeta+s');
      await step('save', () => expect.poll(() => page.evaluate(() => window.__hiddenEditor.saves.length), { timeout: 12_000 }).toBeGreaterThan(0));
      const file = await savedText(page);
      await step('focus again', () => editor.focus(page));
      await page.keyboard.type('basalt');
      if (editor.commit) await page.keyboard.press(editor.commit);
      await step('type again', () => expect(editor.mirror(page)).toContainText('basalt', { timeout: 12_000 }));
      const saves = await page.evaluate(() => window.__hiddenEditor.saves.length);
      await page.keyboard.press('ControlOrMeta+s');
      await step('save again', () => expect.poll(() => page.evaluate(() => window.__hiddenEditor.saves.length), { timeout: 12_000 }).toBeGreaterThan(saves));
      const second = await savedText(page);
      console.log(`AFTER ${format} ${how}: saves ${await page.evaluate(() => window.__hiddenEditor.saves.length)}, typed text in the file ${file.includes('quartz')}, what came after in the next file ${second.includes('basalt')}, problems ${JSON.stringify(problems)}, errors ${JSON.stringify(await page.evaluate(() => window.__hiddenEditor.errors))}`);
      expect.soft(file).toContain('quartz');
      expect.soft(second).toContain('basalt');
      expect.soft(problems).toEqual([]);
      expect(await page.evaluate(() => window.__hiddenEditor.errors)).toEqual([]);
    });
  }

  for (const hidden of [false, true]) {
    test(`${format}: an editor on the page's own thread saves the edits ${hidden ? 'after Suspense hid it' : 'when nothing hides it'}`, async ({ page }) => {
      await page.goto(`/hidden-editor.html?editor=${format}&page`);
      await page.getByLabel('Choose file', { exact: true })
        .setInputFiles(resolve(import.meta.dirname, '../../../apps/demo/public', editor.sample));
      await expect.poll(() => page.evaluate(() => window.__hiddenEditor.ready), { timeout: 120_000 }).toBeGreaterThan(0);
      const box = (await editor.surface(page).boundingBox())!;
      const [x, y] = { docx: [150, 150], xlsx: [12, 12], pptx: [box.width * 0.15, box.height * 0.24] }[format];
      await page.mouse[format === 'pptx' ? 'dblclick' : 'click'](box.x + x!, box.y + y!);
      await page.keyboard.type('quartz', { delay: 40 });
      if (editor.commit) await page.keyboard.press(editor.commit);
      await page.waitForTimeout(1_000);
      if (hidden) {
        await page.getByRole('button', { name: 'Open Comments', exact: true }).click();
        await expect(page.getByText('Comments panel', { exact: true })).toBeVisible();
        await page.waitForTimeout(1_000);
      }
      await page.mouse.click(box.x + x!, box.y + y!);
      await page.keyboard.press('ControlOrMeta+s');
      const saved = await expect.poll(() => page.evaluate(() => window.__hiddenEditor.saves.length), { timeout: 12_000 })
        .toBeGreaterThan(0).then(() => true, () => false);
      console.log(`OWN THREAD ${format} hidden ${hidden}: ready ${await page.evaluate(() => window.__hiddenEditor.ready)}, saved ${saved}, typed text in the file ${(await savedText(page)).includes('quartz')}, errors ${JSON.stringify(await page.evaluate(() => window.__hiddenEditor.errors))}`);
      expect(await savedText(page)).toContain('quartz');
      expect(await page.evaluate(() => window.__hiddenEditor.ready)).toBe(1);
    });
  }

  test(`${format}: autosave goes on while the editor is hidden`, async ({ page }) => {
    await open(page, format, '&autosave=2500&panel=20000');
    await type(page, format);
    const saves = () => page.evaluate(() => window.__hiddenEditor.saves.length);
    await expect.poll(saves).toBeGreaterThan(0);
    const before = await page.evaluate(() => {
      window.__hiddenEditor.hideOnEdit = true;
      return window.__hiddenEditor.saves.length;
    });
    await page.keyboard.type('x');
    if (editor.commit) await page.keyboard.press(editor.commit);
    await expect(page.getByText('Loading panel', { exact: true })).toBeVisible();
    await expect.poll(saves, { timeout: 15_000 }).toBeGreaterThan(before);
    await expect(page.getByText('Loading panel', { exact: true })).toBeVisible();
    expect(await savedText(page)).toContain('quartz');
    await expect(page.getByText('Comments panel', { exact: true })).toBeVisible();
    await expect(editor.mirror(page)).toContainText('quartz');
    expect(await saves()).toBe(before + 1);
  });

  test(`${format}: an editor that goes while a save is on its way leaves no worker behind`, async ({ page }) => {
    await open(page, format, '&close');
    await type(page, format);
    await page.keyboard.press('ControlOrMeta+s');
    await expect(editor.surface(page)).toHaveCount(0);
    await page.waitForTimeout(5_000);
    const { saves, errors, workers } = await page.evaluate(() => ({ saves: window.__hiddenEditor.saves.length,
      errors: window.__hiddenEditor.errors, workers: window.__hiddenEditor.workers }));
    console.log(`SAVE AND GO ${format}: saves ${saves}, typed text in it ${(await savedText(page)).includes('quartz')}, errors ${JSON.stringify(errors)}, workers left ${workers}`);
    expect(workers).toBe(0);
  });

  test(`${format}: another editor in the same commit takes over`, async ({ page }) => {
    await open(page, format);
    await type(page, format);
    const start = await page.evaluate(() => ({ ready: window.__hiddenEditor.ready, workers: window.__hiddenEditor.workers, order: window.__hiddenEditor.order.length }));
    await page.getByRole('button', { name: 'Another editor', exact: true }).click();
    await expect.poll(() => page.evaluate(() => window.__hiddenEditor.ready), { timeout: 60_000 }).toBe(start.ready + 1);
    await expect(editor.mirror(page)).toContainText(editor.original);
    await expect(editor.mirror(page)).not.toContainText('quartz');
    await expect.poll(() => page.evaluate(() => window.__hiddenEditor.workers), { timeout: 15_000 }).toBe(start.workers);
    console.log(`TAKE OVER ${format}: workers ${start.workers}, then ${(await page.evaluate((from) => window.__hiddenEditor.order.slice(from), start.order)).join(' ')}, errors ${JSON.stringify(await page.evaluate(() => window.__hiddenEditor.errors))}`);
  });

  test(`${format}: an editor opened and closed fifty times leaves no worker behind`, async ({ page }) => {
    test.setTimeout(300_000);
    await open(page, format);
    const toggle = page.getByRole('button', { name: 'Toggle editor', exact: true });
    for (let time = 0; time < 50; time++) {
      await toggle.click();
      await expect(editor.surface(page)).toHaveCount(0);
      if (time < 49) {
        const ready = await page.evaluate(() => window.__hiddenEditor.ready);
        await toggle.click();
        await expect.poll(() => page.evaluate(() => window.__hiddenEditor.ready), { timeout: 30_000 }).toBeGreaterThan(ready);
      }
    }
    await expect.poll(() => page.evaluate(() => window.__hiddenEditor.workers), { timeout: 15_000 }).toBe(0);
  });
}
