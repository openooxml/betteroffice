import { expect, test, type Page } from 'playwright/test';
import { resolve } from 'node:path';
import { inputReady } from './pptx-async-helpers';

const formats = ['pptx', 'docx', 'xlsx'] as const;
type Format = typeof formats[number];

const fixtures = {
  pptx: 'betteroffice-demo.pptx',
  docx: 'betteroffice-demo.docx',
  xlsx: 'showcase.xlsx',
};
const canvases = {
  pptx: '[data-testid="pptx-slide-canvas"]',
  docx: '[data-docx-worker-editor] canvas[data-page-index]',
  xlsx: '[data-testid="xlsx-scroll"] canvas',
};
const phone = { width: 390, height: 844 };

test.setTimeout(60_000);

async function open(page: Page, format: Format) {
  await page.goto('/?format=' + format);
  await page.locator('input[type=file]').last().setInputFiles(
    resolve(import.meta.dirname, '../../apps/demo/public', fixtures[format]),
  );
  await expect(page.locator(canvases[format]).first()).toBeVisible({ timeout: 30_000 });
  await expect(page.locator('.title-actions').getByRole('button', { name: 'Save', exact: true })).toBeEnabled();
  await expect(page.locator('.notice, [data-testid$="-error"]')).toHaveCount(0);
  if (format === 'pptx') await inputReady(page);
  if (format === 'docx') await expect(page.locator('.canvas-page-mirror').first()).toContainText(/\S/);
  if (format === 'xlsx') {
    await expect(page.getByTestId('xlsx-name-box')).toHaveValue('A1');
    await expect(page.getByTestId('xlsx-selection')).toBeVisible();
  }
  await page.evaluate(() => document.fonts.ready.then(() => undefined));
}

test.describe('titlebar on a phone', () => {
  test.use({ viewport: phone, isMobile: true, hasTouch: true, deviceScaleFactor: 3 });

  for (const format of formats) {
    test(`${format}: titlebar fits at phone widths`, async ({ page }) => {
      await open(page, format);
      const controls = page.locator('.titlebar .brand:visible, .titlebar .title-actions button:visible');
      for (const width of [390, 360, 320]) {
        await test.step(`${width}px wide`, async () => {
          await page.setViewportSize({ width, height: phone.height });
          await expect(controls).toHaveCount(5);
          expect(await page.locator('.titlebar button').evaluateAll((buttons) => buttons.every((button) => getComputedStyle(button).touchAction === 'manipulation'))).toBe(true);
          await expect.poll(() => controls.evaluateAll((elements) => {
            const outside = elements.flatMap((element) => {
              const { left, right } = element.getBoundingClientRect();
              return left >= 0 && right <= window.innerWidth
                ? []
                : [{ control: element.textContent?.trim(), left, right }];
            });
            const { clientWidth, scrollWidth } = document.documentElement;
            return { outside, clientWidth, scrollWidth };
          })).toEqual({ outside: [], clientWidth: width, scrollWidth: width });
        });
      }
    });
  }
});

test.describe('titlebar on desktop', () => {
  test.use({ viewport: { width: 1280, height: 844 } });

  for (const format of formats) {
    test(`${format}: titlebar remains one row at 1280px`, async ({ page }) => {
      await open(page, format);
      const titlebar = page.locator('.titlebar');
      const buttons = titlebar.locator('.title-actions button:visible');
      await expect(buttons).toHaveCount(4);
      const tops = await buttons.evaluateAll((elements) => elements.map((element) => element.getBoundingClientRect().top));
      expect(new Set(tops).size).toBe(1);
      expect(await titlebar.evaluate((element) => element.getBoundingClientRect().height)).toBe(54);
    });
  }
});
