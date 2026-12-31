import { test, expect, type Page } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import JSZip from 'jszip';

interface Editor {
  readContent(): Promise<{ version: string; slides: { id: string }[] }>;
  applyEdits(request: unknown): Promise<{ ok: boolean }>;
}

const demo = resolve(import.meta.dirname, '../../../apps/demo/public/betteroffice-demo.pptx');

/** The demo deck of three slides with its second one hidden in the file. */
async function deckWithHiddenSlide() {
  const zip = await JSZip.loadAsync(await readFile(demo));
  const slide = await zip.file('ppt/slides/slide2.xml')!.async('string');
  expect(slide).toContain('<p:sld ');
  zip.file('ppt/slides/slide2.xml', slide.replace('<p:sld ', '<p:sld show="0" '));
  return zip.generateAsync({ type: 'nodebuffer' });
}

const show = (page: Page) => page.getByRole('dialog', { name: 'Slide presentation' });

async function shown(page: Page, slide: number) {
  await expect(show(page).getByText(`${slide} / 3`, { exact: true })).toBeVisible();
}

async function start(page: Page, slide: number) {
  await page.getByTestId('pptx-present').click();
  await shown(page, slide);
}

async function leave(page: Page) {
  await page.keyboard.press('Escape');
  await expect(show(page)).toHaveCount(0);
}

for (const engine of ['legacy', 'worker'] as const) {
  test(`pptx slide show (${engine}): it passes over hidden slides`, async ({ page }) => {
    const deck = await deckWithHiddenSlide();
    await page.route((url) => url.pathname.endsWith('/betteroffice-demo.pptx') && url.search === '',
      (route) => route.fulfill({ body: deck }));
    await page.goto(`/pptx.html?engine=${engine}`);
    await expect(page.getByTestId('pptx-slide-canvas')).toBeVisible({ timeout: 120_000 });
    await expect(page.locator('[data-probe-slide="1"]')).toBeAttached({ timeout: 60_000 });
    const next = show(page).getByRole('button', { name: 'Next slide' });
    const previous = show(page).getByRole('button', { name: 'Previous slide' });
    const thumbnails = page.locator('aside[aria-label="Slides"] button');
    const picture = () => show(page).locator('canvas').evaluate((canvas: HTMLCanvasElement) => canvas.toDataURL());

    await start(page, 1);
    await expect(previous).toBeDisabled();
    await expect.poll(() => show(page).locator('canvas').evaluate((canvas: HTMLCanvasElement) => canvas.width)).toBeGreaterThan(600);
    const first = await picture();
    await page.keyboard.press('ArrowRight');
    await shown(page, 3);
    await expect.poll(picture).not.toBe(first);
    await expect(next).toBeDisabled();
    await page.keyboard.press('ArrowLeft');
    await shown(page, 1);
    await page.keyboard.press('End');
    await shown(page, 3);
    await page.keyboard.press('Home');
    await shown(page, 1);
    await next.click();
    await shown(page, 3);
    await previous.click();
    await shown(page, 1);
    await leave(page);

    await thumbnails.nth(1).click();
    await expect(thumbnails.nth(1)).toHaveAttribute('aria-current', 'page');
    await start(page, 2);
    await page.keyboard.press('ArrowRight');
    await shown(page, 3);
    await page.keyboard.press('ArrowLeft');
    await shown(page, 1);
    await leave(page);

    const applied = await page.evaluate(async () => {
      const editor = (window as unknown as { __probe: { editor: Editor } }).__probe.editor;
      const { version, slides } = await editor.readContent();
      return editor.applyEdits({ expectVersion: version, steps: [
        { op: 'setSlideHidden', target: { slideId: slides[1]!.id }, hidden: false },
        { op: 'setSlideHidden', target: { slideId: slides[2]!.id }, hidden: true },
      ] });
    });
    expect(applied).toMatchObject({ ok: true });
    await thumbnails.first().click();
    await expect(thumbnails.first()).toHaveAttribute('aria-current', 'page');
    await start(page, 1);
    await page.keyboard.press('ArrowRight');
    await shown(page, 2);
    await expect(next).toBeDisabled();
    await leave(page);
  });
}
