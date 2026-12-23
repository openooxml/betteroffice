import { expect, test } from 'playwright/test';
import { inputReady, slideCanvas } from '../pptx-async-helpers';

test.use({ serviceWorkers: 'block' });

for (const format of ['docx', 'pptx', 'xlsx'] as const) {
  test(`${format.toUpperCase()} makes only same-origin requests with the page font sources disabled`, async ({ context, page, baseURL }) => {
    const url = new URL(`/font-network-access.html?format=${format}`, baseURL);
    const requests: URL[] = [];
    const isExternal = (request: URL) =>
      (request.protocol === 'http:' || request.protocol === 'https:') && request.origin !== url.origin;
    page.on('request', (request) => { requests.push(new URL(request.url())); });
    await context.route('**/*', (route) => isExternal(new URL(route.request().url())) ? route.abort() : route.continue());

    await page.goto(url.href);
    const root = page.locator('#root');
    await expect(root).toHaveAttribute('data-opened', 'true', { timeout: 60_000 });
    if (format === 'docx') {
      await expect(root).toHaveAttribute('data-fonts-settled', 'true');
      await expect(page.locator('.canvas-page-mirror').first()).toContainText('Tahoma sample');
    } else if (format === 'pptx') {
      await inputReady(page);
      await expect(slideCanvas(page)).toBeVisible();
      await expect(page.getByTestId('pptx-slide-mirror')).toContainText('Tahoma sample');
    } else {
      await expect(page.getByRole('gridcell', { name: /^A1, Franklin Gothic sample/ })).toBeAttached();
      await expect(page.getByRole('gridcell', { name: /^A2, Calibri sample/ })).toBeAttached();
      const canvas = page.getByTestId('xlsx-scroll').locator('canvas[data-default-fonts]').first();
      await expect(canvas).toHaveAttribute('data-default-fonts', 'settled');
    }
    await page.evaluate(async () => { await document.fonts.ready; });
    expect(requests.filter(isExternal).map((request) => request.href)).toEqual([]);
  });
}
