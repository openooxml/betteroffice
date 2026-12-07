import { expect, test } from 'playwright/test';

test.use({ serviceWorkers: 'block' });

for (const format of ['docx', 'pptx', 'xlsx'] as const) {
  test(`${format.toUpperCase()} makes only same-origin requests with the page font sources disabled`, async ({ context, page, baseURL }) => {
    const url = new URL(`/font-network-access.html?format=${format}`, baseURL);
    const external: string[] = [];
    await context.route('**/*', (route) => {
      const request = new URL(route.request().url());
      if ((request.protocol === 'http:' || request.protocol === 'https:') && request.origin !== url.origin) {
        external.push(request.href);
        return route.abort();
      }
      return route.continue();
    });

    await page.goto(url.href);
    const root = page.locator('#root');
    await expect(root).toHaveAttribute('data-opened', 'true', { timeout: 60_000 });
    if (format === 'docx') {
      await expect(root).toHaveAttribute('data-fonts-settled', 'true');
      await expect(page.locator('.canvas-page-mirror').first()).toContainText('Tahoma sample');
    } else if (format === 'pptx') {
      await expect(page.getByTestId('pptx-slide-canvas')).toBeVisible();
      await expect(page.getByTestId('pptx-slide-mirror')).toContainText('Tahoma sample');
    } else {
      await expect(page.getByRole('gridcell', { name: /^A1, Tahoma sample/ })).toBeAttached();
      const canvas = page.getByTestId('xlsx-scroll').locator('canvas[data-default-fonts]').first();
      await expect(canvas).toHaveAttribute('data-default-fonts', 'settled');
    }
    await page.evaluate(async () => { await document.fonts.ready; });
    expect(external).toEqual([]);
  });
}
