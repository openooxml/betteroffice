import { readFile } from 'node:fs/promises';
import { expect, test, type Page } from 'playwright/test';
import { inputReady, slideCanvas } from '../pptx-async-helpers';

test.use({ serviceWorkers: 'block' });

type Format = 'docx' | 'pptx' | 'xlsx';
/** `fallback` is the in-page editor a browser without OffscreenCanvas gets on its own. */
type Route = 'worker' | 'page' | 'fallback' | 'legacy';
type Setting = 'switch' | 'backstop' | 'configured-backstop' | 'app' | 'app-bold' | 'app-preload' | 'app-damaged' | 'damaged-backstop' | 'default';
const fontFile = /\.(?:zst|ttf|otf|woff2?)$|\/fontpack[^/]*\.wasm$/;

async function externalRequests(page: Page, baseURL: string, format: Format, route: Route, setting: Setting): Promise<string[]> {
  const url = new URL(`/font-network-access.html?format=${format}&route=${route}&setting=${setting}`, baseURL);
  const requests: URL[] = [];
  const isExternal = (request: URL) =>
    (request.protocol === 'http:' || request.protocol === 'https:') && request.origin !== url.origin;
  if (route === 'fallback') await page.addInitScript(() => { Reflect.deleteProperty(globalThis, 'OffscreenCanvas'); });
  page.on('request', (request) => { requests.push(new URL(request.url())); });
  await page.context().route('**/*', (handled) => isExternal(new URL(handled.request().url())) ? handled.abort() : handled.continue());
  const face = await readFile(new URL('../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.ttf', import.meta.url));
  await page.route('**/__font_network_app_face.ttf', (handled) => handled.fulfill({ body: face, contentType: 'font/ttf' }));
  await page.route('**/__font_network_missing_packs/**', (handled) => handled.fulfill({ status: 404 }));

  await page.goto(url.href);
  const root = page.locator('#root');
  await expect(root).toHaveAttribute('data-opened', 'true', { timeout: 60_000 });
  if (format === 'docx') {
    await expect(root).toHaveAttribute('data-fonts-settled', 'true');
    await expect(page.locator('.canvas-page-mirror').first()).toContainText('Tahoma sample');
  } else if (format === 'pptx') {
    if (route === 'worker') await inputReady(page);
    await expect(slideCanvas(page)).toBeVisible();
    if (route === 'worker') await expect(page.getByTestId('pptx-slide-mirror')).toContainText('Tahoma sample');
  } else {
    await expect(page.getByRole('gridcell', { name: /^A1, Franklin Gothic sample/ })).toBeAttached();
    await expect(page.getByRole('gridcell', { name: /^A2, Calibri sample/ })).toBeAttached();
    await expect(page.getByTestId('xlsx-scroll').locator('canvas[data-default-fonts]').first())
      .toHaveAttribute('data-default-fonts', 'settled');
  }
  const download = route === 'legacy' ? page.waitForEvent('download') : undefined;
  const png = await page.evaluate(async ({ format, legacy }) => {
    const api = (window as unknown as { fontNetworkApi?: { renderPng?(...args: unknown[]): Promise<unknown>;
      commands?: { execute(id: string, args: null): Promise<{ ok: boolean }> } } }).fontNetworkApi;
    let png: number | string = 0;
    if (legacy) png = (await api!.commands!.execute('exportPng', null)).ok ? 'downloaded' : 'refused';
    else if (format !== 'docx') png = await api!.renderPng!(format === 'xlsx' ? { sheet: 0, range: 'A1:A2' } : { slide: 0 })
      .then((bytes) => (bytes as Uint8Array).byteLength, (error: { code?: string }) => error.code ?? String(error));
    await document.fonts.ready;
    return png;
  }, { format, legacy: route === 'legacy' });
  // an export that was refused asks for no font either, so each row says what its PNG has to answer
  if (download) {
    expect(png).toBe('downloaded');
    expect((await readFile(await (await download).path())).byteLength).toBeGreaterThan(1_000);
  } else if (format === 'xlsx' && (setting === 'switch' || setting === 'app-preload')) {
    // these settings leave the workbook without its Latin pack, and its PNG then refuses rather than substitute a font
    expect(png).toBe('font-unavailable');
  } else if (format !== 'docx') expect(png).toBeGreaterThan(1_000);
  // "backstop" asks no host for a font, not even the page's own
  const isFont = (request: URL) => format === 'xlsx' && setting.endsWith('backstop') && fontFile.test(request.pathname);
  return requests.filter((request) => isExternal(request) || isFont(request)).map((request) => request.href);
}

const cases: [Format, Route[], Setting[]][] = [
  ['docx', ['worker', 'page'], ['switch', 'backstop']],
  ['pptx', ['worker', 'page'], ['switch', 'backstop']],
  ['xlsx', ['worker', 'page', 'fallback'], ['switch', 'backstop', 'app', 'app-bold']],
  ['xlsx', ['worker', 'page', 'fallback'], ['app-preload', 'app-damaged', 'damaged-backstop']],
  ['xlsx', ['legacy'], ['configured-backstop']],
];
const named: Record<Setting, string> = {
  switch: 'the page font sources disabled', backstop: 'fontSource "backstop"', default: 'no font option',
  'configured-backstop': 'configureFonts "backstop"', app: 'a font the app supplies',
  'app-bold': 'bold text in a font the app supplies in regular', 'app-preload': 'the app font in bold and packs that cannot preload',
  'app-damaged': 'a damaged font the app supplies, and opens',
  'damaged-backstop': 'a damaged font the app supplies beside fontSource "backstop", and opens',
};

for (const [format, routes, settings] of cases) for (const route of routes) for (const setting of settings) {
  test(`${format.toUpperCase()} (${route}) makes only same-origin requests with ${named[setting]}`, async ({ page, baseURL }) => {
    expect(await externalRequests(page, baseURL!, format, route, setting)).toEqual([]);
  });
}

test('XLSX asks the font service for the same sheet without a font option, so the rows above can see a request', async ({ page, baseURL }) => {
  const hosts = (await externalRequests(page, baseURL!, 'xlsx', 'page', 'default')).map((href) => new URL(href).host);
  expect(hosts).toContain('fonts.bunny.net');
});
