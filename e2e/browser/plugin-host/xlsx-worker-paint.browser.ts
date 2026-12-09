import { expect, test } from 'playwright/test';
import type { DisplayList } from '../../../packages/xlsx/src/display-list/types';
import { pinnedEvaluate } from '../pinned-evaluate';
import { compareXlsxPixels } from './xlsx-frame-capture';
import type { XlsxPaintFixture } from './xlsx-worker-paint-types';

const fixtures: XlsxPaintFixture[] = ['charts', 'sample', 'showcase', 'picture', 'rtl', 'mixed', 'missing', 'wmedia'];
const fractionalZoom = 1.25;

function checkComparisons() {
  const width = 8;
  const height = 8;
  const stride = width * 4;
  const main = { width, height, data: new Uint8ClampedArray(stride * height).fill(255) };
  const pixel = (x: number, y: number) => y * stride + 4 * x;
  main.data[pixel(2, 3)] = 0;
  const worker = { ...main, data: main.data.slice() };
  expect(compareXlsxPixels(main, worker).differingPixels).toBe(0);

  const shifted = { ...main, data: new Uint8ClampedArray(main.data.length).fill(255) };
  for (let row = 0; row < height; row++) {
    const start = row * stride;
    shifted.data.set(main.data.subarray(start, start + stride - 4), start + 4);
  }
  expect(compareXlsxPixels(shifted, worker), 'one-device-pixel shift').toEqual({
    differingPixels: 2, maxChannelDelta: 255, unexpectedPixels: 2, firstUnexpected: { x: 2, y: 3 },
  });

  worker.data[pixel(6, 6)] = 19;
  expect(compareXlsxPixels(main, worker), 'one changed worker pixel').toEqual({
    differingPixels: 1, maxChannelDelta: 236, unexpectedPixels: 1, firstUnexpected: { x: 6, y: 6 },
  });

  const clip = { x: 1.125, y: 0.5, w: 1.875, h: 3 };
  const list: DisplayList = { width: 4, height: 4, commands: [{ op: 'fillRect', ...clip, color: '#ffffff', clip }] };
  const page = { ...main, data: main.data.slice() };
  page.data[pixel(2, 3)] = 1;
  expect(compareXlsxPixels(page, main, { list, scale: 2 }), 'fractional edge is allowed').toEqual({
    differingPixels: 1, maxChannelDelta: 1, unexpectedPixels: 0, firstUnexpected: null,
  });
  page.data[pixel(5, 4)] = 155;
  expect(compareXlsxPixels(page, main, { list, scale: 2 }), 'difference by the integer edge fails').toEqual({
    differingPixels: 2, maxChannelDelta: 100, unexpectedPixels: 1, firstUnexpected: { x: 5, y: 4 },
  });
  for (const [label, x, y] of [['beside the straddled pixel', 3, 3], ['past the edge end', 2, 7]] as const) {
    const changed = { ...main, data: main.data.slice() };
    changed.data[pixel(x, y)] = 0;
    expect(compareXlsxPixels(changed, main, { list, scale: 2 }), label).toEqual({
      differingPixels: 1, maxChannelDelta: 255, unexpectedPixels: 1, firstUnexpected: { x, y },
    });
  }
  expect(compareXlsxPixels(shifted, main, { list, scale: 2 }), 'one-device-pixel shift across the edge').toEqual({
    differingPixels: 2, maxChannelDelta: 255, unexpectedPixels: 1, firstUnexpected: { x: 3, y: 3 },
  });
}

test('xlsx session worker pixels match the page OffscreenCanvas replay byte for byte', async ({ browser, baseURL }) => {
  test.setTimeout(600_000);
  await test.step('Known RGBA comparisons', checkComparisons);
  const failures: string[] = [];
  for (const dpr of [1, 2]) {
    const context = await browser.newContext({ baseURL, deviceScaleFactor: dpr, viewport: { width: 1050, height: 650 } });
    try {
      const page = await context.newPage();
      page.on('console', (message) => {
        if (message.text().startsWith('[xlsx-worker-paint] ')) console.log(message.text());
      });
      for (const fixture of fixtures) {
        const loadStage = `${fixture} dpr=${dpr} harness load`;
        console.log(loadStage);
        try {
          await page.goto(`/xlsx-worker-paint.html?fixture=${fixture}`, { waitUntil: 'commit', timeout: 20_000 });
          await page.waitForFunction(() => '__xlsxWorkerPaint' in window, undefined, { polling: 100, timeout: 20_000 });
        } catch (error) {
          throw new Error(`${loadStage}: ${String(error)}`);
        }
        const views = [{ zoom: 1, scrolled: false }, { zoom: fractionalZoom, scrolled: false }];
        if (fixture === 'sample') views.push({ zoom: fractionalZoom, scrolled: true });
        for (const view of views) {
          const label = `${fixture} dpr=${dpr} zoom=${view.zoom} ${view.scrolled ? 'fractional scroll' : 'origin'}`;
          await test.step(label, async () => {
            const result = await pinnedEvaluate(page, async ({ zoom, scrolled }) =>
              (await window.__xlsxWorkerPaint).compare(zoom, scrolled), view);
            const { differingPixels, maxChannelDelta, unexpectedPixels, firstUnexpected } = result.page;
            console.log(`${label} pixels differing=${differingPixels} max delta=${maxChannelDelta} clip-edge-only ${unexpectedPixels === 0 ? 'yes' : 'no'}` +
              ` unexpected=${unexpectedPixels}`);
            if (fixture !== 'charts' && fixture !== 'wmedia' && firstUnexpected) {
              failures.push(`${label} page vs main has ${unexpectedPixels} unexpected pixels, first at (${firstUnexpected.x}, ${firstUnexpected.y})`);
            }
            const worker = result.worker;
            if (worker.firstUnexpected) failures.push(`${label} main vs worker differs at (${worker.firstUnexpected.x}, ${worker.firstUnexpected.y}), ${worker.differingPixels} pixels, max delta ${worker.maxChannelDelta}`);
            expect(result.dpr).toBe(dpr);
            expect(result.zoom).toBe(view.zoom);
            expect(result.viewport.x).toBe(0);
            expect(result.viewport.y).toBe(view.scrolled ? 17 / view.zoom : 0);
            if (view.scrolled) expect(Number.isInteger(result.viewport.y)).toBe(false);
            expect(result.hasText).toBe(true);
            if (fixture === 'mixed') {
              expect(result.fixtureText).toBe(true);
              expect(result.fontBytes).toBeGreaterThan(0);
              expect(result.transferredBytes).toBeGreaterThan(0);
              expect(result.copiedBytes).toBeGreaterThan(0);
              expect(result.scriptFaces.map(({ script }) => script)).toEqual(['hebrew', 'arabic', 'devanagari']);
              for (const { script, page, worker: family } of result.scriptFaces) {
                expect(page, `${script} loaded on the page`).toBeTruthy();
                expect(family, `${script} loaded in the session worker`).toEqual(page);
              }
              expect(new Set(result.scriptFaces.map(({ page }) => page)).size).toBe(3);
              expect(worker.differingPixels).toBe(0);
            }
            if (fixture === 'missing') {
              expect(result.fixtureText).toBe(true);
              expect(result.pageFamilies).toEqual([]);
              expect(result.workerFamilies).toEqual([]);
              expect(result.fontBytes).toBe(0);
            }
            if (fixture === 'wmedia') expect(result.hasPicture).toBe(true);
            if (fixture === 'charts') expect(result.frozenChart).toBe(true);
            if (fixture === 'sample') expect(result.merges).toBeGreaterThan(0);
            if (fixture === 'picture') {
              expect(result.pictureRgba).toEqual([35, 141, 97, 255]);
              expect(result.fontFamily).toBe('BetterOffice Paint Synthetic');
              expect(result.workerFamilies).toContain('betteroffice paint synthetic');
              expect(result.glyphDiff, 'removing the synthetic face changes the worker glyphs').toBeGreaterThan(0);
            }
            if (fixture === 'rtl') {
              expect(result.fontFamily).toBe('bo-xlsx-editor-Noto Sans Hebrew');
              expect(result.glyphDiff, 'substituting bold Hebrew changes the worker glyphs').toBeGreaterThan(0);
            }
          });
        }
        if (fixture === 'picture') expect(await pinnedEvaluate(page, async () => (await window.__xlsxWorkerPaint).pngEqual())).toBe(true);
        expect(await pinnedEvaluate(page, async () => (await window.__xlsxWorkerPaint).close())).toBe(true);
      }
    } finally {
      await context.close();
    }
  }
  expect(failures, failures.join('\n')).toEqual([]);
});
