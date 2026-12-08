import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';
import type { DisplayList } from '../../packages/xlsx/src/display-list/types';
import pixels from './native-pixels';
import { clipboardWorkbook } from './xlsx-async-clipboard-helpers';

const scrollSelector = '[data-testid="xlsx-scroll"]';
const sheetsSelector = '[data-testid="xlsx-sheet-tabs"]';
const canvasSelector = `${scrollSelector} canvas`;
const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006';
const sheetPart = 'xl/worksheets/sheet1.xml';

type Viewport = { x: number; y: number; width: number; height: number };
type GridPaint = { viewport: Viewport; scale: number; conditionalPending: number; pictures: number; decoded: number };

async function observeGrid(page: Page) {
  await page.addInitScript((selector) => {
    const paints = new WeakMap<HTMLCanvasElement, GridPaint>();
    Reflect.set(window, '__xlsxNativePixelPaints', paints);
    let cleared: { canvas: HTMLCanvasElement; viewport: Viewport; scale: number } | undefined;
    let drawingPicture: { canvas: HTMLCanvasElement; decoded: boolean } | undefined;
    const clear = CanvasRenderingContext2D.prototype.clearRect;
    CanvasRenderingContext2D.prototype.clearRect = function (this: CanvasRenderingContext2D, x, y, width, height) {
      clear.call(this, x, y, width, height);
      const scroll = this.canvas.closest<HTMLElement>(selector);
      const scale = this.getTransform().a;
      if (!scroll || x !== 0 || y !== 0 || Math.round(width * scale) !== this.canvas.width ||
        Math.round(height * scale) !== this.canvas.height) return;
      const zoom = scale / devicePixelRatio;
      paints.delete(this.canvas);
      const next = cleared = {
        canvas: this.canvas,
        viewport: { x: scroll.scrollLeft / zoom, y: scroll.scrollTop / zoom, width, height },
        scale,
      };
      queueMicrotask(() => { if (cleared === next) cleared = undefined; });
    };
    JSON.parse = new Proxy(JSON.parse, {
      apply(parse, receiver, args) {
        const list = Reflect.apply(parse, receiver, args) as DisplayList | null;
        if (!Array.isArray(list?.commands) || !list.grid) return list;
        Object.defineProperty(list.commands, Symbol.iterator, {
          value: function* () {
            const target = cleared;
            if (!target || target.viewport.width !== list.width || target.viewport.height !== list.height) {
              yield* list.commands.values();
              return;
            }
            cleared = undefined;
            const paint: GridPaint = { viewport: target.viewport, scale: target.scale,
              conditionalPending: list.conditionalPending ?? 0, pictures: 0, decoded: 0 };
            for (const command of list.commands.values()) {
              if (command.op !== 'image') {
                yield command;
                continue;
              }
              paint.pictures++;
              const picture = drawingPicture = { canvas: target.canvas, decoded: false };
              try { yield command; } finally { drawingPicture = undefined; }
              if (picture.decoded) paint.decoded++;
            }
            paints.set(target.canvas, paint);
          },
        });
        return list;
      },
    });
    CanvasRenderingContext2D.prototype.drawImage = new Proxy(CanvasRenderingContext2D.prototype.drawImage, {
      apply(draw, context: CanvasRenderingContext2D, args) {
        Reflect.apply(draw, context, args);
        if (drawingPicture?.canvas === context.canvas && args[0] instanceof ImageBitmap && args.length === 9) {
          drawingPicture.decoded = true;
        }
      },
    });
  }, scrollSelector);
}

async function displayedGrid(page: Page, name: string, buffer: Buffer, picture: boolean) {
  await observeGrid(page);
  await page.goto('/?format=xlsx');
  await page.locator('input[type=file]').last().setInputFiles({
    name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer,
  });
  const canvas = page.locator(canvasSelector);
  const scroll = page.getByTestId('xlsx-scroll');
  await expect(canvas).toBeVisible({ timeout: 60_000 });
  await expect(canvas).toHaveAttribute('data-paint-source', 'worker', { timeout: 60_000 });
  await expect(page.getByTestId('xlsx-loading')).toHaveCount(0);
  const zoom = page.getByTestId('xlsx-zoom');
  if (await zoom.inputValue() !== '100%') {
    await zoom.fill('100%');
    await zoom.press('Enter');
  }
  await expect(zoom).toHaveValue('100%');
  const selection = page.getByTestId('xlsx-name-box');
  if (await selection.inputValue() !== 'A1') await scroll.press('ControlOrMeta+Home');
  await expect(selection).toHaveValue('A1');
  await scroll.evaluate(element => element.scrollTo(0, 0));

  const handle = await page.waitForFunction(({ grid, scrollSelector, tab, picture }) => {
    const canvas = document.querySelector<HTMLCanvasElement>(grid);
    const scroll = canvas?.closest<HTMLElement>(scrollSelector);
    const sheet = document.querySelector<HTMLElement>(tab)?.dataset.sheetIndex;
    const paints = Reflect.get(window, '__xlsxNativePixelPaints') as WeakMap<HTMLCanvasElement, GridPaint>;
    const paint = canvas && paints.get(canvas);
    if (!canvas || !scroll || !paint || sheet === undefined || devicePixelRatio !== 1 || paint.scale !== 1 ||
      canvas.dataset.paintSource !== 'worker' || canvas.dataset.workerZoom !== '1' ||
      canvas.dataset.provisional !== 'false' || canvas.dataset.paintedSheet !== sheet ||
      canvas.dataset.defaultFonts !== 'settled' || paint.conditionalPending !== 0 ||
      paint.decoded !== paint.pictures || (picture && paint.pictures === 0)) return;
    const { viewport } = paint;
    if (viewport.x !== 0 || viewport.y !== 0 || scroll.scrollLeft !== viewport.x || scroll.scrollTop !== viewport.y ||
      scroll.clientWidth !== viewport.width || scroll.clientHeight !== viewport.height ||
      canvas.width !== viewport.width || canvas.height !== viewport.height) return;
    return { sheet: Number(sheet), viewport, png: canvas.toDataURL() };
  }, { grid: canvasSelector, scrollSelector, tab: `${sheetsSelector} [role="tab"][aria-selected="true"]`, picture }, { timeout: 60_000 });
  const capture = await handle.jsonValue();
  await handle.dispose();
  return capture!;
}

async function rejectVolatileFormulas(name: string, buffer: Buffer) {
  const zip = await JSZip.loadAsync(buffer);
  for (const sheet of zip.file(/^xl\/worksheets\/[^/]+\.xml$/i)) {
    if (/\b(?:TODAY|NOW|RAND|RANDBETWEEN|OFFSET|INDIRECT)\s*\(/i.test(await sheet.async('string'))) {
      throw new Error(`${name}: unsupported: volatile formula`);
    }
  }
}

async function pictureWorkbook(page: Page) {
  const zip = await JSZip.loadAsync((await clipboardWorkbook()).buffer);
  const png = await page.evaluate(() => {
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 96;
    const context = canvas.getContext('2d')!;
    context.fillStyle = '#1646b8';
    context.fillRect(0, 0, 96, 96);
    context.fillStyle = '#ffc037';
    context.fillRect(24, 24, 48, 48);
    return canvas.toDataURL().split(',')[1]!;
  });
  const rels = (id: string, type: string, target: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${relationships}/${type}" Target="${target}"/></Relationships>`;
  const marker = (name: string, col: number, row: number) =>
    `<xdr:${name}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`;
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>', '<Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'));
  const sheet = await zip.file(sheetPart)!.async('string');
  zip.file(sheetPart, sheet.replace('</worksheet>', `<drawing xmlns:r="${relationships}" r:id="rIdDrawing"/></worksheet>`));
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels('rIdDrawing', 'drawing', '../drawings/drawing1.xml'));
  zip.file('xl/drawings/_rels/drawing1.xml.rels', rels('rIdImage', 'image', '../media/picture.png'));
  zip.file('xl/media/picture.png', png, { base64: true });
  zip.file('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="${drawing}/spreadsheetDrawing" xmlns:a="${drawing}/main" xmlns:r="${relationships}">` +
    `<xdr:twoCellAnchor>${marker('from', 1, 1)}${marker('to', 5, 6)}<xdr:pic>` +
    '<xdr:nvPicPr><xdr:cNvPr id="1" name="Anchored PNG"/><xdr:cNvPicPr/></xdr:nvPicPr>' +
    '<xdr:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
    '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function rtlWorkbook() {
  const zip = await JSZip.loadAsync((await clipboardWorkbook()).buffer);
  const rows = Array.from({ length: 12 }, (_, index) => {
    const row = index + 1;
    return `<row r="${row}"><c r="A${row}" t="inlineStr"><is><t>المجموع ${row}</t></is></c><c r="B${row}" s="1"><v>${row}</v></c></row>`;
  }).join('');
  zip.file(sheetPart, `<worksheet xmlns="${spreadsheet}"><dimension ref="A1:B12"/>` +
    '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews><sheetFormatPr defaultRowHeight="24"/>' +
    `<cols><col min="1" max="2" width="20" customWidth="1"/></cols><sheetData>${rows}</sheetData></worksheet>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

test.use({ deviceScaleFactor: 1 });
test.describe.configure({ mode: 'serial' });

test('XLSX worker grid pixels stay within native raster baselines', async ({ context }) => {
  test.setTimeout(300_000);
  const require = createRequire(import.meta.url);
  const binding = require('../../bindings/xlsx-native/index.js') as typeof import('../../bindings/xlsx-native/index.js');
  expect(binding.__napiBindingTarget).toBe('native');
  pixels.configureFonts(binding);
  await pixels.localFonts(context);
  const parity = await pixels.parity('xlsx');
  const fixtures = [
    { name: 'charts.xlsx', path: '../../packages/xlsx/test-fixtures/charts.xlsx' },
    { name: 'sample.xlsx', path: '../../packages/xlsx/test-fixtures/sample.xlsx' },
    { name: 'unsupported-charts.xlsx', path: '../../packages/xlsx/test-fixtures/unsupported-charts.xlsx' },
    { name: 'anchored-picture.xlsx', build: pictureWorkbook },
    { name: 'right-to-left.xlsx', build: rtlWorkbook },
  ];
  for (const { name, path, build } of fixtures) await test.step(name, async () => {
    const page = await context.newPage();
    try {
      const bytes = build ? await build(page) : await readFile(new URL(path!, import.meta.url));
      await rejectVolatileFormulas(name, bytes);
      const { sheet, viewport, png } = await displayedGrid(page, name, bytes, build === pictureWorkbook);
      const document = binding.XlsxDocument.open(bytes);
      try {
        const native = document.renderPngTarget(JSON.stringify({ sheet, viewport }), '{"scale":1}');
        parity.check(name, await pixels.decodePng(page, png), await pixels.decodePng(page, native));
      } finally {
        document.free();
      }
    } finally {
      await page.close();
    }
  });
  await parity.save();
});
