import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';
import type { DisplayList, DisplayPage, DisplayPrimitive } from '../../packages/docx/src/layout/render/displayList';
import { textRunRect } from '../../packages/docx/src/layout/render/displayListGeometry';
import { applyFrameDelta, decodeFrameDelta, type RetainedFrame } from '../../packages/docx/src/layout/render/frameDelta';
import { registerCommandFonts } from '../../packages/docx/src/yrs/residentCommandFonts';
import type { DocxCommandInitRequest } from '../../packages/docx/src/yrs/residentCommandProtocol';
import type { DocxEngineWorkerRequest, DocxEngineWorkerResponse } from '../../packages/docx/src/yrs/residentEngineWorkerProtocol';
import type { DocxFontEnvironment } from '../../packages/docx/src/yrs/residentFontEnvironment';

const deltaLimit = 32;
const tileSize = 40;
const tileMismatchLimit = 8;
const dpr = 1;
const zoom = 1;
const scale = dpr * zoom;
const documentCanvas = '[data-docx-worker-editor] [data-page-id][data-page-index="0"] canvas';
const demo = new URL('../../apps/demo/public/betteroffice-demo.docx', import.meta.url);

type FontInputs = {
  fonts: DocxCommandInitRequest['fonts'];
  chains: Record<string, number[]>;
};

interface PageCapture {
  pageId: string;
  revision: number;
  deltas: string[];
  fonts: ({ bytes: string } | { substituteOf: number; family: string })[];
  chains: FontInputs['chains'];
  width: number;
  height: number;
  cssWidth: number;
  cssHeight: number;
  dpr: number;
  rgba: string;
}

declare global {
  interface Window {
    __docxNativePixelCapture?: (checkOnly?: boolean) => Promise<PageCapture> | undefined;
  }
}

async function observeWorker(page: Page) {
  await page.addInitScript((selector) => {
    type StagedPage = {
      pageId: string;
      revision: number;
      provisional: boolean;
      deltas: ArrayBuffer[];
      fontInputs: FontInputs;
    };
    const staged = new WeakMap<ImageBitmap, StagedPage>();
    const installed = new WeakMap<HTMLCanvasElement, StagedPage>();
    let unsupported: Error | undefined;
    CanvasRenderingContext2D.prototype.drawImage = new Proxy(CanvasRenderingContext2D.prototype.drawImage, {
      apply(draw, context: CanvasRenderingContext2D, args) {
        Reflect.apply(draw, context, args);
        const [image] = args;
        const match = image instanceof ImageBitmap ? staged.get(image) : undefined;
        if (match) installed.set(context.canvas, match);
      },
    });

    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        let fontInputs: FontInputs | undefined;
        let latestFonts: FontInputs | undefined;
        let sentEnvironments = 0;
        let readyEnvironments = 0;
        const history = new Map<number, ArrayBuffer[]>();
        this.postMessage = new Proxy(this.postMessage, {
          apply(send, worker, args) {
            const request = args[0] as DocxEngineWorkerRequest;
            if (request?.type === 'commandInit') {
              const { fonts, fontRegistrationSlots, extras, progressiveFonts } = request.request;
              if (progressiveFonts?.length) {
                unsupported ??= new Error('DOCX native pixel parity does not support progressive fonts in commandInit');
                throw unsupported;
              }
              history.clear();
              fontInputs = structuredClone({
                fonts, chains: typeof fontRegistrationSlots === 'object'
                  ? fontRegistrationSlots.fontChains : JSON.parse(extras).fontChains,
              });
            }
            if (request?.type === 'edit' && request.command.kind === 'setFontEnvironment') {
              const { faces, chains, progressive } = request.command.payload as DocxFontEnvironment;
              if (progressive?.length) {
                unsupported ??= new Error('DOCX native pixel parity does not support font outline updates');
                throw unsupported;
              }
              sentEnvironments += 1;
              fontInputs = undefined;
              latestFonts = structuredClone({
                fonts: faces.map(face => 'substituteOf' in face
                  ? { substituteOf: face.substituteOf, family: face.family } : face.data),
                chains,
              });
            }
            return Reflect.apply(send, worker, args);
          },
        });
        this.addEventListener('message', (event: MessageEvent<DocxEngineWorkerResponse>) => {
          const message = event.data;
          if (!message?.ok) return;
          if (message.fontEnvironmentEvent?.phase === 'ready') {
            readyEnvironments += 1;
            if (readyEnvironments === sentEnvironments) fontInputs = latestFonts;
          }
          const frame = message.commandInitial?.frame ?? message.commandAck?.frame ?? message.commandFrame?.frame;
          if (!frame) return;
          const previous = frame.baseRevision === undefined ? [] : history.get(frame.baseRevision);
          if (!previous) return;
          const { layoutProvisional, pageFrames, stagedPresentation } = frame.payload;
          const deltas = [...previous, ...(pageFrames ?? []), frame.payload.frame];
          history.set(frame.revision, deltas);
          const firstPage = stagedPresentation?.pages.find(item => item.page.pageIndex === 0);
          if (firstPage && fontInputs) {
            staged.set(firstPage.bitmap, {
              pageId: firstPage.page.pageId, revision: frame.revision,
              provisional: Boolean(layoutProvisional), deltas, fontInputs,
            });
          }
        }, true);
      }
    };

    function base64(bytes: ArrayBuffer) {
      return new Promise<string>((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve((reader.result as string).split(',')[1]!);
        reader.onerror = reject;
        reader.readAsDataURL(new Blob([bytes]));
      });
    }

    window.__docxNativePixelCapture = (checkOnly) => {
      if (unsupported) throw unsupported;
      if (checkOnly) return;
      const canvas = document.querySelector<HTMLCanvasElement>(selector);
      const match = canvas && installed.get(canvas);
      if (!canvas || !match || match.provisional ||
        canvas.closest('[data-page-id]')?.getAttribute('data-page-id') !== match.pageId) return;
      const { width, height } = canvas;
      const rect = canvas.getBoundingClientRect();
      if (Math.abs(width - rect.width) > 1 || Math.abs(height - rect.height) > 1) return;
      const rgba = canvas.getContext('2d')!.getImageData(0, 0, width, height).data;
      const { pageId, revision, deltas, fontInputs } = match;
      return (async () => ({
        pageId, revision, width, height, cssWidth: rect.width, cssHeight: rect.height, dpr: devicePixelRatio,
        deltas: await Promise.all(deltas.map(base64)),
        fonts: await Promise.all(fontInputs.fonts.map(async font =>
          font instanceof Uint8Array ? { bytes: await base64(font.slice().buffer) } : font)),
        chains: fontInputs.chains,
        rgba: await base64(rgba.slice().buffer),
      }))();
    };
  }, documentCanvas);
}

async function displayedPage(page: Page, name: string, buffer: Buffer) {
  await observeWorker(page);
  await page.goto('/?format=docx&peerless=1');
  await page.locator('input[type=file]').last().setInputFiles({
    name, mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer,
  });
  const firstCanvas = await page.waitForFunction((selector) => {
    window.__docxNativePixelCapture?.(true);
    return document.querySelector(selector) !== null;
  }, documentCanvas, { timeout: 60_000 });
  await firstCanvas.dispose();
  await expect(page.locator(documentCanvas)).toBeVisible({ timeout: 60_000 });
  const zoomControl = page.getByRole('combobox', { name: /Zoom/ });
  if ((await zoomControl.innerText()).trim() !== '100%') {
    await zoomControl.click();
    await page.getByRole('option', { name: '100%', exact: true }).click();
  }
  await expect(zoomControl).toHaveText('100%');
  const handle = await page.waitForFunction(() => window.__docxNativePixelCapture?.(), undefined, { timeout: 60_000 });
  const capture = (await handle.jsonValue())!;
  await handle.dispose();

  let retained: RetainedFrame | null = null;
  for (const delta of capture.deltas) {
    retained = applyFrameDelta(retained, decodeFrameDelta(Buffer.from(delta, 'base64')));
  }
  expect(retained?.frameEpoch).toBe(capture.revision);
  const first = retained!.pages[0]!;
  expect(first.pageId.toString()).toBe(capture.pageId);
  expect(first.page.unbuilt).toBeFalsy();
  expect(capture.dpr).toBe(dpr);
  expect(Math.abs(capture.cssWidth - first.page.width * zoom)).toBeLessThanOrEqual(1);
  expect(Math.abs(capture.cssHeight - first.page.height * zoom)).toBeLessThanOrEqual(1);
  expect([capture.width, capture.height]).toEqual([Math.ceil(first.page.width * scale), Math.ceil(first.page.height * scale)]);
  const { width, height } = capture;
  return {
    list: retained!.displayList,
    raster: { width, height, rgba: Buffer.from(capture.rgba, 'base64') },
    fontInputs: {
      fonts: capture.fonts.map(font => 'bytes' in font ? Buffer.from(font.bytes, 'base64') : font),
      chains: capture.chains,
    },
  };
}

interface Raster {
  width: number;
  height: number;
  rgba: Uint8Array | Uint8ClampedArray;
}

async function decodePng(page: Page, png: Uint8Array): Promise<Raster> {
  const { width, height, rgba } = await page.evaluate(async (base64) => {
    const bytes = Uint8Array.from(atob(base64), char => char.charCodeAt(0));
    const image = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
    const { width, height } = image;
    const canvas = new OffscreenCanvas(width, height);
    const context = canvas.getContext('2d')!;
    context.drawImage(image, 0, 0);
    image.close();
    const pixels = context.getImageData(0, 0, width, height).data;
    const rgba = await new Promise<string>((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve((reader.result as string).split(',')[1]!);
      reader.onerror = reject;
      reader.readAsDataURL(new Blob([pixels]));
    });
    return { width, height, rgba };
  }, Buffer.from(png).toString('base64'));
  return { width, height, rgba: Buffer.from(rgba, 'base64') };
}

function pagePrimitives(page: DisplayPage) {
  return [
    ...page.primitives, ...(page.header?.primitives ?? []), ...(page.footer?.primitives ?? []),
    ...(page.noteAreas ?? []).flatMap(area => [...(area.separatorPrimitives ?? []), ...(area.primitives ?? [])]),
  ];
}

function withoutChartLabels(list: DisplayList): DisplayList {
  const copy = structuredClone(list);
  const keep = (primitive: DisplayPrimitive) => primitive.kind !== 'text' || !primitive.chart;
  for (const page of copy.pages) {
    page.primitives = page.primitives.filter(keep);
    if (page.header) page.header.primitives = page.header.primitives.filter(keep);
    if (page.footer) page.footer.primitives = page.footer.primitives.filter(keep);
    for (const area of page.noteAreas ?? []) {
      if (area.separatorPrimitives) area.separatorPrimitives = area.separatorPrimitives.filter(keep);
      if (area.primitives) area.primitives = area.primitives.filter(keep);
    }
  }
  return copy;
}

interface PixelRegion {
  left: number;
  right: number;
  top: number;
  bottom: number;
}

function textFallbackRegions(page: DisplayPage, { width, height }: Raster) {
  const mask = new Uint8Array(width * height);
  const chartLabels: (PixelRegion & { text: string })[] = [];
  for (const run of pagePrimitives(page)) {
    if (run.kind !== 'text' || (!run.text && !run.chart)) continue;
    const box = textRunRect(run);
    const angle = (run.rotationDeg ?? 0) * Math.PI / 180;
    const cos = Math.abs(Math.cos(angle));
    const sin = Math.abs(Math.sin(angle));
    const cx = box.x + box.w / 2;
    const cy = box.y + box.h / 2;
    const halfWidth = (box.w * cos + box.h * sin) / 2;
    const halfHeight = (box.w * sin + box.h * cos) / 2;
    const bounds = {
      left: Math.floor(cx - halfWidth), right: Math.ceil(cx + halfWidth),
      top: Math.floor(cy - halfHeight), bottom: Math.ceil(cy + halfHeight),
    };
    if (run.chart) chartLabels.push({ ...bounds, text: run.text });
    const pad = Math.ceil(box.h / 4);
    const left = Math.max(0, bounds.left - pad);
    const right = Math.min(width, bounds.right + pad);
    const top = Math.max(0, bounds.top - pad);
    const bottom = Math.min(height, bounds.bottom + pad);
    for (let y = top; y < bottom; y++) {
      for (let x = left; x < right; x++) {
        const pixel = y * width + x;
        mask[pixel] = Math.max(mask[pixel]!, run.chart ? 2 : 1);
      }
    }
  }
  return { mask, chartLabels };
}

function compare(expected: Raster, actual: Raster, mask: Uint8Array) {
  const { width, height } = expected;
  expect([actual.width, actual.height]).toEqual([width, height]);
  const outsideText = { pixels: 0, over32: 0, maxDelta: 0, expectedInk: 0, actualInk: 0 };
  let textPixels = 0;
  let chartPixels = 0;
  let failedTiles = 0;
  let worstTile = { left: 0, top: 0, over32: 0 };
  for (let top = 0; top < height; top += tileSize) {
    const bottom = Math.min(height, top + tileSize);
    for (let left = 0; left < width; left += tileSize) {
      const right = Math.min(width, left + tileSize);
      let over32 = 0;
      for (let y = top; y < bottom; y++) {
        for (let x = left; x < right; x++) {
          const pixel = y * width + x;
          if (mask[pixel]) {
            if (mask[pixel] === 2) chartPixels += 1;
            else textPixels += 1;
            continue;
          }
          const offset = pixel * 4;
          const delta = pixelDelta(expected.rgba, actual.rgba, offset);
          outsideText.pixels += 1;
          if (hasInk(expected.rgba, offset)) outsideText.expectedInk += 1;
          if (hasInk(actual.rgba, offset)) outsideText.actualInk += 1;
          if (delta > deltaLimit) over32 += 1;
          outsideText.maxDelta = Math.max(outsideText.maxDelta, delta);
        }
      }
      outsideText.over32 += over32;
      if (over32 > tileMismatchLimit) failedTiles += 1;
      if (over32 > worstTile.over32) worstTile = { left, top, over32 };
    }
  }
  return {
    outsideText, textFallback: { pixels: textPixels }, chartLabels: { pixels: chartPixels },
    failedTiles, worstTile, passed: failedTiles === 0,
  };
}

function hasInk(rgba: Raster['rgba'], offset: number) {
  return overWhiteChannel(rgba, offset, 0) < 255 || overWhiteChannel(rgba, offset, 1) < 255 ||
    overWhiteChannel(rgba, offset, 2) < 255;
}

function regionDelta({ width, height, rgba }: Raster, baseline: Raster, region: PixelRegion) {
  const right = Math.min(width, region.right);
  const bottom = Math.min(height, region.bottom);
  let over32 = 0;
  for (let y = Math.max(0, region.top); y < bottom; y++) {
    for (let x = Math.max(0, region.left); x < right; x++) {
      if (pixelDelta(rgba, baseline.rgba, (y * width + x) * 4) > deltaLimit) over32 += 1;
    }
  }
  return over32;
}

function pixelDelta(before: Raster['rgba'], after: Raster['rgba'], offset: number) {
  let delta = 0;
  for (let channel = 0; channel < 3; channel++) {
    delta = Math.max(delta, Math.abs(overWhiteChannel(before, offset, channel) - overWhiteChannel(after, offset, channel)));
  }
  return delta;
}

function overWhiteChannel(rgba: Raster['rgba'], offset: number, channel: number) {
  return 255 - Math.round((255 - rgba[offset + channel]!) * rgba[offset + 3]! / 255);
}

function expectRejectedControl(displayed: Raster, modifiedNative: Raster, mask: Uint8Array, label: string) {
  const { worstTile, passed } = compare(displayed, modifiedNative, mask);
  expect.soft(passed, `${label}: ${JSON.stringify(worstTile)}`).toBe(false);
}

function shiftedRight({ width, height, rgba }: Raster): Raster {
  const shifted = new Uint8Array(rgba.length).fill(255);
  const stride = width * 4;
  for (let row = 0; row < shifted.length; row += stride) {
    shifted.set(rgba.subarray(row, row + stride - 4), row + 4);
  }
  return { width, height, rgba: shifted };
}

function rectangleControl(list: DisplayList, chart: boolean, { width, height }: Raster, mask: Uint8Array) {
  const recolored = structuredClone(list);
  const firstPage = recolored.pages[0]!;
  if (chart) {
    const background = firstPage.primitives.find(primitive =>
      primitive.kind === 'rect' && primitive.chart && primitive.fill.toLowerCase() === '#ffffff');
    if (background?.kind !== 'rect') throw new Error('Chart fixture has no filled chart background rectangle');
    background.fill = '#ff00ff';
    return recolored;
  }
  for (let top = 0; top + tileSize <= height; top += tileSize) {
    tiles: for (let left = 0; left + tileSize <= width; left += tileSize) {
      for (let y = top; y < top + tileSize; y++) {
        const offset = y * width + left;
        if (mask.subarray(offset, offset + tileSize).some(Boolean)) continue tiles;
      }
      firstPage.primitives.push({ kind: 'rect', x: left, y: top, w: tileSize, h: tileSize, fill: '#ff00ff' });
      return recolored;
    }
  }
  throw new Error('DOCX rectangle control requires an unmasked 40x40 tile');
}

async function chartDocument() {
  const zip = new JSZip();
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const rels = (id: string, kind: string, target: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="${id}" Type="${r}/${kind}" Target="${target}"/></Relationships>`;
  const series = (index: number, name: string, values: number[]) =>
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/><c:tx><c:v>${name}</c:v></c:tx>`
    + '<c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>'
    + `<c:val><c:numRef><c:numCache><c:formatCode>0%</c:formatCode><c:ptCount val="2"/>${values.map((value, i) => `<c:pt idx="${i}"><c:v>${value}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val></c:ser>`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>');
  zip.file('_rels/.rels', rels('doc', 'officeDocument', 'word/document.xml'));
  zip.file('word/_rels/document.xml.rels', rels('rIdChart', 'chart', 'charts/chart1.xml'));
  zip.file('word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${r}" xmlns:c="${c}" xmlns:a="${a}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>`
    + '<w:p><w:r><w:t>Quarterly share</w:t></w:r></w:p><w:p><w:r><w:drawing><wp:inline><wp:extent cx="4572000" cy="2743200"/><wp:docPr id="1" name="Chart 1"/>'
    + `<a:graphic><a:graphicData uri="${c}"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>');
  zip.file('word/charts/chart1.xml', `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart>`
    + '<c:title><c:tx><c:rich><a:p><a:r><a:t>Share</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>'
    + series(0, 'North', [0.25, 0.5]) + series(1, 'South', [0.75, 0.5])
    + '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
    + '<c:valAx><c:axId val="2"/><c:scaling/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

test.use({ deviceScaleFactor: dpr });

test('DOCX worker page pixels match the native raster of the displayed list', async ({ context }) => {
  const require = createRequire(import.meta.url);
  const { EditSession, __napiBindingTarget } = require('../../bindings/docx-native/index.js') as typeof import('../../bindings/docx-native/index.js');
  expect(__napiBindingTarget).toBe('native');
  const fixtures = [
    { name: 'betteroffice-demo.docx', bytes: await readFile(demo), chart: false },
    { name: 'native-pixels-chart.docx', bytes: await chartDocument(), chart: true },
  ];
  for (const { name, bytes, chart } of fixtures) await test.step(name, async () => {
    const page = await context.newPage();
    const session = new EditSession(1);
    try {
      const { list, raster: displayed, fontInputs } = await displayedPage(page, name, bytes);
      session.open_docx(bytes, true);
      const svg = /image\/svg\+xml|\.svg$/i;
      for (const primitive of list.pages.flatMap(pagePrimitives)) {
        const sources = primitive.kind === 'image'
          ? [primitive.relId, 'src' in primitive && typeof primitive.src === 'string' ? primitive.src : undefined]
          : primitive.kind === 'shape' ? [primitive.fillPaint?.pictureSrc, primitive.fillPaint?.pictureRelId] : [];
        if (sources.some(source => source && (svg.test(source) || svg.test(session.media_type(source) ?? '')))) {
          throw new Error('unsupported: SVG picture');
        }
      }
      const registered = registerCommandFonts({
        registerFont: bytes => session.register_measure_font(session.decode_font(bytes)),
        registerSubstituteFont: (base, family) => session.register_substitute_measure_font(base, family),
      }, fontInputs.fonts);
      const { fontChains } = JSON.parse(registered.remap(JSON.stringify({ fontChains: fontInputs.chains }))) as {
        fontChains: FontInputs['chains'];
      };
      if (chart) {
        for (const [weight, face] of [[0, 'Regular'], [1, 'Bold']] as const) {
          const key = `calibri|${weight}|0`;
          if (fontChains[key]?.length) continue;
          const bytes = await readFile(new URL(`../../packages/fonts/assets/Carlito-${face}.ttf`, import.meta.url));
          fontChains[key] = [session.register_measure_font(bytes)];
        }
      }
      const render = (displayList: DisplayList) => decodePng(page, session.renderPngTarget(
        JSON.stringify({ ...displayList, fontChains }), '{"page":0}', JSON.stringify({ scale }),
      ));
      const { mask, chartLabels } = textFallbackRegions(list.pages[0]!, displayed);
      const native = await render(list);
      const result = compare(displayed, native, mask);
      const nativeWithoutLabels = await render(withoutChartLabels(list));
      expect([nativeWithoutLabels.width, nativeWithoutLabels.height]).toEqual([displayed.width, displayed.height]);
      const labelDeltas = chartLabels.map(region => ({
        text: region.text,
        displayedOver32: regionDelta(displayed, nativeWithoutLabels, region),
        nativeOver32: regionDelta(native, nativeWithoutLabels, region),
      }));
      console.log(`DOCX NATIVE PIXELS ${name} same list ${JSON.stringify({ ...result, labelDeltas })}`);
      expect.soft(result.passed, `${name} same list: ${JSON.stringify(result.worstTile)}`).toBe(true);
      const { pixels, expectedInk, actualInk } = result.outsideText;
      expect.soft(mask.length - pixels, `${name} masked pixels`).toBeLessThanOrEqual(mask.length * 0.25);
      expect.soft(expectedInk, `${name} displayed ink outside the mask`).toBeGreaterThanOrEqual(500);
      expect.soft(actualInk, `${name} native ink outside the mask`).toBeGreaterThanOrEqual(500);
      expect.soft(Math.abs(expectedInk - actualInk), `${name} ink difference outside the mask`)
        .toBeLessThanOrEqual(Math.max(expectedInk, actualInk) * 0.1);
      if (chart) expect.soft(labelDeltas.length, `${name} chart label count`).toBeGreaterThan(0);
      for (const label of labelDeltas) {
        expect.soft(label.displayedOver32, `${name} displayed chart label ${label.text}`).toBeGreaterThanOrEqual(10);
        expect.soft(label.nativeOver32, `${name} native chart label ${label.text}`).toBeGreaterThanOrEqual(10);
      }
      expectRejectedControl(displayed, shiftedRight(native), mask, `${name} shifted native one pixel right`);
      const modified = await render(rectangleControl(list, chart, displayed, mask));
      expectRejectedControl(displayed, modified, mask, `${name} modified native rectangle`);
    } finally {
      session.free();
      await page.close();
    }
  });
});
