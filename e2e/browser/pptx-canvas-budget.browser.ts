import { expect, test, type Page, type Worker } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { inputReady, slideCanvas } from './pptx-async-helpers';

const FEW_SLIDES = 10;
const MANY_SLIDES = 40;
// Each extra slide adds one thumbnail: its element, its composite and a scratch fitted to each layer that outgrows it.
const CANVASES_PER_SLIDE = 4;
const RESIZES_PER_SLIDE = 20;
const SLIDE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const SLIDE_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

function textBox(slide: number, column: number) {
  const paragraphs = Array.from({ length: 10 }, (_, line) =>
    `<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Slide ${slide}, line ${line + 1}</a:t></a:r></a:p>`);
  return `<p:sp>
    <p:nvSpPr><p:cNvPr id="${column + 2}" name="Column ${column + 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:xfrm><a:off x="${600_000 + column * 3_650_000}" y="${600_000 + slide * 12_000}"/>
      <a:ext cx="3000000" cy="4300000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
    <p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs.join('')}</p:txBody>
  </p:sp>`;
}

async function deck(count: number) {
  const zip = await JSZip.loadAsync(await readFile(new URL('../../apps/demo/public/betteroffice-demo.pptx', import.meta.url)));
  const typesPath = '[Content_Types].xml';
  const presentationPath = 'ppt/presentation.xml';
  const presentationRelsPath = 'ppt/_rels/presentation.xml.rels';
  const [types, presentation, presentationRels, sourceSlide, slideRels, appProperties] = await Promise.all(
    [typesPath, presentationPath, presentationRelsPath, 'ppt/slides/slide1.xml', 'ppt/slides/_rels/slide1.xml.rels', 'docProps/app.xml']
      .map((path) => zip.file(path)!.async('string')),
  );
  const sourcePicture = sourceSlide.match(/<p:pic>[\s\S]*?<\/p:pic>/)?.[0];
  if (!sourcePicture) throw new Error('The demo slide is missing its picture');
  const picture = sourcePicture.replace(/<a:xfrm>[\s\S]*?<\/a:xfrm>/,
    '<a:xfrm><a:off x="550000" y="5100000"/><a:ext cx="450000" cy="450000"/></a:xfrm>');

  const slideIds: string[] = [];
  const relationships: string[] = [];
  const overrides: string[] = [];
  for (let slide = 1; slide <= count; slide += 1) {
    const part = `slides/slide${slide}.xml`;
    const relationship = `rId${slide + 1}`;
    slideIds.push(`<p:sldId id="${255 + slide}" r:id="${relationship}"/>`);
    relationships.push(`<Relationship Id="${relationship}" Type="${SLIDE_REL}" Target="${part}"/>`);
    overrides.push(`<Override PartName="/ppt/${part}" ContentType="${SLIDE_TYPE}"/>`);
    const boxes = [0, 1, 2].map((column) => textBox(slide, column)).join('');
    zip.file(`ppt/${part}`, sourceSlide.replace(/<\/p:grpSpPr>[\s\S]*<\/p:spTree>/,
      `</p:grpSpPr>${boxes}${picture}</p:spTree>`));
    zip.file(`ppt/slides/_rels/slide${slide}.xml.rels`, slideRels);
  }
  zip.file(typesPath, types.replace(/<Override PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*\/>/g, '')
    .replace('</Types>', `${overrides.join('')}</Types>`));
  zip.file(presentationPath, presentation.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/,
    `<p:sldIdLst>${slideIds.join('')}</p:sldIdLst>`));
  zip.file(presentationRelsPath, presentationRels.replace(/<Relationship [^>]*Target="slides\/slide\d+\.xml"[^>]*\/>/g, '')
    .replace('</Relationships>', `${relationships.join('')}</Relationships>`));
  zip.file('docProps/app.xml', appProperties.replace(/<Slides>\d+<\/Slides>/, `<Slides>${count}</Slides>`));
  return { name: 'canvas-budget.pptx', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    buffer: await zip.generateAsync({ type: 'nodebuffer' }) };
}

type CanvasTotals = { created: number; resizes: number; offscreen: number; peakLive: number; peakBytes: number };
type CanvasRealm = typeof globalThis & { __pptxCanvasTotals?: CanvasTotals; __pptxThumbnailsDrawn?: Set<string> };

function installCanvasCounters() {
  type Canvas = HTMLCanvasElement | OffscreenCanvas;
  const totals: CanvasTotals = { created: 0, resizes: 0, offscreen: 0, peakLive: 0, peakBytes: 0 };
  (globalThis as CanvasRealm).__pptxCanvasTotals = totals;
  let live = 0;
  let bytes = 0;
  const sizes = new WeakMap<Canvas, { bytes: number }>();
  const collected = new FinalizationRegistry<{ bytes: number }>((size) => {
    live -= 1;
    bytes -= size.bytes;
  });
  const update = (canvas: Canvas) => {
    let size = sizes.get(canvas);
    if (!size) {
      live += 1;
      size = { bytes: 0 };
      sizes.set(canvas, size);
      collected.register(canvas, size);
    }
    const nextBytes = canvas.width * canvas.height * 4;
    bytes += nextBytes - size.bytes;
    size.bytes = nextBytes;
    totals.peakLive = Math.max(totals.peakLive, live);
    totals.peakBytes = Math.max(totals.peakBytes, bytes);
  };
  const trackResizes = (prototype: Canvas) => {
    for (const dimension of ['width', 'height'] as const) {
      const descriptor = Object.getOwnPropertyDescriptor(prototype, dimension)!;
      Object.defineProperty(prototype, dimension, {
        ...descriptor,
        set(this: Canvas, value: number) {
          descriptor.set!.call(this, value);
          totals.resizes += 1;
          update(this);
        },
      });
    }
  };

  if (typeof OffscreenCanvas === 'function') {
    trackResizes(OffscreenCanvas.prototype);
    globalThis.OffscreenCanvas = new Proxy(OffscreenCanvas, {
      construct(target, args, newTarget) {
        const canvas = Reflect.construct(target, args, newTarget) as OffscreenCanvas;
        totals.created += 1;
        totals.offscreen += 1;
        update(canvas);
        return canvas;
      },
    });
  }
  if (typeof document !== 'undefined') {
    const drawn = new Set<string>();
    (globalThis as CanvasRealm).__pptxThumbnailsDrawn = drawn;
    const drawImage = CanvasRenderingContext2D.prototype.drawImage;
    CanvasRenderingContext2D.prototype.drawImage = function (this: CanvasRenderingContext2D, ...args: unknown[]) {
      const result = Reflect.apply(drawImage, this, args);
      const slideId = this.canvas.closest?.('aside[aria-label="Slides"] button[data-slide-id]')?.getAttribute('data-slide-id');
      if (slideId) drawn.add(slideId);
      return result;
    } as typeof drawImage;
    trackResizes(HTMLCanvasElement.prototype);
    document.createElement = new Proxy(document.createElement, {
      apply(target, receiver, args) {
        const element = Reflect.apply(target, receiver, args);
        if (element instanceof HTMLCanvasElement) {
          totals.created += 1;
          update(element);
        }
        return element;
      },
    });
  }
}

function wrapPresentationWorker(counterSource: string) {
  window.Worker = new Proxy(window.Worker, {
    construct(target, args, newTarget) {
      if (args[1]?.type !== 'module' || !String(args[0]).includes('pptxSessionWorker')) {
        return Reflect.construct(target, args, newTarget);
      }
      const original = new URL(String(args[0]), document.baseURI).href;
      const counters = URL.createObjectURL(new Blob([counterSource], { type: 'text/javascript' }));
      const bootstrap = URL.createObjectURL(new Blob([
        `import ${JSON.stringify(counters)};\nimport ${JSON.stringify(original)};`,
      ], { type: 'text/javascript' }));
      const worker = Reflect.construct(target, [bootstrap, args[1]], newTarget) as InstanceType<typeof window.Worker>;
      worker.addEventListener('message', () => {
        URL.revokeObjectURL(bootstrap);
        URL.revokeObjectURL(counters);
      }, { once: true });
      return worker;
    },
  });
}

function readCanvasTotals() {
  return (globalThis as CanvasRealm).__pptxCanvasTotals;
}

async function readWorkerTotals(workers: Worker[]) {
  const totals = await Promise.all(workers.filter((worker) => worker.url().startsWith('blob:'))
    .map((worker) => worker.evaluate(readCanvasTotals).catch(() => undefined)));
  return totals.filter((value): value is CanvasTotals => value !== undefined);
}

async function measure(page: Page, route: 'worker' | 'inthread', count: number) {
  const workers: Worker[] = [];
  page.on('worker', (worker) => workers.push(worker));
  const counterSource = `(${installCanvasCounters.toString()})();`;
  await page.addInitScript({ content: `${counterSource}\n(${wrapPresentationWorker.toString()})(${JSON.stringify(counterSource)});` });

  await page.goto('/?format=pptx');
  await page.locator('input[type=file]').last().setInputFiles(await deck(count));
  await expect(slideCanvas(page)).toBeVisible();
  const thumbnails = page.locator('aside[aria-label="Slides"] button');
  await expect(thumbnails).toHaveCount(count);
  await expect(thumbnails.first()).toHaveAttribute('aria-current', 'page');
  if (route === 'worker') {
    await expect(page.getByTestId('pptx-worker-status')).toHaveCount(0);
    await inputReady(page);
    await expect.poll(async () => (await readWorkerTotals(workers)).length).toBeGreaterThan(0);
  }
  await expect.poll(() => page.evaluate(() => (globalThis as CanvasRealm).__pptxThumbnailsDrawn?.size ?? 0),
    { timeout: 120_000 }).toBe(count);
  let previous = -1;
  await expect.poll(async () => {
    const totals = [await page.evaluate(readCanvasTotals), ...await readWorkerTotals(workers)];
    const created = totals.reduce((total, entry) => total + (entry?.created ?? 0), 0);
    const settled = created === previous;
    previous = created;
    return settled;
  }, { timeout: 60_000, intervals: [1_000] }).toBe(true);
  await page.waitForTimeout(3_000);

  const pageTotals = await page.evaluate(readCanvasTotals);
  if (!pageTotals) throw new Error('The page canvas counters are missing');
  const workerTotals = await readWorkerTotals(workers);
  if (route === 'worker' && !workerTotals.length) throw new Error('The presentation worker canvas counters are missing');
  const allTotals = [pageTotals, ...workerTotals];
  const sum = (totals: CanvasTotals[], key: keyof CanvasTotals) => totals.reduce((total, entry) => total + entry[key], 0);
  const created = sum(allTotals, 'created');
  const resizes = sum(allTotals, 'resizes');
  const line = `CANVAS_BUDGET route=${route} created=${created} resizes=${resizes}` +
    ` offscreen=${pageTotals.offscreen} workerOffscreen=${sum(workerTotals, 'offscreen')}` +
    ` peakLive=${sum(allTotals, 'peakLive')} peakBytes=${sum(allTotals, 'peakBytes')} slides=${count}`;
  test.info().annotations.push({ type: 'CANVAS_BUDGET', description: line });
  console.log(line);
  return { created, resizes };
}

test('pptx: async editor canvases grow with thumbnails, not with display-list items', async ({ context }) => {
  const open = async (count: number) => {
    const page = await context.newPage();
    try { return await measure(page, 'worker', count); } finally { await page.close(); }
  };
  const few = await open(FEW_SLIDES);
  const many = await open(MANY_SLIDES);
  const added = MANY_SLIDES - FEW_SLIDES;
  expect.soft((many.created - few.created) / added, 'Canvases created per added slide').toBeLessThanOrEqual(CANVASES_PER_SLIDE);
  expect.soft((many.resizes - few.resizes) / added, 'Canvas dimension writes per added slide').toBeLessThanOrEqual(RESIZES_PER_SLIDE);
});
