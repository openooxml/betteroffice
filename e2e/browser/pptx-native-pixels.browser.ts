import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { expect, test, type Page } from 'playwright/test';
import type { PptxRenderReply, PptxRenderRequest } from '../../shared/office-session/render/pptxWorkerRender';
import pixels from './native-pixels';

const fixtures = [
  { name: 'betteroffice-demo.pptx', path: '../../apps/demo/public/betteroffice-demo.pptx' },
  { name: 'text-overflow.pptx', path: '../../crates/pptx-render/tests/fixtures/text-overflow.pptx' },
];
const slideButtons = '[data-pptx-slide-strip] button[data-slide-id]';
type Capture = { width: number; height: number; dpr: number; cssWidth: number; cssHeight: number; png: string };

async function observeSlide(page: Page) {
  await page.addInitScript((buttons) => {
    type Raster = Omit<Extract<PptxRenderReply, { kind: 'raster' }>, 'bitmap'> & { received: number };
    type Clear = { rect: number[]; previous?: Raster };
    const bitmaps = new WeakMap<ImageBitmap, Raster>();
    const canvases = new WeakMap<HTMLCanvasElement, Raster>();
    const cleared = new WeakMap<HTMLCanvasElement, Clear>();
    const latest = new Map<string, Raster>();
    const applied = new WeakSet<Raster>();
    let lastReply = 0;
    let lastFontActivity = 0;
    let fontRequests = 0;
    let lastSlidePaint = 0;
    let paintedStageSize: number[] | undefined;
    let lastStageResize = 0;
    let stage: HTMLElement | null = null;
    const stageObserver = new ResizeObserver(() => { lastStageResize = performance.now(); });
    const isSlide = (canvas: HTMLCanvasElement) => canvas.dataset.testid === 'pptx-slide-canvas';

    function stageSize(element: HTMLElement) {
      const { width, height } = element.getBoundingClientRect();
      return [width, height];
    }

    function receive(reply: PptxRenderReply | undefined, fromRenderPort: boolean) {
      if (!reply) return;
      lastReply = performance.now();
      if (reply.kind === 'font-generation') {
        if (fromRenderPort && fontRequests > 0) fontRequests--;
        lastFontActivity = lastReply;
      }
      if (reply.kind === 'raster') {
        const { bitmap, ...frame } = reply;
        const raster = { ...frame, received: lastReply };
        bitmaps.set(bitmap, raster);
        if (raster.content > (latest.get(raster.slideId)?.content ?? -1)) latest.set(raster.slideId, raster);
      }
    }

    const ports = new WeakMap<MessagePort, MessagePort>();
    const NativeMessageChannel = window.MessageChannel;
    window.MessageChannel = class extends NativeMessageChannel {
      constructor() {
        super();
        ports.set(this.port2, this.port1);
      }
    };
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        this.addEventListener('message', (event: MessageEvent<{ pptxRender?: PptxRenderReply }>) => {
          receive(event.data?.pptxRender, false);
        }, true);
        this.postMessage = new Proxy(this.postMessage, {
          apply(send, worker, args) {
            const request = args[0] as { kind?: string; port?: MessagePort } | null;
            const port = request?.kind === 'pptx-render-environment' && request.port && ports.get(request.port);
            if (port) {
              port.addEventListener('message', (event: MessageEvent<PptxRenderReply>) => receive(event.data, true), true);
              port.postMessage = new Proxy(port.postMessage, {
                apply(post, target, messages) {
                  const render = messages[0] as PptxRenderRequest;
                  if (render.kind === 'fonts' && render.faces.length) {
                    fontRequests++;
                    lastFontActivity = performance.now();
                  }
                  return Reflect.apply(post, target, messages);
                },
              });
            }
            return Reflect.apply(send, worker, args);
          },
        });
      }
    };

    function reset(canvas: HTMLCanvasElement) {
      canvases.delete(canvas);
      cleared.delete(canvas);
      if (isSlide(canvas)) lastSlidePaint = performance.now();
    }
    for (const dimension of ['width', 'height'] as const) {
      const property = Object.getOwnPropertyDescriptor(HTMLCanvasElement.prototype, dimension)!;
      Object.defineProperty(HTMLCanvasElement.prototype, dimension, {
        ...property,
        set(this: HTMLCanvasElement, value: number) {
          property.set!.call(this, value);
          reset(this);
          cleared.set(this, { rect: [0, 0, this.width, this.height] });
        },
      });
    }
    const context = CanvasRenderingContext2D.prototype;
    const clear = context.clearRect;
    context.clearRect = function (this: CanvasRenderingContext2D, x, y, width, height) {
      clear.call(this, x, y, width, height);
      const previous = canvases.get(this.canvas);
      reset(this.canvas);
      if (this.getTransform().isIdentity) cleared.set(this.canvas, { rect: [x, y, width, height], previous });
    };
    for (const method of ['fill', 'fillRect', 'fillText', 'stroke', 'strokeRect', 'strokeText', 'putImageData', 'reset'] as const) {
      const draw = context[method];
      if (draw) Object.defineProperty(context, method, {
        ...Object.getOwnPropertyDescriptor(context, method),
        value: new Proxy(draw, {
          apply(paint, target: CanvasRenderingContext2D, args) {
            Reflect.apply(paint, target, args);
            reset(target.canvas);
          },
        }),
      });
    }
    function sameRect(a: number[] | undefined, b: number[]) {
      return a?.length === b.length && b.every((value, index) => a[index] === value);
    }
    function hasBase(previous: Raster | undefined, frame: Raster) {
      return previous?.slideId === frame.slideId && previous.content === frame.baseContent;
    }
    context.drawImage = new Proxy(context.drawImage, {
      apply(draw, target: CanvasRenderingContext2D, args) {
        Reflect.apply(draw, target, args);
        const [source, ...coordinates] = args;
        const { canvas } = target;
        const previous = canvases.get(canvas);
        const clear = cleared.get(canvas);
        reset(canvas);
        if (!target.getTransform().isIdentity) return;
        const bitmap = source instanceof ImageBitmap;
        const frame = bitmap ? bitmaps.get(source) : source instanceof HTMLCanvasElement ? canvases.get(source) : undefined;
        if (!frame || canvas.width !== frame.width || canvas.height !== frame.height) return;
        const { x, y, width, height } = frame.rect;
        const patch = [x, y, width, height];
        const full = [0, 0, canvas.width, canvas.height];
        if (bitmap) {
          if (target.globalCompositeOperation !== 'copy' || !sameRect(coordinates, [x, y])) return;
          if (frame.baseEpoch === null ? !sameRect(patch, full) : !hasBase(previous, frame)) return;
          applied.add(frame);
        } else {
          const fullCopy = sameRect(coordinates, [0, 0]) && sameRect(clear?.rect, full);
          const patchCopy = sameRect(coordinates, [...patch, ...patch]) && sameRect(clear?.rect, patch) && hasBase(clear?.previous, frame);
          if (!fullCopy && !patchCopy) return;
        }
        canvases.set(canvas, frame);
        if (stage && isSlide(canvas)) paintedStageSize = stageSize(stage);
      },
    });

    Reflect.set(window, '__pptxNativePixelCapture', (slideId: string, mode: 'warm' | 'worker' | 'capture') => {
      const canvas = document.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]');
      if (!canvas || canvas.dataset.pptxInputReady !== 'true') return;
      const editor = canvas.closest('[data-testid="pptx-worker-editor"]');
      if (editor?.querySelector<HTMLElement>(`${buttons}[aria-current="page"]`)?.dataset.slideId !== slideId ||
        !editor?.querySelector('[data-testid="pptx-notes-textarea"]')) return;
      const currentStage = canvas.closest<HTMLElement>('[role="application"]');
      if (!currentStage) return;
      if (stage !== currentStage) {
        stageObserver.disconnect();
        stageObserver.observe(currentStage);
        stage = currentStage;
        lastStageResize = performance.now();
      }
      const { width, height } = canvas;
      const frame = latest.get(slideId);
      if (!frame || frame.width !== width || frame.height !== height || frame.received < lastFontActivity ||
        fontRequests !== 0 || document.fonts.status !== 'loaded' ||
        performance.now() - Math.max(lastReply, lastSlidePaint, lastStageResize) < 500) return;
      if (mode === 'warm') return applied.has(frame) || undefined;
      if (canvases.get(canvas) !== frame || !sameRect(paintedStageSize, stageSize(currentStage))) return;
      if (mode === 'worker') return true;
      return { width, height, dpr: devicePixelRatio, cssWidth: Number.parseFloat(canvas.style.width),
        cssHeight: Number.parseFloat(canvas.style.height), png: canvas.toDataURL() };
    });
  }, slideButtons);
}

async function displayedSlide(page: Page, name: string, buffer: Buffer) {
  await observeSlide(page);
  await page.goto('/?format=pptx');
  await page.locator('input[type=file]').last().setInputFiles({
    name, mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer,
  });
  const editor = page.getByTestId('pptx-worker-editor');
  const canvas = editor.getByTestId('pptx-slide-canvas');
  await expect(canvas).toHaveAttribute('data-pptx-input-ready', 'true', { timeout: 60_000 });
  await expect(canvas).toBeVisible();
  await expect(editor.getByTestId('pptx-notes-textarea')).toBeVisible();
  await page.evaluate(async () => { await document.fonts.ready; });
  const first = editor.locator(slideButtons).nth(0);
  const second = editor.locator(slideButtons).nth(1);
  await expect(first).toHaveAttribute('aria-current', 'page');
  const firstId = (await first.getAttribute('data-slide-id'))!;
  const secondId = (await second.getAttribute('data-slide-id'))!;
  async function waitForPaint(slideId: string, mode: 'warm' | 'worker' | 'capture') {
    return test.step(`${name} slide ${slideId} ${mode === 'warm' ? 'worker backing' : 'visible worker paint'}`, () =>
      page.waitForFunction(({ slideId, mode }) => Reflect.get(window, '__pptxNativePixelCapture')(slideId, mode) as true | Capture | undefined,
        { slideId, mode }, { timeout: 40_000 }));
  }
  await (await waitForPaint(firstId, 'warm')).dispose();
  await second.press('Enter');
  await (await waitForPaint(secondId, 'worker')).dispose();
  await first.press('Enter');
  const handle = await waitForPaint(firstId, 'capture');
  const capture = await handle.jsonValue() as Capture;
  await handle.dispose();
  return capture;
}

test.use({ deviceScaleFactor: 1 });
test.describe.configure({ mode: 'serial' });

test('PPTX worker slide pixels stay within native raster baselines', async ({ context }) => {
  test.setTimeout(300_000);
  const require = createRequire(import.meta.url);
  const binding = require('../../bindings/pptx-native/index.js') as typeof import('../../bindings/pptx-native/index.js');
  expect(binding.__napiBindingTarget).toBe('native');
  pixels.configureFonts(binding);
  await pixels.localFonts(context);
  const parity = await pixels.parity('pptx');
  const slide = 0;
  for (const { name, path } of fixtures) await test.step(name, async () => {
    const bytes = await readFile(new URL(path, import.meta.url));
    const page = await context.newPage();
    try {
      const capture = await displayedSlide(page, name, bytes);
      const document = binding.PptxDocument.openCollaborative(bytes, 1);
      const renderer = new binding.PptxRenderer();
      try {
        renderer.registerDefaultFonts(document, slide);
        const slideSize = JSON.parse(renderer.layoutSlideJson(document, slide)) as { width: number; height: number };
        const scale = capture.cssWidth * capture.dpr / slideSize.width;
        expect(capture.dpr).toBe(1);
        expect(Math.abs(capture.cssWidth * capture.dpr - capture.width)).toBeLessThanOrEqual(1);
        expect(Math.abs(capture.cssHeight * capture.dpr - capture.height)).toBeLessThanOrEqual(1);
        expect(Math.abs(slideSize.height * scale - capture.height)).toBeLessThanOrEqual(1);
        const png = renderer.renderPngTarget(document, JSON.stringify({ slide }), JSON.stringify({ scale }));
        const displayed = await pixels.decodePng(page, capture.png);
        const native = await pixels.decodePng(page, png);
        expect([displayed.width, displayed.height]).toEqual([capture.width, capture.height]);
        expect(Math.abs(displayed.width - native.width)).toBeLessThanOrEqual(1);
        expect(Math.abs(displayed.height - native.height)).toBeLessThanOrEqual(1);
        const width = Math.min(displayed.width, native.width);
        const height = Math.min(displayed.height, native.height);
        parity.check(name, pixels.crop(displayed, width, height, `${name} displayed raster`),
          pixels.crop(native, width, height, `${name} native raster`));
      } finally {
        renderer.free();
        document.free();
      }
    } finally {
      await page.close();
    }
  });
  await parity.save();
});
