import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { expect, test, type Page } from 'playwright/test';
import pixels from './native-pixels';

const fixtures = [
  { name: 'betteroffice-demo.pptx', path: '../../apps/demo/public/betteroffice-demo.pptx' },
  { name: 'text-overflow.pptx', path: '../../crates/pptx-render/tests/fixtures/text-overflow.pptx' },
];
const slideButtons = '[data-pptx-slide-strip] button[data-slide-id]';
type Capture = { width: number; height: number; dpr: number; cssWidth: number; cssHeight: number; png: string };
type RasterReply = {
  kind: 'raster'; slideId: string; frameEpoch: number; factor: number;
  baseEpoch: number | null; content: number; baseContent: number | null;
  rect: { x: number; y: number; width: number; height: number };
  bitmap: ImageBitmap; width: number; height: number;
};
type RenderReply = RasterReply
  | { kind: 'font-generation'; fonts: number }
  | { kind: 'prerender'; slideId: string; bitmap: ImageBitmap; width: number; height: number }
  | { kind: string };
type RenderRequest = { kind?: string; faces?: readonly unknown[]; port?: MessagePort };

async function observeSlide(page: Page) {
  await page.addInitScript((buttons) => {
    type Frame = Omit<RasterReply, 'bitmap'> & { received: number };
    const bitmaps = new WeakMap<ImageBitmap, Frame>();
    const prerenders = new WeakMap<ImageBitmap, Frame>();
    const canvases = new WeakMap<HTMLCanvasElement, Frame>();
    const applied = new WeakSet<Frame>();
    const appliedKeys = new Set<string>();
    const log: string[] = [];
    const note = (entry: string) => { log.push(entry); if (log.length > 60) log.shift(); };
    const latest = new Map<string, Frame>();
    let lastReply = 0;
    let lastFontActivity = 0;
    let fontRequests = 0;
    let lastSlidePaint = 0;
    let lastStageResize = 0;
    let stage: HTMLElement | null = null;
    const stageObserver = new ResizeObserver(() => { lastStageResize = performance.now(); });
    const isSlide = (canvas: HTMLCanvasElement) => canvas.dataset.testid === 'pptx-slide-canvas';

    function receive(reply: RenderReply | undefined, fromRenderPort: boolean) {
      if (!reply || typeof reply.kind !== 'string') return;
      const now = performance.now();
      lastReply = now;
      const described = reply as RasterReply;
      note(`reply:${fromRenderPort ? 'port' : 'worker'}:${reply.kind}:${described.slideId ?? ''}:content=${described.content ?? ''}:epoch=${described.frameEpoch ?? ''}`);
      if (reply.kind === 'font-generation') {
        if (fromRenderPort && fontRequests > 0) fontRequests--;
        lastFontActivity = now;
        return;
      }
      if (reply.kind === 'prerender') {
        const prerender = reply as Extract<RenderReply, { kind: 'prerender' }>;
        prerenders.set(prerender.bitmap, {
          kind: 'raster', slideId: prerender.slideId, frameEpoch: -1, factor: -1, baseEpoch: null,
          content: -1, baseContent: null, rect: { x: 0, y: 0, width: prerender.width, height: prerender.height },
          width: prerender.width, height: prerender.height, received: now,
        });
        return;
      }
      if (reply.kind !== 'raster') return;
      fontRequests = 0;
      const { bitmap, ...rest } = reply as RasterReply;
      const frame: Frame = { ...rest, received: now };
      bitmaps.set(bitmap, frame);
      if (frame.content > (latest.get(frame.slideId)?.content ?? -1)) latest.set(frame.slideId, frame);
    }

    const ports = new WeakMap<MessagePort, MessagePort>();
    const NativeMessageChannel = window.MessageChannel;
    window.MessageChannel = class extends NativeMessageChannel {
      constructor() {
        super();
        ports.set(this.port2, this.port1);
        this.port1.addEventListener('message', (event: MessageEvent<RenderReply>) => receive(event.data, true), true);
      }
    };
    const NativeWorker = window.Worker;
    window.Worker = class extends NativeWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        this.addEventListener('message', (event: MessageEvent<{ pptxRender?: RenderReply }>) => {
          receive(event.data?.pptxRender, false);
        }, true);
        this.postMessage = new Proxy(this.postMessage, {
          apply(send, worker, args) {
            const request = args[0] as RenderRequest | null;
            const port = request?.kind === 'pptx-render-environment' && request.port && ports.get(request.port);
            if (port) {
              port.postMessage = new Proxy(port.postMessage, {
                apply(post, target, messages) {
                  const render = messages[0] as RenderRequest;
                  if (render.kind === 'fonts' && render.faces?.length) {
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

    for (const dimension of ['width', 'height'] as const) {
      const property = Object.getOwnPropertyDescriptor(HTMLCanvasElement.prototype, dimension)!;
      Object.defineProperty(HTMLCanvasElement.prototype, dimension, {
        ...property,
        set(this: HTMLCanvasElement, value: number) {
          property.set!.call(this, value);
          canvases.delete(this);
          if (isSlide(this)) {
            lastSlidePaint = performance.now();
            lastStageResize = lastSlidePaint;
          }
        },
      });
    }
    const context = CanvasRenderingContext2D.prototype;
    const clear = context.clearRect;
    context.clearRect = function (this: CanvasRenderingContext2D, x, y, width, height) {
      clear.call(this, x, y, width, height);
      if (!isSlide(this.canvas)) return;
      lastSlidePaint = performance.now();
      if (this.getTransform().isIdentity && x === 0 && y === 0 && width === this.canvas.width && height === this.canvas.height) {
        canvases.delete(this.canvas);
      }
    };
    const fullDraw = (coords: number[], canvas: HTMLCanvasElement) =>
      (coords.length === 2 && coords[0] === 0 && coords[1] === 0) ||
      (coords.length === 4 && coords[0] === 0 && coords[1] === 0 && coords[2] === canvas.width && coords[3] === canvas.height) ||
      (coords.length === 8 && coords[0] === 0 && coords[1] === 0 && coords[2] === canvas.width && coords[3] === canvas.height &&
        coords[4] === 0 && coords[5] === 0 && coords[6] === canvas.width && coords[7] === canvas.height);
    context.drawImage = new Proxy(context.drawImage, {
      apply(draw, target: CanvasRenderingContext2D, args) {
        Reflect.apply(draw, target, args);
        const [source, ...coords] = args as [CanvasImageSource, ...number[]];
        const { canvas } = target;
        if (isSlide(canvas)) lastSlidePaint = performance.now();
        if (source instanceof ImageBitmap) {
          const frame = bitmaps.get(source);
          if (!frame) note(`draw:unknown-bitmap:${isSlide(canvas) ? 'slide' : 'backing'}`);
          if (frame) {
            const atRect = coords.length === 2 && coords[0] === frame.rect.x && coords[1] === frame.rect.y;
            if (target.globalCompositeOperation !== 'copy' || !atRect) return;
            if (isSlide(canvas)) {
              const previous = canvases.get(canvas);
              if (frame.baseEpoch === null || (previous?.slideId === frame.slideId && previous.content === frame.baseContent)) {
                canvases.set(canvas, frame);
              }
            } else {
              canvases.set(canvas, frame);
              applied.add(frame);
              appliedKeys.add(`${frame.slideId}:${frame.content}`);
              note(`draw:applied:${frame.slideId}:content=${frame.content}`);
            }
            return;
          }
          const prerender = prerenders.get(source);
          if (prerender && isSlide(canvas) && coords.length === 2 && coords[0] === 0 && coords[1] === 0) {
            const frame = latest.get(prerender.slideId);
            if (frame && frame.width === canvas.width && frame.height === canvas.height) canvases.set(canvas, frame);
          }
          return;
        }
        if (!(source instanceof HTMLCanvasElement)) return;
        const frame = canvases.get(source);
        if (!isSlide(canvas)) {
          if (frame && fullDraw(coords, canvas)) canvases.set(canvas, frame);
          return;
        }
        if (!frame) {
          if (fullDraw(coords, canvas)) canvases.delete(canvas);
          return;
        }
        if (canvas.width !== frame.width || canvas.height !== frame.height) return;
        if (fullDraw(coords, canvas)) {
          canvases.set(canvas, frame);
          return;
        }
        if (coords.length !== 8) return;
        const previous = canvases.get(canvas);
        const [sx, sy, sw, sh, dx, dy, dw, dh] = coords as [number, number, number, number, number, number, number, number];
        if (sx === frame.rect.x && sy === frame.rect.y && sw === frame.rect.width && sh === frame.rect.height &&
          dx === frame.rect.x && dy === frame.rect.y && dw === sw && dh === sh && previous?.slideId === frame.slideId &&
          frame.baseEpoch !== null && previous.content === frame.baseContent) canvases.set(canvas, frame);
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
      const frame = latest.get(slideId);
      if (!frame) return;
      if (mode === 'warm') return applied.has(frame) || undefined;
      if (canvases.get(canvas) !== frame || frame.width !== canvas.width || frame.height !== canvas.height) return;
      if (frame.received < lastFontActivity || fontRequests !== 0 || document.fonts.status !== 'loaded') return;
      if (performance.now() - Math.max(lastReply, lastSlidePaint, lastStageResize, lastFontActivity) < 500) return;
      if (mode === 'worker') return true;
      return { width: canvas.width, height: canvas.height, dpr: devicePixelRatio,
        cssWidth: Number.parseFloat(canvas.style.width), cssHeight: Number.parseFloat(canvas.style.height),
        png: canvas.toDataURL() };
    });
    Reflect.set(window, '__pptxNativePixelCaptureState', (slideId: string) => {
      const canvas = document.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]');
      const editor = canvas?.closest('[data-testid="pptx-worker-editor"]');
      const backed = canvas ? canvases.get(canvas) : undefined;
      const now = performance.now();
      return {
        wantedSlideId: slideId,
        currentSlideId: editor?.querySelector<HTMLElement>(`${buttons}[aria-current="page"]`)?.dataset.slideId ?? null,
        inputReady: canvas?.dataset.pptxInputReady ?? null,
        hasNotes: !!editor?.querySelector('[data-testid="pptx-notes-textarea"]'),
        canvasSize: canvas ? [canvas.width, canvas.height] : null,
        latest: [...latest.entries()].map(([id, frame]) => ({ id, content: frame.content, frameEpoch: frame.frameEpoch,
          factor: frame.factor, baseEpoch: frame.baseEpoch, width: frame.width, height: frame.height,
          receivedAgoMs: Math.round(now - frame.received) })),
        applied: [...appliedKeys],
        slideBackedBy: backed ? { slideId: backed.slideId, content: backed.content } : null,
        fontRequests, fontsStatus: document.fonts.status,
        lastReplyAgoMs: lastReply ? Math.round(now - lastReply) : null,
        lastFontActivityAgoMs: lastFontActivity ? Math.round(now - lastFontActivity) : null,
        lastSlidePaintAgoMs: lastSlidePaint ? Math.round(now - lastSlidePaint) : null,
        log: [...log],
      };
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
  await expect(second).toBeVisible();
  const firstId = (await first.getAttribute('data-slide-id'))!;
  const secondId = (await second.getAttribute('data-slide-id'))!;
  async function waitForPaint(slideId: string, mode: 'warm' | 'worker' | 'capture') {
    return test.step(`${name} slide ${slideId} ${mode === 'warm' ? 'worker backing' : 'visible worker paint'}`, async () => {
      try {
        return await page.waitForFunction(({ slideId, mode }) => Reflect.get(window, '__pptxNativePixelCapture')(slideId, mode) as true | Capture | undefined,
          { slideId, mode }, { timeout: 60_000 });
      } catch (error) {
        const state = await page.evaluate((id) => Reflect.get(window, '__pptxNativePixelCaptureState')?.(id), slideId)
          .catch(() => undefined);
        console.log(`[pptx-native-pixels] ${name} slide ${slideId} mode=${mode} timed out; probe state: ${JSON.stringify(state)}`);
        throw error;
      }
    });
  }
  await (await waitForPaint(firstId, 'warm')).dispose();
  await second.click();
  await expect(first).not.toHaveAttribute('aria-current', 'page');
  await (await waitForPaint(secondId, 'worker')).dispose();
  await first.click();
  await expect(first).toHaveAttribute('aria-current', 'page');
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
