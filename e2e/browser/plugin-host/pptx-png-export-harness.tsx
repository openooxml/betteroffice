import { initWasm, openPresentation } from '@betteroffice/pptx';
import { openPresentationSession } from '@betteroffice/pptx/worker';
import { PptxEditor, type PptxAsyncEditorApi } from '@betteroffice/pptx-react';
import { createRoot } from 'react-dom/client';
import { peerlessSessionOpener } from '../../../packages/pptx-react/src/worker/usePeerlessPresentation';
import { createSessionWorker } from '../../../packages/pptx/src/session/sessionWorker.browser';
import type { AppFaceInput, FontLoading } from './pptx-png-export-probe';

async function file(path: string) {
  return new Uint8Array(await (await fetch(path)).arrayBuffer());
}

function slot() {
  const element = document.createElement('div');
  element.style.cssText = 'height: 400px; width: 800px';
  document.body.append(element);
  const root = createRoot(element);
  return {
    open(bytes: Uint8Array, worker: boolean) {
      return new Promise<PptxAsyncEditorApi>((resolve, reject) => {
        root.render(<PptxEditor file={bytes} fonts={[]} defaultFonts={false} experimentalSlicedFonts={false}
          experimentalWorkerOpen={worker} showToolbar={false} onReady={(api) => { resolve(api); }} onError={reject} />);
      });
    },
    close() { root.unmount(); element.remove(); },
  };
}

async function pngContext(bytes: Uint8Array) {
  const bitmap = await createImageBitmap(new Blob([new Uint8Array(bytes)], { type: 'image/png' }));
  const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
  const ctx = canvas.getContext('2d')!;
  try { ctx.drawImage(bitmap, 0, 0); } finally { bitmap.close(); }
  return ctx;
}

function regionInk(data: Uint8ClampedArray) {
  let ink = 0;
  for (let at = 0; at < data.length; at += 4) {
    if (Math.min(data[at]!, data[at + 1]!, data[at + 2]!) < 200) ink++;
  }
  return ink / (data.length / 4);
}

async function pictureRegions() {
  const open = peerlessSessionOpener.open;
  let workerOpens = 0;
  peerlessSessionOpener.open = (bytes, options) => {
    workerOpens++;
    return open(bytes, { ...options, worker: createSessionWorker });
  };
  const workerEditor = slot();
  const inThreadEditor = slot();
  await initWasm();
  const bytes = await file('/__pictures');
  const direct = openPresentation(bytes);
  const legacy = await openPresentationSession(bytes, { worker: createSessionWorker });
  try {
    const [page, worker] = await Promise.all([inThreadEditor.open(bytes, false), workerEditor.open(bytes, true)]);
    if (workerOpens !== 1) throw new Error(`Expected one worker editor, got ${workerOpens}`);
    const [pageHandle, workerHandle] = await Promise.all([page.handleAsync(), worker.handleAsync()]);
    const target = { slide: 0 };
    const options = { scale: 2 };
    const pngs = await Promise.all([
      direct.renderPng(target, options), legacy.call.renderPng(target, options),
      pageHandle.renderPng(target, options), workerHandle.renderPng(target, options),
    ]);
    const canvases = await Promise.all(pngs.map(pngContext));
    return direct.layoutSlide(0).primitives.filter((primitive) => primitive.kind === 'image').map(({ name, x, y, w, h }) => {
      const { scale } = options;
      const regions = canvases.map((ctx) => ctx.getImageData(Math.ceil(x * scale), Math.ceil(y * scale),
        Math.floor(w * scale), Math.floor(h * scale)).data);
      const [reference, ...routes] = regions;
      return { name, ink: regions.map(regionInk), match: routes.map((region) => {
        let matches = 0;
        for (let at = 0; at < region.length; at += 4) {
          if ([0, 1, 2, 3].every((channel) => Math.abs(region[at + channel]! - reference![at + channel]!) <= 8)) matches++;
        }
        return matches / (region.length / 4);
      }) };
    });
  } finally {
    direct.dispose();
    await legacy.dispose();
    workerEditor.close();
    inThreadEditor.close();
    peerlessSessionOpener.open = open;
  }
}

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((settle) => { resolve = settle; });
  return { promise, resolve };
}

function retirementProbe(releasePageDecode: () => void) {
  const worker = new Worker(new URL('./pptx-png-export-worker.ts', import.meta.url), { type: 'module' });
  const channel = new MessageChannel();
  const workerClosedBitmaps = deferred<number>();
  const transportClosed = deferred<void>();
  channel.port1.onmessage = (event: MessageEvent<number>) => workerClosedBitmaps.resolve(event.data);
  worker.postMessage(null, [channel.port2]);
  const terminate = worker.terminate.bind(worker);
  const listeners = new Set<EventListenerOrEventListenerObject>();
  const add = worker.addEventListener.bind(worker);
  const remove = worker.removeEventListener.bind(worker);
  worker.addEventListener = (type: string, listener: EventListenerOrEventListenerObject, options?: boolean | AddEventListenerOptions) => {
    if (type === 'message') listeners.add(listener);
    add(type, listener, options);
  };
  worker.removeEventListener = (type: string, listener: EventListenerOrEventListenerObject, options?: boolean | EventListenerOptions) => {
    if (type === 'message') listeners.delete(listener);
    remove(type, listener, options);
  };
  worker.terminate = () => {
    terminate();
    releasePageDecode();
    transportClosed.resolve();
  };
  return { worker, workerClosedBitmaps, transportClosed, listeners, close() { terminate(); channel.port1.close(); } };
}

async function replaceDuringExport() {
  const [before, after] = await Promise.all([file('/__pictures'), file('/__replacement')]);
  const editor = slot();
  const originalOpen = peerlessSessionOpener.open;
  const originalBitmap = globalThis.createImageBitmap;
  const originalClose = ImageBitmap.prototype.close;
  const entered = deferred<void>();
  const release = deferred<void>();
  const old = retirementProbe(release.resolve);
  let pageBitmapClosed = false;
  let held: ImageBitmap | undefined;
  let decodes = 0;
  let opened = 0;
  peerlessSessionOpener.open = (bytes, options) => originalOpen(bytes, {
    ...options, worker: ++opened === 1 ? () => old.worker : createSessionWorker,
  });
  globalThis.createImageBitmap = (async (...args: Parameters<typeof createImageBitmap>) => {
    const bitmap = await Reflect.apply(originalBitmap, globalThis, args);
    const source = args[0];
    if (source instanceof OffscreenCanvas && source.width === 288 && source.height === 288 && ++decodes === 2) {
      held = bitmap;
      entered.resolve();
      await release.promise;
    }
    return bitmap;
  }) as typeof createImageBitmap;
  ImageBitmap.prototype.close = function () {
    originalClose.call(this);
    if (this === held) pageBitmapClosed = true;
  };
  try {
    const original = await editor.open(before, true);
    const originalHandle = await original.handleAsync();
    const exported = originalHandle.renderPng({ slide: 0 }, { scale: 2 }).then(
      () => false, () => true,
    );
    await entered.promise;
    const workerClosedBitmaps = await old.workerClosedBitmaps.promise;
    const replacement = editor.open(after, true);
    await old.transportClosed.promise;
    const listeners = old.listeners.size;
    const current = await replacement;
    const currentHandle = await current.handleAsync();
    const png = await currentHandle.renderPng({ slide: 0 }, { scale: 2 });
    const canvas = await pngContext(png);
    return { workerClosedBitmaps, pageBitmapClosed, listeners, oldExportRejected: await exported,
      newPixel: Array.from(canvas.getImageData(200, 200, 1, 1).data) };
  } finally {
    release.resolve();
    editor.close();
    old.close();
    peerlessSessionOpener.open = originalOpen;
    globalThis.createImageBitmap = originalBitmap;
    ImageBitmap.prototype.close = originalClose;
  }
}

async function appFacePng(face: AppFaceInput, fontLoading: FontLoading) {
  const open = peerlessSessionOpener.open;
  peerlessSessionOpener.open = (bytes, options) => open(bytes, { ...options, worker: createSessionWorker });
  const element = document.createElement('div');
  element.style.cssText = 'height: 400px; width: 800px';
  document.body.append(element);
  const root = createRoot(element);
  try {
    const bytes = await file('/__app_face_deck');
    const fonts = face === 'control' ? [] : [{ family: 'Synthetic', ...('data' in face ? { data: Uint8Array.from(face.data) } : face) }];
    const api = await new Promise<PptxAsyncEditorApi>((resolve, reject) => {
      root.render(<PptxEditor file={bytes} fontSource={{ bundled: { packs: [] } }} fontLoading={fontLoading} fonts={fonts}
        experimentalWorkerOpen showToolbar={false} onReady={resolve} onError={reject} />);
    });
    const png = await (await api.handleAsync()).renderPng({ slide: 0 }, { scale: 2 });
    return Array.from(png, (byte) => String.fromCharCode(byte)).join('');
  } finally {
    root.unmount();
    element.remove();
    peerlessSessionOpener.open = open;
  }
}

window.pptxPngProbe = { pictureRegions, replaceDuringExport, appFacePng };
