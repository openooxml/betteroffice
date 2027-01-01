import { test, expect } from 'playwright/test';
import { createServer } from 'node:http';
import type { AddressInfo } from 'node:net';
import { readFile } from 'node:fs/promises';
import { extname, resolve, sep } from 'node:path';
import { pngPicturesFixture } from '../../packages/pptx/test/__fixtures__/pngPicturesFixture';
import type { SlideDisplayList } from '../../packages/pptx/src/types';
import { photoFile, PHOTOS } from '../photo-files';

const root = resolve(import.meta.dirname, '../..');
const types: Record<string, string> = { '.js': 'text/javascript', '.mjs': 'text/javascript', '.wasm': 'application/wasm', '.json': 'application/json' };
const fontPackages = ['fonts', 'fonts-latin', 'fonts-intl', 'fonts-cjk'];
const fontEntry = (name: string, entry = 'index') => `/npm/@betteroffice/${name}/dist/${entry}.js`;
const imports = Object.fromEntries(fontPackages.map((name) => [`@betteroffice/${name}`, fontEntry(name)]));
/** A worker has no import map, so the served modules name the font packages by URL, as a bundler would resolve them. */
const resolveFontSpecifiers = (code: string) => code.replace(
  /(["'])@betteroffice\/(fonts(?:-latin|-intl|-cjk)?)(?:\/(progressive|cdn))?\1/g,
  (_match, quote: string, name: string, entry?: string) => `${quote}${fontEntry(name, entry)}${quote}`,
);

async function servePngExports(pictures?: (origin: string) => Promise<Uint8Array>) {
  const svgResourcesServed: string[] = [];
  const server = createServer(async (request, response) => {
    const path = new URL(request.url ?? '/', 'http://x').pathname;
    try {
      if (path.startsWith('/__svg-')) {
        svgResourcesServed.push(path);
        return response.writeHead(200, { 'content-type': 'image/svg+xml' })
          .end('<svg xmlns="http://www.w3.org/2000/svg" width="300" height="300"><rect width="300" height="300" fill="red"/></svg>');
      }
      if (path === '/') {
        return response.writeHead(200, { 'content-type': 'text/html' })
          .end(`<!doctype html><title>png</title><script type="importmap">${JSON.stringify({ imports })}</script>`);
      }
      if (path === '/__deck') return response.writeHead(200).end(await readFile(resolve(root, 'apps/demo/public/betteroffice-demo.pptx')));
      if (path === '/__pictures' && pictures) {
        return response.writeHead(200).end(await pictures(`http://${request.headers.host}`));
      }
      if (path === '/__font') return response.writeHead(200).end(await readFile(resolve(root, 'crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')));
      const fonts = /^\/npm\/@betteroffice\/([a-z-]+)\/((?:dist|assets)\/.+)$/.exec(path);
      const directory = fonts ? resolve(root, 'packages', fonts[1]) : resolve(root, 'packages/pptx/dist');
      if (fonts && !fontPackages.includes(fonts[1])) return response.writeHead(404).end();
      const file = resolve(directory, fonts ? fonts[2] : path.replace('/__pptx/', ''));
      if (!file.startsWith(directory + sep)) return response.writeHead(404).end();
      const body = await readFile(file);
      response.writeHead(200, { 'content-type': types[extname(file)] ?? 'application/octet-stream' })
        .end(/\.m?js$/.test(file) ? resolveFontSpecifiers(body.toString('utf8')) : body);
    } catch { response.writeHead(404).end(); }
  }).listen(0, '127.0.0.1');
  await new Promise((ready) => server.once('listening', ready));
  return { server, svgResourcesServed, origin: `http://127.0.0.1:${(server.address() as AddressInfo).port}` };
}

test('a slide exports through the canvas with the registered faces, in the page and in a worker session', async ({ page }) => {
  const { server, origin } = await servePngExports();
  try {
    await page.goto(origin);
    const result = await page.evaluate(async () => {
      const pptx = await import(`${location.origin}/__pptx/index.js`);
      await pptx.initWasm();
      const deck = new Uint8Array(await (await fetch('/__deck')).arrayBuffer());
      const font = new Uint8Array(await (await fetch('/__font')).arrayBuffer());
      const fonts = [{ family: 'Liberation Sans', bytes: font }];
      const inspect = async (png: Uint8Array) => {
        const bitmap = await createImageBitmap(new Blob([new Uint8Array(png)], { type: 'image/png' }));
        const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
        const ctx = canvas.getContext('2d')!;
        ctx.drawImage(bitmap, 0, 0);
        const data = ctx.getImageData(0, 0, bitmap.width, bitmap.height).data;
        let colored = 0;
        let mask = '';
        for (let index = 0; index < data.length; index += 4) {
          const ink = data[index] < 200 || data[index + 1] < 200 || data[index + 2] < 200;
          if (ink) colored++;
          if (index % 64 === 0) mask += ink ? '1' : '0';
        }
        return { width: bitmap.width, height: bitmap.height, colored, mask };
      };
      const handle = pptx.openPresentation(deck, { clientId: 1, fonts });
      const layout = handle.layoutSlide(0);
      const shown = await inspect(await handle.renderPng({ slide: 0 }, { scale: 2 }));
      const byId = await inspect(await handle.renderPng({ slide: handle.snapshot().slides[0].id }, { scale: 2 }));
      handle.dispose();
      const worker = await import(`${location.origin}/__pptx/worker.js`);
      const session = await worker.openPresentationSession(deck, { clientId: 2, fonts });
      let fromWorker;
      try { fromWorker = await inspect(await session.call.renderPng({ slide: 0 }, { scale: 2 })); }
      finally { await session.dispose(); }
      return { expected: [Math.ceil(layout.width * 2), Math.ceil(layout.height * 2)], shown, byId, fromWorker };
    });
    expect([result.shown.width, result.shown.height]).toEqual(result.expected);
    expect(result.shown.colored, 'the slide paints').toBeGreaterThan(1000);
    expect(result.byId).toEqual(result.shown);
    expect(result.fromWorker).toEqual(result.shown);
  } finally { server.close(); }
});

test('PNG picture regions match in the page and both worker exports with inert SVG resources and scripts', async ({ page }) => {
  const svg = (more = '') => `<svg xmlns="http://www.w3.org/2000/svg" width="300" height="300"><rect id="patch" width="300" height="300" fill="#22aacc"/>${more}</svg>`;
  const { server, svgResourcesServed, origin } = await servePngExports(async (base) => pngPicturesFixture([
    { name: 'external.svg', bytes: svg(`<image href="${base}/__svg-external" width="300" height="300"/>`) },
    { name: 'vector.emf', bytes: await readFile(resolve(root, 'crates/ooxml-metafile/tests/fixtures/shapes.emf')) },
    { name: 'vector.wmf', bytes: await readFile(resolve(root, 'crates/ooxml-metafile/tests/fixtures/shapes.wmf')) },
    { name: 'malformed.svg', bytes: '<svg xmlns="http://www.w3.org/2000/svg"><rect></svg>' },
    { name: 'script.svg', bytes: svg(`<script>document.getElementById('patch').setAttribute('fill', 'red'); fetch('${base}/__svg-script');</script>`) },
    { name: 'truncated.emf', bytes: (await readFile(resolve(root, 'crates/ooxml-metafile/tests/fixtures/shapes.emf'))).subarray(0, 44) },
    { name: 'plain.svg', bytes: svg() },
  ]));
  const svgRequests: string[] = [];
  page.on('request', (request) => { if (request.url().startsWith(`${origin}/__svg-`)) svgRequests.push(request.url()); });
  try {
    await page.goto(origin);
    const result = await page.evaluate(async () => {
      const pptx = await import(`${location.origin}/__pptx/index.js`);
      const worker = await import(`${location.origin}/__pptx/worker.js`);
      await pptx.initWasm();
      const deck = new Uint8Array(await (await fetch('/__pictures')).arrayBuffer());
      const direct = pptx.openPresentation(deck);
      const session = await worker.openPresentationSession(deck);
      const editor = worker.createPptxWorkerSession(deck, { defaultFonts: false });
      try {
        const client = await editor.ready;
        const target = { slide: 0 };
        const options = { scale: 1.5 };
        const layout: SlideDisplayList = direct.layoutSlide(0);
        const pictures = layout.primitives.filter((primitive) => primitive.kind === 'image');
        const canvases: OffscreenCanvasRenderingContext2D[] = [];
        for (const png of await Promise.all([direct.renderPng(target, options), session.call.renderPng(target, options),
          client.renderPng(target, options)])) {
          const bitmap = await createImageBitmap(new Blob([new Uint8Array(png)], { type: 'image/png' }));
          const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
          const ctx = canvas.getContext('2d')!;
          try { ctx.drawImage(bitmap, 0, 0); } finally { bitmap.close(); }
          canvases.push(ctx);
        }
        return pictures.map(({ name, x, y, w, h }) => {
          const width = Math.floor(w * options.scale);
          const height = Math.floor(h * options.scale);
          const region = canvases.map((ctx) => ctx.getImageData(Math.ceil(x * options.scale), Math.ceil(y * options.scale), width, height).data);
          const first = region[0]!;
          const pixels = first.length / 4;
          const center = (Math.floor(height / 2) * width + Math.floor(width / 2)) * 4;
          return {
            name,
            ink: region.map((data) => {
              let colored = 0;
              for (let at = 0; at < data.length; at += 4) {
                if (Math.min(data[at]!, data[at + 1]!, data[at + 2]!) < 200) colored++;
              }
              return colored / pixels;
            }),
            match: region.slice(1).map((data) => {
              let matching = 0;
              for (let at = 0; at < data.length; at += 4) {
                if ([0, 1, 2, 3].every((channel) => Math.abs(data[at + channel]! - first[at + channel]!) <= 8)) matching++;
              }
              return matching / pixels;
            }),
            sample: region.map((data) => Array.from(data.slice(center, center + 4))),
          };
        });
      } finally { direct.dispose(); await Promise.all([session.dispose(), editor.dispose()]); }
    });
    expect(result.map(({ name }) => name).sort()).toEqual(['external.svg', 'malformed.svg', 'plain.svg', 'script.svg', 'truncated.emf', 'vector.emf', 'vector.wmf']);
    expect(svgRequests).toEqual([]);
    expect(svgResourcesServed).toEqual([]);
    const plain = result.find(({ name }) => name === 'plain.svg')!.sample;
    expect(plain).toHaveLength(3);
    for (const [index, pixel] of plain.entries()) {
      for (const other of plain.slice(index + 1)) {
        for (const [channel, value] of pixel.entries()) expect(Math.abs(value - other[channel]), 'plain.svg routes agree').toBeLessThanOrEqual(8);
      }
    }
    for (const { name, ink, match, sample } of result) {
      for (const share of match) expect(share, `${name} within 8 per channel`).toBeGreaterThanOrEqual(0.95);
      for (const share of ink) {
        if (name === 'malformed.svg' || name === 'truncated.emf') expect(share, name).toBe(0);
        else expect(share, name).toBeGreaterThan(0.02);
      }
      if (name === 'script.svg') {
        expect(sample).toHaveLength(plain.length);
        for (const [route, pixel] of sample.entries()) {
          for (const [channel, value] of pixel.entries()) expect(Math.abs(value - plain[route][channel]), `${name} matches plain.svg`).toBeLessThanOrEqual(8);
        }
      }
      if (name === 'external.svg') {
        expect(sample).toHaveLength(3);
        for (const [index, pixel] of sample.entries()) {
          expect(pixel[0] - Math.max(pixel[1], pixel[2]), `${name} shows no red external image`).toBeLessThan(20);
          for (const other of sample.slice(index + 1)) {
            for (const [channel, value] of pixel.entries()) expect(Math.abs(value - other[channel]), `${name} routes agree`).toBeLessThanOrEqual(8);
          }
        }
      }
    }
  } finally { server.close(); }
});

test('a photo stands in the PNG as its box says, in the page and in both worker exports', async ({ page }) => {
  const photos = PHOTOS.filter(([, , rotation]) => !rotation);
  const { server, origin } = await servePngExports(() => photoFile('pptx', photos));
  try {
    await page.goto(origin);
    const routes = await page.evaluate(async () => {
      const pptx = await import(`${location.origin}/__pptx/index.js`);
      const worker = await import(`${location.origin}/__pptx/worker.js`);
      await pptx.initWasm();
      const deck = new Uint8Array(await (await fetch('/__pictures')).arrayBuffer());
      const direct = pptx.openPresentation(deck);
      const session = await worker.openPresentationSession(deck);
      const editor = worker.createPptxWorkerSession(deck, { defaultFonts: false });
      try {
        const client = await editor.ready;
        const layout: SlideDisplayList = direct.layoutSlide(0);
        const pictures = layout.primitives.filter((primitive) => primitive.kind === 'image');
        return await Promise.all([direct, session.call, client].map(async (route) => {
          const png = await route.renderPng({ slide: 0 }, { scale: 1 });
          const bitmap = await createImageBitmap(new Blob([new Uint8Array(png)], { type: 'image/png' }));
          const ctx = new OffscreenCanvas(bitmap.width, bitmap.height).getContext('2d')!;
          ctx.drawImage(bitmap, 0, 0);
          return pictures.map(({ x, y, w, h }) => [[0.25, 0.25], [0.75, 0.25], [0.25, 0.75], [0.75, 0.75]].map(([right, down]) => {
            const color = [...ctx.getImageData(Math.round(x + w * right!), Math.round(y + h * down!), 1, 1).data].slice(0, 3);
            return ({ '100': 'R', '010': 'G', '001': 'B', '110': 'Y' } as Record<string, string>)[color.map((value) => value > 128 ? 1 : 0).join('')] ?? '?';
          }).join(''));
        }));
      } finally { direct.dispose(); await Promise.all([session.dispose(), editor.dispose()]); }
    });
    expect(routes).toEqual(Array.from({ length: 3 }, () => photos.map(([, , , quarters]) => quarters)));
  } finally { server.close(); }
});
