import { readFile } from 'node:fs/promises';
import { readFileSync } from 'node:fs';
import { extname, resolve } from 'node:path';
import { expect, test, type Page } from 'playwright/test';
import pixels from './native-pixels';

const root = resolve(import.meta.dirname, '../..');
const fixtureDir = resolve(root, 'crates/vsdx-raster/tests/fixtures/parity');
const nativeDir = resolve(root, process.env.BETTEROFFICE_VSDX_NATIVE_PNG_DIR ?? 'target/vsdx-parity-png');
const fonts = parseFontManifest(readFileSync(resolve(fixtureDir, 'fonts.txt'), 'utf8'));
const contentTypes: Record<string, string> = { '.js': 'text/javascript', '.wasm': 'application/wasm' };
const fixtures = ['parity-shapes', 'parity-connectors', 'parity-picture', 'parity-text'];
const scale = 2;

function parseFontManifest(manifest: string) {
  const padding = /^[\p{White_Space}\uFEFF]|[\p{White_Space}\uFEFF]$/u;
  const families: { family: string; file: string }[] = [];
  for (const [index, rawLine] of manifest.split('\n').entries()) {
    const line = rawLine.endsWith('\r') ? rawLine.slice(0, -1) : rawLine;
    if (line === '') continue;
    const [family, file, extra] = line.split('\t');
    if (!family || !file || extra !== undefined || padding.test(family) || padding.test(file)) {
      throw new Error(`invalid fonts.txt line ${index + 1}: ${JSON.stringify(line)}`);
    }
    families.push({ family, file });
  }
  return families;
}

type VsdxPngModule = {
  initWasm(): Promise<void>;
  openDiagram(bytes: Uint8Array, options: { clientId: number; fonts: { family: string; bytes: Uint8Array }[] }): {
    renderPng(target: { page: number }, options: { scale: number }): Promise<Uint8Array>;
    dispose(): void;
  };
};

async function paint(page: Page, name: string) {
  const fixture = await readFile(resolve(fixtureDir, `${name}.vsdx`));
  await page.route('**/__vsdx/**', async (route) => {
    const path = new URL(route.request().url()).pathname.slice('/__vsdx/'.length);
    await route.fulfill({ body: await readFile(resolve(root, 'packages/vsdx/dist', path)), contentType: contentTypes[extname(path)] ?? 'application/octet-stream' });
  });
  await page.route('**/__fixture/parity.vsdx', route => route.fulfill({ body: fixture }));
  await Promise.all(fonts.map(({ file }) =>
    page.route(`**/__fixture/${file}`, async route =>
      route.fulfill({ body: await readFile(resolve(root, 'packages/fonts/assets', file)) }))));
  await page.goto('/');
  try {
    return await page.evaluate(async ({ scale, fonts }) => {
      const vsdx = await import(`${location.origin}/__vsdx/index.js`) as VsdxPngModule;
      await vsdx.initWasm();
      const bytes = new Uint8Array(await (await fetch('/__fixture/parity.vsdx')).arrayBuffer());
      const faces = await Promise.all(fonts.map(async ({ family, file }) => ({
        family,
        bytes: new Uint8Array(await (await fetch(`/__fixture/${file}`)).arrayBuffer()),
      })));
      const fallbacks: string[] = [];
      const contexts = [OffscreenCanvasRenderingContext2D.prototype, CanvasRenderingContext2D.prototype];
      const originals = contexts.map(context => context.fillText);
      for (const [index, context] of contexts.entries()) {
        context.fillText = function (this: never, text: string, ...rest: [number, number, number?]) {
          fallbacks.push(text);
          originals[index].call(this, text, ...rest);
        };
      }
      const diagram = vsdx.openDiagram(bytes, { clientId: 1, fonts: faces });
      try {
        const png = await diagram.renderPng({ page: 0 }, { scale });
        const url = await new Promise<string>((resolve, reject) => {
          const reader = new FileReader();
          reader.onload = () => resolve(reader.result as string);
          reader.onerror = () => reject(reader.error);
          reader.readAsDataURL(new Blob([png.slice()], { type: 'image/png' }));
        });
        return { url, fallbacks };
      } finally {
        diagram.dispose();
        for (const [index, context] of contexts.entries()) context.fillText = originals[index];
      }
    }, { scale, fonts });
  } finally {
    await page.unrouteAll({ behavior: 'wait' });
  }
}

test.use({ deviceScaleFactor: 1 });

test('VSDX parity font manifest accepts CRLF and rejects malformed rows', () => {
  const sample = 'Arial\tComicRelief-Regular.ttf\r\n'
    + '\r\n'
    + 'Noto Sans Hebrew\tNotoSansHebrew-Regular.ttf\r\n';
  expect(parseFontManifest(sample)).toEqual([
    { family: 'Arial', file: 'ComicRelief-Regular.ttf' },
    { family: 'Noto Sans Hebrew', file: 'NotoSansHebrew-Regular.ttf' },
  ]);
  for (const line of [
    '\uFEFFArial\tComicRelief-Regular.ttf\r\n',
    'Arial\tComicRelief-Regular.ttf\textra\r\n',
    'Arial\t ComicRelief-Regular.ttf\r\n',
    'Arial\r\n',
    'Arial\t\r\n',
    ' \r\n',
    'Arial\tComicRelief-Regular.ttf\r\r\n',
  ]) {
    expect(() => parseFontManifest(line)).toThrow('invalid fonts.txt line 1:');
  }
});

test('VSDX page painter pixels stay within native raster baselines', async ({ page }) => {
  expect(fonts).toEqual([
    { family: 'Arial', file: 'ComicRelief-Regular.ttf' },
    { family: 'Noto Sans Hebrew', file: 'NotoSansHebrew-Regular.ttf' },
    { family: 'Noto Sans Arabic', file: 'NotoSansArabic-Regular.ttf' },
  ]);
  const parity = await pixels.parity('vsdx');
  for (const name of fixtures) await test.step(name, async () => {
    const native = await readFile(resolve(nativeDir, `${name}.png`));
    const { url, fallbacks } = await paint(page, name);
    expect(fallbacks, `${name} paints registered text from engine outlines`).toEqual([]);
    parity.check(`${name}.vsdx`, await pixels.decodePng(page, url), await pixels.decodePng(page, native));
  });
  await parity.save();
});
