import { createServer, type Server } from 'node:http';
import type { AddressInfo } from 'node:net';
import { readdir, readFile } from 'node:fs/promises';
import { extname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { expect, test } from 'playwright/test';
import JSZip from 'jszip';

const dist = fileURLToPath(new URL('../../apps/desktop/dist/', import.meta.url));
const types: Record<string, string> = {
  '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.wasm': 'application/wasm',
};
const faces = ['Caladea-Regular', 'Carlito-Regular', 'LiberationSans-Regular', 'LiberationSerif-Regular'];
const faceOf = (path: string) => /([A-Za-z]+-[A-Za-z]+)(?:[.-][\w-]+)?\.ttf(?:[.-][\w-]+)?\.zst$/.exec(path)?.[1];

async function documentBytes() {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  const run = (family: string, text: string) => `<w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:cs="${family}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${run('Calibri', 'One short paragraph. ')}${run('Cambria', 'And a second run.')}</w:p></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Serves the built app with long-lived cache headers: the preview server answers every asset with `no-cache`. */
async function serve(warmUp: string): Promise<{ server: Server; origin: string; served: string[] }> {
  const served: string[] = [];
  const server = createServer(async (request, response) => {
    const { pathname } = new URL(request.url!, 'http://localhost');
    const file = resolve(dist, `.${decodeURIComponent(pathname)}`);
    if (pathname === '/') {
      const html = await readFile(join(dist, 'index.html'), 'utf8');
      response.writeHead(200, { 'content-type': 'text/html', 'cache-control': 'no-cache' }).end(html.replace('<head>', `<head>${warmUp}`));
      return;
    }
    const body = file.startsWith(dist) ? await readFile(file).catch(() => undefined) : undefined;
    const face = faceOf(pathname);
    if (face) served.push(face);
    if (!body) return void response.writeHead(404).end();
    response.writeHead(200, {
      'content-type': types[extname(file)] ?? 'application/octet-stream', 'cache-control': 'public, max-age=31536000, immutable',
    }).end(body);
  });
  await new Promise<void>((ready) => server.listen(0, '127.0.0.1', ready));
  return { server, origin: `http://127.0.0.1:${(server.address() as AddressInfo).port}`, served };
}

for (const warm of [false, true]) {
  // Playwright turns the HTTP cache off for a context with a route, so this test counts requests at the server.
  test(`docx fonts ${warm ? 'a host fetched during HTML parse are not downloaded again' : 'are downloaded once each'}`, async ({ page }) => {
    const urls = (await readdir(join(dist, 'assets'))).filter((name) => faces.includes(faceOf(name) ?? '')).map((name) => `/assets/${name}`);
    expect(urls).toHaveLength(faces.length);
    const { server, origin, served } = await serve(warm ? `<script>window.warmUp = Promise.all(${JSON.stringify(urls)}.map(async (url) => (await fetch(url)).arrayBuffer()))</script>` : '');
    try {
      await page.goto(`${origin}/?format=docx`);
      await page.evaluate(async () => { await (window as unknown as { warmUp?: Promise<unknown> }).warmUp; });
      expect([...served].sort()).toEqual(warm ? faces : []);
      await page.locator('input[type=file]').last().setInputFiles({
        name: 'fonts.docx', mimeType: 'application/octet-stream', buffer: await documentBytes(),
      });
      await expect(page.locator('[data-docx-worker-editor]')).toHaveAttribute('aria-busy', 'false', { timeout: 45_000 });
      await expect(page.locator('.canvas-page-mirror').first()).toContainText('And a second run.');
      const transfers = () => page.evaluate(() => performance.getEntriesByType('resource')
        .filter((entry) => entry.name.endsWith('.zst')).map((entry) => [entry.name, (entry as PerformanceResourceTiming).transferSize > 0] as const));
      const expected = faces.flatMap((face) => warm ? [`${face} cache`, `${face} network`] : [`${face} network`]);
      await expect.poll(async () => (await transfers()).map(([url, network]) => `${faceOf(url)} ${network ? 'network' : 'cache'}`).sort()).toEqual(expected);
      expect([...served].sort()).toEqual(faces);
    } finally {
      server.closeAllConnections();
      await new Promise((closed) => server.close(closed));
    }
  });
}
