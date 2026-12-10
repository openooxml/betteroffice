import { readFile } from 'node:fs/promises';
import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';

type AppFaceInput = { data: number[] } | { src: string } | 'control';
type FontLoading = 'on-demand' | 'preload';
type PrintProbe = {
  __configuredFonts: { ready: boolean; fontsReady: number[]; errors: string[]; load(bytes: number[], face: AppFaceInput, fontLoading: FontLoading): void };
  __printPopups: Window[];
};

async function syntheticDocument(): Promise<number[]> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="Synthetic" w:hAnsi="Synthetic"/><w:sz w:val="72"/></w:rPr><w:t>AB AB</w:t></w:r></w:p>' +
    '<w:sectPr><w:pgSz w:w="4320" w:h="2880"/><w:pgMar w:top="360" w:bottom="360" w:left="360" w:right="360"/></w:sectPr></w:body></w:document>');
  return [...await zip.generateAsync({ type: 'uint8array' })];
}

async function printPng(page: Page, bytes: number[], face: AppFaceInput, fontLoading: FontLoading): Promise<string> {
  await page.goto('/docx-configured-fonts.html');
  await page.waitForFunction(() => (window as unknown as PrintProbe).__configuredFonts?.ready, undefined, { timeout: 60_000 });
  await page.evaluate(({ bytes, face, fontLoading }) => (window as unknown as PrintProbe).__configuredFonts.load(bytes, face, fontLoading), { bytes, face, fontLoading });
  await expect(page.locator('[data-docx-worker-editor] canvas[data-page-index="0"]')).toBeVisible({ timeout: 60_000 });
  await page.waitForFunction(() => {
    const { fontsReady, errors } = (window as unknown as PrintProbe).__configuredFonts;
    return fontsReady.length > 0 || errors.length > 0;
  }, undefined, { timeout: 60_000 });
  expect(await page.evaluate(() => (window as unknown as PrintProbe).__configuredFonts.errors)).toEqual([]);
  await page.getByRole('menubar').getByRole('menuitem', { name: 'File', exact: true }).click();
  await page.getByRole('menuitem', { name: 'Print', exact: true }).click();
  await page.waitForFunction(() => {
    const image = (window as unknown as PrintProbe).__printPopups[0]?.document.images[0];
    return !!image?.complete && image.naturalWidth > 0;
  }, undefined, { timeout: 60_000 });
  const png = await page.evaluate(() => (window as unknown as PrintProbe).__printPopups[0]!.document.images[0]!.src);
  expect(png).toMatch(/^data:image\/png;base64,/);
  return png;
}

test('DocxEditor prints the same glyphs from WOFF2 data and src as from TrueType', async ({ page }) => {
  await page.addInitScript(() => {
    const probe = window as unknown as PrintProbe;
    probe.__printPopups = [];
    const open = window.open.bind(window);
    window.open = (...args: Parameters<typeof window.open>) => {
      const popup = open(...args);
      if (popup) {
        popup.print = () => {};
        popup.close = () => {};
        probe.__printPopups.push(popup);
      }
      return popup;
    };
  });
  const fixture = (extension: string) => readFile(new URL(
    `../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.${extension}`, import.meta.url,
  ));
  const [document, ttf, woff2] = await Promise.all([syntheticDocument(), fixture('ttf'), fixture('woff2')]);
  const src = '/__docx_app_face.woff2';
  let fetched = 0;
  await page.route(`**${src}`, route => {
    fetched++;
    return route.fulfill({ body: woff2, contentType: 'font/woff2' });
  });
  const fallback = await printPng(page, document, 'control', 'on-demand');
  for (const fontLoading of ['on-demand', 'preload'] as const) {
    const reference = await printPng(page, document, { data: [...ttf] }, fontLoading);
    if (fontLoading === 'on-demand') expect(reference !== fallback, 'TrueType app face changes the printed pixels').toBe(true);
    const cases: [string, AppFaceInput][] = [['data', { data: [...woff2] }], ['src', { src }]];
    for (const [label, face] of cases) {
      expect(await printPng(page, document, face, fontLoading) === reference, `printed WOFF2 ${label} with ${fontLoading} matches TrueType`).toBe(true);
    }
  }
  expect(fetched).toBeGreaterThan(0);
});
