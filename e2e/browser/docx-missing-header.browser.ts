import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

async function fixture(inherit: boolean, own = false) {
  const part = inherit || own;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/>` +
    (part ? `<Override PartName="/word/header1.xml" ContentType="${WORD}.header+xml"/>` : '') + '</Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="${REL}"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${REL}">` +
    (part ? `<Relationship Id="prior" Type="${R}/header" Target="header1.xml"/>` : '') + '</Relationships>');
  const ns = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
  if (part) zip.file('word/header1.xml', `<w:hdr ${ns}><w:p w14:paraId="00000003"><w:r><w:t>Original</w:t></w:r></w:p></w:hdr>`);
  const section = (...ids: string[]) => '<w:sectPr>' +
    ids.map(id => `<w:headerReference w:type="default" r:id="${id}"/>`).join('') +
    '<w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/></w:sectPr>';
  zip.file('word/document.xml', `<w:document ${ns}><w:body>` +
    (inherit ? `<w:p w14:paraId="00000001"><w:pPr>${section('prior')}</w:pPr><w:r><w:t>First</w:t></w:r></w:p>` : '') +
    `<w:p w14:paraId="00000002"><w:r><w:t>Last</w:t></w:r></w:p>${own ? section('missing', 'prior') : section('missing')}</w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page, worker: boolean, buffer: Buffer, index: number) {
  await page.goto(`/?format=docx&peerless=${worker ? 1 : 0}`);
  await page.locator('input[type=file]').last().setInputFiles({
    name: 'missing-header.docx', mimeType: `${WORD}.document`, buffer,
  });
  const surface = page.locator(`.canvas-page[data-page-index="${index}"]`);
  await expect(page.locator(`canvas[data-page-index="${index}"]`).first()).toBeVisible({ timeout: 60_000 });
  if (worker) await expect(page.locator('[data-docx-worker-editor]')).toHaveAttribute('aria-busy', 'false');
  await surface.evaluate(node => node.scrollIntoView({ block: 'start' }));
  await expect(surface).toContainText('Last');
  return surface;
}

for (const [worker, inherit] of [[true, true], [false, true], [true, false]] as const) {
  const route = worker ? 'worker' : 'non-worker';
  const part = inherit ? 'inherited' : 'new';
  test(`docx ${route} keeps both edits in the ${part} header after reopening`, async ({ page }, info) => {
    const errors: string[] = [];
    page.on('pageerror', error => errors.push(error.message));
    const index = inherit ? 1 : 0;
    const surface = await open(page, worker, await fixture(inherit), index);
    const chrome = page.locator('.hf-inline-editor');
    const header = surface.locator('.layout-page-header');
    const edits = ['Alpha', 'Bravo'];
    let id = inherit ? 'prior' : null;
    let expected = inherit ? 'Original' : '';
    for (const text of edits) {
      if (id) await header.dblclick({ force: true });
      else await surface.dblclick({ position: { x: 200, y: 55 }, force: true });
      await expect(chrome).toContainText('Header');
      await page.keyboard.press('End');
      await page.keyboard.type(text);
      expected += text;
      await expect(header).toHaveText(expected);
      id ??= await header.getAttribute('data-hf-rid');
      expect(id).toBeTruthy();
      expect(id).not.toBe('missing');
      await expect(header).toHaveAttribute('data-hf-rid', id!);
      await chrome.getByRole('button', { name: /Options/ }).click();
      await chrome.getByRole('button', { name: 'Close header editing' }).click();
      await expect(chrome).toHaveCount(0);
    }

    const downloading = page.waitForEvent('download');
    await page.getByRole('button', { name: 'Save', exact: true }).first().click();
    const file = info.outputPath('edited.docx');
    await (await downloading).saveAs(file);
    const bytes = await readFile(file);
    const zip = await JSZip.loadAsync(bytes);
    const headers = zip.file(/^word\/header.*\.xml$/);
    expect(headers).toHaveLength(1);
    if (inherit) expect(headers[0]!.name).toBe('word/header1.xml');
    const xml = await headers[0]!.async('string');
    const body = await zip.file('word/document.xml')!.async('string');
    expect(body).toContain(`r:id="${id}"`);
    expect(xml.replace(/<[^>]*>/g, '').trim()).toBe(expected);
    for (const text of edits) expect(body).not.toContain(text);

    const reopened = await open(page, worker, bytes, index);
    const saved = reopened.locator('.layout-page-header');
    await expect(saved).toHaveAttribute('data-hf-rid', id!);
    await expect(saved).toHaveText(expected);
    expect(errors).toEqual([]);
  });
}

test('docx non-worker removes the visible header in one click and reopens without it', async ({ page }, info) => {
  const errors: string[] = [];
  page.on('pageerror', error => errors.push(error.message));
  const surface = await open(page, false, await fixture(false, true), 0);
  const header = surface.locator('.layout-page-header');
  await expect(header).toHaveText('Original');
  await header.dblclick({ force: true });
  const chrome = page.locator('.hf-inline-editor');
  await chrome.getByRole('button', { name: /Options/ }).click();
  await chrome.getByRole('button', { name: /Remove/ }).click();
  await expect(chrome).toHaveCount(0);
  await expect(page.getByText('Original')).toHaveCount(0);

  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const file = info.outputPath('removed.docx');
  await (await downloading).saveAs(file);
  await open(page, false, await readFile(file), 0);
  await expect(page.getByText('Original')).toHaveCount(0);
  expect(errors).toEqual([]);
});
