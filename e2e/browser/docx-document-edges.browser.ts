import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (content: string, width: number) => `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="${width}"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;
const control = (content: string) => `<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const BODY = line('First') + table(line('Cell') + table(line('Nested'), 2000) + control(line('Control')) + line('Below'), 5000) + line('Last');
const HEADER = line('Top') + table(line('Head cell'), 3000) + line('Head end');

const row = (...words: string[]) => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${words.map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid><w:tr>${
  words.map((text) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line(text)}</w:tc>`).join('')}</w:tr></w:tbl>`;

async function open(page: Page, query: string, body = BODY) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/header" Target="header1.xml"/></Relationships>`);
  zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}">${HEADER}</w:hdr>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${REL}"><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2880" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`);
  await page.goto(`/?format=docx${query}`);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'edges.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(input).toBeEditable();
  return input;
}

/** The text of every paragraph of a part of the saved file, in order. */
async function saved(page: Page, info: TestInfo, part: string): Promise<string[]> {
  const path = info.outputPath('saved.docx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file(part)!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'),
    (node) => node.textContent ?? ''), xml);
}

/** Where the words `text` stand on the page. */
const spotOf = (page: Page) => async (text: string) => {
  const run = page.locator('.canvas-page-mirror .layout-run-text').filter({ hasText: new RegExp(`^${text}$`) }).first();
  // Each letter draws the words again, so a place found once is the one to use.
  let box: Awaited<ReturnType<typeof run.boundingBox>> = null;
  await expect.poll(async () => (box = await run.boundingBox())).not.toBeNull();
  const { x, y, height } = box!;
  return [x + 6, y + height / 2] as const;
};

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) {
  test(`Ctrl+Home and Ctrl+End leave a table cell for the edges of the document (${name} editor)`, async ({ page }, info) => {
    const input = await open(page, query);
    const spot = spotOf(page);
    let start = '', end = '';
    for (const text of ['Cell', 'Nested', 'Control']) for (const key of ['Home', 'End']) {
      await page.mouse.click(...await spot(text));
      await input.press(`ControlOrMeta+${key}`);
      await input.pressSequentially('x');
      if (key === 'Home') start += 'x'; else end += 'x';
    }
    await expect.poll(() => saved(page, info, 'word/document.xml')).toEqual([`${start}First`, 'Cell', 'Nested', 'Control', 'Below', `Last${end}`]);
    await page.mouse.dblclick(...await spot('Head cell'));
    await expect(page.locator('.hf-inline-editor')).toContainText('Header');
    for (const key of ['Home', 'End']) {
      await page.mouse.click(...await spot('Head cell'));
      await input.press(`ControlOrMeta+${key}`);
      await input.pressSequentially('y');
    }
    await expect.poll(() => saved(page, info, 'word/header1.xml')).toEqual(['yTop', 'Head cell', 'Head endy']);
  });

  test(`Ctrl+A keeps to the cell of the caret, and chosen cells are let go at the edge of the document (${name} editor)`, async ({ page }, info) => {
    const input = await open(page, query, line('First') + row('Left', 'Right') + line('Last'));
    await page.mouse.click(...await spotOf(page)('Left'));
    await input.press('ControlOrMeta+a');
    await input.pressSequentially('New');
    await expect.poll(() => saved(page, info, 'word/document.xml')).toEqual(['First', 'New', 'Right', 'Last']);
    const from = await spotOf(page)('New'), to = await spotOf(page)('Right');
    await page.mouse.move(...from);
    await page.mouse.down();
    await page.mouse.move(...to, { steps: 8 });
    await page.mouse.up();
    await input.press('ControlOrMeta+End');
    await input.press('Shift+ArrowLeft');
    await input.press('Delete');
    await expect.poll(() => saved(page, info, 'word/document.xml')).toEqual(['First', 'New', 'Right', 'Las']);
  });
}
