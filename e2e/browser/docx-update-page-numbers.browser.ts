import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { renderedBox } from './rendered-box';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const char = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const paragraph = (id: number, content: string, properties = '') =>
  `<w:p w14:paraId="0000000${id}"><w:pPr>${properties}</w:pPr>${content}</w:p>`;
const entry = (title: string, number: string) =>
  `<w:hyperlink w:anchor="${title}">${text(title)}<w:r><w:tab/></w:r>${number}</w:hyperlink>`;
const heading = (id: number, name: string) => paragraph(id,
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${text(name)}<w:bookmarkEnd w:id="${id}"/>`, '<w:pageBreakBefore/>');

async function fixture() {
  const zip = new JSZip();
  const complex = `${char('begin')}<w:r><w:instrText xml:space="preserve"> PAGEREF Copper \\h </w:instrText></w:r>${char('separate')}${text('98')}${char('end')}`;
  const simple = `<w:fldSimple w:instr=" PAGEREF Silver \\h ">${text('99')}</w:fldSimple>`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="${w}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>` +
    paragraph(1, `${char('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\h </w:instrText></w:r>${char('separate')}${entry('Copper', complex)}`) +
    paragraph(2, entry('Silver', simple) + char('end')) +
    paragraph(3, text('Opening words')) + heading(4, 'Copper') + heading(5, 'Silver') +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function menu(page: Page, id: number) {
  const run = page.locator(`.canvas-page-mirror .layout-paragraph[data-para-id="0000000${id}"] .layout-run-text`).first();
  const box = await renderedBox(run);
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2, { button: 'right' });
  const opened = page.getByRole('menu', { name: 'Text editing menu' });
  await expect(opened).toBeVisible();
  return opened;
}

async function saved(page: Page, info: TestInfo) {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const file = info.outputPath('contents.docx');
  await (await downloading).saveAs(file);
  const xml = await (await JSZip.loadAsync(await readFile(file))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => {
    const lines = [...new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p')];
    return { fields: xml.match(/PAGEREF \w+/g),
      lines: lines.slice(0, 2).map(line => [...line.getElementsByTagNameNS('*', 't')].map(node => node.textContent).join('')) };
  }, xml);
}

test('the menu of a contents line updates its page numbers in one undoable step', async ({ page }, info) => {
  await page.goto('/?format=docx&peerless=1');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'contents.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await fixture() });
  await expect(page.locator('.paged-editor__page canvas').first()).toBeVisible({ timeout: 60_000 });
  const line = (id: number) => page.locator(`.canvas-page-mirror .layout-paragraph[data-para-id="0000000${id}"]`).first();
  await expect(line(1)).toContainText('98');
  await expect(line(2)).toContainText('99');

  const body = await menu(page, 3);
  await expect(body.getByRole('menuitem', { name: /^Paste/ }).first()).toBeVisible();
  await page.waitForTimeout(500);
  await expect(body.getByRole('menuitem', { name: 'Update page numbers' })).toHaveCount(0);
  await page.keyboard.press('Escape');

  await (await menu(page, 1)).getByRole('menuitem', { name: 'Update page numbers' }).click();
  await expect(line(1)).toContainText(/Copper\s*2\s*$/);
  await expect(line(2)).toContainText(/Silver\s*3\s*$/);
  expect(await saved(page, info)).toEqual({ fields: ['PAGEREF Copper', 'PAGEREF Silver'], lines: ['Copper2', 'Silver3'] });

  await page.locator('.paged-editor__input').first().focus();
  await page.keyboard.press('ControlOrMeta+z');
  await expect(line(1)).toContainText(/Copper\s*98\s*$/);
  await expect(line(2)).toContainText(/Silver\s*99\s*$/);
  await page.keyboard.press('ControlOrMeta+Shift+z');
  await expect(line(1)).toContainText(/Copper\s*2\s*$/);
  await expect(line(2)).toContainText(/Silver\s*3\s*$/);
});
