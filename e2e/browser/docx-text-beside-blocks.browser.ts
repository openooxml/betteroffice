import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';

const mark = (id: number) => `w:id="${id}" w:author="Ben" w:date="2026-01-01T00:00:00Z"`;
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:ins ${mark(90)}/></w:trPr>` +
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:ins ${mark(91)}><w:r><w:t>Cell</w:t></w:r></w:ins></w:p></w:tc></w:tr></w:tbl>`;

async function open(page: Page, body: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);
  await page.goto('/?format=docx');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'blocks.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  await expect(page.locator('.paged-editor__input')).toBeEditable();
  await expect(page.locator('.canvas-page-mirror').first()).toContainText('Last');
}

const text = (page: Page) => page.locator('.canvas-page-mirror').first().innerText();

/** What the page shows after `typed`, and that the editor goes on. */
async function types(page: Page, typed: string, shown: RegExp) {
  await page.keyboard.type(typed);
  await expect.poll(() => text(page)).toMatch(shown);
  await page.keyboard.type('!');
  await expect.poll(() => text(page)).toContain(`${typed}!`);
  await expect(page.locator('.notice')).toHaveCount(0);
  expect(await text(page)).toContain('Cell');
}

test('a word typed over the line end in front of a suggested table stays in its line', async ({ page }) => {
  await open(page, line('Seed') + line('Next') + TABLE + line('Last'));
  await page.locator('.paged-editor__input').focus();
  for (const key of ['ControlOrMeta+Home', 'ArrowDown', 'End', 'Shift+ArrowRight']) await page.keyboard.press(key);
  await types(page, 'word', /Nextword/);
});
