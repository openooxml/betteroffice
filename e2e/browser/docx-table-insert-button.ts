import { expect, type Locator, type Page } from 'playwright/test';
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A line, a table of two rows and columns, a line; `lock` puts the table and the last line into a content control. */
export async function tableDocx(lock?: string): Promise<Buffer> {
  const row = (...texts: string[]) => `<w:tr>${texts.map((text) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line(text)}</w:tc>`).join('')}</w:tr>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
    `${row('A', 'B')}${row('C', 'D')}</w:tbl>${line('After')}`;
  const held = lock ? `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${table}</w:sdtContent></w:sdt>` : table;
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${line('Before')}${held}${line('End')}<w:sectPr/></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Moves to the button of the second row, or to the one of the second column. */
export async function showInsertButton(page: Page, column = false, editor: Page | Locator = page) {
  const button = editor.getByRole('button', { name: column ? 'Insert column to the right' : 'Insert row below', exact: true });
  const borders = editor.locator('.layout-table-row-resize-handle');
  const [first, second] = [(await borders.nth(0).boundingBox())!, (await borders.nth(1).boundingBox())!];
  const height = second.y - first.y;
  for (let step = 12; step > -40 && !(await button.count()); step -= 3) {
    await page.mouse.move(column ? first.x + first.width - 30 : first.x + step, column ? first.y - height + step : first.y + height / 2);
  }
  await expect(button).toBeVisible();
  return button;
}
