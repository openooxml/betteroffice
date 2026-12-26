import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { renderedBox } from './rendered-box';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const entries = [['Alpha', '7'], ['Beta', '10'], ['Gamma', '104'], ['Delta', '1004'], ['Epsilon', 'xiv']] as const;
const char = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const paragraph = (id: number, content: string) => `<w:p w14:paraId="0000000${id}">${content}</w:p>`;
const entry = ([title, number]: readonly [string, string]) => `<w:hyperlink w:anchor="${title}">${text(title)}<w:r><w:tab/></w:r>${char('begin')}` +
  `<w:r><w:instrText xml:space="preserve"> PAGEREF ${title} \\h </w:instrText></w:r>${char('separate')}${text(number)}${char('end')}</w:hyperlink>`;

const contents = paragraph(1, text('Contents')) + entries.map((line, index) => paragraph(index + 2, entry(line))).join('') + paragraph(7, text('Tail'));

async function fixture(content = contents) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="notes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>');
  zip.file('word/footnotes.xml', `<w:footnotes xmlns:w="${w}"><w:footnote w:id="1"><w:p>${text('Note')}</w:p></w:footnote></w:footnotes>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${w}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>` + content +
    '<w:sectPr><w:footnotePr><w:numStart w:val="11"/></w:footnotePr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

const line = (page: Page, id: number) => page.locator(`.canvas-page-mirror .layout-paragraph[data-para-id="0000000${id}"]`).first();

async function lines(page: Page) {
  const texts = await Promise.all([1, 2, 3, 4, 5, 6, 7].map((id) => line(page, id).textContent()));
  return texts.map((value) => (value ?? '').replace(/[\s\u200b\ufeff]/g, ''));
}

async function open(page: Page, arm = '', content?: string) {
  await page.goto(`/?format=docx${arm}`);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'contents.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await fixture(content) });
  await expect(page.locator(`${arm ? '' : '[data-docx-worker-editor] '}canvas[data-page-index]`).first()).toBeVisible({ timeout: 60_000 });
  await expect(line(page, 7)).toContainText('Tail');
  return page.locator('.paged-editor__input');
}

const opened = ['Contents', ...entries.map(([title, number]) => title + number), 'Tail'];

test('the end of a contents line is behind its whole page number', async ({ page }) => {
  const input = await open(page);
  const press = async (keys: string[]) => { for (const key of keys) await input.press(key); };
  const start = (id: number) => ['ControlOrMeta+Home', ...Array<string>(id - 1).fill('ArrowDown')];
  const expectLine = async (id: number, value: string, step: string) => {
    await expect.poll(() => lines(page), { message: `${step} on ${opened[id - 1]}` })
      .toEqual(opened.map((shown, index) => index === id - 1 ? value : shown));
    await press(['ControlOrMeta+z']);
    await expect.poll(() => lines(page), { message: `undo of ${step} on ${opened[id - 1]}` }).toEqual(opened);
  };
  for (const [index, [title, number]] of entries.entries()) {
    const id = index + 2;
    await press([...start(id), 'End', '@']);
    await expectLine(id, `${title}${number}@`, 'End');
    await press([...start(id - 1), 'End', 'ArrowDown', 'End', '@']);
    await expectLine(id, `${title}${number}@`, 'End, Down, End');
    await press([...start(id), 'End', 'ArrowLeft', '@']);
    await expectLine(id, `${title}@${number}`, 'End, Left');
    await press([...start(id), 'Shift+End', '@']);
    await expectLine(id, '@', 'Shift+End');
    await press([...start(id), 'End', 'Backspace']);
    await expectLine(id, title, 'End, Backspace');
    await press([...start(id + 1), 'Home', 'ArrowLeft', '@']);
    await expectLine(id, `${title}${number}@`, 'Home below, Left');

    const box = await renderedBox(line(page, id).locator('.layout-run-text').last());
    await page.mouse.click(box.x + box.width + 120, box.y + box.height / 2);
    await press(['@']);
    await expectLine(id, `${title}${number}@`, 'a click right of the number');
  }
});

for (const [arm, label] of [['', 'worker'], ['&peerless=0', 'non-worker']] as const) {
  test(`a tab before a number in Hebrew letters is read before all of it (${label})`, async ({ page }) => {
    const rtl = (content: string) => `<w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>\u05d8</w:t></w:r><w:r><w:tab/></w:r>${content}`;
    await open(page, arm, paragraph(1, text('Contents')) + paragraph(2, entry(['Two', '\u05d9\u05d0'])) + paragraph(3, entry(['Three', '\u05e7\u05db\u05d2'])) +
      paragraph(4, rtl('<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>')) +
      paragraph(5, rtl('<m:oMath><m:r><m:t>\u05d0\u05d1\u05d2</m:t></m:r></m:oMath>')) + paragraph(7, text('Tail')));
    const read = await Promise.all([2, 3, 4, 5].map((id) => line(page, id).textContent()));
    expect(read.map((value) => value?.replace(/[\u200b\ufeff]/g, ''))).toEqual([
      'Two\t\u05d9\u05d0', 'Three\t\u05e7\u05db\u05d2', '\u05d8\t11', '\u05d8\t\u05d0\u05d1\u05d2']);
  });
}
