import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const control = (id: number, content: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const cell = (content: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
const LOCKED = '<w:sdt><w:sdtPr><w:id w:val="11"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>' + line('Locked') + '</w:sdtContent></w:sdt>';
const body = line('Before') + line('Plain') + control(9, line('In control')) + line('Middle') + LOCKED +
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(line('Cell one'))}${cell(control(10, line('Cell control')) + line('Cell two'))}</w:tr></w:tbl>` + line('After');
const style = (id: string, name: string, more = '') => `<w:style w:type="paragraph"${id === 'Normal' ? ' w:default="1"' : ''} w:styleId="${id}"><w:name w:val="${name}"/>${more}<w:qFormat/></w:style>`;

async function open(page: Page, query: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
  zip.file('word/styles.xml', `<w:styles xmlns:w="${W}">${style('Normal', 'Normal')}${style('Heading1', 'heading 1', '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/>')}</w:styles>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`);
  await page.setViewportSize({ width: 1900, height: 1000 });
  await page.goto(`/?format=docx${query}`);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'every.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(input).toBeEditable();
  return input;
}

/** Each paragraph's words with what its properties say. */
async function looks(page: Page, info: TestInfo): Promise<string[]> {
  const path = info.outputPath('saved.docx');
  const downloading = page.waitForEvent('download', { timeout: 15_000 });
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'), (node) => {
    const of = (name: string) => Array.from(node.getElementsByTagNameNS('*', name))[0];
    const val = (name: string, key = 'val') => { const at = of(name); return at ? at.getAttributeNS(at.namespaceURI, key) ?? 'yes' : ''; };
    return `${node.textContent}=${[val('jc') && 'jc', val('pStyle') === 'Heading1' && 'style', of('numPr') && 'list', val('spacing', 'line') && 'line', of('ind') && 'ind', of('b') && 'bold'].filter(Boolean).join('+') || '-'}`;
  }), xml);
}

/** How each act looks in the saved file, and how it is done. */
const ACTS: Record<string, (page: Page) => Promise<void>> = {
  centred: (page) => page.keyboard.press('ControlOrMeta+e'),
  bullets: (page) => page.getByRole('button', { name: 'Bullet List', exact: true }).first().click({ timeout: 8000 }),
  indent: (page) => page.getByRole('button', { name: 'Increase Indent', exact: true }).first().click({ timeout: 8000 }),
  'line spacing': async (page) => { await page.getByRole('button', { name: 'Line spacing', exact: true }).first().click({ timeout: 8000 }); await page.getByText('Double', { exact: true }).first().click({ timeout: 8000 }); },
  style: async (page) => { await page.getByRole('combobox', { name: 'Select paragraph style', exact: true }).first().click({ timeout: 8000 }); await page.getByRole('option', { name: 'Heading 1', exact: true }).first().click({ timeout: 8000 }); },
};
const MARK: Record<string, string> = { centred: 'jc', bullets: 'list', indent: 'ind', 'line spacing': 'line', style: 'style' };

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) for (const [act, run] of Object.entries(ACTS)) {
  test(`${act} over the whole document reaches every cell and control but the locked one (${name} editor)`, async ({ page }, info) => {
    const input = await open(page, query);
    const box = (await page.locator('.canvas-page-mirror').getByText('Before', { exact: true }).first().boundingBox())!;
    await page.mouse.click(box.x + 12, box.y + box.height / 2);
    const before = await looks(page, info);
    await input.press('ControlOrMeta+a');
    await run(page);
    await expect.poll(async () => (await looks(page, info)).map((entry) => {
      const [text, marks] = entry.split('=') as [string, string];
      return [text, marks.split('+').includes(MARK[act]!)];
    })).toEqual(['Before', 'Plain', 'In control', 'Middle', 'Locked', 'Cell one', 'Cell control', 'Cell two', 'After'].map((text) => [text, text !== 'Locked']));
    await input.focus();
    await input.press('ControlOrMeta+z');
    await expect.poll(() => looks(page, info)).toEqual(before);
  });
}
