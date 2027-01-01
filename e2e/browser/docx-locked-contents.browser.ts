import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line('Locked cell')}</w:tc></w:tr></w:tbl>`;
const control = (id: number, lock: string, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
async function open(page: Page, query: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  const held = control(9, '<w:lock w:val="contentLocked"/>', line('Locked words') + table + control(10, '', line('Field words')));
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${line('First words')}${held}${line('Last words')}<w:sectPr/></w:body></w:document>`);
  await page.goto(`/?format=docx${query}`);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'locked.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(input).toBeEditable();
  return input;
}

/** The text of every paragraph of the saved file, in order. */
async function saved(page: Page, info: TestInfo): Promise<string[]> {
  const path = info.outputPath('saved.docx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'),
    (node) => node.textContent ?? ''), xml);
}

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) {
  test(`locked words stay as they are and a field between them takes what is typed (${name} editor)`, async ({ page, context }, info) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(error.message));
    page.on('console', (message) => { if (message.type() === 'error') errors.push(message.text()); });
    const input = await open(page, query);
    const press = async (key: string, times = 1) => { for (let n = 0; n < times; n++) await input.press(key); };
    const goTo = async (text: string) => {
      const box = (await page.locator('.canvas-page-mirror').getByText(text).first().boundingBox())!;
      await page.mouse.click(box.x + 12, box.y + box.height / 2);
      await press('Home');
      await press('ArrowRight', 2);
    };
    // Every notice stands in the region that a screen reader reads out.
    const notices = page.locator('section[aria-live="polite"] [data-sonner-toast]');
    await page.evaluate(() => navigator.clipboard.writeText('pasted'));
    errors.length = 0;
    for (const text of ['Locked words', 'Locked cell']) {
      await goTo(text);
      await input.pressSequentially('xyz');
      await expect(notices).toHaveText(name === 'default' ? ['This part of the document is locked.'] : []);
      for (const key of ['Backspace', 'Delete', 'Enter', 'ControlOrMeta+v']) await press(key);
      await press('Shift+ArrowRight', 3);
      for (const key of ['ControlOrMeta+b', 'ControlOrMeta+x', 'q']) await press(key);
    }
    await goTo('Field words');
    await input.pressSequentially('new');
    await goTo('First words');
    await input.pressSequentially('new');
    await expect.poll(() => saved(page, info)).toEqual(['Finewrst words', 'Locked words', 'Locked cell', 'Fineweld words', 'Last words']);
    await press('ControlOrMeta+z');
    await expect.poll(() => saved(page, info)).toEqual(['First words', 'Locked words', 'Locked cell', expect.stringContaining('words'), 'Last words']);
    expect(errors).toEqual([]);
  });
}

/** The text of every paragraph of the saved file that holds a bold run, in order. */
async function bold(page: Page, info: TestInfo): Promise<string[]> {
  const path = info.outputPath('bold.docx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'))
    .filter((node) => Array.from(node.getElementsByTagNameNS('*', 'b')).some((mark) => mark.getAttributeNS(mark.namespaceURI, 'val') !== '0'))
    .map((node) => node.textContent ?? ''), xml);
}

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) {
  test(`bold over the whole document leaves the locked words as they are and comes off again (${name} editor)`, async ({ page }, info) => {
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(error.message));
    const input = await open(page, query);
    const box = (await page.locator('.canvas-page-mirror').getByText('First words').first().boundingBox())!;
    await page.mouse.click(box.x + 12, box.y + box.height / 2);
    const notices = page.locator('section[aria-live="polite"] [data-sonner-toast]');
    for (const wanted of [['First words', 'Field words', 'Last words'], []]) {
      await input.press('ControlOrMeta+a');
      await input.press('ControlOrMeta+b');
      await expect(notices).toHaveText(name === 'default' ? ['This part of the document is locked.'] : []);
      await expect.poll(() => bold(page, info)).toEqual(wanted);
    }
    expect(errors).toEqual([]);
  });
}

test('letters typed at once with a step out of locked words land in the field, and no locked letter stays on the page', async ({ page }, info) => {
  const input = await open(page, '&peerless=1');
  const line = async (text: string) => (await page.locator('.canvas-page-mirror').getByText(text).first().boundingBox())!;
  const click = async (text: string) => { const box = await line(text); await page.mouse.click(box.x + 2, box.y + box.height / 2); };
  await click('First words');
  const box = await line('Locked words');
  const clip = { x: box.x, y: box.y, width: box.width + 80, height: box.height };
  const before = await page.screenshot({ clip });
  for (let round = 0; round < 3; round++) {
    await click('Locked words');
    await Promise.all([...'xyz'].map((key) => page.keyboard.press(key)));
    await click('Locked words');
    const field = await line('Field words');
    await Promise.all([page.keyboard.press('x'), page.mouse.click(field.x + 2, field.y + field.height / 2), page.keyboard.press('n')]);
  }
  await expect.poll(() => saved(page, info)).toEqual(['First words', 'Locked words', 'Locked cell', 'nnnField words', 'Last words']);
  await expect(input).toBeEditable();
  await click('First words');
  await expect.poll(async () => (await page.screenshot({ clip })).equals(before)).toBe(true);
});
