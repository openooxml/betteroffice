import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const line = (text: string, more = '') => `<w:p><w:r><w:t>${text}</w:t></w:r>${more}</w:p>`;
const control = (id: number, lock: string, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const SHAPE = '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps"><w:drawing>' +
  '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="228600"/><wp:docPr id="41" name="Rectangle 1"/><wp:cNvGraphicFramePr/><a:graphic>' +
  '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>';
const BODY = line('Before') + control(9, 'contentLocked', line('Locked', SHAPE)) + line('Middle') + control(10, 'sdtLocked', line('Held')) + line('End');

interface Host {
  __copyFormat: { load(bytes: number[]): void; saved(): Promise<number[]>; editor: { commands: { execute(id: string, args: unknown): Promise<unknown> } } };
}

async function open(page: Page, mode: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${BODY}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`);
  await page.goto(`/docx-copy-format.html?mode=${mode}`);
  await expect.poll(() => page.evaluate(() => '__copyFormat' in window)).toBe(true);
  await page.evaluate((bytes) => (window as unknown as Host).__copyFormat.load(bytes), [...await zip.generateAsync({ type: 'uint8array' })]);
  await expect(page.locator('canvas[data-page-index="0"]')).toBeVisible({ timeout: 120_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(input).toBeEditable();
  return input;
}

const ask = (page: Page, id: string, args: unknown) =>
  page.evaluate(([id, args]) => (window as unknown as Host).__copyFormat.editor.commands.execute(id as string, args), [id, args] as const);

async function saved(page: Page): Promise<string> {
  const bytes = await page.evaluate(() => (window as unknown as Host).__copyFormat.saved());
  return (await JSZip.loadAsync(Uint8Array.from(bytes))).file('word/document.xml')!.async('string');
}

for (const mode of ['worker', 'legacy']) {
  test(`${mode}: an app that puts a shape where nothing may change is answered as for a table`, async ({ page }) => {
    const errors: string[] = [];
    page.on('console', (message) => { if (message.type() === 'error') errors.push(message.text()); });
    const input = await open(page, mode);
    const spot = async (text: string) => {
      const word = page.locator('.canvas-page-mirror .layout-run-text').filter({ hasText: new RegExp(`^${text}$`) }).first();
      let box: Awaited<ReturnType<typeof word.boundingBox>> = null;
      await expect.poll(async () => (box = await word.boundingBox())).not.toBeNull();
      const { x, y, height } = box!;
      return [x + 6, y + height / 2] as const;
    };
    const before = await saved(page);
    const shape = { preset: 'rect', width: 914400, height: 457200 };
    await page.mouse.click(...await spot('Locked'));
    const inside = await ask(page, 'insertTable', { rows: 1, columns: 1 });
    expect(JSON.stringify(inside)).not.toContain('executed');
    expect({ insert: await ask(page, 'insertShape', shape), change: await ask(page, 'setShape', { id: '41', width: 914400 }) }).toEqual({ insert: inside, change: inside });
    await page.mouse.click(...await spot('Before'));
    await input.press('ControlOrMeta+a');
    expect(await ask(page, 'insertShape', shape)).toEqual(inside);
    expect(await saved(page)).toBe(before);
    await page.mouse.click(...await spot('Before'));
    await input.press('Home');
    await input.pressSequentially('x');
    await expect.poll(() => saved(page)).toContain('xBefore');
    expect(errors.filter((text) => text.includes('[docx commands]'))).toEqual([]);
  });
}
