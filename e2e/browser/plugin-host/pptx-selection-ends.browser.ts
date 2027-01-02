import { expect, test, type Page } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';

declare global { interface Window { __selectionEnds: { ready: Promise<unknown>; errors: string[]; text(index: number): Promise<string> } } }

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function deck(): Promise<Buffer> {
  const zip = new JSZip();
  const rels = (body: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
  zip.file('_rels/.rels', rels(`<Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/_rels/presentation.xml.rels', rels(`<Relationship Id="rId1" Type="${R}/slide" Target="slides/slide1.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Words"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="1371600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="4800"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>Seed</a:t></a:r></a:p></p:txBody></p:sp>
    <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="2743200"/><a:ext cx="7315200" cy="1371600"/></p:xfrm>
    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="7315200"/></a:tblGrid><a:tr h="1371600"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>
    <a:p><a:r><a:rPr sz="4800"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>Cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>
    </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

const text = (page: Page, editor: number, story = 0) => page.evaluate((editor) => window.__selectionEnds.text(editor), editor).then((texts) => texts.split('|')[story]);

async function open(page: Page) {
  const file = await deck(), font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
  await page.route('**/selection-ends.pptx', (route) => route.fulfill({ body: file, contentType: 'application/octet-stream' }));
  await page.route('**/selection-ends.ttf', (route) => route.fulfill({ body: font, contentType: 'font/ttf' }));
  await page.goto('/pptx-selection-ends.html');
  await page.waitForFunction(() => '__selectionEnds' in window);
  await page.evaluate(() => window.__selectionEnds.ready);
  return Promise.all([0, 1].map(async (editor) => {
    const slot = page.locator(`[data-editor="${editor}"]`), canvas = slot.getByTestId('pptx-slide-canvas').first();
    await expect(canvas).toBeVisible();
    return { input: slot.getByRole('textbox', { name: 'Slide text', exact: true }), async click(place = 0.26) {
      const box = (await canvas.boundingBox())!;
      await page.mouse.click(box.x + box.width * 0.16, box.y + box.height * place);
    } };
  }));
}

test.beforeEach(({ context, browserName }) => browserName === 'chromium' ? context.grantPermissions(['clipboard-read', 'clipboard-write']) : undefined);

const word = ['Home', 'ArrowRight', 'Shift+ArrowRight', 'Shift+ArrowRight'];
for (const [name, story, select, key, before, left] of [
  ['Delete', 0, word, 'Delete', 'SeeXYd', 'SXYd'], ['Backspace', 0, word, 'Backspace', 'SeeXYd', 'SXYd'],
  ['cut', 0, word, 'ControlOrMeta+x', 'SeeXYd', 'SXYd'], ['a letter', 0, word, 'N', 'SeeXYd', 'SNXYd'],
  ['Delete in a table cell', 1, word, 'Delete', 'CelXYl', 'CXYl'], ['Delete after Select all', 0, ['ControlOrMeta+a'], 'Delete', 'SeedXY', 'XY'],
] as const) {
  test(`what a colleague types right behind the selected letters stays: ${name}`, async ({ page }) => {
    const [own, other] = await open(page), place = story ? 0.62 : 0.26;
    await own!.click(place);
    await expect(own!.input).toBeFocused();
    for (const press of select) await own!.input.press(press);
    await other!.click(place);
    await expect(other!.input).toBeFocused();
    await other!.input.press('Home');
    for (let n = 0; n < before.indexOf('XY'); n++) await other!.input.press('ArrowRight');
    await other!.input.pressSequentially('XY');
    await expect.poll(() => text(page, 0, story)).toBe(before);
    await own!.input.focus();
    await own!.input.press(key);
    await expect.poll(() => text(page, 0, story)).toBe(left);
    await expect.poll(() => text(page, 1, story)).toBe(left);
    expect(await page.evaluate(() => window.__selectionEnds.errors)).toEqual([]);
  });
}
