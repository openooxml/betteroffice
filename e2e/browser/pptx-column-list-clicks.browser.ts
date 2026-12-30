import { expect, test, type Page, type TestInfo } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { inputReady, inspectDeck, slideCanvas } from './pptx-async-helpers';

const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const presentation = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const relationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const namespaces = `xmlns:p="${presentation}" xmlns:a="${drawing}" xmlns:r="${relationship}"`;
const emu = (value: number) => Math.round(value * 9525);
/** Reaches close to the second column, nearer to its marker than the word behind the marker is. */
const LONG = 'n'.repeat(17);

const item = (marker: string, text: string) =>
  `<a:p><a:pPr marL="${emu(36)}" indent="${emu(-36)}">${marker}</a:pPr><a:r><a:rPr sz="2000"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;

/** A box of 600 x 40 px at 100, 100 with two columns and one list item in each. */
async function fixture(marker: string) {
  const zip = new JSZip();
  const relationships = (items: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
  zip.file('_rels/.rels', relationships(`<Relationship Id="rId1" Type="${relationship}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation ${namespaces}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${emu(960)}" cy="${emu(540)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', relationships(`<Relationship Id="rId1" Type="${relationship}/slide" Target="slides/slide1.xml"/>`));
  const tree = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
  const box = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="List"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(100)}" y="${emu(100)}"/><a:ext cx="${emu(600)}" cy="${emu(40)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" numCol="2" spcCol="0"/><a:lstStyle/>${item(marker, LONG)}${item(marker, 'second')}</p:txBody></p:sp>`;
  zip.file('ppt/slides/slide1.xml', `<p:sld ${namespaces}><p:cSld><p:spTree>${tree}${box}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function savedItems(page: Page, info: TestInfo) {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const file = info.outputPath('saved.pptx');
  await (await downloading).saveAs(file);
  return (await inspectDeck(page, await readFile(file)))[0]!.shapes[0]!.paragraphs;
}

for (const [name, marker] of [
  ['bullet', '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>'],
  ['number', '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>'],
] as const) {
  test(`pptx columns: a click on a ${name} in the second column edits its own item`, async ({ page }, info) => {
    await page.goto('/?format=pptx');
    await page.locator('input[type=file]').last().setInputFiles({
      name: 'columns.pptx', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer: await fixture(marker),
    });
    await inputReady(page);
    const bounds = (await slideCanvas(page).boundingBox())!;
    await page.mouse.click(bounds.x + 404 * bounds.width / 960, bounds.y + 116 * bounds.height / 540);
    await expect(page.getByRole('textbox', { name: 'Slide text', exact: true })).toBeFocused();
    await page.keyboard.insertText('x');
    await expect.poll(() => savedItems(page, info)).toEqual([LONG, 'xsecond']);
  });
}
