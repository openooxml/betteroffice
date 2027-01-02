import { expect, test, type Page, type TestInfo } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { inputReady, inspectDeck, slideCanvas } from './pptx-async-helpers';

const WIDTH = 9144000, HEIGHT = 5143500;
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A slide with a text box ("First words", id 2), a plain shape (id 3) and another text box ("Other", id 4). */
async function deck(): Promise<Buffer> {
  const zip = new JSZip();
  const rels = (body: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
  const box = (x: number, y: number, width: number, height: number) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${width}" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
  zip.file('_rels/.rels', rels(`<Relationship Id="rId1" Type="${R}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/_rels/presentation.xml.rels', rels(`<Relationship Id="rId1" Type="${R}/slide" Target="slides/slide1.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation xmlns:p="${P}" xmlns:r="${R}"><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${WIDTH}" cy="${HEIGHT}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld xmlns:p="${P}" xmlns:a="${A}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Words"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${box(914400, 914400, 3657600, 914400)}</p:spPr>
    <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>First words</a:t></a:r></a:p></p:txBody></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="3" name="Plain"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${box(6400800, 914400, 1828800, 914400)}<a:solidFill><a:srgbClr val="93C5FD"/></a:solidFill></p:spPr></p:sp>
    <p:sp><p:nvSpPr><p:cNvPr id="4" name="Other"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${box(914400, 2743200, 3657600, 914400)}</p:spPr>
    <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>Other</a:t></a:r></a:p></p:txBody></p:sp>
    </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Opens the deck with "Fir" chosen and a worker that gets each message `delay` ms late, as with a large presentation. */
async function open(page: Page, delay: number) {
  await page.addInitScript((delay) => {
    const Native = window.Worker;
    let delivery = Promise.resolve();
    window.Worker = class extends Native {
      postMessage(message: unknown, transfer?: Transferable[] | StructuredSerializeOptions) {
        const post = () => Array.isArray(transfer) ? super.postMessage(message, transfer) : super.postMessage(message, transfer);
        if (!delay) return post();
        delivery = delivery.then(() => new Promise<void>((resolve) => setTimeout(resolve, delay))).then(post);
      }
    };
  }, delay);
  await page.goto('/?format=pptx');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'pointer.pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer: await deck() });
  await expect(slideCanvas(page)).toBeVisible();
  await inputReady(page);
  const area = (await slideCanvas(page).boundingBox())!;
  const at = (x: number, y: number) => [area.x + area.width * x / WIDTH, area.y + area.height * y / HEIGHT] as const;
  const input = page.getByRole('textbox', { name: 'Slide text', exact: true });
  await page.mouse.click(...at(1600200, 1143000));
  await expect(input).toBeFocused();
  await input.press('ControlOrMeta+Home');
  for (let n = 0; n < 3; n++) await input.press('Shift+ArrowRight');
  await expect(page.getByRole('status').filter({ hasText: 'Text selected' })).toBeVisible();
  return { input, at, plain: at(7315200, 1371600), other: at(4114800, 2971800) };
}

/** The words, the ids, and where the plain shape stands in the saved file. */
async function saved(page: Page, info: TestInfo) {
  const path = info.outputPath('saved.pptx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const [slide] = await inspectDeck(page, await readFile(path));
  const shape = (id: string) => slide!.shapes.find((shape) => shape.id === id);
  return { words: shape('2')?.text, other: shape('4')?.text, ids: slide!.shapes.map(({ id }) => id), plain: shape('3') && [shape('3')!.x, shape('3')!.y] };
}

for (const delay of [0, 50, 150]) {
  test(`a click into another text right behind an undo places the caret there, and the letter behind it goes in (${delay} ms a message)`, async ({ page }, info) => {
    const { input, other } = await open(page, delay);
    await input.pressSequentially('Q');
    await expect.poll(async () => (await saved(page, info)).words).toBe('Qst words');
    await input.focus();
    await input.press('ControlOrMeta+z');
    await page.mouse.click(...other);
    await input.pressSequentially('q');
    await expect.poll(() => saved(page, info)).toMatchObject({ words: 'First words', other: 'Otherq' });
  });
}
