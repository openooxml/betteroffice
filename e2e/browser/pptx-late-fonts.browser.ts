import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';

async function deck(): Promise<Buffer> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  const relationships = (body: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`;
  const type = 'application/vnd.openxmlformats-officedocument.presentationml';
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="${type}.presentation.main+xml"/>${[1, 2].map((n) => `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="${type}.slide+xml"/>`).join('')}</Types>`);
  zip.file('_rels/.rels', relationships(`<Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', relationships([1, 2].map((n) => `<Relationship Id="rId${n}" Type="${rel}/slide" Target="slides/slide${n}.xml"/>`).join('')));
  const runs = ['', ' b="1"'].map((bold) => `<a:p><a:r><a:rPr lang="en-US" sz="3600"${bold}><a:latin typeface="Calibri"/></a:rPr><a:t>The quick brown fox</a:t></a:r></a:p>`).join('');
  for (const n of [1, 2]) zip.file(`ppt/slides/slide${n}.xml`, `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="2286000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${runs}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** The slide as it stays once its text is drawn. The editor waits up to five seconds for fonts before it draws any. */
async function slide(page: Page): Promise<string> {
  const canvas = page.getByTestId('pptx-slide-canvas');
  await expect(canvas).toBeVisible({ timeout: 60_000 });
  let last = '';
  await expect.poll(async () => {
    const now = await canvas.evaluate((element: HTMLCanvasElement) => {
      const { data } = element.getContext('2d')!.getImageData(0, 0, element.width, element.height);
      return data.some((value, index) => index % 4 === 0 && value < 80 && data[index + 3] === 255) ? element.toDataURL() : '';
    });
    const still = now !== '' && now === last;
    last = now;
    return still;
  }, { intervals: [1_000], timeout: 30_000 }).toBe(true);
  return last;
}

/** Makes the page's workers count the texts they draw. */
function countWorkerTexts(page: Page): () => Promise<number> {
  page.on('worker', (worker) => {
    void worker.evaluate(() => {
      const scope = globalThis as { drawnTexts?: number };
      const { prototype } = OffscreenCanvasRenderingContext2D;
      const { fillText } = prototype;
      scope.drawnTexts = 0;
      prototype.fillText = function (...args) {
        scope.drawnTexts! += 1;
        fillText.apply(this, args);
      };
    }).catch(() => {});
  });
  return async () => (await Promise.all(page.workers().map((worker) =>
    worker.evaluate(() => (globalThis as { drawnTexts?: number }).drawnTexts ?? 0)))).reduce((sum, count) => sum + count, 0);
}

test('a slide is drawn with its font also when the file arrives after the slide', async ({ context }) => {
  test.setTimeout(120_000);
  const buffer = await deck();
  // Only the bold file is held back: with all of them missing, this page draws the slide with the Arial files it passes itself,
  // under that name, and the browser meets the slide's own font for the first time when it is there.
  const open = async (held?: Promise<void>) => {
    const page = await context.newPage();
    const workerTexts = countWorkerTexts(page);
    let asked = 0;
    await page.route(/Carlito-Bold\.[^/]*\.zst(?:\?.*)?$/, async (route) => {
      asked += 1;
      await held;
      await route.continue();
    });
    await page.goto('/?format=pptx');
    await page.locator('input[type=file]').last().setInputFiles({ name: 'late.pptx', mimeType: 'application/octet-stream', buffer });
    return { page, workerTexts, asked: () => asked };
  };
  // The page draws the first picture itself. The worker, which remembers fonts, draws the slides one goes to.
  const visited = async (page: Page) => {
    await slide(page);
    const entries = page.getByRole('complementary', { name: 'Slides', exact: true }).getByRole('button');
    await entries.nth(1).click();
    await slide(page);
    await entries.nth(0).click();
    return slide(page);
  };
  const inTime = await open();
  const right = await visited(inTime.page);
  await inTime.page.close();
  let send!: () => void;
  const late = await open(new Promise<void>((resolve) => { send = resolve; }));
  expect(await visited(late.page) === right, 'without its bold font the slide looks different').toBe(false);
  expect(late.asked()).toBeGreaterThan(0);
  const without = await late.workerTexts();
  expect(without, 'the worker drew text without the bold font').toBeGreaterThan(0);
  send();
  await expect.poll(async () => await slide(late.page) === right, { message: 'the slide is drawn with the font that arrived', timeout: 40_000 }).toBe(true);
  expect(await late.workerTexts(), 'and again with it').toBeGreaterThan(without);
});
