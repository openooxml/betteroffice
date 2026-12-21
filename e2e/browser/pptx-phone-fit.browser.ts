import { expect, test } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { inspectDeck, slideCanvas } from './pptx-async-helpers';
import { renderedBox } from './rendered-box';

const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const slides = [1, 2, 3];
const titleOffsetX = 914400;
const TOUCH_GESTURE_SETTLE_MS = 350;
const relationships = (items: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
const override = (part: string, type: string) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.${type}+xml"/>`;

async function deckBytes() {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    ${override('ppt/presentation.xml', 'presentation.main')}
    ${slides.map(index => override(`ppt/slides/slide${index}.xml`, 'slide')).join('')}
  </Types>`);
  zip.file('_rels/.rels', relationships(`<Relationship Id="doc" Type="${r}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation xmlns:p="${p}" xmlns:r="${r}">
    <p:sldIdLst>${slides.map(index => `<p:sldId id="${255 + index}" r:id="slide${index}"/>`).join('')}</p:sldIdLst>
    <p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/>
  </p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', relationships(slides.map(index =>
    `<Relationship Id="slide${index}" Type="${r}/slide" Target="slides/slide${index}.xml"/>`
  ).join('')));
  for (const index of slides) {
    zip.file(`ppt/slides/slide${index}.xml`, `<p:sld xmlns:p="${p}" xmlns:a="${a}"><p:cSld name="Slide ${index}"><p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${titleOffsetX}" y="914400"/><a:ext cx="7315200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400"/><a:t>Phone fit slide ${index}</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree></p:cSld></p:sld>`);
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

test.describe('pptx editor on a phone', () => {
  test.use({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 3 });
  test.setTimeout(60_000);

  test.beforeEach(async ({ page }) => {
    await page.goto('/?format=pptx');
    await page.locator('input[type=file]').last().setInputFiles({
      name: 'phone-fit.pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      buffer: await deckBytes(),
    });
    const canvas = slideCanvas(page);
    await expect(canvas).toHaveAttribute('data-pptx-input-ready', 'true', { timeout: 60_000 });
    await expect(canvas).toBeVisible();
  });

  test('the slide fits the phone width', async ({ page }) => {
    const box = (await slideCanvas(page).boundingBox())!;
    expect(box.width, 'Slide canvas width in CSS pixels').toBeGreaterThanOrEqual(0.8 * 390);
  });

  test('a pinch changes the zoom', async ({ page }) => {
    const canvas = slideCanvas(page);
    const box = (await canvas.boundingBox())!;
    const before = {
      visualViewportScale: await page.evaluate(() => window.visualViewport?.scale ?? 1),
      canvasWidth: box.width,
    };
    const cdp = await page.context().newCDPSession(page);
    try {
      await cdp.send('Input.synthesizePinchGesture', {
        x: box.x + box.width / 2, y: box.y + box.height / 2,
        scaleFactor: 2, relativeSpeed: 800, gestureSourceType: 'touch',
      });
    } finally {
      await cdp.detach();
    }

    await expect(async () => {
      const after = await canvas.evaluate(element => ({
        visualViewportScale: window.visualViewport?.scale ?? 1,
        canvasWidth: element.getBoundingClientRect().width,
      }));
      expect(after.visualViewportScale > 1.2 || after.canvasWidth > before.canvasWidth * 1.2,
        `Pinching the slide should increase browser scale or slide width. Before ${JSON.stringify(before)}. After ${JSON.stringify(after)}.`
      ).toBe(true);
    }).toPass({ timeout: 5_000 });
  });

  test('a one-finger drag moves a shape', async ({ page }, info) => {
    const box = await renderedBox(slideCanvas(page));
    const y = box.y + box.height * 0.30;
    await page.touchscreen.tap(box.x + box.width * 0.1 + 2, y);
    const selection = page.getByTestId('pptx-shape-selection');
    const { x: selectionX } = await renderedBox(selection);

    const x = box.x + box.width * 0.35;
    const cdp = await page.context().newCDPSession(page);
    let dragTouchEndedAt: number;
    try {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y, id: 1 }] });
      for (let step = 1; step <= 8; step++) {
        await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => resolve())));
        await cdp.send('Input.dispatchTouchEvent', {
          type: 'touchMove', touchPoints: [{ x: x + 60 * step / 8, y, id: 1 }],
        });
      }
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
      dragTouchEndedAt = performance.now();
    } finally {
      await cdp.detach();
    }

    await expect.poll(async () => (await selection.boundingBox())?.x ?? selectionX)
      .toBeGreaterThan(selectionX + 20);

    const saveButton = page.getByRole('button', { name: 'Save', exact: true }).first();
    await expect(saveButton).toBeEnabled();
    const remainingSettleMs = TOUCH_GESTURE_SETTLE_MS - (performance.now() - dragTouchEndedAt);
    if (remainingSettleMs > 0) await page.waitForTimeout(Math.ceil(remainingSettleMs));
    const downloading = page.waitForEvent('download');
    await saveButton.tap();
    const download = await downloading;
    expect(download.suggestedFilename()).toMatch(/\.pptx$/);
    const file = info.outputPath('dragged.pptx');
    await download.saveAs(file);
    const [slide] = await inspectDeck(page, await readFile(file));
    expect(slide?.shapes.find(shape => shape.id === '2')?.x).toBeGreaterThan(titleOffsetX);
  });
});
