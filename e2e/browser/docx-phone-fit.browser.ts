import { expect, test, type Locator, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { caretBoxAtRunStart, renderedBox } from './rendered-box';

const selectionWord = 'Selection';
const pagesHost = (page: Page) => page.locator('[data-docx-worker-editor] [data-docx-pages-host]');
const firstPage = (page: Page) => pagesHost(page).locator('.canvas-page[data-page-index="0"]');
const firstPageCanvas = (page: Page) => page.locator('[data-docx-worker-editor] canvas[data-page-index="0"]');
const pagesScroller = (page: Page) => page.locator('.docx-editor__scroll-container');
const documentInput = (page: Page) => page.getByRole('textbox', { name: 'Document input', exact: true });
const paragraphRuns = (page: Page, number: number) => firstPage(page)
  .locator('.canvas-page-mirror .layout-paragraph').filter({ hasText: new RegExp(`^Paragraph ${number}\\.`) })
  .locator('.layout-run-text');

async function documentBytes() {
  const zip = new JSZip();
  const paragraph = 'This synthetic document contains a long paragraph to show how an ordinary letter-sized page looks on a phone. The text wraps across several lines and gives the reader something to inspect after zooming in.';
  const paragraphs = Array.from({ length: 4 }, (_, index) =>
    `<w:p><w:r><w:t>Paragraph ${index + 1}. ${paragraph}</w:t></w:r></w:p>`
  ).join('');
  const laterPages = [2, 3].map(number =>
    `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Page ${number}</w:t></w:r></w:p>`
  ).join('');
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paragraphs}<w:p><w:r><w:t>${selectionWord}</w:t></w:r></w:p>${laterPages}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function readZoom(canvas: Locator) {
  return canvas.evaluate(element => {
    const label = document.querySelector('[role="combobox"][aria-label^="Zoom:"]')?.getAttribute('aria-label');
    const percent = label?.match(/^Zoom: (\d+(?:\.\d+)?)%$/)?.[1];
    return {
      visualViewportScale: window.visualViewport?.scale ?? 1,
      editorZoomPercent: percent === undefined ? null : Number(percent),
      canvasWidth: element.getBoundingClientRect().width,
    };
  });
}

test.describe('docx editor on a phone', () => {
  test.use({ viewport: { width: 390, height: 844 }, isMobile: true, hasTouch: true, deviceScaleFactor: 3 });
  test.setTimeout(60_000);

  test.beforeEach(async ({ page }) => {
    await page.goto('/?format=docx');
    await page.locator('input[type=file]').last().setInputFiles({
      name: 'phone-fit.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: await documentBytes(),
    });
    await expect(firstPageCanvas(page)).toBeVisible({ timeout: 60_000 });
    await expect(documentInput(page)).toBeEditable();
  });

  test('the page fits the phone width', async ({ page }) => {
    const { scrollWidth, clientWidth } = await pagesScroller(page).evaluate(scroller => ({
      scrollWidth: scroller.scrollWidth, clientWidth: scroller.clientWidth,
    }));
    const { x, width } = await renderedBox(firstPageCanvas(page));
    const toggle = await renderedBox(page.locator('.docx-outline-toggle'));
    expect.soft(scrollWidth, 'Pages scroller width including overflow').toBeLessThanOrEqual(clientWidth + 1);
    const besideToggle = clientWidth - (toggle.x + toggle.width);
    expect.soft(width, 'First page canvas width beside the outline toggle').toBeGreaterThanOrEqual(0.9 * besideToggle);
    expect.soft(x, 'First page starts after the outline toggle').toBeGreaterThanOrEqual(toggle.x + toggle.width - 1);
    expect(width, 'First page canvas width in CSS pixels').toBeLessThanOrEqual(clientWidth + 1);
  });

  test('a pinch changes the zoom', async ({ page }) => {
    const canvas = firstPageCanvas(page);
    const before = await readZoom(canvas);
    const box = await renderedBox(canvas);
    const x = box.x + box.width / 2;
    const y = box.y + Math.min(box.height / 2, 300);
    const points = (spread: number) => [{ x: x - spread, y, id: 1 }, { x: x + spread, y, id: 2 }];
    const cdp = await page.context().newCDPSession(page);
    try {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: points(30) });
      for (let step = 1; step <= 15; step++) {
        await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => resolve())));
        await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: points(30 + step * 8) });
      }
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
    } finally {
      await cdp.detach();
    }

    await expect(async () => {
      const after = await readZoom(canvas);
      const editorZoomGrew = before.editorZoomPercent !== null && after.editorZoomPercent !== null &&
        after.editorZoomPercent > before.editorZoomPercent * 1.2;
      expect(after.visualViewportScale > 1.2 || editorZoomGrew || after.canvasWidth > before.canvasWidth * 1.2,
        `Pinching the page should increase browser or editor zoom. Before ${JSON.stringify(before)}. After ${JSON.stringify(after)}.`
      ).toBe(true);
    }).toPass({ timeout: 5_000 });
  });

  test('a one-finger pan scrolls the pages', async ({ page }) => {
    const scroller = pagesScroller(page);
    await expect.poll(() => scroller.evaluate(element => element.scrollHeight - element.clientHeight)).toBeGreaterThan(100);
    const scrollTop = () => scroller.evaluate(element => element.scrollTop);
    const before = await scrollTop();
    const box = await renderedBox(scroller);
    const x = Math.min(box.x + box.width * 0.65, page.viewportSize()!.width - 12);
    const start = box.y + box.height * 0.8;
    const end = box.y + box.height * 0.2;
    const cdp = await page.context().newCDPSession(page);
    try {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y: start, id: 1 }] });
      for (let step = 1; step <= 12; step++) {
        await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => resolve())));
        await cdp.send('Input.dispatchTouchEvent', {
          type: 'touchMove', touchPoints: [{ x, y: start + (end - start) * step / 12, id: 1 }],
        });
      }
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
    } finally {
      await cdp.detach();
    }
    await expect.poll(scrollTop).toBeGreaterThan(before + 100);
  });

  test('a tap places the caret', async ({ page }) => {
    const input = documentInput(page);
    const caret = page.locator('[data-docx-worker-editor] [data-docx-caret]');
    await input.focus();
    const before = await caretBoxAtRunStart(caret, paragraphRuns(page, 1).first(), () => input.press('ControlOrMeta+Home'));

    const runs = paragraphRuns(page, 2);
    await expect(runs.first()).toBeAttached();
    const secondLineIndex = await runs.evaluateAll(elements => {
      const boxes = elements.map(element => element.getBoundingClientRect());
      const first = boxes[0]!;
      return boxes.findIndex(box => box.top > first.top + first.height / 2);
    });
    expect(secondLineIndex, 'Paragraph 2 has a second line').toBeGreaterThan(0);
    const box = await renderedBox(runs.nth(secondLineIndex));
    const x = box.x + Math.min(box.width / 2, box.height);
    const y = box.y + box.height / 2;
    expect(y).toBeGreaterThan(before.y + before.height);
    await page.touchscreen.tap(x, y);
    await expect(input).toBeFocused();
    await expect.poll(async () => {
      const current = await caret.boundingBox();
      return !!current && Math.abs(current.x - x) < box.height &&
        Math.abs(current.y + current.height / 2 - y) < box.height / 2;
    }).toBe(true);
  });

  test('a long press followed by a drag selects text', async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    await page.evaluate(() => navigator.clipboard.writeText(''));
    const selection = page.locator('[data-docx-worker-editor] .oox-canvas-live-region');
    await expect(selection).not.toContainText(/selected/i);
    const word = firstPage(page).locator('.canvas-page-mirror .layout-run-text').filter({ hasText: selectionWord });
    const box = await renderedBox(word);
    const y = box.y + box.height / 2;
    const cdp = await context.newCDPSession(page);
    try {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: Math.ceil(box.x), y, id: 1 }] });
      await expect(pagesHost(page)).toHaveCSS('touch-action', 'none');
      await cdp.send('Input.dispatchTouchEvent', {
        type: 'touchMove', touchPoints: [{ x: box.x + box.width + 2, y, id: 1 }],
      });
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] });
    } finally {
      await cdp.detach();
    }

    await expect(pagesHost(page)).toHaveCSS('touch-action', 'manipulation');
    await expect(selection).toContainText(/selected/i);
    await documentInput(page).press('ControlOrMeta+c');
    await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(selectionWord);
  });
});
