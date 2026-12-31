import JSZip from 'jszip';
import { expect, test, type Locator, type Page } from 'playwright/test';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
/** Where the text of a page ends, in px from the left of the page: Letter with margins of an inch. */
const EDGE = (12_240 - 1_440) / 15;

/** Pages numbered from `start` under the header "Report", a tab to the right margin and the page number, stored as "1". */
async function fixture(start: number, pages: number) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/>` +
    `<Override PartName="/word/header1.xml" ContentType="${WORD}.header+xml"/></Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${REL}"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="${REL}"><Relationship Id="head" Type="${R}/header" Target="header1.xml"/></Relationships>`);
  const run = (content: string) => `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr>${content}</w:r>`;
  zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}"><w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs></w:pPr>` +
    `${run('<w:t>Report</w:t>')}${run('<w:tab/>')}<w:fldSimple w:instr=" PAGE ">${run('<w:t>1</w:t>')}</w:fldSimple></w:p></w:hdr>`);
  const body = Array.from({ length: pages }, (_, index) =>
    `<w:p>${index ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}${run(`<w:t>Body of ${start + index}</w:t>`)}</w:p>`).join('');
  zip.file('word/document.xml', `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>` +
    '<w:headerReference w:type="default" r:id="head"/><w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
    `<w:pgNumType w:start="${start}"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** The right end of what is painted in the right half of a page's header, in px from the left of the page. */
async function paintedEnd(page: Page, surface: Locator) {
  const box = (await surface.boundingBox())!;
  const half = box.width / 2;
  const png = await page.screenshot({ clip: { x: box.x + half, y: box.y + 40, width: half, height: 40 } });
  return half + await page.evaluate(async (encoded) => {
    const bytes = Uint8Array.from(atob(encoded), char => char.charCodeAt(0));
    const image = await createImageBitmap(new Blob([bytes], { type: 'image/png' }));
    const context = new OffscreenCanvas(image.width, image.height).getContext('2d')!;
    context.drawImage(image, 0, 0);
    const { data, width } = context.getImageData(0, 0, image.width, image.height);
    let end = 0;
    for (let at = 0; at < data.length; at += 4) {
      if (data[at]! + data[at + 1]! + data[at + 2]! < 380) end = Math.max(end, (at / 4) % width + 1);
    }
    return end;
  }, png.toString('base64'));
}

for (const [start, numbers] of [[8, [9, 10]], [98, [99, 100]]] as const) {
  test(`docx page numbers ${numbers.join(' and ')} end at the right margin of the header, also after typing`, async ({ page }) => {
    await page.goto('/?format=docx&peerless=1');
    await page.locator('input[type=file]').last().setInputFiles({
      name: 'header-page-numbers.docx', mimeType: `${WORD}.document`, buffer: await fixture(start, 3),
    });
    await expect(page.locator('canvas[data-page-index="0"]').first()).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('[data-docx-worker-editor]')).toHaveAttribute('aria-busy', 'false');

    const shown = async (number: number) => {
      const surface = page.locator(`.canvas-page[data-page-index="${number - start}"]`);
      await surface.evaluate(node => node.scrollIntoView({ block: 'start' }));
      return surface;
    };
    const numbersEndAtTheMargin = async (title: string) => {
      for (const number of numbers) {
        const surface = await shown(number);
        await expect(surface.locator('.layout-page-header')).toHaveText(new RegExp(`^${title}\\s*${number}$`));
        // A digit leaves a pixel or two free at its right side.
        await expect.poll(async () => {
          const end = await paintedEnd(page, surface);
          return end > EDGE - 3 && end <= EDGE + 0.5 ? 'at the margin' : `page ${number}: ${end}`;
        }).toBe('at the margin');
      }
    };
    await numbersEndAtTheMargin('Report');

    const surface = await shown(numbers[1]);
    await surface.click({ position: { x: 120, y: 105 }, force: true });
    await page.keyboard.press('End');
    await page.keyboard.type('x');
    await expect(surface).toContainText(`Body of ${numbers[1]}x`);
    await numbersEndAtTheMargin('Report');

    await (await shown(numbers[1])).locator('.layout-page-header').dblclick({ force: true });
    const chrome = page.locator('.hf-inline-editor');
    await expect(chrome).toContainText('Header');
    await page.keyboard.press('Home');
    await page.keyboard.type('x');
    await expect(surface.locator('.layout-page-header')).toContainText('xReport');
    await chrome.getByRole('button', { name: /Options/ }).click();
    await chrome.getByRole('button', { name: 'Close header editing' }).click();
    await expect(chrome).toHaveCount(0);
    await numbersEndAtTheMargin('xReport');
  });
}
