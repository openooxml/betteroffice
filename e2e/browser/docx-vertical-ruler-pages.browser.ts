import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, test, type Page } from 'playwright/test';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

/** Two portrait pages with 1 inch margins, then a landscape section with a 0.5 inch top and a 2 inch bottom margin. */
async function fixture() {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/></Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${REL}"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  const section = (size: string, top: number, bottom: number) => `<w:sectPr><w:type w:val="nextPage"/><w:pgSz ${size}/>` +
    `<w:pgMar w:top="${top}" w:bottom="${bottom}" w:left="1440" w:right="1440" w:header="360" w:footer="360"/></w:sectPr>`;
  const paragraph = (id: number, text: string, properties = '', before = '') =>
    `<w:p w14:paraId="0000000${id}">${properties && `<w:pPr>${properties}</w:pPr>`}<w:r>${before}<w:t>${text}</w:t></w:r></w:p>`;
  zip.file('word/document.xml', `<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>` +
    paragraph(1, 'First page') +
    paragraph(2, 'Second page', section('w:w="12240" w:h="15840"', 1440, 1440), '<w:br w:type="page"/>') +
    paragraph(3, 'Third page') + section('w:w="15840" w:h="12240" w:orient="landscape"', 720, 2880) + '</w:body></w:document>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

/** Opens a file and waits for the caret, because it scrolls into view when it is placed for the first time. */
async function open(page: Page, arm: string, buffer: Buffer) {
  await page.goto('/?format=docx' + arm);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'sections.docx', mimeType: `${WORD}.document`, buffer });
  await expect(page.locator('.editor-stage canvas').first()).toBeVisible({ timeout: 60_000 });
  await expect(page.locator('[data-testid=yrs-input][data-caret-placed], [data-docx-worker-editor] [data-docx-caret]').first()).toBeAttached();
}

async function rulerBeside(page: Page, index: number) {
  const surface = page.locator(`.canvas-page[data-page-index="${index}"]`);
  await surface.evaluate((node) => node.scrollIntoView({ block: 'start' }));
  const top = `Top margin: Page ${index + 1}`;
  await expect.poll(() => surface.evaluate((node, name) => {
    const paper = node.getBoundingClientRect();
    const box = document.querySelector(`.docx-ruler-marker[aria-label="${name}"]`)?.closest('.docx-vertical-ruler')?.getBoundingClientRect();
    return !!box && Math.abs(box.top - paper.top) < 1.5 && Math.abs(box.height - paper.height) < 1.5;
  }, top)).toBe(true);
  // Found by its page, because the rulers in view change while the document scrolls.
  return page.locator('.docx-vertical-ruler').filter({ has: page.getByRole('slider', { name: top, exact: true }) });
}

for (const arm of ['&peerless=0', '']) {
  test(`every page has a vertical ruler with its own margins (${arm ? 'hybrid' : 'default'})`, async ({ page }) => {
    await open(page, arm, await fixture());
    const margin = async (index: number, name: string) => (await rulerBeside(page, index)).getByRole('slider', { name: `${name}: Page ${index + 1}`, exact: true });
    for (const [index, top, bottom] of [[0, '1.00', '1.00'], [1, '1.00', '1.00'], [2, '0.50', '2.00']] as const) {
      await expect(await margin(index, 'Top margin')).toHaveAttribute('aria-valuetext', `Top margin: ${top}"`);
      await expect(await margin(index, 'Bottom margin')).toHaveAttribute('aria-valuetext', `Bottom margin: ${bottom}"`);
    }

    // The last page's margins can be moved in both editors, once editing is ready.
    await expect(await margin(2, 'Top margin')).toHaveAttribute('tabindex', '0');
    const drag = async (index: number) => {
      const marker = await margin(index, 'Top margin');
      const box = (await marker.boundingBox())!;
      const [x, y] = [box.x + box.width / 2, box.y + box.height / 2];
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x, y + 48, { steps: 4 });
      await page.mouse.up();
    };
    // The deprecated hybrid editor saves margin changes only for the last section.
    const first = arm ? '1.00' : '1.50';
    await drag(1);
    await expect(await margin(1, 'Top margin')).toHaveAttribute('aria-valuetext', `Top margin: ${first}"`);
    await expect(await margin(0, 'Top margin')).toHaveAttribute('aria-valuetext', `Top margin: ${first}"`);
    await expect(await margin(2, 'Top margin')).toHaveAttribute('aria-valuetext', 'Top margin: 0.50"');
    // A drag is refused while the pages are laid out anew after the first one.
    await expect(async () => {
      await drag(2);
      await expect(await margin(2, 'Top margin')).toHaveAttribute('aria-valuetext', 'Top margin: 1.00"', { timeout: 3_000 });
    }).toPass();
    await expect(await margin(1, 'Top margin')).toHaveAttribute('aria-valuetext', `Top margin: ${first}"`);
  });

  test(`Tab goes through one vertical ruler and on (${arm ? 'hybrid' : 'default'})`, async ({ page }) => {
    await open(page, arm, await fixture());
    // Only the last section's margins can be moved in the deprecated hybrid editor.
    const number = arm ? 3 : 2;
    await rulerBeside(page, number - 1);
    const names = [`Top margin: Page ${number}`, `Bottom margin: Page ${number}`];
    const stops = page.locator('.docx-ruler-marker[tabindex="0"]');
    await expect.poll(() => stops.evaluateAll((markers) => markers.map((marker) => marker.getAttribute('aria-label')))).toEqual(names);
    const walk = async (key: string) => {
      const walked: Array<string | null> = [];
      while (walked.length < 8) {
        const marker = await page.evaluate(() => document.activeElement?.closest('.docx-ruler-marker')?.getAttribute('aria-label') ?? null);
        if (!marker) break;
        walked.push(marker);
        await page.keyboard.press(key);
        await page.waitForTimeout(100);
      }
      return walked;
    };
    await stops.first().focus();
    expect(await walk('Tab')).toEqual(names);
    await rulerBeside(page, number - 1);
    await stops.last().focus();
    expect(await walk('Shift+Tab')).toEqual([...names].reverse());

    if (arm) {
      await rulerBeside(page, 2);
      await page.locator('.docx-editor__scroll-container').evaluate((scroller) => { scroller.scrollTop -= 300; });
      const unmovable = page.getByRole('slider', { name: 'Bottom margin: Page 2', exact: true });
      await unmovable.click();
      await expect(unmovable).toBeFocused();
      expect(await stops.evaluateAll((markers) => markers.map((marker) => marker.getAttribute('aria-label')))).toEqual(names);
    }
  });
}

test('the hybrid editor moves the margins of a last section that begins in the middle of a page', async ({ page }) => {
  const zip = await JSZip.loadAsync(await fixture());
  const document = (file: JSZip) => file.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', (await document(zip)).replace('"nextPage"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>', '"continuous"/><w:pgSz w:w="12240" w:h="15840"/>'));
  await open(page, '&peerless=0', await zip.generateAsync({ type: 'nodebuffer' }));
  const marker = (await rulerBeside(page, 1)).getByRole('slider', { name: 'Top margin: Page 2', exact: true });
  await expect(marker).toHaveAttribute('aria-valuetext', 'Top margin: 0.50"');
  await expect(marker).toHaveAttribute('tabindex', '0');
  const box = (await marker.boundingBox())!;
  const [x, y] = [box.x + box.width / 2, box.y + box.height / 2];
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x, y + 72, { steps: 4 });
  await page.mouse.up();
  await expect(marker).toHaveAttribute('aria-valuetext', 'Top margin: 1.25"');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const saved = await document(await JSZip.loadAsync(await readFile(await (await downloading).path())));
  expect([...saved.matchAll(/w:top="(\d+)"/g)].map(([, top]) => Number(top))).toEqual([1440, 1800]);
});
