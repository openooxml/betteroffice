import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { renderedBox } from './rendered-box';

const RED = [255, 0, 0] as const;
const BLUE = [0, 0, 255] as const;
const LETTERS = 4;
const CARET = '[data-testid=caret], [data-docx-caret]';
const SELECTION = '[data-testid^=selection-rect-], [data-docx-worker-editor] div[aria-hidden="true"][style*="rgba(59, 130, 246"]';

const run = (color: string) => `<w:r><w:rPr><w:color w:val="${color}"/><w:sz w:val="40"/></w:rPr><w:t>${'H'.repeat(LETTERS)}</w:t></w:r>`;
const cell = (width: number, properties: string, content: string) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;

async function open(page: Page, arm: string, direction: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  const turned = cell(1800, `<w:textDirection w:val="${direction}"/>`, `<w:p w14:paraId="00000001">${run('FF0000')}${run('0000FF')}</w:p>`);
  zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>' +
    '<w:tbl><w:tblPr><w:tblW w:w="5400" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="3600"/></w:tblGrid>' +
    `<w:tr><w:trPr><w:trHeight w:val="4000" w:hRule="exact"/></w:trPr>${turned}${cell(3600, '', '<w:p/>')}</w:tr></w:tbl><w:p/>` +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>');
  await page.goto(`/?format=docx${arm}`);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'turned.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
}

/** Where the letters of one colour painted in the top part of the page stand on the screen. */
async function ink(page: Page, color: readonly [number, number, number]) {
  const sheet = await renderedBox(page.locator('canvas[data-page-index]').first());
  const clip = { x: sheet.x, y: sheet.y, width: sheet.width, height: 500 };
  const png = (await page.screenshot({ clip })).toString('base64');
  return page.evaluate(async ({ data, color, clip }) => {
    const image = new Image();
    image.src = 'data:image/png;base64,' + data;
    await image.decode();
    const canvas = document.createElement('canvas');
    canvas.width = image.width;
    canvas.height = image.height;
    const context = canvas.getContext('2d')!;
    context.drawImage(image, 0, 0);
    const { data: rgba } = context.getImageData(0, 0, image.width, image.height);
    let [left, top, right, bottom] = [Infinity, Infinity, -1, -1];
    for (let index = 0; index < rgba.length; index += 4) {
      if (color.some((value, channel) => Math.abs(rgba[index + channel]! - value) > 40)) continue;
      const x = (index / 4) % image.width;
      const y = Math.floor(index / 4 / image.width);
      left = Math.min(left, x); right = Math.max(right, x + 1);
      top = Math.min(top, y); bottom = Math.max(bottom, y + 1);
    }
    return right < 0 ? null : { left: left + clip.x, top: top + clip.y, right: right + clip.x, bottom: bottom + clip.y };
  }, { data: png, color: [...color], clip });
}

async function painted(page: Page, color: readonly [number, number, number]) {
  let box: Awaited<ReturnType<typeof ink>> = null;
  await expect.poll(async () => {
    box = await ink(page, color);
    return box ? box.bottom - box.top : 0;
  }).toBeGreaterThan(40);
  return box!;
}

for (const [arm, label] of [['', 'worker'], ['&peerless=0', 'non-worker']] as const) {
  for (const direction of ['btLr', 'tbRl'] as const) {
    test(`clicks, caret and selection follow ${direction} text in a table cell (${label})`, async ({ page }, info) => {
      await open(page, arm, direction);
      const [red, blue] = [await painted(page, RED), await painted(page, BLUE)];
      const up = direction === 'btLr';
      const sheet = page.locator('canvas[data-page-index]').first();
      const pageTop = (await renderedBox(sheet)).y;
      // The editor may scroll while it is used; the letters move with their page.
      const scrolled = async () => (await renderedBox(sheet)).y - pageTop;
      expect(up ? blue.bottom < red.top : red.bottom < blue.top).toBe(true);
      const at = (box: typeof red, letters: number) => {
        const along = (letters / LETTERS) * (box.bottom - box.top);
        return { x: (box.left + box.right) / 2, y: up ? box.bottom - along : box.top + along };
      };
      const text = async () => ((await page.locator('.canvas-page-mirror .layout-paragraph[data-para-id="00000001"]').first().textContent()) ?? '').replace(/[\s\u200b\ufeff]/g, '');
      const click = async (box: typeof red, letters: number) => {
        const point = at(box, letters);
        await page.mouse.click(point.x, point.y + (await scrolled()));
      };

      const caretAfter = async (box: typeof red, letters: number, before: number) => {
        const edge = at(box, letters).y;
        const caret = page.locator(CARET).first();
        await expect.poll(async () => {
          const shown = await caret.boundingBox();
          return !!shown && shown.width > 10 && shown.height < 4 && Math.abs(shown.y - edge - (await scrolled())) < 5 && shown.x < box.right && shown.x + shown.width > box.left;
        }, { message: `caret after ${before} letters` }).toBe(true);
      };

      for (const [box, letters, before] of [[red, 1, 1], [red, 3, 3], [blue, 2, 6]] as const) {
        await click(box, letters + 0.25);
        await caretAfter(box, letters, before);
        if (before === 3) await info.attach(`caret-${direction}`, { body: await page.screenshot(), contentType: 'image/png' });
        await page.keyboard.press('x');
        await expect.poll(text).toBe(`${'H'.repeat(before)}x${'H'.repeat(2 * LETTERS - before)}`);
        await page.keyboard.press('ControlOrMeta+z');
        await expect.poll(text).toBe('H'.repeat(2 * LETTERS));
      }

      // The border of the two colours: Home and End take the whole line, not one run. Clicks in one spot would make a double-click.
      for (const [key, expected, box, letters, near] of [
        ['End', `${'H'.repeat(2 * LETTERS)}x`, red, LETTERS, -0.25],
        ['Home', `x${'H'.repeat(2 * LETTERS)}`, blue, 0, 0.25],
      ] as const) {
        await click(box, letters + near);
        await caretAfter(box, letters, LETTERS);
        await page.keyboard.press(key);
        await page.keyboard.press('x');
        await expect.poll(text).toBe(expected);
        await page.keyboard.press('ControlOrMeta+z');
        await expect.poll(text).toBe('H'.repeat(2 * LETTERS));
      }

      const moved = await scrolled();
      const [from, to] = [at(red, 1.1), at(blue, 2.1)];
      from.y += moved;
      to.y += moved;
      await page.mouse.move(from.x, from.y);
      await page.mouse.down();
      await page.mouse.move(from.x, (from.y + to.y) / 2, { steps: 4 });
      await page.mouse.move(to.x, to.y, { steps: 4 });
      await page.mouse.up();
      await expect.poll(async () => {
        const boxes = await page.locator(SELECTION).evaluateAll((elements) => elements.map((element) => element.getBoundingClientRect().toJSON() as DOMRect));
        const [top, bottom] = [Math.min(...boxes.map((box) => box.top)), Math.max(...boxes.map((box) => box.bottom))];
        const shift = await scrolled();
        const [first, last] = [at(red, 1).y + shift, at(blue, 2).y + shift];
        return boxes.length > 0 && Math.abs(top - Math.min(first, last)) < 5 && Math.abs(bottom - Math.max(first, last)) < 5 &&
          boxes.every((box) => box.left < red.right && box.right > red.left);
      }, { message: 'selection over the dragged letters' }).toBe(true);
      await info.attach(`selection-${direction}`, { body: await page.screenshot(), contentType: 'image/png' });
      await page.keyboard.press('y');
      await expect.poll(text).toBe('HyHH');
    });
  }
}
