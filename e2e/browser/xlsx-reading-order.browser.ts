import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';

type Box = { x: number; y: number; width: number; height: number };

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const styles = ['', '<alignment readingOrder="1"/>', '<alignment horizontal="right" readingOrder="2"/>',
  '<alignment horizontal="right" readingOrder="1"/>', '<alignment horizontal="left"/>'];
const rows: [text: string, style: number][] = [
  ['שלום abc!', 0], ['שלום abc!', 1], ['שלום abc!', 2], ['שלום abc!', 3], ['שלום abc!', 4], ['1 שלום abc!', 0], ['abc שלום!', 0], ['abc', 1],
];

async function fixture() {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook xmlns="${main}" xmlns:r="${relationships}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relationships}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${relationships}/styles" Target="styles.xml"/></Relationships>`);
  zip.file('xl/styles.xml', `<styleSheet xmlns="${main}"><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${styles.length}">${styles.map((alignment) => `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">${alignment}</xf>`).join('')}</cellXfs></styleSheet>`);
  const cells = rows.map(([text, style], row) => `<row r="${row + 1}" ht="15" customHeight="1"><c r="A${row + 1}" s="${style}" t="inlineStr"><is><t>${text}</t></is></c></row>`);
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}"><sheetFormatPr defaultRowHeight="15" customHeight="1"/><cols><col min="1" max="1" width="30" customWidth="1"/></cols><sheetData>${cells.join('')}</sheetData></worksheet>`);
  return { name: 'reading-order.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: await zip.generateAsync({ type: 'nodebuffer' }) };
}

/** The picture of a cell inside its borders, and how many dark pixels its left and its right half hold. */
async function drawn(page: Page, { x, y, width, height }: Box) {
  const picture = (await page.screenshot({ clip: { x: x + 3, y: y + 3, width: width - 6, height: height - 6 } })).toString('base64');
  const [left, right] = await page.evaluate(async (data) => {
    const image = new Image();
    image.src = `data:image/png;base64,${data}`;
    await image.decode();
    const canvas = document.createElement('canvas');
    canvas.width = image.width; canvas.height = image.height;
    const context = canvas.getContext('2d')!;
    context.drawImage(image, 0, 0);
    const dark = [0, 0];
    context.getImageData(0, 0, image.width, image.height).data.forEach((value, index) => {
      if (index % 4 === 0 && value < 128) dark[(index / 4) % image.width < image.width / 2 ? 0 : 1]! += 1;
    });
    return dark;
  }, picture);
  return { picture, side: left && !right ? 'left' : right && !left ? 'right' : `${left} and ${right}` };
}

test('xlsx cells with Hebrew stand and read as in Excel, also right after they are typed', async ({ page }) => {
  await page.goto('/?format=xlsx');
  await page.locator('input[type=file]').last().setInputFiles(await fixture());
  await expect(page.locator('.editor-stage canvas').first()).toBeVisible({ timeout: 60_000 });
  const scroll = page.getByTestId('xlsx-scroll');
  const name = page.getByTestId('xlsx-name-box');
  const selection = page.getByTestId('xlsx-selection');
  await scroll.press('ControlOrMeta+Home');
  const boxes: Box[] = [];
  for (let row = 1; row <= rows.length + 1; row += 1) {
    await expect(name).toHaveValue(`A${row}`);
    boxes.push((await selection.boundingBox())!);
    await scroll.press('ArrowDown');
  }
  await scroll.press('ArrowRight');
  await scroll.press('ArrowRight');
  const cells = [];
  for (const box of boxes.slice(0, rows.length)) cells.push(await drawn(page, box));
  expect(cells.map(({ side }) => side)).toEqual(['right', 'right', 'right', 'right', 'left', 'right', 'left', 'left']);
  expect(cells[2]!.picture).toBe(cells[0]!.picture);
  expect(cells[1]!.picture).not.toBe(cells[0]!.picture);
  expect(cells[3]!.picture).toBe(cells[1]!.picture);

  for (let step = 0; step < 2; step += 1) await scroll.press('ArrowLeft');
  // An empty cell, then the one that holds Latin letters and sets its order to left to right.
  for (const [row, direction, like] of [[rows.length + 1, 'rtl', 0], [rows.length, 'ltr', 1]] as const) {
    for (let step = row; step < rows.length + 2; step += 1) await scroll.press('ArrowUp');
    await expect(name).toHaveValue(`A${row}`);
    await page.keyboard.insertText('שלום abc!');
    const input = page.getByTestId('xlsx-cell-editor');
    await expect(input).toHaveValue('שלום abc!');
    expect(await input.evaluate((element) => getComputedStyle(element).direction)).toBe(direction);
    await page.keyboard.press('Enter');
    await expect(input).toHaveCount(0);
    if (row === rows.length) await scroll.press('ArrowDown');
    await expect(name).toHaveValue(`A${rows.length + 2}`);
    for (let step = 0; step < 2; step += 1) await scroll.press('ArrowRight');
    await expect.poll(async () => (await drawn(page, boxes[row - 1]!)).picture).toBe(cells[like]!.picture);
    for (let step = 0; step < 2; step += 1) await scroll.press('ArrowLeft');
  }
});
