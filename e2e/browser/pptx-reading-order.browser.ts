import { expect, test, type Page, type TestInfo } from 'playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { inputReady, inspectDeck, slideCanvas } from './pptx-async-helpers';

const relationship = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const namespaces = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${relationship}"`;
const emu = (value: number) => Math.round(value * 9525);
const ENGLISH = 'Say שלום 12 now';
const HEBREW = 'שלום Excel עולם';

/** A slide of 960 x 540 px with one line of text, 40 px from the top of a box at 100, 100. */
async function fixture(text: string, rtl: boolean) {
  const zip = new JSZip();
  const relationships = (items: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
  zip.file('_rels/.rels', relationships(`<Relationship Id="rId1" Type="${relationship}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation ${namespaces}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${emu(960)}" cy="${emu(540)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', relationships(`<Relationship Id="rId1" Type="${relationship}/slide" Target="slides/slide1.xml"/>`));
  zip.file('ppt/slides/slide1.xml', `<p:sld ${namespaces}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Line"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(100)}" y="${emu(100)}"/><a:ext cx="${emu(700)}" cy="${emu(80)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr rtl="${rtl ? 1 : 0}"/><a:r><a:rPr sz="3200"><a:latin typeface="Liberation Sans"/><a:cs typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page, text: string, rtl: boolean) {
  await page.goto('/?format=pptx');
  await page.locator('input[type=file]').last().setInputFiles({
    name: 'line.pptx', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer: await fixture(text, rtl),
  });
  await inputReady(page);
  await clickAt(page, 450);
  await expect(page.getByRole('textbox', { name: 'Slide text', exact: true })).toBeFocused();
}

async function clickAt(page: Page, x: number, { count = 1 } = {}) {
  const bounds = (await slideCanvas(page).boundingBox())!;
  await page.mouse.click(bounds.x + x * bounds.width / 960, bounds.y + 126 * bounds.height / 540, { clickCount: count });
}

const caret = (page: Page) => page.getByTestId('pptx-caret').evaluate((element) => parseFloat(element.style.left));

/** Where the caret stands before each letter of the line and behind the last, by real keys. */
async function stops(page: Page, length: number) {
  await page.keyboard.press('Home');
  const places: number[] = [];
  for (let position = 0; position <= length; position++) {
    if (position > 0) await page.keyboard.press('ArrowRight');
    await page.waitForTimeout(40);
    places.push(await caret(page));
  }
  return places;
}

async function saved(page: Page, info: TestInfo) {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const file = info.outputPath('saved.pptx');
  await (await downloading).saveAs(file);
  return (await inspectDeck(page, await readFile(file)))[0]!.shapes[0]!.text;
}

const rises = (places: number[]) => places.slice(1).every((place, index) => place > places[index]!);
const falls = (places: number[]) => places.slice(1).every((place, index) => place < places[index]!);

/** Whether the selection is drawn at `x`, above the letters of the line. */
const selectedAt = (page: Page, x: number) => slideCanvas(page).evaluate((element, x) => {
  const canvas = element as HTMLCanvasElement;
  const [red, , blue] = canvas.getContext('2d')!.getImageData(Math.round(x * canvas.width / 960), Math.round(109 * canvas.height / 540), 1, 1).data;
  return blue! - red! > 20;
}, x);

async function caretAt(page: Page, position: number) {
  await page.keyboard.press('Home');
  for (let step = 0; step < position; step++) await page.keyboard.press('ArrowRight');
}

async function drag(page: Page, from: number, to: number) {
  const bounds = (await slideCanvas(page).boundingBox())!;
  const point = (x: number) => [bounds.x + x * bounds.width / 960, bounds.y + 126 * bounds.height / 540] as const;
  await page.mouse.move(...point(from));
  await page.mouse.down();
  await page.mouse.move(...point((from + to) / 2), { steps: 3 });
  await page.mouse.move(...point(to), { steps: 3 });
  await page.mouse.up();
}

/** Saves the slide, looks at its text and puts the keys back into the line. */
async function expectText(page: Page, info: TestInfo, text: string) {
  await expect.poll(() => saved(page, info)).toBe(text);
  await clickAt(page, 450);
  await expect(page.getByRole('textbox', { name: 'Slide text', exact: true })).toBeFocused();
}

/** The left and right edges of the letters of a word of the other direction between two blanks. The caret stands where the letter behind it begins, so the blanks tell where the word's last letter ends. */
function wordLetters(places: number[], start: number, end: number): [number, number][] {
  const edges = [...places.slice(start, end), places[start - 1]! + places[end + 1]! - places[end]!];
  return edges.slice(1).map((edge, index) => [Math.min(edge, edges[index]!), Math.max(edge, edges[index]!)]);
}

test('the caret walks through a Hebrew word and a number in an English line with their letters', async ({ page }, info) => {
  await open(page, ENGLISH, false);
  const places = await stops(page, ENGLISH.length);
  // 'Say ' stands left, then the number, then the word, whose letters run to the left, then ' now'.
  expect(rises(places.slice(0, 4))).toBe(true);
  expect(falls(places.slice(4, 9))).toBe(true);
  expect(rises(places.slice(9, 11))).toBe(true);
  expect(rises(places.slice(12))).toBe(true);
  expect(Math.max(places[9]!, places[10]!)).toBeLessThan(places[7]!);
  await page.keyboard.press('End');
  await expect.poll(() => caret(page)).toBe(places.at(-1));
  // A click between the second and the third Hebrew letter writes there, and the caret stays beside the new letter.
  await clickAt(page, places[6]! + 2);
  await page.keyboard.insertText('ב');
  await expect.poll(() => caret(page)).toBeLessThan(places[6]! + 2);
  await expectText(page, info, 'Say שלבום 12 now');
});

test('typing at the edge of a number in an English line with Hebrew lengthens the number', async ({ page }, info) => {
  await open(page, ENGLISH, false);
  await caretAt(page, 11);
  await page.keyboard.type('3');
  await expectText(page, info, 'Say שלום 123 now');
});

for (const { name, text, rtl, start, end } of [
  { name: 'a Hebrew word in an English line', text: 'Say שלום now', rtl: false, start: 4, end: 8 },
  { name: 'an English word in a Hebrew line', text: 'שלום Word עולם', rtl: true, start: 5, end: 9 },
]) {
  test(`${name}: each letter is selected where it stands, by keys and by mouse`, async ({ page }, info) => {
    await open(page, text, rtl);
    const places = await stops(page, text.length);
    const word = wordLetters(places, start, end);
    for (const [index, [left, right]] of word.entries()) {
      await caretAt(page, start + index);
      await page.keyboard.press('Shift+ArrowRight');
      for (const [other, [from, to]] of word.entries()) {
        await expect.poll(() => selectedAt(page, (from + to) / 2), { message: `${index} ${other}` }).toBe(other === index);
      }
      await clickAt(page, 850);
      const inset = (right - left) / 5;
      const [near, far] = rtl ? [left + inset, right - inset] : [right - inset, left + inset];
      await drag(page, near, far);
      await expect.poll(() => selectedAt(page, (left + right) / 2)).toBe(true);
    }
    // A selection over the border of both directions is two pieces.
    await caretAt(page, start - 2);
    for (let step = 0; step < 3; step++) await page.keyboard.press('Shift+ArrowRight');
    const [first, second] = word;
    await expect.poll(() => selectedAt(page, (first![0] + first![1]) / 2)).toBe(true);
    await expect.poll(() => selectedAt(page, (second![0] + second![1]) / 2)).toBe(false);
    await page.keyboard.insertText('-');
    await expectText(page, info, `${text.slice(0, start - 2)}-${text.slice(start + 1)}`);
  });

  test(`${name}: clicks at its borders, Backspace, Delete and a double click meet the letters they are at`, async ({ page }, info) => {
    await open(page, text, rtl);
    const places = await stops(page, text.length);
    const word = wordLetters(places, start, end);
    const inset = 3;
    const [firstEdge, lastEdge] = rtl ? [word[0]![0] + inset, word.at(-1)![1] - inset] : [word[0]![1] - inset, word.at(-1)![0] + inset];
    // Just inside the word's last letter: behind it, and the caret stands there.
    await clickAt(page, lastEdge);
    await expect.poll(async () => Math.abs(await caret(page) - lastEdge)).toBeLessThan(inset + 1);
    await page.keyboard.press('Backspace');
    await expectText(page, info, text.slice(0, end - 1) + text.slice(end));
    await page.keyboard.press('ControlOrMeta+z');
    await expectText(page, info, text);
    // Just inside its first letter: before it.
    await clickAt(page, firstEdge);
    await page.keyboard.press('Delete');
    await expectText(page, info, text.slice(0, start) + text.slice(start + 1));
    await page.keyboard.press('ControlOrMeta+z');
    await expectText(page, info, text);
    await clickAt(page, firstEdge);
    await page.keyboard.press('Backspace');
    await expectText(page, info, text.slice(0, start - 1) + text.slice(start));
    await page.keyboard.press('ControlOrMeta+z');
    await expectText(page, info, text);
    await clickAt(page, places[start + 2]!, { count: 2 });
    await expect.poll(() => selectedAt(page, (places[start + 1]! + places[start + 2]!) / 2)).toBe(true);
    await page.keyboard.insertText('X');
    await expectText(page, info, `${text.slice(0, start)}X${text.slice(end)}`);
  });
}

test('an English word keeps its direction in a Hebrew line, and a composed letter lands at its caret', async ({ page, browserName }, info) => {
  await open(page, HEBREW, true);
  const places = await stops(page, HEBREW.length);
  expect(falls(places.slice(0, 5))).toBe(true);
  expect(rises(places.slice(5, 10))).toBe(true);
  expect(falls(places.slice(11))).toBe(true);
  expect(Math.max(...places.slice(5, 11))).toBeLessThan(places[3]!);
  await clickAt(page, places[7]! + 2);
  if (browserName === 'chromium') {
    const session = await page.context().newCDPSession(page);
    await session.send('Input.imeSetComposition', { text: 'é', selectionStart: 1, selectionEnd: 1 });
    await session.send('Input.insertText', { text: 'é' });
  } else {
    await page.keyboard.insertText('é');
  }
  await expect.poll(() => saved(page, info)).toBe('שלום Exécel עולם');
});
