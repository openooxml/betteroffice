import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const namespaces = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${office}"`;
const emu = (value: number) => Math.round(value * 9525);

/** A slide of 960 x 540 px with a text box at 100, 100, one paragraph for each text. */
async function fixture(...texts: string[]) {
  const zip = new JSZip();
  const relationships = (items: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`);
  zip.file('_rels/.rels', relationships(`<Relationship Id="rId1" Type="${office}/officeDocument" Target="ppt/presentation.xml"/>`));
  zip.file('ppt/presentation.xml', `<p:presentation ${namespaces}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="${emu(960)}" cy="${emu(540)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', relationships(`<Relationship Id="rId1" Type="${office}/slide" Target="slides/slide1.xml"/>`));
  const paragraphs = texts.map((text) => `<a:p><a:r><a:rPr sz="3200"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Liberation Sans"/><a:cs typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld ${namespaces}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Line"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(100)}" y="${emu(100)}"/><a:ext cx="${emu(700)}" cy="${emu(200)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paragraphs.join('')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  return [...await zip.generateAsync({ type: 'nodebuffer' })];
}

type Probe = { editor: object | null; load(bytes: number[], shortcuts: object): Promise<void>; texts(): Promise<string[]> };
const texts = (page: Page) => page.evaluate(() => {
  const probe = (window as unknown as { __shortcuts: Probe }).__shortcuts;
  return probe.editor ? probe.texts() : [];
});

async function open(page: Page, mode: string, ...lines: string[]) {
  await page.goto(`/pptx-shortcuts.html?mode=${mode}`);
  const bytes = await fixture(...lines);
  await page.evaluate((data) => (window as unknown as { __shortcuts: Probe }).__shortcuts.load(data, {}), bytes);
  await expect(page.getByTestId('pptx-slide-canvas')).toBeVisible();
  await expect.poll(async () => (await texts(page)).join('\n')).toContain(lines.join('\n'));
}

async function point(page: Page, x: number, line = 0) {
  const bounds = (await page.getByTestId('pptx-slide-canvas').boundingBox())!;
  return [bounds.x + x * bounds.width / 960, bounds.y + (128 + line * 49) * bounds.height / 540] as const;
}

/** Puts the keys into the box, which takes two clicks, and waits until the next one counts as new. */
async function enter(page: Page) {
  await page.mouse.dblclick(...await point(page, 690));
  await page.waitForTimeout(700);
}

/** The left and right edges of a line's letters as the font measures them, in the order they are seen. */
async function letterEdges(page: Page, seen: string) {
  const widths = await page.evaluate(async (letters) => {
    const face = new FontFace('Measured', 'url(/@fs' + new URL(performance.getEntriesByType('resource')
      .find(({ name }) => name.includes('LiberationSans-Regular'))!.name).pathname.replace(/^\/@fs/, '') + ')');
    document.fonts.add(await face.load());
    const context = document.createElement('canvas').getContext('2d')!;
    context.font = `${32 * 96 / 72}px Measured`;
    return letters.map((letter) => context.measureText(letter).width);
  }, [...seen]);
  let left = 109.6;
  return widths.map((width) => [left, left += width] as const);
}

const HEBREW = /[א-ת]/;
const LINES = [
  { text: 'H א B', order: [0, 1, 2, 3, 4] },
  { text: 'HאבB', order: [0, 2, 1, 3] },
  { text: '12 א', order: [0, 1, 2, 3] },
];

for (const mode of ['worker', 'legacy']) {
  test(`${mode}: a click on either quarter of a letter writes on that side of it`, async ({ page }) => {
    test.setTimeout(180_000);
    for (const { text, order } of LINES) {
      for (const [at, index] of order.entries()) for (const side of ['left', 'right'] as const) {
        await open(page, mode, text);
        const edges = await letterEdges(page, order.map((letter) => text[letter]).join(''));
        const [left, right] = edges[at]!;
        await enter(page);
        await page.mouse.click(...await point(page, side === 'left' ? left + (right - left) / 4 : right - (right - left) / 4));
        await page.keyboard.press('x');
        const position = (side === 'left') === HEBREW.test(text[index]!) ? index + 1 : index;
        await expect.poll(() => texts(page), { message: `${text} ${index} ${side}` }).toEqual([`${text.slice(0, position)}x${text.slice(position)}`]);
      }
    }
  });

  test(`${mode}: an Arabic digit on its own is clicked from left to right`, async ({ page }) => {
    for (const [x, expected] of [[113, 'x\u0661'], [140, '\u0661x']] as const) {
      await open(page, mode, '\u0661');
      await enter(page);
      await page.mouse.click(...await point(page, x));
      await page.keyboard.press('x');
      await expect.poll(() => texts(page)).toEqual([expected]);
    }
  });

  test(`${mode}: a double click on either quarter of a letter takes its word`, async ({ page }) => {
    for (const [text, expected] of [['H א B', 'H x B'], ['12 א', '12 x']] as const) for (const quarter of [0.2, 0.8]) {
      await open(page, mode, text);
      const at = text.indexOf('א');
      const [left, right] = (await letterEdges(page, text))[at]!;
      await enter(page);
      await page.mouse.dblclick(...await point(page, left + (right - left) * quarter));
      await page.keyboard.press('x');
      await expect.poll(() => texts(page), { message: `${text} ${quarter}` }).toEqual([expected]);
    }
  });

  test(`${mode}: up and down start from the caret that is drawn`, async ({ page }) => {
    for (const { line, key, expected } of [
      { line: 0, key: 'ArrowDown', expected: 'HאבB\nHxHHHHH' },
      { line: 1, key: 'ArrowUp', expected: 'HxאבB\nHHHHHH' },
    ]) {
      await open(page, mode, 'HאבB', 'HHHHHH');
      const [left, right] = (await letterEdges(page, 'H'))[0]!;
      await enter(page);
      await page.mouse.click(...await point(page, right - (right - left) / 5, line));
      await page.keyboard.press(key);
      await page.keyboard.press('x');
      await expect.poll(async () => (await texts(page)).join('\n'), { message: key }).toBe(expected);
    }
  });

  test(`${mode}: the caret is drawn at the letter that was clicked and at the letter just written`, async ({ page }) => {
    await open(page, mode, 'HאבB');
    const edges = await letterEdges(page, 'HבאB');
    await enter(page);
    /** Whether the caret stands at `x`: on the page or in the canvas, above the letters. */
    const caretAt = (x: number) => page.evaluate((x) => {
      const element = document.querySelector<HTMLElement>('[data-testid="pptx-caret"]');
      if (element) return element.style.visibility === 'visible' && Math.abs(parseFloat(element.style.left) - x) < 1.5;
      // The in-page editor draws it on a canvas of its own over the slide.
      const overlay = document.querySelector('[data-testid="pptx-slide-canvas"]')!.parentElement!.querySelector<HTMLCanvasElement>('canvas:not([data-testid])')!;
      const ratio = overlay.width / 960;
      const { data } = overlay.getContext('2d')!.getImageData(Math.round((x - 1) * ratio), Math.round(109 * ratio), Math.ceil(4 * ratio), 1);
      return data.some((value, at) => at % 4 === 3 && value > 128);
    }, x);
    await page.mouse.click(...await point(page, edges[0]![1] - 5));
    await expect.poll(() => caretAt(edges[0]![1]), { intervals: [60] }).toBe(true);
    await page.waitForTimeout(700);
    await page.mouse.click(...await point(page, edges[2]![1] - 4));
    await expect.poll(() => caretAt(edges[2]![1]), { intervals: [60] }).toBe(true);
    await page.waitForTimeout(700);
    await page.mouse.click(...await point(page, edges[1]![0] + 4));
    await expect.poll(() => caretAt(edges[1]![0]), { intervals: [60] }).toBe(true);
    if (mode === 'worker') await page.keyboard.insertText('ב');
    else await page.evaluate(() => document.activeElement!.dispatchEvent(new KeyboardEvent('keydown', { key: 'ב', bubbles: true, cancelable: true })));
    await expect.poll(() => texts(page)).toEqual(['HאבבB']);
    await expect.poll(() => caretAt(edges[1]![0]), { intervals: [60] }).toBe(true);
  });
}

test('worker: a right click on a letter outside the selection moves the caret there before Paste', async ({ page }) => {
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
  for (const { text, quarter, expected } of [
    { text: 'HאB', quarter: 0.8, expected: 'HxאB' },
    { text: 'HאB', quarter: 0.2, expected: 'HאxB' },
    { text: 'HאבB', quarter: 0.2, expected: 'HאבxB' },
  ]) {
    await open(page, 'worker', text);
    const seen = text === 'HאB' ? text : 'HבאB';
    const [left, right] = (await letterEdges(page, seen))[1]!;
    await enter(page);
    await page.keyboard.press('Home');
    await page.keyboard.press('Shift+ArrowRight');
    await page.evaluate(() => navigator.clipboard.writeText('x'));
    await page.mouse.click(...await point(page, left + (right - left) * quarter), { button: 'right' });
    await page.getByRole('menuitem', { name: /^Paste/ }).first().click();
    await expect.poll(() => texts(page), { message: `${text} ${quarter}` }).toEqual([expected]);
  }
});

test('legacy: three typed letters read the story three times', async ({ page }) => {
  const reads = async (text: string) => {
    await open(page, 'legacy', text);
    await enter(page);
    await page.mouse.click(...await point(page, 690));
    await page.evaluate(() => {
      const { handle } = (window as unknown as { __shortcuts: { editor: { handle: { story(id: string): unknown } } } }).__shortcuts.editor;
      const story = handle.story.bind(handle);
      Object.assign(window, { __reads: 0 });
      handle.story = (id) => { (window as unknown as { __reads: number }).__reads += 1; return story(id); };
    });
    for (const letter of 'abc') await page.keyboard.press(letter);
    return page.evaluate(() => (window as unknown as { __reads: number }).__reads);
  };
  expect(await reads('Plain words')).toBe(3);
  expect(await reads('שלום words')).toBe(3);
});
