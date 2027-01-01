import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
/** What the worker, and a clipboard that refuses, wait for before they answer. */
type Held = { __held?: Promise<unknown> };
const LOCKED = `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${line('First words')}</w:sdtContent></w:sdt>`;

/** Opens three lines with "Fir" chosen and a worker that takes `delay` ms for each command, as with a large document. */
async function open(page: Page, delay: number, first = line('First words')) {
  await page.addInitScript((delay) => {
    const Native = window.Worker;
    let delivery = Promise.resolve();
    window.Worker = class extends Native {
      postMessage(message: unknown, transfer?: Transferable[] | StructuredSerializeOptions) {
        const post = () => Array.isArray(transfer) ? super.postMessage(message, transfer) : super.postMessage(message, transfer);
        const { __held: held } = window as unknown as Held;
        if ((!delay && !held) || (message as { type?: string }).type !== 'edit') return post();
        delivery = delivery.then(() => held).then(() => new Promise<void>((resolve) => setTimeout(resolve, delay))).then(post);
      }
    };
  }, delay);
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${first}${line('Second words')}${line('Third words')}<w:sectPr/></w:body></w:document>`);
  await page.goto('/?format=docx&peerless=1');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'cut.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(input).toBeEditable();
  const spot = async (text: string) => {
    const box = (await page.locator('.canvas-page-mirror').getByText(text).first().boundingBox())!;
    return [box.x + 12, box.y + box.height / 2] as const;
  };
  const second = await spot('Second words');
  await page.evaluate(() => navigator.clipboard.writeText('old'));
  await page.mouse.click(...await spot('First words'));
  await input.press('Home');
  for (let n = 0; n < 3; n++) await input.press('Shift+ArrowRight');
  await expect(page.getByRole('button', { name: 'Bold', exact: true }).first()).toBeEnabled();
  return { input, press: async (...keys: string[]) => { for (const key of keys) await input.press(key); }, away: () => page.mouse.click(...second) };
}

/** The text of the first two paragraphs of the saved file. */
async function saved(page: Page, info: TestInfo): Promise<string[]> {
  const path = info.outputPath('saved.docx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'),
    (node) => node.textContent ?? '').slice(0, 2), xml);
}

test.beforeEach(({ context }) => context.grantPermissions(['clipboard-read', 'clipboard-write']));

for (const delay of [0, 50, 150]) {
  test(`a cut right behind another key takes its words, and what follows stands where it was typed (${delay} ms a command)`, async ({ page }, info) => {
    const { input, press, away } = await open(page, delay);
    await press('ControlOrMeta+b', 'ControlOrMeta+x');
    await input.pressSequentially('q');
    await away();
    await press('Home', 'ArrowRight', 'ArrowRight');
    await input.pressSequentially('new');
    await expect.poll(() => saved(page, info)).toEqual(['qst words', 'Senewcond words']);
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('Fir');
    await input.focus();
    // What was typed is one step or two, as fast as the keys came; the cut is one of its own.
    const steps = [(await saved(page, info)).join('/')];
    while (steps.at(-1) !== 'First words/Second words' && steps.length < 5) {
      await press('ControlOrMeta+z');
      let now = '';
      await expect.poll(async () => now = (await saved(page, info)).join('/')).not.toBe(steps.at(-1));
      steps.push(now);
    }
    expect(steps.slice(-2)).toEqual(['st words/Second words', 'First words/Second words']);
  });
}

test('a paste right behind a cut puts the cut words where the caret went', async ({ page }, info) => {
  const { press, away } = await open(page, 150);
  await press('ControlOrMeta+b', 'ControlOrMeta+x');
  await away();
  await press('Home', 'ControlOrMeta+v');
  await expect.poll(() => saved(page, info)).toEqual(['st words', 'FirSecond words']);
});

test('a cut that a lock refuses keeps nothing behind it from its place', async ({ page }, info) => {
  const { input, press, away } = await open(page, 150, LOCKED);
  await press('ControlOrMeta+b', 'ControlOrMeta+x', 'q');
  await away();
  await press('Home', 'ArrowRight', 'ArrowRight');
  await input.pressSequentially('new');
  await expect.poll(() => saved(page, info)).toEqual(['First words', 'Senewcond words']);
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('Fir');
});

test('a page that changes what is copied leaves the words of a cut in the clipboard', async ({ page }, info) => {
  const { press } = await open(page, 50);
  await page.evaluate(() => document.addEventListener('copy', (event) => { event.clipboardData!.setData('text/plain', 'Words of the page'); }));
  await press('ControlOrMeta+b', 'ControlOrMeta+x');
  await expect.poll(() => saved(page, info)).toEqual(['st words', 'Second words']);
  expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('Fir');
});

for (const then of [[], ['Shift+Delete'], ['Delete']]) test(`words that the clipboard does not take stay in the text, and the letter behind them too (${['cut', ...then].join(', ')})`, async ({ page }, info) => {
  const { input, press } = await open(page, 0);
  // Every key is pressed before the worker has answered the first and the clipboard the cut.
  await page.evaluate(() => {
    const held = (window as unknown as Held).__held = new Promise((resolve) => window.addEventListener('answer', resolve, { once: true }));
    const refuse = () => held.then(() => { throw new DOMException('Write permission denied.', 'NotAllowedError'); });
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { write: refuse, writeText: refuse } });
    document.execCommand = () => false;
  });
  await press('ControlOrMeta+b', 'ControlOrMeta+x', ...then);
  await input.pressSequentially('q');
  await page.evaluate(() => { window.dispatchEvent(new Event('answer')); });
  await expect.poll(() => saved(page, info)).toEqual(['Firqst words', 'Second words']);
});
