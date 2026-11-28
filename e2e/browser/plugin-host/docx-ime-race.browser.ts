import { test, expect, type Page } from 'playwright/test';
import JSZip from 'jszip';
import type {} from './docx-peerless-collab-probe';

const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const editor = (page: Page, index: number) => page.locator(`[data-editor="${index}"]`);
const input = (page: Page, index: number) => editor(page, index).locator('textarea.paged-editor__input');
const text = (page: Page, index: number) => page.evaluate(index => window.__docxPeerlessCollab.text(index), index);
const paragraph = (value: string, newPage = false) => `<w:p>${newPage ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:rPr><w:rFonts w:ascii="Liberation Sans" w:hAnsi="Liberation Sans"/></w:rPr><w:t xml:space="preserve">${value}</w:t></w:r></w:p>`;

async function fixture(body: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="${wordNamespace}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function load(page: Page, bytes: Buffer) {
  await page.evaluate(bytes => window.__docxPeerlessCollab.load(bytes), Array.from(bytes));
  await expect.poll(() => page.evaluate(() => [0, 1].every(index => window.__docxPeerlessCollab.synced(index)))).toBe(true);
  for (const index of [0, 1]) {
    await expect(editor(page, index).locator('canvas').first()).toBeVisible({ timeout: 60_000 });
    await expect(input(page, index)).toBeEditable();
  }
}

async function open(page: Page, body = paragraph('abcdef')) {
  await page.goto('/docx-peerless-collab.html');
  await page.waitForFunction(() => '__docxPeerlessCollab' in window);
  await page.evaluate(() => window.__docxPeerlessCollab.ready);
  await load(page, await fixture(body));
}

async function at(page: Page, index: number, offset: number) {
  const target = input(page, index);
  await target.focus();
  await target.press('ControlOrMeta+Home');
  for (let step = 0; step < offset; step++) await target.press('ArrowRight');
  return target;
}

async function vectorsMatch(page: Page) {
  await expect.poll(() => page.evaluate(async () => {
    const vectors = await Promise.all([0, 1].map(index => window.__docxPeerlessCollab.stateVector(index)));
    return JSON.stringify(vectors[0]) === JSON.stringify(vectors[1]);
  })).toBe(true);
}

async function converged(page: Page, paragraphs: string[], paint = paragraphs) {
  for (const index of [0, 1]) {
    await expect.poll(() => text(page, index)).toBe(paragraphs.join('\n'));
    for (const value of paint) {
      await expect.poll(() => page.evaluate(index => window.__docxPeerlessCollab.painted(index), index)).toContain(value);
    }
  }
  await vectorsMatch(page);
}

async function hold(page: Page) {
  await page.evaluate(() => {
    window.__docxPeerlessCollab.hold(0);
    window.__docxPeerlessCollab.hold(1);
  });
}

async function release(page: Page, reverse = false) {
  for (const index of [0, 1]) {
    await expect.poll(() => page.evaluate(index => window.__docxPeerlessCollab.heldUpdates(index), index)).toBeGreaterThan(0);
  }
  await page.evaluate(reverse => {
    for (const index of reverse ? [1, 0] : [0, 1]) window.__docxPeerlessCollab.release(index);
  }, reverse);
}

async function save(page: Page, index: number) {
  const downloading = page.waitForEvent('download');
  await input(page, index).press('ControlOrMeta+s');
  const stream = await (await downloading).createReadStream();
  expect(stream).not.toBeNull();
  const chunks: Buffer[] = [];
  for await (const chunk of stream!) chunks.push(Buffer.from(chunk));
  const bytes = Buffer.concat(chunks);
  const zip = await JSZip.loadAsync(bytes);
  const part = zip.file('word/document.xml');
  expect(part).not.toBeNull();
  const xml = await part!.async('string');
  const content = await page.evaluate(({ xml, ns }) => {
    const document = new DOMParser().parseFromString(xml, 'application/xml');
    if (document.querySelector('parsererror')) throw new Error('Invalid saved document.xml');
    const elements = (root: Document | Element, name: string) => Array.from(root.getElementsByTagNameNS(ns, name));
    const value = (root: Element) => elements(root, 't').map(node => node.textContent ?? '').join('');
    return {
      paragraphs: elements(document, 'p').map(value),
      cells: elements(document, 'tc').map(value),
      bold: elements(document, 'r').filter(run => {
        const mark = elements(run, 'rPr')[0]?.getElementsByTagNameNS(ns, 'b')[0];
        return mark && !['0', 'false', 'off'].includes(mark.getAttributeNS(ns, 'val') ?? '1');
      }).map(value).join(''),
    };
  }, { xml, ns: wordNamespace });
  return { bytes, xml, ...content };
}

async function saved(page: Page, paragraphs: string[], cells?: string[]) {
  const left = await save(page, 0);
  const right = await save(page, 1);
  for (const result of [left, right]) {
    expect(result.paragraphs).toEqual(paragraphs);
    if (cells) expect(result.cells).toEqual(cells);
  }
  expect(right.xml).toBe(left.xml);
  return left;
}

async function undoRedo(page: Page, index: number, undone: string[], redone: string[]) {
  await input(page, index).press('ControlOrMeta+z');
  await converged(page, undone);
  await saved(page, undone);
  await input(page, index).press('ControlOrMeta+Shift+z');
  await converged(page, redone);
}

async function remoteType(page: Page, index: number, value: string) {
  await input(page, index).evaluate((element, value) => element.dispatchEvent(new InputEvent('beforeinput', {
    bubbles: true, cancelable: true, inputType: 'insertText', data: value,
  })), value);
}

test.afterEach(async ({ page }) => {
  if (await page.evaluate(() => '__docxPeerlessCollab' in window)) {
    expect(await page.evaluate(() => window.__docxPeerlessCollab.errors)).toEqual([]);
  }
});

const languages = [
  { name: 'Korean', stages: ['ㅎ', '하', '한'], final: '한' },
  { name: 'Japanese', stages: ['か', 'かな', 'かなじ'], final: '仮名字' },
  { name: 'Chinese', stages: ['z', 'zh', 'zhong'], final: '中' },
] as const;

const observe = (label: string, value: unknown) => console.log(`OBS ${label} ${JSON.stringify(value)}`);

async function stage(target: ReturnType<typeof input>, value: string, start = false) {
  await target.evaluate((element, { value, start }) => {
    const textarea = element as HTMLTextAreaElement;
    if (start) textarea.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }));
    textarea.value = value;
    textarea.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: value }));
    textarea.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertCompositionText', data: value, isComposing: true }));
    textarea.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: value, isComposing: true }));
  }, { value, start });
}

async function end(target: ReturnType<typeof input>, value: string) {
  await target.evaluate((element, value) => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: value })), value);
}

for (const language of languages) {
  test(`${language.name}: a collaborator typing before the composition in its paragraph, twice, rebases every stage`, async ({ page }) => {
    await open(page);
    await converged(page, ['abcdef']);
    await at(page, 1, 1);
    const composing = await at(page, 0, 3);
    const [first, second, third] = language.stages;
    await stage(composing, first, true);
    await expect.poll(() => text(page, 1)).toBe(`abc${first}def`);
    await remoteType(page, 1, 'R');
    await expect.poll(() => text(page, 1)).toBe(`aRbc${first}def`);
    await stage(composing, second);
    await expect.poll(() => text(page, 1)).toBe(`aRbc${second}def`);
    await remoteType(page, 1, 'S');
    await expect.poll(() => text(page, 1)).toBe(`aRSbc${second}def`);
    await stage(composing, third);
    await expect.poll(() => text(page, 1)).toBe(`aRSbc${third}def`);
    await expect(composing).toBeFocused();
    await expect(composing).toHaveValue(third);
    await end(composing, language.final);
    await converged(page, [`aRSbc${language.final}def`]);
    await undoRedo(page, 0, ['aRSbcdef'], [`aRSbc${language.final}def`]);
    await saved(page, [`aRSbc${language.final}def`]);
  });

  test(`${language.name}: a collaborator typing in another paragraph keeps the composition open and exact`, async ({ page }) => {
    await open(page, paragraph('abcdef') + paragraph('xyz'));
    await converged(page, ['abcdef', 'xyz']);
    const remote = input(page, 1);
    await remote.focus();
    await remote.press('ControlOrMeta+End');
    const composing = await at(page, 0, 3);
    const [first, second, third] = language.stages;
    await stage(composing, first, true);
    await expect.poll(() => text(page, 1)).toBe(`abc${first}def\nxyz`);
    await remoteType(page, 1, 'R');
    await expect.poll(() => text(page, 1)).toBe(`abc${first}def\nxyzR`);
    await stage(composing, second);
    await remoteType(page, 1, 'S');
    await stage(composing, third);
    await expect.poll(() => text(page, 1)).toBe(`abc${third}def\nxyzRS`);
    await expect(composing).toHaveValue(third);
    await end(composing, language.final);
    await converged(page, [`abc${language.final}def`, 'xyzRS']);
    await undoRedo(page, 0, ['abcdef', 'xyzRS'], [`abc${language.final}def`, 'xyzRS']);
    await saved(page, [`abc${language.final}def`, 'xyzRS']);
  });
}

for (const local of ['bold', 'undo', 'paste'] as const) {
  test(`a local ${local} during an open composition with a collaborator typing leaves both replicas equal and uncorrupted`, async ({ page }) => {
    await open(page);
    await converged(page, ['abcdef']);
    await at(page, 1, 1);
    const composing = await at(page, 0, 3);
    await stage(composing, 'か', true);
    await expect.poll(() => text(page, 1)).toBe('abcかdef');
    if (local === 'bold') await composing.press('ControlOrMeta+b');
    if (local === 'undo') await composing.press('ControlOrMeta+z');
    if (local === 'paste') {
      await composing.evaluate(element => {
        const data = new DataTransfer();
        data.setData('text/plain', 'P');
        element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: data }));
      });
    }
    await remoteType(page, 1, 'R');
    await stage(composing, 'かな');
    await page.waitForTimeout(500);
    observe(`${local}-open`, { remote: await text(page, 1), value: await composing.inputValue() });
    await end(composing, '仮名');
    await vectorsMatch(page);
    const result = [await text(page, 0), await text(page, 1)];
    observe(`${local}-ended`, result);
    expect(result[0]).toBe(result[1]);
    expect(result[0]).toMatch(/^aRbc(仮名)?P?def$|^aRbcP?(仮名)?def$/u);
    const files = [await save(page, 0), await save(page, 1)];
    expect(files[1].xml).toBe(files[0].xml);
    observe(`${local}-saved`, { paragraphs: files[0].paragraphs, bold: files[0].bold });
  });
}
