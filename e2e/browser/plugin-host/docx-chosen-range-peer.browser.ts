import { expect, test, type Page } from 'playwright/test';
import JSZip from 'jszip';
import type {} from './docx-peerless-collab-probe';

const LINES = ['Seed', 'Next'];
const editor = (page: Page, index: number) => page.locator(`[data-editor="${index}"]`);
const input = (page: Page, index: number) => index === 1
  ? editor(page, 1).locator('textarea.paged-editor__input').or(page.locator('textarea[data-testid="yrs-input"]')).last()
  : editor(page, index).locator('textarea.paged-editor__input');
const text = (page: Page, index: number) => page.evaluate((index) => window.__docxPeerlessCollab.text(index), index);

async function open(page: Page, query = '') {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${LINES.map((line) => `<w:p><w:r><w:t>${line}</w:t></w:r></w:p>`).join('')}<w:sectPr/></w:body></w:document>`);
  const bytes = [...await zip.generateAsync({ type: 'uint8array' })];
  await page.goto(`/docx-peerless-collab.html${query}`);
  await page.waitForFunction(() => '__docxPeerlessCollab' in window);
  await page.evaluate(() => window.__docxPeerlessCollab.ready);
  await page.evaluate((bytes) => window.__docxPeerlessCollab.load(bytes), bytes);
  await expect.poll(() => page.evaluate(() => [0, 1].every((index) => window.__docxPeerlessCollab.synced(index)))).toBe(true);
  for (const index of [0, 1]) {
    await expect(editor(page, index).locator('canvas').first()).toBeVisible({ timeout: 60_000 });
    await expect(input(page, index)).toBeEditable();
  }
  await reads(page, 'Seed\nNext');
}

/** Both documents read `value`, and both editors show it. */
async function reads(page: Page, value: string) {
  for (const index of [0, 1]) {
    await expect.poll(() => text(page, index)).toBe(value);
    for (const line of value.split('\n')) await expect.poll(() => page.evaluate((index) => window.__docxPeerlessCollab.painted(index), index)).toContain(line);
  }
}

async function caret(page: Page, index: number, line: number, offset: number) {
  const target = input(page, index);
  await target.focus();
  await target.press('ControlOrMeta+Home');
  for (let step = 0; step < line; step++) await target.press('ArrowDown');
  for (let step = 0; step < offset; step++) await target.press('ArrowRight');
  return target;
}

/** Chooses `ee` of `Seed` by keys, from either side. */
async function choose(page: Page, index: number, back = false) {
  const target = await caret(page, index, 0, back ? 3 : 1);
  for (let step = 0; step < 2; step++) await target.press(back ? 'Shift+ArrowLeft' : 'Shift+ArrowRight');
  return target;
}

const typed = async (page: Page, index: number, line: number, offset: number, value = 'XY') => (await caret(page, index, line, offset)).pressSequentially(value);

test.afterEach(async ({ page }) => {
  if (await page.evaluate(() => '__docxPeerlessCollab' in window)) expect(await page.evaluate(() => window.__docxPeerlessCollab.errors)).toEqual([]);
});

const KEYS = { Delete: 'SXYd', Backspace: 'SXYd', 'ControlOrMeta+x': 'SXYd', N: 'SNXYd', Enter: 'S\nXYd' };
for (const [key, left] of Object.entries(KEYS)) for (const back of [false, true]) {
  test(`${key} on a word chosen ${back ? 'from its end' : 'from its start'} leaves what a colleague typed behind it`, async ({ page }) => {
    await open(page);
    await choose(page, 0, back);
    await typed(page, 1, 0, 3);
    await reads(page, 'SeeXYd\nNext');
    await input(page, 0).focus();
    await input(page, 0).press(key);
    await reads(page, `${left}\nNext`);
  });
}

test('the editor without a worker leaves what a colleague typed behind the chosen word', async ({ page }) => {
  await open(page, '?mixed=1');
  await choose(page, 1);
  await typed(page, 0, 0, 3);
  await reads(page, 'SeeXYd\nNext');
  await input(page, 1).focus();
  await input(page, 1).press('Delete');
  await reads(page, 'SXYd\nNext');
});

test('a colleague types behind a double-clicked word, a line chosen by three clicks and a whole document', async ({ page }) => {
  await open(page);
  const word = (await editor(page, 0).locator('.canvas-page-mirror').getByText('Seed').first().boundingBox())!;
  const spot = [word.x + word.width / 2, word.y + word.height / 2] as const;
  await page.mouse.dblclick(...spot);
  await typed(page, 1, 0, 4);
  await reads(page, 'SeedXY\nNext');
  await input(page, 0).focus();
  await input(page, 0).press('Delete');
  await reads(page, 'XY\nNext');
  await page.mouse.click(word.x + 4, word.y + word.height / 2, { clickCount: 3 });
  await typed(page, 1, 1, 0, 'Z');
  await reads(page, 'XY\nZNext');
  await input(page, 0).focus();
  await input(page, 0).press('Delete');
  await expect.poll(() => text(page, 0)).toMatch(/^\n?ZNext$/);
  await reads(page, await text(page, 0));
  await input(page, 0).press('ControlOrMeta+a');
  const last = input(page, 1);
  await last.focus();
  await last.press('ControlOrMeta+End');
  await last.pressSequentially('Q');
  await expect.poll(() => text(page, 0)).toMatch(/ZNextQ$/);
  await input(page, 0).focus();
  await input(page, 0).press('Delete');
  await reads(page, 'Q');
});

test('a word a colleague took out: one Delete leaves the caret, the next takes the letter behind it', async ({ page }) => {
  await open(page);
  await choose(page, 0);
  await choose(page, 1);
  await input(page, 1).press('Delete');
  await reads(page, 'Sd\nNext');
  await input(page, 0).focus();
  await input(page, 0).press('Delete');
  await page.waitForTimeout(300);
  await reads(page, 'Sd\nNext');
  await input(page, 0).press('Delete');
  await reads(page, 'S\nNext');
});

test('a composition over a chosen word leaves what a colleague typed behind it', async ({ page }) => {
  await open(page);
  const target = await choose(page, 0);
  await typed(page, 1, 0, 3);
  await reads(page, 'SeeXYd\nNext');
  await target.focus();
  const stage = (value: string, start = false) => target.evaluate((element, { value, start }) => {
    const textarea = element as HTMLTextAreaElement;
    if (start) textarea.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '' }));
    textarea.value = value;
    textarea.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: value }));
    textarea.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertCompositionText', data: value, isComposing: true }));
    textarea.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: value, isComposing: true }));
  }, { value, start });
  await stage('か', true);
  await expect.poll(() => text(page, 1)).toBe('SかXYd\nNext');
  await input(page, 1).evaluate((element) => element.dispatchEvent(new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data: 'Z' })));
  await expect.poll(() => text(page, 1)).toBe('SかXYZd\nNext');
  await stage('かな');
  await target.evaluate((element) => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '仮名' })));
  await reads(page, 'S仮名XYZd\nNext');
});
