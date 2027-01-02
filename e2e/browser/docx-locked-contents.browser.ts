import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const line = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${line('Locked cell')}</w:tc></w:tr></w:tbl>`;
const control = (id: number, lock: string, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const PICTURE = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="1143000" cy="571500"/><wp:docPr id="1" name="Picture 1" descr="picture.png"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1143000" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

/** Opens the document, with a picture in a line of its own in front when asked, and with `more` behind the locked words. */
async function open(page: Page, query: string, picture = false, more = '') {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  const held = control(9, '<w:lock w:val="contentLocked"/>', line('Locked words') + table + control(10, '', line('Field words')));
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${picture ? `<w:p>${PICTURE}<w:r><w:t>Tail</w:t></w:r></w:p>` : ''}${line('First words')}${held}${more}${line('Last words')}<w:sectPr/></w:body></w:document>`);
  if (picture) {
    zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="${REL}/image" Target="media/picture.png"/></Relationships>`);
    zip.file('word/media/picture.png', PNG, { base64: true });
  }
  await page.goto(`/?format=docx${query}`);
  await page.locator('input[type=file]').last().setInputFiles({ name: 'locked.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60_000 });
  const input = page.locator('.paged-editor__input, [data-testid=yrs-input]').first();
  await expect(input).toBeEditable();
  return input;
}

/** The text of every paragraph of the saved file, in order. */
async function saved(page: Page, info: TestInfo): Promise<string[]> {
  const path = info.outputPath('saved.docx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'),
    (node) => node.textContent ?? ''), xml);
}

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) {
  test(`locked words stay as they are and a field between them takes what is typed (${name} editor)`, async ({ page, context }, info) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write']);
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(error.message));
    page.on('console', (message) => { if (message.type() === 'error') errors.push(message.text()); });
    const input = await open(page, query);
    const press = async (key: string, times = 1) => { for (let n = 0; n < times; n++) await input.press(key); };
    const goTo = async (text: string) => {
      const box = (await page.locator('.canvas-page-mirror').getByText(text).first().boundingBox())!;
      await page.mouse.click(box.x + 12, box.y + box.height / 2);
      await press('Home');
      await press('ArrowRight', 2);
    };
    // Every notice stands in the region that a screen reader reads out.
    const notices = page.locator('section[aria-live="polite"] [data-sonner-toast]');
    await page.evaluate(() => navigator.clipboard.writeText('pasted'));
    errors.length = 0;
    for (const text of ['Locked words', 'Locked cell']) {
      await goTo(text);
      await input.pressSequentially('xyz');
      await expect(notices).toHaveText(name === 'default' ? ['This part of the document is locked.'] : []);
      for (const key of ['Backspace', 'Delete', 'Enter', 'ControlOrMeta+v']) await press(key);
      await press('Shift+ArrowRight', 3);
      for (const key of ['ControlOrMeta+b', 'ControlOrMeta+x', 'q']) await press(key);
    }
    await goTo('Field words');
    await input.pressSequentially('new');
    await goTo('First words');
    await input.pressSequentially('new');
    await expect.poll(() => saved(page, info)).toEqual(['Finewrst words', 'Locked words', 'Locked cell', 'Fineweld words', 'Last words']);
    await press('ControlOrMeta+z');
    await expect.poll(() => saved(page, info)).toEqual(['First words', 'Locked words', 'Locked cell', expect.stringContaining('words'), 'Last words']);
    expect(errors).toEqual([]);
  });
}

/** The text of every paragraph of the saved file that holds a bold run, in order. */
async function bold(page: Page, info: TestInfo): Promise<string[]> {
  const path = info.outputPath('bold.docx');
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  await (await downloading).saveAs(path);
  const xml = await (await JSZip.loadAsync(await readFile(path))).file('word/document.xml')!.async('string');
  return page.evaluate((xml) => Array.from(new DOMParser().parseFromString(xml, 'application/xml').getElementsByTagNameNS('*', 'p'))
    .filter((node) => Array.from(node.getElementsByTagNameNS('*', 'b')).some((mark) => mark.getAttributeNS(mark.namespaceURI, 'val') !== '0'))
    .map((node) => node.textContent ?? ''), xml);
}

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) {
  test(`bold over the whole document leaves the locked words as they are and comes off again (${name} editor)`, async ({ page }, info) => {
    const errors: string[] = [];
    page.on('pageerror', (error) => errors.push(error.message));
    const input = await open(page, query);
    const box = (await page.locator('.canvas-page-mirror').getByText('First words').first().boundingBox())!;
    await page.mouse.click(box.x + 12, box.y + box.height / 2);
    const notices = page.locator('section[aria-live="polite"] [data-sonner-toast]');
    for (const wanted of [['First words', 'Field words', 'Last words'], []]) {
      await input.press('ControlOrMeta+a');
      await input.press('ControlOrMeta+b');
      await expect(notices).toHaveText(name === 'default' ? ['This part of the document is locked.'] : []);
      await expect.poll(() => bold(page, info)).toEqual(wanted);
    }
    expect(errors).toEqual([]);
  });
}

test('letters typed at once with a step out of locked words land in the field, and no locked letter stays on the page', async ({ page }, info) => {
  const input = await open(page, '&peerless=1');
  const line = async (text: string) => (await page.locator('.canvas-page-mirror').getByText(text).first().boundingBox())!;
  const click = async (text: string) => { const box = await line(text); await page.mouse.click(box.x + 2, box.y + box.height / 2); };
  await click('First words');
  const box = await line('Locked words');
  const clip = { x: box.x, y: box.y, width: box.width + 80, height: box.height };
  const before = await page.screenshot({ clip });
  for (let round = 0; round < 3; round++) {
    await click('Locked words');
    await Promise.all([...'xyz'].map((key) => page.keyboard.press(key)));
    await click('Locked words');
    const field = await line('Field words');
    await Promise.all([page.keyboard.press('x'), page.mouse.click(field.x + 2, field.y + field.height / 2), page.keyboard.press('n')]);
  }
  await expect.poll(() => saved(page, info)).toEqual(['First words', 'Locked words', 'Locked cell', 'nnnField words', 'Last words']);
  await expect(input).toBeEditable();
  await click('First words');
  await expect.poll(async () => (await page.screenshot({ clip })).equals(before)).toBe(true);
});

/** A worker that takes 50 ms for each command, as with a large document. */
async function slowWorker(page: Page) {
  await page.addInitScript(() => {
    const Native = window.Worker;
    let delivery = Promise.resolve();
    window.Worker = class extends Native {
      postMessage(message: unknown, transfer?: Transferable[] | StructuredSerializeOptions) {
        const post = () => Array.isArray(transfer) ? super.postMessage(message, transfer) : super.postMessage(message, transfer);
        if ((message as { type?: string }).type !== 'edit') return post();
        delivery = delivery.then(() => new Promise<void>((resolve) => setTimeout(resolve, 50))).then(post);
      }
    };
  });
}

test('what is typed in a field right after a command that the lock refuses is there, with a slow worker too', async ({ page, context }, info) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await slowWorker(page);
  const input = await open(page, '&peerless=1');
  const spot = async (text: string) => {
    const box = (await page.locator('.canvas-page-mirror').getByText(text).first().boundingBox())!;
    return [box.x + 2, box.y + box.height / 2] as const;
  };
  const locked = await spot('Locked words'), field = await spot('Field words');
  const button = (name: string) => page.getByRole('button', { name, exact: true }).first();
  const acts: [letter: string, act: () => Promise<void>][] = [
    ['a', () => input.press('ControlOrMeta+b')], ['b', () => input.press('ControlOrMeta+x')], ['c', () => input.press('ControlOrMeta+e')],
    ['d', () => button('Bullet List').click()], ['e', () => input.press('Delete')], ['f', () => input.pressSequentially('xyz')],
    ['g', async () => { for (const key of ['ControlOrMeta+b', 'ControlOrMeta+x', 'q']) await input.press(key); }],
  ];
  let wanted = 'Field words';
  for (const [letter, act] of acts) {
    await page.mouse.click(...locked);
    for (let n = 0; n < 3; n++) await input.press('Shift+ArrowRight');
    await expect(button('Bullet List')).toBeEnabled();
    await act();
    await page.mouse.click(...field);
    await input.press('Home');
    await input.pressSequentially(letter.repeat(3));
    wanted = letter.repeat(3) + wanted;
    await expect.poll(async () => [letter, await saved(page, info)]).toEqual([letter, ['First words', 'Locked words', 'Locked cell', wanted, 'Last words']]);
  }
  await expect(page.locator('section[aria-live="polite"] [data-sonner-toast]')).toHaveText(['This part of the document is locked.']);
});

for (const [before, after, line, pictures] of [
  [['ArrowRight', 'Delete'], [], 'ail', 1], [['ArrowRight'], ['Delete'], 'ail', 1], [[], ['ArrowRight', 'Delete'], 'ail', 1],
  // A Delete by itself is for the picture, which is chosen.
  [['Delete'], [], 'Tail', 0], [[], ['Delete'], 'Tail', 0],
] as const) test(`keys behind a picture dropped on locked words do what they do without the drop (${before.join(', ') || 'none'} before the refusal, ${after.join(', ') || 'none'} after it)`, async ({ page }, info) => {
  type Held = { __held?: Promise<unknown> };
  await page.addInitScript(() => {
    const Native = window.Worker;
    let delivery: Promise<unknown> = Promise.resolve();
    window.Worker = class extends Native {
      postMessage(message: unknown, transfer?: Transferable[] | StructuredSerializeOptions) {
        const post = () => Array.isArray(transfer) ? super.postMessage(message, transfer) : super.postMessage(message, transfer);
        if ((message as { type?: string }).type !== 'edit') return post();
        delivery = delivery.then(() => (window as unknown as Held).__held).then(post);
      }
    };
  });
  const input = await open(page, '&peerless=1', true);
  const mirror = page.locator('.canvas-page-mirror');
  const middle = async (at: ReturnType<typeof mirror.locator>) => { const box = (await at.first().boundingBox())!; return [box.x + box.width / 2, box.y + box.height / 2] as const; };
  await page.mouse.move(...await middle(mirror.locator('.layout-run-image')));
  await page.mouse.down();
  await page.mouse.move(...await middle(mirror.getByText('Locked words')), { steps: 6 });
  await page.waitForTimeout(300);
  await page.evaluate(() => { (window as unknown as Held).__held = new Promise((resolve) => window.addEventListener('answer', resolve, { once: true })); });
  await page.mouse.up();
  for (const key of before) await input.press(key);
  await page.evaluate(() => { window.dispatchEvent(new Event('answer')); });
  await page.waitForTimeout(600);
  for (const key of after) await input.press(key);
  await page.waitForTimeout(600);
  const box = (await mirror.getByText('Last words').first().boundingBox())!;
  await page.mouse.click(box.x + 2, box.y + box.height / 2);
  await input.press('Home');
  await input.pressSequentially('n');
  await expect.poll(() => saved(page, info)).toEqual([line, 'First words', 'Locked words', 'Locked cell', 'Field words', 'nLast words']);
  await expect(mirror.locator('.layout-run-image')).toHaveCount(pictures);
});

for (const [name, query] of [['default', '&peerless=1'], ['in-page', '&peerless=0']] as const) {
  test(`a letter typed after a key that would delete a protected field stands beside it (${name} editor)`, async ({ page }, info) => {
    const field = control(11, '<w:lock w:val="sdtLocked"/>', '<w:r><w:t>kept</w:t></w:r>');
    const input = await open(page, query, false, `<w:p><w:r><w:t>Near </w:t></w:r>${field}<w:r><w:t> end</w:t></w:r></w:p>`);
    const box = (await page.locator('.canvas-page-mirror').getByText('Near').first().boundingBox())!;
    let wanted = ' end';
    for (const [key, letter] of [['Backspace', 'a'], ['ControlOrMeta+Backspace', 'b']] as const) {
      await page.mouse.click(box.x + 4, box.y + box.height / 2);
      await input.press('End');
      for (let n = 0; n < wanted.length; n++) await input.press('ArrowLeft');
      await input.press(key);
      await input.pressSequentially(letter);
      wanted = letter + wanted;
      await expect.poll(async () => [key, (await saved(page, info))[4]]).toEqual([key, `Near kept${wanted}`]);
    }
  });
}
