import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, test, type Page, type TestInfo } from 'playwright/test';
import type { DocxEngineWorkerRequest, DocxEngineWorkerResponse } from '../../packages/docx/src/yrs/residentEngineWorkerProtocol';

interface LostWorker { worker?: Worker; incarnation: number; open: number; checkpoints: number }
declare global {
  interface Window { __lostWorker: LostWorker }
}

const input = (page: Page) => page.locator('.paged-editor__input');
const mirror = (page: Page) => page.locator('.canvas-page-mirror').first();

const MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function sampleDocx() {
  const zip = new JSZip();
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImage" Type="${RELATIONSHIPS}/image" Target="media/p.png"/></Relationships>`);
  zip.file('word/media/p.png', Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64'));
  const picture = '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1143000" cy="571500"/><wp:docPr id="1" name="Cat"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1143000" cy="571500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  zip.file('word/document.xml', `<w:document xmlns:w="${MAIN}" xmlns:r="${RELATIONSHIPS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ` +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>' +
    `<w:p>${run('About cats')}</w:p><w:p>${run('Kept ')}<w:ins w:id="5" w:author="Lena" w:date="2026-01-01T00:00:00Z">${run('added')}</w:ins></w:p>` +
    `<w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Done"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent>${run('☐')}</w:sdtContent></w:sdt>${run('Item')}</w:p>` +
    `<w:p>${run('Picture ')}${picture}</w:p><w:p>${run('Last line')}</w:p>` +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page) {
  await page.addInitScript(() => {
    const probe: LostWorker = { incarnation: 0, open: 0, checkpoints: 0 };
    window.__lostWorker = probe;
    window.Worker = class extends Worker {
      override postMessage(message: DocxEngineWorkerRequest, options?: Transferable[] | StructuredSerializeOptions) {
        if (message.type === 'edit') probe.open += 1;
        if (message.type === 'checkpoint') probe.checkpoints += 1;
        super.postMessage(message, Array.isArray(options) ? { transfer: options } : options);
      }
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        this.addEventListener('message', ({ data }: MessageEvent<DocxEngineWorkerResponse>) => {
          if (!data.ok) return;
          if (data.commandInitial) Object.assign(probe, { worker: this, incarnation: data.commandInitial.incarnation });
          if (data.commandAck?.outcomes.length) probe.open -= 1;
        });
      }
    };
  });
  await page.goto('/?format=docx&peerless=1');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'lost-worker.docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await sampleDocx() });
  await expect(mirror(page)).toContainText('Last line');
  await input(page).press('ControlOrMeta+End');
}

/** Waits until every command is answered, so the next one names what the worker made. */
const settled = (page: Page) => expect.poll(() => page.evaluate(() => window.__lostWorker.open)).toBe(0);

async function type(page: Page, text: string) {
  await page.keyboard.type(text);
  await settled(page);
}

async function press(page: Page, keys: string) {
  await input(page).press(keys);
  await settled(page);
}

/** `meanwhile` happens while the next worker starts. */
async function loseWorker(page: Page, meanwhile = async () => {}) {
  const incarnation = await page.evaluate(() => {
    const { worker, incarnation } = window.__lostWorker;
    window.__lostWorker.open = 0;
    worker!.dispatchEvent(new ErrorEvent('error', { message: 'Browser worker failure', error: new Error('Browser worker failure') }));
    worker!.terminate();
    return incarnation;
  });
  await meanwhile();
  await page.waitForFunction(before => window.__lostWorker.incarnation === before + 1, incarnation);
}

/** Every part of the saved document, without the names a save draws anew. */
async function saved(page: Page, info: TestInfo): Promise<Record<string, string>> {
  const downloading = page.waitForEvent('download');
  await page.getByRole('button', { name: 'Save', exact: true }).first().click();
  const file = info.outputPath('saved.docx');
  await (await downloading).saveAs(file);
  const zip = await JSZip.loadAsync(await readFile(file));
  const parts = Object.values(zip.files).filter(part => /^word\/(document|comments\w*|header.*|footer.*)\.xml$/.test(part.name));
  const read = await Promise.all(parts.map(async part => [part.name.replace(/rIdPart\w+/, 'part'), (await part.async('string'))
    .replace(/ (?:w14|w15|w16cid|w16cex):(?:paraId|textId|paraIdParent|durableId)="[^"]*"/g, '').replace(/ r:id="[^"]*"/g, '')] as const));
  return Object.fromEntries(read.sort(([left], [right]) => left.localeCompare(right)));
}

async function selectWord(page: Page) {
  await press(page, 'ControlOrMeta+Home');
  await press(page, 'ControlOrMeta+Shift+ArrowRight');
}

/** Each gesture as a person makes it, with what the saved document must hold of it. */
const STEPS: Record<string, readonly [RegExp, (page: Page, info: TestInfo) => Promise<void>]> = {
  'a word in bold': [/<w:b\/>/, async page => {
    await type(page, ' and strong');
    await press(page, 'ControlOrMeta+Shift+ArrowLeft');
    await press(page, 'ControlOrMeta+b');
    await press(page, 'ControlOrMeta+End');
  }],
  'a new line, with a pause while typing in it': [/Fresh line/, async page => {
    await press(page, 'Enter');
    await type(page, 'Fresh');
    await type(page, ' line');
  }],
  'a word replaced by typing over it': [/right/, async page => {
    await type(page, ' and wrong');
    await press(page, 'ControlOrMeta+Shift+ArrowLeft');
    await type(page, 'right');
  }],
  'a word coloured by the toolbar after a pause, and taken back': [/Last line before/, async page => {
    await page.waitForTimeout(700);
    await press(page, 'ControlOrMeta+Shift+ArrowLeft');
    await page.getByTestId('formatting-bar').getByRole('button', { name: 'Bold', exact: true }).click();
    await press(page, 'ControlOrMeta+z');
  }],
  'a save behind a new line, then letters cut out': [/Total /, async (page, info) => {
    await press(page, 'Enter');
    await saved(page, info);
    await input(page).focus();
    await type(page, 'Total 1500');
    for (let letter = 0; letter < 4; letter += 1) await press(page, 'Shift+ArrowLeft');
    await press(page, 'ControlOrMeta+x');
  }],
  'an undo': [/Last line after/, async page => {
    await type(page, ' and more');
    // What is typed with a pause in between is taken back in two steps.
    while ((await mirror(page).textContent())?.includes('line before')) await press(page, 'ControlOrMeta+z');
  }],
  'a link': [/<w:hyperlink/, async page => {
    await selectWord(page);
    await input(page).press('ControlOrMeta+k');
    const dialog = page.getByRole('dialog', { name: 'Insert Hyperlink', exact: true });
    await dialog.getByLabel('URL', { exact: true }).fill('https://example.com/cats');
    await dialog.getByRole('button', { name: 'Insert', exact: true }).click();
    await expect(dialog).toHaveCount(0);
  }],
  'a comment': [/Why cats/, async page => {
    await selectWord(page);
    await page.getByRole('button', { name: 'Add comment' }).click();
    const composer = page.getByPlaceholder('Add a comment...');
    await composer.fill('Why cats');
    await composer.press('Enter');
    await expect(page.locator('.docx-comment-card', { hasText: 'Why cats' })).toBeVisible();
  }],
  'a change accepted': [/^(?![^]*<w:ins )/, async page => {
    const card = page.locator('.docx-tracked-change-card').filter({ hasText: 'Lena' });
    await card.getByRole('button', { name: 'Accept change' }).click();
    await expect(card).toHaveCount(0);
  }],
  'a margin moved on the ruler': [/<w:pgMar (?![^>]*w:top="1440")/, async page => {
    const marker = page.getByRole('slider', { name: 'Top margin: Page 1', exact: true });
    const box = (await marker.boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2 + 48, { steps: 4 });
    await page.mouse.up();
    await expect(marker).not.toHaveAttribute('aria-valuetext', 'Top margin: 1.00"');
  }],
  'a check box': [/☒|<w14:checked w14:val="1"\/>/, async page => {
    const box = page.locator('[data-worker-control]').getByRole('checkbox', { name: 'Done', exact: true });
    await box.click();
    await expect(box).toBeChecked();
  }],
  'a header typed in': [/New header/, async page => {
    const paper = (await page.locator('.paged-editor__page').first().boundingBox())!;
    await page.mouse.dblclick(paper.x + 200, paper.y + 30);
    const chrome = page.locator('.hf-inline-editor');
    await expect(chrome).toContainText('Header');
    await type(page, 'New header');
    await chrome.getByRole('button', { name: /Options/ }).click();
    await chrome.getByRole('button', { name: 'Close header editing' }).click();
    await expect(chrome).toHaveCount(0);
  }],
  'a picture resized': [/<wp:extent (?!cx="1143000")/, async page => {
    await page.locator('.canvas-page-mirror .layout-run-image').first().click();
    const corner = page.locator('.canvas-image-selection-overlay [data-handle="se"]');
    await expect(corner).toBeVisible();
    const box = (await corner.boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + 60, box.y + box.height / 2 + 30, { steps: 5 });
    await page.mouse.up();
    await expect(page.locator('.paged-editor__picture-resize-preview')).toHaveCount(0);
  }],
  'find and replace': [/About dogs/, async page => {
    await input(page).press('ControlOrMeta+h');
    const dialog = page.getByTestId('find-replace-dialog');
    await dialog.getByRole('textbox', { name: 'Find text', exact: true }).fill('cats');
    await dialog.getByRole('textbox', { name: 'Replace text', exact: true }).fill('dogs');
    await expect(dialog.locator('.docx-find-replace-dialog-status')).toContainText('1');
    // A search that is still on its way keeps the button from replacing, so it may take another press.
    await expect(async () => {
      if (!(await mirror(page).textContent())?.includes('About dogs')) await dialog.getByRole('button', { name: 'Replace All', exact: true }).click();
      await expect(mirror(page)).toContainText('About dogs', { timeout: 3_000 });
    }).toPass();
    await dialog.getByRole('button', { name: 'Close dialog', exact: true }).click();
  }],
};

for (const [name, [held, step]] of Object.entries(STEPS)) {
  test(`a lost worker costs nothing after ${name}`, async ({ page }, info) => {
    await open(page);
    await type(page, ' before');
    await step(page, info);
    await settled(page);
    await press(page, 'ControlOrMeta+End');
    await type(page, ' after');
    const shown = await mirror(page).textContent();
    const before = await saved(page, info);
    expect(Object.values(before).join('\n')).toMatch(held);
    await loseWorker(page);
    await expect(mirror(page)).toHaveText(shown!);
    await expect(page.getByText(/could not (be )?restored?|Couldn't open this document|could not be applied/)).toHaveCount(0);
    expect(await saved(page, info)).toEqual(before);
    await input(page).focus();
    await type(page, '!');
    await expect(mirror(page)).toContainText('after!');
    await press(page, 'ControlOrMeta+z');
    await expect(mirror(page)).toHaveText(shown!);
  });
}

for (const marked of [false, true]) {
  test(`what is typed while the worker restarts goes nowhere else when something was left out${marked ? ', not over a marked word' : ''}`, async ({ page }, info) => {
    await open(page);
    // One step of typing goes on across a checkpoint, so taking it back cannot be played again.
    const checkpoints = () => page.evaluate(() => window.__lostWorker.checkpoints);
    while (await checkpoints() === 0) await page.keyboard.type('z'.repeat(8), { delay: 2 });
    await page.keyboard.type('zzz');
    if (marked) {
      await input(page).press('ControlOrMeta+Home');
      await input(page).press('ControlOrMeta+Shift+ArrowRight');
    }
    // What is typed with a pause in between is taken back in more than one step.
    do await press(page, 'ControlOrMeta+z'); while ((await mirror(page).textContent())?.includes('z'));
    await press(page, 'ControlOrMeta+Home');
    await press(page, 'End');
    await type(page, ' bbb');
    await loseWorker(page, () => page.keyboard.type('ccc'));
    await expect(page.getByRole('textbox', { name: 'Recoverable document text' })).toHaveValue(' bbbccc');
    await expect(page.getByText('A few of your last changes could not be restored.')).toBeVisible();
    await expect(mirror(page)).toContainText('About cats');
    await settled(page);
    const document = (await saved(page, info))['word/document.xml']!;
    expect([document.includes('About cats'), document.includes('ccc'), document.includes('bbb')]).toEqual([true, false, false]);
    await input(page).focus();
    await press(page, 'ControlOrMeta+Home');
    await type(page, 'Now ');
    await expect(mirror(page)).toContainText('Now About cats');
  });
}
