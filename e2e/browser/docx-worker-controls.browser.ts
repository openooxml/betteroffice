import { expect, test, type Page, type TestInfo } from 'playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';

async function open(page: Page, content?: string) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>');
  const checkbox = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Flag"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>';
  const dropdown = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Choose option"/><w:dropDownList><w:listItem w:displayText="First" w:value="one"/><w:listItem w:displayText="Second" w:value="two"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:t>First</w:t></w:r></w:sdtContent></w:sdt>';
  const date = '<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Choose date"/><w:date w:fullDate="2026-10-12T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/></w:date></w:sdtPr><w:sdtContent><w:r><w:t>2026-10-12</w:t></w:r></w:sdtContent></w:sdt>';
  const repeat = '<w:sdt><w:sdtPr><w:id w:val="8"/><w15:repeatingSection/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="9"/><w:alias w:val="Line"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Item text</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt>';
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace('xmlns:w14=', 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w14=').replace('<w:r><w:t>Seed</w:t></w:r>', content ?? checkbox + '<w:r><w:t>gap</w:t></w:r>' + checkbox + dropdown + date).replace('<w:sectPr>', repeat + '<w:sectPr>'));
  await page.goto('/?format=docx&peerless=1');
  await page.locator('input[type=file]').last().setInputFiles({ name: 'worker-properties.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: await zip.generateAsync({ type: 'nodebuffer' }) });
  await expect(page.locator('canvas[data-page-index]').first()).toBeVisible({ timeout: 60000 });
  const input = page.locator('.paged-editor__input');
  await input.focus();
  await input.press('ControlOrMeta+Home');
  return input;
}

async function savedXml(page: Page, info: TestInfo, part = 'word/document.xml', save = () => page.getByRole('button', { name: 'Save', exact: true }).first().click()) {
  const downloading = page.waitForEvent('download');
  await save();
  const file = info.outputPath('properties.docx');
  await (await downloading).saveAs(file);
  const zip = await JSZip.loadAsync(await readFile(file));
  return zip.file(part)!.async('string');
}

test('worker widgets distinguish duplicate IDs and save checkbox dropdown and date values', async ({ page }, info) => {
  await open(page);
  const widgets = page.locator('[data-worker-control]');
  const flags = widgets.getByRole('checkbox', { name: 'Flag', exact: true });
  await expect(flags).toHaveCount(2);
  await flags.nth(1).click();
  await expect(flags.nth(0)).not.toBeChecked();
  await expect(flags.nth(1)).toBeChecked();
  await widgets.getByRole('combobox', { name: 'Choose option', exact: true }).selectOption('two');
  await widgets.getByLabel('Choose date', { exact: true }).fill('2026-11-03');
  const xml = await savedXml(page, info);
  const checks = [...xml.matchAll(/w14:checked w14:val="(\d)"/g)].map(match => match[1]);
  expect(checks).toEqual(['0', '1']);
  expect(xml).toContain('Second');
  expect(xml).toContain('2026-11-03');
});

test('worker repeating controls refresh physical handles after cloning and removal', async ({ page }, info) => {
  await open(page);
  const add = page.getByRole('button', { name: 'Add item', exact: true });
  const remove = page.getByRole('button', { name: 'Remove item', exact: true });
  await expect(add).toHaveCount(1);
  await add.click();
  await expect(add).toHaveCount(2);
  await remove.nth(1).click();
  await expect(add).toHaveCount(1);
  const xml = await savedXml(page, info);
  expect([...xml.matchAll(/<w15:repeatingSectionItem/g)]).toHaveLength(1);
});

test('the text of a control in a line is typed in a field over it', async ({ page }, info) => {
  const title = (name: string, text: string, settings = '<w:text/>') =>
    `<w:sdt><w:sdtPr><w:alias w:val="${name}"/>${settings}</w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
  await open(page, `${title('Title', 'Cover title')}<w:r><w:t xml:space="preserve"> and words </w:t></w:r>${title('Lines', 'First', '<w:text w:multiLine="1"/>')}<w:r><w:t xml:space="preserve"> and </w:t></w:r>${title('Fixed', 'Closed', '<w:lock w:val="contentLocked"/><w:text/>')}`);
  const place = (name: string) => page.locator('button[data-worker-control-open]').and(page.getByLabel(name, { exact: true })).first().boundingBox();
  const click = async (name: string) => {
    const box = (await place(name))!;
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  };
  const field = (name: string) => page.getByRole('textbox', { name, exact: true });

  await click('Title');
  await expect(field('Title')).toBeFocused();
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.type('Another');
  await page.keyboard.press('Escape');
  await expect(field('Title')).toHaveCount(0);
  await click('Title');
  await expect(field('Title')).toHaveValue('Cover title');
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.type('New title');
  await page.keyboard.press('Enter');
  await expect(field('Title')).toHaveCount(0);

  await click('Lines');
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Second');
  await page.keyboard.press('Tab');
  await expect(field('Lines')).toHaveCount(0);
  for (const beside of ['Fixed', 'the words ahead of it']) {
    const closed = (await place('Fixed'))!;
    await page.mouse.click(beside === 'Fixed' ? closed.x + closed.width / 2 : closed.x - 8, closed.y + closed.height / 2);
    await page.keyboard.press('ArrowRight');
    await expect(page.locator('[data-worker-control-text]')).toHaveCount(0);
  }

  await click('Title');
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.press('Delete');
  await page.keyboard.press('Enter');
  await expect(field('Title')).toHaveCount(0);
  await expect.poll(async () => (await place('Title'))?.width).toBeLessThan(20);
  const emptied = (await place('Title'))!;
  await page.mouse.click(emptied.x + emptied.width + 4, emptied.y + emptied.height / 2);
  await page.keyboard.press('ArrowRight');
  await expect(page.locator('[data-worker-control-text]')).toHaveCount(0);
  await click('Title');
  await expect(field('Title')).toHaveValue('');
  await page.keyboard.type('New title');
  await click('Lines');
  await expect(field('Lines')).toHaveValue('First\nSecond');
  await expect(field('Title')).toHaveCount(0);
  await page.keyboard.press('Escape');

  const words = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<|(<w:br\/>)/g)].map(([, text, br]) => (br ? '|' : text)).join('');
  expect(words(await savedXml(page, info))).toContain('New title and words First|Second and Closed');
  await page.locator('.paged-editor__input').focus();
  for (let step = 0; step < 4; step++) await page.keyboard.press('ControlOrMeta+z');
  await expect.poll(async () => words(await savedXml(page, info))).toContain('Cover title and words First and Closed');
});

test('a title and, with one click, its subtitle are typed and both are in the saved file', async ({ page }, info) => {
  const title = (name: string, text: string) => `<w:sdt><w:sdtPr><w:alias w:val="${name}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
  await open(page, `${title('Title', 'Cover title')}<w:r><w:t xml:space="preserve"> of it, </w:t></w:r></w:p><w:p>${title('Subtitle', 'Second')}`);
  const click = async (name: string) => {
    const box = (await page.locator('button[data-worker-control-open]').and(page.getByLabel(name, { exact: true })).first().boundingBox())!;
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  };
  const field = (name: string) => page.getByRole('textbox', { name, exact: true });
  await click('Title');
  await page.keyboard.press('End');
  await page.keyboard.type(' one');
  await click('Subtitle');
  await expect(field('Subtitle')).toBeFocused();
  await page.keyboard.press('End');
  await page.keyboard.type(' two');
  const words = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, text]) => text).join('');
  expect(words(await savedXml(page, info))).toContain('Cover title one of it, Second two');
  await expect(page.locator('[data-worker-control-text]')).toHaveCount(0);
});

test('a save with the keys in the middle of a word leaves the title open, and what it shows then is in the file', async ({ page }, info) => {
  await open(page, '<w:sdt><w:sdtPr><w:alias w:val="Title"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Cover title</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> of it</w:t></w:r>');
  const box = (await page.locator('button[data-worker-control-open]').first().boundingBox())!;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
  await page.keyboard.press('End');
  for (let step = 0; step < 6; step++) await page.keyboard.press('ArrowLeft');
  await page.keyboard.type(' wor');
  await page.keyboard.press('ControlOrMeta+b');
  const words = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, text]) => text).join('');
  const saved = (title: string, xml: string) => {
    expect(words(xml)).toContain(`${title} of it`);
    return words(xml).replace(title, '');
  };
  const first = await savedXml(page, info, 'word/document.xml', async () => {
    await page.keyboard.press('ControlOrMeta+s');
    await page.keyboard.type('xyz');
  });
  const around = saved('Cover wor title', first);
  expect(first).not.toMatch(/<w:b\b/);
  const field = page.getByRole('textbox', { name: 'Title', exact: true });
  await expect(field).toBeFocused();
  await expect(field).toBeEditable();
  await page.keyboard.type('ds of the');
  const shown = await field.inputValue();
  expect(shown).toMatch(/^Cover wor[xyz]*ds of the title$/);
  await page.keyboard.press('Enter');
  await expect(page.locator('[data-worker-control-text]')).toHaveCount(0);
  expect(saved(shown, await savedXml(page, info))).toBe(around);
});

test('a title pressed while the one before it is written opens, and no key goes to the page', async ({ page }, info) => {
  // Where the controls of a new layout stand is asked for a second late.
  await page.addInitScript(() => {
    for (const port of [Worker, MessagePort]) {
      const post = port.prototype.postMessage as (...sent: unknown[]) => void;
      port.prototype.postMessage = function (this: Worker, ...sent: unknown[]) {
        let asks = false;
        try { asks = JSON.stringify(sent[0])?.includes('"contentControlHandles"') ?? false; } catch { /* Not a question. */ }
        if (asks && (window as { slow?: boolean }).slow) setTimeout(() => { post.apply(this, sent); }, 1000);
        else post.apply(this, sent);
      } as typeof port.prototype.postMessage;
    }
  });
  const title = (name: string, text: string) => `<w:sdt><w:sdtPr><w:alias w:val="${name}"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt>`;
  await open(page, `${title('Title', 'Cover title')}<w:r><w:t xml:space="preserve"> of it, </w:t></w:r></w:p><w:p>${title('Subtitle', 'Second')}`);
  const middle = async (name: string) => {
    const box = (await page.locator('button[data-worker-control-open]').and(page.getByLabel(name, { exact: true })).first().boundingBox())!;
    return [box.x + box.width / 2, box.y + box.height / 2] as const;
  };
  const subtitle = await middle('Subtitle');
  await page.mouse.click(...await middle('Title'));
  await page.keyboard.press('End');
  await page.keyboard.type(' one');
  await page.evaluate(() => { (window as { slow?: boolean }).slow = true; });
  await page.mouse.move(...subtitle);
  await page.mouse.down();
  await expect(page.locator('button[data-worker-control-open], [data-worker-control-text]')).toHaveCount(0);
  await page.mouse.up();
  await page.keyboard.type('lost');
  await expect(page.getByRole('textbox', { name: 'Subtitle', exact: true })).toBeFocused();
  await page.keyboard.press('End');
  await page.keyboard.type(' two');
  const words = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, text]) => text).join('');
  expect(words(await savedXml(page, info))).toContain('Cover title one of it, Second two');
});
