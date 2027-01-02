import { expect, test, type Locator, type Page } from 'playwright/test';
import JSZip from 'jszip';
import { pinnedEvaluate } from '../pinned-evaluate';

interface Comment { id: number; author: string; done?: boolean; parentId?: number }
interface WorkerCommentsProbe {
  editor: {
    whenLayoutComplete(options: { timeoutMs: number }): Promise<number>;
    getComments(): Comment[];
    scrollToComment(id: number): Promise<boolean>;
    scrollToChange(id: number): Promise<boolean>;
    insertCommentReply(id: number, text: string, author: string): Promise<number | null>;
    resolveComment(id: number): void;
    readReview(): Promise<{ comments: { id: number; parentId: number | null; text: string }[] }>;
  } | null;
  errors: string[];
  load(bytes: number[]): void;
  setComments(comments: unknown[] | undefined): void;
  pageInView(index: number): boolean;
  scrollToTop(): void;
  saved(second?: boolean): Promise<number[]>;
  second: WorkerCommentsProbe['editor'];
}
declare global { interface Window { __workerComments: WorkerCommentsProbe } }

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

async function reviewDocx(spanning = false, reply = false) {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>');
  zip.file('word/document.xml', `<w:document ${W}><w:body>` +
    '<w:p w14:paraId="00000001"><w:r><w:t>Intro</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>Middle</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>' +
    '<w:p w14:paraId="00000003"><w:commentRangeStart w:id="3"/><w:r><w:t>Commented text</w:t></w:r><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>' +
    '<w:p w14:paraId="00000004"><w:r><w:t>Before </w:t></w:r><w:ins w:id="9" w:author="A" w:date="2026-10-01T00:00:00Z"><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>' +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>');
  if (spanning) zip.file('word/document.xml', `<w:document ${W}><w:body>` + Array.from({ length: 7 }, (_, index) =>
    `<w:p w14:paraId="${String(index + 1).padStart(8, '0')}">` + (index === 3 ? '<w:commentRangeStart w:id="3"/>' : '') +
    `<w:r><w:t>Page ${index + 1}</w:t></w:r>` + (index === 6 ? '<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>' : '<w:r><w:br w:type="page"/></w:r>') + '</w:p>'
  ).join('') + '<w:sectPr/></w:body></w:document>');
  if (reply) {
    zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('</Types>', '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.ms-word.commentsExtended+xml"/></Types>'));
    zip.file('word/_rels/document.xml.rels', (await zip.file('word/_rels/document.xml.rels')!.async('string')).replace('</Relationships>', '<Relationship Id="rIdExtended" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>'));
    zip.file('word/commentsExtended.xml', '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="0000000B" w15:paraIdParent="0000000A"/></w15:commentsEx>');
  }
  zip.file('word/comments.xml', `<w:comments ${W}><w:comment w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z" w:initials="A">` +
    '<w:p w14:paraId="0000000A"><w:r><w:t>Parent note</w:t></w:r></w:p></w:comment>' +
    (reply ? '<w:comment w:id="4" w:author="B"><w:p w14:paraId="0000000B"><w:r><w:t>Imported reply</w:t></w:r></w:p></w:comment>' : '') + '</w:comments>');
  return [...await zip.generateAsync({ type: 'uint8array' })];
}

async function open(page: Page, spanning = false, reply = false, hosted?: unknown[]) {
  await page.goto('/docx-worker-comments.html');
  if (hosted) await pinnedEvaluate(page, (comments) => window.__workerComments.setComments(comments), hosted);
  await pinnedEvaluate(page, (bytes) => window.__workerComments.load(bytes), await reviewDocx(spanning, reply));
  await expect.poll(() => page.evaluate(() => !!window.__workerComments.editor), { timeout: 60_000 }).toBe(true);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.whenLayoutComplete({ timeoutMs: 60_000 }))).toBe(spanning ? 7 : 3);
}

const thirdPageInView = (page: Page) => page.evaluate(() => window.__workerComments.pageInView(2));
const comments = (page: Page) => page.evaluate(() => window.__workerComments.editor!.getComments());

test('worker editor ref navigates to, replies to and resolves comments, and saves them', async ({ page }) => {
  test.setTimeout(180_000);
  await open(page);
  expect((await comments(page)).map(({ id, done }) => ({ id, done: done ?? false }))).toEqual([{ id: 3, done: false }]);
  expect(await thirdPageInView(page)).toBe(false);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToComment(3))).toBe(true);
  await expect.poll(() => thirdPageInView(page)).toBe(true);
  await page.evaluate(() => window.__workerComments.scrollToTop());
  await expect.poll(() => thirdPageInView(page)).toBe(false);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToChange(9))).toBe(true);
  await expect.poll(() => thirdPageInView(page)).toBe(true);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToComment(999))).toBe(false);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToChange(999))).toBe(false);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.insertCommentReply(999, 'Lost', 'Tester'))).toBeNull();
  const reply = await pinnedEvaluate(page, () => window.__workerComments.editor!.insertCommentReply(3, 'Reply text', 'Tester'));
  expect(typeof reply).toBe('number');
  expect((await comments(page)).find(comment => comment.id === reply)).toMatchObject({ parentId: 3, author: 'Tester' });
  await page.evaluate(() => window.__workerComments.editor!.resolveComment(3));
  await expect.poll(async () => (await comments(page)).find(comment => comment.id === 3)?.done).toBe(true);
  const zip = await JSZip.loadAsync(Uint8Array.from(await pinnedEvaluate(page, () => window.__workerComments.saved())));
  expect(await zip.file('word/comments.xml')!.async('string')).toContain('Reply text');
  const extended = await zip.file('word/commentsExtended.xml')?.async('string');
  expect(extended).toMatch(/w15:paraIdParent="[0-9A-F]{8}"/);
  expect(extended).toMatch(/w15:done="1"/);
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});


async function replyOn(page: Page, change: number, text: string) {
  const card = page.locator(`.docx-tracked-change-card[data-revision-id="${change}"]`);
  const input = card.locator('.docx-review-input');
  await expect(card).toBeVisible();
  await expect(async () => {
    if (!await input.isVisible()) await card.click();
    await expect(input).toBeVisible({ timeout: 1000 });
  }).toPass();
  await input.click();
  await input.fill(text);
  await input.press('Enter');
}

test('a reply typed on a tracked text change is kept as a comment through undo, redo, save and reopen', async ({ page }) => {
  test.setTimeout(180_000);
  await open(page);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToChange(9))).toBe(true);
  await replyOn(page, 9, 'Why this word?');
  const reply = page.locator('.docx-comment-card').filter({ hasText: 'Why this word?' });
  await expect(reply).toBeVisible();
  const review = await pinnedEvaluate(page, () => window.__workerComments.editor!.readReview());
  expect(review.comments.filter(comment => comment.text === 'Why this word?')).toMatchObject([{ parentId: null }]);
  const input = page.locator('.paged-editor__input').first();
  await input.focus();
  await input.press('ControlOrMeta+z');
  await expect(reply).toHaveCount(0);
  await input.press('ControlOrMeta+Shift+z');
  await expect(reply).toBeVisible();
  const bytes = await pinnedEvaluate(page, () => window.__workerComments.saved());
  const zip = await JSZip.loadAsync(Uint8Array.from(bytes));
  const id = (await zip.file('word/comments.xml')!.async('string')).match(/<w:comment [^>]*w:id="(\d+)"(?:(?!<\/w:comment>)[\s\S])*Why this word\?/)?.[1];
  expect(await zip.file('word/document.xml')!.async('string')).toMatch(new RegExp(`<w:commentRangeStart w:id="${id}"/><w:ins (?:(?!</w:ins>).)*inserted(?:(?!</w:ins>).)*</w:ins><w:commentRangeEnd w:id="${id}"/>`));
  await pinnedEvaluate(page, bytes => { window.__workerComments.editor = null; window.__workerComments.load(bytes); }, bytes);
  await expect.poll(() => page.evaluate(() => window.__workerComments.editor?.getComments().length ?? 0), { timeout: 60_000 }).toBe(2);
  await expect(reply).toBeVisible();
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});

/** The words of the first paragraph in the saved file. */
async function savedLine(page: Page, second = false) {
  const zip = await JSZip.loadAsync(Uint8Array.from(await pinnedEvaluate(page, (other) => window.__workerComments.saved(other), second)));
  return (await zip.file('word/document.xml')!.async('string')).split('</w:p>')[0]!.replace(/<[^>]+>/g, '');
}

/** A click as a person does it, who needs longer than two frames to the next key. */
async function clickAsPerson(target: Locator) {
  await target.click();
  await target.page().evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
}

test('a click on a card of one document sends no letter from another one there', async ({ page }) => {
  test.setTimeout(180_000);
  await page.goto('/docx-worker-comments.html?two=1');
  await pinnedEvaluate(page, (bytes) => window.__workerComments.load(bytes), await reviewDocx());
  await expect.poll(() => page.evaluate(() => !!window.__workerComments.editor && !!window.__workerComments.second), { timeout: 60_000 }).toBe(true);
  await pinnedEvaluate(page, () => Promise.all([window.__workerComments.editor!, window.__workerComments.second!].map(editor => editor.whenLayoutComplete({ timeoutMs: 60_000 }))));
  const [first, second] = [0, 1].map(index => page.locator('.docx-editor').nth(index));
  const input = first!.locator('.paged-editor__input').first();
  await input.focus();
  await input.press('ControlOrMeta+Home');
  await page.keyboard.type('One ');
  await clickAsPerson(second!.locator('.docx-tracked-change-card .docx-review-card__name'));
  await page.keyboard.type('two ');
  await input.focus();
  await clickAsPerson(second!.locator('.docx-tracked-change-card .docx-review-accept'));
  await page.keyboard.type('three ');
  await expect(second!.locator('.docx-tracked-change-card')).toHaveCount(0);
  expect([await savedLine(page), await savedLine(page, true)]).toEqual(['One Intro', 'Intro']);
});

test('a change rejected on its card leaves the page where the person reads, and the next letter shows the caret', async ({ page }) => {
  test.setTimeout(180_000);
  await page.setViewportSize({ width: 1280, height: 420 });
  const zip = await JSZip.loadAsync(Uint8Array.from(await reviewDocx()));
  zip.file('word/document.xml', `<w:document ${W}><w:body><w:p w14:paraId="00000001"><w:ins w:id="9" w:author="A" w:date="2026-10-01T00:00:00Z"><w:r><w:t>Inserted. </w:t></w:r></w:ins>` +
    `<w:r><w:t>${'One long line of words. '.repeat(300)}</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`);
  await page.goto('/docx-worker-comments.html');
  await pinnedEvaluate(page, (bytes) => window.__workerComments.load(bytes), [...await zip.generateAsync({ type: 'uint8array' })]);
  await expect.poll(() => page.evaluate(() => !!window.__workerComments.editor), { timeout: 60_000 }).toBe(true);
  await pinnedEvaluate(page, () => window.__workerComments.editor!.whenLayoutComplete({ timeoutMs: 60_000 }));
  const change = page.locator('.docx-tracked-change-card[data-revision-id="9"]');
  const scrolled = () => page.evaluate(() => {
    let sum = 0;
    for (let element = document.querySelector('.paged-editor__page')?.parentElement; element; element = element.parentElement) sum += element.scrollTop;
    return sum;
  });
  const input = page.locator('.paged-editor__input').first();
  await input.focus();
  await input.press('ControlOrMeta+End');
  await expect.poll(scrolled).toBeGreaterThan(0);
  await page.evaluate(() => window.__workerComments.scrollToTop());
  await clickAsPerson(change.locator('.docx-review-reject'));
  await expect(change).toHaveCount(0);
  await page.evaluate(() => new Promise(resolve => setTimeout(resolve, 300)));
  expect(await scrolled()).toBe(0);
  await page.keyboard.type('End');
  await expect.poll(scrolled).toBeGreaterThan(0);
  expect(await savedLine(page)).toMatch(/^One long line .* words\. End$/);
});

test('letters typed after a click on a card reach the text where the caret stands', async ({ page }) => {
  test.setTimeout(180_000);
  await open(page);
  const change = page.locator('.docx-tracked-change-card[data-revision-id="9"]');
  const comment = page.locator('.docx-comment-card[data-comment-id="3"]');
  const firstLine = () => savedLine(page);
  const click = clickAsPerson;
  const input = page.locator('.paged-editor__input').first();
  await input.focus();
  await input.press('ControlOrMeta+Home');
  await page.keyboard.type('One ');
  await click(change.locator('.docx-review-card__name'));
  await page.keyboard.type('two ');
  await click(comment.locator('.docx-review-card__name'));
  await page.keyboard.type('three ');
  await click(comment.locator('.docx-review-card__body'));
  await page.keyboard.type('four ');
  await expect.poll(firstLine).toBe('One two three four Intro');

  await click(change.locator('.docx-review-accept'));
  await expect(change).toHaveCount(0);
  await page.keyboard.press('ControlOrMeta+z');
  await expect(change).toBeVisible();

  const reply = comment.locator('.docx-review-input');
  // A card may open by itself, and a click on an open one closes it.
  await expect(async () => {
    if (!await reply.isVisible()) await click(comment.locator('.docx-review-card__name'));
    await expect(reply).toBeVisible({ timeout: 1000 });
  }).toPass();
  await click(reply);
  await page.keyboard.type('Reply words');
  await expect(reply).toHaveValue('Reply words');
  expect(await firstLine()).toBe('One two three four Intro');

  await click(comment.locator('.docx-review-resolve'));
  await expect(comment).toHaveCount(0);
  await page.keyboard.type('five ');
  await expect.poll(firstLine).toBe('One two three four five Intro');
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});

test('a reply to a replacement is saved over its deleted and its inserted text', async ({ page }) => {
  test.setTimeout(180_000);
  const stamp = 'w:author="A" w:date="2026-10-01T00:00:00Z"';
  const zip = await JSZip.loadAsync(Uint8Array.from(await reviewDocx()));
  const source = await zip.file('word/document.xml')!.async('string');
  const old = 'This long sentence was deleted. '.repeat(5) + 'The end.';
  zip.file('word/document.xml', source.replace(/<w:ins [\s\S]*?<\/w:ins>/, `<w:del w:id="20" ${stamp}><w:r><w:delText>${old}</w:delText></w:r></w:del><w:ins w:id="21" ${stamp}><w:r><w:t>newer</w:t></w:r></w:ins><w:r><w:t> tail</w:t></w:r>`));
  await page.goto('/docx-worker-comments.html');
  await pinnedEvaluate(page, bytes => window.__workerComments.load(bytes), [...await zip.generateAsync({ type: 'uint8array' })]);
  await expect.poll(() => page.evaluate(() => !!window.__workerComments.editor), { timeout: 60_000 }).toBe(true);
  await pinnedEvaluate(page, () => window.__workerComments.editor!.whenLayoutComplete({ timeoutMs: 60_000 }));
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToChange(20))).toBe(true);
  await replyOn(page, 20, 'Why newer?');
  await expect(page.locator('.docx-comment-card').filter({ hasText: 'Why newer?' })).toBeVisible();
  const saved = await savedParts(page);
  const id = saved.comments.match(/<w:comment [^>]*w:id="(\d+)"(?:(?!<\/w:comment>)[\s\S])*Why newer\?/)?.[1];
  const range = saved.document.slice(saved.document.indexOf(`<w:commentRangeStart w:id="${id}"/>`), saved.document.indexOf(`<w:commentRangeEnd w:id="${id}"/>`));
  expect([...range.matchAll(/<w:(?:delText|t)(?: [^>]*)?>([^<]*)</g)].map(match => match[1])).toEqual([old, 'newer']);
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});

test('a reply to a formatting, table row or content control change reports an error and saves nothing', async ({ page }) => {
  test.setTimeout(180_000);
  const stamp = 'w:author="A" w:date="2026-10-01T00:00:00Z"';
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const cell = (id: string, text: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="${id}">${run(text)}</w:p></w:tc>`;
  const zip = await JSZip.loadAsync(Uint8Array.from(await reviewDocx()));
  zip.file('word/document.xml', `<w:document ${W}><w:body>` +
    `<w:p w14:paraId="00000006"><w:sdt><w:sdtPr/><w:sdtContent>${run('A')}<w:ins w:id="14" ${stamp}>${run('x')}</w:ins>${run('C')}</w:sdtContent></w:sdt></w:p>` +
    `<w:p w14:paraId="00000008"><w:sdt><w:sdtPr/><w:sdtContent>${run('A')}<w:del w:id="16" ${stamp}><w:r><w:delText>x</w:delText></w:r></w:del>${run('C')}</w:sdtContent></w:sdt></w:p>` +
    `<w:p w14:paraId="00000009"><w:del w:id="17" ${stamp}><w:r><w:delText>${'left'.repeat(25)}</w:delText></w:r><w:r><w:br/></w:r><w:r><w:delText>right</w:delText></w:r></w:del></w:p>` +
    `<w:p w14:paraId="00000007"><w:r><w:rPr><w:b/><w:rPrChange w:id="15" ${stamp}><w:rPr/></w:rPrChange></w:rPr><w:t>Bold</w:t></w:r></w:p>` +
    `<w:p w14:paraId="00000001"><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="11" ${stamp}><w:pPr/></w:pPrChange></w:pPr>${run('Centered')}</w:p>` +
    `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell('00000002', 'Kept')}</w:tr><w:tr><w:trPr><w:ins w:id="12" ${stamp}/></w:trPr>${cell('00000003', 'Row')}</w:tr></w:tbl>` +
    `<w:p w14:paraId="00000004"><w:commentRangeStart w:id="3"/>${run('After')}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p><w:sectPr/></w:body></w:document>`);
  await page.goto('/docx-worker-comments.html');
  await pinnedEvaluate(page, bytes => window.__workerComments.load(bytes), [...await zip.generateAsync({ type: 'uint8array' })]);
  await expect.poll(() => page.evaluate(() => !!window.__workerComments.editor), { timeout: 60_000 }).toBe(true);
  await pinnedEvaluate(page, () => window.__workerComments.editor!.whenLayoutComplete({ timeoutMs: 60_000 }));
  for (const [index, change] of [14, 16, 17, 15, 11, 12].entries()) {
    await replyOn(page, change, 'Refused reply');
    await expect.poll(() => page.evaluate(() => window.__workerComments.errors)).toEqual(
      Array(index + 1).fill('Replies are supported only on tracked text changes in the document body.'));
  }
  expect((await comments(page)).map(comment => comment.id)).toEqual([3]);
  expect((await savedParts(page)).comments).not.toContain('Refused reply');
});

test('worker review navigation reveals the start of a range across unbuilt pages', async ({ page }) => {
  test.setTimeout(180_000);
  await open(page, true);
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToComment(3))).toBe(true);
  await expect.poll(() => page.evaluate(() => window.__workerComments.pageInView(3))).toBe(true);
  expect(await page.evaluate(() => window.__workerComments.pageInView(6))).toBe(false);
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});

test('worker editor navigates and replies to an imported reply and immediately saves its resolution', async ({ page }) => {
  test.setTimeout(180_000);
  await open(page, false, true);
  expect((await comments(page)).find(comment => comment.id === 4)).toMatchObject({ parentId: 3 });
  expect(await pinnedEvaluate(page, () => window.__workerComments.editor!.scrollToComment(4))).toBe(true);
  await expect.poll(() => thirdPageInView(page)).toBe(true);
  const reply = await pinnedEvaluate(page, () => window.__workerComments.editor!.insertCommentReply(4, 'Nested reply', 'Tester'));
  expect(typeof reply).toBe('number');
  expect((await comments(page)).find(comment => comment.id === reply)).toMatchObject({ parentId: 4 });
  const bytes = await pinnedEvaluate(page, () => {
    window.__workerComments.editor!.resolveComment(4);
    return window.__workerComments.saved();
  });
  const zip = await JSZip.loadAsync(Uint8Array.from(bytes));
  expect(await zip.file('word/comments.xml')!.async('string')).toContain('Nested reply');
  expect(await zip.file('word/commentsExtended.xml')!.async('string')).toMatch(/w15:paraId="0000000B"[^>]*w15:done="1"/);
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});

const note = (id: number, text: string) => ({ id, author: 'Host', date: '2026-02-01T00:00:00Z',
  content: [{ type: 'paragraph', formatting: {}, content: [{ type: 'run', formatting: {}, content: [{ type: 'text', text }] }] }] });

async function savedParts(page: Page) {
  const zip = await JSZip.loadAsync(Uint8Array.from(await pinnedEvaluate(page, () => window.__workerComments.saved())));
  return { comments: await zip.file('word/comments.xml')!.async('string'), document: await zip.file('word/document.xml')!.async('string') };
}

test('host comments given only through the controlled prop show in the sidebar, follow prop updates and survive save', async ({ page }) => {
  test.setTimeout(180_000);
  await open(page, false, false, [note(3, 'Host note'), note(8, 'Host only')]);
  const cards = page.locator('.docx-comment-card');
  await expect(cards.filter({ hasText: 'Host note' })).toBeVisible();
  await expect(cards.filter({ hasText: 'Host only' })).toBeVisible();
  await expect(cards.filter({ hasText: 'Parent note' })).toHaveCount(0);
  let saved = await savedParts(page);
  expect(saved.comments).toContain('Host note');
  expect(saved.comments).toContain('Host only');
  expect(saved.comments).not.toContain('Parent note');
  const anchored = saved.comments.match(/<w:comment [^>]*w:id="(\d+)"(?:(?!<\/w:comment>)[\s\S])*Host note/)?.[1];
  expect(anchored).toBeDefined();
  expect(saved.document).toContain(`<w:commentRangeStart w:id="${anchored}"`);
  await pinnedEvaluate(page, (comments) => window.__workerComments.setComments(comments), [note(3, 'Edited note')]);
  await expect(cards.filter({ hasText: 'Edited note' })).toBeVisible();
  await expect(cards.filter({ hasText: 'Host only' })).toHaveCount(0);
  saved = await savedParts(page);
  expect(saved.comments).toContain('Edited note');
  expect(saved.comments).not.toContain('Host only');
  expect(await page.evaluate(() => window.__workerComments.errors)).toEqual([]);
});
