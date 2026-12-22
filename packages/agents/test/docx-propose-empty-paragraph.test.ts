import { afterEach, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { createYrsSession } from '@betteroffice/docx/yrs';
import { attachDocx, openDocx, type DocxAgentDocument } from '../src';
import { fixture, tableCell, tableFixture } from './fixture';

const opened: DocxAgentDocument[] = [];
async function open(bytes: Uint8Array) {
  const doc = await openDocx(bytes);
  opened.push(doc);
  return doc;
}
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

const documentXml = async (bytes: Uint8Array) => (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

/** A form row: a label cell and an answer cell holding one empty paragraph, as Word writes a blank cell. */
async function form(remark = '<w:p><w:r><w:t>Obsolete remark.</w:t></w:r></w:p>') {
  const zip = await JSZip.loadAsync(await tableFixture([`${tableCell('Supplier name')}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p/></w:tc>`]));
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace('<w:p><w:r><w:t>Obsolete remark.</w:t></w:r></w:p>', remark));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function paragraphs(doc: DocxAgentDocument) {
  const items = doc.list({ limit: 100 }).items;
  return { items, cell: items.find(item => item.table && item.length === 0)!, label: items.find(item => item.text === 'Supplier name')! };
}

async function sample(body: string, header = '<w:p/>') {
  const zip = await JSZip.loadAsync(await fixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', xml.replace(/<w:body>[\s\S]*?<w:sectPr>/, `<w:body>${body}<w:sectPr>`));
  zip.file('word/header1.xml', `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${header}</w:hdr>`);
  return open(await zip.generateAsync({ type: 'uint8array' }));
}

const fill = (doc: DocxAgentDocument, { ref, revision }: { ref: string; revision: number }) =>
  doc.proposeAsync({ author: 'Form filler', edits: [{ paragraph: ref, revision, newText: 'Acme' }] });
const change = 'w:id="11" w:author="Writer" w:date="2026-10-01T00:00:00Z"';
const table = (content: string) => `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;
const control = '<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>';

test('text proposed into an empty table-cell paragraph is accepted as a tracked insertion in that paragraph and changes nothing else', async () => {
  const source = await form();
  const doc = await open(source);
  const { cell } = paragraphs(doc);

  const proposal = doc.propose({ author: 'Form filler', edits: [{ paragraph: cell.ref, revision: cell.revision, newText: 'Acme Pty Ltd' }] });
  expect(proposal.changes).toMatchObject([{ ref: cell.ref, start: 0, oldText: '', newText: 'Acme Pty Ltd' }]);
  await doc.accept(proposal.id, { tracked: true, date: '2026-12-17T00:00:00Z' });

  const before = await documentXml(source);
  const after = await documentXml(await doc.export());
  const insertions = after.match(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/g) ?? [];
  expect(insertions).toHaveLength(1);
  expect(insertions[0]).toContain('w:author="Form filler"');
  expect(insertions[0]).toContain('<w:t>Acme Pty Ltd</w:t>');
  const answer = after.match(/<w:tc>(?:(?!<\/w:tc>)[\s\S])*Acme Pty Ltd[\s\S]*?<\/w:tc>/)![0];
  expect(answer.match(/<w:p\b/g)).toHaveLength(1);
  expect(after.replace(insertions[0]!, '').replace(/<w:p><\/w:p>/g, '<w:p/>')).toBe(before);
});

test('a paragraph that holds text, has changed since it was read, or holds only a page break is refused and nothing is staged', async () => {
  const doc = await open(await form('<w:p><w:r><w:br w:type="page"/></w:r></w:p>'));
  const { items, cell, label } = paragraphs(doc);
  const pageBreak = items.find(item => !item.table && item.length === 0)!;
  const refusal = (paragraph: string, revision: number) =>
    Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [{ paragraph, revision, newText: 'Acme Pty Ltd' }] }));

  await expect(refusal(label.ref, label.revision)).rejects.toMatchObject({ code: 'TEXT_MISMATCH' });
  await expect(refusal(label.ref, label.revision + 1)).rejects.toMatchObject({ code: 'STALE_TARGET' });
  await expect(refusal(cell.ref, cell.revision + 1)).rejects.toMatchObject({ code: 'STALE_TARGET' });
  await expect(refusal(pageBreak.ref, pageBreak.revision)).rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
  expect(doc.listProposals()).toHaveLength(0);
});

test('a content-locked block control is refused and an sdt-locked one is filled', async () => {
  const control = (lock: string) => `<w:sdt><w:sdtPr><w:id w:val="7"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>`;
  const lockedDoc = await open(await form(control('contentLocked')));
  const locked = lockedDoc.list({ limit: 100 }).items.find(item => item.story.includes(':sdt') && item.length === 0)!;
  await expect(Promise.resolve().then(() => lockedDoc.propose({ author: 'Form filler', edits: [{ paragraph: locked.ref, revision: locked.revision, newText: 'Acme Pty Ltd' }] })))
    .rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
  expect(lockedDoc.listProposals()).toHaveLength(0);
  const filledDoc = await open(await form(control('sdtLocked')));
  const filled = filledDoc.list({ limit: 100 }).items.find(item => item.story.includes(':sdt') && item.length === 0)!;
  const proposal = filledDoc.propose({ author: 'Form filler', edits: [{ paragraph: filled.ref, revision: filled.revision, newText: 'Acme Pty Ltd' }] });
  expect(proposal.changes).toMatchObject([{ ref: filled.ref, oldText: '', newText: 'Acme Pty Ltd' }]);
});

test('an empty paragraph spanned by a field is refused', async () => {
  const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Entry 1</w:t></w:r></w:p><w:p/><w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
  const doc = await open(await form(field));
  const spanned = doc.list({ limit: 100 }).items.find(item => item.story === 'body' && item.length === 0)!;
  await expect(Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [{ paragraph: spanned.ref, revision: spanned.revision, newText: 'Acme Pty Ltd' }] })))
    .rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
});

test('a page break inside a tracked insertion still counts as content', async () => {
  const doc = await open(await form('<w:p><w:ins w:id="11" w:author="Writer" w:date="2026-10-01T00:00:00Z"><w:r><w:br w:type="page"/></w:r></w:ins></w:p>'));
  const target = doc.list({ limit: 100 }).items.find(item => item.story === 'body' && item.length === 0)!;
  await expect(Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [{ paragraph: target.ref, revision: target.revision, newText: 'Acme Pty Ltd' }] })))
    .rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
});

test('a paragraph cleared by an accepted untracked edit can then be filled', async () => {
  const doc = await open(await form());
  const { label } = paragraphs(doc);
  const [hit] = doc.grep({ query: 'Supplier name' }).matches;
  await doc.accept(doc.propose({ author: 'Form filler', edits: [{ ...hit!, newText: '' }] }).id);
  const cleared = doc.list({ limit: 100 }).items.find(item => item.ref === label.ref)!;
  expect(cleared.length).toBe(0);
  const proposal = doc.propose({ author: 'Form filler', edits: [{ paragraph: cleared.ref, revision: cleared.revision, newText: 'Vendor name' }] });
  expect(proposal.changes).toMatchObject([{ ref: cleared.ref, oldText: '', newText: 'Vendor name' }]);
});

test('a paragraph holding only a field is refused as unsupported', async () => {
  const doc = await open(await form('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'));
  const target = doc.list({ limit: 100 }).items.find(item => item.story === 'body' && item.length === 1)!;
  await expect(Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [{ paragraph: target.ref, revision: target.revision, newText: 'Acme Pty Ltd' }] })))
    .rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
});

test('malformed edits keep UNKNOWN_MATCH and empty newText is NO_CHANGE', async () => {
  const doc = await open(await form());
  const { cell } = paragraphs(doc);
  const read = doc.read(cell.ref);
  for (const edit of [{}, { newText: 'Acme' }, { ...read, newText: 'Acme' }]) {
    await expect(Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [edit as never] })))
      .rejects.toMatchObject({ code: 'UNKNOWN_MATCH' });
  }
  await expect(Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [{ paragraph: cell.ref, revision: cell.revision, newText: '' }] })))
    .rejects.toMatchObject({ code: 'NO_CHANGE' });
  for (const newText of ['Line 1\u2028Line 2', 'Line 1\u2029Line 2']) {
    await expect(Promise.resolve().then(() => doc.propose({ author: 'Form filler', edits: [{ paragraph: cell.ref, revision: cell.revision, newText }] })))
      .rejects.toMatchObject({ code: 'INVALID_ARGUMENT' });
  }
  expect(doc.listProposals()).toHaveLength(0);
});

test('a grep hit spread into an edit still proposes by its match', async () => {
  const doc = await open(await form());
  const [hit] = doc.grep({ query: 'Supplier' }).matches;
  const proposal = doc.propose({ author: 'Form filler', edits: [{ ...hit!, newText: 'Vendor' }] });
  expect(proposal.changes).toMatchObject([{ oldText: 'Supplier', newText: 'Vendor' }]);
});

test('hidden hyperlink changes and tracked breaks refuse fills in the body, a cell and a header', async () => {
  const hidden = `<w:p><w:hyperlink w:anchor="x"><w:ins ${change}><w:r><w:t>Pending</w:t></w:r></w:ins></w:hyperlink></w:p>`;
  const page = `<w:p><w:ins ${change}><w:r><w:br w:type="page"/></w:r></w:ins></w:p>`;
  const doc = await sample(hidden + table(hidden + page) + '<w:p/>', hidden + page + '<w:p/>');
  for (const [story, count] of [['body', 1], ['body:t0:r0c0', 2], ['hf:header', 2]] as const) {
    const items = doc.list({ story }).items;
    for (let i = 0; i < count; i++) await expect(fill(doc, items[i]!)).rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
  }
  expect(doc.listProposals()).toHaveLength(0);
  const blank = doc.list({ story: 'hf:header' }).items.at(-1)!;
  await doc.accept((await fill(doc, blank)).id);
  expect(doc.read(blank.ref).text).toBe('Acme');
});

test('a session without its source file refuses every paragraph', async () => {
  const owner = await sample(`<w:p><w:hyperlink w:anchor="x"><w:ins ${change}><w:r><w:t>Pending</w:t></w:r></w:ins></w:hyperlink></w:p><w:p/>`);
  const replica = await createYrsSession();
  replica.loadState(owner.session.encodeState());
  const doc = attachDocx(replica);
  try {
    replica.splitParagraph({ story: 'body', paraId: replica.paragraphSpans('body')[1]!.paraId, offset: 0 });
    const { items } = doc.list({ story: 'body' });
    expect(items.map(item => item.text)).toEqual(['', '', '']);
    for (const item of items) await expect(fill(doc, item)).rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
  } finally { doc.close(); replica.destroy(); }
});

test('an editor whose worker holds the document fills an empty paragraph and refuses a stale one', async () => {
  const { session } = await sample('<w:p/><w:p/>');
  const suggest = { author: 'Form filler', date: '2026-12-17T00:00:00Z' };
  const mirror = () => {
    const { version, proposals, ...state } = session.getProposals();
    session.mirrorWorkerDocument({ version: `worker:${version}`, proposals: { ...state, entries: proposals.map(record => ({ record, key: record.id, suggest })) } });
  };
  const worker = <T extends { expectVersion: string }>(act: (request: T) => ReturnType<typeof session.proposeChanges>) => async (request: T) => {
    session.mirrorWorkerDocument(null);
    try {
      const result = act({ ...request, expectVersion: request.expectVersion.replace('worker:', '') });
      mirror();
      return result.ok ? { ...result, snapshot: session.getProposals() } : result;
    } finally { if (!session.workerDocumentMirrored()) mirror(); }
  };
  const doc = attachDocx(session, { editPeer: {
    proposeChanges: worker(request => session.proposeChanges(request)),
    setProposalStates: worker(request => session.setProposalStates(request)),
    withdrawProposals: worker(request => session.withdrawProposals(request)),
  } });
  opened.unshift(doc);
  mirror();
  expect(session.version()).not.toBe(session.listStories().version);
  const [first, second] = doc.list({ story: 'body' }).items;
  const proposal = await fill(doc, first!);
  expect(session.readParagraphs({ story: 'body', view: 'accepted' })).toMatchObject({ ok: true, paragraphs: [{ text: 'Acme' }, { text: '' }] });
  await doc.accept(proposal.id);
  expect(doc.read(first!.ref).text).toBe('Acme');
  await expect(fill(doc, { ref: second!.ref, revision: second!.revision + 1 })).rejects.toMatchObject({ code: 'STALE_TARGET' });
});

test('a repeated paragraph ID does not hide a deletion, an empty run or empty text', async () => {
  const p = '<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="12345678">';
  const deleted = `<w:hyperlink w:anchor="x"><w:del ${change}><w:r><w:delText>Pending</w:delText></w:r></w:del></w:hyperlink>`;
  const doc = await sample(['', deleted, '<w:r/>', '<w:r><w:t/></w:r>'].map(content => p + content + '</w:p>').join(''));
  const items = doc.list({ story: 'body' }).items;
  for (const item of items.slice(1)) await expect(fill(doc, item)).rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
  expect((await fill(doc, items[0]!)).status).toBe('pending');
});

test('a live page break on the paragraph mark and a neighbouring column break prevent filling', async () => {
  const doc = await sample('<w:p/><w:p/><w:p><w:r><w:br w:type="column"/><w:t>Next</w:t></w:r></w:p>');
  doc.session.applyRawOps('body', [{ op: 'setEmbedAttr', index: 0, key: 'pageBreakBeforeRun', value: true }]);
  for (const item of doc.list({ story: 'body' }).items.slice(0, 2)) {
    await expect(fill(doc, item)).rejects.toMatchObject({ code: 'UNSUPPORTED_TARGET' });
  }
});

test('a tracked row or paragraph mark prevents filling, while a match in the row still proposes', async () => {
  const row = `<w:trPr><w:del ${change}/></w:trPr>${tableCell('Supplier name')}<w:tc><w:p/></w:tc>`;
  const doc = await open(await tableFixture([row]));
  await expect(fill(doc, paragraphs(doc).cell)).rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
  const [hit] = doc.grep({ query: 'Supplier' }).matches;
  expect(doc.propose({ author: 'Form filler', edits: [{ match: hit!.match, newText: 'Vendor' }] }).status).toBe('pending');
  const marked = await sample(`<w:p><w:pPr><w:rPr><w:ins ${change}/></w:rPr></w:pPr></w:p><w:p/>`);
  await expect(fill(marked, marked.list().items[0]!)).rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
});

const begin = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>';
const end = '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';

test('a field protects table cells, nested cells and block controls within its span', async () => {
  const doc = await sample(begin + table('<w:p/>' + table('<w:p/>') + '<w:p/>') + control + end);
  for (const story of ['body:t0:r0c0', 'body:t0:r0c0:t0:r0c0', 'body:sdt0']) {
    for (const item of doc.list({ story }).items) await expect(fill(doc, item)).rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
  }
});

test('new paragraphs inside a field are protected and ones outside can be filled', async () => {
  const doc = await sample('<w:p/>' + begin + '<w:p/>' + end + '<w:p/>');
  const spans = doc.session.paragraphSpans('body');
  doc.session.splitParagraph({ story: 'body', paraId: spans[2]!.paraId, offset: 0 });
  doc.session.splitParagraph({ story: 'body', paraId: spans[4]!.paraId, offset: 0 });
  const items = doc.list({ story: 'body' }).items;
  await expect(fill(doc, items[3]!)).rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
  for (const blank of [items[0]!, items[6]!]) {
    await doc.accept((await fill(doc, blank)).id);
    expect(doc.read(blank.ref).text).toBe('Acme');
  }
});

for (const mode of ['headless', 'attached', 'peer']) {
  test(`a control locked after proposing leaves the fill pending in ${mode} mode`, async () => {
    const owner = await sample(control + '<w:p/>');
    const doc = mode === 'headless' ? owner : attachDocx(owner.session, mode === 'peer' ? { editPeer: {
      async proposeChanges(request) { return owner.session.proposeChanges(request); },
      async setProposalStates(request) { return owner.session.setProposalStates(request); },
      async withdrawProposals(request) { return owner.session.withdrawProposals(request); },
    } } : {});
    if (doc !== owner) opened.unshift(doc);
    const blank = doc.list({ story: 'body:sdt0' }).items[0]!;
    const proposal = await fill(doc, blank);
    const lock = (value: string) => doc.session.applyRawOps('body', [{ op: 'setEmbedAttr', index: 0, key: 'lock', value }]);
    lock('contentLocked');
    const version = doc.session.version();
    await expect(doc.accept(proposal.id)).rejects.toMatchObject({ code: 'PROTECTED_CONTENT' });
    expect(doc.session.version()).toBe(version);
    expect(doc.review(proposal.id)).toEqual(proposal);
    expect(doc.read(blank.ref).text).toBe('');
    lock('unlocked');
    await doc.accept(proposal.id);
    expect(doc.read(blank.ref).text).toBe('Acme');
  });
}
