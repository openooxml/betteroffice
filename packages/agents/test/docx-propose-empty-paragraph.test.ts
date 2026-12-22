import { afterEach, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { openDocx, type DocxAgentDocument } from '../src';
import { tableCell, tableFixture } from './fixture';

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
  expect(doc.listProposals()).toHaveLength(0);
});

test('a grep hit spread into an edit still proposes by its match', async () => {
  const doc = await open(await form());
  const [hit] = doc.grep({ query: 'Supplier' }).matches;
  const proposal = doc.propose({ author: 'Form filler', edits: [{ ...hit!, newText: 'Vendor' }] });
  expect(proposal.changes).toMatchObject([{ oldText: 'Supplier', newText: 'Vendor' }]);
});
