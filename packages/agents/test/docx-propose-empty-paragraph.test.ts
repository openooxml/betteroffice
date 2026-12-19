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

test('a grep hit spread into an edit still proposes by its match', async () => {
  const doc = await open(await form());
  const [hit] = doc.grep({ query: 'Supplier' }).matches;
  const proposal = doc.propose({ author: 'Form filler', edits: [{ ...hit!, newText: 'Vendor' }] });
  expect(proposal.changes).toMatchObject([{ oldText: 'Supplier', newText: 'Vendor' }]);
});
