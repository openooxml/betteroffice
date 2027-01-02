import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx, SMART_TAG, structureKeptDocx, TARGET } from './__fixtures__/structureKeptDocx';
import { editorSaveKeptUnchanged, saveEditorDocument, type EditorSaveRecord } from './editorSave';
import { createYrsSession, saveYrsDocx, yrsToDocument, type YrsSession } from './index';

const PAGE_FIELD = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
const partOf = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
const open: YrsSession[] = [];
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { open.splice(0).forEach(session => session.destroy()); });
async function cleared() {
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(structureKeptDocx());
  const target = (session.paragraphs('body') as Array<{ paraId: string; text: string }>).find(entry => entry.text.startsWith('Target'))!;
  session.clearFormatting({ story: 'body', start: { paraId: target.paraId, offset: 0 }, end: { paraId: target.paraId, offset: 6 } });
  return session;
}

test('saveYrsDocx keeps a paragraph whose rewrite would drop a smart tag, and reports it', async () => {
  const session = await cleared();
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  expect(partOf(saved.bytes)).toContain(TARGET);
  expect(saved.keptUnchanged?.structure).toBe(1);
  expect(saved.keptUnchanged?.paragraphs).toEqual([expect.objectContaining({ part: 'word/document.xml', ordinal: 1, text: 'TargetPlace', scope: 'paragraph', dropped: ['w:smartTag'] })]);
});

test('the editor save keeps a paragraph whose rewrite would drop a smart tag', async () => {
  const session = await cleared();
  const projected = yrsToDocument(session, session.materializeDocx()!);
  const bytes = new Uint8Array(await saveEditorDocument(session, projected, projected.package.document.comments ?? []));
  expect(partOf(bytes)).toContain(TARGET);
  expect(editorSaveKeptUnchanged(session)?.structure).toBe(1);
});

test('saving without original bytes clears both previous editor save reports', async () => {
  const session = await cleared();
  const projected = yrsToDocument(session, session.materializeDocx()!);
  const record: EditorSaveRecord = { full: false };
  await saveEditorDocument(session, projected, [], record);
  expect(record.keptUnchanged?.structure).toBe(1);
  record.structureDropped = [{ part: 'word/document.xml', dropped: ['w:smartTag'], paragraphs: [] }];

  await saveEditorDocument(session, { ...projected, originalBuffer: undefined }, [], record);
  expect(record.keptUnchanged).toBeUndefined();
  expect(record.structureDropped).toBeUndefined();
});

test('a rejected save yield preserves the last completed editor save report', async () => {
  const session = await cleared();
  const projected = yrsToDocument(session, session.materializeDocx()!);
  await saveEditorDocument(session, projected, []);
  const report = editorSaveKeptUnchanged(session);
  expect(report?.structure).toBe(1);

  const failure = new Error('Save interrupted');
  await expect(saveEditorDocument(session, projected, [], undefined, async () => {
    throw failure;
  })).rejects.toBe(failure);
  expect(editorSaveKeptUnchanged(session)).toEqual(report);

  await saveEditorDocument(session, { ...projected, originalBuffer: undefined }, []);
  expect(editorSaveKeptUnchanged(session)).toBeUndefined();
});

const line = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (inner: string, id = '') => `<w:p${id && ` w14:paraId="0000000${id}"`}>${inner}</w:p>`;
const [START, END] = ['<w:permStart w:id="7" w:edGrp="everyone"/>', '<w:permEnd w:id="7"/>'];
/** What a save tells of `body` after `edit`, when an earlier one wrote every part, so this one does too. */
async function wholeSave(body: string, edit: (session: YrsSession, at: (index: number, offset: number) => { paraId: string; offset: number }) => void) {
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(makeDocx(body, '', ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'));
  edit(session, (index, offset) => ({ paraId: session.paragraphs('body')[index]!.paraId, offset }));
  const record: EditorSaveRecord = { full: true }, projected = yrsToDocument(session, session.materializeDocx()!);
  const xml = partOf(new Uint8Array(await saveEditorDocument(session, projected, [], record)));
  return { xml, dropped: record.structureDropped };
}

test.each(['a letter beside it', 'a letter in it', 'its line deleted', 'a letter beside it, no paragraph IDs'])('a save that writes every part names each mark of a passage it leaves out once: %s', async (act) => {
  const ids = act.endsWith('IDs') ? [] : ['1', '2', '3'];
  const { xml, dropped } = await wholeSave([line('First'), `${START}${line('Passage')}${END}`, line('Last')].map((inner, index) => paragraph(inner, ids[index])).join(''), (session, at) => {
    if (act === 'its line deleted') session.deleteRange({ story: 'body', start: at(0, 5), end: at(1, 7) });
    else session.insertText({ story: 'body', ...at(act === 'a letter in it' ? 1 : 0, 2) }, 'x');
  });
  expect(xml).not.toContain('<w:perm');
  const marks = ['w:permStart', 'w:permEnd'], where = expect.objectContaining({ ordinal: 1, text: 'Passage', dropped: marks });
  expect(dropped).toEqual(act === 'its line deleted' ? undefined : [{ part: 'word/document.xml', dropped: marks, paragraphs: ids.length ? [where] : [] }]);
});

test('a save names no mark of a passage that Enter moves to the new line, beside deleted table rows', async () => {
  const session = await createYrsSession();
  open.push(session);
  // Its first two rows share a cell, so they go together.
  const cell = (id: string, text: string, merge = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr>${paragraph(line(text), id)}</w:tc>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('3', 'a', '<w:vMerge w:val="restart"/>')}${cell('4', 'b')}</w:tr><w:tr>${cell('5', 'c', '<w:vMerge/>')}${cell('6', 'd')}</w:tr><w:tr>${cell('7', 'e')}${cell('8', 'f')}</w:tr></w:tbl>`;
  session.seedFromDocx(makeDocx(paragraph(`${START}${line('Passage')}${END}`, '1') + table + paragraph(line('Last'), '2'), '', ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'));
  session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 4 });
  session.deleteRow({ anchor: { story: 'body', tableIndex: 0, row: 1, column: 0 }, head: { story: 'body', tableIndex: 0, row: 1, column: 0 } });
  const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
  const lines = partOf(bytes).split('</w:p>');
  expect([lines[0], lines[1]]).toEqual([expect.stringContaining('<w:permStart '), expect.stringContaining('<w:permEnd ')]);
  expect(partOf(bytes).match(/<w:tr[ >]/g)).toHaveLength(1);
  expect((structureDropped ?? []).flatMap(({ dropped, paragraphs }) => [...dropped, ...paragraphs.flatMap((entry) => entry.dropped)]).filter((name) => name.startsWith('w:perm'))).toEqual([]);
});

test('a save that writes every part names marks between its paragraphs once', async () => {
  const { xml, dropped } = await wholeSave(`${paragraph(line('First'))}${START}${paragraph(line('Passage'))}${END}${paragraph(line('Last'))}`, () => {});
  const left = ['w:permStart', 'w:permEnd'].filter((mark) => !xml.includes(`<${mark}`));
  expect(dropped?.[0]?.dropped ?? []).toEqual(left);
});

test('a save that writes every part names no setting of letters that two runs of one look share', async () => {
  const like = (text: string) => `<w:r><w:rPr><w14:ligatures w14:val="standard"/></w:rPr><w:t>${text}</w:t></w:r>`;
  const { xml, dropped } = await wholeSave(paragraph(line('First')) + paragraph(`${like('office ')}${like('file')}<w:r><w:tab/></w:r>${line('Last')}`), () => {});
  expect(xml.match(/<w14:ligatures /g)).toHaveLength(1);
  expect(dropped).toBeUndefined();
});

test('a formatting change the writer can patch is saved and reports nothing kept', async () => {
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(makeDocx(`<w:p><w:r><w:t>Target</w:t></w:r>${SMART_TAG}</w:p>`));
  const target = (session.paragraphs('body') as Array<{ paraId: string; text: string }>)[0]!;
  session.formatRange({ story: 'body', start: { paraId: target.paraId, offset: 0 }, end: { paraId: target.paraId, offset: 6 } }, { bold: true });
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = partOf(saved.bytes);
  expect(xml).toContain(SMART_TAG);
  expect(xml).toContain('<w:b/>');
  expect(saved.keptUnchanged).toBeUndefined();
});

const seeded = async (paragraph: string) => {
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(makeDocx(paragraph));
  const target = (session.paragraphs('body') as Array<{ paraId: string }>)[0]!;
  return { session, range: { story: 'body', start: { paraId: target.paraId, offset: 0 }, end: { paraId: target.paraId, offset: 4 } } };
};

test('rejecting a deletion is saved, not kept: restored text is not a formatting change', async () => {
  const { session, range } = await seeded('<w:p><w:del w:id="3" w:author="Ada"><w:r><w:delText>Link</w:delText></w:r></w:del></w:p>');
  session.rejectChange(range);
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = partOf(saved.bytes);
  expect(xml).not.toContain('<w:del ');
  expect(xml).toContain('>Link</w:t>');
  expect(saved.keptUnchanged).toBeUndefined();
});

test('removing a hyperlink is saved, not kept', async () => {
  const { session, range } = await seeded('<w:p><w:hyperlink w:anchor="target"><w:r><w:t>Link</w:t></w:r></w:hyperlink></w:p>');
  session.setHyperlink(range, null);
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = partOf(saved.bytes);
  expect(xml).not.toContain('<w:hyperlink');
  expect(xml).toContain('>Link</w:t>');
  expect(saved.keptUnchanged).toBeUndefined();
});

test('a new comment on a smart tag paragraph is saved with its anchors, not kept', async () => {
  const { session, range } = await seeded(`<w:p>${SMART_TAG.replace('Place', 'Link')}</w:p>`);
  session.addComment([range], 'Ada', '2026-09-22', []);
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = partOf(saved.bytes);
  expect(xml).toContain('<w:commentRangeStart');
  expect(xml).toContain('<w:commentRangeEnd');
  expect(saved.keptUnchanged).toBeUndefined();
});

test('deleting a hyperlink is saved, not kept: a text edit is not a formatting change', async () => {
  const session = await createYrsSession();
  open.push(session);
  const link = '<w:hyperlink w:anchor="target"><w:r><w:t>Link</w:t></w:r></w:hyperlink>';
  session.seedFromDocx(makeDocx(`<w:p><w:r><w:t>Target </w:t></w:r>${link}${PAGE_FIELD}</w:p>`));
  const target = (session.paragraphs('body') as Array<{ paraId: string; text: string }>)[0]!;
  session.replaceRange({ story: 'body', start: { paraId: target.paraId, offset: 7 }, end: { paraId: target.paraId, offset: 11 } }, '');
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = partOf(saved.bytes);
  expect(xml).not.toContain('<w:hyperlink');
  expect(xml).not.toContain('>Link<');
  expect(saved.keptUnchanged).toBeUndefined();
});
