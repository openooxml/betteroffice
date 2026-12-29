import { afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import * as editEngine from '../wasm/engineEdit';
import type { Comment } from '../types/content';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession } from './index';
import { closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const FIELD = `<w:ins w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:fldSimple w:instr=" REF a ">${run('Chapter')}</w:fldSimple></w:ins>`;
const SOURCE = makeDocx(`<w:p>${run('See ')}${FIELD}${run(' first.')}</w:p><w:p>${run('Last')}</w:p>`);
const sessions: { destroy(): void }[] = [];
let start: Awaited<ReturnType<typeof residentWorkerFactory>>;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  await openCommandEngine();
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });
afterEach(closeCommandEngines);

type Options = Parameters<ResidentEngineSession['openSourceDocx']>[1] & { collaboration?: { clientId: number; initialUpdate?: Uint8Array }; fieldsInChanges?: boolean };

/** What the editor adds for a document one person has open. */
const ALONE = { fieldsInChanges: true };

async function opened(options: Options) {
  const session = await createResidentEngineSession(undefined, options.collaboration?.clientId);
  sessions.push(session);
  const host = session.openSourceDocx(SOURCE.slice(), options);
  const paragraph = (index: number) => ({ story: 'body', paraId: session.paragraphs('body')[index]!.paraId, offset: 0 });
  const body = async () => new TextDecoder().decode(unzipContainer(
    new Uint8Array(await session.save(SOURCE.slice(), host, undefined, [], { full: false }))
  )['word/document.xml']);
  return { session, paragraph, body };
}

const fields = (session: ResidentEngineSession) => session.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === 'field').length;
const source = new TextDecoder().decode(unzipContainer(SOURCE)['word/document.xml']);
const alone = readFieldsInChanges ? test : test.skip;

alone('a document opened alone shows a field in a tracked insertion and keeps it when its line is edited', async () => {
  const { session, paragraph, body } = await opened(ALONE);
  expect(fields(session)).toBe(1);
  expect(await body()).toBe(source);
  session.insertText(paragraph(0), 'X');
  const xml = await body();
  expect(xml).toContain(FIELD);
  expect(xml).toContain('X');
});

alone('a state kept from a document opened alone is read the same way again', async () => {
  const first = await opened(ALONE);
  first.session.insertText(first.paragraph(1), 'X');
  const again = await opened({ state: first.session.encodeState(), ...ALONE });
  expect(fields(again.session)).toBe(1);
  expect((await again.body()).split('</w:p>')[0]).toBe(source.split('</w:p>')[0]);
  const revision = again.session.proposalEngine.listRevisions()[0]!;
  again.session.rejectChange({ revisionId: revision.revisionId });
  expect(await again.body()).not.toContain('Chapter');
});

test('a shared document reads a field in a tracked insertion as earlier versions do', async () => {
  const opening = await opened({ collaboration: { clientId: 71 } });
  const joined = await opened({ collaboration: { clientId: 72, initialUpdate: opening.session.encodeState() }, initialUpdate: opening.session.encodeState() });
  for (const { session, paragraph, body } of [opening, joined]) {
    expect(fields(session)).toBe(0);
    expect(await body()).toBe(source);
    session.insertText(paragraph(1), 'X');
    expect((await body()).split('</w:p>')[0]).toBe(source.split('</w:p>')[0]);
  }
});

for (const shared of [false, true]) (shared ? test : alone)(`the editor's worker reads a document opened ${shared ? 'with' : 'without'} collaboration ${shared ? 'as earlier versions do' : 'with its field'}`, async () => {
  const worker = start(81);
  const client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: SOURCE.slice(), ...(shared ? { collaboration: { clientId: 81 } } : ALONE) });
  const engine = worker.sessions[0]!;
  expect(fields(engine)).toBe(shared ? 0 : 1);
  engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
  const { bytes } = await client.save({ comments: [] });
  expect(new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml'])).toContain(FIELD);
});

for (const shared of [false, true]) (shared ? test : alone)(`the editor's worker, started again from the state of a ${shared ? 'shared document, reads it as earlier versions do' : 'document opened alone, keeps every word'}`, async () => {
  const collaboration = shared ? { collaboration: { clientId: 82 } } : ALONE;
  const ended = start(82);
  await new DocxSourceWorkerClient(ended).openSource({ bytes: SOURCE.slice(), ...collaboration });
  const before = ended.sessions[0]!;
  before.insertText({ story: 'body', paraId: before.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
  const state = before.encodeState();
  ended.terminate();
  const worker = start(83);
  const client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: SOURCE.slice(), state, ...collaboration });
  const engine = worker.sessions[0]!;
  expect(fields(engine)).toBe(shared ? 0 : 1);
  engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'Y');
  const { bytes } = await client.save({ comments: [] });
  const [line, last] = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']).split('</w:p>');
  expect(line).toBe(source.split('</w:p>')[0]);
  expect(last).toContain('Y');
  expect(last).toContain('X');
});

alone('a document opened alone whose changes were all rejected does not get them back when its worker starts again', async () => {
  const first = await opened(ALONE);
  for (const { revisionId } of first.session.proposalEngine.listRevisions()) first.session.rejectChange({ revisionId });
  const again = await opened({ state: first.session.encodeState(), ...ALONE });
  again.session.insertText(again.paragraph(1), 'X');
  const xml = await again.body();
  expect(xml).toContain('X');
  expect(xml).not.toContain('Chapter');
});

/** `encodeState()` of the published @betteroffice/docx 0.8.0 after `createYrsSession({ clientId: 75 })` and `openDocx(SOURCE, true)`, as base64. */
const STATE_OF_0_8_0 = 'ARdLACcBB3N0b3JpZXMEYm9keQIBAEsAAQAEhEsBC1NlZSAgZmlyc3Quh0sQAYRLEQRMYXN0h0sVASgASxEFX2tpbmQBdwdwaWxjcm93KABLERVkZWZhdWx0VGV4dEZvcm1hdHRpbmcBdgAoAEsRDWhhbmdpbmdJbmRlbnQBeSgASxELbGluZVNwYWNpbmcBfZYEKABLEQ9saW5lU3BhY2luZ1J1bGUBdwRhdXRvKABLEQZwYXJhSWQBdwdib2R5OnAwKABLEQpzcGFjZUFmdGVyAX2gAigASxYFX2tpbmQBdwdwaWxjcm93KABLFhZfb3JpZ2luYWxSdW5Cb3VuZGFyaWVzAXUBdgIIbWFya3NLZXl3AAR0ZXh0dwRMYXN0KABLFhVkZWZhdWx0VGV4dEZvcm1hdHRpbmcBdgAoAEsWDWhhbmdpbmdJbmRlbnQBeSgASxYLbGluZVNwYWNpbmcBfZYEKABLFg9saW5lU3BhY2luZ1J1bGUBdwRhdXRvKABLFgZwYXJhSWQBdwdib2R5OnAxKABLFgpzcGFjZUFmdGVyAX2gAigBB3Nlc3Npb24KZ2VuZXJhdGlvbgF3IDhkZGFiMjcyZjMyMWZjMzc2ZjQzNDkwNjBiODlmOTE4AUsBAQU=';

test('a state written by 0.8.0 that a program opens in the worker without collaboration loses no field', async () => {
  const worker = start(84);
  const client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: SOURCE.slice(), state: Uint8Array.from(Buffer.from(STATE_OF_0_8_0, 'base64')) });
  const engine = worker.sessions[0]!;
  expect(engine.paragraphs('body').map(({ text }) => text)).toEqual(['See  first.', 'Last']);
  engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
  const { bytes } = await client.save({ comments: [] });
  const [line, last] = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']).split('</w:p>');
  expect(line).toBe(source.split('</w:p>')[0]);
  expect(last).toContain('XLast');
});

test('a document a program opens in the worker without saying so is read as earlier versions do, so that its state can be shared', async () => {
  const worker = start(85);
  await new DocxSourceWorkerClient(worker).openSource({ bytes: SOURCE.slice() });
  expect(fields(worker.sessions[0]!)).toBe(0);
  const state = worker.sessions[0]!.encodeState();
  const joined = await opened({ collaboration: { clientId: 86, initialUpdate: state }, initialUpdate: state });
  expect(await joined.body()).toBe(source);
});

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const comment = (id: number, content: string) => `<w:comment w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z" w:initials="A">${content}</w:comment>`;
const LINKED = `<w:hyperlink w:anchor="a" w:tgtFrame="_blank">${run('one ')}<w:ins w:id="8" w:author="Ada" w:date="2026-01-01T00:00:00Z">${run('two ')}</w:ins>${run('three')}</w:hyperlink>`;
const line = (id: number, content: string) => `<w:p w14:paraId="1A00000${id}" w:rsidR="00AA11BB">${content}</w:p>`;
const NESTED = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${line(3, `<w:bookmarkStart w:id="9" w:name="inside"/>${run('Cell')}<w:bookmarkEnd w:id="9"/>`)}</w:tc></w:tr></w:tbl>${line(4, '')}`;
const COMMENTED = [
  ['a field', line(1, `${run('See ')}${FIELD}`)], ['a link', line(1, LINKED)], ['a field and a table with a bookmark', `${line(1, FIELD)}${NESTED}`],
] as const;
const anchor = (id: number, text: string) => `<w:commentRangeStart w:id="${id}"/>${run(text)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;

/** A document with `comments`, whose paragraphs carry ids as Word writes them, and a letter typed into it. */
async function commented(comments: string[], shared: boolean) {
  const parts = new Map(Object.entries(unzipContainer(makeDocx(`<w:p>${anchor(0, 'First')}${anchor(1, 'Second')}</w:p><w:p>${run('Third')}</w:p>`, comments.join('')))));
  parts.set('word/comments.xml', toBytes(`<w:comments ${W} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${comments.join('')}</w:comments>`));
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(parts));
  const worker = start(87);
  const client = new DocxSourceWorkerClient(worker);
  const { document } = await client.openSource({ bytes: bytes.slice(), ...(shared ? { collaboration: { clientId: 87 } } : ALONE) });
  const engine = worker.sessions[0]!;
  const { start: third } = engine.geometryReader.locateParagraph('body', engine.paragraphs('body')[1]!.paraId);
  return { bytes, client, engine, third, comments: document.package.document.comments ?? [] };
}

const added: Comment = { id: 2, author: 'Bob', date: '2026-01-02T00:00:00Z', content: [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: 'New' }] }] }] };
const commentsOf = (saved: ArrayBuffer | Uint8Array) => new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/comments.xml']);

for (const shared of [false, true]) for (const [name, content] of COMMENTED) for (const host of [false, true])
  (shared ? test : alone)(`a comment with ${name} in a tracked insertion stays as it is, ${shared ? 'shared' : 'alone'}${host ? ', with comments the application read itself' : ''}`, async () => {
    const kept = [comment(0, content), comment(1, line(2, run('Plain')))];
    const { bytes, client, engine, third, comments } = await commented(kept, shared);
    const given = host ? (await parseDocx(bytes.slice().buffer, { preloadFonts: false })).package.document.comments ?? [] : comments;
    const source = host ? { commentsSource: 'host' as const } : {};
    engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
    expect(commentsOf((await client.save({ comments: given, ...source })).bytes)).toBe(commentsOf(bytes));
    engine.applyRawOps('body', [{ op: 'setComment', id: '2', ranges: [[third, third + 5]], author: 'Bob', date: '2026-01-02T00:00:00Z' }]);
    const xml = commentsOf((await client.save({ comments: [...given, added], ...source })).bytes);
    for (const one of kept) expect(xml).toContain(one);
    expect(xml).toContain('New');
  });

const UNIDENTIFIED = comment(0, `<w:p>${run('See ')}${FIELD}</w:p>`);
for (const shared of [false, true])
  (shared ? test : alone)(`comments with no paragraph ids that the application read itself stay as they are, ${shared ? 'shared' : 'alone'}`, async () => {
    const { bytes, client, engine } = await commented([UNIDENTIFIED, comment(1, line(2, run('Plain')))], shared);
    const given = (await parseDocx(bytes.slice().buffer, { preloadFonts: false })).package.document.comments ?? [];
    engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
    const saved = (await client.save({ comments: given, commentsSource: 'host' })).bytes;
    expect(new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml'])).toContain('X');
    expect(commentsOf(saved)).toBe(commentsOf(bytes));
  });

alone('with an engine from an earlier version a document opened alone is read and saved as before', async () => {
  const read = spyOn(editEngine as unknown as { read_fields_in_changes(enabled: boolean): void }, 'read_fields_in_changes').mockImplementation(() => { throw new TypeError('not a function'); });
  try {
    const { session, paragraph, body } = await opened(ALONE);
    expect(fields(session)).toBe(0);
    session.insertText(paragraph(1), 'X');
    expect((await body()).split('</w:p>')[0]).toBe(source.split('</w:p>')[0]);
  } finally {
    read.mockRestore();
  }
});

test('a session a program opens itself, whose state it may share, reads as earlier versions do, also after a document opened alone', async () => {
  await opened(ALONE);
  const session = await createYrsSession({ clientId: 73 });
  sessions.push(session);
  session.openDocx(SOURCE.slice(), true);
  expect(session.storySegments('body').some(segment => segment.kind === 'embed' && segment.embedKind === 'field')).toBe(false);
});

const WORD = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const LINE = `<w:p>${run('Page ')}${FIELD}</w:p>`;
const NOTE = (id: number, type: string, content: string) => `<w:footnote w:id="${id}"${type && ` w:type="${type}"`}>${content}</w:footnote>`;
const PARTS = {
  'word/header1.xml': `<w:hdr ${W}>${LINE}</w:hdr>`,
  'word/footer1.xml': `<w:ftr ${W}>${LINE}</w:ftr>`,
  'word/footnotes.xml': `<w:footnotes ${W}>${NOTE(-1, 'separator', '<w:p><w:r><w:separator/></w:r></w:p>')}` +
    `${NOTE(0, 'continuationSeparator', '<w:p><w:r><w:continuationSeparator/></w:r></w:p>')}${NOTE(2, '', LINE)}</w:footnotes>`,
};
const AROUND = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${WORD}.document.main+xml"/>` +
    `<Override PartName="/word/header1.xml" ContentType="${WORD}.header+xml"/><Override PartName="/word/footer1.xml" ContentType="${WORD}.footer+xml"/>` +
    `<Override PartName="/word/footnotes.xml" ContentType="${WORD}.footnotes+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    ['header', 'footer'].map(kind => `<Relationship Id="r-${kind}" Type="${REL}/${kind}" Target="${kind}1.xml"/>`).join('') +
    `<Relationship Id="r-notes" Type="${REL}/footnotes" Target="footnotes.xml"/></Relationships>`,
  'word/document.xml': `<w:document ${W}><w:body><w:p>${run('Body')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
    '<w:sectPr><w:headerReference w:type="default" r:id="r-header"/><w:footerReference w:type="default" r:id="r-footer"/></w:sectPr></w:body></w:document>',
  ...PARTS,
}).map(([name, xml]) => [name, toBytes(xml)]))));

for (const shared of [false, true]) (shared ? test : alone)(`a field in a tracked insertion in a header, a footer and a footnote, ${shared ? 'shared' : 'alone'}`, async () => {
  const collaboration = shared ? { clientId: 74 } : undefined;
  const session = await createResidentEngineSession(undefined, collaboration?.clientId);
  sessions.push(session);
  const options: Options = shared ? { collaboration } : ALONE;
  const host = session.openSourceDocx(AROUND.slice(), options);
  const saved = async () => unzipContainer(new Uint8Array(await session.save(AROUND.slice(), host, undefined, [], { full: false })));
  const untouched = await saved();
  for (const [name, xml] of Object.entries(PARTS)) expect(new TextDecoder().decode(untouched[name])).toBe(xml);
  for (const [story, name] of [['hf:r-header', 'word/header1.xml'], ['hf:r-footer', 'word/footer1.xml'], ['fn:2', 'word/footnotes.xml']] as const) {
    expect(session.storySegments(story).some(segment => segment.kind === 'embed' && segment.embedKind === 'field')).toBe(!shared);
    session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'X');
    if (!shared) expect(new TextDecoder().decode((await saved())[name])).toContain(FIELD);
  }
});
