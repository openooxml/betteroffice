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
import { applyClipboardFragment } from './clipboardFragment';
import { documentToYrs } from './documentToYrs';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsChangeTarget } from './index';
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

async function opened(options: Options, bytes = SOURCE) {
  const session = await createResidentEngineSession(undefined, options.collaboration?.clientId);
  sessions.push(session);
  const host = session.openSourceDocx(bytes.slice(), options);
  const paragraph = (index: number) => ({ story: 'body', paraId: session.paragraphs('body')[index]!.paraId, offset: 0 });
  const saved = async () => new Uint8Array(await session.save(bytes.slice(), host, undefined, [], { full: false }));
  const body = async () => new TextDecoder().decode(unzipContainer(await saved())['word/document.xml']);
  return { session, paragraph, body, saved };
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

const change = (tag: 'ins' | 'del' | 'moveTo' | 'moveFrom', id: number, author: string, content: string) =>
  `<w:${tag} w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${tag === 'del' ? content.replaceAll('w:t>', 'w:delText>').replaceAll('<w:t ', '<w:delText ') : content}</w:${tag}>`;
const breaks = (xml: string) => xml.match(/<w:br w:type="(?:page|column)"\/>/g)?.length ?? 0;
for (const kind of ['page', 'column'] as const) for (const [tag, decision] of [['del', 'accept'], ['ins', 'reject']] as const) for (const place of ['behind', 'in front of'] as const)
  alone(`a ${kind} break ${place} the words of ${tag === 'del' ? 'a deletion goes with them when it is accepted' : 'an insertion goes with them when it is rejected'}`, async () => {
    const mark = `<w:r><w:br w:type="${kind}"/></w:r>`;
    const tracked = change(tag, 7, 'Ada', place === 'behind' ? `${run('some words')}${mark}` : `${mark}${run('some words')}`);
    const line = place === 'behind' ? `${run('See ')}${tracked}` : `${tracked}${run(' end')}`;
    const { session, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
    session[`${decision}Change`]({ revisionId: '7' });
    const xml = await body();
    expect(xml).not.toContain('some words');
    expect(breaks(xml)).toBe(0);
    expect(xml).not.toMatch(/<w:(?:ins|del)\b/);
  });

const MARK = '<w:r><w:br w:type="page"/></w:r>';
/** The page breaks the engine holds: beside their paragraph, or as the flag of one that begins with it. */
const held = (session: ResidentEngineSession) => session.storySegments('body').filter(segment =>
  (segment.kind === 'embed' && (segment.embedKind === 'pageBreak' || segment.embedKind === 'columnBreak')) || (segment.kind === 'pilcrow' && segment.properties.pageBreakBeforeRun === true)).length;
/** A range as the engine takes it to accept or reject, each end as the number of a paragraph and an offset in it. */
const within = (session: ResidentEngineSession, [first, startOffset]: [number, number], [last, endOffset]: [number, number]) => {
  const { [first]: start, [last]: end } = session.paragraphs('body');
  return { story: 'body', startPara: start!.paraId, startOffset, endPara: end!.paraId, endOffset } as unknown as YrsChangeTarget;
};
const everything = (session: ResidentEngineSession) => {
  const lines = session.paragraphs('body');
  return within(session, [0, 0], [lines.length - 1, lines.at(-1)!.text.length]);
};

alone('only the breaks of the change that is accepted go, and undoing brings them back', async () => {
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${change('del', 7, 'Ada', `${run('old')}${MARK}`)}${run(' and ')}${change('del', 8, 'Bob', `${run('older')}${MARK}`)}${MARK}${run(' end')}</w:p><w:p>${run('Last')}</w:p>`));
  session.acceptChange({ revisionId: '7' });
  expect(breaks(await body())).toBe(2);
  session.acceptChange({ revisionId: '8' });
  expect(breaks(await body())).toBe(1);
  session.undo();
  session.undo();
  expect(breaks(await body())).toBe(3);
  session.acceptChange({ revisionId: '8' });
  session.acceptChange({ revisionId: '7' });
  expect(held(session)).toBe(1);
});

for (const [tag, keep, drop] of [['ins', 'accept', 'reject'], ['del', 'reject', 'accept']] as const) for (const inFront of [true, false]) for (const by of ['its number', 'the whole text'] as const)
  alone(`a break ${inFront ? 'in front of' : 'behind'} words whose ${tag === 'ins' ? 'insertion was accepted' : 'deletion was rejected'} by ${by} stays when the rest is ${drop}ed, and is pending again once that is undone`, async () => {
    const tracked = change(tag, 7, 'Ada', inFront ? `${MARK}${run('some words')}` : `${run('some words')}${MARK}`);
    const { session } = await opened(ALONE, makeDocx(`<w:p>${tracked}${run(' and ')}${change(tag, 8, 'Bob', run('more'))}</w:p><w:p>${run('Last')}</w:p>`));
    const target = (): YrsChangeTarget => by === 'its number' ? { revisionId: '7' } : everything(session);
    expect(held(session)).toBe(1);
    session[`${keep}Change`](target());
    session[`${drop}Change`](everything(session));
    expect(held(session)).toBe(1);
    session.undo();
    session.undo();
    expect(held(session)).toBe(1);
    session[`${drop}Change`](target());
    expect(held(session)).toBe(0);
    session.undo();
    expect(held(session)).toBe(1);
    session[`${drop}Change`](target());
    expect(held(session)).toBe(0);
  });

alone('a break stays while the words of its change are outside the rejected range', async () => {
  const { session } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${change('ins', 7, 'Ada', `${run('some words')}${MARK}`)}${run(' tail')}</w:p><w:p>${change('ins', 8, 'Bob', run('Last'))}</w:p>`));
  session.rejectChange(within(session, [0, 16], [1, 3]));
  expect(session.paragraphs('body')[0]!.text).toBe('See some words tail');
  expect(held(session)).toBe(1);
  session.rejectChange(within(session, [0, 4], [0, 14]));
  expect(session.paragraphs('body')[0]!.text).toBe('See  tail');
  expect(held(session)).toBe(0);
});

for (const [first, second, decision] of [['del', 'ins', 'accept'], ['ins', 'del', 'reject']] as const) for (const [inFront, count] of [[true, 1], [false, 1], [false, 3]] as const)
  alone(`${decision}ing a range takes ${count === 1 ? 'the break' : `${count} breaks`} ${inFront ? 'in front of' : 'behind'} it along and leaves the rest of a suggestion it ends in alone`, async () => {
    const mark = '<w:r><w:br w:type="column"/></w:r>'.repeat(count);
    const { session } = await opened(ALONE, makeDocx(`<w:p>${change(first, 7, 'Ada', inFront ? `${mark}${run('X')}` : `${run('X')}${mark}`)}${change(second, 8, 'Bob', run('ab'))}${run(' tail')}</w:p><w:p>${run('Last')}</w:p>`));
    expect(held(session)).toBe(count);
    // A column break that opens the line is its first unit.
    const from = inFront ? 1 : 0;
    session[`${decision}Change`](within(session, [0, from], [0, from + 2]));
    expect(held(session)).toBe(0);
    const stamped = session.storySegments('body').flatMap(segment => segment.kind === 'text' && (segment.attributes.ins || segment.attributes.del) ? [segment.text] : []);
    expect(session.paragraphs('body')[0]!.text).toBe('ab tail');
    expect(stamped).toEqual(['b']);
  });

for (const [move, other, decision] of [['moveTo', 'ins', 'reject'], ['moveFrom', 'del', 'accept']] as const)
  alone(`a break in ${other === 'ins' ? 'an insertion' : 'a deletion'} beside words of the same person's move stays when the move is ${decision}ed, and one in the move goes`, async () => {
    const line = (own: boolean) => own ? change(move, 7, 'Ada', `${run('moved')}${MARK}`) : `${change(move, 7, 'Ada', run('moved'))}${change(other, 8, 'Ada', MARK)}`;
    for (const own of [true, false]) {
      const { session } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${line(own)}${run(' tail')}</w:p><w:p>${run('Last')}</w:p>`));
      session[`${decision}Change`]({ revisionId: '7' });
      expect(session.paragraphs('body')[0]!.text).toBe('See  tail');
      expect(held(session)).toBe(own ? 0 : 1);
    }
  });

for (const undone of [false, true]) for (const last of ['reject', 'accept'] as const)
  alone(`a break is pending while a part of its change is, and ${last === 'reject' ? 'goes' : 'stays'} when the last part is ${last}ed${undone ? ', also after an undo' : ''}`, async () => {
    const { session } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${change('ins', 7, 'Ada', `${run('some words')}${MARK}`)}${run(' tail')}</w:p><w:p>${run('Last')}</w:p>`));
    if (undone) {
      session.rejectChange({ revisionId: '7' });
      expect(held(session)).toBe(0);
      session.undo();
    }
    session.rejectChange(within(session, [0, 4], [0, 8]));
    expect(session.paragraphs('body')[0]!.text).toBe('See  words tail');
    expect(held(session)).toBe(1);
    session[`${last}Change`](within(session, [0, 4], [0, 10]));
    expect(session.paragraphs('body')[0]!.text).toBe(last === 'reject' ? 'See  tail' : 'See  words tail');
    expect(held(session)).toBe(last === 'reject' ? 0 : 1);
  });

for (const decision of ['accept', 'reject'] as const)
  alone(`a break follows the change with its own number and not one of the same person and minute beside it that is ${decision}ed`, async () => {
    const { session } = await opened(ALONE, makeDocx(`<w:p>${change('del', 1, 'Ada', run('first'))}${change('del', 2, 'Ada', MARK)}</w:p><w:p>${change('del', 2, 'Ada', run('second'))}${run('Last')}</w:p>`));
    session[`${decision}Change`]({ revisionId: '1' });
    expect(held(session)).toBe(1);
    session.acceptChange({ revisionId: '2' });
    expect(session.paragraphs('body').map(({ text }) => text)).toEqual([decision === 'accept' ? '' : 'first', 'Last']);
    expect(held(session)).toBe(0);
  });

alone('a break is pending while a content control in its line holds a part of its change', async () => {
  const control = `<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent>${change('ins', 7, 'Ada', run('Z'))}</w:sdtContent></w:sdt>`;
  for (const own of [`${run('X')}${change('ins', 7, 'Ada', `${run('Y')}${MARK}`)}`, `${run('XY')}${change('ins', 7, 'Ada', MARK)}`]) {
    const { session } = await opened(ALONE, makeDocx(`<w:p>${own}${control}${run(' tail')}</w:p><w:p>${run('Last')}</w:p>`));
    session.rejectChange(within(session, [0, 1], [0, 2]));
    expect(held(session)).toBe(1);
    session.rejectChange({ revisionId: '7' });
    expect(held(session)).toBe(0);
  }
});

alone('a break beside words that are accepted and then deleted again stays', async () => {
  const { session } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${change('ins', 7, 'Ada', `${run('some words')}${MARK}`)}${run(' tail')}</w:p><w:p>${run('Last')}</w:p>`));
  session.acceptChange({ revisionId: '7' });
  const { paraId } = session.paragraphs('body')[0]!;
  session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 14 } }, { name: 'Ada', date: '2026-02-02T00:00:00Z' });
  session.acceptChange(everything(session));
  expect(session.paragraphs('body')[0]!.text).toBe('See  tail');
  expect(held(session)).toBe(1);
});

alone('a change that holds nothing but a break is refused without changing the document', async () => {
  const { session } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${change('ins', 7, 'Ada', MARK)}${run(' tail')}</w:p><w:p>${run('Last')}</w:p>`));
  expect(() => session.rejectChange({ revisionId: '7' })).toThrow();
  expect(held(session)).toBe(1);
});

alone('a break goes with the deleted line it is alone in', async () => {
  const deleted = '<w:pPr><w:rPr><w:del w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>';
  const { session } = await opened(ALONE, makeDocx(`<w:p>${run('First')}</w:p><w:p>${deleted}${change('del', 8, 'Ada', MARK)}</w:p><w:p>${run('Last')}</w:p>`));
  expect(held(session)).toBe(1);
  session.acceptChange({ revisionId: '7' });
  expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['First', 'Last']);
  expect(held(session)).toBe(0);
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

alone('a document read alone fills a session a program shares as earlier versions do', async () => {
  readFieldsInChanges!(true);
  const document = await parseDocx(SOURCE.slice().buffer, { preloadFonts: false }).finally(() => readFieldsInChanges!(false));
  const session = await createYrsSession({ clientId: 74 });
  sessions.push(session);
  documentToYrs(session, document);
  expect(session.paragraphs('body').map(({ text }) => text)).toEqual(['See  first.', 'Last']);
  expect(session.storySegments('body').some(segment => segment.kind === 'embed' && segment.embedKind === 'field')).toBe(false);
});

const CHANGED_EQUATION = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>';
for (const change of ['ins', 'del', 'moveFrom', 'moveTo']) {
  const bytes = makeDocx(`<w:p>${run('See ')}<w:${change} w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${CHANGED_EQUATION}</w:${change}>${run(' first.')}</w:p><w:p>${run('Last')}</w:p>`);
  const shown = (session: Pick<ResidentEngineSession, 'storySegments'>) => session.storySegments('body').map(segment => segment.kind === 'embed' ? segment.embedKind : segment.kind);

  for (const shared of [false, true]) (shared ? test : alone)(`an equation in w:${change} is left out of a document opened ${shared ? 'together' : 'alone'} and stays in the file`, async () => {
    const { session, paragraph, body } = await opened(shared ? { collaboration: { clientId: 77 } } : ALONE, bytes);
    expect(shown(session)).not.toContain('math');
    session.insertText(paragraph(0), 'X');
    const xml = await body();
    expect(xml).toMatch(new RegExp(`<w:${change} [^>]*>(?:(?!</w:${change}>).)*<m:t>x</m:t>`));
    expect(xml.match(/<m:oMath\b/g)).toHaveLength(1);
  });

  test(`a document with an equation in w:${change} starts alike from its bytes and from its parsed form`, async () => {
    const [fromBytes, fromDocument] = [await createYrsSession({ clientId: 78 }), await createYrsSession({ clientId: 79 })];
    sessions.push(fromBytes, fromDocument);
    fromBytes.openDocx(bytes.slice(), true);
    documentToYrs(fromDocument, await parseDocx(bytes.slice().buffer, { preloadFonts: false }));
    expect(shown(fromDocument)).toEqual(shown(fromBytes));
  });
}

alone('a field in a link that one person deletes alone comes back for those who open the saved file together', async () => {
  const link = `<w:hyperlink w:anchor="a">${run('Look at ')}<w:fldSimple w:instr=" REF a ">${run('Chapter')}</w:fldSimple></w:hyperlink>`;
  const { session, paragraph, saved } = await opened(ALONE, makeDocx(`<w:p>${link}</w:p><w:p>${run('Last')}</w:p>`));
  const { length } = session.geometryReader.paragraphSpans('body')[0]!;
  session.deleteRange({ story: 'body', start: paragraph(0), end: { ...paragraph(0), offset: length } }, { name: 'Bea', date: '2026-02-02T00:00:00Z' });
  const together = await opened({ collaboration: { clientId: 76 } }, await saved());
  for (const { revisionId } of together.session.proposalEngine.listRevisions()) together.session.rejectChange({ revisionId });
  const xml = await together.body();
  expect(xml).toContain('Look at ');
  expect(xml).toContain('Chapter');
  expect(xml).not.toContain('<w:del');
});

const LINES: Record<string, (session: ResidentEngineSession) => void> = {
  ...Object.fromEntries([0, 1, 8, 20].map(count => [`${count} lines are added`, (session: ResidentEngineSession) => {
    for (let at = 0; at < count; at += 1) session.splitParagraph(endOf(session));
  }])),
  '20 lines are pasted': session => {
    const at = endOf(session);
    applyClipboardFragment(session, { story: 'body', start: at, end: at }, { paragraphs: Array.from({ length: 20 }, () => ({ text: 'Pasted' })) });
  },
  'the other lines are removed and 8 added': session => {
    const lines = session.paragraphs('body'), { paraId, text } = lines[0]!;
    if (lines.length > 1) session.deleteRange({ story: 'body', start: { paraId, offset: text.length }, end: endOf(session) });
    for (let at = 0; at < 8; at += 1) session.splitParagraph(endOf(session));
  },
};
const endOf = (session: ResidentEngineSession) => {
  const { paraId, text } = session.paragraphs('body').at(-1)!;
  return { story: 'body', paraId, offset: text.length };
};
for (const shared of [false, true]) for (const lines of [1, 2, 6]) for (const [name, edit] of Object.entries(LINES)) (shared ? test : alone)(`a deletion in an insertion stays when its line is typed in and cut after ${name}, in a document of ${lines} opened ${shared ? 'with others' : 'alone'}`, async () => {
  const content = change('ins', 7, 'Ada', `${run('new ')}${change('del', 8, 'Bob', run('kept'))}${run(' words')}`);
  const more = Array.from({ length: lines - 1 }, (_, at) => `<w:p>${run(`Line ${at}`)}</w:p>`).join('');
  const { session, paragraph, body } = await opened(shared ? { collaboration: { clientId: 77 } } : ALONE, makeDocx(`<w:p>${run('See ')}${content}${run(' first.')}</w:p>${more}`));
  edit(session);

  session.insertText({ ...paragraph(0), offset: 2 }, 'X');
  expect((await body()).match(/kept/g)).toHaveLength(1);
  session.splitParagraph({ ...paragraph(0), offset: 3 });
  const xml = await body();
  expect(xml.match(/kept/g)).toHaveLength(1);
  expect(xml).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*kept/);
});

const changed = (name: string, inner: string, id = 7, author = 'Ada') => `<w:${name} w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${inner}</w:${name}>`;
const EQUATION = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>kept</m:t></m:r></m:oMath>';
const STRUCK = changed('del', '<w:r><w:delText>kept</w:delText></w:r>', 8);
const LEFT_OUT: [name: string, content: string, inside: string[]][] = [
  ...['ins', 'del', 'moveFrom', 'moveTo'].map((name): [string, string, string[]] => [`an equation in w:${name}`, changed(name, EQUATION), [name]]),
  ['an equation between inserted words', changed('ins', `${run('new ')}${EQUATION}${run(' words')}`), ['ins']],
  ['a deletion in an insertion', changed('ins', `${run('new ')}${STRUCK}${run(' words')}`), ['ins', 'del']],
  ['an equation in an insertion in a link', `<w:hyperlink w:anchor="a">${changed('ins', `${run('new')}${EQUATION}`)}</w:hyperlink>`, ['ins', 'hyperlink']],
  ['an equation in a link', `<w:hyperlink w:anchor="a">${run('new')}${EQUATION}</w:hyperlink>`, ['hyperlink']],
  ['an equation beside a field in an insertion', changed('ins', `<w:fldSimple w:instr=" REF a ">${run('Chapter')}</w:fldSimple>${EQUATION}`), ['ins']],
];
for (const shared of [false, true]) for (const cell of [false, true]) for (const [name, content, inside] of LEFT_OUT) (shared ? test : alone)(`${name}, ${cell ? 'in a table cell' : 'in the text'}, stays while its line is edited ${shared ? 'together' : 'alone'}`, async () => {
  const line = `<w:p>${run('See ')}${content}${run(' first.')}</w:p>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${line}</w:tc></w:tr></w:tbl>`;
  const { session, body } = await opened(shared ? { collaboration: { clientId: 77 } } : ALONE, makeDocx(`${cell ? table : line}<w:p>${run('Last')}</w:p>`));
  const story = cell ? (session.tablePayload('body', 0) as { rows: { cells: { story: string }[] }[] }).rows[0]!.cells[0]!.story : 'body';
  const at = (offset: number) => ({ story, paraId: session.paragraphs(story)[0]!.paraId, offset });
  const words = (xml: string) => xml.replace(/<w:instrText.*?<\/w:instrText>|<[^>]+>/g, '');
  const was = words(line);
  const holds = async (expected: string) => {
    const xml = await body();
    expect(words(xml)).toBe(`${expected}Last`);
    for (const name of inside) expect(xml).toMatch(new RegExp(`<w:${name} [^>]*>(?:(?!</w:${name}>).)*kept`));
  };

  session.insertText(at(0), 'X');
  await holds(`X${was}`);
  session.undo();
  await holds(was);
  session.deleteRange({ story, start: at(3), end: { paraId: at(4).paraId, offset: 4 } });
  await holds(was.replace('See ', 'See'));
});

const pending = (xml: string) => /<w:del [^>]*>(?:(?!<\/w:del>).)*kept/.test(xml);
for (const decision of ['accept', 'reject'] as const) for (const reach of ['the whole text', 'its line', 'itself'] as const) alone(`a deletion in an insertion goes when ${reach} is ${decision}ed, and is back once that is undone`, async () => {
  const line = `${run('See ')}${changed('ins', `${run('new ')}${STRUCK}${run('words')}`)}${run(' and ')}${changed('ins', run('more'), 9)}`;
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  const end = session.paragraphs('body')[0]!.text.length;
  expect(pending(await body())).toBe(true);
  session[`${decision}Change`](reach === 'itself' ? { revisionId: '7' } : reach === 'its line' ? within(session, [0, 0], [0, end]) : everything(session));
  const xml = await body();
  expect(xml).not.toContain('kept');
  const more = reach === 'itself' || decision === 'accept' ? 'more' : '';
  expect(xml.replace(/<[^>]+>/g, '')).toBe(decision === 'accept' ? `See new words and ${more}Last` : `See  and ${more}Last`);
  session.undo();
  expect(pending(await body())).toBe(true);
});

alone('a deletion in a simple field stays while its line is edited, and goes once what the line showed is decided', async () => {
  const field = `<w:fldSimple w:instr=" DATE ">${run('1')}${STRUCK}</w:fldSimple>`;
  const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${changed('ins', run('new '))}${field}</w:p><w:p>${run('Last')}</w:p>`));
  session.insertText({ ...paragraph(0), offset: 0 }, 'X');
  expect(pending(await body())).toBe(true);
  session.acceptChange({ revisionId: '7' });
  expect(await body()).not.toContain('kept');
  session.undo();
  expect(pending(await body())).toBe(true);
});

for (const [tag, decision, stays] of [['ins', 'accept', true], ['ins', 'reject', false], ['del', 'accept', false], ['del', 'reject', true]] as const) alone(`an equation between words of w:${tag} ${stays ? 'stays with them, in no change,' : 'goes with them'} when all is ${decision}ed`, async () => {
  const word = (text: string) => tag === 'del' ? run(text).replaceAll('w:t', 'w:delText') : run(text);
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${changed(tag, `${word('new ')}${EQUATION}${word(' words')}`)}</w:p><w:p>${run('Last')}</w:p>`));
  session[`${decision}Change`](everything(session));
  const xml = await body();
  expect(xml.replace(/<[^>]+>/g, '')).toBe(stays ? 'See new kept wordsLast' : 'See Last');
  expect(xml).not.toMatch(/<w:(?:ins|del) /);
});

const ADDED = changed('ins', EQUATION, 9), BOBS = changed('ins', EQUATION, 9, 'Bob');
const HIDDEN: [name: string, content: string, decided: string][] = [
  ['an insertion', ADDED, 'open'],
  ['an insertion of somebody else', BOBS, 'open'],
  ['a deletion', changed('del', EQUATION, 9, 'Bob'), 'gone'],
  ['a deletion in an insertion', changed('ins', STRUCK, 9), 'gone'],
  ['a deletion in an insertion of somebody else', changed('ins', STRUCK, 9, 'Bob'), 'gone'],
];
const is = (expected: string, xml: string) => {
  expect(xml.match(/kept/g)?.length ?? 0).toBe(expected === 'gone' ? 0 : 1);
  const around = /<w:(ins|del|moveFrom|moveTo) [^>]*[^/]>(?:(?!<\/w:\1>).)*kept/.exec(xml);
  expect(around !== null).toBe(expected === 'open');
};
for (const [name, content, decided] of HIDDEN) {
  for (const decisions of [['accept', 'accept'], ['reject', 'reject'], ['accept', 'reject'], ['reject', 'accept']] as const) alone(`${name} nobody was shown is ${decided} after ${decisions.join(' and ')} of the changes in its line`, async () => {
    const line = `${run('See ')}${changed('ins', run('new'))}${content}${run(' and ')}${changed('ins', run('more'), 10)}`;
    const { session, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
    for (const [at, revisionId] of ['7', '10'].entries()) {
      is('open', (await body()).replaceAll(/<w:ins [^>]*w:id="(?:7|10)"[^>]*>/g, ''));
      session[`${decisions[at]!}Change`]({ revisionId });
    }
    is(decided, await body());
    session.undo();
    expect(await body()).toContain(content.slice(0, content.indexOf('>')));
  });

  const control = (inner: string) => `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const author = 'w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z"';
  for (const [place, properties, inner] of [
    ['inside a control', '', control(`${run('box ')}${changed('ins', run('new'))}`)],
    ['of the look of a word', '', `<w:r><w:rPr><w:b/><w:rPrChange ${author}><w:rPr/></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>`],
    ['of the look of its line', `<w:pPr><w:jc w:val="center"/><w:pPrChange ${author}><w:pPr/></w:pPrChange></w:pPr>`, ''],
    ['of its end', `<w:pPr><w:rPr><w:ins ${author}/></w:rPr></w:pPr>`, ''],
  ] as const) alone(`${name} nobody was shown stays until the change ${place} is decided, then it is ${decided}`, async () => {
    const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${properties}${run('See ')}${inner}${run(' and ')}${content}${run(' end')}</w:p><w:p>${run('Last')}</w:p>`));
    session.insertText(paragraph(0), 'X');
    is('open', await body());
    session.acceptChange(everything(session));
    is(decided, await body());

    const other = await opened(ALONE, makeDocx(`<w:p>${properties}${run('See ')}${inner}${changed('ins', run('more'), 10)}${content}${run(' end')}</w:p><w:p>${run('Last')}</w:p>`));
    other.session.rejectChange({ revisionId: '10' });
    is('open', await other.body());
    other.session.acceptChange({ revisionId: '7' });
    is(decided, await other.body());
  });
}

alone('a deletion in an insertion stays gone when words are deleted or struck after all was accepted', async () => {
  const line = `${run('See ')}${changed('ins', `${run('A')}${STRUCK}${run('B')}`)}${run(' and ')}${changed('ins', run('C'), 9)}${changed('ins', STRUCK, 11)}`;
  const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  const part = (from: number, to: number) => ({ story: 'body', start: { ...paragraph(0), offset: from }, end: { ...paragraph(0), offset: to } });
  session.insertText(paragraph(0), 'X');
  expect((await body()).match(/kept/g)).toHaveLength(2);
  session.undo();
  session.acceptChange(everything(session));
  session.deleteRange(part(11, 12));
  expect(await body()).not.toContain('kept');
  session.deleteRange(part(4, 5), { name: 'Ada', date: '2026-01-01T00:00:00Z' });
  expect(await body()).not.toContain('kept');
});

for (const [name, content, decided] of HIDDEN) alone(`${name} nobody was shown is ${decided} once a deletion beside it is rejected and the look of a word accepted`, async () => {
  const look = '<w:r><w:rPr><w:b/><w:rPrChange w:id="10" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>';
  const line = `${run('See ')}${changed('del', '<w:r><w:delText>old</w:delText></w:r>')}${content}${look}`;
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  session.rejectChange({ revisionId: '7' });
  is('open', await body());
  session.acceptChange({ revisionId: '10' });
  is(decided, await body());
});

for (const [tag, first, rest, expected] of [['ins', 'accept', 'reject', 'open'], ['ins', 'accept', 'accept', 'plain'], ['del', 'reject', 'accept', 'gone'], ['del', 'reject', 'reject', 'plain']] as const) alone(`an equation between words of w:${tag} is ${expected} after ${first} of those in front of it and ${rest} of the others`, async () => {
  const word = (text: string) => tag === 'del' ? run(text).replaceAll('w:t', 'w:delText') : run(text);
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${changed(tag, `${word('new')}${EQUATION}${word('words')}`)}</w:p><w:p>${run('Last')}</w:p>`));
  session[`${first}Change`](within(session, [0, 4], [0, 7]));
  is('open', await body());
  session[`${rest}Change`](everything(session));
  is(expected, await body());
});

for (const front of [true, false]) alone(`a deletion in an insertion stays while the words ${front ? 'behind' : 'in front of'} it are not decided`, async () => {
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${run('See ')}${changed('ins', `${run('new')}${STRUCK}${run('words')}`)}</w:p><w:p>${run('Last')}</w:p>`));
  for (const decision of ['accept', 'reject'] as const) {
    session[`${decision}Change`](within(session, [0, front ? 4 : 7], [0, front ? 7 : 12]));
    const xml = await body();
    expect(pending(xml)).toBe(true);
    expect(xml.match(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*kept/)).not.toBeNull();
    session.undo();
  }
  session.acceptChange(everything(session));
  expect(await body()).not.toContain('kept');
});

alone('an insertion nobody was shown never becomes text because rejected words beside it are deleted', async () => {
  const line = `${run('See ')}${changed('del', '<w:r><w:delText>old</w:delText></w:r>')}${BOBS}${run(' end')}`;
  const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  session.rejectChange(everything(session));
  session.deleteRange({ story: 'body', start: { ...paragraph(0), offset: 4 }, end: { ...paragraph(0), offset: 7 } });
  const xml = await body();
  expect(xml).not.toContain('old');
  is('open', xml);
});

alone('an equation in a deletion somebody rejects stays once when the same words are struck again', async () => {
  const word = (text: string) => run(text).replaceAll('w:t', 'w:delText');
  const line = `${run('See ')}${changed('del', `${word('old ')}${EQUATION}${word(' words')}`)}${run(' first.')}`;
  const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  session.rejectChange(everything(session));
  expect((await body()).match(/kept/g)).toHaveLength(1);
  const { paraId } = paragraph(0);
  session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 4 + 'old  words'.length } }, { name: 'Bob', date: '2026-01-02T00:00:00Z' });
  const xml = await body();
  expect(xml.match(/kept/g)).toHaveLength(1);
  expect(xml).toMatch(/<w:del [^>]*w:author="Bob"/);
});

alone('an insertion inside a deletion somebody rejects stays an insertion', async () => {
  const word = (text: string) => run(text).replaceAll('w:t', 'w:delText');
  const line = `${run('See ')}${changed('del', `${word('old ')}${changed('ins', word('kept'), 9, 'Bob')}`)}${run(' words')}`;
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  session.rejectChange(everything(session));
  expect(await body()).toMatch(/<w:ins [^>]*w:author="Bob"[^>]*><w:r><w:t[^>]*>kept/);
});

test('an equation in an insertion stays in a passage only some may edit when its line is edited in a shared document', async () => {
  const passage = `<w:permStart w:id="5" w:edGrp="everyone"/>${run('open ')}${changed('ins', `${run('new ')}${EQUATION}${run(' words')}`)}<w:permEnd w:id="5"/>`;
  const { session, body } = await opened({ collaboration: { clientId: 77 } }, makeDocx(`<w:p>${run('Locked ')}${passage}${run(' end')}</w:p><w:p>${run('Last')}</w:p>`));
  session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 9 }, 'X');
  expect((await body()).match(/Locked|<w:perm(?:Start|End)|opXen|<\/?w:ins\b|kept|words| end/g)).toEqual(['Locked', '<w:permStart', 'opXen', '<w:ins', 'kept', 'words', '</w:ins', '<w:permEnd', ' end']);
});

for (const shared of [false, true]) (shared ? test : alone)(`an equation in an insertion without an author stays while its line is edited ${shared ? 'together' : 'alone'}`, async () => {
  const line = `${run('See ')}<w:ins w:id="7" w:author=" ">${run('new ')}${EQUATION}</w:ins>${run(' words')}`;
  const { session, paragraph, body } = await opened(shared ? { collaboration: { clientId: 77 } } : ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  session.insertText(paragraph(0), 'X');
  expect(await body()).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*kept/);
});

alone('a deletion nobody was shown stays while a letter of the changes beside it is left', async () => {
  const line = `${run('See ')}${changed('ins', run('new'))}${changed('ins', STRUCK, 9)}${run(' words')}`;
  const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  const remove = (from: number, to: number) => session.deleteRange({ story: 'body', start: { ...paragraph(0), offset: from }, end: { ...paragraph(0), offset: to } });
  remove(4, 6);
  expect(pending(await body())).toBe(true);
  session.deleteRange({ story: 'body', start: { ...paragraph(0), offset: session.paragraphs('body')[0]!.text.length }, end: paragraph(1) });
  expect(session.paragraphs('body')).toHaveLength(1);
  expect(pending(await body())).toBe(true);
  remove(4, 5);
  expect(await body()).not.toContain('kept');
  session.undo();
  expect(pending(await body())).toBe(true);
});

/** The words between the markers of passages only some may edit. */
const editable = (xml: string) => {
  let [open, words] = [false, ''];
  for (const [tag, text] of xml.matchAll(/<w:perm(?:Start|End)\b[^>]*>|<[wm]:t(?: [^>]*)?>([^<]*)/g)) {
    if (text === undefined) open = tag.startsWith('<w:permStart');
    else if (open) words += text;
  }
  return words;
};
const PASSAGE = (words: string) => `<w:permStart w:id="5" w:edGrp="everyone"/>${words}<w:permEnd w:id="5"/>`;

alone('a line with a tracked change is written from what it shows where another line holds a passage only some may edit', async () => {
  const line = `${run('See ')}${changed('ins', `${run('new ')}${EQUATION}${run(' words')}`)}`;
  const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${run('Locked ')}${PASSAGE(run('mine'))}</w:p><w:p>${run('Middle')}</w:p><w:p>${line}</w:p>`));
  session.insertText({ ...paragraph(2), offset: 0 }, 'X');
  expect((await body()).match(/<w:perm(?:Start|End)|mine|XSee |new | words|kept/g)).toEqual(['<w:permStart', 'mine', '<w:permEnd', 'XSee ', 'new ', ' words']);
});

for (const way of ['alone', 'shared', 'in the library'] as const) for (const full of way === 'in the library' ? [false] : [false, true]) (way === 'alone' ? alone : test)(`a comment that ends in a link with an equation has one reference after Enter behind it, beside a passage only some may edit, ${way}${full ? ', written whole' : ''}`, async () => {
  const link = `<w:commentRangeStart w:id="0"/><w:hyperlink w:anchor="a">${run('one ')}${EQUATION}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>${run('two')}</w:hyperlink>`;
  const bytes = makeDocx(`<w:p>${run('Locked ')}${PASSAGE(run('mine'))}</w:p><w:p>${run('See ')}${link}${run(' end')}</w:p><w:p>${run('Last')}</w:p>`, comment(0, `<w:p>${run('Plain')}</w:p>`));
  let saved: Uint8Array;
  if (way === 'in the library') {
    const session = await createYrsSession({ clientId: 7 });
    sessions.push(session);
    session.openDocx(bytes.slice(), true);
    const { paraId, text } = session.paragraphs('body')[1]!;
    session.splitParagraph({ story: 'body', paraId, offset: text.indexOf('two') + 1 });
    saved = new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  } else {
    const session = await createResidentEngineSession(undefined, way === 'shared' ? 77 : undefined);
    sessions.push(session);
    const host = session.openSourceDocx(bytes.slice(), way === 'shared' ? { collaboration: { clientId: 77 } } as Options : ALONE as Options);
    const { paraId, text } = session.paragraphs('body')[1]!;
    session.splitParagraph({ story: 'body', paraId, offset: text.indexOf('two') + 1 });
    const comments = (await parseDocx(bytes.slice().buffer, { preloadFonts: false })).package.document.comments ?? [];
    saved = new Uint8Array(await session.save(bytes.slice(), host, undefined, comments, { full }));
  }
  const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']);
  expect(xml.match(/<w:commentReference /g)).toHaveLength(1);
  expect(xml.match(/<w:commentRange(?:Start|End) /g)).toHaveLength(2);
  expect(xml.replace(/<[^>]+>/g, '')).toMatch(/^Locked mineSee one (?:kept)?two endLast$/);
  expect(commentsOf(saved)).toContain('Plain');
});
const UNREAD = `<w:hyperlink w:anchor="a">${change('ins', 7, 'Ada', `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>${run('jkl')}`)}</w:hyperlink>`;
for (const [place, line] of [['ahead of', `${UNREAD}${PASSAGE(run('bcdefgh'))}${run('i')}`], ['behind', `${run('a')}${PASSAGE(run('bcdefgh'))}${UNREAD}`]] as const) test(`words nobody is shown ${place} a passage only some may edit stay out of it when it is split after 8 lines are added, in a shared document`, async () => {
  const { session, paragraph, body } = await opened({ collaboration: { clientId: 77 } }, makeDocx(`<w:p>${run('First')}</w:p><w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
  LINES['8 lines are added']!(session);
  session.splitParagraph({ ...paragraph(1), offset: 4 });
  const words = editable(await body());
  expect(words).toContain('bcdefgh');
  expect(words).not.toMatch(/[jkl]/);
});

for (const shared of [false, true]) for (const [act, first, line, edit] of [
  ['split', 'First', `${run('a')}${PASSAGE(run('bcde') + run('fgh'))}${run('i')}`, [[1, 5, 1, 5, '|']]],
  ['joined to the next', 'First', `${PASSAGE(change('ins', 9, 'Bob', run('abc')) + run('def'))}${run('i')}`, [[2, 0, 2, 0, 'z'], [1, -1, 2, 0, '']]],
  ['joined to the one ahead', 'Firsts', `${PASSAGE(run('efgh'))}${run('i')}`, [[0, -2, 1, 0, '']]],
] as const) (shared ? test : alone)(`a locked letter between a passage and an equation in a link stays locked when its line is ${act} ${shared ? 'together' : 'alone'}`, async () => {
  const { session, body } = await opened(shared ? { collaboration: { clientId: 77 } } : ALONE, makeDocx(`<w:p>${run(first)}</w:p><w:p>${line}${UNREAD}</w:p><w:p>${run('Last')}</w:p>`));
  for (const [from, start, to, end, typed] of edit) {
    const at = (line: number, offset: number) => {
      const { paraId, text } = session.paragraphs('body')[line]!;
      return { paraId, offset: offset < 0 ? text.length + 1 + offset : offset };
    };
    if (typed === '|') session.splitParagraph({ story: 'body', ...at(from, start) });
    else if (typed) session.insertText({ story: 'body', ...at(from, start) }, typed);
    else session.deleteRange({ story: 'body', start: at(from, start), end: at(to, end) });
  }
  expect(editable(await body())).not.toContain('i');
});

test('a passage only some may edit in a comment leaves the text of a shared document as it is', async () => {
  const content = change('ins', 7, 'Ada', `${run('new ')}${change('del', 8, 'Bob', run('kept'))}${run(' words')}`);
  const { session, paragraph, body } = await opened({ collaboration: { clientId: 77 } }, makeDocx(`<w:p>${anchor(0, 'See ')}${content}</w:p>`, comment(0, `<w:p>${PASSAGE(run('Note'))}</w:p>`)));
  LINES['8 lines are added']!(session);
  session.insertText({ ...paragraph(0), offset: 2 }, 'X');
  expect((await body()).match(/kept/g)).toHaveLength(1);
});

alone('a page break in front of a link that holds an insertion stays when its line is edited', async () => {
  const added = change('ins', 7, 'Ada', run('two'));
  const link = (content: string) => `<w:hyperlink w:anchor="a">${content}</w:hyperlink>`;
  for (const line of [`${MARK}${link(`${run('one ')}${added}`)}${run('tail')}`, `${MARK}${link(added)}${run('tail')}`]) {
    const { session, paragraph, body } = await opened(ALONE, makeDocx(`<w:p>${line}</w:p><w:p>${run('Last')}</w:p>`));
    const { length } = session.geometryReader.paragraphSpans('body')[0]!;
    session.insertText({ ...paragraph(0), offset: length }, 'X');
    const xml = await body();
    expect(xml.split('w:type="page"')).toHaveLength(2);
    expect(xml.indexOf('w:type="page"') < xml.indexOf('tail')).toBe(true);
  }
});

alone('a page break outside every change stays when one of two changes in its line is resolved', async () => {
  const link = change('del', 7, 'Ada', '<w:hyperlink w:anchor="a"><w:r><w:delText>old</w:delText></w:r></w:hyperlink>');
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${MARK}${link}${change('ins', 8, 'Bea', `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`)}</w:p><w:p>${run('Last')}</w:p>`));
  session.acceptChange({ revisionId: '7' });
  const xml = await body();
  expect(xml.split('w:type="page"')).toHaveLength(2);
  expect(xml).not.toContain('old');
  expect(xml).toContain('PAGE');
});

for (const [who, options] of [['alone', ALONE], ['with others', { collaboration: { clientId: 77 } }]] as const) {
  alone(`a page break in front of a control stays when the only field in it is rejected, opened ${who}`, async () => {
    const control = `<w:sdt><w:sdtContent>${change('ins', 8, 'Bea', `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`)}</w:sdtContent></w:sdt>`;
    const { session, body } = await opened(options, makeDocx(`<w:p>${run('First')}</w:p><w:p>${MARK}${control}</w:p>`));
    // With others the break is held where earlier versions look for it: behind its paragraph, not as the paragraph's flag.
    expect(held(session)).toBe(1);
    expect(session.storySegments('body').some(segment => segment.kind === 'embed' && segment.embedKind === 'pageBreak')).toBe(who === 'with others');
    session.rejectChange({ revisionId: '8' });
    const xml = await body();
    expect(xml.split('w:type="page"')).toHaveLength(2);
    expect(xml).not.toContain('PAGE');
  });
}

alone('a page break of a change that stands elsewhere stays when another of the same person and time is resolved', async () => {
  const field = '<w:fldSimple w:instr=" PAGE "><w:r><w:delText>7</w:delText></w:r></w:fldSimple>';
  const { session, body } = await opened(ALONE, makeDocx(`<w:p>${change('del', 7, 'Ada', MARK)}${change('del', 8, 'Ada', field)}</w:p>` +
    `<w:p>${run('Kept ')}${change('del', 7, 'Ada', '<w:r><w:delText>tail</w:delText></w:r>')}</w:p><w:p>${run('Last')}</w:p>`));
  session.acceptChange({ revisionId: '8' });
  expect(await body()).toContain('w:type="page"');
  session.acceptChange({ revisionId: '7' });
  expect(await body()).not.toContain('w:type="page"');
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
