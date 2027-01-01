import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NAMES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}"`;
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const LINES = 40;
const EDITED = 30;
const WORDS = 'no no no no';
const sessions: YrsSession[] = [];
let clients = 100;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const PLACES = { body: 'word/document.xml', 'a table cell': 'word/document.xml', 'a header': 'word/header1.xml', 'a footnote': 'word/footnotes.xml' };
type Place = keyof typeof PLACES;
const paraId = (place: Place, at: number) => (0x1000 * (Object.keys(PLACES).indexOf(place) + 1) + at).toString(16).toUpperCase().padStart(8, '0');
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const linesOf = (place: Place, content = text(WORDS)) =>
  Array.from({ length: LINES }, (_, at) => `<w:p w14:paraId="${paraId(place, at)}">${content}</w:p>`).join('');

function docx(body = linesOf('body')): Uint8Array {
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${linesOf('a table cell')}</w:tc></w:tr></w:tbl>`;
  const note = '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>';
  const separator = (id: number, kind: string) => `<w:footnote w:type="${kind}" w:id="${id}"><w:p><w:r><w:${kind}/></w:r></w:p></w:footnote>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${OFFICE}.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="${OFFICE}.footnotes+xml"/></Types>`],
    ['_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`],
    ['word/header1.xml', `<w:hdr ${NAMES}>${linesOf('a header')}</w:hdr>`],
    ['word/footnotes.xml', `<w:footnotes ${NAMES}>${separator(-1, 'separator')}${separator(0, 'continuationSeparator')}<w:footnote w:id="1">${linesOf('a footnote')}</w:footnote></w:footnotes>`],
    ['word/document.xml', `<w:document ${NAMES}><w:body>${body}${table}${note}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr></w:body></w:document>`],
  ].map(([name, content]) => [name!, toBytes(content!)]))));
}

async function open(source: Uint8Array, from?: YrsSession): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clients += 1) });
  sessions.push(session);
  session.openDocx(source, !from);
  if (from) session.loadState(from.encodeState());
  return session;
}
const send = (from: YrsSession, to: YrsSession) => to.applyUpdate(from.encodeStateAsUpdate(to.encodeStateVector()));
const at = (session: YrsSession, place: Place, line: number, offset: number) => {
  const id = paraId(place, line);
  const story = session.storyIds().find(story => session.paragraphs(story).some(paragraph => paragraph.paraId === id))!;
  return { story, paraId: id, offset };
};
const save = async (session: YrsSession) => new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
const shown = (bytes: Uint8Array, place: Place) => {
  const xml = new TextDecoder().decode(unzipContainer(bytes)[PLACES[place]]);
  return Array.from({ length: LINES }, (_, line) => {
    const [, content] = new RegExp(`<w:p [^>]*w14:paraId="${paraId(place, line)}"[^>]*>(.*?)</w:p>`).exec(xml)!;
    return content!.replace(/<w:delText\b.*?<\/w:delText>|<[^>]*>/g, '');
  });
};

type Visit = (colleague: YrsSession, place: Place) => void;
const last = LINES - 1;
const ending = (lines: string[], line: string) => [...lines.slice(0, last), line];
const LIMIT = 60_000;
const letter = (...offsets: number[]): Visit => (colleague, place) => {
  for (const offset of offsets) colleague.insertText(at(colleague, place, last, offset), 'Z');
};
const VISITS: Array<[string, Visit[], string]> = [
  ['one letter', [letter(0)], `Z${WORDS}`],
  ['two letters', [(colleague, place) => void colleague.insertText(at(colleague, place, last, 0), 'ZZ')], `ZZ${WORDS}`],
  ['two letters apart', [letter(5, 0)], `Z${WORDS.slice(0, 5)}Z${WORDS.slice(5)}`],
  ['one letter and took it back', [(colleague, place) => {
    letter(0)(colleague, place);
    const start = at(colleague, place, last, 0);
    colleague.deleteRange({ story: start.story, start: { paraId: start.paraId, offset: 0 }, end: { paraId: start.paraId, offset: 1 } });
  }], WORDS],
  ['nothing', [() => {}], WORDS],
  ['one letter each, five of them', Array.from({ length: 5 }, () => letter(0)), `ZZZZZ${WORDS}`],
];

async function expectSaved(session: YrsSession, others: YrsSession[], place: Place, whole: string[]) {
  for (const time of ['first', 'second']) expect(shown(await save(session), place), time).toEqual(whole);
  for (const other of others) {
    send(session, other);
    expect(shown(await save(other), place), 'from the other side').toEqual(whole);
  }
  expect(shown(await save(await open(await save(session))), place), 'opened again').toEqual(whole);
}

describe('a save after many lines of the same words were edited', () => {
  for (const place of Object.keys(PLACES) as Place[]) {
    for (const [name, visits, line] of place === 'body' ? VISITS : VISITS.slice(0, 3)) {
      test(`in ${place}, where a colleague typed ${name}`, async () => {
        const source = docx();
        const session = await open(source);
        const colleagues: YrsSession[] = [];
        for (const visit of visits) {
          const colleague = await open(source, session);
          visit(colleague, place);
          send(colleague, session);
          colleagues.push(colleague);
        }
        for (let edited = 0; edited < EDITED; edited += 1) {
          for (const offset of [6, 3]) session.insertText(at(session, place, edited, offset), 'no ');
        }
        const whole = Array.from({ length: LINES }, (_, line) => line < EDITED ? `no no ${WORDS}` : WORDS);
        await expectSaved(session, colleagues, place, ending(whole, line));
      }, LIMIT);
    }
  }

  test('by a colleague who typed one letter and left', async () => {
    const source = docx();
    const session = await open(source);
    const colleague = await open(source, session);
    letter(0)(colleague, 'body');
    send(colleague, session);
    sessions.splice(sessions.indexOf(colleague), 1)[0]!.destroy();
    for (let edited = 0; edited < EDITED; edited += 1) session.insertText(at(session, 'body', edited, 3), 'no ');
    const whole = Array.from({ length: LINES }, (_, line) => line < EDITED ? `no ${WORDS}` : WORDS);
    await expectSaved(session, [], 'body', ending(whole, `Z${WORDS}`));
  }, LIMIT);
});

for (const decision of ['accept', 'reject'] as const) {
  test(`a save after ${decision} all where a colleague typed one letter`, async () => {
    const change = (tag: string, inner: string) => `<w:${tag} w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${inner}</w:${tag}>`;
    const content = `${text('no ')}${change('ins', text('new '))}${text('no ')}${change('del', '<w:r><w:delText xml:space="preserve">old </w:delText></w:r>')}${text('no')}`;
    const source = docx(linesOf('body', content));
    const session = await open(source);
    const colleague = await open(source, session);
    letter(0)(colleague, 'body');
    send(colleague, session);
    for (let edited = 0; edited < EDITED; edited += 1) session.insertText(at(session, 'body', edited, 3), 'no ');
    for (let change = session.listRevisions()[0]; change; change = session.listRevisions()[0]) {
      session[`${decision}Change`]({ revisionId: change.revisionId });
    }
    const line = decision === 'accept' ? 'no new no no' : 'no no old no';
    const whole = Array.from({ length: LINES }, (_, at) => at < EDITED ? `no ${line}` : line);
    await expectSaved(session, [colleague], 'body', ending(whole, `Z${line}`));
  }, LIMIT);
}
