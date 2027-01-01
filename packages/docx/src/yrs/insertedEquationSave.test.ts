import { afterEach, beforeAll, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';

const sessions: { destroy(): void }[] = [];
beforeAll(async () => { await openCommandEngine(); }, 30_000);
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });
afterEach(closeCommandEngines);

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const r = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const inline = (content: string) => `<m:oMath ${M}>${content}</m:oMath>`;
const FRACTION = `<m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`;
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const words = `<w:p>${run('See here.')}</w:p>`;
const beside = `<w:p>${run('See ')}${inline(r('old'))}${run(' here.')}</w:p>`;

async function opened(bytes: Uint8Array, shared: boolean, from?: ResidentEngineSession) {
  const clientId = from ? 78 : 77, initialUpdate = from?.encodeState();
  const session = await createResidentEngineSession(undefined, shared ? clientId : undefined);
  sessions.push(session);
  const host = session.openSourceDocx(bytes.slice(), (shared ? { collaboration: { clientId, initialUpdate }, initialUpdate } : {}) as Parameters<ResidentEngineSession['openSourceDocx']>[1]);
  const save = async (full: boolean) => new Uint8Array(await session.save(bytes.slice(), host, undefined, [], { full }));
  return { session, save };
}
/** The equations of a saved file, in order. */
const equations = (bytes: Uint8Array): string[] =>
  new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).match(/<m:oMathPara[ >].*?<\/m:oMathPara>|<m:oMath[ >].*?<\/m:oMath>/gs) ?? [];

/** Where an equation is put: the body of the file, the story, the letters it takes the place of, and the equations there were. */
const PLACES: [name: string, body: string, cell: boolean, from: number, to: number, before: string[], behind: string[]][] = [
  ['between two words', words, false, 4, 4, [], []],
  ['over a word', words, false, 4, 8, [], []],
  ['at the start of the line', words, false, 0, 0, [], []],
  ['at the end of the line', words, false, 9, 9, [], []],
  ['behind another equation', beside, false, 5, 5, [inline(r('old'))], []],
  ['in front of another equation', beside, false, 4, 4, [], [inline(r('old'))]],
  ['over another equation', beside, false, 4, 5, [], []],
  ['in a table cell', `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${words}</w:tc></w:tr></w:tbl><w:p/>`, true, 4, 4, [], []],
];
for (const shared of [false, true]) for (const [name, body, cell, from, to, before, behind] of PLACES) for (const [form, omml] of [
  ['an equation', inline(FRACTION)], ['a display equation', `<m:oMathPara ${M}><m:oMath>${FRACTION}</m:oMath></m:oMathPara>`],
] as const) test(`${form} inserted ${name} is in the file ${shared ? 'of both people' : 'when it is saved alone'}, and stays when its line is edited after opening it again`, async () => {
  const bytes = makeDocx(body), wanted = [...before, omml, ...behind];
  const place = (session: ResidentEngineSession) => {
    const story = cell ? session.geometryReader.storyIds().find((id) => id.startsWith('body:'))! : 'body';
    return { story, paraId: session.paragraphs(story)[0]!.paraId };
  };
  const first = await opened(bytes, shared), { story, paraId } = place(first.session);
  first.session.insertEquation({ story, start: { paraId, offset: from }, end: { paraId, offset: to } }, omml);
  const people = shared ? [first, await opened(bytes, true, first.session)] : [first];
  for (const { save } of people) for (const full of [false, true]) {
    const saved = await save(full);
    expect(equations(saved)).toEqual(wanted);
    const again = await opened(saved, shared), at = place(again.session);
    again.session.insertText({ ...at, offset: 1 }, 'x');
    expect(equations(await again.save(false))).toEqual(wanted);
  }
}, 30_000);

const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const letters = (bytes: Uint8Array) => equations(bytes).map((omml) => omml.replace(/<[^>]*>/g, ''));
const listed = (session: ResidentEngineSession) => (session.proposalEngine.listRevisions() as unknown as { revisionId: string; author: string; kind: string; preview: string }[]);
const CELL = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${words}</w:tc></w:tr></w:tbl><w:p/>`;
for (const shared of [false, true]) for (const [place, body] of [['a line', words], ['a table cell', CELL]] as const) for (const full of [false, true])
  for (const [act, left, text] of [['acceptChange', ['ab'], 'See '], ['rejectChange', [], 'See here.']] as const) test(`an equation suggested over a word in ${place} is listed with its letters, and ${act === 'acceptChange' ? 'stays when it is accepted' : 'goes when it is rejected'}, at once and after ${full ? 'a whole' : 'a quick'} save, ${shared ? 'together' : 'alone'}`, async () => {
    const first = await opened(makeDocx(body), shared), story = place === 'a line' ? 'body' : first.session.geometryReader.storyIds().find((id) => id.startsWith('body:'))!;
    const { paraId } = first.session.paragraphs(story)[0]!;
    first.session.insertEquation({ story, start: { paraId, offset: 4 }, end: { paraId, offset: 9 } }, inline(FRACTION), ADA);
    const again = await opened(await first.save(full), shared);
    for (const { session, save } of [again, first]) {
      expect(listed(session).map(({ author, kind, preview }) => [author, kind, preview])).toEqual([['Ada', 'deletion', 'here.'], ['Ada', 'insertion', 'ab']]);
      for (let [next] = listed(session); next; [next] = listed(session)) session[act]({ revisionId: next.revisionId });
      const saved = await save(full);
      expect(letters(saved)).toEqual([...left]);
      expect(new TextDecoder().decode(unzipContainer(saved)['word/document.xml'])).not.toMatch(/<w:(ins|del) /);
      expect(session.storySegments(story).map((segment) => segment.kind === 'text' ? segment.text : '').join('')).toBe(text);
    }
  }, 30_000);
