import { afterEach, beforeAll, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { equationRefusal } from './equationRefusal';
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

type Options = Parameters<ResidentEngineSession['openSourceDocx']>[1] & { collaboration?: { clientId: number; initialUpdate?: Uint8Array }; fieldsInChanges?: boolean };

/** Opens a file as the editor does, for several people or for one. */
async function opened(bytes: Uint8Array, shared: boolean, from?: ResidentEngineSession) {
  const clientId = from ? 78 : 77, initialUpdate = from?.encodeState();
  const session = await createResidentEngineSession(undefined, shared ? clientId : undefined);
  sessions.push(session);
  const host = session.openSourceDocx(bytes.slice(), (shared ? { collaboration: { clientId, initialUpdate }, initialUpdate } : { fieldsInChanges: true }) as Options);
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

// Words Ada inserted around an equation that a shared document does not show. What is put beside it is no reason to lose or move it.
const UNSEEN = `<w:p>${run('See ')}<w:ins w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${run('new ')}${inline(r('kept'))}${run(' words')}</w:ins>${run(' first.')}</w:p><w:p>${run('Last')}</w:p>`;
const PUT = {
  equation: (session: ResidentEngineSession, range: Parameters<ResidentEngineSession['insertEquation']>[0], by?: typeof ADA) => session.insertEquation(range, inline(r('put')), by),
  shape: (session: ResidentEngineSession, range: Parameters<ResidentEngineSession['insertShape']>[0], by?: typeof ADA) => session.insertShape(range, { preset: 'rect', width: 914400, height: 457200 }, by),
};
/** The lines of a file: `*` for what was put there, `+*` where it is suggested, and what is inserted in parentheses. */
const drawn = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).replace(/^.*?<w:body>/s, '')
  .replace(/<m:oMath\b(?:(?!<\/m:oMath>).)*put(?:(?!<\/m:oMath>).)*<\/m:oMath>/gs, (omml) => omml.includes('<w:ins ') ? '+*' : '*')
  .replace(/<mc:AlternateContent>.*?<\/mc:AlternateContent>|<w:drawing>.*?<\/w:drawing>/gs, '*')
  .replace(/<w:ins [^>]*>(?:<w:r>)?\*(?:<\/w:r>)?<\/w:ins>/g, '+*')
  .replace(/<w:ins [^>]*[^/]>/g, '(').replace(/<\/w:ins>/g, ')').replace(/<\/w:p>/g, '|').replace(/<[^>]*>/g, '').replaceAll(')(', '');
const BESIDE: [name: string, from: number, to: number, then: (session: ResidentEngineSession, at: (offset: number) => { story: string; paraId: string; offset: number }) => void][] = [
  ['at its place', 8, 8, () => {}],
  ['over the words in front of it', 4, 8, () => {}],
  ['at its place, with a letter typed on both sides', 8, 8, (session, at) => { session.insertText(at(9), 'z'); session.insertText(at(8), 'y'); }],
  ['at its place, with the line broken in front', 8, 8, (session, at) => { session.splitParagraph(at(8)); }],
  ['at its place, with the line broken behind', 8, 8, (session, at) => { session.splitParagraph(at(9)); }],
];
for (const by of [undefined, { name: 'Ben', date: '2026-02-01T00:00:00Z' }]) for (const [name, from, to, then] of BESIDE) for (const full of [false, true]) test(`an equation ${by ? 'suggested' : 'put'} ${name} leaves an equation nobody is shown as a shape there does, ${full ? 'saved whole' : 'saved'}`, async () => {
  const lines = async (put: keyof typeof PUT) => {
    const { session, save } = await opened(makeDocx(UNSEEN), true), { paraId } = session.paragraphs('body')[0]!;
    const at = (offset: number) => ({ story: 'body', paraId, offset });
    PUT[put](session, { story: 'body', start: at(from), end: at(to) }, by);
    then(session, at);
    return drawn(await save(full));
  };
  const [equation, shape] = [await lines('equation'), await lines('shape')];
  expect(equation).toBe(shape);
  expect(equation.match(/\*/g)).toHaveLength(1);
  expect(equation).toEndWith(' words) first.|Last|');
  // A whole save of a shared document can leave it out, beside a shape as well.
  if (!full) expect(equation).toContain('kept');
}, 30_000);

// Characters XML allows nowhere, as they are and by their number. A part that holds one of them is no XML any more.
const FORBIDDEN = ['\u0001', '&#1;', '\uFFFE', '&#xFFFE;'];
const WHERE: Record<string, (mark: string) => string> = {
  'the sign of an accent': (mark) => inline(`<m:acc><m:accPr><m:chr m:val="${mark}"/></m:accPr><m:e>${r('x')}</m:e></m:acc>`),
  'the name of a font': (mark) => inline(`<m:r><w:rPr><w:rFonts w:ascii="A${mark}"/></w:rPr><m:t>x</m:t></m:r>`),
  'its text': (mark) => inline(r(`x${mark}`)),
};
const isXml = (bytes: Uint8Array) => !/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]|&#(?:1|xFFFE);/iu.test(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']));
const refusal = (put: () => unknown): string | null => {
  try { put(); } catch (error) { return equationRefusal(error); }
  return null;
};
for (const [where, omml] of Object.entries(WHERE)) for (const mark of FORBIDDEN) {
  const name = `${where} (${mark.startsWith('&') ? mark : `U+${mark.codePointAt(0)!.toString(16)}`})`;
  test(`an equation with a character XML forbids in ${name} is refused`, async () => {
    const { session, save } = await opened(makeDocx(words), false), { paraId } = session.paragraphs('body')[0]!;
    const at = { paraId, offset: 4 };
    expect(refusal(() => session.insertEquation({ story: 'body', start: at, end: at }, omml(mark)))).toMatch(/^invalid equation: /);
    expect(equations(await save(false))).toEqual([]);
  });

  for (const full of [false, true]) test(`an equation another program shared with a character XML forbids in ${name} leaves a file that is XML, ${full ? 'saved whole' : 'saved'}`, async () => {
    const bytes = makeDocx(words), colleague = await opened(bytes, true);
    colleague.session.applyRawOps('body', [{ op: 'insertEmbed', index: 4, kind: 'math', payload: { display: 'inline', ommlXml: omml(mark), plainText: 'x' } }]);
    for (const { save } of [colleague, await opened(bytes, true, colleague.session)]) {
      const saved = await save(full);
      expect(isXml(saved)).toBe(true);
      expect(letters(saved)).toEqual(['x']);
    }
  }, 30_000);
}

test('half a pair of characters in an equation leaves a file that is XML', async () => {
  const { session, save } = await opened(makeDocx(words), false), { paraId } = session.paragraphs('body')[0]!;
  const at = { paraId, offset: 4 };
  session.insertEquation({ story: 'body', start: at, end: at }, inline(r('x\uD800')));
  const saved = await save(false);
  expect(isXml(saved)).toBe(true);
  expect(letters(saved)).toEqual(['x\uFFFD']);
  expect(() => session.applyRawOps('body', [{ op: 'insertEmbed', index: 4, kind: 'math', payload: { display: 'inline', ommlXml: inline(r('x\uD800')), plainText: 'x' } }])).toThrow();
});
