import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { unzipContainer, preloadOpcWasm } from '../wasm/opc';
import { preloadEditWasm } from '../wasm/edit';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';

const sessions: { destroy(): void }[] = [];
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  await openCommandEngine();
}, 30_000);
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });
afterEach(closeCommandEngines);

// A change in an equation as Word writes it: in each run and in the properties of each object. 'A' is inserted by Ada, 'L' by her three days later, 'B' by Ben, 'b' struck by Ben.
type Mark = '' | 'A' | 'L' | 'B' | 'b';
let id = 10;
const marked = (mark: Mark, inner: string) => {
  const tag = mark === 'b' ? 'del' : 'ins';
  return mark ? `<w:${tag} w:id="${id += 1}" w:author="${mark === 'A' || mark === 'L' ? 'Ada' : 'Ben'}" w:date="2026-01-0${mark === 'A' ? 1 : mark === 'L' ? 4 : 2}T10:00:00Z">${inner}</w:${tag}>` : inner;
};
const LOOK = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>';
const r = (mark: Mark, text: string, style = '') => `<m:r>${marked(mark, `${style && `<m:rPr><m:sty m:val="${style}"/></m:rPr>`}${LOOK}<m:t>${text}</m:t>`)}</m:r>`;
const object = (mark: Mark, name: string, content: string, first = '') => `<m:${name}><m:${name}Pr>${first}<m:ctrlPr>${marked(mark, LOOK)}</m:ctrlPr></m:${name}Pr>${content}</m:${name}>`;
const e = (content: string) => `<m:e>${content}</m:e>`;
const fraction = (mark: Mark, top: string, bottom: string) => object(mark, 'f', `<m:num>${top}</m:num><m:den>${bottom}</m:den>`);
const root = (mark: Mark, content: string) => object(mark, 'rad', `<m:deg/>${e(content)}`, '<m:degHide m:val="1"/>');
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const equation = (content: string) => `<m:oMath ${M}>${content}</m:oMath>`;
const words = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

/** The first line: an equation in parentheses, its objects by name, each change with its author's letter. */
const view = (xml: string) => xml.slice(xml.indexOf('<w:body>')).split('</w:p>')[0]!
  .replace(/<w:(ins|del) [^>]*w:author="(Ada|Ben)"[^>]*>/g, (_, tag, author) => `{${author === 'Ada' ? 'A' : tag === 'ins' ? 'B' : 'b'} `).replace(/<\/w:(ins|del)>/g, '}')
  .replace(/<(\/?)m:(oMath|f|rad|nary|d|m|sSup|sSub|func|acc|limLow|eqArr)(?: [^>]*)?>/g, (_, end, name) => end ? name === 'oMath' ? ')' : ']' : name === 'oMath' ? '(' : `${name}[`).replace(/<[^>]*>/g, '');

const OBJECTS: [string, (mark: Mark) => string, string][] = [
  ['a letter', mark => r(mark, 'h'), 'h'], ['an upright letter', mark => r(mark, 'h', 'p'), 'h'], ['a bold letter', mark => r(mark, 'h', 'b'), 'h'],
  ['a sum', mark => object(mark, 'nary', `<m:sub>${r(mark, 'i')}</m:sub><m:sup>${r(mark, 'n')}</m:sup>${e(r(mark, 'k'))}`, '<m:chr m:val="∑"/>'), 'nary[ink]'], ['brackets', mark => object(mark, 'd', e(r(mark, 'a'))), 'd[a]'],
  ['a matrix', mark => object(mark, 'm', `<m:mr>${e(r(mark, 'a'))}${e(r(mark, 'b'))}</m:mr>`), 'm[ab]'], ['a power', mark => object(mark, 'sSup', `${e(r(mark, 'x'))}<m:sup>${r(mark, '2')}</m:sup>`), 'sSup[x2]'],
  ['a function', mark => object(mark, 'func', `<m:fName>${r(mark, 'sin', 'p')}</m:fName>${e(r(mark, 'x'))}`), 'func[sinx]'], ['a hat', mark => object(mark, 'acc', e(r(mark, 'x'))), 'acc[x]'],
  ['a limit', mark => object(mark, 'limLow', `${e(r(mark, 'lim', 'p'))}<m:lim>${r(mark, 'n')}</m:lim>`), 'limLow[limn]'], ['an array', mark => object(mark, 'eqArr', e(r(mark, 'a')) + e(r(mark, 'b'))), 'eqArr[ab]'],
  ['a fraction', mark => fraction(mark, r(mark, 'p'), r(mark, 'q')), 'f[pq]'], ['a root and a letter', mark => root(mark, r(mark, 'r')) + r(mark, 's'), 'rad[r]s'],
];
/** What Word lists, and what it leaves when all changes are accepted or rejected, or only those of one person. `=`: the line as it was. */
type Row = [name: string, content: string, listed: string[], acceptAll: string, rejectAll: string, acceptAda: string, rejectAda: string, rejectBen: string];
const letters = (plain: string) => plain.replace(/\w+\[|\]/g, '');
const ROWS: Row[] = [
  ...OBJECTS.map(([name, make, plain]): Row => [`${name}, inserted`, make('A'), [letters(plain)], `(${plain})`, '', `(${plain})`, '', '=']),
  ...OBJECTS.map(([name, make, plain]): Row => [`${name}, struck`, make('b'), [letters(plain)], '', `(${plain})`, '=', '=', `(${plain})`]),
  ['a fraction without a change', fraction('', r('', 'p'), r('', 'q')), [], '=', '=', '=', '=', '='],
  ['letters inserted behind an old one', r('', 'k') + r('A', '+m'), ['+m'], '(k+m)', '(k)', '(k+m)', '(k)', '='],
  ['letters struck behind an old one', r('', 'k') + r('b', '+m'), ['+m'], '(k)', '(k+m)', '=', '=', '(k+m)'],
  ['a letter struck and another inserted', r('b', 'k') + r('A', 'm'), ['k', 'm'], '(m)', '(k)', '({b k}m)', '({b k})', '(k{A m})'],
  ['letters of two people', r('A', 'k') + r('B', 'm'), ['k', 'm'], '(km)', '', '(k{B m})', '({B m})', '({A k})'],
  ['a root put around an old letter', r('', 'k') + root('A', r('', 'r')), ['r'], '(krad[r])', '(k)', '(krad[r])', '(k)', '='],
  ['an old letter put into a new fraction', fraction('A', r('', 'p'), r('A', 'q')), ['pq'], '(f[pq])', '', '(f[pq])', '', '='],
  ['a root struck around an old letter', r('', 'k') + root('b', r('', 'r')), ['r'], '(k)', '(krad[r])', '=', '=', '(krad[r])'],
  ['letters of two people under the root of one', root('A', r('A', 'r') + r('B', 's')), ['rs'], '(rad[rs])', '', '(rad[r{B s}])', '', '='],
  ['letters inserted into an index that has no change', `<m:sSub><m:sSubPr><m:ctrlPr>${LOOK}</m:ctrlPr></m:sSubPr>${e(r('A', 'x'))}<m:sub>${r('A', '1')}</m:sub></m:sSub>`, ['x', '1'], '(sSub[x1])', '(sSub[])', '(sSub[x1])', '(sSub[])', '='],
  ['letters inserted at two places', r('', 'a+') + r('A', '2') + r('', 'b=') + r('A', '3') + r('', 'c'), ['2', '3'], '(a+2b=3c)', '(a+b=c)', '(a+2b=3c)', '(a+b=c)', '='],
  ['letters inserted at the top and the bottom of an old fraction', fraction('', r('', 'p') + r('A', '2'), r('', 'q') + r('A', '3')), ['2', '3'], '(f[p2q3])', '(f[pq])', '(f[p2q3])', '(f[pq])', '='],
  ['letters written over three days', r('', 'k') + r('A', 'x') + r('L', 'y'), ['xy'], '(kxy)', '(k)', '(kxy)', '(k)', '='],
  ['a fraction written over three days', fraction('A', r('A', 'p'), r('L', 'q')), ['pq'], '(f[pq])', '', '(f[pq])', '', '='],
  ['a new fraction in a new root', r('', 'k') + root('A', r('A', 'r') + fraction('A', r('A', 'p'), r('A', 'q'))), ['rpq'], '(krad[rf[pq]])', '(k)', '(krad[rf[pq]])', '(k)', '='],
  ['a new fraction in the new root of another', r('', 'k') + root('A', r('A', 'r') + fraction('B', r('B', 'p'), r('B', 'q'))), ['rpq'], '(krad[rf[pq]])', '(k)', '(krad[rf[{B }{B p}{B q}]])', '(k)', '='],
  ['a letter struck in the new root of another', r('', 'k') + root('A', r('A', 'r') + `<m:r>${marked('A', marked('b', `${LOOK}<m:t>s</m:t>`))}</m:r>`), ['r', 's'], '(krad[r])', '(k)', '(krad[r{b s}])', '(k)', '(krad[{A }{A r}{A s}])'],
  ['a letter of one between two of another', r('', 'k') + r('A', 'x') + r('B', 'y') + r('A', 'z'), ['x', 'y', 'z'], '(kxyz)', '(k)', '(kx{B y}z)', '(k{B y})', '(k{A x}{A z})'],
];

async function opened(bytes: Uint8Array, shared: boolean, from?: ResidentEngineSession) {
  const clientId = from ? 78 : 77, initialUpdate = from?.encodeState();
  const session = await createResidentEngineSession(undefined, shared ? clientId : undefined);
  sessions.push(session);
  const host = session.openSourceDocx(bytes.slice(), (shared ? { collaboration: { clientId, initialUpdate }, initialUpdate } : {}) as Parameters<ResidentEngineSession['openSourceDocx']>[1]);
  const saved = async () => new Uint8Array(await session.save(bytes.slice(), host, undefined, [], { full: false }));
  const line = async () => view(new TextDecoder().decode(unzipContainer(await saved())['word/document.xml']));
  const list = () => session.proposalEngine.listRevisions() as unknown as { revisionId: string; author: string; preview: string }[];
  return { session, saved, line, list };
}
type Opened = Awaited<ReturnType<typeof opened>>;
const all = ({ session }: Opened, act: 'acceptChange' | 'rejectChange') => {
  const [line] = session.paragraphs('body');
  session[act]({ story: 'body', startPara: line!.paraId, startOffset: 0, endPara: line!.paraId, endOffset: line!.text.length } as never);
};
const only = (document: Opened, author: string, act: 'acceptChange' | 'rejectChange') => {
  const next = () => document.list().find(revision => revision.author === author);
  for (let revision = next(); revision; revision = next()) document.session[act]({ revisionId: revision.revisionId });
};

for (const shared of [false, true]) for (const [name, content, listed, acceptAll, rejectAll, acceptAda, rejectAda, rejectBen] of ROWS) test(`${name} in an equation is listed and decided as in Word, ${shared ? 'together' : 'alone'}`, async () => {
  const bytes = makeDocx(`<w:p>${words('a ')}${equation(content)}${words(' c')}</w:p><w:p>${words('Last')}</w:p>`);
  const source = view(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']));
  const acts: [string, (document: Opened) => void][] = [[acceptAll, document => all(document, 'acceptChange')], [rejectAll, document => all(document, 'rejectChange')],
    [acceptAda, document => only(document, 'Ada', 'acceptChange')], [rejectAda, document => only(document, 'Ada', 'rejectChange')], [rejectBen, document => only(document, 'Ben', 'rejectChange')]];
  for (const [expected, act] of acts) {
    const document = await opened(bytes, shared);
    expect(document.list().map(revision => revision.preview)).toEqual(listed);
    if (!listed.length && act === acts[0]![1]) continue;
    act(document);
    expect(await document.line()).toBe(expected === '=' ? source : `a ${expected} c`);
    const again = await opened(await document.saved(), shared);
    expect(again.list().length).toBe(document.list().length);
  }
});

test('an equation between inserted words goes with them, and a decision can be undone', async () => {
  const bytes = makeDocx(`<w:p>${words('a ')}${marked('A', words('b '))}${equation(r('A', 'x'))}${marked('A', words(' d'))}${words(' c')}</w:p><w:p>${words('Last')}</w:p>`);
  for (const [act, expected] of [['acceptChange', 'a b (x) d c'], ['rejectChange', 'a  c']] as const) {
    const document = await opened(bytes, false);
    all(document, act);
    expect(await document.line()).toBe(expected);
    expect(document.list()).toHaveLength(0);
    document.session.undo();
    expect(await document.line()).toBe('a {A b }({A x}){A  d} c');
    expect(document.list().length).toBeGreaterThan(0);
  }
});

for (const shared of [false, true]) test(`an equation alone in the last line, whose end is inserted too, goes and leaves the line, ${shared ? 'together' : 'alone'}`, async () => {
  const last = `<w:p><w:pPr><w:rPr>${marked('A', '')}</w:rPr></w:pPr><m:oMathPara ${M}><m:oMath>${r('A', 'x')}${r('A', '=1')}</m:oMath></m:oMathPara></w:p>`;
  for (const [act, expected] of [['acceptChange', '(x=1)'], ['rejectChange', '']] as const) {
    const document = await opened(makeDocx(`<w:p>${words('First')}</w:p>${last}`), shared);
    only(document, 'Ada', act);
    const xml = new TextDecoder().decode(unzipContainer(await document.saved())['word/document.xml']);
    const lines = xml.slice(xml.indexOf('<w:body>')).split('</w:p>').slice(0, -1);
    expect(lines.map(line => view(`<w:body>${line}`))).toEqual(['First', expected]);
    expect(document.list()).toHaveLength(0);
  }
});

test('an equation on its own line is accepted in place and rejected whole', async () => {
  for (const [act, expected] of [['acceptChange', '(z)'], ['rejectChange', '']] as const) {
    const document = await opened(makeDocx(`<w:p><m:oMathPara ${M}><m:oMath>${r('A', 'z')}</m:oMath></m:oMathPara></w:p><w:p>${words('Last')}</w:p>`), false);
    only(document, 'Ada', act);
    expect(await document.line()).toBe(expected);
    expect(document.list()).toHaveLength(0);
    document.session.undo();
    expect(document.list()).toHaveLength(1);
  }
});

const TWO: [name: string, content: string, listed: string[]][] = [['one change', r('A', 'x'), ['x']], ['the changes of two people', r('A', 'x') + r('B', 'y'), ['x', 'y']], ['a letter struck and another inserted', r('b', 'k') + r('A', 'x'), ['k', 'x']]];
const ACTS: [string, (document: Opened) => void][] = [...(['Ada', 'Ben'] as const).flatMap(author => (['acceptChange', 'rejectChange'] as const).map((act): [string, (document: Opened) => void] => [`${act} ${author}`, document => only(document, author, act)])),
  ['acceptChange all', document => all(document, 'acceptChange')], ['rejectChange all', document => all(document, 'rejectChange')]];
const line = (content: string) => makeDocx(`<w:p>${words('a ')}${content}${words(' c')}</w:p><w:p>${words('Last')}</w:p>`);

for (const [name, content, listed] of TWO) test(`two people decide ${name} in one equation at once: both hold one of the two decisions, and what is open stays listed`, async () => {
  const bytes = line(equation(content));
  const after = async (act: (document: Opened) => void) => { const document = await opened(bytes, true); act(document); return [await document.line(), document.list()]; };
  for (const [, mine] of ACTS) for (const [, other] of ACTS) {
    const ada = await opened(bytes, true), ben = await opened(bytes, true, ada.session);
    expect(ben.list().map(({ preview }) => preview)).toEqual(listed);
    mine(ada); other(ben);
    const [from, to] = [ada.session.encodeStateAsUpdate(), ben.session.encodeStateAsUpdate()];
    ada.session.applyUpdate(to); ben.session.applyUpdate(from);
    const held = [await ada.line(), ada.list()];
    expect([await ben.line(), ben.list()]).toEqual(held);
    expect([await after(mine), await after(other)]).toContainEqual(held);
  }
}, 30_000);

for (const shared of [false, true]) test(`undo brings an equation back with its changes and their numbers, and redo decides them again, ${shared ? 'together' : 'alone'}`, async () => {
  for (const [, content, listed] of TWO) for (const [, act] of ACTS) {
    const document = await opened(line(equation(content)), shared), before = [await document.line(), document.list()];
    expect(document.list().map(({ preview }) => preview)).toEqual(listed);
    act(document);
    const after = [await document.line(), document.list()];
    document.session.undo();
    expect([await document.line(), document.list()]).toEqual(before);
    document.session.redo();
    expect([await document.line(), document.list()]).toEqual(after);
  }
}, 30_000);

for (const shared of [false, true]) test(`a change in an equation that somebody else inserted goes with the insertion, or is listed in the file once it is accepted, ${shared ? 'together' : 'alone'}`, async () => {
  const bytes = line(marked('B', `${words('b ')}${equation(r('A', 'x'))}${words(' d')}`));
  for (const [act, expected, left] of [['acceptChange', 'a b ({A x}) d c', ['x']], ['rejectChange', 'a  c', []]] as const) {
    const document = await opened(bytes, shared);
    only(document, 'Ben', act);
    expect(await document.line()).toBe(expected);
    const again = await opened(await document.saved(), shared);
    expect(again.list().map(({ author, preview }) => [author, preview])).toEqual(left.map(word => ['Ada', word]));
  }
});

test('the first of two places in an equation is decided by itself', async () => {
  for (const [act, expected] of [['acceptChange', 'a (a+2b={A 3}c) c'], ['rejectChange', 'a (a+b={A 3}c) c']] as const) {
    const document = await opened(line(equation(r('', 'a+') + r('A', '2') + r('', 'b=') + r('A', '3') + r('', 'c'))), false);
    document.session[act]({ revisionId: document.list()[0]!.revisionId });
    expect(await document.line()).toBe(expected);
    expect(document.list().map(({ preview }) => preview)).toEqual(['3']);
  }
});

for (const [name, lines, listed, act] of [
  ['the second of two lines, inserted with its break,', `<m:oMath>${r('', 'x')}<m:r>${marked('A', `${LOOK}<w:br/>`)}</m:r></m:oMath><m:oMath>${r('A', 'y')}</m:oMath>`, 'y', 'rejectChange'],
  ['the first of two lines, struck,', `<m:oMath>${r('b', 'y')}</m:oMath><m:oMath>${r('', 'x')}</m:oMath>`, 'y', 'acceptChange'],
] as const) test(`${name} leaves no empty equation behind`, async () => {
  const document = await opened(makeDocx(`<w:p><m:oMathPara ${M}>${lines}</m:oMathPara></w:p><w:p>${words('Last')}</w:p>`), false);
  expect(document.list().map(({ preview }) => preview)).toEqual([listed]);
  document.session[act]({ revisionId: document.list()[0]!.revisionId });
  const xml = new TextDecoder().decode(unzipContainer(await document.saved())['word/document.xml']);
  expect(xml.match(/<m:oMath[ >/]/g)).toHaveLength(1);
  expect(await document.line()).toBe('(x)');
  expect(document.list()).toHaveLength(0);
});
