import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsAuthor, type YrsSession } from './index';
import { yrsBodyToDocumentWithRevisionIds } from './yrsToDocument';
import { TIMEOUT, closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { storyPlainText } from './storyPlainText';

afterEach(closeCommandEngines);
afterEach(() => readFieldsInChanges?.(false));
const alone = readFieldsInChanges ? test : test.skip;

const run = (text: string, bold = false) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t>${text}</w:t></w:r>`;
const character = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const open = (code: string) => `${character('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${character('separate')}`;
const complex = (name: string, value: string) => `${open(`PAGEREF ${name} \\h`)}${run(value, true)}${character('end')}`;
const simple = (name: string, value: string) => `<w:fldSimple w:instr=" PAGEREF ${name} \\h ">${run(value, true)}</w:fldSimple>`;

/** Fields, links, bold and text in document order, so that a number outside its field shows. */
const outline = (xml: string) =>
  xml.match(/ TOC | PAGEREF \w+ |fldCharType="\w+"|<\/?w:fldSimple|<\/?w:hyperlink|<w:tab\/>|<w:b\/>|<w:bookmark(?:Start|End)|w:name="\w+"|<\/w:p>|[^<>]+(?=<\/w:t>)/g);

async function savedXml(bytes: Uint8Array, state: Uint8Array | undefined, change?: (session: YrsSession) => void) {
  const session = openedAsSet(await createYrsSession());
  try {
    session.openDocx(bytes, !state);
    if (state) session.loadState(state);
    change?.(session);
    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    return new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
  } finally {
    session.destroy();
  }
}

test.each([
  ['complex', complex, ['First', 'Middle', 'Last']], ['simple', simple, ['First', 'Middle', 'Last']],
  ['complex', complex, ['Only']], ['simple', simple, ['Only']],
] as const)('updated page numbers save inside their %s page references', async (_kind, field, names) => {
  const entries = (value: string) => names.map((name, index) =>
    `<w:p>${index === 0 ? open('TOC \\h') : ''}<w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${field(name, value)}</w:hyperlink>` +
    `${index === names.length - 1 ? character('end') : ''}</w:p>`).join('');
  const headings = names.map((name, index) =>
    `<w:p><w:bookmarkStart w:id="${index}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${index}"/></w:p>`).join('');
  const bytes = makeDocx(entries('99') + headings);
  const { resident } = await openCommandEngine([], { bytes });
  expect(resident.refreshPageNumbers()).toEqual({ ok: true, changed: names.length });
  const xml = await savedXml(bytes, resident.encodeState());
  expect(outline(xml)).toEqual(outline(entries('1') + headings));
}, TIMEOUT);

test.each([
  ['range', run('Z')], ['point', ''],
] as const)('a bookmark %s stays after a one-line contents field on typing, refresh and undo', async (_kind, text) => {
  const body = (title: string, page: string) =>
    `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run(title)}<w:r><w:tab/></w:r>${complex('Only', page)}</w:hyperlink>${character('end')}` +
    `<w:bookmarkStart w:id="1" w:name="Zed"/>${text}<w:bookmarkEnd w:id="1"/></w:p>` +
    `<w:p><w:bookmarkStart w:id="0" w:name="Only"/>${run('Only')}<w:bookmarkEnd w:id="0"/></w:p>`;
  const bytes = makeDocx(body('Only', '99'));
  const { engine } = await openCommandEngine([], { bytes });
  const saves = async (title: string, page: string) =>
    expect(outline(await savedXml(bytes, engine.encodeState()))?.join('')).toEqual(outline(body(title, page))?.join(''));
  engine.beginUndoCapture();
  engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 }, 'X');
  await saves('OnXly', '99');
  expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 1 });
  await saves('OnXly', '1');
  engine.undo();
  await saves('OnXly', '99');
}, TIMEOUT);

/** The text, tab and page number of the second line. */
function secondLine(session: YrsSession) {
  const { paraId } = session.paragraphs('body')[1]!;
  return { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 'Middle'.length + 2 } };
}

test('a contents line in a tracked insertion keeps its page number without its link, saved and opened again', async () => {
  const line = (name: string, link: (content: string) => string) =>
    `<w:p>${name === 'First' ? open('TOC \\h') : ''}<w:ins w:id="7" w:author="A">${link(`${run(name)}<w:r><w:tab/></w:r>${complex(name, '99')}`)}</w:ins>` +
    `${name === 'Last' ? character('end') : ''}</w:p>`;
  const linked = (name: string) => line(name, content => `<w:hyperlink w:anchor="${name}">${content}</w:hyperlink>`);
  const bytes = makeDocx(linked('First') + linked('Middle') + linked('Last'));
  const unlinked = line('Middle', () => `${run('Middle')}<w:r><w:tab/></w:r>${run('99', true)}`);
  const session = await createYrsSession();
  const reopened = await createYrsSession();
  try {
    session.openDocx(bytes, true);
    session.setHyperlink(secondLine(session), null);
    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
    expect(outline(xml)?.join('')).toEqual(outline(linked('First') + unlinked + linked('Last'))?.join(''));
    reopened.openDocx(saved.bytes, true);
    expect(storyPlainText(reopened, 'body')).toBe(storyPlainText(session, 'body'));
  } finally {
    session.destroy();
    reopened.destroy();
  }
}, TIMEOUT);

test('formatting a moved first line leaves its page reference behind the start of its contents', async () => {
  const who = 'w:author="A" w:date="2026-01-01T00:00:00Z"';
  const entries = ['First', 'Middle', 'Last'].map((name, index) => {
    const id = 1000 * index;
    return `<w:p>${index === 0 ? open('TOC \\h') : ''}<w:moveFromRangeStart w:id="${id + 1}" ${who} w:name="move${index}"/><w:moveFrom w:id="${id + 2}" ${who}>` +
      `<w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${complex(name, '99')}</w:hyperlink></w:moveFrom><w:moveFromRangeEnd w:id="${id + 1}"/></w:p>`;
  }).join('') + `<w:p>${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(entries), undefined, session => {
    const { paraId } = session.paragraphs('body')[0]!;
    session.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'formatText', target: { kind: 'paragraph', story: 'body', paraId }, set: { bold: true, color: '00AA00' } }],
    });
  });
  expect(xml).toContain(' TOC ');
  expect(xml.indexOf(' TOC ')).toBeLessThan(xml.indexOf('PAGEREF First'));
}, TIMEOUT);

test.each([[0, 'First'], [1, 'Middle']] as const)('line %i of a contents keeps its page number, reference and new look when Enter split it and its link is gone', async (index, name) => {
  const line = (entry: string) => `<w:hyperlink w:anchor="${entry}">${run(entry)}<w:r><w:tab/></w:r>${complex(entry, '99').replace('<w:rPr><w:b/></w:rPr>', '')}</w:hyperlink>`;
  const bytes = makeDocx(`<w:p>${open('TOC \\h')}${line('First')}</w:p><w:p>${line('Middle')}</w:p><w:p>${character('end')}</w:p>`);
  const xml = await savedXml(bytes, undefined, session => {
    const { paraId } = session.paragraphs('body')[index]!;
    const { secondParaId } = session.splitParagraph({ story: 'body', paraId, offset: 2 });
    const rest = { story: 'body', start: { paraId: secondParaId, offset: 0 }, end: { paraId: secondParaId, offset: name.length } };
    session.setHyperlink(rest, null);
    session.formatRange(rest, { bold: true });
  });
  const saved = outline(xml)!.join('');
  expect(saved).toContain(`<w:b/>${name.slice(2)}<w:b/><w:tab/>fldCharType="begin" PAGEREF ${name} fldCharType="separate"<w:b/>99fldCharType="end"`);
}, TIMEOUT);

test('a contents line written again keeps the look of its tab', async () => {
  const tab = '<w:r><w:rPr><w:b/></w:rPr><w:tab/></w:r>';
  const bytes = makeDocx(`<w:p><w:hyperlink w:anchor="Only">${run('Only', true)}${tab}${complex('Only', '99')}</w:hyperlink></w:p>`);
  const xml = await savedXml(bytes, undefined, session =>
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 'Only'.length + 2 }, 'x'));
  expect(xml).toContain(tab);
  expect(xml.replace(/<[^>]*>/g, '')).toEndWith('Only PAGEREF Only \\h 99x');
}, TIMEOUT);

test('a suggested deletion of a contents line writes its page number as deleted text', async () => {
  const line = (name: string) => `<w:p><w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${complex(name, '99')}</w:hyperlink></w:p>`;
  const bytes = makeDocx(line('First') + line('Middle'));
  const author: YrsAuthor = { name: 'A', date: '2026-01-01T00:00:00Z' };
  const xml = await savedXml(bytes, undefined, session => session.deleteRange(secondLine(session), author));
  const deleted = xml.slice(xml.indexOf('<w:del '));
  expect([...deleted.matchAll(/<w:delText[^>]*>([^<]*)/g)].map(match => match[1]).join('')).toBe('Middle99');
  expect(deleted).not.toMatch(/<w:t[ >]|<w:fldChar|<w:instrText/);
}, TIMEOUT);

test.each([
  ['the contents', 7], ['a part of the text behind it', 9], ['all text behind it', 11],
] as const)('a comment from a one-line contents to the end of %s ends there, saved and opened again', async (_name, end) => {
  const bytes = makeDocx(
    `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run('Only')}<w:r><w:tab/></w:r>${complex('Only', '99')}</w:hyperlink>${character('end')}${run('tail')}</w:p>`);
  const session = await createYrsSession();
  const reopened = await createYrsSession();
  try {
    session.openDocx(bytes, true);
    const { paraId } = session.paragraphs('body')[0]!;
    session.addComment([{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: end } }], 'A', '2026-01-01T00:00:00Z', []);
    reopened.openDocx((await saveYrsDocx(session, { updateModifiedDate: false })).bytes, true);
    for (const opened of [session, reopened]) {
      expect(opened.listComments().map(comment => opened.resolveComment(comment.id))).toEqual([[{ story: 'body', start: 0, end }]]);
    }
  } finally {
    session.destroy();
    reopened.destroy();
  }
}, TIMEOUT);

const entry = (field: typeof complex) => (name: string, value: string) => `${run(name)}<w:r><w:tab/></w:r>${field(name, value)}`;
/** The outline without the look of field marks, which the first line of a contents takes from its text. */
const plain = (xml: string) => outline(xml)?.join('').replaceAll('<w:b/>', '');
const linkedEntry = (name: string, value: string) => `<w:hyperlink w:anchor="${name}">${entry(complex)(name, value)}</w:hyperlink>`;

test.each([
  ['linked', linkedEntry], ['complex', entry(complex)], ['simple', entry(simple)],
] as const)('an update leaves the digits of a title in front of a %s page reference', async (_kind, line) => {
  const title = 'Chapter2';
  const body = (page: string) => `<w:p>${open('TOC \\h')}${line(title, page)}${character('end')}</w:p>` +
    '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'.repeat(3) + `<w:p><w:bookmarkStart w:id="0" w:name="${title}"/>${run(title)}<w:bookmarkEnd w:id="0"/></w:p>`;
  const bytes = makeDocx(body('2'));
  const { engine } = await openCommandEngine([], { bytes });
  expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 1 });
  expect(storyPlainText(engine as unknown as YrsSession, 'body').match(/Chapter\d/g)).toEqual([title, title]);
  expect(plain(await savedXml(bytes, engine.encodeState()))).toEqual(plain(body('4')));
}, TIMEOUT);

test.each([
  ['linked', linkedEntry, '99'], ['complex', entry(complex), '1'], ['simple', entry(simple), '1'],
] as const)('a deleted line with a %s page reference comes back with a number when another person updated', async (_kind, line, back) => {
  const names = ['First', 'Middle', 'Last'];
  const headings = names.map((name, index) => `<w:p><w:bookmarkStart w:id="${index}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${index}"/></w:p>`).join('');
  const body = (value: (index: number) => string) => names.map((name, index) =>
    `<w:p>${index === 0 ? open('TOC \\h') : ''}${line(name, value(index))}${index === 2 ? character('end') : ''}</w:p>`).join('') + headings;
  const bytes = makeDocx(body(() => '99'));
  for (const deleted of [0, 1]) {
    const { engine } = await openCommandEngine([], { bytes });
    const xml = await savedXml(bytes, engine.encodeState(), session => {
      const [start, end] = session.paragraphs('body').slice(deleted, deleted + 2);
      session.beginUndoCapture();
      session.deleteRange({ story: 'body', start: { paraId: start!.paraId, offset: 0 }, end: { paraId: end!.paraId, offset: 0 } });
      expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 3 });
      session.applyUpdate(engine.encodeState());
      session.undo();
    });
    expect(outline(xml)?.join('')).toEqual(outline(body(index => index === deleted ? back : '1'))?.join(''));
  }
}, TIMEOUT);

test.each([['', ''], ['', 'X'], [' ', ''], ['Z', 'X']] as const)('two page references of one link with "%s" between them are saved in their own fields after "%s" is typed there', async (between, typed) => {
  const body = (first: string, second: string, text: string) =>
    `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="One">${run('Intro')}<w:r><w:tab/></w:r>${complex('One', first)}${text}${complex('Two', second)}</w:hyperlink>${character('end')}</w:p>` +
    ['One', 'Two'].map((name, index) => `<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:bookmarkStart w:id="${index}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${index}"/></w:p>`).join('');
  const bytes = makeDocx(body('8', '9', between && run(between, true)));
  const { engine } = await openCommandEngine([], { bytes });
  if (typed) engine.insertText({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 'Intro'.length + 2 }, typed);
  expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 2 });
  expect(plain(await savedXml(bytes, engine.encodeState()))).toEqual(plain(body('2', '3', typed + between && run(typed + between))));
}, TIMEOUT);

alone.each([['with', complex('First', '1')], ['without', '']])('typing into the first line of a contents inside a tracked insertion, %s a page reference, keeps the contents', async (_name, field) => {
  readFieldsInChanges!(true);
  const code = open('TOC \\h').replace('</w:instrText></w:r>', '</w:instrText></w:r><w:r><w:noBreakHyphen/><w:instrText xml:space="preserve">3 </w:instrText></w:r>');
  const body = (text: string, front = '') =>
    `<w:p>${front}<w:ins w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z">${code}${run(text)}${field}</w:ins></w:p>` +
    `<w:p>${run('Last', true)}${character('end')}</w:p><w:p>${run('After')}<w:r><w:lastRenderedPageBreak/></w:r></w:p>`;
  const bytes = makeDocx(body('First'));
  const rest = (whole: string) => whole.slice(whole.indexOf('</w:p>'));
  for (const [offset, written] of [[1, body('FXirst')], [0, body('First', run('X'))]] as const) {
    const xml = await savedXml(bytes, undefined, session =>
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset }, 'X'));
    expect(plain(xml)).toBe(plain(written));
    expect(rest(xml)).toBe(rest(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml'])));
  }
}, TIMEOUT);

alone('a contents inside a tracked insertion does not come back, and its page reference stays whole, once the change is resolved', async () => {
  readFieldsInChanges!(true);
  const bytes = makeDocx(`<w:p><w:ins w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z">${open('TOC \\h')}${run('First')}${complex('First', '1')}</w:ins></w:p>` +
    `<w:p>${run('Last')}${character('end')}</w:p><w:p>${run('After')}</w:p>`);
  for (const [step, words, ends] of [['acceptChange', 'First1', 1], ['rejectChange', '', 0]] as const) {
    const xml = await savedXml(bytes, undefined, session => {
      for (const revisionId of new Set(session.listRevisions().map(revision => revision.revisionId))) session[step]({ revisionId });
    });
    const line = xml.slice(xml.indexOf('<w:p'), xml.indexOf('</w:p>'));
    expect(line).not.toMatch(/<w:ins[ >]/);
    expect([...line.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, text]) => text).join('')).toBe(words);
    expect(line.match(/fldCharType="end"/g)?.length ?? 0).toBe(ends);
  }
}, TIMEOUT);

const suggestions = [
  ['typing', (session: YrsSession, at: (offset: number) => { paraId: string; offset: number }, author: YrsAuthor) =>
    session.insertText({ story: 'body', ...at(2) }, 'XY', author), 'EnXYtry'],
  ['deleting', (session: YrsSession, at: (offset: number) => { paraId: string; offset: number }, author: YrsAuthor) =>
    session.deleteRange({ story: 'body', start: at(1), end: at(3) }, author), 'Ery'],
  ['replacing', (session: YrsSession, at: (offset: number) => { paraId: string; offset: number }, author: YrsAuthor) => {
    session.deleteRange({ story: 'body', start: at(1), end: at(3) }, author);
    session.insertText({ story: 'body', ...at(3) }, 'XY', author);
  }, 'EXYry'],
] as const;
test.each(['TOC \\h', 'IF 1 = 1 "a" "b"', 'REF Only \\h'].flatMap(code =>
  suggestions.map(([name, edit, accepted]) => [name, code, edit, accepted] as const)
))('suggested %s in the first line of %s is saved at its place', async (_name, code, edit, accepted) => {
  const body = `<w:p>${open(code)}${linkedEntry('Entry', '99')}</w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    const { paraId } = session.paragraphs('body')[0]!;
    edit(session, offset => ({ paraId, offset }), { name: 'A', date: '2026-01-01T00:00:00Z' });
  });
  const letters = (dropped: string) => {
    const shown = xml.replace(new RegExp(`<w:${dropped} [\\s\\S]*?</w:${dropped}>`, 'g'), '').replaceAll('delText', 't');
    expect(shown.match(/fldCharType="\w+"/g)).toEqual(body.match(/fldCharType="\w+"/g));
    return [...shown.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].map(match => match[1]).join('');
  };
  expect(letters('del')).toBe(`${accepted}99Second`);
  expect(letters('ins')).toBe('Entry99Second');
}, TIMEOUT);

const REVIEWER = { name: 'A', date: '2026-01-01T00:00:00Z' };
const keptLine = `<w:hyperlink w:anchor="Kept">${run('Entry')}</w:hyperlink>`;
const changes = (xml: string) => xml.match(/<w:(?:ins|del|rPrChange|pPrChange) [^>]*>/g) ?? [];
type Line = { story: string; paraId: string };
const span = (line: Line, from: number, to: number, end = line) =>
  ({ story: line.story, start: { paraId: line.paraId, offset: from }, end: { paraId: end.paraId, offset: to } });
test.each([
  ['typing', (session: YrsSession, line: Line) => session.insertText({ ...line, offset: 2 }, 'XY', REVIEWER)],
  ['deleting', (session: YrsSession, line: Line) => session.deleteRange(span(line, 1, 3), REVIEWER)],
  ['replacing', (session: YrsSession, line: Line) => session.replaceRange(span(line, 1, 3), 'XY', REVIEWER)],
  ['two edits', (session: YrsSession, line: Line) => {
    session.insertText({ ...line, offset: 4 }, 'XY', REVIEWER);
    session.deleteRange(span(line, 1, 2), REVIEWER);
  }],
  ['deleting into the next line', (session: YrsSession, line: Line, next: Line) => session.deleteRange(span(line, 2, 3, next), REVIEWER)],
] as const)('suggested %s in the first line of a contents is numbered as in any other line', async (_name, edit) => {
  const save = (start: string, end: string) => savedXml(makeDocx(
    `<w:p>${start}${keptLine}</w:p><w:p>${run('Second')}${end}</w:p><w:p><w:bookmarkStart w:id="6" w:name="Kept"/><w:ins w:id="7" w:author="B">${run('Theirs')}</w:ins><w:bookmarkEnd w:id="6"/></w:p>`
  ), undefined, session => {
    const [line, next] = session.paragraphs('body').map(({ paraId }) => ({ story: 'body', paraId }));
    edit(session, line!, next!);
  });
  const expected = changes(await save('', ''));
  const numbers = expected.map(change => Number(/w:id="(\d+)"/.exec(change)![1]));
  expect(numbers.length).toBeGreaterThan(1);
  expect(Math.max(...numbers)).toBeLessThan(2 ** 31);
  expect(numbers.filter(number => number === 7)).toHaveLength(1);
  expect(changes(await save(open('TOC \\h'), character('end')))).toEqual(expected);
}, TIMEOUT);

test.each([
  ['in the words', 3, 5, 4],
  ['in front of the page number', 8, 8, 3],
  ['behind the page number', 10, 10, 1],
])('a suggestion %s of a contents line keeps its page reference and what its link opens in', async (_place, from, to, least) => {
  const link = '<w:hyperlink w:anchor="Only" w:docLocation="Here" w:tgtFrame="_blank">';
  const page = `${open('PAGEREF Only \\h')}${run('4', true)}${run('2')}${character('end')}`;
  const body = `<w:p>${open('TOC \\h')}${link}${run('1')}<w:r><w:tab/></w:r>${run('Entry')}<w:r><w:tab/></w:r>${page}</w:hyperlink></w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    const { paraId } = session.paragraphs('body')[0]!;
    if (from < to) session.replaceRange(span({ story: 'body', paraId }, from, to), 'XY', REVIEWER);
    else session.insertText({ story: 'body', paraId, offset: from }, 'XY', REVIEWER);
  });
  expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*XY/);
  const links = xml.match(/<w:hyperlink /g)!.length;
  expect(links).toBeGreaterThanOrEqual(least);
  expect(xml.match(/w:docLocation="Here"/g)).toHaveLength(links);
  expect(xml.match(/w:tgtFrame="_blank"/g)).toHaveLength(links);
  expect(xml.match(/ PAGEREF /g)).toHaveLength(1);
  const number = outline(`${page}</w:hyperlink>`)!;
  expect(outline(xml.slice(xml.indexOf('<w:fldChar w:fldCharType="begin"', xml.indexOf(' TOC '))))!.slice(0, number.length)).toEqual(number);
}, TIMEOUT);

test.each([
  ['an added letter', (session: YrsSession, line: Line) => session.insertText({ ...line, offset: 4 }, 'Q', REVIEWER)],
  ['a deleted letter', (session: YrsSession, line: Line) => session.deleteRange(span(line, 4, 5), REVIEWER)],
] as const)('%s suggested in a citation that is a link is saved as in a link without a field', async (_name, edit) => {
  const save = async (start: string, end: string) => {
    const link = `<w:hyperlink w:anchor="Only">${run('Smith')}</w:hyperlink>`;
    const xml = await savedXml(makeDocx(`<w:p>${run('aa')}${start}${link}${end}${run('bb')}</w:p>`), undefined, session =>
      edit(session, { story: 'body', paraId: session.paragraphs('body')[0]!.paraId }));
    return xml.slice(xml.indexOf('<w:hyperlink'), xml.lastIndexOf('</w:hyperlink>'));
  };
  const expected = await save('', '');
  expect(changes(expected)).toHaveLength(1);
  expect(await save(open('ADDIN EN.CITE'), character('end'))).toBe(expected);
}, TIMEOUT);

test('a suggestion in a contents line takes the number a comparison gives it', async () => {
  const body = `<w:p>${open('TOC \\h')}${keptLine}</w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const session = await createYrsSession();
  try {
    session.openDocx(makeDocx(body), true);
    const { paraId } = session.paragraphs('body')[0]!;
    session.replaceRange(span({ story: 'body', paraId }, 1, 3), 'XY', REVIEWER);
    const numbers = new Map(session.listRevisions().map(({ revisionId }) => [revisionId, { insertion: 41, deletion: 42 }]));
    const document = yrsBodyToDocumentWithRevisionIds(session, session.materializeDocx()!, numbers);
    const [first] = document.package.document.content;
    const field = first?.type === 'paragraph' ? first.content.find(child => child.type === 'complexField') : undefined;
    const written = (field?.structuredResult?.inline ?? []) as readonly { type: string; info?: { id: number } }[];
    expect(written.flatMap(({ type, info }) => info ? [[type, info.id]] : []).sort()).toEqual([['deletion', 42], ['insertion', 41]]);
  } finally {
    session.destroy();
  }
}, TIMEOUT);

test.each([
  ['deleted', '', 0], ['replaced beside a label that is no link any more', 'TBD', 8],
] as const)('a page number %s leaves no page reference behind', async (_name, text, unlinked) => {
  const page = `${open('PAGEREF Only \\h')}${run('4', true)}${run('2')}${character('end')}`;
  const body = `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run('1')}<w:r><w:tab/></w:r>${run('Entry')}<w:r><w:tab/></w:r>${page}</w:hyperlink></w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    const line = { story: 'body', paraId: session.paragraphs('body')[0]!.paraId };
    if (text) session.replaceRange(span(line, 8, 10), text);
    else session.deleteRange(span(line, 8, 10));
    if (unlinked) session.setHyperlink(span(line, 0, unlinked), null);
  });
  expect(xml).not.toContain('PAGEREF');
  expect(outline(xml)!.filter(part => !part.startsWith('<') && !part.includes('fldCharType')).join('')).toBe(` TOC 1Entry${text}Second`);
}, TIMEOUT);

test('a letter typed in front of the link of a contents line keeps its page reference', async () => {
  const page = `${open('PAGEREF Only \\h')}${run('4', true)}${run('2')}${character('end')}`;
  const body = `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run('Entry')}<w:r><w:tab/></w:r>${page}</w:hyperlink></w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'X');
  });
  expect(outline(xml)).toEqual(outline(body.replace('<w:hyperlink', `${run('X')}<w:hyperlink`)));
}, TIMEOUT);

test('a contents line without a number keeps its empty page reference', async () => {
  const page = `${open('PAGEREF Only \\h')}${character('end')}`;
  const body = `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run('Entry')}<w:r><w:tab/></w:r>${page}</w:hyperlink></w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 2 }, 'X');
  });
  expect(outline(xml)).toEqual(outline(body.replace('Entry', 'EnXtry')));
}, TIMEOUT);

test('a suggestion beside a field in the code of a field stays out of the code', async () => {
  const code = `${character('begin')}<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r><w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple><w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r>${character('separate')}`;
  const body = `<w:p>${code}${run('Entry')}</w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const bytes = makeDocx(body);
  const probe = await createYrsSession();
  probe.openDocx(bytes, true);
  const { text } = probe.paragraphs('body')[0]!;
  probe.destroy();
  for (let offset = 0; offset <= text.length; offset++) {
    const xml = await savedXml(bytes, undefined, session => {
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset }, 'XY', REVIEWER);
    });
    const start = xml.indexOf(' IF ');
    expect(xml.slice(start, xml.indexOf('"b"', start))).not.toContain('<w:ins ');
  }
}, TIMEOUT);

test.each([
  ['a letter typed beside', 'EntrXy', (session: YrsSession, line: Line) => session.insertText({ ...line, offset: 4 }, 'X')],
  ['a suggested deletion over', 'En', (session: YrsSession, line: Line) => session.deleteRange(span(line, 2, 9), REVIEWER)],
] as const)('%s a comment reference in the link of a contents line keeps link, comment and page', async (_name, text, edit) => {
  const reference = '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="3"/></w:r>';
  const page = complex('Only', '4');
  const body = `<w:p>${open('TOC \\h')}<w:hyperlink w:anchor="Only">${run('Entry')}${reference}${run('More')}<w:r><w:tab/></w:r>${page}</w:hyperlink></w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    edit(session, { story: 'body', paraId: session.paragraphs('body')[0]!.paraId });
  });
  expect(xml).toContain(reference);
  expect(xml).toContain(`<w:t>${text}</w:t>`);
  expect(xml).toContain('<w:hyperlink w:anchor="Only"');
  expect(xml.match(/ PAGEREF /g)).toHaveLength(1);
  expect([...xml.matchAll(/<w:delText[^>]*>([^<]*)/g)].map(match => match[1]).join('')).toBe(text === 'En' ? 'tryMor' : '');
}, TIMEOUT);

test('a suggested deletion over a comment reference between the links of a contents line keeps both', async () => {
  const reference = '<w:r><w:commentReference w:id="3"/></w:r>';
  const link = (text: string) => `<w:hyperlink w:anchor="Only">${run(text)}</w:hyperlink>`;
  const body = `<w:p>${open('TOC \\h')}${link('Entry')}${reference}${link('More')}</w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    const { paraId, text } = session.paragraphs('body')[0]!;
    session.deleteRange(span({ story: 'body', paraId }, 2, text.length - 1), REVIEWER);
  });
  expect(xml.match(/<w:commentReference /g)).toHaveLength(1);
  expect(xml.match(/<w:hyperlink /g)!.length).toBeGreaterThan(1);
  expect([...xml.matchAll(/<w:delText[^>]*>([^<]*)/g)].map(match => match[1]).join('')).toBe('tryMor');
}, TIMEOUT);

test.each([['before', true], ['after', false]] as const)('a suggested deletion over a comment reference in a contents line keeps both, the line linked anew %s it', async (_order, first) => {
  const line = `<w:hyperlink w:anchor="Only">${run('Entry')}<w:r><w:commentReference w:id="3"/></w:r>${run('More')}</w:hyperlink>`;
  const body = `<w:p>${open('TOC \\h')}${line}</w:p><w:p>${run('Second')}${character('end')}</w:p>`;
  const xml = await savedXml(makeDocx(body), undefined, session => {
    const { paraId, text } = session.paragraphs('body')[0]!;
    const at = { story: 'body', paraId };
    const relink = () => session.setHyperlink(span(at, 0, text.length), { href: 'https://example.org/a' });
    if (first) relink();
    session.deleteRange(span(at, 0, 'Entry'.length + 1), REVIEWER);
    if (!first) relink();
  });
  expect(xml.match(/<w:commentReference /g)).toHaveLength(1);
  expect([...xml.matchAll(/<w:delText[^>]*>([^<]*)/g)].map(match => match[1]).join('')).toBe('Entry');
}, TIMEOUT);
