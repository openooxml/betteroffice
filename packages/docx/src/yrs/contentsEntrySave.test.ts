import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx, type YrsAuthor, type YrsSession } from './index';
import { TIMEOUT, closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { storyPlainText } from './storyPlainText';

afterEach(closeCommandEngines);

const run = (text: string, bold = false) => `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t>${text}</w:t></w:r>`;
const character = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const open = (code: string) => `${character('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${character('separate')}`;
const complex = (name: string, value: string) => `${open(`PAGEREF ${name} \\h`)}${run(value, true)}${character('end')}`;
const simple = (name: string, value: string) => `<w:fldSimple w:instr=" PAGEREF ${name} \\h ">${run(value, true)}</w:fldSimple>`;

/** Fields, links, bold and text in document order, so that a number outside its field shows. */
const outline = (xml: string) =>
  xml.match(/ TOC | PAGEREF \w+ |fldCharType="\w+"|<\/?w:fldSimple|<\/?w:hyperlink|<w:tab\/>|<w:b\/>|<w:bookmark(?:Start|End)|w:name="\w+"|<\/w:p>|[^<>]+(?=<\/w:t>)/g);

async function savedXml(bytes: Uint8Array, change: Uint8Array | ((session: YrsSession) => void)) {
  const session = await createYrsSession();
  try {
    session.openDocx(bytes, typeof change === 'function');
    if (typeof change === 'function') change(session);
    else session.loadState(change);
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

test('a contents line written again keeps the look of its tab', async () => {
  const tab = '<w:r><w:rPr><w:b/></w:rPr><w:tab/></w:r>';
  const bytes = makeDocx(`<w:p><w:hyperlink w:anchor="Only">${run('Only', true)}${tab}${complex('Only', '99')}</w:hyperlink></w:p>`);
  const xml = await savedXml(bytes, session =>
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 'Only'.length + 2 }, 'x'));
  expect(xml).toContain(tab);
  expect(xml.replace(/<[^>]*>/g, '')).toEndWith('Only PAGEREF Only \\h 99x');
}, TIMEOUT);

test('a suggested deletion of a contents line writes its page number as deleted text', async () => {
  const line = (name: string) => `<w:p><w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${complex(name, '99')}</w:hyperlink></w:p>`;
  const bytes = makeDocx(line('First') + line('Middle'));
  const author: YrsAuthor = { name: 'A', date: '2026-01-01T00:00:00Z' };
  const xml = await savedXml(bytes, session => session.deleteRange(secondLine(session), author));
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
