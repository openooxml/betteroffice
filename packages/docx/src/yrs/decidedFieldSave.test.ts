import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const text = (shown: string) => run(`<w:t xml:space="preserve">${shown}</w:t>`);
const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const code = run('<w:instrText xml:space="preserve"> REF a </w:instrText>');
let number = 40;
const changed = (kind: 'ins' | 'del', author: string, inner: string) => `<w:${kind} w:id="${number += 1}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${inner}</w:${kind}>`;
const struck = (inner: string) => inner.replaceAll('w:t>', 'w:delText>').replaceAll('<w:t ', '<w:delText ').replaceAll('w:instrText', 'w:delInstrText');
/** A line from its picture: `{` begin, `=` code, `|` separator, `}` end, `«` and `»` the ends of a bookmark, `[…]` an insertion, `<…>` one of Ben, `(…)` a deletion. */
const line = (picture: string): string => {
  const inline = (inner: string) => inner.replace(/[{=|}«»]|[^{=|}«»]+/g, (part) => ({ '{': mark('begin'), '=': code, '|': mark('separate'), '}': mark('end'), '«': '<w:bookmarkStart w:id="8" w:name="_Ref8"/>', '»': '<w:bookmarkEnd w:id="8"/>' })[part] ?? text(part));
  const parts = picture.match(/\[[^\]]*\]|\([^)]*\)|<[^>]*>|[^[(<]+/g) ?? [];
  return parts.map((part) => {
    if (part.startsWith('[')) return changed('ins', 'Ada', inline(part.slice(1, -1)));
    if (part.startsWith('<')) return changed('ins', 'Ben', inline(part.slice(1, -1)));
    return part.startsWith('(') ? changed('del', 'Ada', struck(inline(part.slice(1, -1)))) : inline(part);
  }).join('');
};
const picture = (xml: string) => xml.replace(/<w:(pPr|rPr)\b(?:(?!<\/w:\1>).)*<\/w:\1>/gs, '')
  .replace(/<w:ins [^>]*w:author="Ben"[^>]*>((?:(?!<\/w:ins>).)*)<\/w:ins>/gs, '‹$1›')
  .replace(/<w:bookmarkStart [^>]*>/g, '«').replace(/<w:bookmarkEnd [^>]*>/g, '»')
  .replace(/<w:ins [^>]*>/g, '[').replace(/<\/w:ins>/g, ']').replace(/<w:del [^>]*>/g, '(').replace(/<\/w:del>/g, ')')
  .replace(/<w:fldChar [^>]*"begin"[^>]*>/g, '{').replace(/<w:fldChar [^>]*"separate"[^>]*>/g, '|').replace(/<w:fldChar [^>]*"end"[^>]*>/g, '}')
  .replace(/<w:(?:instrText|delInstrText)[^>]*>[^<]*<\/w:(?:instrText|delInstrText)>/g, '=').replace(/<[^>]*>/g, '')
  .replaceAll('][', '').replaceAll(')(', '').replaceAll('‹', '<').replaceAll('›', '>');

const REFERENCE = '[{=]|[Chap}]', CAPTION = '[Figure {=|12}]', PAGE = '[Page {=]|12[}]', STRUCK = '({=)|(Chap})';
/** As Word writes a caption put in with Track Changes, with a cross-reference to all of its label and number, or to the number alone. */
const NAMED = '«[Figure {=]|[1}» first]', NUMBER = '[Figure «{=]|[2}» second]';
const CHAPTER = '[{=]|[Chapter 12}]';
type Act = (session: YrsSession, line: Line) => unknown;
interface Line { paraId: string; spot(shown: string): Parameters<YrsSession['deleteRange']>[0] }
const left = (how: 'acceptChange' | 'rejectChange', author?: string) => (session: YrsSession) => {
  const open = () => session.listRevisions().find((revision) => !author || revision.author === author);
  let decided = 0;
  for (let next = open(); next && decided < 9; next = open()) {
    session[how]({ revisionId: next.revisionId });
    decided += 1;
  }
  return decided;
};
const decide = (...which: Parameters<typeof left>): Act => (session) => expect(left(...which)(session)).toBeGreaterThan(0);
const accept = decide('acceptChange'), reject = decide('rejectChange');
const remove = (shown: string): Act => (session, { spot }) => session.deleteRange(spot(shown));
const over = (shown: string): Act => (session, { spot }) => session.replaceRange(spot(shown), 'XY');
const correct = (shown: string, by: string): Act => (session, { spot }) => {
  const { story, start } = spot(shown) as { story: string; start: { paraId: string; offset: number } };
  session.deleteRange(spot(shown));
  session.insertText({ story, ...start }, by);
};
const behind = (shown: string, typed: string): Act => (session, { spot }) => {
  const { story, end } = spot(shown) as { story: string; end: { paraId: string; offset: number } };
  session.insertText({ story, ...end }, typed);
};
const undo: Act = (session) => { while (session.undo()); };
const type: Act = (session, { paraId }) => session.insertText({ story: 'body', paraId, offset: 1 }, 'Q');
const ROWS: [name: string, line: string, acts: Act[], saved: string][] = [
  ['an accepted reference stays one', REFERENCE, [accept], 'abc{=|Chap}def'],
  ['an accepted caption number stays one', CAPTION, [accept], 'abcFigure {=|12}def'],
  ['an accepted page number behind words of its insertion stays one', PAGE, [accept], 'abcPage {=|12}def'],
  ['a reference whose deletion was rejected stays one', STRUCK, [reject], 'abc{=|Chap}def'],
  ['a rejected reference goes', REFERENCE, [reject], 'abcdef'],
  ['a reference whose deletion was accepted goes', STRUCK, [accept], 'abcdef'],
  ['a reference is open again when its accept is undone', REFERENCE, [accept, undo], 'abc[{=]|[Chap}]def'],
  ['a letter typed after the accept stands beside the field', REFERENCE, [accept, type], 'aQbc{=|Chap}def'],
  ['a page number stays without the words of its insertion', PAGE, [remove('Page ')], 'abc[{=]|12[}]def'],
  ['a reference stays around the letters left of it', REFERENCE, [remove('C')], 'abc[{=]|[hap}]def'],
  ['a reference stays around the letters left of it when one in the middle is deleted', REFERENCE, [remove('h')], 'abc[{=]|[Cap}]def'],
  ['a reference stays around a letter somebody typed into it', REFERENCE, [behind('Ch', 'X')], 'abc[{=]|[Ch]X[ap}]def'],
  ['an accepted reference stays around the letters left of it', REFERENCE, [accept, remove('p')], 'abc{=|Cha}def'],
  ['a page number stays open while some of the words beside it are', PAGE, [(session, { spot }) => session.acceptChange(spot('Pa'))], 'abcPa[ge {=]|12[}]def'],
  ['a page number keeps the bookmark that begins in one part of it and ends in another', '[«{=]|12[}»]', [type], 'aQbc[«{=]|12[}»]def'],
  ['a reference stays around the rest when a part of what it shows is rejected', '[{=]|[Ch]X[ap}]', [(session, { spot }) => session.rejectChange(spot('Ch'))], 'abc[{=]|X[ap}]def'],
  ['a reference goes with all it shows', REFERENCE, [remove('Chap')], 'abcdef'],
  ['a field in the insertions of two people stays when the one that shows it is accepted', '[{=]|<Chap}>', [decide('acceptChange', 'Ben')], 'abc{=|Chap}def'],
  ['a field in the insertions of two people goes when the one that shows it is rejected', '[{=]|<Chap}>', [decide('rejectChange', 'Ben')], 'abcdef'],
  ['a field is text when only one of two people whose insertions tell it was accepted', '[see {=]|<Chap}>', [decide('acceptChange', 'Ben')], 'abc[see ]Chapdef'],
  ['a field goes when the other one of the two was accepted', '[see {=]|<Chap}>', [decide('acceptChange', 'Ada')], 'abcsee <Chap>def'],
];
/** A caption stays a field beside the ends of its bookmark, which are left out of what is compared. */
const CAPTIONS: typeof ROWS = [
  ['a caption with a bookmark around its label and number', NAMED, [type], 'aQbc[Figure {=]|[1} first]def'],
  ['a caption with a bookmark around its number', NUMBER, [type], 'aQbc[Figure {=]|[2} second]def'],
  ['an accepted caption with a bookmark around its number', NUMBER, [accept], 'abcFigure {=|2} seconddef'],
  ['a caption with a bookmark around its number, without its label', NUMBER, [remove('Figure ')], 'abc[{=]|[2} second]def'],
];
/** Where nobody can tell what belongs to the field, its words stay, and no update of it writes them twice or over them. */
const TEXT: [name: string, line: string, acts: Act[], words: string][] = [
  ['its last letter corrected', CHAPTER, [correct('2', '3')], 'aQbcChapter 13def'],
  ['its first word replaced', CHAPTER, [correct('Chapter', 'Section')], 'aQbcSection 12def'],
  ['a letter in the middle of it corrected', '[{=]|[Section 3.2}]', [correct('3', '4')], 'aQbcSection 4.2def'],
  ['its last letters corrected in one stroke', '[{=]|[Section 3.2}]', [correct('3.2', '4.2')], 'aQbcSection 4.2def'],
  ['a letter in the middle of a page number corrected', '[Page {=]|123[}]', [correct('2', '4')], 'aQbcPage 143def'],
  ['a page number corrected by its first letter and behind its last', PAGE, [remove('1'), behind('2', '0')], 'aQbcPage 20def'],
  ['the two letters of a page number changed about', PAGE, [remove('1'), behind('2', '1')], 'aQbcPage 21def'],
  ['a caption number corrected so', '[Figure {=]|[12}]', [remove('1'), behind('2', 'a')], 'aQbcFigure 2adef'],
  ['its last letter deleted and another typed right ahead of it', REFERENCE, [remove('p'), behind('abc', 'Z')], 'aQbcZChadef'],
  ['its first letter deleted and another typed into it', REFERENCE, [remove('C'), behind('ha', 'X')], 'aQbchaXpdef'],
  ['a letter of it deleted and a word typed right behind it', REFERENCE, [remove('h'), behind('Cap', ' now')], 'aQbcCap nowdef'],
  ['its line cut in two inside it', REFERENCE, [(session, { spot }) => session.splitParagraph({ ...(spot('ap') as unknown as { start: { paraId: string; offset: number } }).start, story: 'body' })], 'aQbcCh'],
  ['the last letter of a page number corrected', PAGE, [correct('2', '3')], 'aQbcPage 13def'],
  ['its last letter deleted, and that undone', CHAPTER, [remove('2'), undo], 'aQbcChapter 12def'],
  ['typed over in an insertion', REFERENCE, [over('Chap')], 'aQbcXYdef'],
  ['a page number typed over', PAGE, [over('12')], 'aQbcPage XYdef'],
  ['a page number deleted behind which somebody typed', PAGE, [behind('12', ' or so'), remove('12')], 'aQbcPage  or sodef'],
  ['rejected around a letter that stands in no change', '[{=]|[Ch]X[ap}]', [reject], 'aQbcXdef'],
  ['rejected so in parts that each have an insertion', '[{=][|][Ch]X[ap][}]', [reject], 'aQbcXdef'],
  ['rejected so with the words beside it', '[see {=|Ch]X[ap}]', [reject], 'aQbcXdef'],
  ['deleted around a letter that stands in no change', '[{=]|[Ch]X[ap}]', [remove('Ch'), remove('ap')], 'aQbcXdef'],
  ['deleted so in parts that each have an insertion', '[{=][|][Ch]X[ap][}]', [remove('Ch'), remove('ap')], 'aQbcXdef'],
  ['deleted so behind words that are left', '[see {=]|[Ch]X[ap}]', [remove('Ch'), remove('ap')], 'aQbcsee Xdef'],
  ['the first of two page numbers side by side deleted', '[{=]|1[}{=]|2[}]', [remove('1')], 'aQbc2def'],
];
const opened: YrsSession[] = [];
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  for (const session of opened.splice(0)) session.destroy();
});
const lineOf = (session: YrsSession): Line => {
  const { paraId, text: shown } = session.paragraphs('body')[0]!;
  const place = (offset: number) => ({ paraId, offset });
  return { paraId, spot: (word) => ({ story: 'body', start: place(shown.indexOf(word)), end: place(shown.indexOf(word) + word.length) }) };
};
const savedBytes = async (session: YrsSession) => new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
const first = (bytes: Uint8Array) => picture(/<w:body>(.*?)<\/w:p>/s.exec(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']))![1]!);

for (const alone of readFieldsInChanges ? [true, false] : [false]) describe(alone ? 'in a document one person has open' : 'in a shared document', () => {
  const open = async (bytes: Uint8Array, initialize = true) => {
    readFieldsInChanges?.(alone);
    const session = openedAsSet(await createYrsSession({ clientId: 700 + opened.length }));
    opened.push(session);
    session.openDocx(bytes, initialize);
    return session;
  };
  // In a shared document nobody is shown a field that stands whole in an insertion: it goes with the words beside it.
  const WHOLE: typeof ROWS = [['a caption number without the words of its insertion', CAPTION, [remove('Figure ')], alone ? 'abc[{=|12}]def' : 'abcdef']];
  for (const [name, drawn, acts, saved] of [...ROWS, ...WHOLE]) test(name, async () => {
    const session = await open(makeDocx(`<w:p>${text('abc') + line(drawn) + text('def')}</w:p><w:p>${text('Last')}</w:p>`));
    session.beginUndoCapture();
    for (const act of acts) act(session, lineOf(session));
    const bytes = await savedBytes(session);
    expect(first(bytes)).toBe(saved);
    // Whatever is decided next, the field is whole or gone.
    for (const how of ['acceptChange', 'rejectChange'] as const) {
      const again = await open(bytes);
      left(how)(again);
      const next = first(await savedBytes(again));
      expect(next.replace(/[[\]()<>]/g, '')).toMatch(/^[^{=|}]*(?:\{=\|[^{=|}]+\}[^{=|}]*)?$/);
    }
  });

  for (const [name, drawn, acts, saved] of CAPTIONS) test(`stays a field: ${name}`, async () => {
    const session = await open(makeDocx(`<w:p>${text('abc') + line(drawn) + text('def')}</w:p><w:p>${text('Last')}</w:p>`));
    for (const act of acts) act(session, lineOf(session));
    expect(first(await savedBytes(session)).replace(/[«»]/g, '')).toBe(saved);
  });
  for (const [name, drawn, acts, words] of TEXT) test(`is text: ${name}`, async () => {
    const session = await open(makeDocx(`<w:p>${text('abc') + line(drawn) + text('def')}</w:p><w:p>${text('Last')}</w:p>`));
    session.beginUndoCapture();
    for (const act of acts) act(session, lineOf(session));
    type(session, lineOf(session));
    const saved = first(await savedBytes(session));
    expect(saved).not.toMatch(/[{=|}]/);
    expect(saved.replace(/[[\]()]/g, '')).toBe(words);
  });
});

test('a reference a colleague accepts while somebody types in its line stays one', async () => {
  readFieldsInChanges?.(false);
  const bytes = makeDocx(`<w:p>${text('abc') + line(REFERENCE) + text('def')}</w:p><w:p>${text('Last')}</w:p>`);
  const [session, colleague] = [await createYrsSession({ clientId: 701 }), await createYrsSession({ clientId: 702 })];
  opened.push(session, colleague);
  session.openDocx(bytes, true);
  colleague.openDocx(bytes, false);
  colleague.applyUpdate(session.encodeStateAsUpdate());
  accept(colleague, lineOf(colleague));
  type(session, lineOf(session));
  session.applyUpdate(colleague.encodeStateAsUpdate());
  expect(first(await savedBytes(session))).toBe('aQbc{=|Chap}def');
});
