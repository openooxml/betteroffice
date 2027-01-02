import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { type EditorSaveRecord, saveEditorDocument } from './editorSave';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const NAMES = ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const run = (inner: string) => `<w:r>${inner}</w:r>`;
const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
let number = 0;
const change = (name: string, author: string, day = '01') => () => `<w:${name} w:id="${number += 1}" w:author="${author}" w:date="2026-01-${day}T00:00:00Z">`;
const DRAWN: Record<string, () => string> = {
  '[': change('ins', 'Ada'),
  ']': () => '</w:ins>',
  '+': change('ins', 'Bo'),
  '*': change('ins', 'Ada', '02'),
  ';': () => '</w:ins>',
  '(': change('del', 'Bo'),
  ')': () => '</w:del>',
  '<': () => '<w:hyperlink w:anchor="a">',
  '>': () => '</w:hyperlink>',
  '{': () => mark('begin'),
  '=': () => run('<w:instrText xml:space="preserve"> TOC </w:instrText>'),
  '|': () => mark('separate'),
  '}': () => mark('end'),
  '«': () => '<w:permStart w:id="900" w:edGrp="everyone"/>',
  '»': () => '<w:permEnd w:id="900"/>',
};
/** The lines of a shape: `[]` an insertion, `*;` one of the same person a day later, `+;` and `()` an insertion and a deletion of somebody else's, `<>` a link, `«»` a passage everybody may edit, `{=|}` the marks and the code of a field, `/` the end of a line. */
const body = (shape: string) => shape.split('/').map(line => {
  const inner = line.replace(/[[\]*+;()<>{=|}«»]|[^[\]*+;()<>{=|}«»]+/g, (part, at: number) => {
    const text = line.slice(0, at).endsWith('(') ? 'w:delText' : 'w:t';
    return DRAWN[part]?.() ?? run(`<${text} xml:space="preserve">${part}</${text}>`);
  });
  return `<w:p w14:paraId="${(0x2b3c4d00 + (number += 1)).toString(16).toUpperCase()}" w14:textId="77777777">${inner}</w:p>`;
}).join('');
const drawn = (bytes: ArrayBuffer | Uint8Array) => {
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']);
  const open: string[] = [];
  for (const [tag, end, name] of xml.matchAll(/<(\/?)(\w[\w:]*)[^>]*>/g)) {
    if (end) expect(open.pop(), `${name} in ${xml}`).toBe(name!);
    else if (!tag.endsWith('/>')) open.push(name!);
  }
  expect(open).toEqual([]);
  const marks: Array<[RegExp, string]> = [[/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '='], [/<w:ins [^>]*>/g, '['], [/<\/w:ins>/g, ']'], [/<w:del [^>]*>/g, '('], [/<\/w:del>/g, ')'], [/<w:hyperlink [^>]*>/g, '‹'], [/<\/w:hyperlink>/g, '›'], [/<w:fldChar [^>]*"begin"[^>]*>/g, '{'], [/<w:fldChar [^>]*"separate"[^>]*>/g, '|'], [/<w:fldChar [^>]*"end"[^>]*>/g, '}'], [/<w:permStart [^>]*>/g, '«'], [/<w:permEnd [^>]*>/g, '»'], [/<\/w:p>/g, '/'], [/<[^>]*>/g, ''], [/\]\[|\[\]/g, '']];
  return marks.reduce((text, [from, to]) => text.replace(from, to), xml.slice(xml.indexOf('<w:body>')));
};
const marksOf = (file: string) => file.replace(/[^{=|}]/g, '');
const wordsOf = (file: string) => file.replace(/[[\]()‹›{=|}]/g, '');
/** What is wrong with the fields of a file, and what stands in the code of one. */
const faults = (file: string) => {
  const open: boolean[] = [], found: string[] = /\|\}/.test(file.replace(/[[\]‹›]/g, '')) ? ['a field that shows nothing'] : [];
  for (const at of file) {
    if (at === '{') open.push(false);
    else if (at === '|' && (open.length === 0 || open.at(-1))) found.push('a separator too many');
    else if (at === '|') open[open.length - 1] = true;
    else if (at === '}' && !open.pop()) found.push('an end without its separator');
    else if (/[A-Za-z0-9]/.test(at) && open.includes(false)) found.push(`${at} in a code`);
  }
  return open.length > 0 ? [...found, 'a beginning without its end'] : found;
};

const sessions: YrsSession[] = [];
let clientId = 45900;
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
  readFieldsInChanges?.(false);
});

const WAYS = (readFieldsInChanges ? [true, false] : [false]).flatMap(alone => [false, true].map(whole => ({ alone, whole, how: `${alone ? 'one person alone' : 'shared'}${whole ? ', the whole file' : ''}` })));
async function opened(shape: string | ArrayBuffer, alone: boolean) {
  readFieldsInChanges?.(alone);
  const source = typeof shape === 'string' ? makeDocx(body(shape), '', NAMES) : new Uint8Array(shape);
  const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
  sessions.push(session);
  session.openDocx(source, true);
  return { session, source: drawn(source), document: session.materializeDocx()! };
}
/** The file of a save, and the one of the next, over the first as an editor does it, behind a new line at the end. */
async function saves(session: YrsSession, opened: NonNullable<ReturnType<YrsSession['materializeDocx']>>, whole: boolean) {
  const record: EditorSaveRecord = { full: whole }, found: Array<{ bytes: ArrayBuffer; file: string; shown: string }> = [];
  let document = opened;
  for (const next of [() => {}, () => mine(lines(session).length - 1)(session)]) {
    next();
    document = yrsToDocument(session, document);
    document.originalBuffer = await saveEditorDocument(session, document, [], record);
    found.push({ bytes: document.originalBuffer!, file: drawn(document.originalBuffer!), shown: `${lines(session).map(({ text }) => text).join('/')}/` });
  }
  return found;
}

const lines = (session: YrsSession) => session.paragraphs('body');
const place = (session: YrsSession, line: number, offset: number) => ({ story: 'body', paraId: lines(session)[line]!.paraId, offset });
const type = (line: number, offset: number, text = 'X') => (session: YrsSession) => void session.insertText(place(session, line, offset), text);
const remove = (line: number, word: string) => (session: YrsSession) => {
  const { paraId, text } = lines(session)[line]!, offset = text.indexOf(word);
  expect(offset, `${word} in ${text}`).toBeGreaterThanOrEqual(0);
  session.deleteRange({ story: 'body', start: { paraId, offset }, end: { paraId, offset: offset + word.length } });
};
/** A line of somebody's own ahead of another one. */
const mine = (line: number) => (session: YrsSession) => {
  session.insertText(place(session, line, 0), 'X');
  session.splitParagraph(place(session, line, 1));
};
const decide = (act: 'acceptChange' | 'rejectChange') => (session: YrsSession) => {
  for (let change = session.listRevisions()[0]; change; change = session.listRevisions()[0]) session[act]({ revisionId: change.revisionId });
};

describe('a field that Word put in with Track Changes on and that stands in several lines', () => {
  const GONE = '', STAYS = null;
  const ROWS: Array<[name: string, shape: string, acts: Array<(session: YrsSession) => void>, marks: string | null]> = [
    ['a letter in both its lines, its separator in the second', 'A[{=]/[|]x[}]B', [type(0, 0), type(1, 0)], GONE],
    ['a letter in the first and the last line, its separator in one between', 'bn[{=]/|cu/[db}]', [type(0, 2), type(2, 1)], GONE],
    ['a line joined to the first one, its separator in the second', 'ag/[bn{=]/|[cu]/[db}]', [type(3, 1), type(0, 0)], GONE],
    ['what two lists show beside each other deleted, a letter in the rest of both', '[{=]|[One]/[Two][}]/Between/[{=]|[Three]/[Four][}]', [type(0, 1), remove(1, 'Two'), remove(3, 'Three'), type(4, 1)], GONE],
    ['a letter in the line two lists share, the end and the beginning in one change', '[{=]|[One]/[Two][}{=]|[Three]/[Four][}]', [type(1, 1)], GONE],
    ['a letter in the line two lists share, the end and the beginning in two changes', '[{=]|[One]/[Two][}][{=]|[Three]/[Four][}]', [type(1, 1)], STAYS],
    ['a letter in each line of a list in a list', '[{=]|[One][{=]|[Two]/[Three][}]/[Four][}]', [type(0, 1), type(1, 1), type(2, 1)], STAYS],
    ['a letter in the last line, its beginning in a line of its own', '[{=]|/[One]/[Two][}]', [type(2, 1)], STAYS],
  ];
  for (const { alone, whole, how } of WAYS) {
    for (const [name, shape, acts, marks] of ROWS) it(`is whole or not there: ${name}, ${how}`, async () => {
      const { session, source, document } = await opened(`${shape}/Last`, alone);
      for (const act of acts) act(session);
      for (const { file, shown } of await saves(session, document, whole)) {
        expect(faults(file), file).toEqual([]);
        expect(marksOf(file), file).toBe(marks ?? marksOf(source));
        expect(wordsOf(file), file).toBe(shown);
      }
    });
    for (const line of [0, 1, 2]) it(`loses no entry, link or page number to a letter in line ${line + 1}: ${how}`, async () => {
      for (const shape of [alone ? '[{=]|<[One]>/<[Two]>/<[Three]>[{=]|[12}][}]' : '[{=]|<[One]>/<[Two]>/<[Three][{=]|[12}]>[}]', '[{=|]<[One]>/<[Two]>/<[Three]>[}]', '[{=]|<[One]>/<[Two]>/<[Three]>/[}]']) {
        const { session, document } = await opened(`${shape}/Last`, alone);
        type(line, 0)(session);
        for (const { file } of await saves(session, document, whole)) {
          const words = (text: string) => [...text.replace(/[^A-Za-z0-9]/g, '')].sort().join('');
          expect(faults(file), file).toEqual([]);
          expect(words(file).replace('XX', 'X'), file).toBe(words(`X${shape}Last`));
          expect(file.match(/‹/g)?.length, file).toBe(shape.match(/</g)?.length);
        }
      }
    });
    it(`leaves the last number in its own field where one change ends that and the list: ${how}`, async () => {
      for (const [act, line] of [[type(2, 0), 'X[Three{=]|12[}}]'], [type(2, 5), '[Three]X[{=]|12[}}]'], [type(0, 1), '[Three{=]|12[}}]'], [remove(2, '12'), '[Three]']] as const) {
        const { session, document } = await opened('[{=]|[One]/[Two]/[Three][{=]|12[}}]/Last', alone);
        act(session);
        for (const { file, shown } of await saves(session, document, whole)) {
          expect(faults(file), file).toEqual([]);
          expect(file.split('/')[2], file).toBe(line);
          expect(wordsOf(file), file).toBe(shown);
        }
      }
    });
    it(`takes no letter into the code when a field stands in it: ${how}`, async () => {
      const { session, document } = await opened('A[{=][{=|]1[}][=|]May/x[}]B/Last', alone);
      type(0, lines(session)[0]!.text.indexOf('May'))(session);
      for (const { file } of await saves(session, document, whole)) expect(file.replace(/\{[^{}|]*(?:\{[^{}]*\}[^{}|]*)*\|/g, ''), file).toContain('X');
    });
    // An ordinary save writes the lines nobody edited as their source bytes, with the marks that stand in them.
    for (const act of ['acceptChange', 'rejectChange'] as const) it(`is not left open around somebody's line after ${act} of all it shows: ${how}`, async () => {
      for (const [shape, line] of [['Head [{=]|/[One]/[Two]/[}]Next/Last', 1], ['First/Head [{=]|/[One]/[Two]/[}]Next/Last', 2], ['Head [{=]|/[One]/[Two][}]/Last', 1]] as const) {
        const { session, document } = await opened(shape, alone);
        for (const step of [mine(line), ...(line === 2 ? [mine(0), mine(0), mine(0)] : []), decide(act)]) step(session);
        for (const { file, shown } of await saves(session, document, whole)) {
          expect(faults(file), file).toEqual([]);
          if (whole) expect(marksOf(file), file).toBe('');
          expect(wordsOf(file), file).toBe(shown);
        }
      }
    });
    it(`stays where its entries stand in no change and its beginning in a line of its own: ${how}`, async () => {
      for (const act of [type(2, 0), type(2, 4), mine(1)]) {
        const { session, source, document } = await opened('Head [{=]|/One/[}]Next/Last', alone);
        act(session);
        type(lines(session).length - 2, 0)(session);
        for (const { file, shown } of await saves(session, document, whole)) {
          expect(marksOf(file), file).toBe(marksOf(source));
          expect(wordsOf(file), file).toBe(shown);
        }
      }
    });
    if (!alone) it(`is saved as before beside a passage everybody may edit, which takes in nothing: ${how}`, async () => {
      for (const [shape, free] of [
        ['First/[{=|One]«[Two]/<[Three]>[}]»Next/Last', 'TwoThreeNext'],
        ['First/[One{=]|«[Two]»[{=|0}]/Three[}]/Last', 'Two'],
        ['«First»/[{=]|[One]/[Two][}]/«Next»/Last', 'FirstNext'],
      ] as const) for (const act of [(session: YrsSession) => void session.mergeParagraphs('body', lines(session)[0]!.paraId), type(1, 0), type(0, 0)]) {
        const { session, document } = await opened(shape, alone);
        for (const step of [act, type(1, 0)]) step(session);
        for (const { file } of await saves(session, document, whole)) {
          expect(faults(file), file).toEqual([]);
          const open = [...file.replace(/[[\]‹›{=|}/]/g, '').matchAll(/«([^»]*)»/g)].map(([, held]) => held!.replaceAll('X', '')).join('');
          expect([...open].filter(letter => !free.includes(letter)), file).toEqual([]);
        }
      }
    });
    for (const [name, shape] of Object.entries({
      'the first entry': '[{=]|[One]+ more;/[Two]/[Three][}]/Last',
      'a middle entry': '[{=]|[One]/[Two]+ more;/[Three][}]/Last',
      'the last entry': '[{=]|[One]/[Two]/[Three]+ more;[}]/Last',
      'the first entry, its end in a line of its own': '[{=]|[One]+ more;/[Two]/[}]/Last',
      'words struck in the first and the last entry': '[{=]|[One] of( all)/[Two]/[Three]( too)[}]/Last',
    })) for (const act of ['acceptChange', 'rejectChange'] as const) it(`stays after ${act} of what somebody else changed in it: ${name}, ${how}`, async () => {
      const { session, source, document } = await opened(shape, alone);
      const others = session.listRevisions().filter(({ author }) => author === 'Bo');
      expect(others.length).toBeGreaterThan(0);
      for (const { revisionId } of others) session[act]({ revisionId });
      for (const { file, shown } of await saves(session, document, whole)) {
        expect(marksOf(file), file).toBe(marksOf(source));
        expect(wordsOf(file), file).toBe(shown);
      }
      // Once the list itself is decided, its marks go with the rest.
      decide(act)(session);
      type(0, 0)(session);
      for (const { file } of await saves(session, document, whole)) expect(marksOf(file), file).toBe('');
    });
    it(`stays where its own first word goes and a word of somebody else stays: ${how}`, async () => {
      for (const act of [remove(0, 'One'), (session: YrsSession) => void session.rejectChange({ revisionId: session.listRevisions().find(({ author }) => author === 'Ada')!.revisionId })]) {
        const { session, source, document } = await opened('[{=]|[One]+ more;/[Two]/[Three][}]/Last', alone);
        act(session);
        expect(lines(session)[0]!.text).toBe(' more');
        for (const { file, shown } of await saves(session, document, whole)) {
          expect(marksOf(file), file).toBe(marksOf(source));
          expect(wordsOf(file), file).toBe(shown);
        }
      }
    });
    for (const act of ['acceptChange', 'rejectChange'] as const) it(`stays after ${act} of a word its own author added a day later: ${how}`, async () => {
      const { session, source, document } = await opened('[{=]|[One]* more;/[Two]/[Three]* too;[}]/Last', alone);
      const later = session.listRevisions().filter(({ date }) => date.startsWith('2026-01-02'));
      expect(later).toHaveLength(2);
      for (const { revisionId } of later) session[act]({ revisionId });
      for (const { file, shown } of await saves(session, document, whole)) {
        expect(marksOf(file), file).toBe(marksOf(source));
        expect(wordsOf(file), file).toBe(shown);
      }
    });
    it(`goes when it is rejected and somebody else's word in it was accepted: ${how}`, async () => {
      for (const shape of ['[{=]|[One]+ more;/[Two]/[}]/Last', '[{=]|[One]+ more;/[Two]/[Three]+ too;[}]/Last']) {
        const { session, document } = await opened(shape, alone);
        for (const { revisionId } of session.listRevisions().filter(({ author }) => author === 'Bo')) session.acceptChange({ revisionId });
        decide('rejectChange')(session);
        expect(lines(session)[0]!.text).toBe(' more');
        for (const { file, shown } of await saves(session, document, whole)) {
          expect(marksOf(file), file).toBe('');
          expect(wordsOf(file), file).toBe(shown);
        }
      }
    });
    it(`stays after all is accepted where somebody else wrote its first and its last entry: ${how}`, async () => {
      const { session, source, document } = await opened('[{=]|+One;/[Two]/+Three;[}]/Last', alone);
      decide('acceptChange')(session);
      for (const { file, shown } of await saves(session, document, whole)) {
        expect(marksOf(file), file).toBe(marksOf(source));
        expect(wordsOf(file), file).toBe(shown);
      }
    });
    it(`goes with the last of its entries: ${how}`, async () => {
      for (const shape of ['Head [{=]|/One/Two/[}]Next/Last', 'Head [{=]|/[One]/[Two]/[}]Next/Last']) {
        const { session, document } = await opened(shape, alone);
        const [, first, , end] = lines(session);
        session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: 0 }, end: { paraId: end!.paraId, offset: 0 } });
        type(lines(session).length - 2, 0)(session);
        for (const { file, shown } of await saves(session, document, whole)) {
          expect(marksOf(file), file).toBe('');
          expect(wordsOf(file), file).toBe(shown);
        }
      }
    });
    it(`keeps what nobody is shown beside two marks in one change: ${how}`, async () => {
      // One person alone opens the two beginnings as an object of its own.
      const shapes = [['[{=]|[One]/[{=]|<[12]>[}}]', 1], ['[{=|{=|]One[{=|12}][}]/[Two][}]', 0]] as const;
      for (const [shape, line] of shapes.slice(0, alone ? 1 : 2)) {
        const { session, document } = await opened(`${shape}/Last`, alone);
        type(line, 0)(session);
        const inner = (text: string) => [...text.replace(/[^a-z0-9]/g, '')].sort().join('');
        for (const { file } of await saves(session, document, whole)) {
          expect(faults(file), file).toEqual([]);
          expect(inner(file), file).toBe(inner(`${shape}Last`));
        }
      }
    });
    it(`stays without the page number somebody deleted in its first entry: ${how}`, async () => {
      const { session, document } = await opened('[{=]|[One][{=]|[12][}]/[Two][}]/Last', alone);
      remove(0, '12')(session);
      for (const { file, shown } of await saves(session, document, whole)) {
        expect(marksOf(file), file).toBe('{=|}');
        expect(wordsOf(file), file).toBe(shown);
      }
    });
    it(`leaves a letter typed for the last one of its last line outside: ${how}`, async () => {
      const { session, document } = await opened('[{=]|[One]/[Two][}]Next/Last', alone);
      for (const step of [remove(1, 'o'), type(1, 2)]) step(session);
      for (const { file } of await saves(session, document, whole)) {
        expect(marksOf(file), file).toBe('{=|}');
        expect(file.replace(/[[\]]/g, ''), file).toContain('/Tw}XNext/');
      }
    });
    for (const first of [1, 16, 31, 46]) it(`loses no word and breaks no field in random documents somebody types in, ${first} to ${first + 14}: ${how}`, async () => {
      let stayed = 0;
      for (let seed = first; seed < first + 15; seed += 1) {
        let state = (seed * 2654435761 + (alone ? 977 : 131)) >>> 0, letter = 0;
        const below = (count: number) => {
          for (const by of [13, -17, 5]) state = (state ^ (by > 0 ? state << by : state >>> -by)) >>> 0;
          return state % count;
        };
        const word = () => String.fromCharCode(97 + (letter += 1) % 26).repeat(2);
        const entry = () => {
          const shown = below(4) ? `[${word()}]` : word(), page = below(3) ? '' : `[{=${below(2) ? '|' : ']|['}${below(9)}}]`;
          return below(3) ? shown + page : alone ? `<${shown}>${page}` : `<${shown}${page}>`;
        };
        const field = () => Array.from({ length: 2 + below(3) }, (_, at, count = 0) => `${at > count ? '' : `${below(3) ? '' : word()}[{=${below(3) ? ']|' : '|]'}`}${at === 0 && below(5) === 0 ? '' : entry()}`).join('/');
        const end = () => `${below(4) ? `${below(4) ? '' : '/'}[}]` : `/[${word()}][{=]|${below(9)}[}}]`}${below(3) ? '' : word()}`;
        const shape = ['ag', ...Array.from({ length: 1 + below(2) }, () => `${field()}${end()}`), 'Last'].join('/');
        const { session, source, document } = await opened(shape, alone);
        for (let act = 0; act <= below(3); act += 1) {
          const line = below(lines(session).length), offset = below(session.paragraphSpans('body')[line]!.length + 1);
          if (below(3)) type(line, offset)(session);
          else session.splitParagraph(place(session, line, offset));
        }
        const inner = (text: string) => [...text.replace(/[^a-z0-9]/g, '')].sort().join('');
        const files = await saves(session, document, whole);
        if (marksOf(files[0]!.file) === marksOf(source)) stayed += 1;
        // Somebody opens the file and goes on in it.
        const again = await opened(files[0]!.bytes, alone), count = lines(again.session).length;
        for (let act = 0; act < 3; act += 1) {
          const line = below(count), offset = below(again.session.paragraphSpans('body')[line]!.length + 1);
          if (act < 2) type(line, offset)(again.session);
          else again.session.splitParagraph(place(again.session, line, offset));
        }
        for (const { file, shown } of [...files, ...(await saves(again.session, again.document, whole))]) {
          expect(faults(file), `${seed}: ${source} -> ${file}`).toEqual([]);
          expect(inner(file), `${seed}: ${source} -> ${file}`).toBe(inner(source));
          // All that is shown stands there, line by line and in its order, among what nobody is shown.
          const held = wordsOf(file).split('/');
          for (const [line, text] of shown.split('/').entries()) {
            let at = 0;
            for (const letter of text) at = held[line]!.indexOf(letter, at) + 1 || Infinity;
            expect(at, `${seed}, line ${line + 1}: ${shown} -> ${file}`).toBeLessThan(Infinity);
          }
        }
      }
      expect(stayed).toBeGreaterThan(11);
    });
  }
});
