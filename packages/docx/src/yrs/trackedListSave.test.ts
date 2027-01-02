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

const NAMES = ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t>${text}</w:t>`);
const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const code = (text: string) => run(`<w:instrText xml:space="preserve"> ${text} </w:instrText>`);
let change = 40;
const ins = (inner: string) => `<w:ins w:id="${change += 1}" w:author="Ada" w:date="2026-01-01T00:00:00Z">${inner}</w:ins>`;
let id = 0x1a2b3c00;
const p = (inner: string) => `<w:p w14:paraId="${(id += 1).toString(16).toUpperCase()}" w14:textId="77777777">${inner}</w:p>`;
const page = (name: string) => ins(mark('begin') + code(`PAGEREF ${name} \\h`)) + mark('separate') + ins(t('12') + mark('end'));
/** An entry as a link, its words in the change too; a document others can have open shows them only outside one. */
const linked = (name: string, alone: boolean) => {
  const words = t(name), field = mark('begin') + code(`PAGEREF ${name} \\h`) + mark('separate') + t('12') + mark('end');
  return `<w:hyperlink w:anchor="${name}" w:history="1">${alone ? ins(words) + ins(field) : words + field}</w:hyperlink>`;
};
const OPEN = () => ins(mark('begin') + code('TOC \\o "1-3" \\h')) + mark('separate');
const CLOSE = () => ins(mark('end'));
/** A list of contents as Word writes one that somebody put in with Track Changes on. */
const list = (entries: string[], own = false) => entries.map((entry, at) =>
  p((at === 0 ? OPEN() : '') + entry + (at === entries.length - 1 && !own ? CLOSE() : ''))).join('') + (own ? p(CLOSE()) : '');
const names = (count: number, as: string) => Array.from({ length: count }, (_, at) => `${as}${at}x`);
const LISTS: Record<string, (alone: boolean) => string> = {
  'three entries': () => list(names(3, 'Entry').map(name => ins(t(name)))),
  'forty entries': () => list(names(40, 'Entry').map(name => ins(t(name)))),
  'three entries whose end stands in a line of its own': () => list(names(3, 'Entry').map(name => ins(t(name))), true),
  'entries with page numbers': () => list(names(3, 'Entry').map(name => ins(t(name)) + page(name))),
  'entries with page numbers in links': alone => list(names(3, 'Entry').map(name => linked(name, alone))),
  'a list in a content control': alone => `<w:sdt><w:sdtPr><w:id w:val="7"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${p(t('Contents'))}${list(names(3, 'Entry').map(name => linked(name, alone)), true)}</w:sdtContent></w:sdt>`,
  'two lists': () => list(names(3, 'Entry').map(name => ins(t(name)))) + p(t('Between')) + list(names(2, 'Other').map(name => ins(t(name)))),
};

/** A line of a list, which may stand in the body or in a content control. */
type Entry = { story: string; paraId: string; width: number };
type Act = (session: YrsSession, entry: Entry) => void;
const at = ({ story, paraId }: Entry, offset: number) => ({ story, paraId, offset });
const gone = (from: Entry, start: number, to: Entry, end: number) => ({ story: from.story, start: { paraId: from.paraId, offset: start }, end: { paraId: to.paraId, offset: end } });
const ACTS: Record<string, Act> = {
  'a letter typed in': (session, entry) => void session.insertText(at(entry, 2), 'Q'),
  'a letter typed ahead of': (session, entry) => void session.insertText(at(entry, 0), 'Q'),
  'a letter typed behind': (session, entry) => void session.insertText(at(entry, entry.width), 'Q'),
  'a letter deleted in': (session, entry) => void session.deleteRange(gone(entry, 2, entry, 3)),
  'Enter pressed in': (session, entry) => void session.splitParagraph(at(entry, 2)),
};

/** The body: `[]` an insertion, `{=|}` the marks and the code of a field, `/` the end of a line. */
const drawn = (bytes: Uint8Array) => {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const marks: Array<[RegExp, string]> = [[/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '='], [/<w:ins [^>]*>/g, '['], [/<\/w:ins>/g, ']'], [/<w:fldChar [^>]*"begin"[^>]*>/g, '{'], [/<w:fldChar [^>]*"separate"[^>]*>/g, '|'], [/<w:fldChar [^>]*"end"[^>]*>/g, '}'], [/<\/w:p>/g, '/'], [/<[^>]*>/g, ''], [/\]\[|\[\]/g, '']];
  return marks.reduce((text, [from, to]) => text.replace(from, to), xml.slice(xml.indexOf('<w:body>')));
};
const marksOf = (text: string) => text.replace(/[^{=|}]/g, '');
const words = (text: string) => text.replace(/[[\]{=|}]/g, '');

const sessions: YrsSession[] = [];
let clientId = 45100;
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
  readFieldsInChanges?.(false);
});

/** Does `edit`, saves, types in the last line, saves, and gives both files with the source. */
async function saved(alone: boolean, whole: boolean, body: string, edit: (session: YrsSession, entries: Entry[]) => void) {
  readFieldsInChanges?.(alone);
  const source = makeDocx(p(t('First')) + body + p(t('Last')), '', NAMES);
  const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
  sessions.push(session);
  session.openDocx(source, true);
  const linesOf = (story: string) => session.paragraphs(story).map(({ paraId, text }, line) => ({ story, paraId, text, width: session.paragraphSpans(story)[line]!.length }));
  const entries = session.storyIds().flatMap(linesOf).filter(({ text }) => /^(?:Entry|Other)/.test(text));
  const record: EditorSaveRecord = { full: whole };
  let document = session.materializeDocx()!;
  const files: string[] = [];
  for (const step of [() => edit(session, entries), () => void session.insertText({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 1 }, 'Z')]) {
    step();
    document = yrsToDocument(session, document);
    const bytes = await saveEditorDocument(session, document, [], record);
    document.originalBuffer = bytes;
    files.push(drawn(new Uint8Array(bytes)));
  }
  return { source: drawn(source), files, shown: session.storyIds().flatMap(linesOf).map(({ text }) => text) };
}

describe('a list of contents that Word put in with Track Changes on', () => {
  for (const alone of readFieldsInChanges ? [true, false] : [false]) for (const whole of [false, true]) for (const [name, body] of Object.entries(LISTS)) {
    const how = `${alone ? 'one person alone' : 'shared'}${whole ? ', the whole file' : ''}`;
    for (const [act, edit] of Object.entries(ACTS)) for (const where of ['the first', 'a middle', 'the last'] as const) {
      it(`stays a field after ${act} ${where} entry: ${name}, ${how}`, async () => {
        const { source, files, shown } = await saved(alone, whole, body(alone), (session, entries) =>
          edit(session, entries[where === 'the first' ? 0 : where === 'a middle' ? 1 : entries.length - 1]!));
        for (const [save, file] of files.entries()) {
          expect(marksOf(file), `save ${save + 1}: ${file}`).toBe(marksOf(source));
          // Its beginning and its end are still Ada's insertion.
          expect(file).toMatch(/\/\[?Q?\[?\{=\]\|/);
        }
        expect(words(files[1]!).split('/').filter(Boolean).sort()).toEqual(shown.filter(Boolean).sort());
      });
    }
    for (const act of ['acceptChange', 'rejectChange'] as const) {
      it(`leaves no open change around a line of somebody else after ${act} of everything: ${name}, ${how}`, async () => {
        let decided = 0;
        const { source, files } = await saved(alone, whole, body(alone), (session, entries) => {
          session.insertText(at(entries[1]!, 0), 'Mine');
          session.splitParagraph(at(entries[1]!, 4));
          for (let change = session.listRevisions()[0]; change; change = session.listRevisions()[0], decided += 1) session[act]({ revisionId: change.revisionId });
        });
        for (const file of files) {
          const open = [...file.matchAll(/\[([^\]]*)\]/g)].map(([, inner]) => inner!).join('');
          expect(open.replace(/[{=|}]/g, ''), file).toBe('');
          expect(words(file)).toContain('/Mine/');
          // Where no word of the list stands in a change nobody was asked, and it stays as it is.
          if (decided === 0) {
            expect(marksOf(file), file).toBe(marksOf(source));
            continue;
          }
          // No list is left open around it.
          const ahead = marksOf(file.slice(0, file.indexOf('Mine')));
          expect([...ahead].filter(mark => mark === '{').length, file).toBe([...ahead].filter(mark => mark === '}').length);
        }
      });
    }
    it(`stays a field when one of its entries is deleted whole: ${name}, ${how}`, async () => {
      const { files, shown } = await saved(alone, whole, body(alone), (session, entries) =>
        void session.deleteRange(gone(entries[1]!, 0, entries[2]!, 0)));
      for (const file of files) {
        const marks = marksOf(file);
        expect(marks.startsWith('{=|'), file).toBe(true);
        expect([...marks].filter(mark => mark === '{').length, file).toBe([...marks].filter(mark => mark === '}').length);
      }
      expect(words(files[1]!).split('/').filter(Boolean).sort()).toEqual(shown.filter(Boolean).sort());
    });
  }
});
