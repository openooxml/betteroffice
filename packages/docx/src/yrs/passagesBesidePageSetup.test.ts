import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { holdsPassages } from '../docx/modelSave';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const sessions: YrsSession[] = [];
beforeAll(async () => {
  const wasm = resolve(import.meta.dir, '../wasm/generated');
  await preloadEditWasm(new Uint8Array(readFileSync(`${wasm}/edit/docx_edit_bg.wasm`)));
  await preloadOpcWasm(new Uint8Array(readFileSync(`${wasm}/opc/ooxml_opc_bg.wasm`)));
}, 30_000);
afterEach(() => { sessions.splice(0).forEach((session) => session.destroy()); });

const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${RELATIONS}"`;
const START = '<w:permStart w:id="1" w:edGrp="everyone"/>';
const END = '<w:permEnd w:id="1"/>';

let paragraphs = 0;
/** A line; `[` and `]` are the ends of a passage that may be edited, `{` the start of one for the first column of a table. */
const line = (content: string, ids = true) => `<w:p${ids ? ` w14:paraId="1000${(paragraphs += 1).toString(16).padStart(4, '0').toUpperCase()}"` : ''}>${content.split(/([[\]{])/).filter(Boolean).map((piece) =>
  ({ '[': START, ']': END, '{': START.replace('/>', ' w:colFirst="0" w:colLast="0"/>') })[piece] ?? `<w:r><w:t xml:space="preserve">${piece}</w:t></w:r>`).join('')}</w:p>`;
const row = (...cells: string[]) => `<w:tr>${cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join('')}</w:tr>`;
const table = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`;

function docx(body: string, header = line('Top')): Uint8Array {
  const part = (name: string, type: string) => `<Override PartName="/word/${name}.xml" ContentType="${OFFICE}.${type}+xml"/>`;
  const relation = (id: string, type: string, target: string) => toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="${id}" Type="${RELATIONS}/${type}" Target="${target}"/></Relationships>`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${part('document', 'document.main')}${part('header1', 'header')}</Types>`)],
    ['_rels/.rels', relation('rId1', 'officeDocument', 'word/document.xml')],
    ['word/_rels/document.xml.rels', relation('rIdH', 'header', 'header1.xml')],
    ['word/header1.xml', toBytes(`<w:hdr ${W}>${header}</w:hdr>`)],
    ['word/document.xml', toBytes(`<w:document ${W}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)],
  ])));
}

/**
 * The words of `xml` that somebody may edit: those between the ends of its passage. Of one for some columns Word opens those cells
 * in each table it reaches, and the lines outside only where it ends outside too.
 */
function open(xml: string): string[] {
  const words: { text: string; at: number; cells: number[] }[] = [];
  const cells: number[] = [];
  let start: { at: number; depth: number; columns?: [number, number] } | undefined;
  let end: { at: number; depth: number } | undefined;
  for (const { 0: tag, 1: text, index: at } of xml.matchAll(/<w:tbl>|<\/w:tbl>|<w:tr[ >]|<\/w:tc>|<w:permStart [^>]*>|<w:permEnd [^>]*>|<w:t(?: [^>]*)?>([^<]*)</g)) {
    if (tag === '<w:tbl>') cells.push(0);
    else if (tag === '</w:tbl>') cells.pop();
    else if (tag.startsWith('<w:tr')) cells[cells.length - 1] = 0;
    else if (tag === '</w:tc>') cells[cells.length - 1]! += 1;
    else if (tag.startsWith('<w:permStart')) {
      const named = /w:colFirst="(\d+)" w:colLast="(\d+)"/.exec(tag);
      start = { at, depth: Math.max(0, cells.length - 1), ...(named && { columns: [Number(named[1]), Number(named[2])] }) };
    } else if (tag.startsWith('<w:permEnd')) end = { at, depth: cells.length };
    else words.push({ text: text!, at, cells: [...cells] });
  }
  return words.filter((word) => {
    if (!start || !end || word.at < start.at || word.at > end.at) return false;
    const cell = word.cells[start.depth];
    return !start.columns || (cell === undefined ? end.depth <= start.depth : cell >= start.columns[0] && cell <= start.columns[1]);
  }).map(({ text }) => text);
}
const shown = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, text]) => text).join('');

const find = (session: YrsSession, text: string) => session.storyIds().flatMap((story) => session.paragraphs(story).map((found) => ({ ...found, story }))).find((found) => found.text === text)!;
const join = (session: YrsSession, first: string, second: string) => {
  const [one, next] = [find(session, first), find(session, second)];
  session.deleteRange({ story: one.story, start: { paraId: one.paraId, offset: first.length }, end: { paraId: next.paraId, offset: 0 } });
};
/** Deletes the row of the table in the cell of `line` in which a cell holds `text`. */
const innerRowGoes = (session: YrsSession, line: string, row: number) => {
  const at = { story: find(session, line).story, tableIndex: 0, row, column: 0 };
  session.deleteRow({ anchor: at, head: at });
};
const at = (row: number, column = 0) => ({ story: 'body', tableIndex: 0, row, column });

const inner = (...rows: string[]) => table(...rows.map((text) => row(line(text)))).replace('<w:gridCol w:w="4000"/>', '');
/** Another table, in whose cell there is one. */
const beside = () => table(row(line('Cell') + inner('one', 'two') + line(''))).replace('<w:gridCol w:w="4000"/>', '');
/** The first column of two rows may be edited. */
const columns = () => line('Before') + table(row(line('{open1'), line('locked1')), row(line('open2'), line('locked2]')), row(line('locked3'), line('locked4'))) + line('After');

/** What is edited beside the page setup, and all words of the saved text. */
const EDITS: Record<string, [body: () => string, edit: (session: YrsSession) => void, words: string]> = {
  'the locked line behind it is joined to it': [() => line('[open1') + line('open2') + line(']locked') + line('After') + beside(), (session) => {
    join(session, 'open2', 'locked');
    innerRowGoes(session, 'Cell', 1);
  }, 'open1open2lockedAfterCellone'],
  'the locked line behind it is joined to it in a cell': [() => line('Before') + table(row(line('[open1') + line('open2') + line(']locked'), line('locked2'))) + line('After') + beside(), (session) => {
    join(session, 'open2', 'locked');
    innerRowGoes(session, 'Cell', 1);
  }, 'Beforeopen1open2lockedlocked2AfterCellone'],
  'its line is joined to the next in a file without ids': [() => line('locked1[', false) + line(']locked2', false) + line('After', false), (session) => join(session, 'locked1', 'locked2'), 'locked1locked2After'],
  'Enter is pressed in the line ahead and its row goes': [() => line('Before') + table(row(line('locked') + inner('locked1[open]', 'two') + line(''), line('locked2'))) + line('After'), (session) => {
    const { story, paraId } = find(session, 'locked');
    session.splitParagraph({ story, paraId, offset: 3 });
    innerRowGoes(session, 'ked', 0);
  }, 'Beforelockedtwolocked2After'],
  'the first row of its columns goes': [columns, (session) => session.deleteRow({ anchor: at(0), head: at(0) }), 'Beforeopen2locked2locked3locked4After'],
  'a row comes above its columns': [columns, (session) => session.insertRow(at(0), 'above'), 'Beforeopen1locked1open2locked2locked3locked4After'],
  'nothing else is edited': [columns, () => {}, 'Beforeopen1locked1open2locked2locked3locked4After'],
};
const SETUPS: Record<string, [change: (session: YrsSession) => void, shown: string]> = {
  'other margins': [(session) => session.setSectionProperties('final', { margins: { left: 1800 } }), 'w:left="1800"'],
  'a page on its side': [(session) => session.setSectionProperties('final', { orientation: 'landscape', pageWidth: 15840, pageHeight: 12240 }), 'w:orient="landscape"'],
};
const WAYS: Record<string, (session: YrsSession, record: { full: boolean; complete: boolean }) => Promise<ArrayBuffer | Uint8Array>> = {
  'the editor': (session, record) => saveEditorDocument(session, yrsToDocument(session, session.materializeDocx()!), [], record),
  'a server': async (session) => (await saveYrsDocx(session, { updateModifiedDate: false })).bytes,
};
async function saved(source: Uint8Array, steps: ((session: YrsSession) => void)[], save: (typeof WAYS)[string], part: string): Promise<{ text: string; document: string }[]> {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(source, true);
  for (const step of steps) step(session);
  const record = { full: false, complete: true };
  const files = [];
  for (const _ of ['a save', 'the next one']) {
    const parts = unzipContainer(new Uint8Array(await save(session, record)));
    files.push({ text: new TextDecoder().decode(parts[part]), document: new TextDecoder().decode(parts['word/document.xml']) });
  }
  return files;
}
const locked = (xml: string) => open(xml).filter((word) => !/^(?:open\d?)*$/.test(word));

describe('a passage that only some people may edit opens nothing else beside', () => {
  for (const [setup, [change, setting]] of Object.entries(SETUPS)) for (const [who, save] of Object.entries(WAYS)) {
    for (const [what, [body, edit, words]] of Object.entries(EDITS)) test(`${setup} when ${what}, saved by ${who}`, async () => {
      for (const steps of [[change, edit], [edit, change]]) for (const { document } of await saved(docx(body()), steps, save, 'word/document.xml')) {
        expect(locked(document)).toEqual([]);
        expect(shown(document)).toBe(words);
        expect(document).toContain(setting);
      }
    });
  }

  test('other margins when its line is joined to the next in a header, saved by the editor', async () => {
    const source = docx(line('Body'), line('locked1[', false) + line(']locked2', false));
    for (const { text, document } of await saved(source, [(session) => join(session, 'locked1', 'locked2'), SETUPS['other margins']![0]], WAYS['the editor']!, 'word/header1.xml')) {
      expect(locked(text)).toEqual([]);
      expect(shown(text)).toBe('locked1locked2');
      expect(document).toContain('w:left="1800"');
    }
  });
});

test('a passage is found in a part whatever its letters are written in', () => {
  const xml = `<w:document ${W}><w:body>${START}${END}</w:body></w:document>`;
  const wide = (order: boolean, mark: string) => new Uint8Array([...(mark + xml)].flatMap((letter) => {
    const code = letter.charCodeAt(0);
    return order ? [code & 255, code >> 8] : [code >> 8, code & 255];
  }));
  for (const bytes of [toBytes(xml), wide(true, '\ufeff'), wide(false, '\ufeff'), wide(true, ''), wide(false, '')]) {
    const file = rezipPartsToArrayBuffer(new Map([['word/document.xml', bytes], ['word/styles.xml', toBytes('<w:styles/>')]]));
    expect(holdsPassages(file, 'word/document.xml')).toBe(true);
    expect(holdsPassages(file, 'word/styles.xml')).toBe(false);
    // A part that is not there cannot be asked.
    expect(holdsPassages(file, 'word/header1.xml')).toBe(true);
  }
});
