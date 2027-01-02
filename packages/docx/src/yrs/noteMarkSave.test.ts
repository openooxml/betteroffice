import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const OFFICE = 'http://schemas.openxmlformats.org', R = `${OFFICE}/officeDocument/2006/relationships`, PACKAGE = `${OFFICE}/package/2006`;
const MAIN = `xmlns:w="${OFFICE}/wordprocessingml/2006/main"`, WP = `${OFFICE}/drawingml/2006/wordprocessingDrawing`;
const NOTES = { 'a footnote': 'footnote', 'an endnote': 'endnote' } as const;
type Note = (typeof NOTES)[keyof typeof NOTES];
const styleOf = (note: Note) => (note === 'footnote' ? 'FootnoteReference' : 'EndnoteReference');
/** The properties of the run that holds the number of a note. */
const MARKS: Record<string, (note: Note) => string> = {
  'the style Word gives it': (note) => `<w:rStyle w:val="${styleOf(note)}"/>`,
  'its style and a language': (note) => `<w:rStyle w:val="${styleOf(note)}"/><w:lang w:val="fr-FR"/>`,
  'its style, bold and a colour': (note) => `<w:rStyle w:val="${styleOf(note)}"/><w:b/><w:color w:val="FF0000"/>`,
  'no style and a raised position': () => '<w:vertAlign w:val="superscript"/>',
  'no properties': () => '',
};
const words = (shown: string) => `<w:r><w:t>${shown}</w:t></w:r>`;
const run = (properties: string, held: string) => `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}${held}</w:r>`;
const markRun = (note: Note, properties: string, id: number) => run(properties, `<w:${note}Reference w:id="${id}"/>`);
/** A note with a star of its own in place of a number, as Word writes it. */
const ownReference = (note: Note, id: number) => `<w:${note}Reference w:customMarkFollows="1" w:id="${id}"/>`;
/** Where a picture goes, and whether the save then writes the whole text from the document or that line alone. */
const WAYS = {
  'its line is written anew': { into: 'Line', whole: false },
  'its line in a table is written anew': { into: 'Cell', whole: false },
  'the whole text is written anew': { into: 'Else', whole: true },
};

/** A line with something a save leaves out where it writes it anew. */
const SPELLED = '<w:p><w:proofErr w:type="spellStart"/><w:r><w:t>Last</w:t></w:r><w:proofErr w:type="spellEnd"/></w:p>';

function file(note: Note, properties: string, own = false): Uint8Array {
  const mark = (id: number) => own ? run(properties, `${ownReference(note, id)}<w:t>*</w:t>`) : markRun(note, properties, id);
  const line = (shown: string, id?: number) => `<w:p>${words(shown)}${id === undefined ? '' : mark(id)}</w:p>`;
  const body = `${line('Else')}${line('Line', 1)}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${line('Cell', 2)}</w:tc></w:tr></w:tbl>${SPELLED}`;
  const style = (name: string, id: string) => `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${name}"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>`;
  const notes = [1, 2].map((id) => `<w:${note} w:id="${id}"><w:p>${words(`Note ${id}`)}</w:p></w:${note}>`).join('');
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${type}.styles+xml"/><Override PartName="/word/${note}s.xml" ContentType="${type}.${note}s+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${R}/${note}s" Target="${note}s.xml"/></Relationships>`)],
    ['word/styles.xml', toBytes(`<w:styles ${MAIN}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${style('footnote reference', 'FootnoteReference')}${style('endnote reference', 'EndnoteReference')}</w:styles>`)],
    [`word/${note}s.xml`, toBytes(`<w:${note}s ${MAIN}><w:${note} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${note}>${notes}</w:${note}s>`)],
    ['word/document.xml', toBytes(`<w:document ${MAIN} xmlns:r="${R}" xmlns:wp="${WP}"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

const PICTURE = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const opened: YrsSession[] = [];
beforeAll(async () => {
  const wasm = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(wasm('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(wasm('opc/ooxml_opc_bg.wasm'));
}, 30_000);
afterEach(() => {
  for (const session of opened.splice(0)) session.destroy();
});

/** The line that holds `shown`. */
function lineOf(session: YrsSession, shown: string) {
  for (const story of session.storyIds()) for (const { paraId, text } of session.paragraphs(story)) if (text.includes(shown)) return { story, paraId, at: text.indexOf(shown) };
  throw new Error(`no line ${shown}`);
}

/** The document `bytes` are opened as, by who opened it or by somebody who joined with the file `own`. */
async function open(bytes: Uint8Array, joined: boolean, own = bytes): Promise<YrsSession> {
  let session = await createYrsSession({ clientId: 900 + opened.length });
  opened.push(session);
  session.openDocx(bytes.slice(), true);
  if (joined) {
    const state = session.encodeStateAsUpdate();
    session = await createYrsSession({ clientId: 900 + opened.length });
    opened.push(session);
    session.openDocx(own.slice(), false);
    session.loadState(state);
  }
  return session;
}
/** The file after `edit`. */
async function saved(bytes: Uint8Array, { joined, whole, own = bytes }: { joined: boolean; whole: boolean; own?: Uint8Array }, edit: (session: YrsSession) => void): Promise<string> {
  const session = await open(bytes, joined, own);
  edit(session);
  const written = new Uint8Array(whole ? await savedWhole(session, own) : (await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  const xml = textOf(written);
  expect(xml.includes('<w:proofErr')).toBe(!whole);
  return xml;
}
const textOf = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
async function baseOf(session: YrsSession, bytes: Uint8Array) {
  const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const live = session.materializeDocx();
  return live ? mergeDocxHostMetadata(live, parsed) : parsed;
}
/** As the editor saves once the settings of a section were changed: every part from the document. */
const savedWhole = async (session: YrsSession, bytes: Uint8Array) =>
  saveEditorDocument(session, yrsToDocument(session, await baseOf(session, bytes)), [], { full: true });
const savedMark = (xml: string, note: Note, id: number) => new RegExp(`<w:r>(?:(?!<w:r>)[^])*?<w:${note}Reference [^>]*w:id="${id}"[^>]*/></w:r>`).exec(xml)?.[0];
const picture = (into: string) => (session: YrsSession) => {
  const { story, paraId, at } = lineOf(session, into);
  session.insertImage({ story, paraId, offset: at }, { src: PICTURE, width: 10, height: 10 });
};

for (const joined of [false, true]) describe(joined ? 'saved by somebody who joined' : 'saved by who opened the file', () => {
  for (const [name, note] of Object.entries(NOTES)) for (const [has, properties] of Object.entries(MARKS)) {
    for (const [when, { into, whole }] of Object.entries(WAYS)) test(`the number of ${name} with ${has} stays as it was when ${when}`, async () => {
      const xml = await saved(file(note, properties(note)), { joined, whole }, picture(into));
      expect(xml).toContain('<pic:pic');
      for (const id of [1, 2]) expect(savedMark(xml, note, id)).toBe(markRun(note, properties(note), id));
    });
  }

  for (const [name, note] of Object.entries(NOTES)) for (const [when, { into, whole }] of Object.entries(WAYS)) test(`a star that stands for the number of ${name} stays one when ${when}`, async () => {
    const properties = MARKS['the style Word gives it']!(note);
    const xml = await saved(file(note, properties, true), { joined, whole }, picture(into));
    expect(xml).toContain('<pic:pic');
    const star = '<w:t(?: [^>]*)?>\\*</w:t>';
    for (const id of [1, 2]) expect(xml).toMatch(new RegExp(`${run(properties, `${ownReference(note, id)}${star}`)}|${run(properties, ownReference(note, id))}${run(properties, star)}`));
  });

  const WORD = MARKS['the style Word gives it']!('footnote');
  test('a note whose star is deleted has its number again when its line is written anew', async () => {
    const xml = await saved(file('footnote', WORD, true), { joined, whole: false }, (session) => {
      const { story, paraId, at } = lineOf(session, 'Line');
      session.deleteRange({ story, start: { paraId, offset: at + 5 }, end: { paraId, offset: at + 6 } });
      picture('Line')(session);
    });
    expect(xml).toContain(markRun('footnote', WORD, 1));
    expect(xml).toContain(ownReference('footnote', 2));
  });
  if (joined) test('a number stays one where somebody joined with another version of the file, which has a star there', async () => {
    const xml = await saved(file('footnote', WORD), { joined, whole: false, own: file('footnote', WORD, true) }, picture('Line'));
    expect(xml).toContain(markRun('footnote', WORD, 1));
  });
  test('a star that is deleted, saved without and brought back by undo is one again', async () => {
    const bytes = file('footnote', WORD, true), session = await open(bytes, joined);
    session.beginUndoCapture();
    const { story, paraId, at } = lineOf(session, 'Line');
    session.deleteRange({ story, start: { paraId, offset: at + 4 }, end: { paraId, offset: at + 6 } });
    const without = yrsToDocument(session, await baseOf(session, bytes));
    without.originalBuffer = await saveEditorDocument(session, without, [], { full: true });
    expect(textOf(new Uint8Array(without.originalBuffer))).not.toContain(ownReference('footnote', 1));
    expect(session.undo()).toBe(true);
    const back = textOf(new Uint8Array(await saveEditorDocument(session, yrsToDocument(session, without), [], { full: true })));
    for (const id of [1, 2]) expect(back).toContain(ownReference('footnote', id));
  });

  for (const [name, note] of Object.entries(NOTES)) test(`the number of ${name} made bold keeps its style when its line is written anew`, async () => {
    const xml = await saved(file(note, MARKS['the style Word gives it']!(note)), { joined, whole: false }, (session) => {
      const { story, paraId, at } = lineOf(session, 'Line');
      const mark = { story, start: { paraId, offset: at + 4 }, end: { paraId, offset: at + 5 } };
      session.toggleMark(mark, { type: 'bold' });
      picture('Line')(session);
    });
    expect(savedMark(xml, note, 1)).toBe(markRun(note, `<w:rStyle w:val="${styleOf(note)}"/><w:b/>`, 1));
  });
});
