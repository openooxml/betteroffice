import { afterEach, beforeAll, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Document } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, yrsToDocument, type YrsSession } from './index';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NS = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${R}"`,
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'mc:Ignorable="w14"',
].join(' ');
const CENTER = '<w:ptab w:relativeTo="margin" w:alignment="center" w:leader="none"/>';
const RIGHT = '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>';
const PAGE = '<w:fldSimple w:instr="PAGE">';
const INSTRUCTION = '<w:instrText xml:space="preserve"> PAGE </w:instrText>';
const fldChar = (type: string) => `<w:fldChar w:fldCharType="${type}"/>`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="${id}">${inner}</w:p>`;
const line = `${run('LEFT')}<w:r>${CENTER}</w:r>${run('CENTRE')}<w:r>${RIGHT}</w:r>`;
const complex = [fldChar('begin'), INSTRUCTION, fldChar('separate'), '<w:t>1</w:t>', fldChar('end')];
const header = `<w:hdr ${NS}>${paragraph('10000002', line + PAGE + run('1') + '</w:fldSimple>')}</w:hdr>`;
const footer = `<w:ftr ${NS}>${paragraph('10000003', line + complex.map(tag => `<w:r>${tag}</w:r>`).join(''))}</w:ftr>`;
const section = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/></w:sectPr>';

function docx(): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${OFFICE}.document.main+xml"/>` +
      `<Override PartName="/word/header1.xml" ContentType="${OFFICE}.header+xml"/>` +
      `<Override PartName="/word/footer1.xml" ContentType="${OFFICE}.footer+xml"/></Types>`
    )],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${RELS}"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(
      `<Relationships xmlns="${RELS}"><Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>` +
      `<Relationship Id="rIdF" Type="${R}/footer" Target="footer1.xml"/></Relationships>`
    )],
    ['word/document.xml', toBytes(`<w:document ${NS}><w:body>${paragraph('10000001', run('Body'))}${section}</w:body></w:document>`)],
    ['word/header1.xml', toBytes(header)],
    ['word/footer1.xml', toBytes(footer)],
  ])));
}

const TOKEN = /<w:t\b[^>]*>([^<]*)<\/w:t>|<w:instrText\b[^>]*>[^<]*<\/w:instrText>|<\/?w:(?:ptab|fldSimple|fldChar)\b[^>]*>/g;
const traces = (xml: string) => (xml.match(/<w:p\b(?:[^>]*\/>|[\s\S]*?<\/w:p>)/g) ?? [])
  .map(p => [...p.matchAll(TOKEN)].map(([tag, value]) => value ?? tag).join(''));

const sessions: YrsSession[] = [];
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { sessions.splice(0).forEach(session => session.destroy()); });

async function open() {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(docx(), true);
  return { session, base: session.materializeDocx()! };
}

type Save = (session: YrsSession, base: Document) => Promise<Uint8Array>;
const saves: Record<string, Save> = {
  saveYrsDocx: async session => (await saveYrsDocx(session, { updateModifiedDate: false })).bytes,
  saveEditorDocument: async (session, base) => {
    const projected = yrsToDocument(session, base);
    return new Uint8Array(await saveEditorDocument(session, projected, base.package.document.comments ?? []));
  },
};

type Edit = (session: YrsSession, story: string, paraId: string) => void;
const typeAt = (offset: number): Edit => (s, story, paraId) => s.insertText({ story, paraId, offset }, 'X');
const enter = (offset: number): Edit => (s, story, paraId) => s.splitParagraph({ story, paraId, offset });
const range = (story: string, paraId: string, from: number, to: number) => ({
  story, start: { paraId, offset: from }, end: { paraId, offset: to },
});
const remove = (from: number, to: number): Edit => (s, story, paraId) => s.deleteRange(range(story, paraId, from, to));
const bold: Edit = (s, story, paraId) => s.formatRange(range(story, paraId, 0, 13), { bold: true });
const cases = (tail: string, original: string): Array<[string, Edit, string[]]> => [
  ['type at the start', typeAt(0), [`X${original}`]],
  ['type at the end of LEFT', typeAt(4), [`LEFTX${CENTER}CENTRE${tail}`]],
  ['type at the start of CENTRE', typeAt(5), [`LEFT${CENTER}XCENTRE${tail}`]],
  ['type after the PAGE field', typeAt(13), [`${original}X`]],
  ['replace letters on both sides of the tab', (s, story, paraId) => {
    s.replaceRange(range(story, paraId, 3, 4), 'X');
    s.replaceRange(range(story, paraId, 5, 6), 'Y');
  }, [`LEFX${CENTER}YENTRE${tail}`]],
  ['press Enter before the tab', enter(4), ['LEFT', `${CENTER}CENTRE${tail}`]],
  ['press Enter after the tab', enter(5), [`LEFT${CENTER}`, `CENTRE${tail}`]],
  ['delete just the tab', remove(4, 5), [`LEFTCENTRE${tail}`]],
  ['delete across the tab', remove(3, 6), [`LEFENTRE${tail}`]],
  ['bold the whole line', bold, [original]],
];

for (const [name, save] of Object.entries(saves)) {
  for (const [story, part] of [['hf:rIdH', 'word/header1.xml'], ['hf:rIdF', 'word/footer1.xml']] as const) {
    const tail = story === 'hf:rIdH' ? `${RIGHT}${PAGE}1</w:fldSimple>`
      : `${RIGHT}${fldChar('begin')}${INSTRUCTION}${fldChar('separate')}1${fldChar('end')}`;
    const original = `LEFT${CENTER}CENTRE${tail}`;
    for (const [action, edit, expected] of cases(tail, original)) {
      it(`${name} positional tabs in ${part} ${action} and undo`, async () => {
        const { session, base } = await open();
        const savedXml = async () => new TextDecoder().decode(unzipContainer(await save(session, base))[part]);
        const { paraId, length } = session.paragraphSpans(story)[0]!;
        expect(length).toBe(13);
        session.beginUndoCapture();
        edit(session, story, paraId);
        const xml = await savedXml();
        expect(traces(xml)).toEqual(expected);
        if (edit === bold) expect(xml).toContain('<w:b/>');
        expect(session.undo()).toBe(true);
        while (session.canUndo()) session.undo();
        const restored = await savedXml();
        expect(traces(restored)).toEqual([original]);
        if (edit === bold) expect(restored).not.toContain('<w:b/>');
      });
    }
  }

  it(`${name} keeps untouched header and footer bytes on a body edit`, async () => {
    const { session, base } = await open();
    const embeds = session.storySegments('hf:rIdH').flatMap(segment => segment.kind === 'embed' ? [segment.embedKind] : []);
    expect(embeds).toEqual(['rawInline', 'rawInline', 'field']);
    typeAt(0)(session, 'body', session.paragraphs('body')[0]!.paraId);
    const parts = unzipContainer(await save(session, base));
    expect(traces(new TextDecoder().decode(parts['word/document.xml']))).toEqual(['XBody']);
    expect(parts['word/header1.xml']).toEqual(toBytes(header));
    expect(parts['word/footer1.xml']).toEqual(toBytes(footer));
  });
}
