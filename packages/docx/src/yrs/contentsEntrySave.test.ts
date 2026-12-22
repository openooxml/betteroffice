import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const AFTER = 'After the contents';
const TYPED = 'Typed';
const sessions: YrsSession[] = [];

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const fieldCharacter = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const paragraph = (id: string, content: string) => `<w:p w14:paraId="${id}">${content}</w:p>`;


function fixture(body: string): Uint8Array<ArrayBuffer> {
  const parts = new Map<string, Uint8Array>();
  const add = (name: string, xml: string) => parts.set(name, toBytes(xml));
  add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  add('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/document.xml', `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const instruction = (code: string) => `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`;
const complex = (name: string, value: string) =>
  fieldCharacter('begin') + instruction(`PAGEREF ${name} \\h`) + fieldCharacter('separate') + run(value) + fieldCharacter('end');
const simple = (name: string, value: string) => `<w:fldSimple w:instr=" PAGEREF ${name} \\h ">${run(value)}</w:fldSimple>`;
const entry = (name: string, number: string) =>
  `<w:hyperlink w:anchor="${name}" w:history="1">${run(name)}<w:r><w:tab/></w:r>${number}</w:hyperlink>`;
const OPEN = fieldCharacter('begin') + instruction('TOC \\o "1-3" \\h \\z \\u') + fieldCharacter('separate');
const heading = (id: string, name: string, mark: number) =>
  paragraph(id, `<w:bookmarkStart w:id="${mark}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${mark}"/>`);
const TARGETS = heading('0000002A', 'Silver', 1) + heading('0000002B', 'Copper', 2) + heading('0000002C', 'Golden', 3);

for (const [name, number] of [['complex', complex], ['simple', simple]] as const) {
  for (const [place, index] of [['first', 0], ['middle', 1], ['last', 2]] as const) {
    test(`a new page number in the ${place} contents entry keeps its ${name} page reference`, async () => {
      const body = (value: string) =>
        paragraph('0000001A', OPEN + entry('Silver', number('Silver', index === 0 ? value : '71'))) +
        paragraph('0000001B', entry('Copper', number('Copper', index === 1 ? value : '71'))) +
        paragraph('0000001C', entry('Golden', number('Golden', index === 2 ? value : '71')) + fieldCharacter('end')) +
        TARGETS;
      const session = await createYrsSession({ clientId: 98300 + sessions.length });
      sessions.push(session);
      session.seedFromDocx(fixture(body('99')));
      const target = session.paragraphs('body')[index]!;
      const at = target.text.indexOf('99');
      console.log(name, place, JSON.stringify(target.text), JSON.stringify(session.paragraphSpans('body').slice(0, 3)));
      expect(at).toBeGreaterThan(-1);
      const point = (offset: number) => ({ paraId: target.paraId, offset });
      const remove = (from: number, to: number) => session.deleteRange({ story: 'body', start: point(from), end: point(to) });
      session.insertText({ story: 'body', ...point(at + 1) }, '5');
      remove(at + 2, at + 3);
      remove(at, at + 1);
      expect(session.paragraphs('body')[index]!.text).toBe(target.text.replace('99', '5'));
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
      const shape = (text: string) => ({
        references: [...text.matchAll(/PAGEREF (\w+)/g)].map((match) => match[1]),
        contents: (text.match(/ TOC /g) ?? []).length,
        characters: [...text.matchAll(/fldCharType="(\w+)"/g)].map((match) => match[1]),
        links: (text.match(/<w:hyperlink /g) ?? []).length,
        numbers: [...text.matchAll(/>(\d+)<\/w:t>/g)].map((match) => match[1]),
      });
      expect(shape(xml)).toEqual(shape(body('5')));
    });
  }
}
