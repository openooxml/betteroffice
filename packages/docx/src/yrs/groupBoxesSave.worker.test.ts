import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { openPage } from './__fixtures__/followingSections';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { saveEditorDocument } from './editorSave';
import { createYrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const OOXML = 'http://schemas.openxmlformats.org', WORD = 'http://schemas.microsoft.com/office/word/2010';
let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory();
}, 30_000);

const line = (id: number, text: string) => `<w:p w14:paraId="1000000${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;
const control = `<w:sdt><w:sdtPr><w:alias w:val="Name"/></w:sdtPr><w:sdtContent>${line(3, 'Beta')}</w:sdtContent></w:sdt>`;
const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>${line(3, 'Beta')}</w:tc></w:tr></w:tbl>`;
const box = (id: number, content: string) => `<wps:wsp><wps:cNvPr id="${id}" name="Box ${id}"/><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`;
const group = (content: string) => `<w:p w14:paraId="10000005"><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1900000" cy="900000"/><wp:docPr id="71" name="Group"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="${OOXML}/drawingml/2006/main"><a:graphicData uri="${WORD}/wordprocessingGroup"><wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1900000" cy="900000"/><a:chOff x="0" y="0"/><a:chExt cx="1900000" cy="900000"/></a:xfrm></wpg:grpSpPr>${box(81, line(2, 'Alpha'))}${box(82, content)}</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

const cells = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc>${line(7, 'Cell')}</w:tc></w:tr></w:tbl>${line(8, 'Last')}`;
const file = (drawing: string) => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${OOXML}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${OOXML}/package/2006/relationships"><Relationship Id="rId1" Type="${OOXML}/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/document.xml': `<w:document xmlns:w="${OOXML}/wordprocessingml/2006/main" xmlns:wp="${OOXML}/drawingml/2006/wordprocessingDrawing" xmlns:wps="${WORD}/wordprocessingShape" xmlns:wpg="${WORD}/wordprocessingGroup" xmlns:w14="${WORD}/wordml" xmlns:mc="${OOXML}/markup-compatibility/2006" mc:Ignorable="w14"><w:body>` +
    `${line(1, 'First')}${drawing}${cells}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
}).map(([path, xml]) => [path, toBytes(xml)]))));

const BOXES: Array<[string, string]> = [['a line', line(3, 'Beta')], ['a content control', control], ['a table', table], ['nothing', '']];
const CELL = { story: 'body', tableIndex: 0, row: 0, column: 0 }, LAST = { story: 'body', paraId: '10000008', offset: 0 };
type Engine = Awaited<ReturnType<typeof openPage>>['engine'];
const EDITS: Array<[string, (engine: Engine) => unknown, (text: string) => boolean]> = [
  ['Enter in another line', (engine) => engine.splitParagraph({ story: 'body', paraId: '10000001', offset: 2 }), (text) => !text.includes('First')],
  ['a new table column', (engine) => engine.insertColumn(CELL, 'right'), (text) => text.match(/<w:gridCol /g)!.length > text.split('<wpg:wgp>').length - 1 && text.includes('Cell')],
  ['a deleted table', (engine) => engine.deleteTable(CELL), (text) => !text.includes('Cell')],
  ['a new table', (engine) => engine.insertTable(LAST, 1, 3), (text) => text.match(/<w:gridCol /g)!.length > 3],
];

for (const [edit, apply, applied] of EDITS) for (const [name, content] of BOXES) test(`a group with ${name} in a text box is the same group after ${edit}`, async () => {
  const source = group(content), page = await openPage(start, file(source));
  try {
    apply(page.engine);
    for (let save = 0; save < 2; save += 1) {
      const text = await page.text();
      expect(applied(text)).toBe(true);
      expect(groups(text)).toEqual(groups(source));
    }
  } finally { page.client.destroy?.(); }
});

const groups = (text: string) => text.match(/<wpg:wgp>[\s\S]*?<\/wpg:wgp>/g) ?? [];

test('texts in boxes nested deeper than the editor reads them stay after a new table column', async () => {
  let content = line(3, 'Beta');
  for (let level = 0; level < 8; level += 1) content = group(content).replace('docPr id="71"', `docPr id="${171 + level}"`).replace('10000005', `4000000${level}`).replace('10000002', `5000000${level}`);
  const page = await openPage(start, file(content));
  try {
    page.engine.insertColumn(CELL, 'right');
    for (let save = 0; save < 2; save += 1) expect((await page.text()).match(/<wpg:wgp>[\s\S]*<\/wpg:wgp>/)![0]).toBe(content.match(/<wpg:wgp>[\s\S]*<\/wpg:wgp>/)![0]);
  } finally { page.client.destroy?.(); }
});

/** Saves the file after an app changed `Beta` in the document it hands over. */
async function saveEdited(drawing: string): Promise<string> {
  const session = await createYrsSession();
  try {
    session.openDocx(file(drawing), true);
    session.insertTable(LAST, 1, 3);
    const document = yrsToDocument(session, session.materializeDocx()!), seen = new Set<unknown>();
    const edit = (value: unknown): void => {
      if (!value || typeof value !== 'object' || ArrayBuffer.isView(value) || seen.has(value)) return;
      seen.add(value);
      const node = value as Record<string, unknown>;
      if (node.text === 'Beta') node.text = 'Beta edited';
      Object.values(node).forEach(edit);
    };
    edit(document.package.document);
    return new TextDecoder().decode(unzipContainer(new Uint8Array(await saveEditorDocument(session, document, [])))['word/document.xml']);
  } finally { session.destroy(); }
}

for (const [name, content] of BOXES.slice(0, 3)) test(`a changed text in a group with ${name} is saved`, async () => {
  const [saved] = groups(await saveEdited(group(content)));
  expect(saved).toContain('Alpha');
  expect(saved).toContain('Beta edited');
});

const w15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const numbers = (text: string) => [...text.matchAll(/<wp:docPr id="(\d+)"/g)].map((match) => match[1]);

for (const [name, content] of BOXES.slice(0, 2)) test(`a group with ${name}, repeated in one session after another, keeps its texts`, async () => {
  const item = `<w:sdt><w:sdtPr><w:id w:val="8"/><w15:repeatingSection ${w15}/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="9"/><w15:repeatingSectionItem ${w15}/></w:sdtPr><w:sdtContent>${group(content)}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>`;
  let bytes = file(item);
  for (let count = 2; count < 5; count += 1) {
    const page = await openPage(start, bytes);
    try {
      const first = page.engine.controlTargets().find((target) => target.control.controlType === 'repeatingSectionItem');
      page.engine.repeatControlAt(first!.at, false);
      if (count > 2) page.engine.insertColumn(CELL, 'right');
      const files = await page.files(), text = new TextDecoder().decode(files['word/document.xml']!);
      expect(await page.text()).toBe(text);
      expect(groups(text)).toHaveLength(count);
      for (const one of groups(text)) for (const word of ['Alpha', 'Beta']) expect(one).toContain(word);
      expect(new Set(numbers(text)).size).toBe(count);
      bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files))));
    } finally { page.client.destroy?.(); }
  }
});
