import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx, SMART_TAG } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const open: YrsSession[] = [];
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { open.splice(0).forEach(session => session.destroy()); });

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const control = (blocks: string) => `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${blocks}</w:sdtContent></w:sdt>`;
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph('Cell')}</w:tc></w:tr></w:tbl>`;
const COMMENT = `<w:comment w:id="1" w:author="Ada" w:date="2026-01-01T00:00:00Z">${paragraph('Note')}</w:comment>`;
const NOTED = `<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Noted</w:t></w:r></w:p><w:commentRangeEnd w:id="1"/><w:p><w:r><w:commentReference w:id="1"/></w:r></w:p>`;

test.each([
  ['a content control', control(paragraph('Inner')), 'typing'],
  ['a content control', control(paragraph('Inner')), 'right-to-left'],
  ['a table', TABLE, 'right-to-left'],
  ['a table in a content control', control(TABLE), 'right-to-left'],
  ['a content control', control(paragraph('Inner')), 'typing, new margin'],
  ['a table', TABLE, 'right-to-left, new margin'],
])('text typed behind %s that ends the document stays behind it (%#)', async (_, block, edit) => {
  const kept = `<w:p>${SMART_TAG}</w:p>`;
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(makeDocx(`${paragraph('First')}${NOTED}${kept}${block}`, COMMENT));
  const paragraphs = session.paragraphs('body') as Array<{ paraId: string; text: string }>;
  const first = paragraphs[0]!.paraId;
  const last = (session.paragraphSpans('body') as Array<{ paraId: string; length: number }>).at(-1)!;
  if (edit.endsWith('new margin')) session.setSectionProperties('final', { margins: { left: 1800 } });
  if (edit.startsWith('typing')) session.insertText({ story: 'body', paraId: first, offset: 1 }, 'x');
  else session.setParagraphAttrs({ story: 'body', start: { paraId: first, offset: 0 }, end: { paraId: first, offset: 5 } }, { bidi: true });
  session.insertText({ story: 'body', paraId: last.paraId, offset: last.length }, 'Behind');
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
  const at = xml.indexOf(`${kept}${block}<w:p`);
  expect(at).toBeGreaterThan(0);
  expect(xml.slice(at + kept.length + block.length)).toMatch(/^<w:p[ >](?:(?!<w:p[ >]).)*>Behind<\/w:t><\/w:r><\/w:p><w:sectPr/);
});

test('a new paragraph in a header with a text watermark leaves the rest of the header as it was', async () => {
  const kept = `<w:p>${SMART_TAG}</w:p>`;
  const watermark = '<w:p><w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;width:468pt;height:117pt;rotation:315" fillcolor="silver" stroked="f"><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r></w:p>';
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parts = unzipContainer(makeDocx(paragraph('Main')));
  const text = (name: string) => new TextDecoder().decode(parts[name]);
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ...Object.entries(parts),
    ['[Content_Types].xml', toBytes(text('[Content_Types].xml').replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'))],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${office}/header" Target="header1.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(text('word/document.xml').replace('<w:sectPr>', '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>'))],
    ['word/header1.xml', toBytes(`<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${office}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">${watermark}${kept}${paragraph('Title')}</w:hdr>`)],
  ])));
  const session = await createYrsSession();
  open.push(session);
  session.seedFromDocx(bytes);
  const story = session.storyIds().find(id => id.startsWith('hf:'))!;
  const title = (session.paragraphs(story) as Array<{ paraId: string; text: string }>).find(entry => entry.text === 'Title')!;
  session.splitParagraph({ story, paraId: title.paraId, offset: 2 });
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  const xml = new TextDecoder().decode(unzipContainer(saved.bytes)['word/header1.xml']);
  expect(xml).toContain(`${watermark}${kept}<w:p`);
  expect(xml.split('string="DRAFT"')).toHaveLength(2);
  expect(xml).toMatch(/>Ti<\/w:t>.*>tle<\/w:t><\/w:r><\/w:p><\/w:hdr>$/);
});
