import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sessions: YrsSession[] = [];

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const run = (content: string) => `<w:r>${content}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const code = (value: string) => run(`<w:instrText xml:space="preserve"> ${value} </w:instrText>`);
const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const begin = (lineBreak: string) =>
  run(`<w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">QUFB${lineBreak}QkJC${lineBreak}</w:fldData></w:fldChar>`);

/** A plain paragraph, then one with a field whose code holds a nested field, both with field data. */
function documentXml(lineBreak: string): string {
  const field = begin(lineBreak) + code('ADDIN OUTER') + begin(lineBreak) + code('ADDIN INNER') + mark('end') +
    mark('separate') + text('(1)') + mark('end');
  return `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>` +
    `<w:p w14:paraId="0000001A">${text('Plain text')}</w:p>` +
    `<w:p w14:paraId="0000001B">${text('Cited')}${text(' text ')}${field}${text('.')}</w:p>` +
    '<w:sectPr/></w:body></w:document>';
}

function docx(xml: string): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  const add = (name: string, content: string) => parts.set(name, toBytes(content));
  add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  add('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/document.xml', xml);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function saved(xml: string, edit?: { paraId: string; offset: number; text: string }) {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(docx(xml), true);
  if (edit) session.insertText({ story: 'body', paraId: edit.paraId, offset: edit.offset }, edit.text);
  const result = await saveYrsDocx(session, { updateModifiedDate: false });
  return {
    xml: new TextDecoder().decode(unzipContainer(result.bytes)['word/document.xml']),
    structureDropped: result.structureDropped,
  };
}

describe.each([
  ['CRLF', '\r\n'],
  ['CR', '\r'],
  ['LF', '\n'],
  ['a referenced carriage return', '&#13;\n'],
  ['a hexadecimal reference', '&#xD;\n'],
])('w:fldData with %s line breaks', (_name, lineBreak) => {
  const source = documentXml(lineBreak);

  test('is kept without an edit', async () => {
    expect((await saved(source)).xml).toBe(source);
  });

  test('is kept when another paragraph is edited', async () => {
    const result = await saved(source, { paraId: '0000001A', offset: 5, text: 'X' });
    expect(result.xml).toBe(source.replace('Plain text', 'PlainX text'));
    expect(result.structureDropped).toBeUndefined();
  });

  test('is kept when its own paragraph is edited', async () => {
    const result = await saved(source, { paraId: '0000001B', offset: 2, text: 'X' });
    expect(result.xml).toBe(source.replace('Cited', 'CiXted'));
    expect(result.structureDropped).toBeUndefined();
  });
});

test('a save that writes the whole body names the w:fldData it loses', async () => {
  const source = documentXml('\n').replace('<w:sectPr/>', '<!-- note --><w:sectPr/>');
  const result = await saved(source, { paraId: '0000001A', offset: 5, text: 'X' });
  expect(result.xml).not.toContain('<w:fldData');
  expect(result.structureDropped?.map(({ part, dropped, paragraphs }) =>
    ({ part, dropped, paragraphs: paragraphs.map(({ paraId, dropped }) => ({ paraId, dropped })) }))).toEqual([
    { part: 'word/document.xml', dropped: ['w:fldData'], paragraphs: [{ paraId: '0000001B', dropped: ['w:fldData'] }] },
  ]);
});
