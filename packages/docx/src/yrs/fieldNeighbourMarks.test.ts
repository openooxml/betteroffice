import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const O = 'http://schemas.openxmlformats.org';
const R = `${O}/officeDocument/2006/relationships`;
const NS = `xmlns:w="${O}/wordprocessingml/2006/main" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const FIELDS = {
  'a field': `${char('begin')}<w:r><w:instrText xml:space="preserve"> MERGEFIELD Name </w:instrText></w:r>${char('separate')}${text('77')}${char('end')}`,
  'a simple field': `<w:fldSimple w:instr=" MERGEFIELD Name ">${text('77')}</w:fldSimple>`,
};
const LINE = '<w:r><w:br/></w:r>';
const PAGE = '<w:r><w:br w:type="page"/></w:r>';
const START = '<w:commentRangeStart w:id="1"/>';
const END = '<w:commentRangeEnd w:id="1"/>';
const REFERENCE = '<w:r><w:commentReference w:id="1"/></w:r>';
const MARKS = {
  comment: `${START}${text('Noted')}${END}${REFERENCE}`,
  'page break': `${text('Before')}${PAGE}${text('after')}`,
  permission: `<w:permStart w:id="5" w:edGrp="everyone"/>${text('Free')}<w:permEnd w:id="5"/>`,
};

const relationships = (...entries: [string, string, string][]) =>
  `<Relationships xmlns="${O}/package/2006/relationships">${entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`;

function docx(body: string, header = ''): Uint8Array {
  const parts: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${O}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${TYPE}.comments+xml"/><Override PartName="/word/header1.xml" ContentType="${TYPE}.header+xml"/></Types>`,
    '_rels/.rels': relationships(['rId1', 'officeDocument', 'word/document.xml']),
    'word/_rels/document.xml.rels': relationships(['rId4', 'comments', 'comments.xml'], ['rId5', 'header', 'header1.xml']),
    'word/comments.xml': `<w:comments ${NS}><w:comment w:id="1" w:author="A"><w:p>${text('Note')}</w:p></w:comment></w:comments>`,
    'word/header1.xml': `<w:hdr ${NS}><w:p w14:paraId="0C000001">${header}</w:p></w:hdr>`,
    'word/document.xml': `<w:document ${NS}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rId5"/></w:sectPr></w:body></w:document>`,
  };
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts).map(([name, xml]) => [name, toBytes(xml)]))));
}

type Edit = (session: YrsSession, at: (paragraph: number, offset: number) => { story: string; paraId: string; offset: number }) => void;
const type = (paragraph: number, offset: number): Edit => (session, at) => void session.insertText(at(paragraph, offset), 'X');
const bold = (paragraph: number, end: number): Edit => (session, at) =>
  void session.toggleMark({ story: 'body', start: at(paragraph, 0), end: at(paragraph, end) }, { type: 'bold' });
const remove = (paragraph: number, offset: number): Edit => (session, at) =>
  void session.deleteRange({ story: 'body', start: at(paragraph, offset), end: at(paragraph, offset + 1) });

async function save(source: Uint8Array, ...edits: Edit[]): Promise<string> {
  const session = await createYrsSession({ clientId: 7 });
  try {
    session.openDocx(source, true);
    for (const edit of edits) {
      edit(session, (paragraph, offset) => ({ story: 'body', paraId: session.paragraphs('body')[paragraph]!.paraId, offset }));
    }
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']!);
  } finally {
    session.destroy();
  }
}

const paragraphs = (xml: string) => xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? [];
const MARK: Record<string, string> = { commentRangeStart: '[', commentRangeEnd: ']', commentReference: '*', br: '~' };
/** The text of each paragraph, and every comment mark, line break (`~`) and page break (`|`) in the document. */
const marks = (xml: string) => [
  paragraphs(xml).map((paragraph) => (paragraph.match(/<w:t[ >][^<]*/g) ?? []).map((token) => token.replace(/^[^>]*>/, '')).join('')),
  [...xml.matchAll(/<w:(commentRange\w+|commentReference|br)\b([^>]*)>/g)].map(([, name, attributes]) => (attributes!.includes('"page"') ? '|' : MARK[name!])).join(''),
];

beforeAll(async () => {
  const wasm = resolve(import.meta.dir, '../wasm/generated');
  await Promise.all([
    preloadEditWasm(new Uint8Array(readFileSync(resolve(wasm, 'edit/docx_edit_bg.wasm')))),
    preloadOpcWasm(new Uint8Array(readFileSync(resolve(wasm, 'opc/ooxml_opc_bg.wasm')))),
  ]);
});

describe.each(Object.entries(FIELDS))('beside %s', (_name, field) => {
  const body = (mark: string) => ['ab ', 'Next ', '', 'Last '].map((value, index) =>
    `<w:p w14:paraId="0B00000${index}">${index === 2 ? mark : `<w:proofErr w:type="spellStart"/>${text(value)}<w:proofErr w:type="spellEnd"/>${field}${text('.')}`}</w:p>`).join('');

  test.each(Object.entries(MARKS))('a letter in a paragraph made bold keeps the others in a document with a %s', async (_mark, mark) => {
    const source = body(mark);
    expect(paragraphs(await save(docx(source), bold(0, 5), type(0, 3))).slice(1)).toEqual(paragraphs(source).slice(1));
  });

  test('a mark in the header does not touch the body', async () => {
    const source = body(text('Plain'));
    const saved = paragraphs(await save(docx(source, MARKS.permission), bold(0, 5), type(1, 2)));
    expect(saved.slice(2)).toEqual(paragraphs(source).slice(2));
  });

  test('a comment and a page break stay in the file once', async () => {
    const two = (one: string, other: string) => docx(`<w:p>${one}</w:p><w:p>${other}</w:p>`);
    const comment = `${START}${text('ab')}${END}`;
    expect(marks(await save(two(comment, `${REFERENCE}${text('cd')}${LINE}${text('ef')}${field}`), type(0, 1), remove(1, 3)))).toEqual([['aXb', 'cdef77'], '[]*']);
    expect(marks(await save(two(`${text('ab')}${LINE}${field}${PAGE}`, `${comment}${REFERENCE}`), type(0, 2)))).toEqual([['abX77', 'ab'], '~|[]*']);
  });

  test('paragraphs given an ID are saved with it', async () => {
    const source = docx(`<w:p>${text('ab')}${LINE}${field}</w:p><w:p>${text('Keep')}</w:p>`);
    const saved = await save(source, (session) => void session.persistParagraphIds(), remove(0, 2));
    expect(saved.match(/w14:paraId="/g)).toHaveLength(2);
  });
});
