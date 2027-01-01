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

function docx(body: string, header = '', styles = ''): Uint8Array {
  const parts: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${O}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${TYPE}.comments+xml"/><Override PartName="/word/header1.xml" ContentType="${TYPE}.header+xml"/>${styles && `<Override PartName="/word/styles.xml" ContentType="${TYPE}.styles+xml"/>`}</Types>`,
    '_rels/.rels': relationships(['rId1', 'officeDocument', 'word/document.xml']),
    'word/_rels/document.xml.rels': relationships(['rId4', 'comments', 'comments.xml'], ['rId5', 'header', 'header1.xml'], ...(styles ? [['rId6', 'styles', 'styles.xml'] as [string, string, string]] : [])),
    'word/comments.xml': `<w:comments ${NS}><w:comment w:id="1" w:author="A"><w:p>${text('Note')}</w:p></w:comment></w:comments>`,
    'word/header1.xml': `<w:hdr ${NS}><w:p w14:paraId="0C000001">${header}</w:p></w:hdr>`,
    ...(styles && { 'word/styles.xml': `<w:styles ${NS}>${styles}</w:styles>` }),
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

  test('a new margin beside text typed in the line keeps the others', async () => {
    const source = body(text('Plain'));
    const margin: Edit = (session) => session.setSectionProperties('final', { margins: { left: 1800 } });
    for (const offset of [1, 3, 5]) {
      const saved = await save(docx(source), type(0, offset), margin);
      expect(saved).toContain('w:left="1800"');
      expect(paragraphs(saved).slice(1)).toEqual(paragraphs(source).slice(1));
    }
  });

  test('a mark in the header does not touch the body', async () => {
    const source = body(text('Plain'));
    const saved = paragraphs(await save(docx(source, MARKS.permission), bold(0, 5), type(1, 2)));
    expect(saved.slice(2)).toEqual(paragraphs(source).slice(2));
  });

  test('a comment and a page break stay in the file once', async () => {
    const two = (one: string, other: string) => docx(`<w:p>${one}</w:p><w:p>${other}</w:p>`);
    const comment = `${START}${text('ab')}${END}`;
    // A line with a simple field is written from the model beside a comment, as it was before.
    if (field !== FIELDS['a simple field']) {
      expect(marks(await save(two(comment, `${REFERENCE}${text('cd')}${LINE}${text('ef')}${field}`), type(0, 1), remove(1, 3)))).toEqual([['aXb', 'cdef77'], '[]*']);
    }
    expect(marks(await save(two(`${text('ab')}${LINE}${field}${PAGE}`, `${comment}${REFERENCE}`), type(0, 2)))).toEqual([['abX77', 'ab'], '~|[]*']);
  });

  test('paragraphs given an ID are saved with it', async () => {
    const source = docx(`<w:p>${text('ab')}${LINE}${field}</w:p><w:p>${text('Keep')}</w:p>`);
    const saved = await save(source, (session) => void session.persistParagraphIds(), remove(0, 2));
    expect(saved.match(/w14:paraId="/g)).toHaveLength(2);
  });
});

describe('with a page break in the document', () => {
  const [FIELD, SIMPLE] = [FIELDS['a field'], FIELDS['a simple field']];
  const CITED = `${text('Cited')}<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">QUFB</w:fldData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE.DATA </w:instrText></w:r>${char('separate')}${text('(1)')}${char('end')}`;
  const STYLE = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/></w:style>';
  const lines = (...bodies: string[]) => docx(bodies.map((body) => `<w:p>${body}</w:p>`).join(''), '', STYLE);
  const restyle = (paragraph: number): Edit => (session, at) =>
    void session.applyParagraphStyle({ story: 'body', start: at(paragraph, 0), end: at(paragraph, 1) }, 'Other');
  const count = (xml: string) => ({ data: xml.match(/QUFB/g)?.length ?? 0, breaks: xml.match(/<w:br [^>]*type\s*=\s*["']page["']/g)?.length ?? 0 });
  const CENTERED = '<w:pPr><w:jc w:val="center"/></w:pPr>';

  test('field data stays when the line in front of it loses a line break beside a simple field', async () => {
    const saved = await save(lines(`${text('ab')}${LINE}${SIMPLE}`, CITED, `${PAGE}${text('Next')}`), remove(0, 2), type(1, 2));
    expect(count(saved)).toEqual({ data: 1, breaks: 1 });
    expect(saved).toContain('CiXted');
  });

  test('field data stays in a line with a comment reference', async () => {
    const saved = await save(lines(`${PAGE}${START}${text('N')}${END}${REFERENCE}${CITED}`, text('Next')), type(0, 4));
    expect(count(saved)).toEqual({ data: 1, breaks: 1 });
    expect(saved).toContain('CiXted');
  });

  test.each<[string, Edit]>([
    ['paragraphs are given IDs', (session) => void session.persistParagraphIds()],
    ['a paragraph is added', (session, at) => void session.splitParagraph(at(2, 2))],
  ])('field data stays when %s and another line loses a line break beside a simple field', async (_name, change) => {
    const saved = await save(lines(`${text('ab')}${LINE}${SIMPLE}`, CITED, text('Next')), change, remove(0, 2), type(1, 2));
    expect(count(saved).data).toBe(1);
    expect(saved).toContain('CiXted');
  });

  test.each([END, END.replace('w:id=', 'w:id =')])('a letter typed twice leaves a comment its reference in the next line: %s', async (end) => {
    const twice: Edit = (session, at) => void session.insertText(at(0, 2), 'b');
    const saved = await save(lines(`${START}${text('abc')}${end}`, `${REFERENCE}${text('cd')}${SIMPLE}`), twice, type(1, 2));
    expect(marks(saved)).toEqual([['abbc', 'cXd77'], '[]*']);
  });

  test.each<[string, string[]]>([
    ['the next line', []],
    ['a line behind a table', ['Cell']],
  ])('two letters swapped after a field and a new style for %s leave the page break once', async (_name, cells) => {
    const swap: Edit = (session, at) => {
      session.deleteRange({ story: 'body', start: at(0, 1), end: at(0, 3) });
      session.insertText(at(0, 1), 'ba');
    };
    const table = cells.map((cell) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>${text(cell)}</w:p></w:tc></w:tr></w:tbl>`).join('');
    const source = docx(`<w:p>${FIELD}${text('ab')}${LINE}${PAGE}</w:p>${table}<w:p>${CENTERED}${text('Next')}</w:p>`, '', STYLE);
    expect(marks(await save(source, swap, restyle(1)))).toEqual([['77ba', ...cells, 'Next'], '~|']);
  });

  test.each([
    ['a comment', '1'],
    ['a comment the file lacks', '9'],
  ])('a letter behind a field and a new margin leave the page break in front of %s once', async (_name, id) => {
    const margin: Edit = (session) => session.setSectionProperties('final', { margins: { left: 1800 } });
    const next = `${START}${text('Next')}${END}${REFERENCE}`.replaceAll('w:id="1"', `w:id="${id}"`);
    const saved = await save(lines(`${FIELD}${text('ab')}${LINE}${PAGE}`, next), type(0, 1), margin);
    expect(marks(saved)[0]).toEqual(['77Xab', 'Next']);
    expect(saved).toContain(`<w:commentReference w:id="${id}"/>`);
    expect(count(saved).breaks).toBe(1);
  });

  test.each([
    ['a letter typed again', text('aa') + LINE, 'a', 1],
    ['a letter behind a field', text('ab') + LINE + FIELD, 'X', 4],
  ])('%s leaves the page break in front of marks the save counts once', async (_name, line, letter, offset) => {
    const tracked = (parting: string, author: string) =>
      `<w:r><w:rPr><w:b/><w:rPrChange w:id="1"${author}><w:rPr/></w:rPrChange></w:rPr><w:t>a</w:t>${parting}<w:t>b</w:t></w:r>`;
    const typed: Edit = (session, at) => void session.insertText(at(0, offset), letter);
    for (const next of [tracked('<w:br/>', ' w:author="A"'), tracked('<w:tab/>', ' w:author="A"'), tracked('<w:br/>', '')]) {
      expect(count(await save(lines(line + PAGE, next), typed)).breaks).toBe(1);
    }
  });

  test.each([
    ['a word', text('aa') + LINE],
    ['a word and a field', text('ab') + LINE + FIELD],
  ])('a letter typed in %s leaves the page break in front of an editable range', async (_name, line) => {
    const free = `<w:permStart w:id="5" w:edGrp="everyone"/>${text('Free')}<w:permEnd w:id="5"/>`;
    const saved = await save(lines(line + PAGE, free), (session, at) => void session.insertText(at(0, 1), 'X'));
    expect(count(saved).breaks).toBe(1);
    expect(saved).toContain('<w:permStart w:id="5" w:edGrp="everyone"/>');
    expect(saved).toContain('<w:permEnd w:id="5"/>');
  });

  const twice: Edit = (session, at) => void session.insertText(at(0, 3), 'b');
  const undone = (edit: Edit): Edit => (session, at) => {
    session.beginUndoCapture();
    edit(session, at);
    session.addUndoBoundary();
    session.undo();
  };
  const join: Edit = (session, at) => void session.deleteRange({ story: 'body', start: at(1, 4), end: at(2, 0) });
  test.each<[string, number, Edit[]]>([
    ['a letter typed twice', 1, [twice]],
    ['one of two equal letters deleted', 1, [remove(0, 2)]],
    ['a second space', 1, [(session, at) => void session.insertText(at(0, 5), ' ')]],
    ['letters in two lines', 1, [twice, type(1, 1)]],
    ['a paragraph joined and brought back', 1, [undone(join), twice]],
    ['two paragraphs deleted and brought back after a new line in the last one', 0, [(session, at) => void session.splitParagraph(at(2, 1)), undone((session, at) => void session.deleteRange({ story: 'body', start: at(0, 0), end: at(2, 0) })), twice]],
    ['a letter typed twice and a new line in the next paragraph', 1, [twice, (session, at) => void session.splitParagraph(at(1, 2))]],
    ['a letter typed twice and a new line in it', 0, [twice, (session, at) => void session.splitParagraph(at(0, 2))]],
  ])('%s is saved alike by whoever saves, but for the data the one who opened the file keeps', async (_name, data, edits) => {
    const source = lines(`${text('abb  ')}${CITED}`, text('Next'), text('End'));
    const [opener, joined, loaded] = [await createYrsSession({ clientId: 7 }), await createYrsSession({ clientId: 8 }), await createYrsSession({ clientId: 9 })];
    try {
      opener.openDocx(source, true);
      for (const edit of edits) {
        edit(opener, (paragraph, offset) => ({ story: 'body', paraId: opener.paragraphs('body')[paragraph]!.paraId, offset }));
      }
      const state = opener.encodeState();
      joined.bootstrapPeerWithProvenance(state, opener.encodePeerMetadata(), source, joined.openDocx(source, false), opener.encodeEditProvenanceForTransfer(state));
      loaded.openDocx(source, false);
      loaded.loadState(state);
      const saved: string[] = [];
      for (const session of [opener, joined, loaded]) {
        const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
        saved.push(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']!));
      }
      const plain = (xml: string) => xml.replace(/><w:fldData.*?<\/w:fldData><\/w:fldChar>/gs, '/>');
      expect(plain(saved[1]!)).toBe(plain(saved[0]!));
      expect(saved[2]).toBe(saved[1]!);
      expect(count(saved[0]!).data).toBeGreaterThanOrEqual(Math.max(data, count(saved[1]!).data));
    } finally {
      for (const session of [opener, joined, loaded]) session.destroy();
    }
  });

  const BESIDE = [`${FIELD}${text('aa')}${LINE}`, `${text('ab')}${LINE}${SIMPLE}`];
  test.each<[string, number[]]>([
    ['page', [0, 1]],
    ['page', [1, 0]],
    ['page', [0, 1, 0]],
    ['column', [0, 1]],
  ])('letters beside fields leave the %s break of each of their lines %p', async (kind, order) => {
    const ends = PAGE.replace('page', kind);
    const source = lines(...order.flatMap((at) => [`${BESIDE[at]}${ends}`, text('Free')]), text('End'));
    const saved = await save(source, ...order.map((at, index) => type(index * 2, at === 0 ? 1 : 4)));
    expect(saved.match(new RegExp(`w:type="${kind}"`, 'g'))).toHaveLength(order.length);
  });

  test.each<[string, Edit, number]>([
    ['put into a later line', (session, at) => void session.insertPageBreak(at(2, 1)), 2],
    ['put in and taken back', (session, at) => undone((session) => void session.insertPageBreak(at(2, 1)))(session, at), 1],
  ])('letters beside fields leave the page break of their line beside one %s', async (_name, edit, breaks) => {
    const source = lines(`${BESIDE[0]}${PAGE}`, text('Free'), BESIDE[1]!, text('End'));
    expect(count(await save(source, type(0, 1), type(2, 4), edit)).breaks).toBe(breaks);
  });

  const margin: Edit = (session) => session.setSectionProperties('final', { margins: { left: 1800 } });
  test('letters in two lines and a new margin leave each page break once', async () => {
    const source = lines(`${text('aa')}${LINE}${PAGE}`, text('Free'), `${BESIDE[0]}${PAGE}`, text('End'));
    const again: Edit = (session, at) => void session.insertText(at(0, 1), 'a');
    expect(count(await save(source, again, type(2, 2), margin)).breaks).toBe(2);
  });

  test('letters in two lines, a rejected page break and a new margin leave the other page break', async () => {
    const inserted = `<w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z">${PAGE}${text('Own')}</w:ins>${text(' kept')}`;
    const source = lines(`${BESIDE[0]}${PAGE}`, text('Free'), `${FIELD}${text('ab')}`, inserted, text('End'));
    const reject: Edit = (session) => {
      for (const { revisionId } of session.listRevisions()) session.rejectChange({ revisionId });
    };
    const saved = await save(source, type(0, 1), type(2, 2), reject, margin);
    expect(saved).not.toContain('Own');
    expect(count(saved).breaks).toBe(1);
  });

  test('a page break and a column break of neighbouring lines stay once', async () => {
    const column = PAGE.replace('page', 'column');
    const saved = await save(lines(`${text('ab')}${LINE}${PAGE}`, `${text('cd')}${LINE}${SIMPLE}${column}`, text('End')), type(0, 1), type(1, 1));
    expect([count(saved).breaks, saved.match(/w:type="column"/g)?.length]).toEqual([1, 1]);
  });

  test('letters in two lines leave each page break once', async () => {
    const saved = await save(lines(`${text('ab')}${LINE}${text('cd')}${PAGE}`, `${text('Next')}${PAGE}${text('Tail')}${SIMPLE}`, text('End')), type(0, 1), type(1, 3));
    expect(count(saved).breaks).toBe(2);
  });

  test.each([
    ['a letter in a line with a simple field', SIMPLE, 1],
    ['a letter at the edge of a field', FIELD, 3],
  ])('%s and a new style for the next line leave its page break once', async (_name, field, offset) => {
    for (const quote of ['"', "'"]) {
      const page = PAGE.replaceAll('"', quote);
      const saved = await save(lines(`${text('ab')}${LINE}${field}${page}`, `${CENTERED}${text('Next')}${field}`), type(0, offset), restyle(1));
      expect(count(saved).breaks).toBe(1);
    }
  });
});
