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
const PARAGRAPH = '0000001A';
const sessions: YrsSession[] = [];

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const run = (content: string, properties = '') =>
  `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}${content}</w:r>`;
const text = (value: string, properties = '') => run(`<w:t xml:space="preserve">${value}</w:t>`, properties);
/** The run a save writes for text typed beside a field. */
const typed = (value: string, properties = '') =>
  run(value.trim() === value ? `<w:t>${value}</w:t>` : `<w:t xml:space="preserve">${value}</w:t>`, properties);
const FIT = '<w:fitText w:val="900" w:id="1"/>';
const complex = (instruction: string, begin = '', properties = '') =>
  run(`<w:fldChar w:fldCharType="begin">${begin}</w:fldChar>`, properties) +
  run(`<w:instrText xml:space="preserve"> ${instruction} </w:instrText>`, properties) +
  run('<w:fldChar w:fldCharType="separate"/>', properties) + text('(1)', properties) +
  run('<w:fldChar w:fldCharType="end"/>', properties);
const FIELDS = {
  'a field with data': complex('ADDIN X', '<w:fldData xml:space="preserve">QUFB</w:fldData>'),
  'a merge field': complex('MERGEFIELD Name', '', '<w:noProof/><w:lang w:val="en-GB"/>'),
  'a simple field': `<w:fldSimple w:instr=" MERGEFIELD Name ">${text('(1)', '<w:noProof/>')}</w:fldSimple>`,
};

function docx(body: string): Uint8Array {
  const parts = new Map<string, Uint8Array>();
  const add = (name: string, content: string) => parts.set(name, toBytes(content));
  add('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  add('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  add('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  add('word/styles.xml', `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/><w:bCs/></w:rPr></w:style><w:style w:type="character" w:styleId="Cite"><w:name w:val="Cite"/><w:rPr><w:i/></w:rPr></w:style></w:styles>`);
  add('word/document.xml', `<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const paragraph = (content: string) => `<w:p w14:paraId="${PARAGRAPH}">${content}</w:p>`;

type Edit = (session: YrsSession, story: string) => void;
const type = (offset: number, value: string): Edit => (session, story) =>
  void session.insertText({ story, paraId: PARAGRAPH, offset }, value);
const range = (story: string, from: number, to: number) => ({
  story, start: { paraId: PARAGRAPH, offset: from }, end: { paraId: PARAGRAPH, offset: to },
});
const remove = (from: number, to: number): Edit => (session, story) =>
  void session.deleteRange(range(story, from, to));
const replace = (from: number, to: number, value: string): Edit => (session, story) =>
  void session.replaceRange(range(story, from, to), value);

async function save(source: Uint8Array, edits: Edit[], story = 'body') {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(source, true);
  session.beginUndoCapture();
  for (const edit of edits) {
    edit(session, story);
    session.addUndoBoundary();
  }
  const bytes = new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  return { bytes, session, body: xml.slice(xml.indexOf('<w:body>') + 8, xml.indexOf('<w:sectPr/>')) };
}

const saved = async (content: string, ...edits: Edit[]) => (await save(docx(paragraph(content)), edits)).body;

describe.each(Object.entries(FIELDS))('typing beside %s', (_name, field) => {
  const before = text('Dear') + '<w:proofErr w:type="spellStart"/>' + text(' Anna ', FIT) + '<w:proofErr w:type="spellEnd"/>';
  const source = before + field + text('. End');
  const cases: [string, Edit[], string][] = [
    ['inside the text', [type(8, 'X')], source.replace(' Anna ', ' AnnXa ')],
    ['before the field', [type(10, 'X')], source.replace(' Anna ', ' Anna X')],
    ['a space before the field', [type(10, ' ')], source.replace(' Anna ', ' Anna  ')],
    ['key by key before the field', [...'and '].map((key, at) => type(10 + at, key)), source.replace(' Anna ', ' Anna and ')],
    ['after the field', [type(11, 'X')], before + field + typed('X') + text('. End')],
    ['a repeated character after the field', [type(11, '.')], before + field + typed('.') + text('. End')],
    ['after the text behind the field', [type(12, '.')], source.replace('. End', '.. End')],
    ['a doubled letter', [type(7, 'n')], source.replace('Anna', 'Annna')],
    ['a second space in the first run', [type(4, ' ')], source.replace('Dear', 'Dear ')],
    ['a second space in the second run', [type(5, ' ')], source.replace(' Anna ', '  Anna ')],
    ['without one of two equal letters', [remove(7, 8)], source.replace('Anna', 'Ana')],
  ];
  test.each(cases)('%s', async (_case, edits, expected) => {
    expect(await saved(source, ...edits)).toBe(paragraph(expected));
  });
});

test('a citation keeps its data when text is typed around it', async () => {
  const field = complex('ADDIN EN.CITE.DATA', '<w:fldData xml:space="preserve">QUFBQUFB\nQkJCQkJC\n</w:fldData>');
  const cited = (first: string, second: string) => text(first) + text(second) + field + text('.');
  const cases: [Edit, string, string][] = [
    [type(5, 'X'), 'CitedX', ' text '],
    [type(5, 'X '), 'CitedX ', ' text '],
    [type(6, 't'), 'Cited', ' ttext '],
    [type(11, ' '), 'Cited', ' text  '],
    [type(11, 'X'), 'Cited', ' text X'],
  ];
  for (const [edit, first, second] of cases) {
    expect(await saved(cited('Cited', ' text '), edit)).toBe(paragraph(cited(first, second)));
  }
});

test('text typed before a field that opens the paragraph gets its own run', async () => {
  for (const field of Object.values(FIELDS)) {
    expect(await saved(field + text('.'), type(0, 'X '))).toBe(paragraph(typed('X ') + field + text('.')));
    expect(await saved(field, type(1, 'X'))).toBe(paragraph(field + typed('X')));
  }
});

test('text typed after a field keeps the formatting it shows', async () => {
  const properties = '<w:rStyle w:val="Cite"/><w:b/><w:color w:val="FF0000"/>';
  const field = complex('MERGEFIELD Name', '', properties);
  const source = text('a') + field + text('b');
  const { bytes, body, session } = await save(docx(`<w:p w14:paraId="${PARAGRAPH}"><w:pPr><w:pStyle w:val="Strong"/></w:pPr>${source}</w:p>`), [type(2, 'X')]);
  expect(body).toContain(field);
  const shown = (from: YrsSession) => from.storySegments('body').find((segment) => JSON.stringify(segment).includes('"X'));
  const reopened = await createYrsSession();
  sessions.push(reopened);
  reopened.openDocx(bytes, true);
  expect(shown(session)).toBeDefined();
  expect(shown(reopened)).toEqual(shown(session));
});

test('a repeated character stays on its side of runs that differ only in a property the model lacks', async () => {
  for (const [left, right] of [[FIT, ''], ['', FIT]] as const) {
    const source = (first: string, second: string) => paragraph(text(first, left) + text(second, right));
    const content = text('ab', left) + text('bc', right);
    expect(await saved(content, type(1, 'b'))).toBe(source('abb', 'bc'));
    expect(await saved(content, type(2, 'b'))).toBe(source('abb', 'bc'));
    expect(await saved(content, type(3, 'b'))).toBe(source('ab', 'bbc'));
    expect(await saved(content, remove(1, 2))).toBe(source('a', 'bc'));
    expect(await saved(content, remove(2, 3))).toBe(source('ab', 'c'));
  }
});

test('a repeated character is placed past formatted runs and a line break', async () => {
  const source = (last: string) =>
    text('ab', '<w:b/>') + run('<w:br/>') + text('ab', '<w:i/>') + FIELDS['a simple field'] + text(last, FIT);
  expect(await saved(source('abba'), type(8, 'b'))).toBe(paragraph(source('abbba')));
});

test('letters typed again stand where letters of their own would', async () => {
  const field = FIELDS['a field with data'];
  const line = (id: number, content: string) => `<w:p w14:paraId="0000002${id}">${content}</w:p>`;
  const source = docx(line(1, text('ab', FIT) + text('bba') + field + text('ab', FIT)) +
    line(2, text('aab') + field + text('ba', FIT) + text('ab')) + line(3, text('bab', FIT) + text('ab') + field));
  /** For each paragraph, whether each of its letters stands in a run that has the source's own formatting. */
  const places = (body: string) => body.split('</w:p>').map((paragraph) => [...paragraph.matchAll(/<w:r>(.*?)<\/w:r>/gs)].flatMap(
    ([, content]) => [...(content!.match(/<w:t(?: [^>]*)?>([^<]*)/)?.[1] ?? '')].map(() => content!.includes('fitText'))));
  let compared = 0;
  for (let seed = 1; seed <= 24; seed += 1) {
    const course = (letter: (step: number, repeated: string) => string): Edit => (session) => {
      let state = seed;
      const pick = (count: number) => (state = (state * 48271) % 2147483647) % count;
      for (let step = 0; step < 6; step += 1) {
        const paragraphs = session.paragraphSpans('body');
        const { paraId, length } = paragraphs[pick(paragraphs.length)]!;
        const at = { story: 'body', paraId, offset: pick(length + 1) };
        if (pick(6) === 0) session.splitParagraph(at);
        else session.insertText(at, letter(step, 'ab'[pick(2)]!));
      }
    };
    const repeated = places((await save(source, [course((_step, again) => again)])).body);
    const own = places((await save(source, [course((step) => 'UVWXYZ'[step]!)])).body);
    expect(repeated.length).toBe(own.length);
    for (const [index, letters] of repeated.entries()) {
      // A paragraph written from the model has none of that formatting.
      if (!letters.includes(true) || !own[index]!.includes(true)) continue;
      expect(letters).toEqual(own[index]!);
      compared += 1;
    }
  }
  expect(compared).toBeGreaterThan(40);
});

test('a replacement that starts with the replaced letter keeps the rest of the paragraph', async () => {
  const field = FIELDS['a field with data'];
  expect(await saved(field + text('some text', FIT), replace(6, 10, 'term')))
    .toBe(paragraph(field + text('some term', FIT)));
});

test('a replacement whose run cannot be known is written from the model', async () => {
  const body = await saved(text('ab', FIT) + text('cb'), type(2, 'c'), remove(3, 4), type(3, 'cb'));
  expect(body.replace(/<[^>]+>/g, '')).toBe('abccbb');
  expect(body).not.toContain('<w:fitText');
});

test.each(Object.entries(FIELDS))('a letter typed anew behind %s does not take the run of the one deleted there', async (_name, field) => {
  const plain = field.replace(/<w:rPr>.*?<\/w:rPr>/g, '');
  const body = await saved(plain + text('a', FIT), remove(1, 2), type(1, 'aa'));
  expect(body).toContain(typed('aa'));
  expect(body).not.toContain(FIT);
});

test('a letter typed over a selection before a simple field does not keep the run of the one replaced', async () => {
  const field = FIELDS['a simple field'];
  const body = await saved(text('a') + text('b', FIT) + field, replace(0, 2, 'xb'));
  expect(body).toContain(typed('xb'));
  expect(body).not.toContain(FIT);
});

const PARA = (id: string, content: string) => `<w:p w14:paraId="${id}">${content}</w:p>`;
const LAST = '0000002A';
const inLast = (from: number, to: number) => ({
  story: 'body', start: { paraId: LAST, offset: from }, end: { paraId: LAST, offset: to },
});
const dropParagraph = (id: string): Edit => (session) => expect(session.applyEdits({
  expectVersion: session.version(),
  steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: id, lastParaId: id }],
}).ok).toBe(true);
const undo: Edit = (session) => expect(session.undo()).toBe(true);

test('letters typed anew before a simple field take no run where nothing proves their place', async () => {
  const cell = PARA('00000033', text('Cell'));
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${cell}</w:tc></w:tr></w:tbl>`;
  const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  const source = docx(paragraph(text('a') + text('b', FIT) + FIELDS['a simple field']) + table);
  for (const before of [
    (session: YrsSession) => void session.setCellShading({ anchor: at, head: at }, 'FFFF00'),
    (session: YrsSession) => void session.splitParagraph({ story: 'body', paraId: PARAGRAPH, offset: 3 }),
  ]) {
    expect((await save(source, [before, replace(0, 2, 'xb')])).body).not.toContain(FIT);
  }
});

test('a citation keeps its data when letters of two formats are replaced in front of a simple field', async () => {
  const line = text('a') + text('b', '<w:b/>') + FIELDS['a simple field'] + FIELDS['a field with data'];
  expect(await saved(line, replace(0, 2, 'X'))).toContain('QUFB');
});

test('a citation keeps its data when a letter is replaced behind a comment', async () => {
  const noted = '<w:commentRangeStart w:id="1"/>' + text('c') + '<w:commentRangeEnd w:id="1"/>' + run('<w:commentReference w:id="1"/>');
  const body = await saved(noted + text('ab') + FIELDS['a field with data'], (session, story) => {
    // The comment's reference takes a place of its own.
    const at = session.paragraphs(story)[0]!.text.indexOf('b') + 1;
    replace(at, at + 1, 'X')(session, story);
  });
  expect(body).toContain(text('aX'));
  expect(body).toContain('QUFB');
});

test('text typed in a word beside a changed table keeps the run in a line with a simple field', async () => {
  const cell = PARA('00000033', text('Cell'));
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${cell}</w:tc></w:tr></w:tbl>`;
  const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  const { body } = await save(docx(paragraph(text('ab', FIT) + FIELDS['a simple field']) + table), [
    type(1, 'X'),
    (session) => void session.setCellShading({ anchor: at, head: at }, 'FFFF00'),
  ]);
  expect(body.slice(0, body.indexOf('<w:tbl>')).match(/<w:fitText/g)).toHaveLength(1);
});

test('a last paragraph brought back by an undo does not tell where the letters of the source stand', async () => {
  const source = docx(paragraph(text('a')) + PARA(LAST, text('a', FIT)));
  const { body } = await save(source, [
    (session) => void session.deleteRange(inLast(0, 1)),
    type(1, 'a'),
    dropParagraph(LAST),
    undo,
    (session) => {
      const { revisionId } = session.mergeParagraphs('body', PARAGRAPH, { name: 'A', date: '2026-01-01T00:00:00Z' });
      session.acceptChange({ revisionId: revisionId! });
    },
  ]);
  expect(body).toBe(PARA(LAST, typed('aa')));
});

test('nor does it when it is the only one left', async () => {
  const source = docx(paragraph(text('x')) + PARA(LAST, text('a', FIT) + text('a', '<w:noProof/>')));
  const { body } = await save(source, [
    (session) => void session.replaceRange(inLast(1, 2), 'aa'),
    dropParagraph(LAST),
    undo,
    dropParagraph(PARAGRAPH),
  ]);
  expect(body.match(/<w:t>(.*?)<\/w:t>/g)!.join('').replace(/<.*?>/g, '')).toBe('aaa');
  expect(body).not.toContain('<w:rPr>');
});

test('letters repeated behind the only paragraph and a new line leave the first run alone', async () => {
  const enter: Edit = (session, story) => void session.splitParagraph({ story, paraId: PARAGRAPH, offset: 4 });
  const body = await saved(text('a', FIT) + text('b'), type(2, 'ab'), enter);
  expect(body.replace(/<[^>]+>/g, '')).toBe('abab');
  expect(body).not.toContain('aba<');
});

test('an undo gives the source back and later typing still finds its run', async () => {
  const content = text('ab', FIT) + text('bc') + FIELDS['a field with data'];
  const undone: Edit[] = [remove(1, 3), (session) => void expect(session.undo()).toBe(true)];
  expect(await saved(content, ...undone)).toBe(paragraph(content));
  expect(await saved(content, type(2, 'b'), (session) => void session.undo())).toBe(paragraph(content));
  expect(await saved(content, ...undone, type(4, 'c'))).toBe(paragraph(content.replace('>bc<', '>bcc<')));
});

test('a table cell keeps its paragraph', async () => {
  const cell = (content: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paragraph(content)}</w:tc></w:tr></w:tbl><w:p w14:paraId="0000001B"/>`;
  for (const field of Object.values(FIELDS)) {
    const source = docx(cell(text('ab ', FIT) + field + text('.')));
    const probe = await createYrsSession();
    sessions.push(probe);
    probe.openDocx(source, true);
    const story = probe.storyIds().find((id) => id !== 'body' && probe.paragraphs(id).some(({ paraId }) => paraId === PARAGRAPH))!;
    expect((await save(source, [type(3, ' ')], story)).body).toBe(cell(text('ab  ', FIT) + field + text('.')));
    expect((await save(source, [type(4, 'X')], story)).body).toBe(cell(text('ab ', FIT) + field + typed('X') + text('.')));
    const enter: Edit = (session) => void session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 2 });
    const behind = docx(`<w:p>${text('Intro')}</w:p>${cell(text('ab ', FIT) + field + text('.'))}`);
    expect((await save(behind, [type(3, ' '), enter], story)).body).toContain(cell(text('ab  ', FIT) + field + text('.')));
  }
});

test('text typed at the edge of a field beside a changed table leaves the other paragraphs alone', async () => {
  const shared = run('<w:t>aa</w:t><w:fldChar w:fldCharType="begin"/>') + run('<w:instrText xml:space="preserve"> PAGE </w:instrText>') +
    run('<w:fldChar w:fldCharType="separate"/>') + text('1') + run('<w:fldChar w:fldCharType="end"/><w:t>aa</w:t>');
  const line = (id: string, content: string) => `<w:p w14:paraId="000000${id}">${content}</w:p>`;
  const cited = line('32', text('Last ', FIT) + FIELDS['a field with data'] + text(' end'));
  const cell = (id: string) => `<w:tc><w:tcPr/>${line(id, text('Cell'))}</w:tc>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('33')}${cell('34')}</w:tr></w:tbl>`;
  const source = docx(paragraph(text('nnaa', FIT) + shared + text('aba')) + cited + table + line('35', text('End', FIT)));
  const at = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
  const changes: Edit[] = [
    (session) => void session.mergeCells({ anchor: at(0), head: at(1) }),
    (session) => void session.setCellShading({ anchor: at(0), head: at(0) }, 'FFFF00'),
  ];
  for (const change of changes) {
    expect((await save(source, [type(4, 'X'), change])).body).toContain(cited);
  }
});

test('a line with a simple and a complex field beside a changed table leaves the other paragraphs alone', async () => {
  const closed = run('<w:fldChar w:fldCharType="begin"/>') + run('<w:instrText xml:space="preserve"> DATE </w:instrText>') +
    run('<w:fldChar w:fldCharType="separate"/>') + text('2') + run('<w:fldChar w:fldCharType="end"/>');
  const line = (id: string, content: string) => `<w:p w14:paraId="000000${id}">${content}</w:p>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${line('33', text('Cell'))}</w:tc></w:tr></w:tbl>`;
  const end = line('35', text('End', FIT));
  const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  const shade: Edit = (session) => void session.setCellShading({ anchor: at, head: at }, 'FFFF00');
  for (const edit of [type(1, 'X'), remove(1, 2), replace(0, 2, 'xy')]) {
    const source = docx(paragraph(text('ab') + FIELDS['a simple field'] + closed) + table + end);
    expect((await save(source, [edit, shade])).body).toContain(end);
  }
});

test('a tracked insertion beside a field lands where it was typed', async () => {
  const field = FIELDS['a field with data'];
  const body = await saved(text('ab ') + field + text('.'), (session, story) =>
    void session.insertText({ story, paraId: PARAGRAPH, offset: 3 }, ' ', { name: 'A', date: '2026-01-01T00:00:00Z' }));
  expect(body).toMatch(/ab <\/w:t><\/w:r><w:ins [^>]*><w:r>(?:(?!<w:r>).)*<w:t xml:space="preserve"> <\/w:t><\/w:r><\/w:ins><w:r><w:fldChar w:fldCharType="begin"/);
});

test('a saved document takes the same edits again', async () => {
  const field = FIELDS['a field with data'];
  const first = await save(docx(paragraph(text('ab ', FIT) + field + text('.'))), [type(3, ' '), type(5, 'X')]);
  expect(first.body).toBe(paragraph(text('ab  ', FIT) + field + typed('X') + text('.')));
  const second = await save(first.bytes, [type(6, 'X'), type(3, ' ')]);
  expect(second.body).toBe(paragraph(text('ab   ', FIT) + field + typed('XX') + text('.')));
});

describe('an edit the patch declines beside a field keeps the other paragraphs', () => {
  const data = FIELDS['a field with data'];
  const other = (paraId: string, first: string) => `<w:p w14:paraId="${paraId}">${text(first)}${data}${text('.')}</w:p>`;
  const bold = (from: number, to: number): Edit => (session, story) =>
    void session.toggleMark(range(story, from, to), { type: 'bold' });
  const cases: [string, (field: string) => string, Edit[]][] = [
    ['bold over the field', (field) => text('ab ') + field + text(' cd'), [bold(0, 7)]],
    ['bold over the field, then text before it', (field) => text('ab ') + field + text(' cd'), [bold(0, 7), type(3, 'X')]],
    ['bold over the field, then text after it', (field) => text('ab ') + field + text(' cd'), [bold(0, 7), type(4, 'X')]],
    ['text at a bookmark before the field', (field) => '<w:bookmarkStart w:id="1" w:name="m"/>' + text('ab ') + '<w:bookmarkEnd w:id="1"/>' + field, [type(3, 'X')]],
    ['text at a bookmark after the field', (field) => '<w:bookmarkStart w:id="1" w:name="m"/>' + field + '<w:bookmarkEnd w:id="1"/>' + text('.'), [type(1, 'X')]],
  ];
  for (const [name, field] of Object.entries(FIELDS)) {
    test.each(cases)(`${name}: %s`, async (_case, content, edits) => {
      const last = other('0000001C', 'Last ');
      const source = docx(paragraph(content(field)) + other('0000001B', 'Next ') + last);
      expect((await save(source, edits)).body.endsWith(other('0000001B', 'Next ') + last)).toBe(true);
      const next: Edit = (session, story) => void session.insertText({ story, paraId: '0000001B', offset: 2 }, 'Q');
      expect((await save(source, [...edits, next])).body.endsWith(other('0000001B', 'NeQxt ') + last)).toBe(true);
    });
  }
  test('a simple field before a page break: text in the paragraph', async () => {
    const pageBreak = run('<w:br w:type="page"/>');
    const rest = other('0000001B', 'Next ') + other('0000001C', 'Last ');
    const source = paragraph(text('ab ') + FIELDS['a simple field'] + pageBreak + text(' cd'));
    for (const [offset, value] of [[1, 'aXb (1)| cd'], [6, 'ab (1)| cXd']] as const) {
      const { body } = await save(docx(source + rest), [type(offset, 'X')]);
      expect(body.endsWith(rest)).toBe(true);
      expect(body.slice(0, -rest.length).replace('<w:br w:type="page"/>', '|').replace(/<[^>]+>/g, '')).toBe(value);
    }
  });
});

describe.each(Object.entries(FIELDS))('text beside %s in a wrapper', (_name, field) => {
  const shown = (session: YrsSession) => session.storySegments('body').flatMap((segment) => {
    const { kind, text: value, attributes } = segment as { kind: string; text?: string; attributes?: Record<string, unknown> };
    const scopes = (attributes?.directionScopes ?? []) as { kind: string; val: string }[];
    return kind === 'text' ? [[value, scopes.map((scope) => `${scope.kind} ${scope.val}`).join(), JSON.stringify(attributes?.hyperlink ?? null)]] : [];
  });
  const wrappers: Record<string, [string, string]> = {
    bdo: ['<w:bdo w:val="rtl">', '</w:bdo>'],
    dir: ['<w:dir w:val="rtl">', '</w:dir>'],
    'nested bdo': ['<w:dir w:val="ltr"><w:bdo w:val="rtl">', '</w:bdo></w:dir>'],
    smartTag: ['<w:smartTag w:uri="u" w:element="e">', '</w:smartTag>'],
    'smartTag in bdo': ['<w:bdo w:val="rtl"><w:smartTag w:uri="u" w:element="e">', '</w:smartTag></w:bdo>'],
    hyperlink: ['<w:hyperlink w:anchor="a">', '</w:hyperlink>'],
  };
  const places: [string, (open: string, close: string) => string, number][] = [
    ['after a field that ends it', (open, close) => text('ab ') + open + text('cd') + field + close + text(' ef'), 6],
    ['after a field that ends it and the paragraph', (open, close) => text('ab ') + open + text('cd') + field + close, 6],
    ['after a field that fills it', (open, close) => text('ab ') + open + field + close + text(' ef'), 4],
    ['after a field inside it', (open, close) => text('ab ') + open + text('cd') + field + text('gh') + close + text(' ef'), 6],
    ['before a field that opens it and the paragraph', (open, close) => open + field + text('cd') + close, 0],
  ];
  for (const [wrapper, [open, close]] of Object.entries(wrappers)) {
    test.each(places)(`${wrapper}: %s`, async (_place, content, offset) => {
      const { bytes, session } = await save(docx(paragraph(content(open, close))), [type(offset, 'XYZ')]);
      const reopened = await createYrsSession();
      sessions.push(reopened);
      reopened.openDocx(bytes, true);
      expect(shown(reopened)).toEqual(shown(session));
    });
  }
  test('is written outside a direction it does not have', async () => {
    const [open, close] = wrappers['nested bdo'];
    expect(await saved(text('ab ') + open + text('cd') + field + close + text(' ef'), type(6, 'X')))
      .toBe(paragraph(text('ab ') + open + text('cd') + field + close + typed('X') + text(' ef')));
    expect(await saved(open + field + text('cd') + close, type(0, 'X')))
      .toBe(paragraph(typed('X') + open + field + text('cd') + close));
  });
});

test('a field whose instruction holds a field with a result keeps its data', async () => {
  const instruction = (value: string) => run(`<w:instrText xml:space="preserve">${value}</w:instrText>`);
  const field = run('<w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">QUFB</w:fldData></w:fldChar>') +
    instruction(' IF ') + complex('MERGEFIELD Kind') + instruction(' = "K" "One" "Two" ') +
    run('<w:fldChar w:fldCharType="separate"/>') + text('One') + run('<w:fldChar w:fldCharType="end"/>');
  const source = text('ab ', FIT) + field + text('.');
  expect(await saved(source, type(1, 'b'))).toBe(paragraph(source.replace('ab ', 'abb ')));
  expect(await saved(source, type(4, 'X'))).toBe(paragraph(text('ab ', FIT) + field + typed('X') + text('.')));
});

test('a field that starts a page keeps its data when text is typed after it', async () => {
  const field = FIELDS['a field with data'].replace('<w:r>', '<w:r><w:lastRenderedPageBreak/>');
  expect(await saved(text('ab ') + field + text('.'), type(4, 'X')))
    .toBe(paragraph(text('ab ') + field + typed('X') + text('.')));
});
