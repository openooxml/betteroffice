import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import type { Document } from '../types/document';
import { type EditorSaveRecord, saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const WASM = resolve(import.meta.dir, '../wasm/generated');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const ADA = { name: 'Ada', date: '2026-07-14T12:00:00Z' };
const OWN = '1A2B3C02';
const NEXT = '1A2B3C03';

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const PAGE = run('<w:br w:type="page"/>');
const COLUMN = run('<w:br w:type="column"/>');
const line = (id: string, inner: string) => `<w:p w14:paraId="${id}" w14:textId="77777777">${inner}</w:p>`;

/** A document with `own`, two lines behind it unless it `closes` the document, and one in front of it unless it `opens` it. */
function docx(own: string, opens = false, ids = true, closes = false): Uint8Array {
  const type = '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>';
  const lines = (opens ? '' : line('1A2B3C01', t('First'))) + line(OWN, own) + (closes ? '' : line(NEXT, t('Next')) + line('1A2B3C09', t('Last')));
  const body = ids ? lines : lines.replace(/ w14:\w+="\w+"/g, '');
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="d" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

const sessions: YrsSession[] = [];
let clientId = 91300;

async function opened(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  session.openDocx(bytes, true);
  return session;
}

/**
 * The saved lines: `|` ends a line, `#` is a page break, `%` a column break, `~` a line break, `>` a tab,
 * `-` a hyphen that does not break, `F` a field, `i(` a suggestion.
 */
async function saved(session: YrsSession): Promise<string> {
  return savedLines((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
}

/** The saved lines after each of `steps`, as the editor saves: from the document of the save before. */
async function savedByEditor(session: YrsSession, steps: ReadonlyArray<() => unknown>): Promise<string[]> {
  const record: EditorSaveRecord = { full: false };
  const lines: string[] = [];
  let document = session.materializeDocx()!;
  for (const step of steps) {
    session.addUndoBoundary();
    step();
    document = yrsToDocument(session, document);
    document.originalBuffer = await saveEditorDocument(session, document, [], record);
    lines.push(savedLines(new Uint8Array(document.originalBuffer)));
  }
  return lines;
}

function savedLines(bytes: Uint8Array): string {
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const tokens = /<w:t(?: [^>]*)?>([^<]*)<|(<\/w:p>|<w:br w:type="page"\/>|<w:br w:type="column"\/>|<w:br\/>|<w:tab\/>|<w:noBreakHyphen\/>|<\/w:fldSimple>|<w:ins [^>]*>|<\/w:ins>)/g;
  const signs: Record<string, string> = {
    '</w:p>': '|', '<w:br w:type="page"/>': '#', '<w:br w:type="column"/>': '%', '</w:ins>': ')',
    '<w:br/>': '~', '<w:tab/>': '>', '<w:noBreakHyphen/>': '-', '</w:fldSimple>': 'F',
  };
  return [...xml.matchAll(tokens)].map((token) => token[1] ?? signs[token[2]!] ?? 'i(').join('')
    .replace(/^First\|/, '').replace(/Last\|$/, '');
}

/** `document` with the edits of `session`, and its lines the way `saved` shows them. */
function projected(session: YrsSession, document = session.materializeDocx()!): { lines: string; document: Document } {
  const next = yrsToDocument(session, document);
  const lines = next.package.document.content.map((block) => block.type !== 'paragraph' ? '' : block.content.map((child) =>
    child.type !== 'run' ? '' : child.content.map((entry) => entry.type === 'text' ? entry.text
      : entry.type !== 'break' ? '' : entry.breakType === 'page' ? '#' : '~').join('')).join(''));
  return { lines: lines.slice(1, -1).map((line) => `${line}|`).join(''), document: next };
}

const typeAt = (session: YrsSession, paraId: string, offset: number, text: string, author?: typeof ADA) =>
  session.insertText({ story: 'body', paraId, offset }, text, author);

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(`${WASM}/edit/docx_edit_bg.wasm`)));
  await preloadOpcWasm(new Uint8Array(readFileSync(`${WASM}/opc/ooxml_opc_bg.wasm`)));
}, 60_000);

afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

describe('a break in a line that holds more than words', () => {
  const type = (session: YrsSession, from: number, to: number, text: string) =>
    session.replaceRange({ story: 'body', start: { paraId: OWN, offset: from }, end: { paraId: OWN, offset: to } }, text);

  for (const [mark, close] of [['#', PAGE], ['%', COLUMN]] as const) {
    it(`is written once behind a line break when somebody types in the next line: ${mark}`, async () => {
      const session = await opened(docx(t('ab') + run('<w:br/>') + t('cd') + close));
      typeAt(session, NEXT, 0, 'q');
      expect(await saved(session)).toBe(`ab~cd${mark}|qNext|`);
    });

    it(`stays between its words when letters on both sides are corrected behind a line break: ${mark}`, async () => {
      const session = await opened(docx(t('a') + run('<w:br/>') + t('cat') + close + t('dog')));
      type(session, 6, 7, 'i');
      type(session, 4, 5, 'r');
      expect(await saved(session)).toBe(`a~car${mark}dig|Next|`);
    });

    for (const [name, sign, thing] of [
      ['a line break', '~', run('<w:br/>')], ['a tab', '>', run('<w:tab/>')], ['a hyphen that does not break', '-', run('<w:noBreakHyphen/>')],
    ] as const) it(`stays between its words behind ${name}: ${mark}`, async () => {
      const session = await opened(docx(t('ab') + thing + t('cd') + close + t('ef')));
      typeAt(session, OWN, 6, 'q', ADA);
      typeAt(session, OWN, 1, 'q');
      expect(await saved(session)).toBe(`aqb${sign}cd${mark}ei(q)f|Next|`);
    });
  }

  it('is written once in the first line of a document when somebody types in the next one', async () => {
    const session = await opened(docx(t('Title') + run('<w:br/>') + t('Sub ') + PAGE, true));
    typeAt(session, NEXT, 1, 'q');
    expect(await saved(session)).toBe('Title~Sub #|qNext|');
    typeAt(session, OWN, 9, 'q');
    expect(await saved(session)).toBe('Title~Subq #|qNext|');
  });

  it('stays in front of what was typed behind it when letters on both sides are corrected', async () => {
    const session = await opened(docx(t('cat') + PAGE + t('dog')));
    typeAt(session, OWN, 3, 'X');
    type(session, 5, 6, 'i');
    type(session, 2, 3, 'r');
    expect(await saved(session)).toBe('car#Xdig|Next|');
  });

  it('stays behind letters that are suggested for the one in front of it', async () => {
    const session = await opened(docx(t('Cat') + run('<w:br/>') + t('cat') + PAGE + t('dog')));
    session.replaceRange({ story: 'body', start: { paraId: OWN, offset: 6 }, end: { paraId: OWN, offset: 7 } }, 'r', ADA);
    expect(await saved(session)).toBe('Cat~cai(r)#dog|Next|');
  });

  it('goes where it is put when it is deleted and put in elsewhere', async () => {
    const session = await opened(docx(t('A') + run('<w:br/>') + PAGE + t('B')));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    session.insertPageBreak({ story: 'body', paraId: NEXT, offset: 0 });
    expect(projected(session).lines).toBe('A~B|#Next|');
  });

  it('stands behind what is typed at the end when nothing else is left behind it', async () => {
    for (const text of ['x', 'cd']) {
      const session = await opened(docx(t('a') + run('<w:br/>') + t('b') + PAGE + t('cd')));
      type(session, 3, 5, '');
      typeAt(session, OWN, 3, text);
      expect(projected(session).lines).toBe(`a~b${text}|#Next|`);
    }
  });

  it('stays between the words that an undo brought back', async () => {
    const session = await opened(docx(t('Title') + PAGE + t('Page')));
    type(session, 3, 6, 'l');
    session.undo();
    typeAt(session, OWN, 6, 'x');
    expect(await saved(session)).toBe('Title#Pxage|Next|');
  });

  it('is asked anew when the line reads the same after an undo', async () => {
    const session = await opened(docx(t('A') + PAGE + t('B')));
    typeAt(session, OWN, 0, 'AB');
    const first = projected(session);
    expect(first.lines).toBe('ABA#B|Next|');
    session.undo();
    typeAt(session, OWN, 2, 'AB');
    expect(projected(session, first.document).lines).toBe('A#BAB|Next|');
  });

  it('stays in front of what is typed at the start of a line with two', async () => {
    const session = await opened(docx(PAGE + PAGE + t('A')));
    typeAt(session, OWN, 0, 'X');
    expect(await saved(session)).toBe('##XA|Next|');
  });

  it('stays in front of a field when the words between two breaks are deleted', async () => {
    const field = `<w:fldSimple w:instr=" PAGE ">${t('7')}</w:fldSimple>`;
    const session = await opened(docx(PAGE + t('A') + PAGE + field + t('B')));
    type(session, 0, 1, '');
    expect((await saved(session)).replace('7', '')).toBe('##FB|Next|');
  });

  it('does not come into a word that replaces the whole line', async () => {
    const session = await opened(docx(t('Title') + PAGE + t('Page')));
    type(session, 0, 9, 'Files');
    expect(await saved(session)).toBe('Files#|Next|');
  });
});

describe('a break that went from a line with the same words, or came to it', () => {
  const GLOW = '<w14:glow w14:rad="63500"><w14:srgbClr w14:val="FF0000"/></w14:glow>';
  const field = (data: string, code: string) => run(`<w:fldChar w:fldCharType="begin">${data}</w:fldChar>`) +
    run(`<w:instrText xml:space="preserve"> ${code} </w:instrText>`) + run('<w:fldChar w:fldCharType="separate"/>') + t('(1)') + run('<w:fldChar w:fldCharType="end"/>');
  for (const [name, held, thing, mark = ''] of [
    ['a smart tag', '<w:smartTag w:uri="urn:x" w:element="place">', `<w:smartTag w:uri="urn:x" w:element="place">${t('Xy')}</w:smartTag>`],
    ['custom XML', '<w:customXml w:uri="urn:x" w:element="name">', `<w:customXml w:uri="urn:x" w:element="name">${t('Xy')}</w:customXml>`],
    ['the data of a citation', '<w:fldData xml:space="preserve">PEVuZE5vdGU+</w:fldData>', field('<w:fldData xml:space="preserve">PEVuZE5vdGU+</w:fldData>', 'ADDIN EN.CITE')],
    ['a text effect', GLOW, run(`<w:rPr>${GLOW}</w:rPr><w:t>Xy</w:t>`)],
    ['a position tab', '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>', run('<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>')],
    ['a line break that clears', '<w:br w:type="textWrapping" w:clear="all"/>', run('<w:br w:type="textWrapping" w:clear="all"/>') + t('Xy')],
    ['an effect that its mark has too', `<w:r><w:rPr>${GLOW}</w:rPr><w:t>Xy</w:t></w:r>`, run(`<w:rPr>${GLOW}</w:rPr><w:t>Xy</w:t>`), `<w:pPr><w:rPr>${GLOW}</w:rPr></w:pPr>`],
  ] as const) it(`goes when it is deleted and does not cost its line ${name}`, async () => {
    const session = await opened(docx(mark + t('ab') + thing + PAGE + t('ef')));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
    expect(xml).toContain(held);
    expect(xml).not.toContain(PAGE);
  });

  it('is not written any more when it is deleted in a line of several runs with a spelling mark', async () => {
    const part = (text: string, session: string) => `<w:r w:rsidR="${session}"><w:rPr><w:sz w:val="28"/></w:rPr><w:t>${text}</w:t></w:r>`;
    const session = await opened(docx(`${part('ab', '00AA0001')}<w:proofErr w:type="spellStart"/>${part('cd', '00AA0002')}<w:proofErr w:type="spellEnd"/>` + PAGE + t('ef')));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    expect(await saved(session)).toBe('abcdef|Next|');
  });

  it('is not written any more when it is deleted in a line that is all bold', async () => {
    const bold = (inner: string) => run(`<w:rPr><w:b/></w:rPr>${inner}`);
    const session = await opened(docx(bold('<w:t>ab</w:t>') + bold('<w:br/>') + bold('<w:t>cd</w:t>') + PAGE + bold('<w:t>ef</w:t>')));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    expect(await saved(session)).toBe('ab~cdef|Next|');
  });

  it('is not written any more when it is deleted in a line with the fonts as Word writes them', async () => {
    const font = (inner: string) => run(`<w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="MS Mincho" w:hAnsi="Arial" w:cs="Arial"/></w:rPr>${inner}`);
    const session = await opened(docx(font('<w:t>ab</w:t>') + PAGE + font('<w:t>cd</w:t>')));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    expect(await saved(session)).toBe('abcd|Next|');
  });

  for (const [where, end] of [['', ''], [' that ends a section', '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>']] as const) {
    for (const [name, slots] of [
      ['one theme font', 'w:ascii="Lato" w:eastAsiaTheme="minorHAnsi"'],
      ['theme fonts', 'w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"'],
    ] as const) it(`stays deleted when its line, with ${name}, is joined with the next one${where}, and that is undone`, async () => {
      const own = run(`<w:rPr><w:rFonts ${slots}/></w:rPr><w:t>ab</w:t>`) + PAGE;
      const session = await opened(docx(`${own}</w:p><w:p w14:paraId="1A2B3C05">${end}${t('cd')}`));
      expect(await savedByEditor(session, [
        () => session.deleteRange({ story: 'body', start: { paraId: '1A2B3C05', offset: 0 }, end: { paraId: '1A2B3C05', offset: 1 } }),
        () => session.mergeParagraphs('body', OWN),
        () => session.undo(),
        () => typeAt(session, '1A2B3C09', 4, 'q'),
      ])).toEqual(['ab|cd|Next|', 'abcd|Next|', 'ab|cd|Next|', 'ab|cd|Next|Lastq|']);
    });
  }

  it('is not written any more when it is deleted beside a table with one', async () => {
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>${PAGE}</w:p></w:tc></w:tr></w:tbl>`;
    const session = await opened(docx(`${t('cell')}</w:p>${table}<w:p w14:paraId="1A2B3C05">${t('ab') + PAGE + t('cd')}`));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    expect(await saved(session)).toBe('cell|#|abcd|Next|');
  });

  it('stays in front of a table when somebody types in its line', async () => {
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>${t('cell')}</w:p></w:tc></w:tr></w:tbl>`;
    const marked = `<w:bookmarkStart w:id="7" w:name="here"/>${t('behind')}<w:bookmarkEnd w:id="7"/>`;
    const session = await opened(docx(`${PAGE}</w:p>${table}<w:p w14:paraId="1A2B3C05">${marked}`));
    typeAt(session, OWN, 0, 'q');
    expect(await saved(session)).toBe('q#|cell|behind|Next|');
  });

  it('does not come back from a suggestion that is rejected', async () => {
    const session = await opened(docx(`<w:ins w:id="41" w:author="Grace" w:date="2026-01-05T10:00:00Z">${t('new') + PAGE}</w:ins>${t(' kept')}`));
    for (const { revisionId } of session.listRevisions()) session.rejectChange({ revisionId });
    typeAt(session, '1A2B3C09', 1, 'q');
    expect(await saved(session)).not.toContain('#');
  });

  it('stays behind the words its line is joined to, in a file whose lines have no ids', async () => {
    const session = await opened(docx([t('Title'), PAGE, PAGE + t('Third')].join('</w:p><w:p>'), false, false));
    session.mergeParagraphs('body', session.paragraphs('body')[1]!.paraId);
    session.insertPageBreak({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 });
    expect(await saved(session)).toBe('Title#|#Third|Next|#');
  });

  for (const [mark, close] of [['#', PAGE], ['%', COLUMN]] as const) {
    it(`is not written any more when it is deleted: ${mark}`, async () => {
      const session = await opened(docx(t('ab') + run('<w:br/>') + t('cd') + close + t('ef')));
      session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
      expect(await saved(session)).toBe('ab~cdef|Next|');
    });

    it(`is not written any more when it is deleted and a letter of its line is made bold: ${mark}`, async () => {
      const session = await opened(docx(t('ab') + run('<w:br/>') + t('cd') + close + t('ef')));
      session.formatRange({ story: 'body', start: { paraId: OWN, offset: 0 }, end: { paraId: OWN, offset: 1 } }, { bold: true });
      session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
      expect(await saved(session)).toBe('ab~cdef|Next|');
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      expect(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml'])).toContain('<w:b/>');
    });

    it(`is written in front of a line that holds one itself, and the next line keeps its own: ${mark}`, async () => {
      const session = await opened(docx(t('ab') + run('<w:br/>') + t('cd') + close));
      session.insertPageBreak({ story: 'body', paraId: OWN, offset: 0 });
      session.insertPageBreak({ story: 'body', paraId: '1A2B3C09', offset: 0 });
      expect(await saved(session)).toBe(`#ab~cd${mark}|Next|#`);
    });

    it(`of a line that is deleted stands in front of the next one, which keeps its own: ${mark}`, async () => {
      const alike = (close: string) => t('A') + run('<w:br/>') + close + t('B');
      const other = close === PAGE ? COLUMN : PAGE;
      const session = await opened(docx([alike(other), alike(other), alike(close)].join('</w:p><w:p w14:paraId="1A2B3C05">')
        .replace('1A2B3C05', '1A2B3C04')));
      session.deleteRange({ story: 'body', start: { paraId: '1A2B3C04', offset: 0 }, end: { paraId: '1A2B3C05', offset: 0 } });
      expect(await saved(session)).toBe(`A~B|${mark === '#' ? '%' : '#'}A~${mark}B|Next|`);
    });

    it(`goes with its line when the line is deleted from its first word to that of the next one: ${mark}`, async () => {
      const alike = (close: string) => t('A') + run('<w:br/>') + close + t('B');
      const other = close === PAGE ? COLUMN : PAGE;
      const session = await opened(docx([alike(other), alike(other), alike(close)].join('</w:p><w:p w14:paraId="1A2B3C05">')
        .replace('1A2B3C05', '1A2B3C04')));
      session.deleteRange({ story: 'body', start: { paraId: '1A2B3C04', offset: 1 }, end: { paraId: '1A2B3C05', offset: 1 } });
      expect(await saved(session)).toBe(`A~${mark === '#' ? '%' : '#'}B|A~${mark}B|Next|`);
    });
  }
});

describe('a break in a line that nobody edited, when another one is deleted', () => {
  const MID = '1A2B3C05';
  const LINE = '1A2B3C06';
  const SOFT = run('<w:br/>');
  const TABLE = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p>${inner}</w:p></w:tc></w:tr></w:tbl>`;
  const LINK = `<w:hyperlink w:anchor="here">${t('Go')}<w:fldSimple w:instr=" PAGE ">${t('1')}</w:fldSimple></w:hyperlink>`;
  const around = (own: string, closes = false) =>
    docx(`${t('ab') + PAGE}</w:p><w:p w14:paraId="${MID}">${t('Mid')}</w:p><w:p w14:paraId="${LINE}">${own}`, false, true, closes);
  const removed = (session: YrsSession, paraId: string, offset = 0) =>
    session.deleteRange({ story: 'body', start: { paraId, offset }, end: { paraId, offset: offset + 1 } });

  for (const [name, own, want, undone] of [
    ['a line break, after an undo', t('x') + SOFT + t('cat') + PAGE + t('dog'), 'x~cat#dog', 5],
    ['a line break, after an undo at its end', t('x') + SOFT + t('cat') + PAGE + t('dog'), 'x~cat#dog', 7],
    ['a footnote mark, after an undo', t('x') + run('<w:footnoteReference w:id="2"/>') + t('cat') + PAGE + t('dog'), 'xcat#dog', 5],
    ['a link that holds a field', LINK + PAGE + t('dog'), 'Go1F#dog', undefined],
    ['a sign of a font and a line break', run('<w:sym w:font="Wingdings" w:char="F0E0"/>') + SOFT + t('cat') + PAGE + t('dog'), '~cat#dog', undefined],
  ] as const) {
    it(`stays beside ${name}`, async () => {
      const session = await opened(around(own));
      if (undone !== undefined) {
        removed(session, LINE, undone);
        session.undo();
      }
      removed(session, MID);
      expect(await saved(session)).toBe(`ab|Mid|${want}|Next|`);
    });
  }

  for (const [name, bytes, want] of [
    ['closes the document', around(t('x') + SOFT + t('cat') + PAGE + t('dog'), true), 'ab|Mid|x~cat#dog|'],
    ['closes the document with a link', around(LINK + PAGE + t('dog'), true), 'ab|Mid|Go1F#dog|'],
    ['closes its section', around(`<w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr>${LINK + PAGE + t('dog')}`), 'ab|Mid|Go1F#dog|Next|'],
    ['stands in front of a table', around(`${LINK + PAGE + t('dog')}</w:p>${TABLE(t('cell'))}<w:p w14:paraId="1A2B3C07">${t('behind')}`), 'ab|Mid|Go1F#dog|cell|behind|Next|'],
    ['closes a cell', around(`${t('x')}</w:p>${TABLE(LINK + PAGE + t('dog'))}<w:p w14:paraId="1A2B3C07">${t('behind')}`), 'ab|Mid|x|Go1F#dog|behind|Next|'],
  ] as const) it(`stays where its line ${name}`, async () => {
    const session = await opened(bytes);
    removed(session, MID);
    expect(await saved(session)).toBe(want);
  });

  it('stays when two lines are written anew, one of them with a field', async () => {
    const field = run('<w:fldChar w:fldCharType="begin"/>') + run('<w:instrText xml:space="preserve"> SEQ x </w:instrText>') + run('<w:fldChar w:fldCharType="separate"/>') + t('(1)') + run('<w:fldChar w:fldCharType="end"/>');
    const session = await opened(docx([t('ab') + PAGE, t('Mid'), field + PAGE, t('Mid'), LINK + PAGE + t('dog')]
      .map((inner, index) => index === 0 ? inner : `</w:p><w:p w14:paraId="1A2B3C1${index}">${inner}`).join('')));
    removed(session, '1A2B3C11');
    removed(session, '1A2B3C13');
    expect(await saved(session)).toContain('Go1F#dog');
  });

  it('stays between its words when Enter puts an empty line behind them', async () => {
    const session = await opened(docx(t('ab') + PAGE + t('cd')));
    session.splitParagraph({ story: 'body', paraId: OWN, offset: 4 });
    expect(await saved(session)).toBe('ab#cd||Next|');
  });

  it('is the one that goes when the next line holds another', async () => {
    const session = await opened(docx(`${t('ab') + PAGE + t('cd')}</w:p><w:p w14:paraId="${MID}">${t('x') + SOFT + t('cat') + PAGE + t('dog')}`));
    removed(session, MID);
    const lines = await saved(session);
    expect([lines.split('|')[0], lines.split('#').length - 1]).toEqual(['abcd', 1]);
  });

  it('stays after an undo brought it back itself', async () => {
    const session = await opened(around(t('x') + SOFT + t('cat') + PAGE + t('dog')));
    removed(session, NEXT);
    session.undo();
    removed(session, MID);
    expect(await saved(session)).toBe('ab|Mid|x~cat#dog|Next|');
  });

  it('is not written in front of the next line too when that one is edited', async () => {
    const session = await opened(docx(`${LINK + PAGE}</w:p><w:p w14:paraId="${MID}">${t('ab') + SOFT + t('cd') + PAGE}`));
    typeAt(session, MID, 3, 'q');
    expect(await saved(session)).toBe('Go1F#|abq~cd#|Next|');
  });

  it('stays where its line closes the document behind one that was edited', async () => {
    const own = t('x') + SOFT + t('cat') + PAGE + t('dog');
    const session = await opened(docx(`${own}</w:p><w:p w14:paraId="${LINE}">${run('<w:sym w:font="Wingdings" w:char="F0E0"/>') + SOFT + t('cat') + PAGE + t('dog')}`, false, true, true));
    removed(session, LINE);
    session.undo();
    removed(session, OWN, 5);
    expect(await saved(session)).toContain('|~cat#dog|');
  });

  it('stays when the one in front goes and another line is edited', async () => {
    const session = await opened(docx([t('ab') + SOFT + t('cd') + PAGE, t('ab') + PAGE, t('x') + SOFT + t('cat') + COLUMN + t('dog'), LINK + PAGE + t('dog')]
      .map((inner, index) => index === 0 ? inner : `</w:p><w:p w14:paraId="1A2B3C1${index}">${inner}`).join('')));
    removed(session, '1A2B3C12');
    removed(session, OWN);
    expect(await saved(session)).toBe('b~cd#|ab|x~cat%dog|Go1F#dog|Next|');
  });
});

describe('a break that closes its line', () => {
  for (const [name, own, want] of [
    ['a page break', t('Own') + PAGE, 'Own more#|Next|'],
    ['a page break in the same run', run('<w:t>Own</w:t><w:br w:type="page"/>'), 'Own more#|Next|'],
    ['two page breaks', t('Own') + PAGE + PAGE, 'Own more##|Next|'],
    ['a column break', t('Own') + COLUMN, 'Own more%|Next|'],
    ['a page break behind one that opens the line', PAGE + t('Own') + PAGE, '#Own more#|Next|'],
  ] as const) {
    it(`stands behind words typed at the end: ${name}`, async () => {
      const session = await opened(docx(own));
      typeAt(session, OWN, 3, ' more');
      expect(await saved(session)).toBe(want);
      typeAt(session, OWN, 8, '!');
      expect(await saved(session)).toBe(want.replace('more', 'more!'));
    });
  }

  it('stands behind a suggestion typed at the end, also once that is rejected', async () => {
    const session = await opened(docx(t('Own') + PAGE));
    typeAt(session, OWN, 3, ' more', ADA);
    expect(await saved(session)).toBe('Owni( more)#|Next|');
    session.rejectChange({ revisionId: session.listRevisions()[0]!.revisionId });
    expect(await saved(session)).toBe('Own#|Next|');
  });

  it('is gone once it is deleted', async () => {
    const session = await opened(docx(t('Own') + PAGE));
    session.deleteRange({ story: 'body', start: { paraId: NEXT, offset: 0 }, end: { paraId: NEXT, offset: 1 } });
    typeAt(session, OWN, 3, ' more');
    expect(await saved(session)).toBe('Own more|Next|');
  });
});
