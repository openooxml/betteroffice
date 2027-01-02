import { afterEach, expect, test as shared } from 'bun:test';
import JSZip from 'jszip';

import { parseDocx } from '../docx';
import { repackDocx } from '../docx/rezip';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { sectionPackage } from './sectionTestPackage';
import { yrsToDocument } from './yrsToDocument';

const test = shared.skipIf(!readFieldsInChanges);
afterEach(() => readFieldsInChanges?.(false));

/** A session that opens its document as the editor does for one person. */
async function alone(): Promise<YrsSession> {
  const session = await createYrsSession();
  readFieldsInChanges!(true);
  return openedAsSet(session);
}

const author = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const section = (left: number, header: string, start: number) =>
  `<w:sectPr><w:headerReference w:type="default" r:id="${header}"/><w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/><w:pgNumType w:start="${start}"/></w:sectPr>`;
const line = (id: number, text: string, properties = '') =>
  `<w:p w14:paraId="1000000${id}">${properties && `<w:pPr>${properties}</w:pPr>`}${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>${line(9, 'Cell')}</w:tc></w:tr></w:tbl>`;

async function source(before = '', behind = ''): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await sectionPackage());
  const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  zip.file('word/document.xml', `<w:document xmlns:w="${word}" xmlns:r="${relationships}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${
    line(1, 'First')}${before}${line(2, 'Second', section(1300, 'rId7', 3))}${behind}${line(3, 'Third')}${line(4, 'Fourth').replace('<w:r>', `${UNKNOWN}<w:r>`)}${section(1700, 'rId8', 8)}</w:body></w:document>`);
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
    ['rId7', 'rId8'].map((id, at) => `<Relationship Id="${id}" Type="${relationships}/header" Target="header${at + 1}.xml"/>`).join('')}</Relationships>`);
  for (const at of [1, 2]) zip.file(`word/header${at}.xml`, `<w:hdr xmlns:w="${word}"><w:p><w:r><w:t>Header ${at}</w:t></w:r></w:p></w:hdr>`);
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>', `${[1, 2].map(at => `<Override PartName="/word/header${at}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`).join('')}</Types>`));
  return zip.generateAsync({ type: 'uint8array' });
}

/** Markup the editor does not hold: it stays unless the whole body is written again. */
const UNKNOWN = '<w:smartTag w:uri="urn:x" w:element="place"/>';
const FIRST = '#1300 rId7 3';
const LAST = '#1700 rId8 8';

/** The body's own paragraphs and tables of a saved file, each section with its margin, header and first page number. */
async function lines(bytes: Uint8Array): Promise<string[]> {
  const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
  const described = (properties: string) => `#${/w:left="(\d+)"/.exec(properties)?.[1]} ${/r:id="(\w+)"/.exec(properties)?.[1]} ${/w:start="(\d+)"/.exec(properties)?.[1]}`;
  return [...xml.matchAll(/<w:tbl>[\s\S]*?<\/w:tbl>|<w:p(?: [^>]*)?(?:\/>|>[\s\S]*?<\/w:p>)|<w:sectPr[\s\S]*?<\/w:sectPr>/g)].map(([part]) => {
    if (part.startsWith('<w:tbl')) return 'table';
    const text = [...part.matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)</g)].map(([, value]) => value).join('');
    const own = /<w:sectPr[\s\S]*?<\/w:sectPr>/.exec(part)?.[0];
    return text + (own ? described(own) : '');
  });
}

async function check(session: YrsSession, bytes: Uint8Array, expected: string[]): Promise<void> {
  const closing = expected.map((entry, at) => entry.includes('#') ? at : -1).filter(at => at >= 0);
  expect(session.listSections()).toHaveLength(closing.length);
  const saved = (await saveYrsDocx(session)).bytes;
  expect(await lines(saved)).toEqual(expected);
  expect(await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')).toContain(UNKNOWN);
  const base = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  expect(await lines(new Uint8Array(await repackDocx(yrsToDocument(session, base))))).toEqual(expected);
  const reopened = await alone();
  try {
    reopened.seedFromDocx(saved);
    expect(reopened.listSections()).toHaveLength(closing.length);
  } finally { reopened.destroy(); }
}

const at = (offset: number, paraId = '10000002') => ({ story: 'body', paraId, offset });
const id = (session: YrsSession, text: string) => session.paragraphs('body').find(paragraph => paragraph.text === text)!.paraId;
type Edit = (session: YrsSession) => void;

const rest = ['Third', 'Fourth', LAST];
const rows: Array<[string, Edit, string[], [string, string]?]> = [
  ['Enter in front of the closing line', s => { s.splitParagraph(at(0)); }, ['First', '', `Second${FIRST}`, ...rest]],
  ['Enter inside the closing line', s => { s.splitParagraph(at(3)); }, ['First', 'Sec', `ond${FIRST}`, ...rest]],
  ['Enter behind the closing line', s => { s.splitParagraph(at(6)); }, ['First', 'Second', FIRST, ...rest]],
  ['Enter twice in the closing line', s => { const { firstParaId } = s.splitParagraph(at(4)); s.splitParagraph(at(2, firstParaId)); }, ['First', 'Se', 'co', `nd${FIRST}`, ...rest]],
  ['Enter twice and Backspace', s => { const { firstParaId } = s.splitParagraph(at(4)); s.splitParagraph(at(2, firstParaId)); s.mergeParagraphs('body', id(s, 'co')); }, ['First', 'Se', `cond${FIRST}`, ...rest]],
  ['Enter and Backspace', s => { s.mergeParagraphs('body', s.splitParagraph(at(3)).firstParaId); }, ['First', `Second${FIRST}`, ...rest]],
  ['Enter behind the closing line and Backspace', s => { s.mergeParagraphs('body', s.splitParagraph(at(6)).firstParaId); }, ['First', `Second${FIRST}`, ...rest]],
  ['Enter and undo', s => { s.splitParagraph(at(3)); expect(s.undo()).toBe(true); }, ['First', `Second${FIRST}`, ...rest]],
  ['Enter, undo and redo', s => { s.splitParagraph(at(3)); s.undo(); expect(s.redo()).toBe(true); }, ['First', 'Sec', `ond${FIRST}`, ...rest]],
  ['a suggested Enter accepted', s => { const { revisionId } = s.splitParagraph(at(3), author); s.acceptChange({ revisionId: revisionId! }); }, ['First', 'Sec', `ond${FIRST}`, ...rest]],
  ['a suggested Enter rejected', s => { const { revisionId } = s.splitParagraph(at(3), author); s.rejectChange({ revisionId: revisionId! }); }, ['First', `Second${FIRST}`, ...rest]],
  ['a suggested Enter left open', s => { s.splitParagraph(at(3), author); }, ['First', 'Sec', `ond${FIRST}`, ...rest]],
  // The record of the change holds the section as well, in both halves.
  ...[0, 3, 6].flatMap(offset => (['rejectChange', 'acceptChange'] as const).map((decide): [string, Edit, string[]] =>
    [`a suggested alignment ${decide === 'rejectChange' ? 'rejected' : 'accepted'} after Enter behind ${offset} letters`, s => {
      s.setParagraphAttrs({ story: 'body', start: at(0), end: at(0) }, { alignment: 'center' }, author);
      s.splitParagraph(at(offset));
      for (let [change] = s.listRevisions(); change; [change] = s.listRevisions()) s[decide]({ revisionId: change.revisionId });
    }, ['First', 'Second'.slice(0, offset), `${'Second'.slice(offset)}${FIRST}`, ...rest]])),
  ['Backspace in front of the closing line', s => { s.mergeParagraphs('body', '10000001'); }, [`FirstSecond${FIRST}`, ...rest]],
  ['Backspace in front of the closing line after one behind a table', s => { s.mergeParagraphs('body', '10000005'); }, ['First', 'table', `FifthSecond${FIRST}`, ...rest], [table + line(5, 'Fifth'), '']],
  ['Backspace in front of the closing line after one behind a content control', s => { s.mergeParagraphs('body', '10000005'); }, ['First', 'Cell', `FifthSecond${FIRST}`, ...rest], [`<w:sdt><w:sdtPr><w:id w:val="44"/></w:sdtPr><w:sdtContent>${line(9, 'Cell')}</w:sdtContent></w:sdt>${line(5, 'Fifth')}`, '']],
  ['a selection up to the end of the closing line deleted', s => { s.deleteRange({ story: 'body', start: at(2, '10000001'), end: at(6) }); }, [`Fi${FIRST}`, ...rest]],
  ['two lines pasted over the closing line', s => { s.replaceRange({ story: 'body', start: at(0), end: at(6) }, 'NewText'); s.splitParagraph(at(3)); }, ['First', 'New', `Text${FIRST}`, ...rest]],
  // A table counts as the first position of the paragraph behind it.
  ['Enter behind a table', s => { s.splitParagraph(at(4)); }, ['First', 'table', 'Sec', `ond${FIRST}`, ...rest], [table, '']],
  ['Enter in front of a table', s => { s.splitParagraph(at(0)); }, ['First', '', 'table', `Second${FIRST}`, ...rest], [table, '']],
  ['Enter behind a table and in front of it', s => { s.splitParagraph(at(1)); s.splitParagraph(at(0, s.paragraphs('body')[1]!.paraId)); }, ['First', '', 'table', '', `Second${FIRST}`, ...rest], [table, '']],
  ['Enter behind a table in an empty line', s => { s.splitParagraph(at(1, '10000005')); }, ['First', `Second${FIRST}`, 'table', '', '#1500 rId7 5', ...rest], ['', table + line(5, '', section(1500, 'rId7', 5))]],
  ['Enter in front of a table before an empty line', s => { s.splitParagraph(at(0, '10000005')); }, ['First', `Second${FIRST}`, '', 'table', '#1500 rId7 5', ...rest], ['', table + line(5, '', section(1500, 'rId7', 5))]],
  ['Enter in an empty section', s => { s.splitParagraph(at(0, '10000005')); }, ['First', `Second${FIRST}`, '', '#1500 rId7 5', ...rest], ['', line(5, '', section(1500, 'rId7', 5))]],
];

for (const [name, edit, expected, around] of rows) test(`${name} leaves each section to its own line`, async () => {
  const bytes = await source(...around ?? []);
  const session = await alone();
  try {
    session.seedFromDocx(bytes);
    edit(session);
    await check(session, bytes, expected);
  } finally { session.destroy(); }
});

for (const [name, text] of [['an empty line', ''], ['a line', 'Fifth']] as const)
for (const [place, before] of [['', ''], [' behind a table', table]] as const)
for (const closing of ['Sixth', ''])
for (const margin of [false, true]) test(`Backspace after ${name}${place} in ${closing ? 'a' : 'an empty'} closing line${margin ? ' and a changed margin' : ''} touches nothing else`, async () => {
  const session = await alone();
  try {
    session.seedFromDocx(await source('', before + line(5, text) + line(6, closing, section(1500, 'rId7', 5))));
    session.mergeParagraphs('body', '10000005');
    if (margin) session.setSectionProperties('final', { margins: { left: 1800 } });
    const saved = (await saveYrsDocx(session)).bytes;
    expect(await lines(saved)).toEqual(['First', `Second${FIRST}`, ...(before ? ['table'] : []), `${text}${closing}#1500 rId7 5`, 'Third', 'Fourth', margin ? LAST.replace('1700', '1800') : LAST]);
    expect(await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')).toContain(UNKNOWN);
  } finally { session.destroy(); }
});

/** The line with a mark around its text that says who may edit it in a protected document. */
const open = (paragraph: string) => paragraph.replace('<w:r>', '<w:permStart w:id="7" w:edGrp="everyone"/><w:r>').replace('</w:r>', '</w:r><w:permEnd w:id="7"/>');
const closing = line(6, 'Sixth', section(1500, 'rId7', 5).replace('</w:sectPr>', '<w:noEndnote/></w:sectPr>'));
const doubled = ['Sixth#1500 rId7 5'].flatMap(whole => ['Six#1500 rId7 5', whole.slice(3)]);
for (const [where, front, end, behind] of [
  ['in front of', open(line(5, 'Fifth')), closing, ''], ['in', line(5, 'Fifth'), open(closing.replace('<w:noEndnote/>', '')), ''], ['behind', line(5, 'Fifth'), closing, open(line(8, 'Eighth'))],
] as const) test(`a mark for who may edit ${where} the closing line: Enter and Backspace work as they did`, async () => {
  const rest = [...(behind ? ['Eighth'] : []), 'Third', 'Fourth', LAST];
  for (const [edit, expected] of [
    [(s: YrsSession) => { s.splitParagraph(at(3, '10000006')); }, ['Fifth', ...doubled]], [(s: YrsSession) => { s.mergeParagraphs('body', '10000005'); }, ['FifthSixth']],
    [(s: YrsSession) => { s.deleteRange({ story: 'body', start: at(5, '10000005'), end: at(0, '10000006') }); }, ['FifthSixth']],
  ] as const) {
    const session = await alone();
    try {
      session.seedFromDocx(await source('', front + end + behind));
      edit(session);
      expect(await lines((await saveYrsDocx(session)).bytes)).toEqual(['First', `Second${FIRST}`, ...expected, ...rest]);
    } finally { session.destroy(); }
  }
});

for (const [name, first] of [
  ['joined with an empty line', s => { s.mergeParagraphs('body', '10000005'); }], ['given an empty line in front', s => { s.splitParagraph(at(0, '10000008')); }],
] as Array<[string, Edit]>) test(`a line open for editing, ${name}: a section end behind it opens no other text`, async () => {
  const edits: Array<[Edit, number]> = [
    [s => { const all = s.paragraphs('body'); s.mergeParagraphs('body', all[all.findIndex(paragraph => paragraph.paraId === '10000006') - 1]!.paraId); }, 2],
    [s => { s.splitParagraph(at(3, '10000006')); }, 4],
  ];
  for (const [second, sections] of edits) {
    const session = await alone();
    try {
      session.seedFromDocx(await source('', line(5, '') + open(line(8, 'Eighth')) + closing.replace('<w:noEndnote/>', '')));
      first(session);
      second(session);
      expect(session.listSections()).toHaveLength(sections);
      const xml = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const opened = /<w:permStart[\s\S]*<w:permEnd/.exec(xml)?.[0].replace(/<[^>]*>?/g, '') ?? '';
      expect(['', 'Eighth']).toContain(opened);
    } finally { session.destroy(); }
  }
});

shared('a document that two people have open gives both parts of a split line the section end', async () => {
  const bytes = await source();
  const opener = await createYrsSession({ clientId: 71 });
  const joined = await createYrsSession({ clientId: 72 });
  try {
    opener.seedFromDocx(bytes);
    joined.openDocx(bytes, false);
    joined.applyUpdate(opener.encodeState());
    const { firstParaId } = joined.splitParagraph(at(3));
    expect(firstParaId).toBe('10000002');
    opener.applyUpdate(joined.encodeState());
    for (const session of [opener, joined]) {
      expect(session.listSections()).toHaveLength(3);
      expect(await lines((await saveYrsDocx(session)).bytes)).toEqual(['First', `Sec${FIRST}`, `ond${FIRST}`, ...rest]);
    }
  } finally { opener.destroy(); joined.destroy(); }
});

test('taking out a line that only some may edit in front of the closing line leaves the closing line alone', async () => {
  const session = await alone();
  try {
    session.seedFromDocx(await source('', line(7, 'Zero') + open(line(5, 'Fifth')) + closing));
    session.deleteRange({ story: 'body', start: at(0, '10000005'), end: at(5, '10000005') });
    session.mergeParagraphs('body', '10000007');
    const xml = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
    expect(xml).toContain(closing);
    expect(xml).toContain(UNKNOWN);
    expect(xml).not.toContain('Fifth');
  } finally { session.destroy(); }
});

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const words = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const page = run('<w:br w:type="page"/>');
const picture = run('<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Shape"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="urn:unknown"/></a:graphic></wp:inline></w:drawing>');
const note = (kind: string) => `<w:comment${kind} w:id="1"/>`;
const noted = `${note('RangeEnd')}${run(note('Reference'))}`;
const HELD: Record<string, [string, string?]> = {
  'a page break and a picture': [`${page}${picture}`],
  'a page break and a line break': [`${page}${words('Part II')}${run('<w:br/>')}${words('Annexes')}`],
  'a page break and a link': [`${page}${words('See ')}<w:hyperlink w:anchor="here">${words('appendix')}</w:hyperlink>`],
  'a page break inside': [`${words('A')}${page}${words('B')}`],
  'the end of a comment from an earlier line': [`${words('Closing')}${noted}`, `<w:p w14:paraId="10000008">${note('RangeStart')}${words('Eighth')}</w:p>`],
  'a comment of its own': [`${note('RangeStart')}${words('Closing')}${noted}`],
  'a bookmark': [`<w:bookmarkStart w:id="4" w:name="here"/>${words('Closing')}<w:bookmarkEnd w:id="4"/>`],
  'a field': [`<w:fldSimple w:instr=" PAGE ">${words('1')}</w:fldSimple>`],
  'a tracked insertion': [`<w:ins w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${words('Closing')}</w:ins>`],
  'a text effect the editor does not know': [run('<w:rPr><w14:textOutline w14:w="9525"/></w:rPr><w:t>Closing</w:t>')],
};
for (const [name, [inner, before = '']] of Object.entries(HELD)) test(`Enter behind a closing line with ${name} leaves that line as the file has it`, async () => {
  const held = `<w:p w14:paraId="10000005"><w:pPr>${section(1500, 'rId7', 5)}</w:pPr>${inner}</w:p>`;
  const session = await alone();
  try {
    session.seedFromDocx(await source('', before + held));
    const { length } = session.paragraphSpans('body').find(({ paraId }) => paraId === '10000005')!;
    expect(session.splitParagraph(at(length, '10000005')).firstParaId).toBe('10000005');
    const xml = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
    expect(xml).toContain(held);
    expect(xml).toContain(UNKNOWN);
  } finally { session.destroy(); }
});

const character = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const PLACED: typeof HELD = {
  'a picture': [picture],
  'words and a computed field': [words('Closing ') + character('begin') + run('<w:instrText xml:space="preserve"> DATE </w:instrText>') + character('separate') + words('May') + character('end')],
  'an equation': ['<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'],
  'a content control': [`<w:sdt><w:sdtPr><w:id w:val="55"/></w:sdtPr><w:sdtContent>${words('held')}</w:sdtContent></w:sdt>`],
};
for (const [name, [inner, before = '']] of Object.entries({ ...HELD, ...PLACED })) if (!inner.startsWith(page)) test(`Enter in front of a closing line with ${name} leaves that line as the file has it`, async () => {
  const held = `<w:p w14:paraId="10000005"><w:pPr>${section(1500, 'rId7', 5)}</w:pPr>${inner}</w:p>`;
  const session = await alone();
  try {
    session.seedFromDocx(await source('', before + held));
    const { secondParaId } = session.splitParagraph(at(0, '10000005'));
    const { bytes } = await saveYrsDocx(session);
    expect(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')).toContain(held);
    expect(secondParaId).toBe('10000005');
    expect(session.listSections()).toHaveLength(3);
    expect((await lines(bytes)).filter(line => line.includes('#1500'))).toHaveLength(1);
  } finally { session.destroy(); }
});

const SILENT = ['caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'vanish', 'rtl', 'cs'].map(name => `<w:${name} w:val="0"/>`)
  .concat('<w:color w:val="auto"/>', '<w:highlight w:val="none"/>', '<w:u w:val="none"/>', '<w:shd w:val="clear" w:fill="auto"/>', '<w:vertAlign w:val="baseline"/>', '<w:em w:val="none"/>', '<w:effect w:val="none"/>');
for (const setting of SILENT) test(`Enter behind a closing line with ${setting} leaves that line as the file has it`, async () => {
  const held = `<w:p w14:paraId="10000005"><w:pPr>${section(1500, 'rId7', 5)}</w:pPr>${run(`<w:rPr>${setting}</w:rPr><w:t>Clo</w:t><w:tab/><w:t>sing</w:t>`)}</w:p>`;
  for (const [offset, sections] of [[8, 3], [0, 3]] as const) {
    const session = await alone();
    try {
      session.seedFromDocx(await source('', held));
      session.splitParagraph(at(offset, '10000005'));
      expect(await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string')).toContain(held);
      expect(session.listSections()).toHaveLength(sections);
    } finally { session.destroy(); }
  }
});

test('Enter in an empty closing line leaves a tab stop without a leader as the file has it', async () => {
  const tabs = '<w:tabs><w:tab w:val="left" w:leader="none" w:pos="7248"/></w:tabs>';
  const session = await alone();
  try {
    session.seedFromDocx(await source('', `<w:p w14:paraId="10000005"><w:pPr>${tabs}${section(1500, 'rId7', 5)}</w:pPr></w:p>`));
    session.splitParagraph(at(0, '10000005'));
    expect(await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string')).toContain(tabs);
  } finally { session.destroy(); }
});

const START = '<w:bookmarkStart w:id="9" w:name="block"/>', END = '<w:bookmarkEnd w:id="9"/>';
for (const [place, before, open] of [['behind', `${START}<w:p w14:paraId="10000008">${run('<w:rPr><w14:textOutline w14:w="9525"/></w:rPr><w:t>Eighth</w:t>')}</w:p>${END}`, ''], ['inside', '<w:p w14:paraId="10000008"/>', START]] as const)
  for (const [act, change] of Object.entries({
    'new margins and Enter': (session: YrsSession) => { session.setSectionProperties('10000005', { margins: { left: 1234 } }); session.splitParagraph(at(3, '10000005')); },
    'a page break': (session: YrsSession) => { session.insertPageBreak(at(3, '10000005')); },
  })) test(`${act} in a closing line ${place} a bookmark between lines leaves the other lines as the file has them`, async () => {
    const session = await alone();
    try {
      session.seedFromDocx(await source('', `${before}${open}<w:p w14:paraId="10000005"><w:pPr>${section(1500, 'rId7', 5)}</w:pPr>${words('Closing')}</w:p>${open ? END : ''}`));
      change(session);
      const xml = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(xml).toContain(UNKNOWN);
      expect(xml).toContain(before);
      expect(xml.indexOf(START)).toBeLessThan(xml.indexOf('>Clo<'));
      expect(xml.indexOf(END) < xml.indexOf('>Clo<')).toBe(!open);
      expect(session.listSections()).toHaveLength(3);
    } finally { session.destroy(); }
  });

const drawn: Array<[string, Edit]> = [
  ['a comment', s => { s.addComment([{ story: 'body', start: at(1), end: at(4) }], author.name, author.date, 'Why?'); }],
  ['a line break', s => { s.insertLineBreak(at(3)); }],
];
for (const [name, draw] of drawn) test(`Enter behind a closing line that got ${name} since gives both parts the section end`, async () => {
  const session = await alone();
  try {
    session.seedFromDocx(await source());
    draw(session);
    const { length } = session.paragraphSpans('body').find(({ paraId }) => paraId === '10000002')!;
    expect(session.splitParagraph(at(length)).firstParaId).toBe('10000002');
  } finally { session.destroy(); }
});

for (const [name, twin] of [['holds a tilde', '10000002~1'], ['stands twice', '10000002']] as const) test(`a paragraph number that ${name} in the file is not taken for the first part of a split`, async () => {
  const bookmark = '<w:bookmarkStart w:id="4" w:name="around"/>';
  const end = '<w:bookmarkEnd w:id="4"/>';
  const other = line(9, 'Twin').replace('10000009', twin);
  for (const [before, behind] of [[bookmark, end + other], [other + bookmark, end]] as const) {
    const bytes = await source(before, behind);
    const session = await alone();
    try {
      session.seedFromDocx(bytes);
      session.insertText({ story: 'body', paraId: id(session, 'Twin'), offset: 4 }, '!');
      session.splitParagraph({ story: 'body', paraId: id(session, 'Second'), offset: 3 });
      session.splitParagraph({ story: 'body', paraId: id(session, 'Sec'), offset: 2 });
      const base = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
      for (const saved of [(await saveYrsDocx(session)).bytes, new Uint8Array(await repackDocx(yrsToDocument(session, base)))]) {
        const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
        const order = [...xml.matchAll(/<w:bookmarkStart|<w:bookmarkEnd|<w:t(?: [^>]*)?>([^<]*)</g)].map(([tag, text]) => text ?? tag.slice(3)).join(' ').replace('Twin !', 'Twin!');
        expect(order).toContain('bookmarkStart Se c ond bookmarkEnd');
        expect(order.split('Twin!')).toHaveLength(2);
      }
    } finally { session.destroy(); }
  }
});

const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const SET = '<w:r w:rsidR="00AA00AA"><w:rPr><w:rtl w:val="0"/><w:rFonts w:ascii="Lato" w:eastAsiaTheme="minorHAnsi"/></w:rPr><w:t>Front</w:t></w:r>';
const ENTRY = `<w:p w14:paraId="10000006">${mark('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${mark('separate')}<w:r><w:t>Entry</w:t></w:r></w:p>`;
/** What stands in the line in front of a section's last line, and what comes before it. */
const FRONTS = {
  'words with settings the editor does not hold': [SET, ''],
  'the end of a table of contents': [mark('end'), ENTRY],
  'words and the end of a table of contents': [SET + mark('end'), ENTRY],
  'a citation with its data': [`<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">PEVuZE5vdGU+</w:fldData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>${mark('separate')}<w:r><w:t>(1)</w:t></w:r>${mark('end')}`, ''],
} as const;

for (const [name, [front, ahead]] of Object.entries(FRONTS)) for (const second of ['', 'Second']) for (const one of [true, false]) {
  const closing = second ? 'a last line with words' : 'an empty last line';
  (one ? test : shared)(`${name}, joined with ${closing} of a section, is written as it was, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`${ahead}<w:p w14:paraId="10000005"><w:pPr><w:jc w:val="center"/></w:pPr>${front}</w:p>`));
    const words = '<w:r><w:t>Second</w:t></w:r>';
    const xml = (await opened.file('word/document.xml')!.async('string')).replace(words, second && words);
    opened.file('word/document.xml', xml);
    const bytes = await opened.generateAsync({ type: 'uint8array' });
    const end = section(1300, 'rId7', 3);
    const joined = (text: string) => xml.replace(`${front}</w:p><w:p w14:paraId="10000002"><w:pPr>${end}</w:pPr>`, text)
      .replace('10000005"><w:pPr><w:jc w:val="center"/>', `10000002"><w:pPr><w:jc w:val="center"/>${end}`);
    for (const typed of [false, true]) {
      const session = one ? await alone() : await createYrsSession();
      try {
        session.openDocx(bytes, true);
        session.mergeParagraphs('body', '10000005');
        if (typed) session.insertText({ story: 'body', paraId: '10000002', offset: 0 }, 'x');
        const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
        const added = /<w:r(?: [^>]*)?>(?:<w:rPr>(?:(?!<\/w:rPr>).)*<\/w:rPr>)?<w:t>Second<\/w:t><\/w:r>/;
        // Half a field and words of both lines: the joined line alone is written anew.
        const anew = typed || (front === SET + mark('end') && second !== '');
        if (!anew) expect(saved.replace(added, words)).toBe(joined(front));
        else {
          expect(saved.split('</w:p>').filter(text => !xml.includes(text))).toHaveLength(1);
          expect(saved).toContain(end);
          const joinedLine = saved.split('</w:p>').find(text => text.includes(end))!;
          expect([...joinedLine.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(([, value]) => value).join('')).toBe(
            `${typed ? 'x' : ''}${[...front.matchAll(/<w:t>([^<]*)</g)].map(([, value]) => value).join('')}${second}`);
          if (front.includes('fldData')) expect(joinedLine).toContain('PEVuZE5vdGU+');
          if (front === SET) expect(saved).toContain('<w:rtl w:val="0"/><w:rFonts w:ascii="Lato" w:eastAsiaTheme="minorHAnsi"/>');
        }
      } finally { session.destroy(); }
    }
  }, 30_000);
}

const CLOSINGS = {
  'a bookmark': '<w:bookmarkStart w:id="4" w:name="c"/><w:r><w:t>Second</w:t></w:r><w:bookmarkEnd w:id="4"/>',
  'a field of its own': '<w:r><w:t>Second</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>',
};

for (const [name, closing] of Object.entries(CLOSINGS)) for (const front of [mark('end'), SET + mark('end')]) for (const one of [true, false]) {
  (one ? test : shared)(`the end of a table of contents ${front === mark('end') ? '' : 'behind words '}joined with a last line that holds ${name} leaves every other line, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`${ENTRY}<w:p w14:paraId="10000005">${front}</w:p>`));
    const xml = (await opened.file('word/document.xml')!.async('string')).replace('<w:r><w:t>Second</w:t></w:r>', closing);
    opened.file('word/document.xml', xml);
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').filter(text => !xml.includes(text));
      expect(line).toHaveLength(1);
      expect(line[0]).toContain(section(1300, 'rId7', 3));
      expect(line[0]!.split('w:fldCharType="end"')).toHaveLength(line[0]!.split('w:fldCharType="begin"').length + 1);
      expect(line[0]!.split('<w:bookmark')).toHaveLength(closing.split('<w:bookmark').length);
      if (front === mark('end')) expect(line[0]!.indexOf('w:fldCharType="end"')).toBeLessThan(line[0]!.indexOf('>Second<'));
    } finally { session.destroy(); }
  }, 30_000);
}

const PICTURE = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="31" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="31" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId9"/><a:srcRect l="10000" t="2000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

for (const [name, front, typed] of [
  ['words in an element the editor does not show', '<w14:conflictIns w:id="5" w:author="Ada"><w:r><w:t>Kept</w:t></w:r></w14:conflictIns>', false],
  ['a cropped picture, with a letter typed in front of it', PICTURE, true],
] as const) shared(`${name}, joined with an empty last line of a section, stays and leaves every other line`, async () => {
  const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
  const xml = (await opened.file('word/document.xml')!.async('string')).replace('<w:r><w:t>Second</w:t></w:r>', '');
  opened.file('word/document.xml', xml);
  const session = await createYrsSession();
  try {
    session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
    session.mergeParagraphs('body', '10000005');
    if (typed) session.insertText({ story: 'body', paraId: '10000002', offset: 0 }, 'x');
    const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
    const line = saved.split('</w:p>').filter(text => !xml.includes(text));
    expect(line).toHaveLength(1);
    expect(line[0]).toContain(section(1300, 'rId7', 3));
    expect(line[0]).toContain(typed ? '<a:srcRect l="10000" t="2000"/>' : front);
  } finally { session.destroy(); }
}, 30_000);

const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const HIDDEN = '<w14:conflictIns w:id="5" w:author="Ada"><w:r><w:t>Kept</w:t></w:r></w14:conflictIns>';
/** What stands in a line that goes, in front of a section's last line, and what comes before it. */
const GOING = {
  'an empty run': ['<w:r><w:rPr/></w:r>', ''],
  words: [SET, ''],
  'words and a field': [`${SET}${mark('begin')}<w:r><w:instrText> PAGE </w:instrText></w:r>${mark('separate')}${text('7')}${mark('end')}`, ''],
  'words and the end of a table of contents': [text('Three') + mark('end'), ENTRY],
  'the end of a table of contents': [mark('end'), ENTRY],
  'words in an element the editor does not show': [HIDDEN, ''],
} as const;
const size = (session: YrsSession, paraId: string) => session.paragraphSpans('body').find(span => span.paraId === paraId)!.length;
const GOES: Record<string, Edit> = {
  'joined with the line in front of it': s => { s.mergeParagraphs('body', '10000007'); },
  'deleted up to its end from the end of the line in front of it': s => {
    s.deleteRange({ story: 'body', start: at(size(s, '10000007'), '10000007'), end: at(size(s, '10000005'), '10000005') });
  },
  'deleted as a whole': s => {
    expect(s.applyEdits({ expectVersion: s.version(), steps: [{ op: 'deleteParagraphs', story: 'body', firstParaId: '10000005', lastParaId: '10000005' }] }).ok).toBe(true);
  },
};
const inner = (xml: string) => [...xml.matchAll(/<w:p(?: [^>]*)?>(?:(?!<w:p[ >])[\s\S])*?<\/w:p>/g)].map(([line]) => line);

// A program may not delete a line with a field as a whole.
for (const [name, [going, ahead]] of Object.entries(GOING)) for (const [act, go] of Object.entries(GOES)) if (name !== 'words and a field' || !act.endsWith('whole')) for (const typed of [false, true]) for (const one of [true, false]) {
  (one ? test : shared)(`a line with ${name} ${act} leaves the last line of the section behind it${typed ? ', but for a letter typed there' : ''}, ${one ? 'alone' : 'with others'}`, async () => {
    // What the editor does not show stays as long as nobody edits the line.
    const held = SET.replace('Front', 'Second') + (typed ? '' : HIDDEN.replace('Kept', 'Own'));
    const opened = await JSZip.loadAsync(await source(`${ahead}${line(7, 'Two')}<w:p w14:paraId="10000005">${going}</w:p>`));
    const xml = (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), held);
    opened.file('word/document.xml', xml);
    const closing = inner(xml).find(line => line.includes('10000002'))!;
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      go(session);
      if (typed) session.insertText(at(6), 'x');
      const saved = inner(await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string'));
      expect(saved).toHaveLength(inner(xml).length - 1);
      const last = saved.find(line => line.includes('10000002'))!;
      if (!going.includes('fldChar')) expect(last).toBe(typed ? closing.replace('Second<', 'Secondx<') : closing);
      // Every line is written anew where a field goes.
      expect(last).toContain(section(1300, 'rId7', 3));
      expect(last).not.toContain('fldChar');
      expect(last).toContain(typed ? '>Secondx<' : '>Second<');
      if (ahead && !act.endsWith('whole')) expect(saved.find(line => line.includes('10000007'))).toContain('"end"');
    } finally { session.destroy(); }
  }, 30_000);
}

const W14 = ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const R_NAME = ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
for (const [name, root, front, last] of [
  ['the last line names', W14, '', W14],
  ['the line in front names', W14, W14, ''],
  ['both lines name', W14, W14, W14],
  ['only the last line names, for the header of the section', R_NAME, '', R_NAME],
] as const) for (const typed of [false, true]) for (const one of [true, false]) {
  (one ? test : shared)(`lines joined at a section's end keep it where ${name} a namespace${typed ? ', with a letter typed' : ''}, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source());
    let xml = (await opened.file('word/document.xml')!.async('string')).replaceAll(/ w14:paraId="\w+"/g, '').replace('<w:smartTag w:uri="urn:x" w:element="place"/>', '');
    const header = /<w:headerReference[^>]*\/>/.exec(xml)![0];
    xml = xml.replace(root, '').replace(`<w:p>${text('First')}`, `<w:p${front}>${SET.replace('Front', 'First')}`).replace('<w:p><w:pPr><w:sectPr>', `<w:p${last}><w:pPr><w:sectPr>`);
    if (root === R_NAME) xml = xml.slice(0, xml.lastIndexOf(header.slice(0, 20))) + xml.slice(xml.lastIndexOf('<w:type w:val="nextPage"/>'));
    opened.file('word/document.xml', xml);
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      const [first] = session.paragraphs('body');
      session.mergeParagraphs('body', first!.paraId);
      if (typed) session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'x');
      const bytes = (await saveYrsDocx(session)).bytes;
      const [joined, ...others] = inner(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'));
      expect(joined!.replaceAll(/<[^>]*>/g, '')).toBe(`${typed ? 'x' : ''}FirstSecond`);
      for (const part of ['w:left="1300"', '<w:rtl w:val="0"/>', header]) expect(joined).toContain(part);
      if (root === R_NAME) expect(joined).toContain(R_NAME);
      expect(others).toHaveLength(2);
      const again = await createYrsSession();
      try {
        again.openDocx(bytes, true);
        expect(again.listSections()).toHaveLength(2);
      } finally { again.destroy(); }
    } finally { session.destroy(); }
  }, 30_000);
}

for (const kind of ['page', 'column']) for (const [name, front] of [['an empty line', ''], ['a line with words', SET], ['a line with a link', `<w:hyperlink w:anchor="b">${text('Link')}</w:hyperlink>${text('tail')}`]] as const)
for (const [place, closing] of [['behind', text('Second') + `<w:r><w:br w:type="${kind}"/></w:r>`], ['in front of', `<w:r><w:br w:type="${kind}"/></w:r>${text('Second')}`]] as const) for (const one of [true, false]) {
  (one ? test : shared)(`a section's last line with a ${kind} break ${place} its words keeps the section when ${name} is joined with it, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), closing));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      // A page break in front of the words goes with the join, as between any two lines.
      expect(saved.split(`w:type="${kind}"`)).toHaveLength(kind === 'page' && place === 'in front of' ? 1 : 2);
      if (front === SET && place === 'in front of') expect(saved).toContain('<w:rFonts w:ascii="Lato" w:eastAsiaTheme="minorHAnsi"/>');
      expect(saved).toContain(section(1300, 'rId7', 3));
      expect(saved.replaceAll(/<[^>]*>/g, '')).toBe(`First${front.replaceAll(/<[^>]*>/g, '')}SecondThirdFourth`);
    } finally { session.destroy(); }
  }, 30_000);
}

for (const ahead of ['', text('Ahead')]) for (const one of [true, false]) {
  (one ? test : shared)(`a line behind ${ahead ? 'a line that ends in' : 'a line of its own for'} a page break, joined with an empty last line of a section, is written as it was, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`${line(7, '').replace('></w:p>', `>${ahead}<w:r><w:br w:type="page"/></w:r></w:p>`)}<w:p w14:paraId="10000005">${SET}</w:p>`));
    const xml = (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), '');
    opened.file('word/document.xml', xml);
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const end = `<w:pPr>${section(1300, 'rId7', 3)}</w:pPr>`;
      expect(saved).toBe(xml.replace(`<w:p w14:paraId="10000005">${SET}</w:p><w:p w14:paraId="10000002">${end}</w:p>`, `<w:p w14:paraId="10000002">${end}${SET}</w:p>`));
    } finally { session.destroy(); }
  }, 30_000);
}

for (const act of ['typed in', 'joined with the one in front of it']) for (const one of [true, false]) {
  (one ? test : shared)(`a page break stays when the line that ends in it is ${act} and the line behind it is joined with a section's last line, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`${line(7, 'Ahead')}${line(8, 'Words').replace('</w:p>', '<w:r><w:br w:type="page"/></w:r></w:p>')}<w:p w14:paraId="10000005">${SET}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      if (act === 'typed in') session.insertText(at(2, '10000008'), 'x');
      else session.mergeParagraphs('body', '10000007');
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved.split('w:type="page"')).toHaveLength(2);
      expect(saved.slice(0, saved.indexOf('>Front<'))).toContain('w:type="page"');
      expect(saved).toContain(section(1300, 'rId7', 3));
    } finally { session.destroy(); }
  }, 30_000);
}

for (const kind of ['page', 'column']) for (const [name, front] of [['a line with words that ends in it', SET], ['a line of its own', '']] as const)
for (const closing of ['', 'Second']) for (const one of [true, false]) {
  (one ? test : shared)(`a ${kind} break deleted behind ${name} does not come back when that line is joined with ${closing ? 'the' : 'an empty'} last line of a section, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}<w:r><w:br w:type="${kind}"/></w:r></w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), closing && text(closing)));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      // A column break in a line of its own belongs to that line, every other one to the next.
      const holds = kind === 'column' && !front ? '10000005' : '10000002';
      session.deleteRange({ story: 'body', start: at(0, holds), end: at(1, holds) });
      session.mergeParagraphs('body', '10000005');
      const shown = () => session.storySegments('body').filter(segment => segment.kind === 'embed' && segment.embedKind === `${kind}Break`);
      expect(shown()).toEqual([]);
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved).not.toContain(`w:type="${kind}"`);
      expect(saved).toContain(section(1300, 'rId7', 3));
      expect(saved).toContain(UNKNOWN);
      expect(saved.replaceAll(/<[^>]*>/g, '')).toBe(`First${front && 'Front'}${closing}ThirdFourth`);
    } finally { session.destroy(); }
  }, 30_000);
}

/** What a line can hold that only its source tells. The first three stay as long as its words do. */
const ONLY_SOURCE = {
  'a text effect': [`<w:r><w:rPr><w14:glow w14:rad="63500"><w14:srgbClr w14:val="FF0000"/></w14:glow></w:rPr><w:t>Front</w:t></w:r>`, '<w14:glow '],
  'words the editor does not show': [`<w14:conflictIns w:id="5" w:author="Ada"><w:r><w:t>Hid</w:t></w:r></w14:conflictIns>${text('Front')}`, '>Hid<'],
  'custom XML': [`<w:customXml w:uri="urn:x" w:element="name">${text('Front')}</w:customXml>`, '<w:customXml '],
  'an XML comment': [`<!-- note -->${text('Front')}`, '<!-- note -->'],
  'an element of another namespace': [`<x:mark xmlns:x="urn:x"/>${text('Front')}`, '<x:mark '],
} as const;
const BREAK = (kind: string) => `<w:r><w:br w:type="${kind}"/></w:r>`;
for (const [name, [front, kept]] of Object.entries(ONLY_SOURCE))
for (const [end, closing, breaks] of [['words and a page break', text('Second') + BREAK('page'), ['page']], ['a page break alone', BREAK('page'), ['page']], ['words and a column break', text('Second') + BREAK('column'), ['column']], ['words and two breaks', text('Second') + BREAK('page') + BREAK('column'), ['page', 'column']]] as const)
for (const act of ['', 'a letter typed in front', 'a letter typed behind', 'the first break deleted'] as const) for (const one of [true, false]) {
  // The first three are asked where nothing but a break is joined with their words.
  if (!/^<(!--|x:)/.test(kept) && (closing !== BREAK('page') || act.startsWith('a letter'))) continue;
  (one ? test : shared)(`${name} stays in a line joined with a section's last line that ends in ${end}${act && `, ${act}`}, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), closing));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const words = `Front${closing.includes('Second') ? 'Second' : ''}`;
      if (act === 'a letter typed in front') session.insertText(at(0), 'x');
      if (act === 'a letter typed behind') session.insertText(at(words.length), 'x');
      if (act === 'the first break deleted') session.deleteRange({ story: 'body', start: at(0, '10000003'), end: at(1, '10000003') });
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!;
      expect(line).toContain(kept);
      expect(line.replaceAll(/<[^>]*>/g, '').replace('Hid', '')).toBe(act === 'a letter typed in front' ? `x${words}` : act === 'a letter typed behind' ? `${words}x` : words);
      const left = act === 'the first break deleted' ? breaks.slice(1) : breaks;
      expect([...saved.matchAll(/w:type="(page|column)"/g)].map(([, kind]) => kind!)).toEqual([...left]);
      expect([...line.slice(line.lastIndexOf('</w:t>')).matchAll(/w:type="(page|column)"/g)].map(([, kind]) => kind!)).toEqual([...left]);
    } finally { session.destroy(); }
  }, 30_000);
}

for (const [place, before, between, behind, text] of [['in front of both lines', '<!-- note -->', '', '', 'First¶FrontSecondThirdFourth'], ['between the two lines', '', '<!-- note -->', '', 'First¶FrontSecondThirdFourth'], ['behind the last line of the section', '', '', '<!-- note -->', 'FirstFrontSecond¶ThirdFourth']] as const) for (const one of [true, false]) {
  (one ? test : shared)(`an XML comment ${place} stays when they are joined, and every other line stays as it was, ${one ? 'alone' : 'with others'}`, async () => {
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await source(`${before}<w:p w14:paraId="10000005">${SET}</w:p>${between}`, behind), true);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved).toContain(UNKNOWN);
      expect(saved).toContain(section(1300, 'rId7', 3));
      expect(saved.replaceAll(/<!--[^>]*-->/g, '¶').replaceAll(/<[^>]*>/g, '')).toBe(text);
    } finally { session.destroy(); }
  }, 30_000);
}

const INSERTED = (inner: string) => `<w:ins w:id="71" w:author="Ada" w:date="2026-01-01T00:00:00Z">${inner}</w:ins>`;
const CODE = (code: string) => `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`;
/** Suggested fields and equations the way Word writes them: parts of them stand outside the insertion. */
const WRITTEN_BY_WORD = {
  'a page number': `${INSERTED(mark('begin') + CODE('PAGE'))}${mark('separate')}${text('1')}${INSERTED(mark('end'))}`,
  'a reference': `${INSERTED(mark('begin') + CODE('REF chap'))}${mark('separate')}${INSERTED(text('Chapter') + mark('end'))}`,
  'a link': `${INSERTED(mark('begin') + CODE('HYPERLINK "https://example.com/"') + mark('separate'))}${text('link')}${INSERTED(mark('end'))}`,
  'an equation': `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r>${INSERTED('<m:t>x</m:t>')}</m:r></m:oMath>`,
} as const;
for (const [name, suggested] of Object.entries(WRITTEN_BY_WORD)) for (const one of [true, false]) {
  (one ? test : shared)(`a line with ${name} suggested in Word is written as it was when it is joined with an empty last line of a section, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${text('See')}${suggested}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved).toContain(`${section(1300, 'rId7', 3)}</w:pPr>${text('See')}${suggested}</w:p>`);
      expect(saved).toContain(UNKNOWN);
    } finally { session.destroy(); }
  }, 30_000);
}

for (const [name, field] of [['a page number', CODE('PAGE')], ['a page number another program wrote', '<w:r><w:instrText> PAGE </w:instrText></w:r>'], ['a citation with its data', '<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>']] as const) for (const one of [true, false]) {
  (one ? test : shared)(`a line with ${name} is written as it was, with settings only Word reads, when it is joined with an empty last line of a section, ${one ? 'alone' : 'with others'}`, async () => {
    const begin = name.startsWith('a page number') ? mark('begin') : '<w:r><w:fldChar w:fldCharType="begin"><w:fldData xml:space="preserve">PEVuZE5vdGU+</w:fldData></w:fldChar></w:r>';
    const words = `${SET}${begin}${field}${mark('separate')}${text('7')}${mark('end')}`;
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${words}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved).toContain(`${section(1300, 'rId7', 3)}</w:pPr>${words}</w:p>`);
    } finally { session.destroy(); }
  }, 30_000);
}

/** Where the mark of the line `paraId` stands in the body. */
const markOf = (session: YrsSession, paraId: string): number => {
  let index = 0;
  for (const segment of session.storySegments('body')) {
    if (segment.kind === 'pilcrow' && segment.paraId === paraId) return index;
    index += segment.kind === 'text' ? segment.text.length : 1;
  }
  throw new Error(`No line ${paraId}`);
};
for (const [name, paraId, join] of [['an ordinary line', '10000003', false], ["a section's last line", '10000002', false], ["a section's last line that a line without a break was joined with", '10000002', true]] as const) {
  test(`the plan does not say which break is which where a program makes a page break open ${name}`, async () => {
    const session = await createYrsSession();
    try {
      session.openDocx(await source(`<w:p w14:paraId="10000006">${text('Ahead')}${BREAK('page')}</w:p><w:p w14:paraId="10000005">${SET}</w:p>`), true);
      if (join) session.mergeParagraphs('body', '10000005');
      const places = () => (session.paragraphSavePlan() as { breakPlaces?: unknown[] | null }).breakPlaces;
      expect(places()).toHaveLength(1);
      session.applyRawOps('body', [{ op: 'setEmbedAttr', index: markOf(session, paraId), key: 'pageBreakBeforeRun', value: true }]);
      expect(places()).toEqual([]);
    } finally { session.destroy(); }
  }, 30_000);
}

/** Breaks at the front of the line in front: what stands behind the words of the line before it, what opens it, what somebody does, and the breaks left. */
const IN_FRONT: Record<string, [before: string, opens: string, act: (session: YrsSession) => void, left: string[]]> = {
  'a page break that opens it': ['', BREAK('page'), () => {}, ['page']],
  'a column break that opens it': ['', BREAK('column'), () => {}, ['column']],
  'a column break that opened it and was deleted': ['', BREAK('column'), session => session.deleteRange({ story: 'body', start: at(0, '10000005'), end: at(1, '10000005') }), []],
  'a page break behind the line before, deleted': [BREAK('page'), '', session => session.deleteRange({ story: 'body', start: at(0, '10000005'), end: at(1, '10000005') }), []],
  'a page break put in front of it': ['', '', session => { session.insertPageBreak(at(0, '10000005')); }, ['page']],
  'a page break somebody suggests at its head': ['', INSERTED(BREAK('page')), () => {}, ['page']],
  'a page break that opens both lines': ['', BREAK('page'), () => {}, ['page']],
  'a page break put in front of the one that opens it': ['', BREAK('page'), session => { session.insertPageBreak(at(0, '10000005')); }, ['page', 'page']],
};
for (const [name, [before, opens, act, left]] of Object.entries(IN_FRONT)) for (const [what, words] of [['words', SET], ['a reference suggested in Word', text('See') + WRITTEN_BY_WORD['a reference']]] as const) for (const one of [true, false]) {
  // With a reference suggested beside it, the line is written from the document.
  if (name.includes('suggests') && words !== SET) continue;
  (one ? test : shared)(`${name} is ${left.length ? 'once in the file' : 'not in the file'}, and ${what} as they were, when that line is joined with an empty last line of a section, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000006">${text('Ahead')}${before}</w:p><w:p w14:paraId="10000005">${opens}${words}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), name.includes('both lines') ? BREAK('page') + text('Second') : ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      act(session);
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect([...saved.matchAll(/w:type="(page|column)"/g)].map(([, kind]) => kind!)).toEqual(left);
      expect(saved).toContain(section(1300, 'rId7', 3));
      const shown = (xml: string) => xml.replaceAll(/<w:instrText.*?<\/w:instrText>|<[^>]*>/g, '');
      if (name.includes('both lines')) expect(shown(saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!)).toBe(`${shown(words)}Second`);
      else expect(saved).toContain(`${words}</w:p>`);
      if (name.includes('suggests')) expect(saved).toContain(INSERTED(BREAK('page')));
      expect(saved).toContain(UNKNOWN);
      if (left.length && !name.includes('both lines')) expect(saved.indexOf('w:type="')).toBeLessThan(saved.indexOf(words));
    } finally { session.destroy(); }
  }, 30_000);
}

for (const first of [true, false]) for (const one of [true, false]) {
  (one ? test : shared)(`a line made bold with its end ${first ? 'and then' : 'after it was'} joined with an empty last line of a section is bold in the file, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${SET}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      const bold = () => {
        const lines = session.paragraphs('body').map(({ paraId }) => paraId);
        const line = lines.findIndex(paraId => paraId === '10000003') - (first ? 2 : 1);
        session.formatRange({ story: 'body', start: at(0, lines[line]!), end: at(0, lines[line + 1]!) }, { other: { bold: true } });
      };
      if (first) bold();
      session.mergeParagraphs('body', '10000005');
      if (!first) bold();
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!;
      expect(line.slice(line.indexOf('</w:pPr>'))).toMatch(/<w:b(?: w:val="(?:1|true)")?\/>/);
      expect(saved.split('</w:p>').filter(line => /<\/w:pPr>.*<w:b[ \/]|^(?!.*<w:pPr>).*<w:b[ \/]/.test(line))).toHaveLength(1);
    } finally { session.destroy(); }
  }, 30_000);
}

for (const one of [true, false]) {
  (one ? test : shared)(`a shape that got another width keeps it when its line is joined with an empty last line of a section, ${one ? 'alone' : 'with others'}`, async () => {
    const shape = '<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="41" name="Rectangle 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>';
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005"><w:r>${shape}</w:r></w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.setShape({ id: '41' }, { width: 1371600 });
      session.mergeParagraphs('body', '10000005');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!;
      expect(line).toContain('cx="1371600"');
      expect(line).not.toContain('cx="914400"');
    } finally { session.destroy(); }
  }, 30_000);
}

/** Suggestions that a document with others does not show. */
const SUGGESTED = {
  'an equation': ['<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>', '<m:t>x</m:t>'],
  'a citation': [`${mark('begin')}<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>${mark('separate')}${text('(1)')}${mark('end')}`, 'ADDIN EN.CITE'],
  'a link': [`<w:hyperlink w:anchor="c">${text('new')}</w:hyperlink>`, 'w:anchor="c"'],
} as const;
const ENDS = {
  'plain words': text('Second'),
  'a link': `${text('Second')}<w:hyperlink w:anchor="d">${text('there')}</w:hyperlink>`,
  'a field': `${text('Second')}<w:fldSimple w:instr=" PAGE ">${text('7')}</w:fldSimple>`,
  'a content control': `${text('Second')}<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${text('held')}</w:sdtContent></w:sdt>`,
  nothing: '',
} as const;
for (const [name, [suggested, kept]] of Object.entries(SUGGESTED)) for (const [end, closing] of Object.entries(ENDS)) for (const typed of [false, true])
for (const [entered, where] of [[undefined, ''], [0, ', after Enter in front of it'], [2, ', after Enter in it']] as const) for (const one of entered === undefined ? [false] : [true, false]) {
  (one ? test : shared)(`${name} somebody suggests stays when its line is joined with a section's last line that holds ${end}${typed ? ', with a letter typed in front' : ''}${where}, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005"><w:r><w:t xml:space="preserve">See </w:t></w:r>${INSERTED(suggested)}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), closing));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      if (entered !== undefined) session.splitParagraph(at(entered, '10000005'));
      const lines = session.paragraphs('body').map(({ paraId }) => paraId);
      session.mergeParagraphs('body', lines[lines.indexOf('10000002') - 1]!);
      if (typed) session.insertText(at(0), 'x');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!;
      expect(line.replaceAll(/<[^>]*>/g, '')).toStartWith(`${typed ? 'x' : ''}${'See '.slice(entered ?? 0)}`);
      expect(line).toContain(kept);
      expect(line).toMatch(/<w:ins [^>]*w:author="Ada"/);
      for (const part of closing.match(/w:anchor="d"|PAGE|<w:sdt>|>Second</g) ?? []) expect(line).toContain(part);
    } finally { session.destroy(); }
  }, 30_000);
}

for (const [name, [front, kept]] of Object.entries(ONLY_SOURCE)) for (const who of ['the same person', 'somebody else'])
  shared(`${name} stays when a program deletes its line, that is undone, and ${who} joins it with an empty last line of a section`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const file = await opened.generateAsync({ type: 'uint8array' });
    const [session, other] = [await createYrsSession(), await createYrsSession()];
    try {
      session.openDocx(file, true);
      other.openDocx(file, false);
      session.addUndoBoundary();
      GOES['deleted as a whole']!(session);
      expect(session.undo()).toBe(true);
      other.applyUpdate(session.encodeState());
      (who === 'somebody else' ? other : session).mergeParagraphs('body', '10000005');
      session.applyUpdate(other.encodeState());
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved).toContain(kept);
      expect(saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!.replaceAll(/<[^>]*>/g, '').replace('Hid', '')).toBe('Front');
    } finally { session.destroy(); other.destroy(); }
  }, 30_000);

/** A page number that Word brought up to date with changes tracked, by what stands around it. */
const PAGE_NUMBER = `${mark('begin')}<w:r><w:instrText xml:space="preserve"> PAGEREF _Toc1 </w:instrText></w:r>${mark('separate')}${INSERTED(text('12'))}<w:del w:id="72" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>22</w:delText></w:r></w:del>${mark('end')}`;
const PAGE_NUMBERS = { 'a link': `<w:hyperlink w:anchor="_Toc1">${text('Title')}${PAGE_NUMBER}</w:hyperlink>`, 'its line': `${text('Title')}${PAGE_NUMBER}` } as const;
for (const [where, front] of Object.entries(PAGE_NUMBERS)) for (const last of ['', text('Second')]) for (const act of ['', 'a letter typed', 'Enter before it first'] as const) for (const one of [true, false]) {
  (one ? test : shared)(`a page number in ${where} keeps its field and the changes in it when its line is joined with a section's last line, ${last ? 'which has words' : 'which is empty'}${act && `, with ${act}`}, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${text('See ').replace('<w:t>', '<w:t xml:space="preserve">')}${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), last));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      const second = act.startsWith('Enter') ? session.splitParagraph(at(2, '10000005')).secondParaId : '10000005';
      session.mergeParagraphs('body', second);
      if (act === 'a letter typed') session.insertText(at(0), 'x');
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!;
      expect(line.replaceAll(/<[^>]*>/g, '')).toBe(`${act === 'a letter typed' ? 'xSee ' : act ? 'e ' : 'See '}Title PAGEREF _Toc1 1222${last && 'Second'}`);
      expect(line).toMatch(/"separate"\/>.*<w:ins [^>]*>.*>12<.*<\/w:ins>.*<w:del [^>]*>.*>22<.*<\/w:del>.*"end"\/>/);
    } finally { session.destroy(); }
  }, 30_000);
}

for (const one of [true, false]) {
  const saved = async (front: string, last: string, act: Edit) => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), last));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      act(session);
      return (await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string')).split('</w:p>');
    } finally { session.destroy(); }
  };
  for (const [where, link, cut] of [['in front of', PAGE_NUMBER + text('Title'), 2], ['behind', text('Title') + PAGE_NUMBER, 2]] as const)
    (one ? test : shared)(`a page number ${where} the words of a link is once in the file when Enter parts the link and the rest is joined with a section's last line, ${one ? 'alone' : 'with others'}`, async () => {
      const lines = await saved(`<w:hyperlink w:anchor="_Toc1">${link}</w:hyperlink>`, '', session => {
        session.mergeParagraphs('body', session.splitParagraph(at(cut, '10000005')).secondParaId);
      });
      expect(lines.join('').match(/PAGEREF/g)).toHaveLength(1);
      expect(lines.join('').match(/>12</g)).toHaveLength(1);
      expect(lines.join('').match(/>22</g)).toHaveLength(1);
    }, 30_000);
}

/** Lines whose words the save of another line cannot take as they are. */
const IN_FRONT_OF_IT = {
  'an ordinary line break': `<w:r><w:t>Fr</w:t><w:br/><w:t>ont</w:t></w:r>`,
  'a link and words': `<w:hyperlink w:anchor="b">${text('Fr')}</w:hyperlink>${text('ont')}`,
} as const;
for (const [name, [suggested, kept]] of Object.entries(SUGGESTED)) for (const [holds, front] of Object.entries(IN_FRONT_OF_IT)) for (const last of ['', text('Second')])
for (const [who, accepts, saves] of [['one person alone', 0, 0], ['one of two, who saves', 0, 0], ['one of two, and the other saves', 0, 1], ['the other, who saves', 1, 1], ['the other, and the first saves', 1, 0]] as const) {
  (who === 'one person alone' ? test : shared)(`${name} somebody suggests in a section's last line, ${last ? 'behind words' : 'alone in it'}, stays when the end of the line in front, with ${holds}, goes with a suggestion accepted by ${who}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), last + INSERTED(suggested)));
    const file = await opened.generateAsync({ type: 'uint8array' });
    const session = who === 'one person alone' ? await alone() : await createYrsSession();
    const other = await createYrsSession();
    try {
      session.openDocx(file, true);
      other.openDocx(file, false);
      const { revisionId } = session.mergeParagraphs('body', '10000005', author);
      other.applyUpdate(session.encodeState());
      const sessions = [session, other];
      sessions[accepts]!.acceptChange({ revisionId: revisionId! });
      sessions[1 - accepts]!.applyUpdate(sessions[accepts]!.encodeState());
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(sessions[saves]!)).bytes)).file('word/document.xml')!.async('string');
      const line = saved.split('</w:p>').find(line => line.includes(section(1300, 'rId7', 3)))!;
      expect(line).toContain(kept);
      expect(line).toMatch(/<w:ins [^>]*w:author="Ada"/);
      expect(line.replaceAll(/<[^>]*>/g, '')).toStartWith(`Front${last && 'Second'}`);
    } finally { session.destroy(); other.destroy(); }
  }, 30_000);
}

for (const [what, tag] of [['a line break', '<w:br/>'], ['a picture', '<w:drawing>']] as const) for (const beside of ['', 'beside text only some may edit'] as const) for (const one of [true, false])
  (one ? test : shared)(`every other line stays as it was when ${what} goes into a line joined with a section's last line that has a comment${beside && `, ${beside}`}, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`${beside && open(line(6, 'Passage'))}<w:p w14:paraId="10000005">${text('Front')}</w:p>`));
    const xml = await opened.file('word/document.xml')!.async('string');
    opened.file('word/document.xml', xml.replace(text('Second'), `${note('RangeStart')}${text('Second')}${noted}`));
    opened.file('word/comments.xml', `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="1" w:author="Ada">${line(7, 'Why?')}</w:comment></w:comments>`);
    for (const [part, end, held] of [['[Content_Types].xml', '</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'], ['word/_rels/document.xml.rels', '</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>']] as const)
      opened.file(part, (await opened.file(part)!.async('string')).replace(end, held + end));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.mergeParagraphs('body', '10000005');
      const at = { story: 'body', paraId: session.paragraphs('body').find(line => line.text.startsWith('Front'))!.paraId, offset: 2 };
      if (what === 'a picture') session.insertImage(at, { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', width: 10, height: 10 });
      else session.insertLineBreak(at);
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      for (const kept of [tag, note('RangeStart'), note('RangeEnd'), note('Reference'), ...(beside ? ['<w:permStart ', '<w:permEnd '] : [section(1300, 'rId7', 3), UNKNOWN])])
        expect([kept, saved.split(kept).length]).toEqual([kept, 2]);
    } finally { session.destroy(); }
  }, 30_000);

const placed = (session: YrsSession, line: number, offset: number) => ({ story: 'body', paraId: session.paragraphs('body')[line]!.paraId, offset });
const joinFront = (session: YrsSession) => session.mergeParagraphs('body', '10000005');
const deleteFront = (session: YrsSession) => session.deleteRange({ story: 'body', start: placed(session, 1, 0), end: placed(session, 2, 0) });
const TAGGED = '<w:smartTag w:uri="urn:y" w:element="title">';
const TITLE = `${TAGGED}${text('Title')}</w:smartTag>`;
/** What happens in front before Enter is pressed behind the last line, and how often something is in the file then. */
const GONE_IN_FRONT: Record<string, [front: string, last: string, act: (session: YrsSession) => void, held: string, often: 0 | 1]> = {
  'an empty line in front went with Backspace': ['', text('Second') + INSERTED(SUGGESTED['an equation'][0]), joinFront, SUGGESTED['an equation'][1], 1],
  'the line in front was deleted': [TITLE, text('Second'), deleteFront, TAGGED, 0],
  'the line in front was joined and its words deleted': [TITLE, text('Second'), session => {
    joinFront(session);
    session.deleteRange({ story: 'body', start: placed(session, 1, 0), end: placed(session, 1, 5) });
  }, TAGGED, 0],
};
const withLast = async (front: string, last: string) => {
  const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
  opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), last));
  return opened.generateAsync({ type: 'uint8array' });
};
const bodyOf = async (session: YrsSession) => (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
for (const [name, [front, last, act, held, often]] of Object.entries(GONE_IN_FRONT))
  test(`no line takes what another held when ${name}, and Enter goes behind the section's last line`, async () => {
    const session = await alone();
    try {
      session.openDocx(await withLast(front, last), true);
      act(session);
      session.splitParagraph(placed(session, 1, 6));
      const saved = await bodyOf(session);
      expect(saved.split(held)).toHaveLength(often + 1);
      expect(saved).toContain(UNKNOWN);
    } finally { session.destroy(); }
  }, 30_000);

for (const [name, before, held] of [
  ['a smart tag', `<w:p w14:paraId="10000005">${TITLE}</w:p>`, TAGGED],
  ['the end of a table of contents', `${ENTRY}<w:p w14:paraId="10000005">${text('Three')}${mark('end')}</w:p>`, 'fldChar'],
] as const) for (const offset of [0, 3, 6]) for (const one of [true, false])
  (one ? test : shared)(`no part of a section's last line takes ${name} of a line that was joined with it, parted by an undo and joined with the one before, with Enter ${offset ? offset === 3 ? 'in it' : 'behind it' : 'at its head'}, ${one ? 'alone' : 'with others'}`, async () => {
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await source(before), true);
      session.addUndoBoundary();
      joinFront(session);
      expect(session.undo()).toBe(true);
      const ahead = session.paragraphs('body').findIndex(({ paraId }) => paraId === '10000005') - 1;
      session.mergeParagraphs('body', session.paragraphs('body')[ahead]!.paraId);
      session.splitParagraph(placed(session, ahead + 1, offset));
      const saved = (await bodyOf(session)).split('</w:p>');
      const last = saved.findIndex(line => line.includes(offset === 3 ? '>Sec<' : '>Second<'));
      expect(saved.slice(offset ? last : last - 1, last + 2).join('')).not.toContain(held);
      expect(saved.join('').split('"begin"')).toHaveLength(saved.join('').split('"end"').length);
    } finally { session.destroy(); }
  }, 30_000);

for (const one of [true, false])
  (one ? test : shared)(`three lines joined at a section's end and parted again stand in the file once each, ${one ? 'alone' : 'with others'}`, async () => {
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await source(`<w:p w14:paraId="10000005">${text('One')}${INSERTED(SUGGESTED['an equation'][0])}</w:p>${line(6, 'Two')}`), true);
      session.mergeParagraphs('body', '10000006');
      session.mergeParagraphs('body', '10000005');
      session.splitParagraph(placed(session, 1, session.paragraphs('body')[1]!.text.indexOf('Two')));
      session.splitParagraph(placed(session, 2, 3));
      const keys = session.paragraphs('body').map(({ paraId }) => paraId);
      expect(new Set(keys).size).toBe(keys.length);
      const saved = await bodyOf(session);
      const written = saved.replaceAll(/<m:oMath[\s\S]*?<\/m:oMath>/g, '').split('</w:p>').slice(0, -1).map(line => line.replaceAll(/<[^>]*>/g, ''));
      expect(written).toEqual(['First', 'One', 'Two', 'Second', 'Third', 'Fourth']);
      for (const kept of [SUGGESTED['an equation'][1], UNKNOWN]) expect(saved.split(kept)).toHaveLength(2);
      // With others the second Enter leaves the end of the section on both of its parts.
      expect(saved.split(section(1300, 'rId7', 3))).toHaveLength(one ? 2 : 3);
    } finally { session.destroy(); }
  }, 30_000);

const CONTROL = `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${text('held')}</w:sdtContent></w:sdt>`;
for (const [name, held] of [['a content control', CONTROL], ['an equation', SUGGESTED['an equation'][0]]] as const) for (const [end, last] of [['a link', `${text('Second')}<w:hyperlink w:anchor="d">${text('there')}</w:hyperlink>`], ['nothing', '']] as const) for (const one of [true, false])
  (one ? test : shared)(`every other line stays as it was when a line with ${name} goes that stands in front of a section's last line with ${end}, ${one ? 'alone' : 'with others'}`, async () => {
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await withLast(text('See ') + held, last), true);
      deleteFront(session);
      const saved = await bodyOf(session);
      expect(saved).not.toContain('See ');
      for (const kept of [UNKNOWN, section(1300, 'rId7', 3)]) expect(saved.split(kept)).toHaveLength(2);
    } finally { session.destroy(); }
  }, 30_000);

for (const [what, first] of [['the join comes first', 'join'], ['their Enter comes first', 'enter']] as const)
  shared(`no line stands twice when somebody parts the line in front while it is joined with a section's last line and parted again, ${what}`, async () => {
    const file = await source(`<w:p w14:paraId="10000005">${text('See ')}${INSERTED(SUGGESTED['an equation'][0])}${text('Title')}</w:p>`);
    const [session, other] = [await createYrsSession(), await createYrsSession()];
    try {
      session.openDocx(file, true);
      const parts = other.openDocx(file, false), state = session.encodeState();
      other.bootstrapPeerWithProvenance(state, session.encodePeerMetadata(), file, parts, session.encodeEditProvenanceForTransfer(state));
      const both = () => { other.applyUpdate(session.encodeState()); session.applyUpdate(other.encodeState()); };
      const theirs = () => other.splitParagraph(placed(other, 1, 2));
      const ours = () => {
        const met = session.paragraphSpans('body')[1]!.length;
        session.mergeParagraphs('body', session.paragraphs('body')[1]!.paraId);
        return () => session.splitParagraph(placed(session, 1, met));
      };
      if (first === 'join') { const again = ours(); theirs(); again(); } else { theirs(); ours()(); }
      both();
      both();
      const shown = session.paragraphs('body');
      expect(other.paragraphs('body')).toEqual(shown);
      expect(new Set(shown.map(line => line.paraId)).size).toBe(shown.length);
      for (const one of [session, other]) {
        const saved = await (await JSZip.loadAsync((await saveYrsDocx(one)).bytes)).file('word/document.xml')!.async('string');
        const written = saved.replaceAll(/<m:oMath[\s\S]*?<\/m:oMath>/g, '').split('</w:p>').slice(0, -1).map(line => line.replaceAll(/<[^>]*>/g, ''));
        expect(written).toEqual(shown.map(line => line.text.replaceAll('\uFFFC', '')));
        expect(saved.match(/w14:paraId="\w+"/g)).toHaveLength(new Set(saved.match(/w14:paraId="\w+"/g)).size);
        expect(saved.split(SUGGESTED['an equation'][1])).toHaveLength(2);
      }
    } finally { session.destroy(); other.destroy(); }
  }, 30_000);

/** What goes from the file unless the line that holds it is written from its own source. */
const HELD_IN_FRONT: Record<string, [line: string, kept: string]> = {
  ...Object.fromEntries(Object.entries(SUGGESTED).map(([name, [suggested, kept]]) => [`${name} somebody suggests`, [text('See') + INSERTED(suggested), kept]])),
  'words of a change nobody decided on': [`${text('See')}<w14:conflictIns w:id="5" w:author="Ada"><w:r><w:t>Hid</w:t></w:r></w14:conflictIns>`, '>Hid<'],
  'a link': [`<w:hyperlink w:anchor="c">${text('See')}</w:hyperlink>`, `<w:hyperlink w:anchor="c">${text('See')}`],
  'a position tab': [`${text('See')}<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>`, '<w:ptab '],
  'a text effect': ONLY_SOURCE['a text effect'] as unknown as [string, string],
  'custom XML': ONLY_SOURCE['custom XML'] as unknown as [string, string],
};
for (const [name, [front, kept]] of Object.entries(HELD_IN_FRONT)) for (const [where, place] of [['at its head', 0], ['where the two met', 1], ['at its end', 2]] as const)
for (const after of ['', 'saved by somebody else', 'joined again', 'undone', 'undone, the join too'] as const) for (const last of ['', 'Second']) for (const one of [true, false]) {
  if (one && after.startsWith('saved')) continue;
  // Words of both lines in one are written by the document, whichever line held what.
  if (last && (place !== 1 || after === 'joined again' || after === 'undone')) continue;
  (one ? test : shared)(`${name} stays, and one section end, when a line joined with ${last ? 'a section\'s last line' : 'an empty last line of a section'} is parted with Enter ${where}${after && `, ${after}`}, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${front}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), last && text(last)));
    const file = await opened.generateAsync({ type: 'uint8array' });
    const [session, other] = [one ? await alone() : await createYrsSession(), await createYrsSession()];
    try {
      session.openDocx(file, true);
      other.openDocx(file, false);
      const width = () => session.paragraphSpans('body')[1]!.length, met = width();
      session.addUndoBoundary();
      session.mergeParagraphs('body', '10000005');
      session.addUndoBoundary();
      const { firstParaId } = session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[1]!.paraId, offset: [0, met, width()][place]! });
      if (after === 'joined again') session.mergeParagraphs('body', firstParaId);
      if (after.startsWith('undone')) expect(session.undo()).toBe(true);
      if (after.endsWith('too')) expect(session.undo()).toBe(true);
      other.applyUpdate(session.encodeState());
      const keys = session.paragraphs('body').map(({ paraId }) => paraId);
      expect(new Set(keys).size).toBe(keys.length);
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(after.startsWith('saved') ? other : session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved.split(kept)).toHaveLength(2);
      expect(saved.split(section(1300, 'rId7', 3))).toHaveLength(2);
      expect(keys).toHaveLength(after === 'joined again' || after === 'undone' ? 4 : 5);
    } finally { session.destroy(); other.destroy(); }
  }, 30_000);
}

shared("the end of a table of contents goes to the entry before it when its line's suggested deletion is accepted, whatever else changed in the last line of the section", async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(await source(`${ENTRY}${line(7, 'Two')}<w:p w14:paraId="10000005">${text('Three')}${mark('end')}</w:p>`), true);
    const gone = session.deleteRange({ story: 'body', start: at(0, '10000005'), end: at(0) }, author);
    session.setParagraphAttrs({ story: 'body', start: at(0), end: at(0) }, { alignment: 'center' });
    session.acceptChange({ revisionId: gone.revisionId! });
    expect(session.listRevisions()).toEqual([]);
    const saved = (await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string')).split('</w:p>');
    expect(saved.find(line => line.includes('>Two<'))).toContain('"end"');
    expect(saved.find(line => line.includes('>Second<'))).not.toContain('fldChar');
  } finally { session.destroy(); }
}, 30_000);

for (const [act, go] of [
  ['Backspace', (session: YrsSession) => void session.mergeParagraphs('body', '10000005')],
  ['a selection up to the last line', (session: YrsSession) => void session.deleteRange({ story: 'body', start: at(0, '10000005'), end: at(0) })],
] as Array<[string, Edit]>) for (const one of [true, false]) {
  (one ? test : shared)(`what the editor does not show in a line stays when a program deletes that line, the deletion is undone, and ${act} joins it with a section's last line, ${one ? 'alone' : 'with others'}`, async () => {
    const opened = await JSZip.loadAsync(await source(`<w:p w14:paraId="10000005">${HIDDEN}</w:p>`));
    opened.file('word/document.xml', (await opened.file('word/document.xml')!.async('string')).replace(text('Second'), ''));
    const session = one ? await alone() : await createYrsSession();
    try {
      session.openDocx(await opened.generateAsync({ type: 'uint8array' }), true);
      session.addUndoBoundary();
      GOES['deleted as a whole']!(session);
      expect(session.undo()).toBe(true);
      go(session);
      const saved = await (await JSZip.loadAsync((await saveYrsDocx(session)).bytes)).file('word/document.xml')!.async('string');
      expect(saved).toContain('>Kept<');
      expect(saved).toContain(section(1300, 'rId7', 3));
    } finally { session.destroy(); }
  }, 30_000);
}
