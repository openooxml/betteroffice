import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { createYrsSession, saveYrsDocx, type YrsLoc } from './index';
import { createResidentEngineSession } from './residentEngineSession';

const run = (content: string) => `<w:r>${content}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
const field = (code: string, result: string) =>
  `${mark('begin')}${run(`<w:instrText xml:space="preserve"> ${code} </w:instrText>`)}${mark('separate')}${result}${mark('end')}`;
const stamp = (id: number) => `w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
const inserted = (id: number, value: string) => `<w:ins ${stamp(id)}>${text(value)}</w:ins>`;
const deleted = (id: number, value: string) => `<w:del ${stamp(id)}>${text(value).replaceAll('w:t', 'w:delText')}</w:del>`;
const TAB = run('<w:tab/>');
const PAGE = field('PAGEREF _Toc1 \\h', inserted(7, '12') + deleted(8, '22'));

const LINES = {
  'a reference': `${text('See page ')}${PAGE}${text(' now')}`,
  'an entry of a table of contents': `${text('Title')}${TAB}${PAGE}`,
  'an entry with a field around it': field('HYPERLINK \\l "_Toc1"', `${text('Title')}${TAB}${PAGE}`),
  'an entry with a link around it': `<w:hyperlink w:anchor="_Toc1" w:history="1">${text('Title')}${TAB}${PAGE}</w:hyperlink>`,
  'a link outside a table of contents': `${text('See ')}<w:hyperlink w:anchor="_Toc1">${text('page ')}${PAGE}</w:hyperlink>${text(' now')}`,
  'words of a field around a link': `${text('See ')}${field('HYPERLINK \\l "_Toc1"', `${text('the old')}${inserted(7, ' new')}${text(' part')}`)}${text(' now')}`,
};
/** Word keeps a table of contents in a content control, its field begun in the first line and ended in the last. */
const contents = (line: string) =>
  `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr><w:sdtContent><w:p>${mark('begin')}${run('<w:instrText xml:space="preserve"> TOC \\h </w:instrText>')}${mark('separate')}${text('First')}</w:p><w:p>${line}</w:p><w:p>${text('Last')}${mark('end')}</w:p></w:sdtContent></w:sdt><w:p>${text('End')}</w:p>`;
const DOCUMENTS = Object.entries(LINES).map(([name, line]) =>
  [name, name.startsWith('an entry') ? contents(line) : `<w:p>${text('First')}</w:p><w:p>${line}</w:p><w:p>${text('Last')}</w:p>`] as const);
const sessions: { destroy(): void }[] = [];

/** A document whose lines have the IDs Word gives them. */
function documentOf(body: string): Uint8Array {
  const parts = unzipContainer(makeDocx(body));
  let id = 0x1a000000;
  const xml = new TextDecoder().decode(parts['word/document.xml'])
    .replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ')
    .replaceAll('<w:p>', () => `<w:p w14:paraId="${(id += 1).toString(16).toUpperCase()}">`);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({ ...parts, 'word/document.xml': toBytes(xml) }))));
}

beforeAll(async () => {
  const read = (path: string) => new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated', path)));
  await preloadEditWasm(read('edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(read('opc/ooxml_opc_bg.wasm'));
});
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });

const WAYS = {
  'one person in the editor': async (bytes: Uint8Array) => {
    const session = await createResidentEngineSession();
    sessions.push(session);
    const host = session.openSourceDocx(bytes.slice(), { fieldsInChanges: true } as Parameters<typeof session.openSourceDocx>[1]);
    return { session, saved: async () => new Uint8Array(await session.save(bytes.slice(), host, undefined, [], { full: false })) };
  },
  'a program': async (bytes: Uint8Array) => {
    const session = await createYrsSession({ clientId: 71 });
    sessions.push(session);
    session.openDocx(bytes.slice(), true);
    return { session, saved: async () => new Uint8Array((await saveYrsDocx(session)).bytes) };
  },
};

/** What a line says with its fields and changes: {code|result}, [+inserted], [-deleted], <link>. */
function says(bytes: Uint8Array, index: number): string {
  const body = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  const line = [...body.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)][index]![0];
  const signs: Record<string, string> = { begin: '{', separate: '|', end: '}', 'w:ins': '[+', 'w:del': '[-', '/w:ins': ']', '/w:del': ']', 'w:hyperlink': '<', '/w:hyperlink': '>', 'w:tab/': '\t' };
  const parts = line.replace(/<w:(pPr|rPr)>[\s\S]*?<\/w:\1>/g, '').matchAll(/fldCharType="(\w+)"|<(\/?w:(?:ins|del|hyperlink)\b|w:tab\/)|>([^<]+)</g);
  return [...parts].map(([, kind, name, value]) => value?.replaceAll('&quot;', '"') ?? signs[kind ?? name!]).join('');
}

for (const [way, open] of Object.entries(WAYS)) for (const [name, body] of DOCUMENTS) {
  test(`${name}: a change in its field stays there when somebody types in the line (${way})`, async () => {
    const source = documentOf(body);
    for (const end of [false, true]) {
      const { session, saved } = await open(source);
      const story = body.startsWith('<w:sdt>') ? 'body:sdt0' : 'body';
      const { paraId } = session.paragraphs(story)[1]!;
      const at = (offset: number): YrsLoc => ({ story, paraId, offset });
      if (end) session.splitParagraph(at(0));
      session.insertText(at(0), 'X');
      const file = await saved();
      const edited = [0, 1, 2].map((index) => says(file, index)).join('\n');
      expect(edited.replace('X', '').replace('\n\n', '\n')).toContain(says(source, 1));
      expect(edited).toContain('X');

      // Nobody is shown a change in a field of a link.
      if (body.includes('<w:hyperlink')) continue;
      const again = await open(file);
      const ids = [...new TextDecoder().decode(unzipContainer(file)['word/document.xml']).matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map(([, id]) => id!);
      expect(ids.length).toBeGreaterThan(0);
      for (const revisionId of ids) again.session.acceptChange({ revisionId });
      const decided = await again.saved();
      const left = [0, 1, 2].map((index) => says(decided, index));
      expect(left.map((line) => line.length > 0)).toEqual([0, 1, 2].map((index) => says(file, index).length > 0));
      expect(left.join('\n')).not.toMatch(/\[[+-]/);
    }
  });
}

test('a change somebody accepted or typed in does not come back into its field', async () => {
  const source = documentOf(`<w:p>${LINES['a reference']}</w:p>`);
  for (const open of Object.values(WAYS)) {
    const accepted = await open(source);
    const { paraId } = accepted.session.paragraphs('body')[0]!;
    accepted.session.acceptChange({ revisionId: '7' });
    accepted.session.insertText({ story: 'body', paraId, offset: 0 }, 'X');
    expect(says(await accepted.saved(), 0)).toBe('XSee page 12[-22]{ PAGEREF _Toc1 \\h |} now');
    const typed = await open(source);
    const line = typed.session.paragraphs('body')[0]!.paraId;
    typed.session.insertText({ story: 'body', paraId: line, offset: 10 }, 'X');
    expect(says(await typed.saved(), 0)).toBe('See page [+1]X[+2][-22]{ PAGEREF _Toc1 \\h |} now');
  }
});

test('what somebody types beside a change of a field stays on its side of it', async () => {
  const source = documentOf(`<w:p>${LINES['a reference']}</w:p>`);
  const ben = { name: 'Ben', date: '2026-01-02T00:00:00Z' };
  for (const open of Object.values(WAYS)) {
    const typed = async (offset: number, author?: typeof ben) => {
      const { session, saved } = await open(source);
      const { paraId } = session.paragraphs('body')[0]!;
      session.insertText({ story: 'body', paraId, offset }, '.', author);
      return says(await saved(), 0).replace(' PAGEREF _Toc1 \\h ', 'P');
    };
    expect(await typed(9)).toBe('See page .{P|[+12][-22]} now');
    expect(await typed(11)).toBe('See page [+12].[-22]{P|} now');
    expect(await typed(13)).toBe('See page [+12][-22].{P|} now');
    expect(await typed(13, ben)).toBe('See page [+12][-22][+.]{P|} now');
    expect(await typed(14)).toBe('See page {P|[+12][-22]}. now');
  }
});

test('a change stays in its field when a table loses a row in the same save', async () => {
  const cell = (value: string) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p>${text(value)}</w:p></w:tc></w:tr>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${['One', 'Two', 'Three'].map(cell).join('')}</w:tbl>`;
  const source = documentOf(`${contents(LINES['an entry of a table of contents'])}${table}<w:p>${text('Behind')}</w:p>`);
  for (const open of Object.values(WAYS)) {
    const { session, saved } = await open(source);
    const { paraId } = session.paragraphs('body:sdt0')[1]!;
    session.insertText({ story: 'body:sdt0', paraId, offset: 0 }, 'X');
    const row = { story: 'body', tableIndex: 0, row: 1, column: 0 };
    session.deleteRow({ anchor: row, head: row });
    const file = await saved();
    expect(says(file, 1)).toBe(`X${says(source, 1)}`);
    expect(new TextDecoder().decode(unzipContainer(file)['word/document.xml'])).not.toContain('Two');
  }
});

test('a change stays in its field beside a table of contents that was put in as a change', async () => {
  const change = (id: number, held: string) => `<w:ins ${stamp(id)}>${held}</w:ins>`;
  const begin = `${change(20, mark('begin') + run('<w:instrText xml:space="preserve"> TOC \\h </w:instrText>'))}${mark('separate')}`;
  const list = (number: string) => `<w:p>${begin}${change(21, text('One') + TAB)}${field('PAGEREF _Toc2 \\h', number)}</w:p><w:p>${change(22, text('Two'))}${change(23, mark('end'))}</w:p><w:p>${text('Last')}</w:p>`;
  const source = documentOf(`<w:p>${LINES['a reference']}</w:p>${list(text('3'))}`);
  const updated = documentOf(`<w:p>${text('First')}</w:p>${list(inserted(27, '3') + deleted(28, '4'))}`);
  for (const open of Object.values(WAYS)) {
    const joined = await open(source);
    const [first, next] = joined.session.paragraphs('body');
    // The field counts as one letter beside the text.
    joined.session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: first!.text.length + 1 }, end: { paraId: next!.paraId, offset: 0 } });
    const file = await joined.saved();
    expect([0, 1].map((index) => says(file, index))).toEqual([says(source, 0) + says(source, 1), says(source, 2)]);
    for (const [bytes, kept] of [[source, says(source, 1)], [updated, '{ PAGEREF _Toc2 \\h |[+3][-4]}']] as const) {
      const typed = await open(bytes);
      typed.session.insertText({ story: 'body', paraId: typed.session.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
      const entry = says(await typed.saved(), 1);
      expect(entry).toStartWith('X');
      expect(entry).toContain(kept);
    }
  }
});

test('a locked line joined to one with such a link stays locked', async () => {
  const link = `<w:hyperlink w:anchor="_Toc1">${text('page ')}${PAGE}</w:hyperlink>`;
  const source = documentOf(`<w:permStart w:id="1" w:edGrp="everyone"/><w:p>${text('See ')}${link}</w:p><w:permEnd w:id="1"/><w:p>${text('Locked')}</w:p><w:p>${text('Last')}</w:p>`);
  const { session, saved } = await WAYS['a program'](source);
  session.mergeParagraphs('body', session.paragraphs('body')[0]!.paraId);
  const body = new TextDecoder().decode(unzipContainer(await saved())['word/document.xml']);
  expect(body.match(/<w:perm(?:Start|End)|Locked|Last/g)).toEqual(['<w:permStart', '<w:permEnd', 'Locked', 'Last']);
});

test('a change whose look needs a name that only its line declares stays out', async () => {
  const look = (line: string) => line.replace('<w:ins ', '<w:ins x:made="1" ');
  const source = documentOf(contents(`<w:hyperlink xmlns:x="urn:made" w:anchor="_Toc1" w:history="1">${text('Title')}${TAB}${look(PAGE)}</w:hyperlink>`));
  for (const open of Object.values(WAYS)) {
    const { session, saved } = await open(source);
    const { paraId } = session.paragraphs('body:sdt0')[1]!;
    session.insertText({ story: 'body:sdt0', paraId, offset: 0 }, 'X');
    const file = await saved();
    expect(says(file, 1).replace('<', '')).toStartWith('XTitle\t{');
    expect(new TextDecoder().decode(unzipContainer(file)['word/document.xml'])).not.toContain('x:made');
  }
});
