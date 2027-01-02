import { afterEach, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { assertBookmarkInvariant } from '../docx/__testSupport__/bookmarkInvariant';
import {
  TIMEOUT, closeCommandEngines, command, context, execute, openCommandEngine, type OpenedCommandArm,
} from './residentCommandTestSupport';
import { preflightDocxCommand } from './residentCommandActions';
import type { DocxCommandHooksEnvironment, DocxCommandPayloads } from './residentCommandProtocol';
import { decodeDocxHostJson } from './yrsSessionFacade';

const run = (text: string, properties = '') => `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (content: string, properties = '') => `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;
const tab = '<w:r><w:tab/></w:r>';
const rich = [
  '<w:bookmarkStart w:id="7" w:name="before"/><w:bookmarkEnd w:id="7"/>',
  paragraph(`<w:hyperlink r:id="rLink">${run('Link')}</w:hyperlink>${tab}<w:fldSimple w:instr=" DATE ">${run('today')}</w:fldSimple>`),
  paragraph(`<w:commentRangeStart w:id="0"/>${run('Noted')}${tab}${run('twice', '<w:b/>')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`),
  paragraph(`${run('Foot')}<w:r><w:footnoteReference w:id="1"/></w:r>`, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
].join('');

function source(body: string): Uint8Array {
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const kinds = { document: 'document.main', styles: 'styles', numbering: 'numbering', comments: 'comments', footnotes: 'footnotes' };
  const parts = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      Object.entries(kinds).map(([name, type]) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/>`).join('') + '</Types>',
    '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDoc" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      ['styles', 'numbering', 'comments', 'footnotes'].map((name) => `<Relationship Id="r-${name}" Type="${office}/${name}" Target="${name}.xml"/>`).join('') +
      `<Relationship Id="rLink" Type="${office}/hyperlink" Target="https://example.com/link" TargetMode="External"/></Relationships>`,
    'word/styles.xml': `<w:styles ${ns}><w:style w:type="paragraph" w:styleId="Numbered"><w:name w:val="Numbered"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>`,
    'word/numbering.xml': `<w:numbering ${ns}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num></w:numbering>`,
    'word/comments.xml': `<w:comments ${ns}><w:comment w:id="0" w:author="Ada" w:date="2026-01-01T00:00:00Z">${paragraph(run('A comment'))}</w:comment></w:comments>`,
    'word/footnotes.xml': `<w:footnotes ${ns}><w:footnote w:id="1">${paragraph(run('A footnote'))}</w:footnote></w:footnotes>`,
    'word/document.xml': `<w:document ${ns}><w:body>${paragraph(run('Before'))}${body}${paragraph(run('After'))}<w:sectPr/></w:body></w:document>`,
  };
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts).map(([name, xml]) => [name, toBytes(xml)]))));
}

const open = (bytes: Uint8Array): Promise<OpenedCommandArm> => openCommandEngine([], { bytes });

/** Selects from the start of body paragraph `first` to `offset` in paragraph `last`. */
function select(arm: OpenedCommandArm, first: number, last: number, offset: number): void {
  const at = (index: number, offset: number) => ({ story: 'body', paraId: arm.engine.paragraphs('body')[index]!.paraId, offset });
  execute(arm, command(arm, 'select', { selection: { anchor: at(first, 0), focus: at(last, offset) } }));
}

const convert = (arm: OpenedCommandArm, payload: Partial<DocxCommandPayloads['convertTextToTable']> = {}) =>
  execute(arm, command(arm, 'convertTextToTable', { separator: 'tab', ...payload }));

type Row = { cells: { story: string }[] };
const tableRows = (arm: OpenedCommandArm, index: number) => arm.engine.tablePayload('body', index)!.rows as Row[];
/** The text of the body's paragraphs, then the cells of its tables. */
function outline(arm: OpenedCommandArm): (string | string[][])[] {
  const text = (story: string) => arm.engine.paragraphs(story).map((entry) => entry.text).join('/');
  const tables = arm.engine.storySegments('body').filter((segment) => segment.kind === 'embed' && segment.embedKind === 'table');
  return [...arm.engine.paragraphs('body').map((entry) => entry.text), ...tables.map((_, index) =>
    tableRows(arm, index).map((row) => row.cells.map((cell) => text(cell.story))))];
}
const save = async (arm: OpenedCommandArm, bytes: Uint8Array, record = { full: false }) => {
  const { comments = [] } = decodeDocxHostJson(arm.hostJson!, bytes.slice()).document.package.document;
  return new Uint8Array(await arm.resident.save(bytes.slice(), arm.hostJson!, undefined, comments, record));
};
const documentXml = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);

afterEach(closeCommandEngines);

test('selected paragraphs become a table with the caret in its first cell and one undo brings them back', async () => {
  const arm = await open(source(paragraph(`${run('a')}${tab}${run('b')}`) + paragraph(run('c'))));
  const text = ['Before', 'a\tb', 'c', 'After'];
  // The selection reaches the start of the next paragraph, as after a triple click.
  select(arm, 1, 3, 0);
  expect(convert(arm).status).toBe('applied');
  const table = ['Before', 'After', [['a', 'b'], ['c', '']]];
  expect(outline(arm)).toEqual(table);
  expect(arm.state.selection!.focus).toMatchObject({ story: tableRows(arm, 0)[0]!.cells[0]!.story, offset: 0 });
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(outline(arm)).toEqual(text);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(outline(arm)).toEqual(table);
}, TIMEOUT);

test('links, fields, comments, footnotes, lists and bookmarks survive saving, reopening and saving again', async () => {
  const bytes = source(rich);
  for (const [payload, columns] of [[{ separator: 'tab' }, 2], [{ separator: 'paragraph', columns: 2 }, 2], [{ separator: ';' }, 1]] as const) {
    const arm = await open(bytes);
    select(arm, 1, 3, 5);
    expect(convert(arm, payload).status).toBe('applied');
    const expected = outline(arm);
    const saved = await save(arm, bytes);
    const xml = documentXml(saved);
    expect(xml.match(/<w:gridCol /g)).toHaveLength(columns);
    const [, table] = xml.match(/<w:tbl>(.*)<\/w:tbl>/s)!;
    for (const kept of ['<w:hyperlink ', ' DATE ', '<w:footnoteReference ', '<w:numPr>', '<w:b/>', '<w:commentRangeStart ', '<w:commentRangeEnd ', '<w:commentReference ']) {
      expect([payload, kept, table!.split(kept).length - 1]).toEqual([payload, kept, 1]);
    }
    for (const kept of ['<w:bookmarkStart ', '<w:bookmarkEnd ']) expect([payload, kept, xml.split(kept).length - 1]).toEqual([payload, kept, 1]);
    const reopened = await open(saved);
    expect(outline(reopened)).toEqual(expected);
    expect(documentXml(await save(reopened, saved))).toBe(xml);
  }
}, TIMEOUT);

/** The body of `bytes` as text, with `[` and `]` for bookmarks and `|` for the end of a cell. */
const order = (bytes: Uint8Array) => documentXml(bytes).replaceAll(/<w:bookmarkStart[^>]*>/gu, '[').replaceAll(/<w:bookmarkEnd[^>]*>/gu, ']')
  .replaceAll('</w:p></w:tc>', '|').replaceAll('</w:p>', '¶').replaceAll(/<[^>]*>/gu, '');

test('a bookmark around the text stays around the table, and around the text made of it again', async () => {
  const mark = { start: '<w:bookmarkStart w:id="7" w:name="Area"/>', end: '<w:bookmarkEnd w:id="7"/>' };
  for (const [body, last, table, text] of [
    [mark.start + paragraph(run('A;B')) + mark.end, 1, 'Before¶[A|B|]After¶', 'Before¶[A;B¶]After¶'],
    [mark.start + paragraph(run('A;B')) + paragraph(run('C;D')) + mark.end, 2, 'Before¶[A|B|C|D|]After¶', 'Before¶[A;B¶C;D¶]After¶'],
    [mark.start + paragraph(run('A;B')) + paragraph(run('Mid')) + mark.end, 1, 'Before¶[A|B|Mid¶]After¶', 'Before¶[A;B¶Mid¶]After¶'],
  ] as const) {
    const bytes = source(body);
    const arm = await open(bytes);
    select(arm, 1, last, 3);
    expect(convert(arm, { separator: ';' }).status).toBe('applied');
    // Each save starts from what the one before it wrote.
    const record = { full: false };
    const saved = await save(arm, bytes, record);
    assertBookmarkInvariant(bytes, saved);
    expect(order(saved)).toBe(table);
    expect(execute(arm, command(arm, 'convertTableToText', { separator: ';' })).status).toBe('applied');
    expect(order(await save(arm, bytes, record))).toBe(text);
    for (const undone of [table, order(bytes)]) {
      expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
      expect(order(await save(arm, bytes, record))).toBe(undone);
    }
  }
}, TIMEOUT);

test('a bookmark that starts or ends between the paragraphs is refused, and kept when they are converted apart', async () => {
  const mark = { start: '<w:bookmarkStart w:id="7" w:name="Area"/>', end: '<w:bookmarkEnd w:id="7"/>' };
  const [first, second] = ['A;B', 'C;D'].map((text) => paragraph(run(text)));
  for (const [body, apart] of [
    [mark.start + first + mark.end + second, ['Before¶[A|B|]C;D¶After¶', 'Before¶[A;B¶]C|D|After¶']],
    [first + mark.start + second + mark.end, ['Before¶A|B|[C;D¶]After¶', 'Before¶A;B¶[C|D|]After¶']],
  ] as const) {
    const bytes = source(body);
    const arm = await open(bytes);
    const before = arm.engine.storySegments('body');
    select(arm, 1, 2, 3);
    expect(convert(arm, { separator: ';' })).toMatchObject({ status: 'refused', reason: 'bookmark-in-selection' });
    expect(arm.engine.storySegments('body')).toEqual(before);
    for (const [index, expected] of apart.entries()) {
      const one = await open(bytes);
      select(one, index + 1, index + 1, 3);
      expect(convert(one, { separator: ';' }).status).toBe('applied');
      const saved = await save(one, bytes);
      assertBookmarkInvariant(bytes, saved);
      expect(order(saved)).toBe(expected);
    }
    // One after the other in one session, whichever goes first; one blank paragraph parts the tables.
    for (const texts of [['A;B', 'C;D'], ['C;D', 'A;B']]) {
      const both = await open(bytes);
      const record = { full: false };
      for (const text of texts) {
        const index = both.engine.paragraphs('body').findIndex((entry) => entry.text === text);
        // A table before the paragraph counts in its offsets.
        select(both, index, index, both.engine.geometryReader.paragraphSpans('body')[index]!.length);
        expect(convert(both, { separator: ';' }).status).toBe('applied');
        assertBookmarkInvariant(bytes, await save(both, bytes, record));
      }
      const saved = await save(both, bytes, record);
      expect(order(saved).replaceAll('¶', '')).toBe(body.startsWith(mark.start) ? 'Before[A|B|]C|D|After' : 'BeforeA|B|[C|D|]After');
      expect(outline(both).slice(0, 3)).toEqual(['Before', '', 'After']);
      for (const text of [...texts].reverse()) {
        expect(execute(both, command(both, 'undo', {})).status).toBe('applied');
        expect(both.engine.paragraphs('body').map((entry) => entry.text)).toContain(text);
      }
      expect(order(await save(both, bytes, record))).toBe(order(bytes));
    }
  }
}, TIMEOUT);

test('a list item split into cells keeps one number, and turns back into text', async () => {
  const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
  const bytes = source(paragraph(run('A;B'), numbered) + paragraph(run('C;D'), `${numbered}<w:ind w:left="1000"/>`));
  const arm = await open(bytes);
  select(arm, 1, 2, 3);
  expect(convert(arm, { separator: ';' }).status).toBe('applied');
  const cells = documentXml(await save(arm, bytes)).match(/<w:tc>.*?<\/w:tc>/gsu)!;
  expect(cells.map((cell) => cell.includes('<w:numPr>'))).toEqual([true, false, true, false]);
  expect(cells.map((cell) => cell.match(/<w:ind [^>]*w:left="(\d+)"/u)?.[1])).toEqual([undefined, undefined, '1000', '1000']);
  expect(execute(arm, command(arm, 'convertTableToText', { separator: ';' })).status).toBe('applied');
  expect(outline(arm)).toEqual(['Before', 'A;B', 'C;D', 'After']);
}, TIMEOUT);

test('only the first cell of an item keeps the number of its style, or that of a list in its place', async () => {
  const style = '<w:pStyle w:val="Numbered"/>';
  for (const [properties, number] of [[style, undefined], [`${style}<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>`, '2']] as const) {
    const bytes = source(paragraph(run('A;B'), properties) + paragraph(run('C;D'), properties));
    const arm = await open(bytes);
    select(arm, 1, 2, 3);
    expect(convert(arm, { separator: ';' }).status).toBe('applied');
    const saved = await save(arm, bytes);
    const cells = documentXml(saved).match(/<w:tc>.*?<\/w:tc>/gsu)!;
    expect(cells.map((cell) => cell.match(/<w:numId w:val="(\d+)"/u)?.[1])).toEqual([number, '0', number, '0']);
    for (const cell of cells) expect(cell).toContain(style);
    const again = await open(saved);
    const { story } = tableRows(again, 0)[0]!.cells[0]!;
    const at = { story, paraId: again.engine.paragraphs(story)[0]!.paraId, offset: 0 };
    execute(again, command(again, 'select', { selection: { anchor: at, focus: at } }));
    expect(execute(again, command(again, 'convertTableToText', { separator: ';' })).status).toBe('applied');
    expect(outline(again)).toEqual(['Before', 'A;B', 'C;D', 'After']);
  }
}, TIMEOUT);

test('a selection that leaves out part of a paragraph is refused', async () => {
  const arm = await open(source(paragraph(run('out;A;B;end')) + paragraph(run('C;D'))));
  const at = (index: number, offset: number) => ({ story: 'body', paraId: arm.engine.paragraphs('body')[index]!.paraId, offset });
  const before = arm.engine.storySegments('body');
  for (const [anchor, focus] of [[at(1, 4), at(1, 7)], [at(1, 0), at(1, 7)], [at(1, 4), at(1, 11)], [at(2, 2), at(1, 0)]]) {
    execute(arm, command(arm, 'select', { selection: { anchor: anchor!, focus: focus! } }));
    expect(convert(arm, { separator: ';' })).toMatchObject({ status: 'refused', reason: 'partial-paragraph' });
  }
  expect(arm.engine.storySegments('body')).toEqual(before);
  execute(arm, command(arm, 'select', { selection: { anchor: at(2, 3), focus: at(1, 0) } }));
  expect(convert(arm, { separator: ';' }).status).toBe('applied');
}, TIMEOUT);

test('a field stays whole in its cell, whether or not the selection reaches past its result', async () => {
  const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
  const field = `${mark('begin')}<w:r><w:instrText xml:space="preserve"> REF Area \\h </w:instrText></w:r>${mark('separate')}` +
    `<w:hyperlink w:anchor="Area">${run('x;y')}</w:hyperlink>${mark('end')}`;
  const bytes = source(paragraph(run('a;') + field));
  for (const end of [5, 6]) {
    const arm = await open(bytes);
    select(arm, 1, 1, end);
    expect(convert(arm, { separator: ';' }).status).toBe('applied');
    const cells = documentXml(await save(arm, bytes)).match(/<w:tc>.*?<\/w:tc>/gsu)!;
    expect(cells).toHaveLength(2);
    expect(cells[1]).toMatch(/fldCharType="begin".*REF Area.*x;y.*fldCharType="end"/su);
  }
}, TIMEOUT);

test('a shared document refuses the conversion', async () => {
  const arm = await open(source(paragraph(run('A;B'))));
  select(arm, 1, 1, 3);
  const intent = command(arm, 'convertTextToTable', { separator: ';' });
  const shared = { collaboration: {} } as unknown as DocxCommandHooksEnvironment;
  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent), shared)).toMatchObject({ status: 'refused', reason: 'unsupported-collaboration' });
  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent))).toMatchObject({ status: 'ready' });
}, TIMEOUT);

test('a refused conversion names its reason and leaves the text', async () => {
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph(run('cell'))}</w:tc></w:tr></w:tbl>`;
  const arm = await open(source(paragraph(run('a;b')) + table + paragraph(run('c')) + paragraph(run('s'), '<w:sectPr/>')));
  const before = arm.engine.storySegments('body');
  const refuses = (payload: Parameters<typeof convert>[1], reason: string) =>
    expect(convert(arm, payload)).toMatchObject({ status: 'refused', reason });
  select(arm, 1, 1, 0);
  refuses({}, 'text-selection-required');
  select(arm, 1, 1, 3);
  for (const separator of ['', ';;', '\n', '\ufffe', '\uffff']) refuses({ separator }, 'invalid-payload');
  for (const columns of [0, 1.5, 64]) refuses({ columns }, 'invalid-table-size');
  refuses({ suggesting: { name: 'W', date: '2026-01-01' } }, 'unsupported-suggesting');
  select(arm, 1, 2, 2);
  refuses({}, 'table-in-selection');
  select(arm, 2, 3, 1);
  refuses({}, 'unsupported-content');
  expect(arm.engine.storySegments('body')).toEqual(before);
}, TIMEOUT);
