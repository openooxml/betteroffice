import { afterEach, describe, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { decodeDocxHostJson, type YrsCellLoc } from './index';
import { closeCommandEngines, openCommandEngine, TIMEOUT, type OpenedCommandArm } from './residentCommandTestSupport';

const paragraph = (content: string, attributes = '') => `<w:p${attributes}>${content}</w:p>`;
const run = (text: string) => `<w:r w:rsidRPr="00BB0002"><w:t>${text}</w:t></w:r>`;
const cell = (content: string, properties = '<w:tcW w:w="2000" w:type="dxa"/>') =>
  `<w:tc><w:tcPr>${properties}</w:tcPr>${content}</w:tc>`;
const row = (cells: string, extra = '') => `<w:tr w:rsidR="00CC0003">${extra}${cells}</w:tr>`;
const table = (rows: string, columns = 2) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${
    '<w:gridCol w:w="2000"/>'.repeat(columns)
  }</w:tblGrid>${rows}</w:tbl>`;
const text = (value: string) => paragraph(run(value), ' w:rsidR="00AA0001"');

const EXCEPTION = '<w:tblPrEx><w:tblW w:w="1" w:type="dxa"/></w:tblPrEx>';
const EDITABLE =
  `<w:p w:rsidR="00AA0001"><w:permStart w:id="9" w:edGrp="everyone"/>${run('editable')}<w:permEnd w:id="9"/></w:p>`;
const TAGGED = `<w:p><w:customXml w:uri="urn:x" w:element="e">${run('tagged')}</w:customXml></w:p>`;
const OTHER = table(row(cell(text('x1'), '<w:hideMark/><w:tcFitText/>') + cell(text('x2')), EXCEPTION));
const BEFORE = text('Before') + EDITABLE.replaceAll('"9"', '"8"') + TAGGED;
const AFTER = EDITABLE + TAGGED + OTHER + text('After');
const CELL_EDITABLE =
  `<w:p w:rsidR="00AA0004"><w:permStart w:id="7" w:edGrp="everyone"/>${run('b1')}<w:permEnd w:id="7"/></w:p>`;
const ROWS = [
  row(cell(text('a0')) + cell(text('a1'))),
  row(cell(text('b0')) + cell(CELL_EDITABLE)),
  row(cell(text('c0')) + cell(text('c1')), EXCEPTION),
];
const TARGET = table(ROWS.join(''));

type Arm = OpenedCommandArm;
type Edit = (arm: Arm, text: string) => void;

const documentXml = (bytes: Uint8Array, part = 'word/document.xml') =>
  new TextDecoder().decode(unzipContainer(bytes)[part]);

async function save(arm: Arm): Promise<Uint8Array> {
  const comments = decodeDocxHostJson(arm.hostJson!, arm.bytes.slice()).document.package.document.comments ?? [];
  return new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson!, undefined, comments, { full: false }));
}

function storyOf(arm: Arm, value: string): string {
  const found = arm.engine.geometryReader.storyIds()
    .find((story) => arm.engine.paragraphs(story).some((entry) => entry.text === value));
  if (!found) throw new Error(`No story holds ${value}`);
  return found;
}

type Cell = (row: number, column: number) => YrsCellLoc;

/** Edits the table whose first cell holds the text; the commands themselves refuse headers and notes. */
const at = (edit: (engine: Arm['engine'], cell: Cell) => { changedStoryIds: string[] }): Edit => (arm, value) => {
  const [, story, index] = /^(.*):t(\d+):r\d+c\d+$/.exec(storyOf(arm, value))!;
  arm.engine.beginUndoCapture();
  edit(arm.engine, (row, column) => ({ story: story!, tableIndex: Number(index), row, column }));
};
const merge = (row: number, column: number) =>
  at((engine, cell) => engine.mergeCells({ anchor: cell(0, 0), head: cell(row, column) }));
const first = (cell: Cell) => ({ anchor: cell(0, 0), head: cell(0, 0) });
const EDITS: Record<string, Edit> = {
  'inserting a row': at((engine, cell) => engine.insertRow(cell(0, 0), 'below')),
  'deleting a row': at((engine, cell) => engine.deleteRow(first(cell))),
  'inserting a column': at((engine, cell) => engine.insertColumn(cell(0, 0), 'right')),
  'inserting the first column': at((engine, cell) => engine.insertColumn(cell(0, 0), 'left')),
  'deleting a column': at((engine, cell) => engine.deleteColumn(first(cell))),
  'merging cells of a row': merge(0, 1),
  'merging cells of a column': merge(1, 0),
  'merging a block of cells': merge(1, 1),
  'splitting a cell into rows': at((engine, cell) => engine.splitCell(cell(0, 0), 2, 1)),
  'splitting a cell into columns': at((engine, cell) => engine.splitCell(cell(0, 0), 1, 2)),
  'setting the table width': at((engine, cell) => engine.setTableProperties(cell(0, 0), { width: 5000, widthType: 'dxa' })),
  'centering the table': at((engine, cell) => engine.setTableProperties(cell(0, 0), { justification: 'center' })),
  'changing a column width': at((engine, cell) => engine.setColumnWidth(cell(0, 0), 3000)),
  'repeating the first row': at((engine, cell) => engine.setTableHeaderRows(cell(0, 0), 1)),
  'drawing a diagonal': at((engine, cell) =>
    engine.setCellBorders(first(cell), { tl2br: { style: 'single', size: 8, color: { rgb: '0000FF' } } })),
  'deleting the table': at((engine, cell) => engine.deleteTable(cell(0, 0))),
};

const ROOT = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

/** Opens a document with `xml` as its header, footnotes or comments part. */
async function openWithPart(part: 'header' | 'footnotes' | 'comments', xml: string, bodyXml = BEFORE): Promise<Arm> {
  const plain = await openCommandEngine([], { bodyXml });
  const parts = new Map(Object.entries(unzipContainer(plain.bytes)));
  const patch = (path: string, from: string, to: string) =>
    parts.set(path, toBytes(new TextDecoder().decode(parts.get(path)).replace(from, to)));
  patch('[Content_Types].xml', '</Types>', `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${part}+xml"/></Types>`);
  patch('word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="rIdPart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${part}" Target="${part}.xml"/></Relationships>`);
  if (part !== 'comments') patch('word/document.xml', '<w:sectPr/>', part === 'header'
    ? '<w:sectPr><w:headerReference w:type="default" r:id="rIdPart"/></w:sectPr>'
    : `${paragraph('<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r>')}<w:sectPr/>`);
  parts.set(`word/${part}.xml`, toBytes(xml));
  return openCommandEngine([], { bytes: new Uint8Array(rezipPartsToArrayBuffer(parts)) });
}

/** The table `xml` holds between `before` and `after`, which it must hold unchanged. */
function between(xml: string, before: string, after: string): string {
  const start = xml.indexOf('<w:body>') + '<w:body>'.length;
  const end = xml.lastIndexOf('<w:sectPr/>');
  const body = xml.slice(start, end);
  expect(body.slice(0, before.length)).toBe(before);
  expect(body.slice(-after.length)).toBe(after);
  return body.slice(before.length, body.length - after.length);
}

afterEach(closeCommandEngines);

describe('a table command leaves the rest of the part as it was', () => {
  for (const [name, edit] of Object.entries(EDITS)) {
    test(name, async () => {
      const arm = await openCommandEngine([], { bodyXml: BEFORE + TARGET + AFTER });
      const original = documentXml(arm.bytes);
      edit(arm, 'a0');
      const saved = await save(arm);
      const written = between(documentXml(saved), BEFORE, AFTER);
      expect(written).not.toBe(TARGET);
      if (name === 'deleting the table') expect(written).toBe('');

      const reopened = await openCommandEngine([], { bytes: saved });
      expect(reopened.engine.tablePayload('body', 0)?.grid).toEqual(arm.engine.tablePayload('body', 0)?.grid);
      expect(documentXml(await save(reopened))).toBe(documentXml(saved));

      expect(arm.engine.undo()).toBe(true);
      expect(documentXml(await save(arm))).toBe(original);
      expect(arm.engine.redo()).toBe(true);
      expect(between(documentXml(await save(arm)), BEFORE, AFTER)).toHaveLength(written.length);
    }, TIMEOUT);

    test(`${name} beside another table and inside a content control`, async () => {
      const open = '<w:sdt><w:sdtPr><w:alias w:val="Block"/><w:id w:val="77"/></w:sdtPr><w:sdtContent>';
      const close = `${text('inside')}</w:sdtContent></w:sdt>`;
      const before = BEFORE + open + OTHER;
      const arm = await openCommandEngine([], { bodyXml: before + TARGET + close + AFTER });
      edit(arm, 'a0');
      between(documentXml(await save(arm)), before, close + AFTER);
    }, TIMEOUT);

    test(`${name} nested in a cell`, async () => {
      const [before, after] = table(row(cell(text('o0') + 'TARGET' + EDITABLE) + cell(TAGGED), EXCEPTION)).split('TARGET');
      const arm = await openCommandEngine([], { bodyXml: BEFORE + before! + TARGET + after! + text('After') });
      edit(arm, 'a0');
      between(documentXml(await save(arm)), BEFORE + before!, after! + text('After'));
    }, TIMEOUT);

    test(`${name} around a nested table`, async () => {
      const nested = table(row(cell(EDITABLE.replaceAll('"9"', '"6"')) + cell(text('n1')), EXCEPTION));
      const target = table(ROWS[0]! + ROWS[1]! + row(cell(text('c0')) + cell(nested + text('c1'))));
      const arm = await openCommandEngine([], { bodyXml: BEFORE + target + AFTER });
      edit(arm, 'a0');
      const written = between(documentXml(await save(arm)), BEFORE, AFTER);
      if (name !== 'deleting the table') expect(written).toContain(EDITABLE.replaceAll('"9"', '"6"'));
    }, TIMEOUT);

    for (const part of ['header', 'footnotes'] as const) {
      test(`${name} in ${part === 'header' ? 'a header' : 'a footnote'}`, async () => {
        const [open, close] = part === 'header'
          ? [`<w:hdr ${ROOT}>`, '</w:hdr>']
          : [`<w:footnotes ${ROOT}><w:footnote w:id="1">${text('first note')}</w:footnote><w:footnote w:id="2">`, '</w:footnote></w:footnotes>'];
        const arm = await openWithPart(part, open + BEFORE + TARGET + AFTER + close);
        const document = documentXml(arm.bytes);
        edit(arm, 'a0');
        const saved = await save(arm);
        expect(documentXml(saved)).toBe(document);
        const written = documentXml(saved, `word/${part}.xml`);
        expect(written.slice(0, (open + BEFORE).length)).toBe(open + BEFORE);
        expect(written.slice(-(AFTER + close).length)).toBe(AFTER + close);
        expect(written).not.toContain(TARGET);
      }, TIMEOUT);
    }
  }
});

describe('a table command keeps what it does not change inside the table', () => {
  const kept = [ROWS[1]!, ROWS[2]!];
  const cells = [cell(text('a1')), cell(text('b0')), cell(CELL_EDITABLE), cell(text('c0')), cell(text('c1')), EXCEPTION];
  const expected: Record<string, string[]> = {
    'inserting a column': cells,
    'inserting the first column': cells,
    'deleting a column': [cell(text('a1')), cell(CELL_EDITABLE), cell(text('c1')), EXCEPTION],
    'merging cells of a row': kept,
    'merging cells of a column': [cell(text('a1')), cell(CELL_EDITABLE), ROWS[2]!, text('b0')],
    'merging a block of cells': [CELL_EDITABLE, ROWS[2]!, text('b0')],
    'splitting a cell into rows': kept,
    'splitting a cell into columns': [cell(text('a1')), cell(CELL_EDITABLE), cell(text('c1')), EXCEPTION],
    'setting the table width': [ROWS.join('')],
    'centering the table': [ROWS.join('')],
    'repeating the first row': [cell(text('a0')), cell(text('a1')), ...kept],
    'drawing a diagonal': [text('a0'), cell(text('a1')), ...kept],
  };
  for (const [name, parts] of Object.entries(expected)) {
    test(name, async () => {
      const arm = await openCommandEngine([], { bodyXml: BEFORE + TARGET + AFTER });
      EDITS[name]!(arm, 'a0');
      const written = between(documentXml(await save(arm)), BEFORE, AFTER);
      for (const part of parts) expect(written).toContain(part);
    }, TIMEOUT);
  }
});

test('a range that starts in the table and ends behind it keeps both ends', async () => {
  const crossing = (first: string, last: string) => [
    table(row(cell(paragraph(first + run('a0'))) + cell(text('a1'))) + ROWS[1]!),
    paragraph(run('end') + last) + AFTER,
  ] as const;
  const [target, after] = crossing('<w:permStart w:id="5" w:edGrp="everyone"/>', '<w:permEnd w:id="5"/>');
  for (const name of ['inserting a column', 'deleting the table']) {
    const arm = await openCommandEngine([], { bodyXml: BEFORE + target + after });
    EDITS[name]!(arm, 'a0');
    const saved = await save(arm);
    const written = documentXml(saved);
    expect(written.split('<w:permStart w:id="5"')).toHaveLength(2);
    expect(written.split('<w:permEnd w:id="5"/>')).toHaveLength(2);
    between(written, BEFORE, after);
    const reopened = await openCommandEngine([], { bytes: saved });
    expect(documentXml(await save(reopened))).toBe(written);
  }
}, TIMEOUT);

test('the data of citations stays through a table command', async () => {
  const mark = (type: string, data = '') => `<w:r><w:fldChar w:fldCharType="${type}"${data && `>${data}</w:fldChar`}${data ? '>' : '/>'}</w:r>`;
  const citation = (data: string, source: string) => paragraph(
    `${mark('begin', `<w:fldData xml:space="preserve">${data}</w:fldData>`)}<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>`
    + `${mark('separate')}${run(source)}${mark('end')}`,
  );
  const [outside, first, second] = [citation('QUFB', '(1)'), citation('QkJC', '(2)'), citation('Q0ND', '(3)')];
  const target = table(ROWS[0]! + row(cell(first) + cell(second)) + ROWS[2]!);
  for (const [name, edit] of Object.entries(EDITS)) {
    if (name === 'deleting the table') continue;
    const arm = await openCommandEngine([], { bodyXml: outside + BEFORE + target + AFTER });
    edit(arm, 'a0');
    const written = between(documentXml(await save(arm)), outside + BEFORE, AFTER);
    expect([name, written.includes(second)]).toEqual([name, true]);
    expect([name, written.includes(first)]).toEqual([name, name !== 'deleting a column']);
  }
}, TIMEOUT);

test('rows around merged cells keep their bytes when others are added or deleted', async () => {
  const merged = [
    row(cell(text('a0'), '<w:vMerge w:val="restart"/>') + cell(text('a1'))),
    row(cell(paragraph(''), '<w:vMerge/><w:noWrap/>') + cell(CELL_EDITABLE)),
  ];
  const target = table(merged.join('') + ROWS[2]! + ROWS[0]!.replace('a0', 'd0'));
  const both = at((engine, cell) => engine.deleteRow({ anchor: cell(0, 1), head: cell(1, 1) }));
  const below = at((engine, cell) => engine.insertRow(cell(2, 0), 'below'));
  for (const [edit, rows, kept] of [
    [both, 2, [ROWS[2]!]],
    [below, 5, [...merged, ROWS[2]!]],
  ] as const) {
    const arm = await openCommandEngine([], { bodyXml: BEFORE + target + AFTER });
    edit(arm, 'a0');
    const written = between(documentXml(await save(arm)), BEFORE, AFTER);
    expect(written.match(/<w:tr[ >]/g)).toHaveLength(rows);
    for (const part of kept) expect(written).toContain(part);
    expect(written).toContain(ROWS[0]!.replace('a0', 'd0'));
  }
}, TIMEOUT);

test('comments and suggested rows in the table keep their bytes', async () => {
  const commented = cell(paragraph(
    `<w:commentRangeStart w:id="3"/>${run('a1')}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>`,
  ));
  const suggested = '<w:trPr><w:ins w:id="41" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:trPr>';
  const target = table(row(cell(text('a0')) + commented) + row(cell(text('b0')) + cell(CELL_EDITABLE), suggested));
  const comments = `<w:comments ${ROOT}><w:comment w:id="3" w:author="Ada">${text('Note')}</w:comment></w:comments>`;
  for (const name of ['inserting a column', 'splitting a cell into rows', 'changing a column width']) {
    const arm = await openWithPart('comments', comments, BEFORE + target + AFTER);
    EDITS[name]!(arm, 'a0');
    const saved = await save(arm);
    const written = between(documentXml(saved), BEFORE, AFTER);
    expect(written).toContain(suggested);
    expect(written).toContain(CELL_EDITABLE);
    expect(written).toContain(commented.slice(commented.indexOf('<w:p>'), -'</w:tc>'.length));
    expect(documentXml(saved, 'word/comments.xml')).toBe(comments);
  }
}, TIMEOUT);
