import { afterEach, expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { decodeDocxHostJson, type YrsCellLoc } from './index';
import {
  closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT, type OpenedCommandArm,
} from './residentCommandTestSupport';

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
const first = (cell: Cell) => ({ anchor: cell(0, 0), head: cell(0, 0) });
const EDITS: Record<string, Edit> = {
  'inserting a column': at((engine, cell) => engine.insertColumn(cell(0, 0), 'right')),
  'deleting a column': at((engine, cell) => engine.deleteColumn(first(cell))),
  'deleting the table': at((engine, cell) => engine.deleteTable(cell(0, 0))),
};

afterEach(closeCommandEngines);

const TEXT_BOX = paragraph('<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="900000" cy="900000"/><wp:docPr id="7" name="Box"/>'
  + '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/>'
  + `<wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${text('In a box')}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`);
const rows = (engine: Arm['engine']) =>
  (engine.tablePayload('body', 0)?.rows ?? []) as Array<{ cells: Array<{ story: string }> }>;
const field = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;

test('a table that cannot be written alone is saved beside a changed margin and a new paragraph', async () => {
  const closing = paragraph(`<w:pPr><w:sectPr><w:pgMar w:left="1440"/></w:sectPr></w:pPr>${run('Closing')}`);
  const crossing = (first: string, last: string) =>
    table(row(cell(text('a0')) + cell(paragraph(run('a1') + first)))) + paragraph(last + run('Behind'));
  const begin = field('begin') + '<w:r><w:instrText xml:space="preserve"> QUOTE x </w:instrText></w:r>' + field('separate') + run('x');
  const bookmarked = table(row(
    cell(paragraph(`<w:bookmarkStart w:id="5" w:name="m"/>${run('a0')}`)) + cell(paragraph(`${run('a1')}<w:bookmarkEnd w:id="5"/>`)),
  ));
  for (const [name, target] of [
    ['deleting the table', crossing('<w:bookmarkStart w:id="5" w:name="m"/>', '<w:bookmarkEnd w:id="5"/>')],
    ['inserting a column', crossing(begin, field('end'))],
    ['deleting a column', bookmarked],
  ] as const) {
    const arm = await openCommandEngine([], { bodyXml: text('Before') + TEXT_BOX + closing + target + text('After') });
    const paraId = (value: string) => arm.engine.paragraphs('body').find((entry) => entry.text === value)!.paraId;
    expect(execute(arm, command(arm, 'setSectionProperties', {
      section: paraId('Closing'), patch: { marginLeft: 2880 }, expectVersion: arm.engine.proposalEngine.version(),
    })).status).toBe('applied');
    expect(execute(arm, command(arm, 'paragraphBreak', { selection: selection(paraId('Before'), 3) })).status).toBe('applied');
    EDITS[name]!(arm, 'a0');
    const saved = await save(arm);
    expect(documentXml(saved).match(/<w:sectPr>.*?<\/w:sectPr>/g)).toEqual(['<w:sectPr><w:pgMar w:left="2880"/></w:sectPr>']);
    const reopened = await openCommandEngine([], { bytes: saved });
    const content = ({ engine }: Arm) => ({
      body: engine.paragraphs('body').map((entry) => entry.text),
      cells: rows(engine).map(({ cells }) => cells.map(({ story }) => engine.paragraphs(story)[0]!.text)),
    });
    expect(content(reopened)).toEqual(content(arm));
    expect(content(reopened).body.slice(0, 2)).toEqual(['Bef', 'ore']);
  }
}, TIMEOUT);

const sized = (width: number, inside: string, properties = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${properties}</w:tcPr>${inside}</w:tc>`;
const sheet = (widths: number[], ...content: string[]) =>
  `<w:tbl><w:tblPr/><w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${content.join('')}</w:tbl>`;
const cellsOf = (xml: string) => xml.match(/<w:tc>.*?<\/w:tc>/g) ?? [];

/** Edits the first table of a document and returns the saved XML. */
async function edited(bodyXml: string, value: string, change: (engine: Arm['engine'], cell: Cell) => { changedStoryIds: string[] }, before?: Edit): Promise<string> {
  const arm = await openCommandEngine([], { bodyXml });
  before?.(arm, value);
  at(change)(arm, value);
  return documentXml(await save(arm));
}

const GUTTER = paragraph(`<w:pPr><w:sectPr><w:pgMar w:left="1440"/><w:rtlGutter/></w:sectPr></w:pPr>${run('Closing')}`);
/** Changes a margin and splits a paragraph, which places the sections beside a text box anew. */
const placesSections: Edit = (arm) => {
  const paraId = (value: string) => arm.engine.paragraphs('body').find((entry) => entry.text === value)!.paraId;
  expect(execute(arm, command(arm, 'setSectionProperties', {
    section: paraId('Closing'), patch: { marginLeft: 2880 }, expectVersion: arm.engine.proposalEngine.version(),
  })).status).toBe('applied');
  expect(execute(arm, command(arm, 'paragraphBreak', { selection: selection(paraId('Before'), 3) })).status).toBe('applied');
};

/** Before a paragraph of a cell, it keeps the save from placing the table. */
const FOREIGN = '<x:mark xmlns:x="urn:x"/>';

test('a table the writer cannot place is refused or written whole beside new sections as its cells allow', async () => {
  const commented = (properties: string, ...more: string[]) => sheet([2000, 2000],
    row(sized(2000, text('a0'), properties).replace('<w:p ', FOREIGN + '<w:p ') + sized(2000, text('a1'))), ...more);
  const simple = commented('');
  const merged = commented('<w:vMerge w:val="restart"/>', row(sized(2000, '<w:p/>', '<w:vMerge/>') + sized(2000, text('b1'))));
  const paper = GUTTER.replace('<w:pgMar', '<w:pgSz w:w="11906" w:h="16838" w:code="9"/><w:pgMar').replace('<w:rtlGutter/>', '');
  for (const closing of [GUTTER, paper]) for (const change of [
    (engine: Arm['engine'], cell: Cell) => engine.setColumnWidth(cell(0, 0), 4000),
    (engine: Arm['engine'], cell: Cell) => engine.setCellShading(first(cell), 'FFCC00'),
  ]) {
    const save = (target: string) => edited(text('Before') + TEXT_BOX + closing + target + text('After'), 'a0', change, placesSections);
    await expect(save(simple)).rejects.toThrow('Cannot safely locate section boundaries');
    expect(await save(merged)).toContain('w:left="2880"');
  }
}, TIMEOUT);

const withoutIds = (xml: string) => xml.replace(/ w14:(paraId|textId)="[^"]*"/g, '');
const NEW_ROW = `<w:tr>${'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p></w:p></w:tc>'.repeat(2)}</w:tr>`;

test('a table that only gains or loses rows leaves everything else as it was beside new sections', async () => {
  const cells = (...values: string[]) => row(values.map((value) => sized(2000, text(value))).join(''));
  const merged = (first: string) => sheet([2000, 2000],
    row(sized(2000, text(first), '<w:vMerge w:val="restart"/>').replace('<w:p ', FOREIGN + '<w:p ') + sized(2000, text('a1'))),
    row(sized(2000, '<w:p/>', '<w:vMerge/>') + sized(2000, text('b1'))), cells('c0', 'c1'));
  const nested = sheet([4000], row(sized(4000, sheet([2000, 2000], cells('a0', 'a1').replace('<w:p ', FOREIGN + '<w:p '), cells('b0', 'b1'), cells('c0', 'c1')) + text('Under'))));
  for (const target of [merged('a0'), nested]) {
    const save = (change: Parameters<typeof edited>[2]) => edited(text('Before') + TEXT_BOX + GUTTER + target + text('After'), 'a0', change, placesSections);
    const plain = withoutIds(await save(() => ({ changedStoryIds: [] })));
    const last = withoutIds(cells('c0', 'c1'));
    const gone = withoutIds(await save((engine, cell) => engine.deleteRow({ anchor: cell(2, 0), head: cell(2, 0) })));
    expect(gone).toBe(plain.replace(last, ''));
    expect(gone).not.toBe(plain);
    const more = withoutIds(await save((engine, cell) => engine.insertRow(cell(2, 0), 'below')));
    expect(more.match(/<w:tr[ >]/g)).toHaveLength(plain.match(/<w:tr[ >]/g)!.length + 1);
    expect(more.replace(NEW_ROW, '')).toBe(plain);
    expect(await save((engine, cell) => engine.insertColumn(cell(0, 0), 'right'))).toContain('w:left="2880"');
  }
}, TIMEOUT);

test('a table that lacks a grid takes the new one inside it', async () => {
  const controlled = `<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr><w:sdtContent>${row(cell(text('a0')) + cell(text('a1')))}</w:sdtContent></w:sdt>`;
  for (const properties of ['', '<w:tblPr><w:jc w:val="center"/></w:tblPr>']) {
    const saved = await edited(`<w:tbl>${properties}${controlled}</w:tbl>${text('After')}`, 'a0', (engine, cell) => engine.insertColumn(cell(0, 1), 'right'));
    expect(saved).toMatch(/<w:tbl>(<w:tblPr>.*?<\/w:tblPr>|<w:tblPr\/>)?<w:tblGrid>.*?<\/w:tblGrid>.*<w:tr[ >]/);
    expect(saved.match(/<w:tblGrid/g)).toHaveLength(1);
    expect(cellsOf(saved)).toHaveLength(3);
  }
  const bare = await edited(`<w:tbl>${row(cell(text('a0')) + cell(text('a1')))}</w:tbl>${text('After')}`, 'a0', (engine, cell) => {
    engine.setColumnWidth(cell(0, 0), 4000);
    return engine.setTableProperties(cell(0, 0), { width: 5000, widthType: 'dxa' });
  });
  expect(bare).toMatch(/<w:tbl><w:tblPr>.*?<\/w:tblPr><w:tblGrid>.*?<\/w:tblGrid><w:tr[ >]/);
}, TIMEOUT);

test('cells merged into the one above follow the columns', async () => {
  const merged = (width: number, start: string, goesOn: string) => [
    sized(width, text(start), '<w:vMerge w:val="restart"/>'), sized(width, text(goesOn), '<w:vMerge/>'),
  ] as const;
  const [[a0, a1], [b0, b1]] = [merged(2000, 'a0', 'gone'), merged(2500, 'b0', 'kept')];
  const target = sheet([2000, 2500, 3000], row(a0 + b0 + sized(3000, text('c0'))), row(a1 + b1 + sized(3000, text('c1'))));
  const wider = await edited(target + text('After'), 'a0', (engine, cell) => engine.setColumnWidth(cell(0, 0), 4000));
  expect(wider.match(/<w:gridCol w:w="4000"\/>/g)).toHaveLength(1);
  expect(cellsOf(wider).map((xml) => /<w:tcW w:w="(\d+)"/.exec(xml)![1])).toEqual(['4000', '2500', '3000', '4000', '2500', '3000']);
  const narrower = await edited(target + text('After'), 'a0', (engine, cell) => engine.deleteColumn(first(cell)));
  expect(cellsOf(narrower)).toHaveLength(4);
  expect(narrower).not.toContain('gone');
  const pushed = await edited(target + text('After'), 'a0', (engine, cell) => engine.insertColumn(cell(0, 0), 'left'));
  const words = (xml: string) => cellsOf(xml).map((content) => (content.match(/<w:t>(.*?)<\/w:t>/) ?? ['', ''])[1]);
  expect(words(pushed)).toEqual(['', 'a0', 'b0', 'c0', '', 'gone', 'kept', 'c1']);
  const right = await edited(target + text('After'), 'a0', (engine, cell) => engine.insertColumn(cell(0, 2), 'right'));
  expect(words(right)).toEqual(['a0', 'b0', 'c0', '', 'gone', 'kept', 'c1', '']);
  const spanned = sheet([2000, 2500, 3000, 3000], row(a0 + b0 + sized(3000, text('c0')) + sized(3000, text('d0'))), row(a1 + b1 + sized(6000, text('cd'), '<w:gridSpan w:val="2"/>')));
  const swapped = await edited(spanned + text('After'), 'a0', (engine, cell) => {
    engine.deleteColumn(first(cell));
    return engine.insertColumn(cell(0, 1), 'right');
  });
  expect(words(swapped)).toEqual(['b0', 'c0', '', 'd0', 'kept', 'cd']);
}, TIMEOUT);

test('the look of a merged cell reaches every row of the merge', async () => {
  const own = '<w:tcBorders><w:bottom w:val="dashed" w:sz="4" w:space="0" w:color="111111"/></w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/>';
  const target = sheet([2000, 2000],
    row(sized(2000, text('a0'), `<w:vMerge w:val="restart"/>${own}`) + sized(2000, text('a1'))),
    ...['b1', 'c1'].map((value) => row(sized(2000, text(`under ${value}`), `<w:vMerge/>${own}`) + sized(2000, text(value)))),
    row(sized(2000, text('d0')) + sized(2000, text('d1'))));
  for (const [change, look] of [
    [(engine, cell) => engine.setCellBorders(first(cell), { bottom: { style: 'double', size: 12, color: { rgb: 'C00000' } } }), '<w:bottom w:val="double"'],
    [(engine, cell) => engine.setCellShading(first(cell), 'FFCC00'), 'w:fill="FFCC00"'],
  ] as Array<[Parameters<typeof edited>[2], string]>) {
    const cells = cellsOf(await edited(target + text('After'), 'a0', change));
    expect(cells.map((cell) => cell.includes(look))).toEqual([true, false, true, false, true, false, false, false]);
    expect([cells[2], cells[4]].map((cell) => cell!.match(/<w:t>(.*?)<\/w:t>/)?.[1])).toEqual(['under b1', 'under c1']);
    const inserted = cellsOf(await edited(target + text('After'), 'a0', (engine, cell) => engine.insertRow(cell(3, 0), 'below')));
    expect(inserted.slice(0, 8)).toEqual(cellsOf(target));
  }
}, TIMEOUT);

test('a field that reaches out of a table stays when the table keeps its cells', async () => {
  const target = sheet([2000, 2000], row(sized(2000, text('a0')) + sized(2000, paragraph(run('a1') + field('begin') + '<w:r><w:instrText xml:space="preserve"> QUOTE x </w:instrText></w:r>' + field('separate') + run('x')))));
  for (const change of [
    (engine: Arm['engine'], cell: Cell) => engine.setColumnWidth(cell(0, 0), 4000),
    (engine: Arm['engine'], cell: Cell) => engine.mergeCells({ anchor: cell(0, 0), head: cell(0, 1) }),
  ]) {
    const saved = await edited(text('Before') + TEXT_BOX + GUTTER + target + paragraph(field('end') + run('Behind')) + text('After'), 'a0', change, placesSections);
    expect(saved.match(/w:fldCharType="\w+"|QUOTE x/g)).toEqual(['w:fldCharType="begin"', 'QUOTE x', 'w:fldCharType="separate"', 'w:fldCharType="end"']);
    expect(saved).toContain('<w:pgMar w:left="2880"/><w:rtlGutter/>');
  }
}, TIMEOUT);

const code = (name: string) => field('begin') + `<w:r><w:instrText xml:space="preserve"> QUOTE ${name} </w:instrText></w:r>` + field('separate') + run(name);
test('a field does not take the end of another when a cell between them goes', async () => {
  const target = sheet([2000, 2000, 2000], row(sized(2000, paragraph(run('a0') + code('A'))) + sized(2000, paragraph(field('end') + code('B'))) + sized(2000, paragraph(run('tail') + field('end')))), row([0, 1, 2].map((at) => sized(2000, text(`last${at}`))).join('')));
  const saved = await edited(target + text('After'), 'last0', (engine, cell) => engine.deleteColumn({ anchor: cell(0, 1), head: cell(0, 1) }));
  expect(cellsOf(saved)).toHaveLength(4);
  expect(cellsOf(saved)[1]).toContain('tail');
  expect(cellsOf(saved)[1]).not.toContain('fldChar');
  const twoRows = sheet([2000, 2000], ...['a', 'b'].map((name) =>
    row(sized(2000, paragraph(run(`${name}0`) + code(name))) + sized(2000, paragraph(field('end') + run(`${name}1`))))), row(sized(2000, text('last0')) + sized(2000, text('last1'))));
  const nested = await edited(twoRows + text('After'), 'last0', (engine, cell) => engine.mergeCells({ anchor: cell(0, 0), head: cell(1, 0) }));
  for (const content of cellsOf(nested)) {
    expect(content.match(/w:fldCharType="begin"/g)?.length).toBe(content.match(/w:fldCharType="end"/g)?.length);
  }
}, TIMEOUT);

test('a table without a grid is written alone although a field crosses its cells', async () => {
  const target = sheet([2000, 2000, 2000], row(sized(2000, paragraph(run('a0') + code('A'))) + sized(2000, paragraph(field('end') + code('B'))) + sized(2000, paragraph(run('tail') + field('end')))), row([0, 1, 2].map((at) => sized(2000, text(`last${at}`))).join('')));
  const bare = await edited(target.replace(/<w:tblGrid>.*?<\/w:tblGrid>/, '') + text('After'), 'last0', (engine, cell) => engine.setColumnWidth(cell(0, 0), 4000));
  expect(cellsOf(bare).join('').match(/w:fldCharType="\w+"/g)).toEqual(cellsOf(target).join('').match(/w:fldCharType="\w+"/g));
  expect(bare).toContain(text('After'));
}, TIMEOUT);

test('a field that crosses its cells ends in the cell that a merge leaves', async () => {
  const instruction = '<w:r><w:instrText xml:space="preserve"> QUOTE x </w:instrText></w:r>';
  const deleted = `<w:del w:id="1" w:author="Ada" w:date="2024-01-01T00:00:00Z">${field('begin')}<w:r><w:delInstrText xml:space="preserve"> QUOTE B </w:delInstrText></w:r>${field('separate')}</w:del>`;
  for (const [kept, dropped] of [[field('begin') + instruction, field('separate')], [code('A'), field('end') + deleted]] as const) {
    const saved = await edited(sheet([2000, 2000], row(sized(2000, paragraph(run('a0') + kept)) + sized(2000, paragraph(dropped)))) + paragraph(field('end') + run('Behind')),
      'a0', (engine, cell) => engine.mergeCells({ anchor: cell(0, 0), head: cell(0, 1) }));
    const [merged] = cellsOf(saved);
    expect(merged!.match(/w:fldCharType="begin"/g)?.length).toBe(merged!.match(/w:fldCharType="end"/g)?.length);
  }
}, TIMEOUT);

// The save wrote these tables with the whole document before table commands were spliced too.
test('fields that cross cells end in them when a table command moves the cells', async () => {
  const [cut, end] = [(name: string) => paragraph(run(name) + code(name)), (name: string) => paragraph(field('end') + run(name))];
  const columns = (rows: string[][]) => sheet([2000, 2000, 2000], ...[...rows, ['last0', 'last1', 'last2'].map(text)].map((cells) => row(cells.map((content) => sized(2000, content)).join(''))));
  const three = columns([[cut('a0'), end('a1'), text('a2')], [cut('b0'), end('b1'), text('b2')]]);
  const beside = sheet([2000, 2000, 2000],
    row(sized(2000, cut('a0'), '<w:vMerge w:val="restart"/>') + sized(2000, end('a1')) + sized(2000, cut('c0'), '<w:vMerge w:val="restart"/>')),
    row(sized(2000, '<w:p/>', '<w:vMerge/>') + sized(2000, end('b1')) + sized(2000, '<w:p/>', '<w:vMerge/>')), row([0, 1, 2].map((at) => sized(2000, text(`last${at}`))).join('')));
  const boxed = beside.replace(row([0, 1, 2].map((at) => sized(2000, text(`last${at}`))).join('')), [
    [cut('d0'), text('d1'), text('last0')], [paragraph(field('end') + code('E')) + TEXT_BOX, text('e1'), text('e2')], [end('f0'), text('f1'), text('f2')],
  ].map((cells) => row(cells.map((content) => sized(2000, content)).join(''))).join('')).replaceAll(field('end') + run('a1'), run('a1')).replaceAll(field('end') + run('b1'), run('b1')).replace(cut('a0'), text('a0')).replace(cut('c0'), text('c0'));
  const down = (engine: Arm['engine'], cell: Cell) => [0, 1].map((column) => engine.mergeCells({ anchor: cell(0, column), head: cell(1, column) }));
  for (const [target, change] of [
    [three, (engine, cell) => { down(engine, cell); return engine.deleteRow({ anchor: cell(1, 2), head: cell(1, 2) }); }],
    [three, (engine, cell) => { down(engine, cell); engine.splitCell(cell(0, 0), 2, 1); return engine.splitCell(cell(0, 1), 2, 1); }],
    [beside, (engine, cell) => engine.mergeCells({ anchor: cell(0, 0), head: cell(1, 1) })],
    [three, (engine, cell) => engine.insertColumn(cell(0, 0), 'right')],
    [boxed, (engine, cell) => engine.deleteRow({ anchor: cell(3, 0), head: cell(3, 0) })],
  ] as Array<[string, Parameters<typeof edited>[2]]>) {
    const cells = cellsOf(await edited(target + text('After'), 'last0', change));
    expect(cells.join('')).toContain('w:fldCharType="begin"');
    for (const content of cells) expect(content.match(/w:fldCharType="begin"/g)?.length).toBe(content.match(/w:fldCharType="end"/g)?.length);
  }
}, TIMEOUT);

test('a field that crosses cells stays when its table and one with merged cells each get a row', async () => {
  const crossed = row(sized(2000, paragraph(run('f0') + code('A'))) + sized(2000, paragraph(field('end') + run('f1'))));
  const plain = (name: string) => row(sized(2000, text(`${name}0`)) + sized(2000, text(`${name}1`)));
  const merged = sheet([2000, 2000], row(sized(2000, text('m0'), '<w:vMerge w:val="restart"/>') + sized(2000, text('m1'))),
    row(sized(2000, '<w:p/>', '<w:vMerge/>') + sized(2000, text('n1'))), plain('o'));
  const target = sheet([2000, 2000], crossed, plain('g'));
  const below = (at: number) => (engine: Arm['engine'], cell: Cell) => engine.insertRow(cell(at, 0), 'below');
  for (const both of [false, true]) {
    const arm = await openCommandEngine([], { bodyXml: merged + text('Between') + target + text('After') });
    if (both) at(below(2))(arm, 'm0');
    at(below(1))(arm, 'g0');
    const saved = await save(arm);
    expect(cellsOf(documentXml(saved))).toHaveLength(both ? 14 : 12);
    expect(documentXml(saved)).toContain(crossed);
  }
}, TIMEOUT);

/** Opens a document whose comments 2 and 3 are whole: their text stands in the comments part. */
async function openCommented(bodyXml: string): Promise<Arm> {
  const parts = unzipContainer((await openCommandEngine([], { bodyXml })).bytes);
  const [type, relation] = ['application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'];
  const added = (path: string, close: string, xml: string) => new TextEncoder().encode(new TextDecoder().decode(parts[path]).replace(close, xml + close));
  return openCommandEngine([], { bytes: new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
    ...parts,
    '[Content_Types].xml': added('[Content_Types].xml', '</Types>', `<Override PartName="/word/comments.xml" ContentType="${type}"/>`),
    'word/_rels/document.xml.rels': added('word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="rIdNotes" Type="${relation}" Target="comments.xml"/>`),
    'word/comments.xml': new TextEncoder().encode(`<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${[2, 3].map((id) => `<w:comment w:id="${id}" w:author="Ada">${text('Note')}</w:comment>`).join('')}</w:comments>`),
  })))) });
}
const [START, END, REFERENCE] = ['<w:commentRangeStart w:id="2"/>', '<w:commentRangeEnd w:id="2"/>', '<w:r><w:commentReference w:id="2"/></w:r>'];
const marksOf = (xml: string) => xml.match(/<w:comment\w+ w:id="2"\/>/g);

test('a comment that goes on keeps its reference when what holds it goes beside a table command', async () => {
  const target = (inside: string) => sheet([2000, 2000], row(sized(2000, paragraph(inside + run('a0'))) + sized(2000, text('a1'))));
  const removeColumn = (engine: Arm['engine'], cell: Cell) => engine.deleteColumn(first(cell));
  const removeNoted = (engine: Arm['engine'], cell: Cell) => {
    const all = engine.paragraphs('body'), noted = all.findIndex((entry) => entry.text.includes('Noted'));
    const end = (entry: (typeof all)[number]) => ({ paraId: entry.paraId, offset: entry.text.length });
    engine.deleteRange({ story: 'body', start: end(all[noted - 1]!), end: end(all[noted]!) });
    return engine.insertColumn(cell(0, 0), 'right');
  };
  const gone = paragraph(REFERENCE + run('Noted'));
  const besideAnother = (START + text('Other') + END + paragraph(REFERENCE + run('of it'))).replaceAll('w:id="2"', 'w:id="3"');
  for (const [before, table, behind, change] of [
    ['', target(START), END + text('Next') + gone, removeNoted],
    [besideAnother, target(REFERENCE), paragraph(START + run('Range') + END), removeColumn],
    [besideAnother + paragraph(START + run('Range')), target(END + REFERENCE), '', removeColumn],
    ['', target(''), START + text('Range') + END + text('Next') + gone, removeNoted],
  ] as const) {
    const arm = await openCommented(before + table + behind + text('After'));
    at(change)(arm, 'a0');
    const saved = documentXml(await save(arm));
    expect(cellsOf(saved)).toHaveLength(change === removeColumn ? 1 : 3);
    // The engine does not load a range between paragraphs, so that comment goes as a whole.
    if (behind.startsWith(START)) expect(marksOf(saved)).toBeNull();
    else expect(marksOf(saved)).toContain(REFERENCE.slice(5, -6));
  }
}, TIMEOUT);
