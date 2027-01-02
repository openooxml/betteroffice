import { afterEach, expect, test } from 'bun:test';
import { assertBookmarkInvariant } from '../docx/__testSupport__/bookmarkInvariant';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { DirtyProjectionStories } from './editorSave';
import { preflightDocxCommand } from './residentCommandActions';
import { projectDocxEditState } from './residentCommandEditState';
import type { DocxCommandHooksEnvironment } from './residentCommandProtocol';
import {
  TIMEOUT, closeCommandEngines, command, context, execute, openCommandEngine, selection, type OpenedCommandArm,
} from './residentCommandTestSupport';
import { saveResidentDocument, type ResidentSaveRecord } from './residentSave';
import { wrapOpenedEditSession } from './yrsSessionFacade';
import { tableAnchors, type TablePayload } from './storyPlainText';

afterEach(closeCommandEngines);

const start = (id: number) => `<w:bookmarkStart w:id="${id}" w:name="Mark${id}"/>`;
const end = (id: number) => `<w:bookmarkEnd w:id="${id}"/>`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (text: string) => `<w:p>${run(text)}</w:p>`;
const cell = (text: string, properties = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${properties}</w:tcPr>${paragraph(text)}</w:tc>`;
const table = (rows: string, properties = '') => `<w:tbl><w:tblPr>${properties}<w:tblW w:w="4000" w:type="dxa"/></w:tblPr>`
  + `<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const plain = `<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('H')}${cell('I')}</w:tr>`
  + ['AB', 'CD', 'EF'].map(([left, right]) => `<w:tr>${cell(left!)}${cell(right!)}</w:tr>`).join('');
const fieldMark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const inField = `<w:p>${fieldMark('begin')}<w:r><w:instrText>0</w:instrText></w:r>${fieldMark('separate')}</w:p>`
  + `${table(plain)}<w:p>${fieldMark('end')}</w:p>`;
const around = (body: string) => paragraph('Before') + body + paragraph('After');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function docx(body: string): Uint8Array {
  const type = (name: string) => `application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
    '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
      + `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${type('document.main')}"/>`
      + `<Override PartName="/word/comments.xml" ContentType="${type('comments')}"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}/comments" Target="comments.xml"/></Relationships>`,
    'word/comments.xml': `<w:comments xmlns:w="${W}"><w:comment w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${paragraph('Note')}</w:comment></w:comments>`,
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  }).map(([name, xml]) => [name, toBytes(xml)]))));
}

type Arm = OpenedCommandArm & { bytes: Uint8Array };

async function open(bytes: Uint8Array): Promise<Arm> {
  return Object.assign(await openCommandEngine([], { bytes }), { bytes });
}

/** Puts the caret in the cell that starts with `text`. */
function caret(arm: Arm, text: string): void {
  const story = arm.engine.geometryReader.storyIds()
    .find((id) => id.includes(':t') && arm.engine.paragraphs(id)[0]?.text === text)!;
  const { paraId } = arm.engine.paragraphs(story)[0]!;
  execute(arm, command(arm, 'select', { selection: selection(paraId, 0, 0, story) }));
}

function split(arm: Arm, text: string) {
  caret(arm, text);
  return execute(arm, command(arm, 'splitTable', {}));
}

/** The body as text, each table as its rows of `text:rowspan`. */
function body(arm: Arm): string[] {
  let index = 0;
  return arm.engine.geometryReader.storySegments('body').flatMap((segment) => {
    if (segment.kind === 'text') return [segment.text];
    if (segment.kind === 'pilcrow') return ['¶'];
    const { anchors } = tableAnchors(arm.engine.tablePayload('body', index++) as unknown as TablePayload);
    return [...new Set(anchors.map(({ row }) => row))].map((row) => anchors.filter((at) => at.row === row)
      .map((at) => `${arm.engine.paragraphs(at.story)[0]!.text}:${at.rowspan}`).join(' '));
  });
}

/** Saves the way the document worker does, over what `record` keeps of earlier saves. */
async function save(arm: Arm, record: ResidentSaveRecord = { full: true }): Promise<Uint8Array> {
  const dirty = new DirtyProjectionStories();
  dirty.add('body');
  const { host } = wrapOpenedEditSession(arm.native, 8101, arm.bytes, arm.hostJson!);
  return new Uint8Array(await saveResidentDocument(
    arm.native, 8101, arm.bytes, arm.hostJson!, undefined, host.document.package.document.comments ?? [], record, dirty));
}

const xmlOf = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
/** The body, with one spelling for an empty paragraph. */
const contentOf = (bytes: Uint8Array) => xmlOf(bytes).replace(/^.*<w:body>/s, '').replaceAll('<w:p></w:p>', '<w:p/>');

function expectOrder(xml: string, fragments: readonly string[]): void {
  let offset = 0;
  for (const fragment of fragments) {
    const at = xml.indexOf(fragment, offset);
    expect(at, `${fragment} in ${xml}`).toBeGreaterThanOrEqual(0);
    offset = at + fragment.length;
  }
}

test('a split starts a second table at the selected row and undoes in one step', async () => {
  const arm = await open(docx(around(table(plain))));
  const before = body(arm);
  const applied = split(arm, 'D');
  expect(applied.status).toBe('applied');
  const halves = ['Before', '¶', 'H:1 I:1', 'A:1 B:1', '¶', 'C:1 D:1', 'E:1 F:1', 'After', '¶'];
  expect(body(arm)).toEqual(halves);
  expect(applied.selection!.focus).toMatchObject({ story: 'body', paraId: arm.engine.paragraphs('body')[1]!.paraId, offset: 0 });
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(body(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(body(arm)).toEqual(halves);

  const at = (row: number) => ({ story: 'body', tableIndex: 1, row, column: 0 });
  caret(arm, 'E');
  arm.engine.setCellSelection({ anchor: at(1), head: { ...at(1), column: 1 } });
  expect(execute(arm, command(arm, 'splitTable', {})).status).toBe('applied');
  expect(execute(arm, command(arm, 'insertText', { text: 'Between' })).status).toBe('applied');
  expect(body(arm)).toEqual([...halves.slice(0, 6), 'Between', '¶', 'E:1 F:1', 'After', '¶']);
}, TIMEOUT);

test('a split at the first row makes room above the table', async () => {
  const arm = await open(docx(table(plain) + paragraph('After')));
  expect(split(arm, 'I').status).toBe('applied');
  expect(execute(arm, command(arm, 'insertText', { text: 'Title' })).status).toBe('applied');
  expect(body(arm).slice(0, 3)).toEqual(['Title', '¶', 'H:1 I:1']);
}, TIMEOUT);

test('a table that cannot be split safely stays as it is and says why', async () => {
  const wrapped = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="page" w:tblpY="900"/>';
  const covered = (content: string) => table(`<w:tr>${cell('A', '<w:vMerge w:val="restart"/>')}${cell('B')}</w:tr>`
    + `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p>${content}</w:p></w:tc>${cell('C')}</w:tr>`);
  const nest = (inner: string) => table(`<w:tr>${cell('C')}${cell('D').replace('</w:tc>', `${table(inner)}<w:p/></w:tc>`)}</w:tr><w:tr>${cell('E')}${cell('F')}</w:tr>`);
  const inside = (content: string) => nest(covered(content).match(/<w:tr>.*<\/w:tr>/)![0].replaceAll('>C<', '>G<'));
  for (const [xml, reason] of [
    [inside(run('hidden')), 'hidden-content'], [inside(start(1) + end(1)), 'hidden-content'], [inside(''), undefined], [nest(plain.replaceAll('>C<', '>G<')), undefined],
    [table(plain, wrapped), 'floating-table'], [inField, 'field-result-table'], [table(plain), undefined],
    [covered(run('hidden')), 'hidden-content'], [covered(start(1) + end(1)), 'hidden-content'],
    [covered('<w:r><w:commentReference w:id="7"/></w:r>'), 'hidden-content'], [covered(''), undefined], [covered(run('')), undefined],
  ] as const) {
    const source = docx(around(xml));
    const arm = await open(source);
    caret(arm, 'C');
    const context = projectDocxEditState(arm.engine, arm.state).tableContext;
    expect(context!.splitTableRefusal).toBe(reason);
    const vector = arm.engine.encodeStateVector();
    const suggesting = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
    expect(execute(arm, command(arm, 'splitTable', { suggesting }))).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
    if (reason) expect(execute(arm, command(arm, 'splitTable', {}))).toMatchObject({ status: 'refused', reason });
    expect(arm.engine.encodeStateVector()).toEqual(vector);
  }
}, TIMEOUT);

test('a shared document refuses the split', async () => {
  const arm = await open(docx(around(table(plain))));
  caret(arm, 'C');
  const intent = command(arm, 'splitTable', {});
  const shared = { collaboration: {} } as unknown as DocxCommandHooksEnvironment;
  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent), shared))
    .toMatchObject({ status: 'refused', reason: 'unsupported-collaboration' });
  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent))).toMatchObject({ status: 'ready' });
}, TIMEOUT);

test('saving keeps the properties, merged cells and separating paragraph of both halves', async () => {
  const merged = `<w:tr><w:trPr><w:tblHeader/></w:trPr>${cell('H')}${cell('I')}</w:tr>`
    + `<w:tr>${cell('A', '<w:vMerge w:val="restart"/>')}${cell('B')}</w:tr>`
    + ['D', 'F'].map((text) => `<w:tr>${cell('', '<w:vMerge/>')}${cell(text)}</w:tr>`).join('');
  const arm = await open(docx(around(table(merged, '<w:tblStyle w:val="TableGrid"/>'))));
  expect(split(arm, 'D').status).toBe('applied');
  const saved = await save(arm);
  const halves = xmlOf(saved).split('<w:tbl>').slice(1);
  expect(halves).toHaveLength(2);
  for (const half of halves) {
    expect(half).toMatch(/^<w:tblPr><w:tblStyle w:val="TableGrid"\/><w:tblW w:w="4000" w:type="dxa"\/>/);
    expect(half.match(/<w:gridCol w:w="2000"\/>/g)).toHaveLength(2);
  }
  expect(halves.map((half) => half.includes('<w:tblHeader/>'))).toEqual([true, false]);
  expect(halves[0]).toMatch(/<\/w:tbl><w:p[ />]/);
  const reopened = await open(saved);
  const expected = ['Before', '¶', 'H:1 I:1', 'A:1 B:1', '¶', ':2 D:1', 'F:1', 'After', '¶'];
  expect(body(reopened)).toEqual(expected);
  expect(contentOf(await save(reopened))).toBe(contentOf(saved));
}, TIMEOUT);

test('each cell of a split merge keeps the borders it has in the file', async () => {
  const bottom = (color: string) => `<w:tcBorders><w:bottom w:val="single" w:sz="12" w:color="${color}"/></w:tcBorders>`;
  const colors = ['FF0000', '00AA00', '0000FF'];
  const source = docx(around(table(['B', 'C', 'D'].map((text, index) =>
    `<w:tr>${cell(index === 0 ? 'A' : '', `<w:vMerge${index === 0 ? ' w:val="restart"' : ''}/>${bottom(colors[index]!)}`)}${cell(text)}</w:tr>`).join(''))));
  const bordersOf = (saved: Uint8Array) => [...xmlOf(saved).matchAll(/<w:tc>.*?<\/w:tc>/gs)].map(([xml]) => xml.match(/w:bottom[^>]*w:color="(\w+)"/)?.[1])
    .filter((color) => color !== undefined);
  const mergesOf = (saved: Uint8Array) => [...xmlOf(saved).matchAll(/<w:vMerge[^>]*>/g)].map(([xml]) => xml.includes('restart'));
  for (const [rows, merges] of [[['C'], [true, false]], [['D'], [true, false]], [['C', 'D'], []]] as const) {
    const arm = await open(source);
    const record: ResidentSaveRecord = { full: true };
    for (const row of rows) expect(split(arm, row).status).toBe('applied');
    const saved = await save(arm, record);
    expect(bordersOf(saved)).toEqual(colors);
    expect(mergesOf(saved)).toEqual([...merges]);
    expect(contentOf(await save(arm, record))).toBe(contentOf(saved));
    const reopened = await open(saved);
    expect(contentOf(await save(reopened))).toBe(contentOf(saved));
    for (const _ of rows) execute(arm, command(arm, 'undo', {}));
    expect(bordersOf(await save(arm, record))).toEqual(colors);
  }
}, TIMEOUT);

/** The columns that the tracked change of a grid had before. */
const changedWidths = (xml: string): number[] =>
  [...(/<w:tblGridChange.*?<\/w:tblGridChange>/s.exec(xml)?.[0] ?? '').matchAll(/<w:gridCol w:w="(\d+)"/g)].map(([, width]) => Number(width));
/** The ids of the tracked changes in the body, in order. */
const revisionIds = (saved: Uint8Array): number[] =>
  [...xmlOf(saved).matchAll(/<w:(?:ins|del|\w+Change)\b[^>]*? w:id="(\d+)"/g)].map(([, id]) => Number(id));

test('each half of a split table has changes with ids of their own', async () => {
  const by = (id: number) => `w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
  const grid = '<w:tblGridChange w:id="9"><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="2500"/></w:tblGrid></w:tblGridChange>';
  const source = docx(around(table(plain, `<w:tblPrChange ${by(5)}><w:tblPr><w:jc w:val="center"/></w:tblPr></w:tblPrChange>`)
    .replace(/(<w:tblPrChange.*?<\/w:tblPrChange>)(<w:tblW[^>]*>)/, '$2$1').replace('</w:tblGrid><w:tr>', `${grid}</w:tblGrid><w:tr>`)));
  const unique = (saved: Uint8Array, count: number) => {
    const ids = revisionIds(saved);
    expect(ids).toHaveLength(count);
    expect(new Set(ids).size).toBe(count);
    expect(xmlOf(saved).split('<w:tbl>').slice(1).map(changedWidths)).toEqual(Array.from({ length: count >> 1 }, () => [1500, 2500]));
  };
  for (const order of ['EC', 'CE']) {
    const arm = await open(source);
    const record: ResidentSaveRecord = { full: true };
    unique(await save(arm, record), 2);
    expect(split(arm, order[0]!).status).toBe('applied');
    const once = await save(arm, record);
    unique(once, 4);
    expect(revisionIds(once).slice(0, 2).sort()).toEqual([5, 9]);
    expect(split(arm, order[1]!).status).toBe('applied');
    const twice = await save(arm, record);
    unique(twice, 6);
    expect(contentOf(await save(arm))).toBe(contentOf(twice));
    execute(arm, command(arm, 'undo', {}));
    unique(await save(arm, record), 4);

    const reopened = await open(once);
    expect(split(reopened, order[1]!).status).toBe('applied');
    unique(await save(reopened), 6);

    const first = arm.engine.paragraphs('body')[0]!;
    execute(arm, command(arm, 'select', { selection: selection(first.paraId, 0, 0, 'body') }));
    expect(execute(arm, command(arm, 'insertText', { text: 'New', suggesting: { name: 'Ada', date: '2026-01-01T00:00:00Z' } })).status).toBe('applied');
    const ids = revisionIds(await save(arm, record));
    expect([ids.length, new Set(ids).size]).toEqual([5, 5]);
  }
}, TIMEOUT);

test('a split keeps row exceptions and grid changes whatever prefix names them', async () => {
  const change = (w: string, date: string) => `<${w}:tblPrEx><${w}:shd ${w}:val="clear" ${w}:fill="11CC99"/><${w}:tblPrExChange ${w}:id="4" ${w}:author="Ada" ${date}>`
    + `<${w}:tblPrEx><${w}:jc ${w}:val="center"/></${w}:tblPrEx></${w}:tblPrExChange></${w}:tblPrEx>`;
  const grid = (w: string) => `<${w}:tblGridChange ${w}:id="9"><${w}:tblGrid><${w}:gridCol ${w}:w="1500"/><${w}:gridCol ${w}:w="2500"/></${w}:tblGrid></${w}:tblGridChange>`;
  const utc = 'w16du:dateUtc="2026-03-01T10:00:00Z"';
  for (const [w, date] of [['w', utc], ['q', utc], ['q', 'q:date="2026-03-01T10:00:00Z"']] as const) {
    const body = around(table(plain).replace('</w:tblGrid>', `${grid(w)}</w:tblGrid>`).replace(`<w:tr>${cell('E')}`, `<w:tr>${change(w, date)}${cell('E')}`));
    const parts = new Map(Object.entries(unzipContainer(docx(body))));
    parts.set('word/document.xml', toBytes(xmlOf(docx(body)).replace('<w:document ', `<w:document xmlns:q="${W}" `
      + 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" mc:Ignorable="w16du" ')));
    const arm = await open(new Uint8Array(rezipPartsToArrayBuffer(parts)));
    expect(split(arm, 'C').status).toBe('applied');
    const saved = await save(arm);
    for (const bytes of [saved, await save(await open(saved))]) {
      const [, upper, lower] = xmlOf(bytes).split('<w:tbl>');
      expect([changedWidths(upper!), changedWidths(lower!)]).toEqual([[1500, 2500], [1500, 2500]]);
      expect(lower).toMatch(/<w:tblPrEx[ >][^]*<w:shd [^>]*11CC99[^]*<w:tblPrExChange [^>]*2026-03-01T10:00:00Z[^]*<w:jc w:val="center"\/>/);
      expect(lower!.includes('w16du:dateUtc=')).toBe(date === utc);
      expect(revisionIds(bytes)).toEqual([9, 10, 4]);
    }
  }
}, TIMEOUT);

test('a split keeps the exceptions of each row and the tracked change of the grid', async () => {
  const revision = (id: number) => `w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"`;
  const grid = '<w:tblGridChange w:id="9"><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="2500"/></w:tblGrid></w:tblGridChange>';
  const exceptions = [
    '<w:tblPrEx><w:shd w:val="clear" w:fill="11CC99"/><w:tblCellMar><w:left w:w="640" w:type="dxa"/></w:tblCellMar></w:tblPrEx>',
    `<w:tblPrEx><w:tblPrExChange ${revision(4)}><w:tblPrEx><w:jc w:val="center"/></w:tblPrEx></w:tblPrExChange></w:tblPrEx>`,
  ];
  const rows = ['', exceptions[0], exceptions[1]].map((own, index) => `<w:tr>${own}${cell('ACE'[index]!)}${cell('BDF'[index]!)}</w:tr>`);
  const source = docx(around(table(rows.join('')).replace('</w:tblGrid>', `${grid}</w:tblGrid>`)));
  const arm = await open(source);
  const record: ResidentSaveRecord = { full: true };
  expect(split(arm, 'E').status).toBe('applied');
  const saved = await save(arm, record);
  const halves = xmlOf(saved).split('<w:tbl>').slice(1);
  expect(halves.map((half) => changedWidths(half))).toEqual([[1500, 2500], [1500, 2500]]);
  expect(revisionIds(saved)).toEqual([9, 10, 4]);
  expect(halves.map((half) => exceptions.map((own) => half.split(own).length - 1))).toEqual([[1, 0], [0, 1]]);
  expect(contentOf(await save(arm, record))).toBe(contentOf(saved));
  expect(contentOf(await save(await open(saved)))).toBe(contentOf(saved));

  caret(arm, 'C');
  expect(execute(arm, command(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  expect(split(arm, 'C').status).toBe('applied');
  const again = xmlOf(await save(arm, record));
  expect(again.match(/<w:tr[ >]/g)).toHaveLength(4);
  expect(exceptions.map((own) => again.split(own).length - 1)).toEqual([1, 1]);
}, TIMEOUT);

test('the cell that continues a split merge keeps the paragraph format of the file', async () => {
  const center = '<w:pPr><w:spacing w:after="120"/><w:jc w:val="center"/><w:rPr><w:b/><w:color w:val="008000"/></w:rPr></w:pPr>';
  const merged = (text: string, properties: string, format = '') => cell(text, properties).replace('<w:p>', `<w:p>${format}`);
  const rows = [
    [merged('A', '<w:vMerge w:val="restart"/>'), 'B'], [merged('', '<w:vMerge/>', center), 'D'], [merged('', '<w:vMerge/>'), 'F'],
  ].map(([left, right]) => `<w:tr>${left}${cell(right!)}</w:tr>`).join('');
  const arm = await open(docx(around(table(rows))));
  caret(arm, 'B');
  expect(execute(arm, command(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  expect(split(arm, 'D').status).toBe('applied');
  const payload = arm.engine.tablePayload('body', 1) as unknown as TablePayload;
  const { story } = tableAnchors(payload).anchors[0]!;
  const { paraId } = arm.engine.paragraphs(story)[0]!;
  execute(arm, command(arm, 'select', { selection: selection(paraId, 0, 0, story) }));
  expect(execute(arm, command(arm, 'insertText', { text: 'Typed' })).status).toBe('applied');
  const saved = await save(arm);
  const lower = xmlOf(saved).split('<w:tbl>')[2]!;
  const own = lower.match(/<w:p[ >].*?<\/w:p>/s)![0];
  expect(own).toContain('>Typed<');
  for (const property of ['<w:spacing w:after="120"/>', '<w:jc w:val="center"/>', '<w:color w:val="008000"/>']) expect(own).toContain(property);
  expect(contentOf(await save(await open(saved)))).toBe(contentOf(saved));
}, TIMEOUT);

test('a split below a merged cell keeps the empty paragraphs it covers', async () => {
  const format = '<w:pPr><w:spacing w:after="120"/><w:jc w:val="right"/><w:rPr><w:b/><w:color w:val="008000"/></w:rPr></w:pPr>';
  const covered = `<w:p>${format}<w:r><w:rPr><w:i/></w:rPr><w:t></w:t></w:r></w:p><w:p>${format.replace('right', 'left')}<w:r/></w:p>`;
  const rows = `<w:tr>${cell('A', '<w:vMerge w:val="restart"/>')}${cell('B')}</w:tr>`
    + `<w:tr>${cell('', '<w:vMerge/>').replace(paragraph(''), covered)}${cell('D')}</w:tr><w:tr>${cell('E')}${cell('F')}</w:tr>`;
  const arm = await open(docx(around(table(rows))));
  expect(split(arm, 'E').status).toBe('applied');
  const saved = await save(arm);
  const upper = xmlOf(saved).split('<w:tbl>')[1]!;
  expect(upper.match(/<w:spacing w:after="120"\/>/g)).toHaveLength(2);
  expect(upper.match(/<w:color w:val="008000"\/>/g)).toHaveLength(2);
  expect([...upper.matchAll(/<w:jc w:val="(\w+)"/g)].map(([, side]) => side)).toEqual(['right', 'left']);
  expect(contentOf(await save(await open(saved)))).toBe(contentOf(saved));
}, TIMEOUT);

test('a bookmark around the rows is saved once when one half has only new rows', async () => {
  const source = docx(around(table(`${start(1)}${plain}${end(1)}`)));
  for (const side of ['above', 'below'] as const) {
    const arm = await open(source);
    const record: ResidentSaveRecord = { full: true };
    caret(arm, side === 'above' ? 'H' : 'E');
    expect(execute(arm, command(arm, 'insertTableRow', { side })).status).toBe('applied');
    const row = side === 'above' ? 1 : 4;
    const payload = arm.engine.tablePayload('body', 0) as unknown as TablePayload;
    const story = tableAnchors(payload).anchors.find((at) => at.row === row)!.story;
    const { paraId } = arm.engine.paragraphs(story)[0]!;
    execute(arm, command(arm, 'select', { selection: selection(paraId, 0, 0, story) }));
    expect(execute(arm, command(arm, 'splitTable', {})).status).toBe('applied');
    for (let time = 0; time < 2; time += 1) {
      const saved = await save(arm, record);
      assertBookmarkInvariant(source, saved);
      expect([xmlOf(saved).split(start(1)).length, xmlOf(saved).split(end(1)).length]).toEqual([2, 2]);
    }
  }
}, TIMEOUT);

test('bookmarks and comments across a split are saved once and in place', async () => {
  const comment = (text: string, mark: string) => cell(text).replace(run(text), mark.replace('*', run(text)));
  const reference = '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>';
  const rows = `${start(1)}<w:tr>${start(3)}${comment('A', '<w:commentRangeStart w:id="7"/>*')}${end(3)}${cell('B')}</w:tr>${start(2)}`
    + `<w:tr>${cell('C')}${start(4)}${cell('D')}${end(4)}</w:tr>${end(2)}`
    + `<w:tr>${cell('E')}${comment('F', `*${reference}`)}</w:tr>${end(1)}`;
  const source = docx(`${paragraph('Before')}${start(5)}${table(rows)}${end(5)}${paragraph('After')}`);
  const arm = await open(source);
  const record: ResidentSaveRecord = { full: true };
  const untouched = contentOf(await save(arm));
  const order = [
    '>Before<', start(5), '<w:tbl>', start(1), '<w:tr>', start(3), '<w:commentRangeStart w:id="7"/>', '>A<', end(3), '>B<', start(2),
    '>C<', start(4), '>D<', end(4), '</w:tbl>', '<w:p', '<w:tbl>', end(2), '<w:tr>', '>E<', '>F<', '<w:commentRangeEnd w:id="7"/>', end(1),
    '</w:tbl>', end(5), '>After<',
  ];
  const expectSaved = (saved: Uint8Array) => {
    assertBookmarkInvariant(source, saved);
    const xml = xmlOf(saved);
    expectOrder(xml, order);
    for (const id of [1, 2, 3, 4, 5]) expect([xml.split(start(id)).length, xml.split(end(id)).length]).toEqual([2, 2]);
    expect(xml.split('<w:commentRangeStart')).toHaveLength(2);
    expect(xml.split('<w:commentRangeEnd')).toHaveLength(2);
    return xml;
  };
  expect(split(arm, 'E').status).toBe('applied');
  const saved = await save(arm, record);
  const first = expectSaved(saved);
  // The next save starts from the split document rather than the opened one.
  expect(expectSaved(await save(arm, record))).toBe(first);
  const reopened = await open(saved);
  expect(expectSaved(await save(reopened))).toBe(first);

  execute(arm, command(arm, 'undo', {}));
  expect(contentOf(await save(arm, record))).toBe(untouched);
  expect(split(arm, 'C').status).toBe('applied');
  expect(split(arm, 'E').status).toBe('applied');
  assertBookmarkInvariant(source, await save(arm, record));
  caret(arm, 'E');
  expect(execute(arm, command(arm, 'deleteTable', {})).status).toBe('applied');
  assertBookmarkInvariant(source, await save(arm, record));
}, TIMEOUT);
