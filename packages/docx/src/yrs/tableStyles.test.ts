import { afterEach, expect, test } from 'bun:test';
import { rezipContainer, unzipContainer } from '../docx/wasm';
import { createYrsSession, saveYrsDocx, type YrsCellBorders } from './index';
import { TIMEOUT, closeCommandEngines, context as commandContext, execute, openCommandEngine, selection } from './residentCommandTestSupport';
import { preflightDocxCommand } from './residentCommandActions';
import { projectDocxEditState } from './residentCommandEditState';
import type { DocxCommandEnvelope, DocxCommandHooksEnvironment, DocxCommandIntent } from './residentCommandProtocol';
import type { TablePayload } from './storyPlainText';
import { isBuiltinTableStyle } from './tableStyleOptions';
import { withStyle } from './tableStyleSave';
import { decodeDocxHostJson } from './yrsSessionFacade';

type Arm = Awaited<ReturnType<typeof openCommandEngine>>;

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr>${paragraph(text)}</w:tc>`;
const table = (rows: string[], properties = '') => `<w:tbl>${properties}<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(2)}</w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
const PLAIN = [cell('A') + cell('B'), cell('C') + cell('D')];

/** `Bands` has a header row, shaded odd bands and a red line between the columns. */
const BANDS = `<w:styles ${W}><w:style w:type="table" w:styleId="Bands"><w:name w:val="Bands"/>` +
  '<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblBorders><w:insideV w:val="single" w:sz="8" w:color="FF0000"/></w:tblBorders></w:tblPr>' +
  [['firstRow', '4472C4'], ['band1Horz', 'D9E2F3']].map(([type, fill]) =>
    `<w:tblStylePr w:type="${type}"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr></w:tblStylePr>`).join('') + '</w:style></w:styles>';

function send(arm: Arm, kind: string, payload: Record<string, unknown>) {
  arm.seq += 1;
  return execute(arm, { session: 'd1-worker', incarnation: 1, seq: arm.seq, basis: { epoch: 1, version: arm.version }, kind, payload } as unknown as DocxCommandEnvelope);
}

const patch = (arm: Arm, properties: Record<string, unknown>) => send(arm, 'setTableProperties', { op: 'patch', patch: properties });
const context = (arm: Arm) => projectDocxEditState(arm.engine, arm.state).tableContext!;
const payload = (arm: Arm) => arm.engine.tablePayload('body', 0) as unknown as TablePayload;

function enter(arm: Arm, text: string): void {
  const story = arm.engine.geometryReader.storyIds().find((id) => id.includes(':t') && arm.engine.paragraphs(id)[0]?.text === text)!;
  expect(send(arm, 'select', { selection: selection(arm.engine.paragraphs(story)[0]!.paraId, 0, 0, story) }).status).toBe('noop');
}

async function open(rows: string[], stylesXml: string, styleId?: string): Promise<Arm> {
  const properties = styleId && `<w:tblPr><w:tblStyle w:val="${styleId}"/><w:tblLook w:val="0420"/></w:tblPr>`;
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + table(rows, properties) + paragraph('After'), stylesXml });
  enter(arm, 'A');
  return arm;
}

async function save(arm: Arm) {
  const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const part = (name: string) => new TextDecoder().decode(unzipContainer(bytes)[`word/${name}.xml`]);
  return { bytes, styles: part('styles'), table: part('document').match(/<w:tbl>.*<\/w:tbl>/s)![0] };
}

async function reopen(bytes: Uint8Array): Promise<Arm> {
  const arm = await openCommandEngine([], { bytes });
  enter(arm, 'A');
  return arm;
}

afterEach(closeCommandEngines);

test('a_built_in_style_is_defined_in_the_saved_file_and_shows_the_same_there', async () => {
  const stylesXml = `<w:styles ${W}><w:style w:type="table" w:default="1" w:styleId="NormaleTabelle"><w:name w:val="Normal Table"/></w:style>` +
    '<w:style w:type="table" w:styleId="Tabellenraster"><w:name w:val="Table Grid"/><w:basedOn w:val="NormaleTabelle"/></w:style></w:styles>';
  const line = '<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="FF0000"/></w:tcBorders>';
  const arm = await open([cell('A', line) + cell('B'), cell('C') + cell('D')], stylesXml);
  const before = JSON.stringify(payload(arm));

  expect(patch(arm, { styleId: 'GridTable4-Accent1' }).status).toBe('applied');
  expect(context(arm).tableStyleId).toBe('GridTable4-Accent1');
  const saved = await save(arm);
  expect(saved.styles.match(/<w:style [^>]*w:styleId="GridTable4-Accent1".*?<\/w:style>/s)![0])
    .toContain('<w:name w:val="Grid Table 4 Accent 1"/><w:basedOn w:val="NormaleTabelle"/>');
  expect(saved.table).toContain('<w:tblStyle w:val="GridTable4-Accent1"/>');
  expect(saved.table).not.toMatch(/tcBorders|w:shd/);

  const reopened = await reopen(saved.bytes);
  expect(context(reopened).tableStyleId).toBe('GridTable4-Accent1');
  expect(payload(reopened).rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: '4472C4' });
  expect(patch(reopened, { look: { lastRow: true } }).status).toBe('applied');
  const again = await save(reopened);
  expect(again.styles).toBe(saved.styles);
  expect(again.table).toContain('<w:tblStyle w:val="GridTable4-Accent1"/>');

  expect(send(arm, 'undo', {}).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect((await save(arm)).styles).toBe(stylesXml);
}, TIMEOUT);

test('a_built_in_style_of_another_id_in_the_file_is_used_and_clearing_removes_the_name', async () => {
  const stylesXml = BANDS.replace('</w:styles>', '<w:style w:type="table" w:styleId="Tabellenraster"><w:name w:val="Table Grid"/></w:style></w:styles>');
  const arm = await open(PLAIN, stylesXml, 'Bands');
  expect(patch(arm, { styleId: 'TableGrid' }).status).toBe('applied');
  expect(context(arm).tableStyleId).toBe('Tabellenraster');
  expect((await save(arm)).styles).toBe(stylesXml);
  expect(patch(arm, { styleId: null }).status).toBe('applied');
  expect(context(arm).tableStyleId).toBeNull();
  const cleared = await save(arm);
  expect(cleared.table).not.toMatch(/w:tblStyle |tcBorders|w:shd/);
  expect(payload(await reopen(cleared.bytes)).rows[0]!.cells[0]!.tcPr?.backgroundColor ?? null).toBeNull();
}, TIMEOUT);

test('a_style_nobody_defines_is_refused_and_changes_nothing', async () => {
  const arm = await open(PLAIN, BANDS, 'Bands');
  const before = JSON.stringify(payload(arm));
  expect(patch(arm, { styleId: 'Missing' })).toMatchObject({ status: 'refused', reason: 'unknown-table-style' });
  for (const wrong of [{ styleId: '' }, { styleId: 1 }, { look: {} }, { look: { firstRow: 1 } }, { look: { header: true } }]) {
    expect(patch(arm, wrong)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('style_options_save_the_look_and_leave_the_cells_as_they_were', async () => {
  const theme = '<w:shd w:val="clear" w:color="auto" w:fill="F2DCDB" w:themeFill="accent2" w:themeFillTint="33"/>';
  const rows = [
    cell('A', `<w:cnfStyle w:val="100000000000" w:firstRow="1"/>${theme}<w:hideMark/>`) + cell('B', '<w:tcFitText w:val="true"/>'),
    cell('C', theme) + cell('D', '<w:shd w:val="pct20" w:color="FF0000" w:themeColor="accent1" w:fill="FFFFFF"/><w:tcMar><w:left w:w="300" w:type="dxa"/></w:tcMar>'),
  ];
  const arm = await open(rows, BANDS, 'Bands');
  const before = JSON.stringify(payload(arm));
  expect(context(arm)).toMatchObject({ tableStyleId: 'Bands',
    tableLook: { firstRow: true, lastRow: false, firstColumn: false, lastColumn: false, noHBand: false, noVBand: true } });
  expect(patch(arm, { look: { firstRow: false, lastRow: true } }).status).toBe('applied');
  expect(context(arm).tableLook).toEqual({ firstRow: false, lastRow: true, firstColumn: false, lastColumn: false, noHBand: false, noVBand: true });
  const saved = await save(arm);
  expect(saved.table.match(/<w:tblLook [^>]*>/)![0]).toMatch(/(?=.*w:val="0440")(?=.*w:firstRow="0")(?=.*w:lastRow="1")(?=.*w:noVBand="1")/);
  expect([...saved.table.match(/<w:tr>.*?<\/w:tr>/gs)!]).toEqual(rows.map((row) => `<w:tr>${row}</w:tr>`));
  expect(saved.styles).toBe(BANDS);
  expect(send(arm, 'undo', {}).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('a_table_keeps_the_name_of_a_style_the_file_does_not_define', async () => {
  const arm = await open(PLAIN, BANDS, 'TableGrid');
  expect(patch(arm, { look: { lastRow: true } }).status).toBe('applied');
  const saved = await save(arm);
  expect(saved.table).toContain('<w:tblStyle w:val="TableGrid"/>');
  expect(saved.table).not.toMatch(/tcBorders|w:shd/);
  expect(saved.styles).toBe(BANDS);
}, TIMEOUT);

test('a_border_like_one_the_style_draws_elsewhere_stays', async () => {
  const arm = await open(PLAIN, BANDS, 'Bands');
  const drawn = payload(arm).rows[0]!.cells[0]!.tcPr!.borders as YrsCellBorders;
  expect(drawn.right).toMatchObject({ style: 'single', size: 8 });
  expect(send(arm, 'setTableBorders', { borders: { top: drawn.right } }).status).toBe('applied');
  expect(patch(arm, { look: { lastRow: true } }).status).toBe('applied');
  expect((await save(arm)).table.match(/<w:tcBorders>.*?<\/w:tcBorders>/gs)).toEqual([
    expect.stringMatching(/^<w:tcBorders><w:top (?=[^>]*w:val="single")(?=[^>]*w:sz="8")[^>]*\/><\/w:tcBorders>$/),
  ]);
}, TIMEOUT);

test('a_cleared_fill_hides_that_of_the_style_after_a_save', async () => {
  const arm = await open(PLAIN, BANDS);
  expect(patch(arm, { styleId: 'Bands' }).status).toBe('applied');
  expect(send(arm, 'setTableCellShading', { color: null }).status).toBe('applied');
  expect(context(arm)).not.toHaveProperty('cellBackgroundColor');
  const saved = await save(arm);
  expect(saved.table.match(/<w:shd [^>]*>/g)).toEqual(['<w:shd w:val="clear" w:fill="auto"/>']);
  const fills = payload(await reopen(saved.bytes)).rows[0]!.cells.map((entry) => entry.tcPr?.backgroundColor ?? null);
  expect(fills).toEqual([null, '4472C4']);
}, TIMEOUT);

test('a_cleared_fill_of_an_opened_table_stays_cleared_after_a_save', async () => {
  const arm = await open(PLAIN, BANDS, 'Bands');
  expect(send(arm, 'setTableCellShading', { color: null }).status).toBe('applied');
  const saved = await save(arm);
  expect(saved.table.match(/<w:shd [^>]*>/g)).toEqual(['<w:shd w:val="clear" w:fill="auto"/>']);
  const reopened = await reopen(saved.bytes);
  expect(payload(reopened).rows[0]!.cells.map((entry) => entry.tcPr?.backgroundColor ?? null)).toEqual([null, '4472C4']);
  expect(context(reopened)).not.toHaveProperty('cellBackgroundColor');
}, TIMEOUT);

test('a_cleared_fill_of_a_table_without_a_style_leaves_no_shading', async () => {
  const arm = await open([cell('A', '<w:shd w:val="clear" w:fill="FF0000"/>') + cell('B'), cell('C') + cell('D')], BANDS);
  expect(send(arm, 'setTableCellShading', { color: null }).status).toBe('applied');
  expect((await save(arm)).table).not.toContain('w:shd');
}, TIMEOUT);

test('an_option_starts_from_the_look_of_the_style', async () => {
  const stylesXml = BANDS.replace('<w:tblBorders>', '<w:tblLook w:val="0600"/><w:tblBorders>');
  const properties = '<w:tblPr><w:tblStyle w:val="Bands"/></w:tblPr>';
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + table(PLAIN, properties) + paragraph('After'), stylesXml });
  enter(arm, 'A');
  const look = { firstRow: false, lastRow: false, firstColumn: false, lastColumn: false, noHBand: true, noVBand: true };
  expect(context(arm).tableLook).toEqual(look);
  expect(patch(arm, { look: { lastRow: true } }).status).toBe('applied');
  expect(context(arm).tableLook).toEqual({ ...look, lastRow: true });
  const saved = await save(arm);
  expect(saved.table.match(/<w:tblLook [^>]*>/)![0]).toContain('w:val="0640"');
  expect(context(await reopen(saved.bytes)).tableLook).toEqual({ ...look, lastRow: true });
}, TIMEOUT);

test('a_row_added_before_or_after_a_new_style_gets_no_fill_of_the_old_formatting', async () => {
  const red = '<w:shd w:val="clear" w:fill="FF0000"/>';
  for (const first of ['row', 'style']) {
    const arm = await open([cell('A', red) + cell('B')], BANDS);
    const steps = [() => send(arm, 'insertTableRow', { side: 'below' }), () => patch(arm, { styleId: 'Bands' })];
    for (const step of first === 'row' ? steps : steps.reverse()) expect(step().status).toBe('applied');
    const saved = await save(arm);
    expect([first, saved.table.match(/<w:shd [^>]*>/g)]).toEqual([first, null]);
    expect(payload(await reopen(saved.bytes)).rows.map((row) => row.cells[0]!.tcPr?.backgroundColor)).toEqual(['4472C4', 'D9E2F3']);
  }
}, TIMEOUT);

test('a_built_in_style_leaves_another_table_that_names_it_undefined_as_it_was', async () => {
  const named = (id: string) => `<w:tblPr><w:tblStyle w:val="${id}"/></w:tblPr>`;
  const other = [cell('E') + cell('F')];
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + table(PLAIN) + paragraph('Between') +
    table(other, named('GridTable4-Accent1')) + paragraph('After'), stylesXml: BANDS });
  enter(arm, 'A');
  const fills = (of: Arm, index: number) => (of.engine.tablePayload('body', index) as unknown as TablePayload).rows[0]!.cells
    .map((entry) => entry.tcPr?.backgroundColor ?? null);
  expect(patch(arm, { styleId: 'GridTable4-Accent1' }).status).toBe('applied');
  expect(context(arm).tableStyleId).toBe('GridTable4-Accent1_1');
  expect(isBuiltinTableStyle(context(arm).tableStyleId, 'GridTable4-Accent1')).toBe(true);
  const saved = await save(arm);
  expect(saved.styles.match(/w:styleId="GridTable4[^"]*"/g)).toEqual(['w:styleId="GridTable4-Accent1_1"']);
  const document = new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
  expect(document.match(/<w:tblStyle [^>]*>/g)).toEqual(['<w:tblStyle w:val="GridTable4-Accent1_1"/>', '<w:tblStyle w:val="GridTable4-Accent1"/>']);
  const reopened = await reopen(saved.bytes);
  expect([fills(reopened, 0), fills(reopened, 1)]).toEqual([['4472C4', '4472C4'], [null, null]]);

  // The table that names the style gets it too, as the one the file now defines.
  enter(reopened, 'E');
  expect(patch(reopened, { styleId: 'GridTable4-Accent1' }).status).toBe('applied');
  expect(context(reopened).tableStyleId).toBe('GridTable4-Accent1_1');
}, TIMEOUT);

test('a_file_without_a_styles_part_gets_one', async () => {
  const plain = await open(PLAIN, BANDS);
  const parts = unzipContainer(plain.bytes.slice());
  delete parts['word/styles.xml'];
  const edit = (path: string, pattern: RegExp) => {
    parts[path] = new TextEncoder().encode(new TextDecoder().decode(parts[path]).replace(pattern, ''));
  };
  edit('[Content_Types].xml', /<Override PartName="\/word\/styles.xml"[^>]*>/);
  edit('word/_rels/document.xml.rels', /<Relationship [^>]*Target="styles.xml"[^>]*>/);
  const arm = await reopen(rezipContainer(parts));
  const spacing = (of: Arm) => of.engine.paragraphs('body').map(({ properties }) =>
    [properties.lineSpacing, properties.lineSpacingRule, properties.spaceAfter, properties.spaceBefore]);
  const before = spacing(arm);
  expect(patch(arm, { styleId: 'GridTable4-Accent1' }).status).toBe('applied');
  const saved = await save(arm);
  expect(saved.styles).toContain('w:styleId="GridTable4-Accent1"');
  const written = unzipContainer(saved.bytes);
  const text = (path: string) => new TextDecoder().decode(written[path]);
  expect(text('[Content_Types].xml').match(/PartName="\/word\/styles.xml"/g)).toHaveLength(1);
  expect(text('word/_rels/document.xml.rels').match(/\/relationships\/styles" Target="styles.xml"/g)).toHaveLength(1);
  const reopened = await reopen(saved.bytes);
  expect(payload(reopened).rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: '4472C4' });
  expect(spacing(reopened)).toEqual(before);
}, TIMEOUT);

const REMARK = `<w:comment w:id="7" w:author="Ada" w:date="2026-01-01T00:00:00Z">${paragraph('Remark')}</w:comment>`;

/** The package `bytes` with a footnotes or comments part of that content. */
function withNotes(bytes: Uint8Array, notes: Record<string, string>): Uint8Array {
  const parts = unzipContainer(bytes.slice());
  const edit = (path: string, change: (xml: string) => string) => {
    parts[path] = new TextEncoder().encode(change(parts[path] ? new TextDecoder().decode(parts[path]) : ''));
  };
  for (const [name, content] of Object.entries(notes)) {
    edit(`word/${name}.xml`, () => `<w:${name} ${W}>${content}</w:${name}>`);
    edit('[Content_Types].xml', (types) => types.replace(/<Override [^>]*PartName="\/word\/comments.xml"[^>]*>/, '').replace('</Types>',
      `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/></Types>`));
    edit('word/_rels/document.xml.rels', (relationships) => relationships.replace('</Relationships>',
      `<Relationship Id="rId9${name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${name}" Target="${name}.xml"/></Relationships>`));
  }
  return rezipContainer(parts);
}

test('a_style_and_an_option_keep_what_a_merged_cell_hides', async () => {
  const note = (id: number, content: string) => `<w:footnote w:id="${id}">${content}</w:footnote>`;
  const hidden = `<w:p><w:bookmarkStart w:id="4" w:name="Mark"/><w:commentRangeStart w:id="7"/><w:r><w:t>hidden</w:t></w:r><w:commentRangeEnd w:id="7"/>` +
    '<w:r><w:commentReference w:id="7"/></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:bookmarkEnd w:id="4"/></w:p>';
  const plain = await open([cell('A', '<w:vMerge w:val="restart"/>') + cell('B'),
    `<w:tc><w:tcPr><w:vMerge/></w:tcPr>${hidden}</w:tc>${cell('D')}`], BANDS);
  const source = withNotes(plain.bytes, { footnotes: note(2, paragraph('Kept note')), comments: REMARK });
  for (const properties of [{ styleId: 'Bands' }, { look: { lastRow: true } }]) {
    const arm = await reopen(source.slice());
    const comments = decodeDocxHostJson(arm.hostJson!, arm.bytes.slice()).document.package.document.comments ?? [];
    expect(comments).toHaveLength(1);
    const saved = async () => unzipContainer(new Uint8Array(
      await arm.engine.save(arm.bytes.slice(), arm.hostJson!, undefined, comments, { full: false })));
    const text = (written: Record<string, Uint8Array>, name: string) => new TextDecoder().decode(written[`word/${name}.xml`]);
    for (const step of [() => patch(arm, properties), () => send(arm, 'undo', {}), () => send(arm, 'redo', {})]) {
      expect(step().status).toBe('applied');
      const written = await saved();
      const lower = text(written, 'document').match(/<w:tr[ >].*?<\/w:tr>/gs)![1]!;
      expect(lower).toContain('<w:vMerge');
      expect(lower.match(/<w:(?:bookmark|comment|footnote)\w+ [^>]*>|hidden/g)).toEqual([
        '<w:bookmarkStart w:id="4" w:name="Mark"/>', '<w:commentRangeStart w:id="7"/>', 'hidden', '<w:commentRangeEnd w:id="7"/>',
        '<w:commentReference w:id="7"/>', '<w:footnoteReference w:id="2"/>', '<w:bookmarkEnd w:id="4"/>',
      ]);
      expect(text(written, 'footnotes')).toContain('Kept note');
      expect(text(written, 'comments')).toContain('Remark');
    }
  }
}, TIMEOUT);

test('a_comment_put_elsewhere_leaves_the_merged_cell_it_ended_in', async () => {
  const rows = [cell('A', '<w:vMerge w:val="restart"/>') + cell('B'),
    cell('hidden', '<w:vMerge/>').replace('</w:p>', '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p>') + cell('D')];
  const plain = await openCommandEngine([], { bodyXml: paragraph('Before').replace('<w:r>', '<w:commentRangeStart w:id="7"/><w:r>') +
    table(rows) + paragraph('After'), stylesXml: BANDS });
  const source = withNotes(plain.bytes, { comments: REMARK });
  const marks = async (arm: Arm) => {
    const comments = decodeDocxHostJson(arm.hostJson!, arm.bytes.slice()).document.package.document.comments ?? [];
    const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson!, undefined, comments, { full: false }));
    const body = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
    const [before, ...rest] = body.split('<w:tbl>');
    const found = (xml: string) => [...xml.matchAll(/<w:comment(RangeStart|RangeEnd|Reference) |<w:t(?: [^>]*)?>([^<]*)/g)]
      .map(([, mark, text]) => mark ?? text).filter((entry) => entry !== undefined);
    return { before: found(before!), table: found(rest.join('')).filter((entry) => entry.startsWith('R')) };
  };
  const opened = { before: ['RangeStart', 'Before'], table: ['RangeEnd', 'Reference'] };
  for (const change of [(arm: Arm) => patch(arm, { styleId: 'Bands' }), (arm: Arm) => send(arm, 'undo', {})]) {
    for (const [from, to] of [[1, 3], [0, 3], [2, 6]] as const) {
      const arm = await reopen(source.slice());
      if (change(arm).status === 'applied') expect(await marks(arm)).toEqual(opened);
      const { paraId } = arm.engine.paragraphs('body')[0]!;
      arm.engine.setCommentRanges('7', [{ story: 'body', start: { paraId, offset: from }, end: { paraId, offset: to } }]);
      const text = 'Before';
      expect(await marks(arm)).toEqual({
        before: [text.slice(0, from), 'RangeStart', text.slice(from, to), 'RangeEnd', 'Reference', text.slice(to)].filter(Boolean), table: [],
      });
    }
  }
  const arm = await reopen(source.slice());
  expect(patch(arm, { styleId: 'Bands' }).status).toBe('applied');
  const { paraId } = arm.engine.paragraphs('body')[0]!;
  expect(send(arm, 'select', { selection: selection(paraId, 6, 6, 'body') }).status).toBe('noop');
  expect(send(arm, 'insertText', { text: '!' }).status).toBe('applied');
  expect((await marks(arm)).table).toEqual(opened.table);
}, TIMEOUT);

test('a_shared_document_refuses_a_change_of_the_style_but_no_other_property', async () => {
  const arm = await open(PLAIN, BANDS, 'Bands');
  const shared = { collaboration: {} } as unknown as DocxCommandHooksEnvironment;
  const check = (properties: Record<string, unknown>, environment?: DocxCommandHooksEnvironment, op = 'patch') => {
    const command = { session: 'd1-worker', incarnation: 1, seq: arm.seq + 1, basis: { epoch: 1, version: arm.version },
      kind: 'setTableProperties', payload: { op, patch: properties } } as unknown as DocxCommandIntent;
    return preflightDocxCommand(arm.engine, arm.state, command, commandContext(arm, command), environment);
  };
  for (const properties of [{ styleId: 'Bands' }, { styleId: null }, { look: { lastRow: true } }]) {
    expect(check(properties, shared)).toMatchObject({ status: 'refused', reason: 'unsupported-collaboration' });
    expect(check(properties)).toMatchObject({ status: 'ready' });
    for (const format of [{ table: properties }, { table: { justification: 'center', ...properties }, rows: { cantSplit: true } }]) {
      expect(check(format, shared, 'format')).toMatchObject({ status: 'refused', reason: 'unsupported-collaboration' });
      expect(check(format, undefined, 'format')).toMatchObject({ status: 'ready' });
    }
  }
  expect(check({ justification: 'center' }, shared)).toMatchObject({ status: 'ready' });
  for (const format of [{ table: { justification: 'center' } }, { rows: { cantSplit: true } }]) {
    expect(check(format, shared, 'format')).toMatchObject({ status: 'ready' });
  }
}, TIMEOUT);

test('a_direct_style_change_and_a_concurrent_insert_survive_chunked_sync_and_save', async () => {
  const bytes = (await open(PLAIN, BANDS, 'Bands')).bytes;
  const a = await createYrsSession({ clientId: 9102 });
  const b = await createYrsSession({ clientId: 9101 });
  try {
    a.openDocx(bytes.slice(), true);
    b.openDocx(bytes.slice(), false);
    b.loadState(a.encodeStateAsUpdate());
    const vector = a.encodeStateVector();
    const at = { story: 'body', tableIndex: 0 };
    a.setTableProperties(at, { styleId: 'GridTable4-Accent1' });
    b.insertRow({ ...at, row: 0, column: 0 }, 'below');
    const story = (b.tablePayload('body', 0) as unknown as TablePayload).rows[1]!.cells[0]!.story;
    b.insertText({ story, paraId: b.paragraphs(story)[0]!.paraId, offset: 0 }, 'NEW');
    const fromA = a.encodeStateAsUpdateChunks(vector, 32768);
    a.applyUpdateChunks(b.encodeStateAsUpdateChunks(vector, 32768));
    b.applyUpdateChunks(fromA);
    for (const replica of [a, b]) {
      const saved = await saveYrsDocx(replica, { updateModifiedDate: false });
      const opened = await reopen(new Uint8Array(saved.bytes));
      expect(context(opened).tableStyleId).toBe('GridTable4-Accent1');
      expect(payload(opened).rows).toHaveLength(3);
      const inserted = payload(opened).rows[1]!.cells[0]!.story;
      expect(opened.engine.paragraphs(inserted)[0]!.text).toBe('NEW');
    }
  } finally {
    a.destroy();
    b.destroy();
  }
}, TIMEOUT);

test('a_row_format_stays_with_its_row_after_a_concurrent_insert_above_it', async () => {
  const a = await openCommandEngine([], { bodyXml: paragraph('Before') + table(PLAIN) + paragraph('After'), stylesXml: BANDS, clientId: 9102 });
  const b = await openCommandEngine([], { bytes: a.bytes.slice(), checkpoint: a.engine.encodeState(), clientId: 9101 });
  b.hostJson = a.hostJson;
  enter(a, 'C');
  enter(b, 'A');
  const vector = a.engine.encodeStateVector();
  const format = { table: { justification: 'center' }, rows: { height: { exact: 567 }, cantSplit: true } };
  expect(send(a, 'setTableProperties', { op: 'format', patch: format }).status).toBe('applied');
  expect(send(b, 'insertTableRow', { side: 'below' }).status).toBe('applied');
  const inserted = payload(b).rows[1]!.cells[0]!.story;
  const target = selection(b.engine.paragraphs(inserted)[0]!.paraId, 0, 0, inserted);
  expect(send(b, 'select', { selection: target }).status).toBe('noop');
  expect(send(b, 'insertText', { text: 'NEW' }).status).toBe('applied');
  const fromA = a.engine.encodeStateAsUpdate(vector);
  a.engine.applyUpdate(b.engine.encodeStateAsUpdate(vector));
  b.engine.applyUpdate(fromA);
  const check = async (arm: Arm, formatted: boolean) => {
    const saved = await save(arm);
    const rows = saved.table.match(/<w:tr[ >].*?<\/w:tr>/gs)!;
    expect(rows.map((row) => row.includes('<w:cantSplit'))).toEqual([false, false, formatted]);
    expect(rows[1]).toContain('>NEW<');
    expect(rows[2]).toContain('>C<');
    expect(saved.table.includes('<w:jc w:val="center"')).toBe(formatted);
    const reopened = await reopen(saved.bytes);
    expect(payload(reopened).rows.map((row) => row.trPr?.height ?? null)).toEqual([null, null, formatted ? 567 : null]);
  };
  await check(a, true);
  expect(payload(b)).toEqual(payload(a));
  expect(send(a, 'undo', {}).status).toBe('applied');
  await check(a, false);
  expect(send(a, 'redo', {}).status).toBe('applied');
  await check(a, true);
}, TIMEOUT);

test('inserting_a_row_after_styling_preserves_the_previous_steps_in_history', async () => {
  const arm = await open(PLAIN, BANDS);
  const original = payload(arm);
  expect(patch(arm, { styleId: 'Bands' }).status).toBe('applied');
  const styled = payload(arm);
  expect(send(arm, 'setTableProperties', { op: 'format', patch: { rows: { cantSplit: true } } }).status).toBe('applied');
  const formatted = payload(arm);
  expect(formatted.rows[0]!.trPr?._originalFormatting).toMatchObject({ cantSplit: true });
  expect(send(arm, 'insertTableRow', { side: 'below' }).status).toBe('applied');
  const inserted = payload(arm);
  expect(inserted.rows).toHaveLength(3);
  for (const previous of [formatted, styled, original]) {
    expect(send(arm, 'undo', {}).status).toBe('applied');
    expect(payload(arm)).toEqual(previous);
  }
  for (const next of [styled, formatted, inserted]) {
    expect(send(arm, 'redo', {}).status).toBe('applied');
    expect(payload(arm)).toEqual(next);
  }
  const opened = await reopen((await save(arm)).bytes);
  expect(context(opened)).toMatchObject({ tableStyleId: 'Bands', rowCantSplit: true });
  expect(payload(opened).rows).toHaveLength(3);
}, TIMEOUT);

test('a_row_added_below_a_recolored_copy_does_not_bring_back_the_cleared_color', async () => {
  for (const styleId of ['GridTable4-Accent1', null]) {
    const arm = await open(PLAIN, BANDS, 'Bands');
    const into = (row: number) => {
      const story = payload(arm).rows[row]!.cells[0]!.story;
      expect(send(arm, 'select', { selection: selection(arm.engine.paragraphs(story)[0]!.paraId, 0, 0, story) }).status).toBe('noop');
    };
    enter(arm, 'C');
    expect(send(arm, 'insertTableRow', { side: 'below' }).status).toBe('applied');
    into(2);
    expect(send(arm, 'setTableCellShading', { color: 'FFFF00' }).status).toBe('applied');
    expect((await save(arm)).table).toContain('w:fill="FFFF00"');
    expect(patch(arm, { styleId }).status).toBe('applied');
    into(2);
    expect(send(arm, 'insertTableRow', { side: 'below' }).status).toBe('applied');
    const saved = await save(arm);
    expect(saved.table.match(/<w:tr[ >]/g)).toHaveLength(4);
    expect(saved.table).not.toMatch(/tcBorders|w:shd/);
    const fills = payload(await reopen(saved.bytes)).rows.map((row) => row.cells[0]!.tcPr?.backgroundColor ?? null);
    expect(fills.includes('FFFF00')).toBe(false);
  }
}, TIMEOUT);

test('a_styles_part_named_in_other_case_takes_the_definition', async () => {
  const plain = await open(PLAIN, BANDS);
  const parts = unzipContainer(plain.bytes.slice());
  parts['word/Styles.xml'] = parts['word/styles.xml']!;
  delete parts['word/styles.xml'];
  for (const path of ['[Content_Types].xml', 'word/_rels/document.xml.rels']) {
    parts[path] = new TextEncoder().encode(new TextDecoder().decode(parts[path]).replace('styles.xml', 'Styles.xml'));
  }
  const arm = await reopen(rezipContainer(parts));
  expect(patch(arm, { styleId: 'GridTable4-Accent1' }).status).toBe('applied');
  const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const written = unzipContainer(bytes);
  expect(Object.keys(written).sort()).toEqual(Object.keys(parts).sort());
  expect(new TextDecoder().decode(written['word/Styles.xml'])).toContain('w:styleId="GridTable4-Accent1"');
  expect(payload(await reopen(bytes)).rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: '4472C4' });
}, TIMEOUT);

test('a_style_works_through_a_save_with_any_prefix_in_the_styles_part', async () => {
  for (const prefix of ['x', 'π']) {
    const stylesXml = BANDS.replace(/(<\/?|\s)w:/g, `$1${prefix}:`).replace('xmlns:w=', `xmlns:${prefix}=`);
    const arm = await open(PLAIN, stylesXml);
    for (const [styleId, fill] of [['Bands', '4472C4'], ['GridTable5Dark-Accent1', '4472C4']] as const) {
      expect(patch(arm, { styleId }).status).toBe('applied');
      const reopened = await reopen((await save(arm)).bytes);
      expect(context(reopened).tableStyleId).toBe(styleId);
      expect(payload(reopened).rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: fill });
    }
  }
}, TIMEOUT);

test('a_foreign_style_id_cannot_claim_or_release_a_word_style_id', async () => {
  const styleId = 'GridTable4-Accent1';
  for (const taken of [true, false]) {
    const style = `<q:style q:type="paragraph" q:styleId="${taken ? styleId : 'Normal'}" w:styleId="${taken ? 'Other' : styleId}"><q:name q:val="Normal"/></q:style>`;
    const stylesXml = `<q:styles xmlns:q=${W.slice(8)} xmlns:w="urn:demo" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w">${style}</q:styles>`;
    const arm = await open(PLAIN, stylesXml);
    if (taken) {
      expect(patch(arm, { styleId })).toMatchObject({ status: 'refused', reason: 'unknown-table-style' });
      const saved = await save(arm);
      expect(saved.styles).toBe(stylesXml);
      expect(saved.table).not.toContain('w:tblStyle');
    } else {
      expect(patch(arm, { styleId }).status).toBe('applied');
      const saved = await save(arm);
      expect(saved.styles).toContain(style);
      const opened = await reopen(saved.bytes);
      expect(context(opened).tableStyleId).toBe(styleId);
      expect(payload(opened).rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: '4472C4' });
    }
  }
}, TIMEOUT);

test('a_definition_joins_a_styles_part_with_any_prefix', () => {
  const definition = '<w:style w:type="table" w:styleId="Dots"><w:name w:val="Dots"/></w:style>';
  const uri = W.slice(8);
  expect(withStyle(`<w:styles ${W}></w:styles>`, 'Dots', definition)).toBe(`<w:styles ${W}>${definition}</w:styles>`);
  expect(withStyle(`<w:styles ${W}>${definition}</w:styles>`, 'Dots', definition)).toBe(`<w:styles ${W}>${definition}</w:styles>`);
  expect(withStyle(`<x:styles xmlns:x=${uri}/>`, 'Dots', definition))
    .toBe(`<x:styles xmlns:x=${uri}><x:style x:type="table" x:styleId="Dots"><x:name x:val="Dots"/></x:style></x:styles>`);
  expect(withStyle(`<styles xmlns=${uri}></styles>`, 'Dots', definition))
    .toBe(`<styles xmlns=${uri}><w:style ${W} w:type="table" w:styleId="Dots"><w:name w:val="Dots"/></w:style></styles>`);
});

test('a_definition_joins_a_styles_part_whatever_its_comments_and_spaces_say', () => {
  const definition = '<w:style w:type="table" w:styleId="Dots"><w:name w:val="Dots"/></w:style>';
  const uri = W.slice(9, -1);
  const other = definition.replaceAll('w:', 'x:');
  for (const [open, inner, close, style] of [
    [`<?xml version="1.0"?><!-- <w:styles> --><x:styles xmlns:x="${uri}">`, '', '</x:styles>', other],
    [`<?note <w:styles ?><x:styles xmlns:x="${uri}">`, '<!-- </x:styles> -->', '</x:styles><!-- </x:styles> -->', other],
    [`<w:styles ${W}>`, `<!-- ${definition} -->`, '</w:styles>', definition],
    [`<styles xmlns = '${uri}'>`, '', '</styles >', definition.replace(' ', ` ${W} `)],
    [`<x:styles xmlns:x="${uri}">`, `<x:style xmlns:ł="${uri}" ł:type="paragraph" ł:styleId="Normal"><x:name x:val="Normal"/></x:style>`, '</x:styles>', other],
    [`<π:styles xmlns:π="${uri}">`, '<π:style π:styleId="Normal"><π:style/></π:style>', '</π:styles>', definition.replaceAll('w:', 'π:')],
    [`<w:styles ${W} xmlns:ext="urn:x">`, '<w:style ext:styleId="Dots" w:styleId="Normal"/>', '</w:styles>', definition],
    [`<w:styles ${W} xmlns:ext="urn:x">`, `<w:style ext:note='a w:styleId="Dots" xmlns:w="urn:y"' w:styleId="Normal"/>`, '</w:styles>', definition],
  ] as const) expect(withStyle(open + inner + close, 'Dots', definition)).toBe(open + inner + style + close);
  for (const own of [`<w:styles ${W}><w:style styleId="Dots"/></w:styles>`, `<w:styles ${W} xmlns:ł="${uri}"><w:style ł:styleId='Dots'/></w:styles>`]) {
    expect(withStyle(own, 'Dots', definition)).toBe(own);
  }
  for (const broken of ['<w:styles>', `<w:styles ${W}><w:style></w:name></w:styles>`]) {
    expect(() => withStyle(broken, 'Dots', definition)).toThrow('no readable root');
  }
});
