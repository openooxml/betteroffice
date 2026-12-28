import { afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import type { TextRunPrimitive } from '../layout/render/displayList';
import { applyDocxCommand, preflightDocxCommand } from './residentCommandActions';
import { resolveShiftArrowCellRange, selectedCellRanges } from './residentCommandTableSelection';
import { readResidentCellSelectionRects, readResidentFrameGeometry } from './residentObjectGeometry';
import type { DocxCommandEnvelope, DocxCommandSelection } from './residentCommandProtocol';
import { tableAnchors, type TablePayload } from './storyPlainText';
import { closeCommandEngines, command, context, execute, openCommandEngine as openEngine, selection, snapshot, TIMEOUT, type CommandArm } from './residentCommandTestSupport';

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr>${paragraph(text)}</w:tc>`;
const table = (rows: string[]) => `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
const body = paragraph('Before') + table([cell('A') + cell('B'), cell('C') + cell('D')]) + paragraph('After');

async function inCell(bodyXml = body, text = 'A') {
  const arm = await openEngine([], { bodyXml });
  const story = arm.engine.geometryReader.storyIds().find((story) => story.includes(':t') && arm.engine.paragraphs(story)[0]?.text === text);
  if (!story) throw new Error('Cell story missing');
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, command(arm, 'select', { selection: selection(paraId, 0, 0, story) })).status).toBe('noop');
  return arm;
}

function payload(arm: CommandArm): TablePayload | null {
  return arm.engine.tablePayload('body', 0) as unknown as TablePayload | null;
}

function layout(arm: CommandArm) {
  arm.engine.layoutDocumentWithRegionsRetained(JSON.stringify({
    bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
    measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
  }));
  const frame = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0)));
  return { frame, layoutRevision: arm.version };
}

function ordered(arm: CommandArm, intent: DocxCommandEnvelope, predecessor: DocxCommandSelection | null) {
  const readSelectionLayout = () => layout(arm);
  const ctx = context(arm, intent, predecessor);
  const checked = preflightDocxCommand(arm.engine, arm.state, intent, ctx, { readSelectionLayout });
  if (checked.status === 'refused') return checked;
  const result = applyDocxCommand(arm.engine, arm.state, checked.prepared, ctx);
  if (result.status === 'applied') arm.version++;
  return result;
}

function runAt(arm: CommandArm, text: string) {
  const initial = layout(arm);
  const page = initial.frame.pages[0]!;
  const run = page.page.primitives.find((primitive): primitive is TextRunPrimitive =>
    primitive.kind === 'text' && primitive.text === text);
  if (!run) throw new Error(`Rendered text is missing: ${text}`);
  return { initial, page, run };
}

function pointPayload(arm: CommandArm, text: string, shift = false) {
  const { initial, page, run } = runAt(arm, text);
  return {
    page: { pageId: page.pageId.toString(), pageIndex: 0 }, x: run.x + run.width / 2,
    y: run.baselineY - 5, layoutRevision: initial.layoutRevision, frameEpoch: initial.frame.frameEpoch,
    clickCount: 1, modifiers: { shift, alt: false, ctrl: false, meta: false },
  };
}

afterEach(closeCommandEngines);

beforeAll(loadRustDisplayListQueryEngine, 30_000);

test('select_table_cells_covers_table_row_and_column_without_version_change', async () => {
  const arm = await inCell();
  const vector = arm.engine.encodeStateVector();
  const tabled = execute(arm, command(arm, 'selectTableCells', { target: 'table' }));
  expect(tabled.status).toBe('noop');
  expect(arm.version).toBe(0);
  expect(arm.engine.encodeStateVector()).toEqual(vector);
  expect(arm.engine.canUndo()).toBe(false);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
  expect(tabled.selection).toMatchObject({ anchor: { offset: 0 }, focus: { offset: 0 } });
  expect(tabled.editState?.tableContext).toMatchObject({
    rowIndex: 1, columnIndex: 1, rowCount: 2, columnCount: 2, hasMultiCellSelection: true, rowSpan: 1, columnSpan: 1,
  });
  const storyB = arm.engine.geometryReader.storyIds().find((story) => arm.engine.paragraphs(story)[0]?.text === 'B')!;
  execute(arm, command(arm, 'select', { selection: selection(arm.engine.paragraphs(storyB)[0]!.paraId, 0, 0, storyB) }));
  const row = execute(arm, command(arm, 'selectTableCells', { target: 'row' }));
  expect(row.status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  const storyC = arm.engine.geometryReader.storyIds().find((story) => arm.engine.paragraphs(story)[0]?.text === 'C')!;
  execute(arm, command(arm, 'select', { selection: selection(arm.engine.paragraphs(storyC)[0]!.paraId, 0, 0, storyC) }));
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'column' })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 0 } });
}, TIMEOUT);

const cellTexts = (arm: CommandArm) => arm.engine.geometryReader.storyIds().filter((story) => story.includes(':t'))
  .map((story) => arm.engine.paragraphs(story)[0]!.text);
const selectedTexts = (arm: CommandArm) => selectedCellRanges(arm.engine, arm.state.selection!.focus)!
  .map(({ story }) => arm.engine.paragraphs(story)[0]!.text);
const wide = (text: string) => cell(text, '<w:gridSpan w:val="2"/>');

/** Selects the rows or columns from the cell holding `from` to the one holding `to`, named by their handles. */
async function picker(arm: CommandArm) {
  const { objects } = await readResidentFrameGeometry(arm.engine, layout(arm).frame, null, 1);
  const handle = (text: string) => objects.find(({ kind, story }) => kind === 'cell' && arm.engine.paragraphs(story)[0]?.text === text)!.handle;
  const pick = (target: 'row' | 'column', from: string, to = from) =>
    execute(arm, command(arm, 'selectTableCells', { target, cells: { anchor: handle(from), head: handle(to) } }));
  return { handle, pick };
}

test('select_table_cells_covers_the_rows_or_columns_between_two_named_cells', async () => {
  const arm = await openEngine([], { bodyXml: paragraph('Before') + table([
    cell('A') + cell('B'), cell('C') + cell('D'), wide('Wide'),
  ]) + paragraph('After') });
  const { handle, pick } = await picker(arm);
  const row = pick('row', 'D');
  expect(row).toMatchObject({ status: 'noop', editState: { tableContext: { hasMultiCellSelection: true } } });
  expect(arm.engine.paragraphs(row.selection!.focus.story)[0]!.text).toBe('D');
  expect(selectedTexts(arm)).toEqual(['C', 'D']);
  pick('row', 'C', 'B');
  expect(selectedTexts(arm)).toEqual(['A', 'B', 'C', 'D']);
  pick('column', 'B', 'A');
  expect(selectedTexts(arm)).toEqual(['A', 'B', 'C', 'D', 'Wide']);
  const named = (cells: object) => execute(arm, command(arm, 'selectTableCells', { target: 'row', cells: cells as never }));
  expect(named({ anchor: handle('A'), head: 'gone' })).toMatchObject({ status: 'refused', reason: 'stale-object' });
  expect(named({ anchor: handle('A') })).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
}, TIMEOUT);

test('delete_empties_exactly_the_rows_or_column_selected_by_named_cells', async () => {
  const xml = paragraph('Before') + table([wide('Title'), cell('A') + cell('B'), cell('C') + cell('D'), cell('E') + cell('F')]) + paragraph('After');
  const rows = await openEngine([], { bodyXml: xml });
  (await picker(rows)).pick('row', 'D', 'A');
  execute(rows, command(rows, 'deleteForward', { count: 1 }));
  expect(cellTexts(rows)).toEqual(['Title', '', '', '', '', 'E', 'F']);
  const column = await openEngine([], { bodyXml: xml });
  (await picker(column)).pick('column', 'F');
  execute(column, command(column, 'deleteBackward', { count: 1 }));
  expect(cellTexts(column)).toEqual(['Title', 'A', '', 'C', '', 'E', '']);
}, TIMEOUT);

test('a_named_row_that_starts_late_selects_its_own_cells', async () => {
  const late = '<w:trPr><w:gridBefore w:val="1"/></w:trPr>';
  const arm = await openEngine([], { bodyXml: paragraph('Before') + table([cell('A') + cell('B') + cell('C'), late + cell('D') + cell('E')]) + paragraph('After') });
  const { pick } = await picker(arm);
  pick('row', 'A');
  expect(selectedTexts(arm)).toEqual(['A', 'B', 'C']);
  pick('row', 'D');
  expect(selectedTexts(arm)).toEqual(['D', 'E']);
  const { frame } = layout(arm);
  const { objects } = await readResidentFrameGeometry(arm.engine, frame, null, 1);
  const boxes = objects.filter(({ kind, story }) => kind === 'cell' && ['D', 'E'].includes(arm.engine.paragraphs(story)[0]!.text))
    .map(({ rects: [{ x, y, width, height }] }) => [x, y, width, height]);
  expect(boxes).toHaveLength(2);
  expect(readResidentCellSelectionRects(arm.engine, frame, arm.engine.cellSelection())!.map(({ x, y, width, height }) => [x, y, width, height])).toEqual(boxes);
}, TIMEOUT);

test('select_table_cells_covers_every_cell_when_a_corner_cell_is_merged', async () => {
  const footer = await inCell(paragraph('Before') + table([cell('A') + cell('B'), cell('C') + cell('D'), wide('Sum')]) + paragraph('After'));
  execute(footer, command(footer, 'selectTableCells', { target: 'table' }));
  expect(selectedTexts(footer)).toEqual(['A', 'B', 'C', 'D', 'Sum']);
  const title = await inCell(paragraph('Before') + table([wide('Title'), cell('A') + cell('B'), cell('C') + cell('D')]) + paragraph('After'), 'B');
  execute(title, command(title, 'selectTableCells', { target: 'column' }));
  expect(selectedTexts(title)).toEqual(['B', 'D']);
}, TIMEOUT);

test('a_merged_cell_across_the_selected_lines_is_highlighted_as_the_commands_change_it', async () => {
  const down = (text: string, merge: string) => cell(text, `<w:vMerge${merge}/>`);
  const across = table([cell('A1') + cell('B1') + cell('C1'), wide('A2B2') + cell('C2'), cell('A3') + cell('B3') + cell('C3')]);
  const tall = table([cell('A1') + down('V', ' w:val="restart"') + cell('C1'), cell('A2') + down('', '') + cell('C2'), cell('A3') + cell('B3') + cell('C3')]);
  for (const { rows, from, target, covered, remove, left } of [
    { rows: across, from: 'B1', target: 'column', covered: ['A1', 'B1', 'A2B2', 'A3', 'B3'], remove: 'deleteTableColumn', left: ['C1', 'C2', 'C3'] },
    { rows: tall, from: 'A2', target: 'row', covered: ['A1', 'V', 'C1', 'A2', 'C2'], remove: 'deleteTableRow', left: ['A3', 'B3', 'C3'] },
  ] as const) {
    const bodyXml = paragraph('Before') + rows + paragraph('After');
    const select = async () => {
      const arm = await inCell(bodyXml, from);
      expect(execute(arm, command(arm, 'selectTableCells', { target })).status).toBe('noop');
      return arm;
    };
    const cells = (arm: CommandArm) => payload(arm)!.rows.flatMap((row) => row.cells);
    const text = (arm: CommandArm, story: string) => arm.engine.paragraphs(story)[0]!.text;
    const arm = await select();
    const { frame } = layout(arm);
    const { objects } = await readResidentFrameGeometry(arm.engine, frame, null, 1);
    const boxes = objects.filter(({ kind, story }) => kind === 'cell' && (covered as readonly string[]).includes(text(arm, story)))
      .map(({ rects: [{ x, y, width, height }] }) => [x, y, width, height]);
    expect(boxes).toHaveLength(covered.length);
    expect(readResidentCellSelectionRects(arm.engine, frame, arm.engine.cellSelection())!.map(({ x, y, width, height }) => [x, y, width, height])).toEqual(boxes);
    expect(selectedTexts(arm)).toEqual([...covered]);
    execute(arm, command(arm, 'setTableCellShading', { color: 'FF0000' }));
    expect(cells(arm).filter(({ tcPr }) => tcPr?.backgroundColor).map(({ story }) => text(arm, story))).toEqual([...covered]);
    const removed = await select();
    execute(removed, command(removed, remove, {}));
    expect(cells(removed).map(({ story }) => text(removed, story))).toEqual([...left]);
    const emptied = await select();
    execute(emptied, command(emptied, 'deleteBackward', { count: 1 }));
    expect(cells(emptied).map(({ story }) => text(emptied, story)).filter(Boolean)).toEqual([...left]);
  }
}, TIMEOUT);

test('paragraph_formatting_reaches_every_selected_cell_and_undoes_in_one_step', async () => {
  const arm = await inCell(paragraph('Before') + table([cell('A') + cell(''), cell('C') + cell('D')]) + paragraph('After'));
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
  const stories = () => tableAnchors(payload(arm)!).anchors.map(({ story }) => story!);
  const read = (key: string) => stories().map((story) => arm.engine.paragraphs(story)[0]!.properties[key] ?? null);
  const apply = (intent: DocxCommandEnvelope) => expect(execute(arm, intent).status).toBe('applied');
  apply(command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } }));
  expect(read('alignment')).toEqual(['center', 'center', null, null]);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  apply(command(arm, 'undo', {}));
  expect(read('alignment')).toEqual([null, null, null, null]);
  execute(arm, command(arm, 'selectTableCells', { target: 'column' }));
  apply(command(arm, 'changeIndent', { direction: 'increase' }));
  expect(read('indentLeft')).toEqual([720, null, 720, null]);
  apply(command(arm, 'toggleList', { kind: 'numbered' }));
  const lists = read('numPr') as Array<{ numId: number } | null>;
  expect(lists[0]?.numId).toBeGreaterThan(0);
  expect(lists).toEqual([lists[0]!, null, lists[0]!, null]);
  const definitions = read('listDef') as Array<{ key: string } | null>;
  expect(definitions[0]?.key).toBeTruthy();
  expect(definitions[2]?.key).toBe(definitions[0]!.key);
  arm.engine.setParagraphAttrs(selectedCellRanges(arm.engine, arm.state.selection!.focus)![1]!, { numPr: { ...lists[0]!, ilvl: 1 } });
  apply(command(arm, 'toggleList', { kind: 'bullet' }));
  expect((read('numPr') as Array<{ ilvl: number } | null>).map(list => list?.ilvl ?? null)).toEqual([0, null, 1, null]);
  apply(command(arm, 'toggleList', { kind: 'bullet' }));
  expect(read('numPr')).toEqual([null, null, null, null]);
}, TIMEOUT);

test('tab_stops_and_paragraph_styles_reach_every_selected_cell', async () => {
  const arm = await inCell();
  execute(arm, command(arm, 'selectTableCells', { target: 'column' }));
  const stories = tableAnchors(payload(arm)!).anchors.map(({ story }) => story!);
  const read = (key: string) => stories.map((story) => arm.engine.paragraphs(story)[0]!.properties[key] ?? null);
  const apply = (intent: DocxCommandEnvelope) => expect(execute(arm, intent).status).toBe('applied');
  const stops = [{ position: 720, alignment: 'left' as const }, { position: 1440, alignment: 'right' as const }];
  apply(command(arm, 'setTabStops', { tabs: stops, expectVersion: arm.engine.proposalEngine.version() }));
  expect(read('tabs')).toEqual([stops, null, stops, null]);
  apply(command(arm, 'removeTabStop', { positionTwips: 720, expectVersion: arm.engine.proposalEngine.version() }));
  expect(read('tabs')).toEqual([[stops[1]], null, [stops[1]], null]);
  const own = { position: 2160, alignment: 'center' as const };
  arm.engine.setParagraphAttrs(selectedCellRanges(arm.engine, arm.state.selection!.focus)![1]!, { tabs: [stops[0]!, own] });
  const added = { position: 2880, alignment: 'left' as const };
  apply(command(arm, 'setTabStops', { tabs: [stops[1]!, added], expectVersion: arm.engine.proposalEngine.version() }));
  expect(read('tabs')).toEqual([[stops[1], added], null, [stops[0], own, added], null]);
  apply(command(arm, 'setTabStops', { tabs: [added], expectVersion: arm.engine.proposalEngine.version() }));
  expect(read('tabs')).toEqual([[added], null, [stops[0], own, added], null]);
  apply(command(arm, 'applyParagraphStyle', { styleId: 'Heading1' }));
  expect(read('pStyle')).toEqual(['Heading1', null, 'Heading1', null]);
}, TIMEOUT);

test('a_tab_stop_change_over_several_paragraphs_keeps_the_other_stops_of_each', async () => {
  const arm = await openEngine([], { bodyXml: ['A', 'B', 'C', 'D'].map(paragraph).join('') });
  const ids = arm.engine.paragraphs('body').map(({ paraId }) => paraId);
  const stop = (position: number) => ({ position, alignment: 'left' as const });
  const own = (index: number, tabs: ReturnType<typeof stop>[]) => {
    const at = { paraId: ids[index]!, offset: 0 };
    arm.engine.setParagraphAttrs({ story: 'body', start: at, end: at }, { tabs });
  };
  own(1, [stop(720), stop(2160)]);
  own(2, [stop(720)]);
  const change = (from: number, to: number, tabs: ReturnType<typeof stop>[]) => {
    const [anchor, focus] = [from, to].map((index) => ({ story: 'body', paraId: ids[index]!, offset: 0 }));
    execute(arm, command(arm, 'select', { selection: { anchor: anchor!, focus: focus! } }));
    expect(execute(arm, command(arm, 'setTabStops', { tabs, expectVersion: arm.engine.proposalEngine.version() })).status).toBe('applied');
    return arm.engine.paragraphs('body').map(({ properties }) => properties.tabs ?? null);
  };
  expect(change(0, 2, [stop(720), stop(2880)])).toEqual([[stop(2880)], [stop(720), stop(2160), stop(2880)], [stop(720), stop(2880)], null]);
  expect(change(2, 1, [stop(2160), stop(2880)])).toEqual([[stop(2880)], [stop(2160), stop(2880)], [stop(2880)], null]);
  expect(change(2, 2, [stop(1440)])).toEqual([[stop(2880)], [stop(2160), stop(2880)], [stop(1440)], null]);

  for (const index of ids.keys()) own(index, [stop(720)]);
  const writes = spyOn(arm.engine, 'setParagraphAttrs');
  expect(change(0, 3, [stop(720), stop(4320)])).toEqual(ids.map(() => [stop(720), stop(4320)]));
  expect(writes).toHaveBeenCalledTimes(1);
}, TIMEOUT);

test('the_list_button_follows_the_caret_paragraph_when_every_selected_cell_starts_with_a_list', async () => {
  const two = `<w:tc><w:tcPr/>${paragraph('A')}${paragraph('A2')}</w:tc>`;
  const arm = await inCell(paragraph('Before') + table([two + cell('B'), cell('C') + cell('D')]) + paragraph('After'));
  execute(arm, command(arm, 'selectTableCells', { target: 'row' }));
  const [first, second] = tableAnchors(payload(arm)!).anchors.map(({ story }) => story!);
  const listed = () => [first!, second!].flatMap((story) => arm.engine.paragraphs(story)).map(({ properties }) => properties.numPr != null);
  const toggle = () => expect(execute(arm, command(arm, 'toggleList', { kind: 'bullet' })).status).toBe('applied');
  toggle();
  expect(listed()).toEqual([true, true, true]);
  const plain = arm.engine.paragraphs(first!)[1]!.paraId;
  execute(arm, command(arm, 'select', { selection: selection(plain, 0, 0, first!) }));
  toggle();
  expect(listed()).toEqual([true, false, true]);
  execute(arm, command(arm, 'selectTableCells', { target: 'row' }));
  toggle();
  expect(listed()).toEqual([true, true, true]);
  toggle();
  expect(listed()).toEqual([false, false, false]);
}, TIMEOUT);

test('paragraph_formatting_of_selected_cells_keeps_the_stored_marks_of_the_caret', async () => {
  const arm = await inCell(paragraph('Before') + table([cell('') + cell('B'), cell('C') + cell('D')]) + paragraph('After'), '');
  execute(arm, command(arm, 'toggleMark', { mark: { type: 'italic' } }));
  execute(arm, command(arm, 'selectTableCells', { target: 'row' }));
  expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe('applied');
  expect(arm.state.storedMarks).toMatchObject({ delta: { italic: true } });
}, TIMEOUT);

test('paragraph_formatting_stays_in_the_caret_cell_inside_a_content_locked_control', async () => {
  const locked = (lock: string) => `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${table([cell('A') + cell('B')])}</w:sdtContent></w:sdt>`;
  for (const [lock, centered] of [['contentLocked', ['A']], ['sdtContentLocked', ['A']], ['sdtLocked', ['A', 'B']]] as const) {
    const arm = await inCell(paragraph('Before') + locked(lock) + paragraph('After'));
    expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
    expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe('applied');
    expect(arm.engine.geometryReader.storyIds().flatMap((story) => arm.engine.paragraphs(story))
      .filter(({ properties }) => properties.alignment === 'center').map(({ text }) => text).sort()).toEqual([...centered]);
  }
}, TIMEOUT);

test('paragraph_formatting_stays_in_the_caret_cell_of_a_table_with_a_late_row', async () => {
  const late = '<w:trPr><w:gridBefore w:val="1"/></w:trPr>' + cell('C');
  const arm = await inCell(paragraph('Before') + table([cell('A') + cell('B'), late]) + paragraph('After'));
  execute(arm, command(arm, 'selectTableCells', { target: 'table' }));
  expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe('applied');
  expect(tableAnchors(payload(arm)!).anchors.map(({ story }) => arm.engine.paragraphs(story!)[0]!.properties.alignment ?? null))
    .toEqual(['center', null, null]);
}, TIMEOUT);

test('paragraph_formatting_of_selected_cells_keeps_the_caret_paragraph_in_a_nested_table', async () => {
  const nested = `<w:tc><w:tcPr/>${table([cell('N1') + cell('N2')])}${paragraph('Tail')}</w:tc>`;
  const arm = await inCell(paragraph('Before') + table([nested + cell('B'), cell('C') + cell('D')]) + paragraph('After'), 'N1');
  const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  arm.engine.setCellSelection({ anchor: at, head: { ...at, column: 1 } });
  expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe('applied');
  const centered = arm.engine.geometryReader.storyIds().flatMap((story) => arm.engine.paragraphs(story))
    .filter(({ properties }) => properties.alignment === 'center').map(({ text }) => text);
  expect(centered.sort()).toEqual(['B', 'N1', 'Tail']);
}, TIMEOUT);

test('select_table_cells_reports_merged_spans_and_targets_the_innermost_table', async () => {
  const merged = paragraph('Before') + table([
    cell('Merged', '<w:gridSpan w:val="2"/>'),
    cell('C') + cell('D'),
  ]) + paragraph('After');
  const arm = await inCell(merged, 'Merged');
  const row = execute(arm, command(arm, 'selectTableCells', { target: 'row' }));
  expect(row.status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  expect(row.editState?.tableContext).toMatchObject({ rowIndex: 0, columnIndex: 0, columnSpan: 2, hasMultiCellSelection: false });
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
  const nested = paragraph('Before') + table([
    cell('Outer') + `<w:tc>${paragraph('Host')}${table([cell('Inner A') + cell('Inner B'), cell('Inner C') + cell('Inner D')])}</w:tc>`,
  ]) + paragraph('After');
  const inner = await inCell(nested, 'Inner A');
  expect(inner.state.selection!.focus.story).not.toBe('body');
  expect(execute(inner, command(inner, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const range = inner.engine.cellSelection()!;
  expect(range.anchor.story).not.toBe('body');
  expect([range.anchor.row, range.anchor.column]).toEqual([0, 0]);
  expect([range.head.row, range.head.column]).toEqual([1, 1]);
}, TIMEOUT);

test('table_context_reports_spans_of_the_caret_cell_not_the_range_head', async () => {
  const merged = paragraph('Before') + table([
    cell('Merged', '<w:gridSpan w:val="2"/>'),
    cell('C') + cell('D'),
  ]) + paragraph('After');
  const arm = await inCell(merged, 'Merged');
  const selected = execute(arm, command(arm, 'selectTableCells', { target: 'table' }));
  expect(selected.status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
  expect(selected.editState?.tableContext).toMatchObject({ rowIndex: 1, columnIndex: 1, columnSpan: 2, hasMultiCellSelection: true });
}, TIMEOUT);

test('select_table_cells_refuses_outside_tables_and_allows_read_only', async () => {
  const arm = await openEngine([], { bodyXml: body });
  const first = arm.engine.paragraphs('body')[0]!;
  const before = snapshot(arm);
  expect(execute(arm, command(arm, 'select', { selection: selection(first.paraId, 0) })).status).toBe('noop');
  const settled = snapshot(arm);
  const refused = execute(arm, command(arm, 'selectTableCells', { target: 'table' }));
  expect(refused).toMatchObject({ status: 'refused', reason: 'invalid-cell-target' });
  expect(snapshot(arm)).toEqual(settled);
  expect(before.version).toBe(0);
  const intent = command(arm, 'selectTableCells', { target: 'table' });
  expect(execute(arm, { ...intent, payload: { target: 'diagonal' } } as typeof intent))
    .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  const cellArm = await inCell();
  cellArm.state.readOnly = true;
  const vector = cellArm.engine.encodeStateVector();
  expect(execute(cellArm, command(cellArm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  expect(cellArm.engine.encodeStateVector()).toEqual(vector);
  expect(cellArm.engine.canUndo()).toBe(false);
  expect(cellArm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
}, TIMEOUT);

test('pointer_drag_and_shift_click_span_cells_and_stay_collapsed_at_the_anchor', async () => {
  const arm = await inCell();
  const clicked = ordered(arm, command(arm, 'selectPoint', pointPayload(arm, 'A')), null);
  expect(clicked.status).not.toBe('refused');
  const anchorStory = arm.state.selection!.anchor.story;
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  const dragged = ordered(arm, command(arm, 'extendSelection', pointPayload(arm, 'D')), clicked.selection ?? null);
  expect(dragged.status).not.toBe('refused');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
  expect(arm.state.selection!.anchor.story).toBe(anchorStory);
  expect(arm.state.selection!.anchor).toMatchObject(arm.state.selection!.focus);
  const shifted = ordered(arm, command(arm, 'selectPoint', pointPayload(arm, 'B', true)), dragged.selection ?? null);
  expect(shifted.status).not.toBe('refused');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
}, TIMEOUT);

test('pointer_drag_out_of_the_table_keeps_the_cells_it_reached', async () => {
  const arm = await inCell();
  const clicked = ordered(arm, command(arm, 'selectPoint', pointPayload(arm, 'B')), null);
  const dragged = ordered(arm, command(arm, 'extendSelection', pointPayload(arm, 'D')), clicked.selection ?? null);
  const left = ordered(arm, command(arm, 'extendSelection', pointPayload(arm, 'After')), dragged.selection ?? null);
  expect(left.status).not.toBe('refused');
  expect(selectedTexts(arm)).toEqual(['B', 'D']);
  ordered(arm, command(arm, 'selectPoint', pointPayload(arm, 'After')), left.selection ?? null);
  expect(arm.engine.cellSelection()).toBeNull();
}, TIMEOUT);

test('pointer_drag_into_a_nested_table_maps_to_the_outer_cell', async () => {
  const xml = paragraph('Before') + table([
    cell('A') + `<w:tc>${paragraph('Host')}${table([cell('Inner A') + cell('Inner B')])}</w:tc>`,
  ]) + paragraph('After');
  const arm = await inCell(xml);
  const clicked = ordered(arm, command(arm, 'selectPoint', pointPayload(arm, 'A')), null);
  expect(clicked.status).not.toBe('refused');
  const dragged = ordered(arm, command(arm, 'extendSelection', pointPayload(arm, 'Inner B')), clicked.selection ?? null);
  expect(dragged.status).not.toBe('refused');
  const range = arm.engine.cellSelection()!;
  expect(range.anchor.story).toBe('body');
  expect([range.anchor.row, range.anchor.column]).toEqual([0, 0]);
  expect([range.head.row, range.head.column]).toEqual([0, 1]);
}, TIMEOUT);

test('shift_arrow_steps_the_range_head_and_shrinks_back_to_one_cell', async () => {
  const arm = await inCell();
  const right = (extend: boolean) => command(arm, 'navigate', extend
    ? { unit: 'character', direction: 'forward', extend: true }
    : { unit: 'character', direction: 'forward', extend: false });
  expect(execute(arm, right(true)).status).toBe('noop');
  expect(arm.state.selection!.focus.offset).toBe(1);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  expect(execute(arm, right(true)).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  expect(arm.state.selection!.anchor).toMatchObject(arm.state.selection!.focus);
  expect(execute(arm, command(arm, 'navigate', { unit: 'line', direction: 'down', extend: true, goalX: 0 })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
  expect(execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'backward', extend: true })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 0 } });
  expect(execute(arm, command(arm, 'navigate', { unit: 'line', direction: 'up', extend: true, goalX: 0 })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
}, TIMEOUT);

test('plain_click_arrow_and_typing_clear_the_range_into_the_caret_cell', async () => {
  const arm = await inCell();
  execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'forward', extend: true }));
  execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'forward', extend: true }));
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  expect(execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'forward', extend: false })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'forward', extend: true }));
  const typed = execute(arm, command(arm, 'insertText', { text: 'X' }));
  expect(typed.status).toBe('applied');
  const anchorStory = arm.state.selection!.anchor.story;
  expect(arm.engine.paragraphs(anchorStory)[0]!.text).toBe('AX');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  const first = arm.engine.paragraphs('body')[0]!;
  expect(execute(arm, command(arm, 'select', { selection: selection(first.paraId, 0) })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toBeNull();
}, TIMEOUT);

test('delete_backward_at_cell_start_empties_the_selected_row_and_clears_multi_cell_range_to_caret_cell', async () => {
  const arm = await inCell();
  const stories = ['A', 'B'].map((text) => arm.engine.geometryReader.storyIds()
    .find((story) => story.includes(':t') && arm.engine.paragraphs(story)[0]?.text === text)!);
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  const deleted = execute(arm, command(arm, 'deleteBackward', {}));
  expect(deleted.status).toBe('applied');
  expect(stories.map((story) => arm.engine.paragraphs(story)[0]!.text)).toEqual(['', '']);
  const range = arm.engine.cellSelection();
  expect(range).not.toBeNull();
  expect(range!.anchor).toMatchObject({ row: 0, column: 0 });
  expect(range!.head).toMatchObject({ row: 0, column: 0 });
  expect(range!.anchor.row).toBe(range!.head.row);
  expect(range!.anchor.column).toBe(range!.head.column);
  expect(deleted.editState?.tableContext?.hasMultiCellSelection).toBe(false);
}, TIMEOUT);

test('cell_selection_runtime_error_propagates_through_shift_arrow_range', async () => {
  const arm = await inCell();
  const base = arm.state.selection!;
  const moved = { ...base.focus, offset: base.focus.offset + 1 };
  Object.assign(arm.engine, {
    cellSelection: () => { throw new WebAssembly.RuntimeError('unreachable'); },
  });
  expect(() => resolveShiftArrowCellRange(arm.engine, base, moved, 'character', 'forward'))
    .toThrow(WebAssembly.RuntimeError);
  Object.assign(arm.engine, {
    cellSelection: () => { throw new TypeError('transient'); },
  });
  expect(resolveShiftArrowCellRange(arm.engine, base, moved, 'character', 'forward')).toBeNull();
}, TIMEOUT);

test('multi_cell_range_reports_one_rect_per_selected_cell', async () => {
  const arm = await inCell();
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const { frame } = layout(arm);
  const rects = readResidentCellSelectionRects(arm.engine, frame, arm.engine.cellSelection());
  expect(rects?.length).toBe(4);
  for (const rect of rects!) {
    expect(rect.pageIndex).toBe(0);
    expect(rect.width).toBeGreaterThan(0);
    expect(rect.height).toBeGreaterThan(0);
  }
  expect(readResidentCellSelectionRects(arm.engine, frame, null)).toBeNull();
}, TIMEOUT);

test('select_row_from_a_middle_cell_then_merge_and_shade_apply_to_the_whole_row', async () => {
  const wide = paragraph('Before') + '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
    + `<w:tr>${cell('A') + cell('B') + cell('C')}</w:tr><w:tr>${cell('D') + cell('E') + cell('F')}</w:tr></w:tbl>` + paragraph('After');
  const arm = await inCell(wide, 'B');
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 2 } });
  const shaded = execute(arm, command(arm, 'setTableCellShading', { color: 'FF0000' }));
  expect(shaded.status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells.map((entry) => entry.tcPr?.backgroundColor)).toEqual(['FF0000', 'FF0000', 'FF0000']);
  expect(payload(arm)!.rows[1]!.cells.map((entry) => entry.tcPr?.backgroundColor)).toEqual([undefined, undefined, undefined]);
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
  const merged = execute(arm, command(arm, 'mergeTableCells', {}));
  expect(merged.status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells).toHaveLength(1);
  expect(tableAnchors(payload(arm)!).anchors.filter((anchor) => anchor.row === 0)).toMatchObject([{ column: 0, colspan: 3 }]);
  expect(payload(arm)!.rows[1]!.cells).toHaveLength(3);
}, TIMEOUT);

test('merged_cell_range_reports_one_rect_per_distinct_cell_without_overlap', async () => {
  const merged = paragraph('Before') + table([
    cell('Merged', '<w:gridSpan w:val="2"/>'),
    cell('C') + cell('D'),
  ]) + paragraph('After');
  const arm = await inCell(merged, 'Merged');
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const { frame } = layout(arm);
  const rects = readResidentCellSelectionRects(arm.engine, frame, arm.engine.cellSelection());
  expect(rects?.length).toBe(3);
  for (let first = 0; first < (rects?.length ?? 0); first += 1) {
    for (let second = first + 1; second < (rects?.length ?? 0); second += 1) {
      const left = rects![first]!;
      const right = rects![second]!;
      const overlaps = left.pageIndex === right.pageIndex &&
        left.x < right.x + right.width && right.x < left.x + left.width &&
        left.y < right.y + right.height && right.y < left.y + left.height;
      expect(overlaps).toBe(false);
    }
  }
}, TIMEOUT);

const sized = (text: string, size: number) => `<w:tc><w:tcPr/><w:p><w:r><w:rPr><w:sz w:val="${size}"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:tc>`;

function cellText(arm: CommandArm, texts: string[]) {
  const stories = texts.map((text) => arm.engine.geometryReader.storyIds()
    .find((story) => story.includes(':t') && arm.engine.paragraphs(story)[0]?.text === text)!);
  return () => stories.map((story) => {
    const paragraph = arm.engine.paragraphs(story)[0]!;
    return arm.engine.selectionContext({ story, start: { paraId: paragraph.paraId, offset: 0 }, end: { paraId: paragraph.paraId, offset: paragraph.text.length } });
  });
}

test('formatting_commands_cover_every_selected_cell_and_undo_restores_the_original_sizes', async () => {
  const arm = await inCell(paragraph('Before') + table([sized('A', 20) + sized('B', 28), cell('C') + cell('D')]) + paragraph('After'));
  const read = cellText(arm, ['A', 'B', 'C', 'D']);
  const before = arm.engine.paragraphs('body').map((entry) => entry.paraId);
  const body = () => before.map((paraId) => arm.engine.selectionContext({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } }));
  const outside = body();
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const at = () => arm.state.selection!;

  arm.engine.addUndoBoundary();
  expect(execute(arm, command(arm, 'formatRange', { selection: at(), delta: { fontSize: 12 } })).status).toBe('applied');
  expect(read().map((context) => context.fontSize)).toEqual([24, 24, 24, 24]);
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(read().map((context) => context.fontSize)).toEqual([20, 28, null, null]);
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');

  for (const [kind, payload, key] of [
    ['toggleMark', { mark: { type: 'bold' } }, 'bold'],
    ['toggleMark', { mark: { type: 'subscript' } }, 'subscript'],
    ['toggleStrike', {}, 'strike'],
  ] as const) {
    arm.engine.addUndoBoundary();
    expect(execute(arm, command(arm, kind, payload as never)).status).toBe('applied');
    expect(read().map((context) => context[key])).toEqual([true, true, true, true]);
    expect(arm.state.storedMarks).toBeNull();
  }
  arm.engine.addUndoBoundary();
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } })).status).toBe('applied');
  expect(read().map((context) => context.bold)).toEqual([false, false, false, false]);
  arm.engine.addUndoBoundary();
  expect(execute(arm, command(arm, 'clearFormatting', {})).status).toBe('applied');
  expect(read().map((context) => [context.strike, context.subscript, context.fontSize])).toEqual(
    [0, 1, 2, 3].map(() => [false, false, null]));
  expect(body()).toEqual(outside);
}, TIMEOUT);

test('an_explicit_format_range_in_another_row_formats_only_the_requested_text', async () => {
  const arm = await inCell(paragraph('Before') + table([cell('A') + cell('B'), cell('Charlie') + cell('D')]));
  const outside = cellText(arm, ['A', 'B', 'D']);
  const story = tableAnchors(payload(arm)!).anchors[2]!.story;
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });

  expect(execute(arm, command(arm, 'formatRange', {
    selection: selection(paraId, 1, 4, story), delta: { bold: true },
  })).status).toBe('applied');
  expect(arm.engine.storySegments(story).filter((segment) => segment.kind === 'text')
    .map(({ text, attributes }) => [text, attributes.bold === true]))
    .toEqual([['C', false], ['har', true], ['lie', false]]);
  expect(outside().map((context) => context.bold)).toEqual([false, false, false]);
}, TIMEOUT);

test('bold_toggles_direct_and_nested_cell_text_in_the_same_direction', async () => {
  const boldParagraph = (text: string) => `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const nestedTable = table([cell('Nested') + cell('')]);
  const arm = await inCell(paragraph('Before') + table([
    `<w:tc><w:tcPr/>${boldParagraph('A')}${nestedTable}<w:p/></w:tc>` +
    `<w:tc><w:tcPr/>${boldParagraph('B')}</w:tc>`,
  ]));
  const [first, second] = tableAnchors(payload(arm)!).anchors;
  const nested = tableAnchors(arm.engine.tablePayload(first!.story, 0) as unknown as TablePayload).anchors[0]!;
  const bold = () => [first!, nested, second!].flatMap(({ story }) => arm.engine.storySegments(story)
    .filter((segment) => segment.kind === 'text')
    .map(({ text, attributes }) => [text, attributes.bold === true]));
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');

  expect(bold()).toEqual([['A', true], ['Nested', false], ['B', true]]);
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } })).status).toBe('applied');
  expect(bold()).toEqual([['A', false], ['Nested', false], ['B', false]]);
}, TIMEOUT);

test('suggested_cell_formatting_refuses_in_preflight_when_a_nested_cell_has_an_inline_control', async () => {
  const control = '<w:sdt><w:sdtPr><w:id w:val="42"/></w:sdtPr><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>';
  const nestedTable = table([`<w:tc><w:tcPr/><w:p>${control}</w:p></w:tc>` + cell('')]);
  const arm = await inCell(paragraph('Before') + table([
    cell('A') + `<w:tc><w:tcPr/>${paragraph('B')}${nestedTable}<w:p/></w:tc>`,
  ]));
  const first = tableAnchors(payload(arm)!).anchors[0]!.story;
  const before = arm.engine.storySegments(first);
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const intent = command(arm, 'formatRange', {
    selection: arm.state.selection!, delta: { fontSize: 12 },
    suggesting: { name: 'Writer', date: '2026-10-01T12:00:00Z' },
  });

  expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent)))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(arm.engine.storySegments(first)).toEqual(before);
}, TIMEOUT);

test('formatting_an_empty_multi_cell_selection_keeps_stored_caret_marks', async () => {
  const empty = '<w:tc><w:tcPr/><w:p/></w:tc>';
  const arm = await inCell(paragraph('Before') + table([empty + empty]), '');
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'italic' } })).status).toBe('noop');
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const stored = arm.state.storedMarks;
  expect(stored?.delta).toEqual({ italic: true });

  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } }))).toMatchObject({
    status: 'noop', editState: { toolbar: { bold: false, italic: true } },
  });
  expect(arm.state.storedMarks).toEqual(stored);
}, TIMEOUT);

test('worker_formatting_stores_marks_outside_the_rectangle_and_keeps_them_in_empty_cells', async () => {
  const arm = await inCell();
  const selectedRow = cellText(arm, ['A', 'B']);
  const story = tableAnchors(payload(arm)!).anchors[2]!.story!;
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });

  expect(execute(arm, command(arm, 'formatRange', {
    selection: selection(paraId, 0, 0, story), delta: { bold: true },
  }))).toMatchObject({ status: 'noop', editState: { toolbar: { bold: true } } });
  expect(selectedRow().map((context) => context.bold)).toEqual([false, false]);
  expect(arm.state.storedMarks).toMatchObject({ story, paraId, delta: { bold: true } });

  const empty = '<w:tc><w:tcPr/><w:p/><w:p/></w:tc>';
  const emptyArm = await inCell(paragraph('Before') + table([empty + empty]), '');
  expect(execute(emptyArm, command(emptyArm, 'toggleMark', { mark: { type: 'italic' } })).status).toBe('noop');
  expect(execute(emptyArm, command(emptyArm, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  const stored = emptyArm.state.storedMarks;
  expect(stored?.delta).toEqual({ italic: true });

  expect(execute(emptyArm, command(emptyArm, 'toggleMark', { mark: { type: 'bold' } }))).toMatchObject({
    status: 'noop', editState: { toolbar: { bold: false, italic: true } },
  });
  expect(emptyArm.state.storedMarks).toEqual(stored);
}, TIMEOUT);

test('multi_cell_formatting_converges_with_concurrent_typing_and_undo_preserves_the_insertion', async () => {
  const bodyXml = paragraph('Before') + table([
    sized('Alpha', 20) + sized('Beta', 28), cell('Gamma') + cell('Delta'),
  ]) + paragraph('After');
  const a = await inCell(bodyXml, 'Alpha');
  const b = await openEngine([], { bodyXml, clientId: 8102, checkpoint: a.engine.encodeState() });
  const stories = tableAnchors(payload(a)!).anchors.map(({ story }) => story!);
  const read = ({ engine }: CommandArm) => stories.map((story) => engine.storySegments(story)
    .filter((segment) => segment.kind === 'text')
    .flatMap(({ text, attributes }) => Array.from(text, (character) => ({ character, attributes }))));
  const exchange = () => {
    const fromA = a.engine.encodeStateAsUpdate(b.engine.encodeStateVector());
    const fromB = b.engine.encodeStateAsUpdate(a.engine.encodeStateVector());
    a.engine.applyUpdate(fromB);
    b.engine.applyUpdate(fromA);
  };

  expect(execute(a, command(a, 'selectTableCells', { target: 'table' })).status).toBe('noop');
  expect(execute(a, command(a, 'formatRange', {
    selection: a.state.selection!, delta: { bold: true, fontSize: 12 },
  })).status).toBe('applied');
  const story = stories[2]!;
  const paraId = b.engine.paragraphs(story)[0]!.paraId;
  expect(execute(b, command(b, 'insertText', { selection: selection(paraId, 2, 2, story), text: 'X' })).status).toBe('applied');
  const typed = read(b);

  exchange();
  const merged = read(a);
  expect(read(b)).toEqual(merged);
  expect(merged.map((cell) => cell.map(({ character }) => character).join('')))
    .toEqual(['Alpha', 'Beta', 'GaXmma', 'Delta']);
  for (const { character, attributes } of merged.flat()) {
    if (character !== 'X') expect(attributes).toMatchObject({ bold: true, fontSize: { size: 24 } });
  }

  expect(execute(a, command(a, 'undo', {})).status).toBe('applied');
  expect(read(a)).toEqual(typed);
  exchange();
  expect(read(a)).toEqual(typed);
  expect(read(b)).toEqual(typed);
}, TIMEOUT);

test('formatting_a_caret_in_one_cell_stores_marks_without_touching_the_cell', async () => {
  const arm = await inCell();
  const read = cellText(arm, ['A', 'B']);
  expect(execute(arm, command(arm, 'toggleStrike', {}))).toMatchObject({ status: 'noop', editState: { toolbar: { strike: true } } });
  expect(arm.state.storedMarks?.delta).toEqual({ strike: true });
  expect(read().map((context) => context.strike)).toEqual([false, false]);
}, TIMEOUT);
