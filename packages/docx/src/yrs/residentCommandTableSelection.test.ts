import { afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { loadRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import type { TextRunPrimitive } from '../layout/render/displayList';
import { applyDocxCommand, preflightDocxCommand } from './residentCommandActions';
import { resolveShiftArrowCellRange, selectedCellRanges } from './residentCommandTableSelection';
import { readClipboardSlice } from './clipboardFragment';
import { readResidentCellSelectionRects, readResidentFrameGeometry } from './residentObjectGeometry';
import type { DocxCommandEnvelope, DocxCommandSelection } from './residentCommandProtocol';
import { cellsInRange, storyOffsetForLoc, tableAnchors, type TablePayload } from './storyPlainText';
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

function layout(arm: CommandArm, properties = {}) {
  arm.engine.layoutDocumentWithRegionsRetained(JSON.stringify({
    bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties }] },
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
  // Selected cells leave a caret in the text: only the table context tells them apart.
  expect(tabled.editState?.toolbar?.hasSelection).toBe(false);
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

test('a_row_that_starts_late_is_highlighted_over_its_cells_in_a_pasted_table_too', async () => {
  const late = '<w:trPr><w:gridBefore w:val="1"/></w:trPr>';
  const three = table([cell('A') + cell('B') + cell('C'), late + cell('D') + cell('E')]).replace('</w:tblGrid>', '<w:gridCol w:w="2000"/></w:tblGrid>');
  const arm = await openEngine([], { bodyXml: paragraph('Before') + three + paragraph('After') });
  const [first, last] = [arm.engine.paragraphs('body')[0]!, arm.engine.paragraphs('body').at(-1)!];
  const ends = [{ story: 'body', paraId: first.paraId, offset: 0 }, { story: 'body', paraId: last.paraId, offset: last.text.length }] as const;
  const [from, to] = ends.map((end) => storyOffsetForLoc(arm.engine.geometryReader, end));
  const reader = { storySegments: (story: string) => arm.engine.geometryReader.storySegments(story), tablePayload: (story: string, index: number) => arm.engine.tablePayload(story, index) };
  const { fragment } = readClipboardSlice(reader as never, { story: 'body', from: from!, to: to! });
  expect(execute(arm, command(arm, 'pasteFragment', { selection: { anchor: ends[1], focus: ends[1] }, fragment: JSON.parse(JSON.stringify(fragment)) }))).toMatchObject({ status: 'applied' });
  const { frame } = layout(arm);
  const letters = (text: string) => frame.pages.flatMap((page) => page.page.primitives).filter((primitive): primitive is TextRunPrimitive => primitive.kind === 'text' && primitive.text === text);
  expect(['A', 'B', 'C', 'D', 'E'].map((text) => letters(text).length)).toEqual([2, 2, 2, 2, 2]);
  const { objects } = await readResidentFrameGeometry(arm.engine, frame, null, 1);
  const pasted = objects.filter(({ kind, cell: placed }) => kind === 'cell' && placed!.table === 'body#1');
  const named = (text: string) => pasted.find(({ story }) => arm.engine.paragraphs(story)[0]!.text === text)!;
  const under = (rects: readonly { x: number; y: number; width: number; height: number }[]) => ['A', 'B', 'C', 'D', 'E'].filter((text) => {
    const run = letters(text).at(-1)!;
    return rects.some(({ x, y, width, height }) => run.x + run.width / 2 > x && run.x + run.width / 2 < x + width && run.baselineY - 3 > y && run.baselineY - 3 < y + height);
  });
  expect(pasted.map(({ rects }) => under(rects))).toEqual([['A'], ['B'], ['C'], ['D'], ['E']]);
  for (const [target, cells] of [['row', ['D', 'E']], ['column', ['B', 'D']]] as const) {
    execute(arm, command(arm, 'selectTableCells', { target, cells: { anchor: named('D').handle, head: named('D').handle } }));
    expect(selectedTexts(arm)).toEqual([...cells]);
    expect(under(readResidentCellSelectionRects(arm.engine, frame, arm.engine.cellSelection())!)).toEqual([...cells]);
  }
}, TIMEOUT);

function randomSource(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = Math.imul(state ^ (state >>> 15), state | 1);
    state ^= state + Math.imul(state ^ (state >>> 7), state | 61);
    return ((state ^ (state >>> 14)) >>> 0) % below;
  };
}

/** A table with merged cells, rows that start late or end early, tables in cells, borders missing here and there, in either direction. */
function randomTable(pick: (below: number) => number): string {
  const columns = 2 + pick(3);
  const rows = 2 + pick(3);
  let named = 0;
  const line = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
  const borders = [['top', 'left', 'bottom', 'right', 'insideH', 'insideV'], ['top', 'left', 'bottom', 'right', 'insideH'], ['insideV'], []][pick(4)]!;
  const properties = `<w:tblPr>${pick(3) === 0 ? '<w:bidiVisual/>' : ''}<w:tblBorders>${borders.map(line).join('')}</w:tblBorders></w:tblPr>`;
  const grid = (count: number, width: number) => `<w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(count)}</w:tblGrid>`;
  const tall = new Map<number, { span: number; left: number }>();
  let xml = '';
  for (let row = 0; row < rows; row += 1) {
    const before = !tall.has(0) && pick(4) === 0 ? 1 : 0;
    const after = [...tall].every(([start, { span }]) => start + span < columns) && columns - before > 1 && pick(4) === 0 ? 1 : 0;
    let cells = '';
    for (let column = before; column < columns - after;) {
      const over = tall.get(column);
      if (over) {
        cells += `<w:tc><w:tcPr><w:gridSpan w:val="${over.span}"/><w:vMerge/></w:tcPr><w:p/></w:tc>`;
        if (--over.left === 0) tall.delete(column);
        column += over.span;
        continue;
      }
      const span = column + 2 <= columns - after && !tall.has(column + 1) && pick(4) === 0 ? 2 : 1;
      const down = row < rows - 1 && pick(5) === 0;
      if (down) tall.set(column, { span, left: 1 + pick(rows - 1 - row) });
      const nested = pick(8) === 0 ? `<w:tbl>${properties}${grid(2, 600)}<w:tr>${cell(`n${named++}`)}${cell(`n${named++}`)}</w:tr></w:tbl><w:p/>` : '';
      cells += `<w:tc><w:tcPr><w:gridSpan w:val="${span}"/>${down ? '<w:vMerge w:val="restart"/>' : ''}</w:tcPr>${paragraph(`c${named++}`)}${nested}</w:tc>`;
      column += span;
    }
    xml += `<w:tr><w:trPr>${before ? '<w:gridBefore w:val="1"/>' : ''}${after ? '<w:gridAfter w:val="1"/>' : ''}</w:trPr>${cells}</w:tr>`;
  }
  return `<w:tbl>${properties}${grid(columns, 1800)}${xml}</w:tbl>`;
}

test('the_highlight_of_any_table_is_over_the_cells_that_commands_change', async () => {
  let [compared, emptied] = [0, 0];
  for (let seed = 1; seed <= 60; seed += 1) {
    const pick = randomSource(seed * 7919);
    const xml = randomTable(pick);
    const arm = await openEngine([], { bodyXml: paragraph('Before') + xml + paragraph('After') });
    const { frame } = layout(arm);
    const spots = frame.pages.flatMap((page, pageIndex) => page.page.primitives.flatMap((primitive) =>
      primitive.kind === 'text' && /^[cn]\d+$/.test(primitive.text) ? [{ text: primitive.text, pageIndex, x: primitive.x + primitive.width / 2, y: primitive.baselineY - 3 }] : []));
    type Box = { pageIndex: number; x: number; y: number; width: number; height: number };
    const under = (boxes: readonly Box[]) => spots.filter(({ pageIndex, x, y }) => boxes.some((box) =>
      box.pageIndex === pageIndex && x > box.x && x < box.x + box.width && y > box.y && y < box.y + box.height)).map(({ text }) => text).sort();
    const holds = (story: string) => arm.engine.geometryReader.storyIds().filter((id) => id === story || id.startsWith(`${story}:`))
      .map((id) => arm.engine.paragraphs(id)[0]!.text).filter(Boolean).sort();
    const { objects } = await readResidentFrameGeometry(arm.engine, frame, null, 1);
    const cells = objects.filter(({ kind }) => kind === 'cell');
    expect([seed, cells.map(({ rects }) => under(rects))]).toEqual([seed, cells.map(({ story }) => holds(story))]);
    const outer = cells.filter(({ cell: placed }) => placed!.table === 'body#0');
    const grid = (placed: object) => (placed as { grid?: { column: number } }).grid;
    expect([seed, outer.map(({ story, cell: placed }) => [story, placed!.row, (grid(placed!) ?? placed!).column])])
      .toEqual([seed, tableAnchors(payload(arm)!).anchors.map(({ story, row, column }) => [story!, row, column])]);
    for (const target of ['row', 'column'] as const) {
      const [anchor, head] = [outer[pick(outer.length)]!, outer[pick(outer.length)]!];
      execute(arm, command(arm, 'selectTableCells', { target, cells: { anchor: anchor.handle, head: head.handle } }));
      const range = arm.engine.cellSelection();
      if (!range || !selectedCellRanges(arm.engine, arm.state.selection!.focus)) continue;
      const boxes = readResidentCellSelectionRects(arm.engine, frame, range)!;
      compared += 1;
      const covered = cellsInRange(tableAnchors(payload(arm)!).anchors, range).map(({ story }) => story!);
      const at = [seed, target, xml];
      expect([...at, under(boxes)]).toEqual([...at, covered.flatMap(holds).sort()]);
      expect([...at, selectedTexts(arm).sort()]).toEqual([...at, covered.map((story) => arm.engine.paragraphs(story)[0]!.text).filter(Boolean).sort()]);
      expect(execute(arm, command(arm, 'setTableCellShading', { color: target === 'row' ? 'FF0000' : '00FF00' })).status).toBe('applied');
      const shaded = payload(arm)!.rows.flatMap((row) => row.cells).filter(({ tcPr }) => tcPr?.backgroundColor === (target === 'row' ? 'FF0000' : '00FF00'));
      expect([...at, shaded.map(({ story }) => story!).sort()]).toEqual([...at, [...covered].sort()]);
      if (target === 'row') continue;
      const kept = outer.map(({ story }) => story).filter((story) => !covered.includes(story));
      const before = kept.map((story) => arm.engine.paragraphs(story)[0]!.text);
      execute(arm, command(arm, 'deleteForward', { count: 1 }));
      expect([...at, covered.map((story) => arm.engine.paragraphs(story)[0]!.text)]).toEqual([...at, covered.map(() => '')]);
      expect([...at, kept.map((story) => arm.engine.paragraphs(story)[0]!.text)]).toEqual([...at, before]);
      const empty = layout(arm).frame;
      const placed = (boxes: readonly Box[]) => boxes.map((box) => [box.pageIndex, box.x, box.y, box.width, box.height].map(Math.round).join(' ')).sort();
      const own = (await readResidentFrameGeometry(arm.engine, empty, null, 1)).objects.filter(({ kind, story }) => kind === 'cell' && covered.includes(story));
      expect([...at, placed(readResidentCellSelectionRects(arm.engine, empty, range)!)]).toEqual([...at, placed(own.flatMap(({ rects }) => rects))]);
      expect([...at, own.length, own.every(({ rects }) => rects.length > 0)]).toEqual([...at, covered.length, true]);
      emptied += 1;
    }
    closeCommandEngines();
  }
  expect([compared >= 90, emptied >= 40]).toEqual([true, true]);
}, 180_000);

test('a_drag_over_rows_projects_the_document_once', async () => {
  const arm = await openEngine([], { bodyXml: paragraph('Before') + table([cell('A') + cell('B'), cell('C') + cell('D')]) + paragraph('After') });
  const { pick } = await picker(arm);
  pick('row', 'A');
  const read = spyOn(arm.engine.geometryReader, 'storySegments');
  pick('row', 'A', 'C');
  expect(selectedTexts(arm)).toEqual(['A', 'B', 'C', 'D']);
  const again = read.mock.calls.filter(([story]) => story === 'body').length;
  execute(arm, command(arm, 'setTableCellShading', { color: 'FF0000' }));
  read.mockClear();
  pick('row', 'A', 'C');
  expect([again, read.mock.calls.filter(([story]) => story === 'body').length > 0]).toEqual([0, true]);
  read.mockRestore();
}, TIMEOUT);

test('select_table_cells_covers_every_cell_when_a_corner_cell_is_merged', async () => {
  const footer = await inCell(paragraph('Before') + table([cell('A') + cell('B'), cell('C') + cell('D'), wide('Sum')]) + paragraph('After'));
  execute(footer, command(footer, 'selectTableCells', { target: 'table' }));
  expect(selectedTexts(footer)).toEqual(['A', 'B', 'C', 'D', 'Sum']);
  const title = await inCell(paragraph('Before') + table([wide('Title'), cell('A') + cell('B'), cell('C') + cell('D')]) + paragraph('After'), 'B');
  execute(title, command(title, 'selectTableCells', { target: 'column' }));
  expect(selectedTexts(title)).toEqual(['B', 'D']);
}, TIMEOUT);

test('select_table_and_shading_reach_every_cell_between_a_merged_first_and_last_row', async () => {
  const rows = [wide('Title'), cell('A') + cell('B'), cell('C') + cell('D'), wide('Sum')];
  for (const [from, count] of [['Title', 4], ['A', 4], ['D', 4], ['Sum', 4], ['Title', 3], ['D', 3]] as const) {
    const arm = await inCell(paragraph('Before') + table(rows.slice(0, count)) + paragraph('After'), from);
    const texts = ['Title', 'A', 'B', 'C', 'D', 'Sum'].slice(0, count + 2);
    execute(arm, command(arm, 'selectTableCells', { target: 'table' }));
    execute(arm, command(arm, 'setTableCellShading', { color: 'FF0000' }));
    expect(payload(arm)!.rows.flatMap((row) => row.cells).map(({ tcPr }) => tcPr?.backgroundColor)).toEqual(texts.map(() => 'FF0000'));
    expect(selectedTexts(arm)).toEqual(texts);
  }
}, TIMEOUT);

test('select_table_marks_the_cells_that_shading_changes_when_a_row_is_longer_than_the_others', async () => {
  const short = '<w:trPr><w:gridAfter w:val="1"/></w:trPr>';
  const bodyXml = paragraph('Before') + table([short + cell('A') + cell('B'), cell('C') + cell('D') + cell('E'), short + cell('F') + cell('G')]) + paragraph('After');
  for (const from of ['A', 'D', 'E', 'G']) for (const target of ['table', 'column', 'row'] as const) {
    const arm = await inCell(bodyXml, from);
    execute(arm, command(arm, 'selectTableCells', { target }));
    // What the highlight covers, also when it misses the cell with the cursor.
    const marked = cellsInRange(tableAnchors(payload(arm)!).anchors, arm.engine.cellSelection()!)
      .map(({ story }) => arm.engine.paragraphs(story!)[0]!.text);
    expect(marked).toContain(from);
    execute(arm, command(arm, 'setTableCellShading', { color: 'FF0000' }));
    const shaded = tableAnchors(payload(arm)!).anchors.filter((_, index) =>
      payload(arm)!.rows.flatMap((row) => row.cells)[index]!.tcPr?.backgroundColor === 'FF0000').map(({ story }) => arm.engine.paragraphs(story!)[0]!.text);
    expect(shaded).toEqual(marked);
  }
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

test('a_tab_stop_change_behind_a_table_leaves_its_cells_and_one_over_it_keeps_the_other_stops_of_each', async () => {
  const stop = (position: number) => ({ position, alignment: 'left' as const });
  for (const over of [false, true]) {
    const held = table([cell('In')]);
    const arm = await openEngine([], { bodyXml: over ? paragraph('One') + held + paragraph('Two') : held + paragraph('One') + paragraph('Two') });
    const { engine } = arm;
    const [one, two] = engine.paragraphs('body').map(({ paraId }) => paraId) as [string, string];
    const inside = engine.geometryReader.storyIds().find((story) => engine.paragraphs(story).some(({ text }) => text === 'In'))!;
    for (const [story, paraId, tabs] of [['body', one, [stop(720)]], ['body', two, [stop(720)]], [inside, engine.paragraphs(inside)[0]!.paraId, [stop(720), stop(1440)]]] as const) {
      const at = { paraId, offset: 0 };
      engine.setParagraphAttrs({ story, start: at, end: at }, { tabs: [...tabs] });
    }
    // The table takes one place in front of the paragraph behind it.
    execute(arm, command(arm, 'select', { selection: {
      anchor: { story: 'body', paraId: one, offset: over ? 0 : 1 }, focus: { story: 'body', paraId: two, offset: over ? 4 : 3 } } }));
    const change = (kind: 'removeTabStop' | 'setTabStops', payload: object) => {
      expect(execute(arm, command(arm, kind, { ...payload, expectVersion: engine.proposalEngine.version() } as never)).status).toBe('applied');
      return ['body', inside].map((story) => engine.paragraphs(story).map(({ properties }) => properties.tabs ?? []));
    };
    expect([over, change('removeTabStop', { positionTwips: 720 })]).toEqual([over, [[[], []], [over ? [stop(1440)] : [stop(720), stop(1440)]]]]);
    expect([over, change('setTabStops', { tabs: [stop(2880)] })]).toEqual([over, [[[stop(2880)], [stop(2880)]],
      [over ? [stop(1440), stop(2880)] : [stop(720), stop(1440)]]]]);
    closeCommandEngines();
  }
}, TIMEOUT);

test('a_tab_stop_change_writes_each_run_around_a_table_once_and_the_other_stops_as_they_were', async () => {
  const stops = '<w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/><w:tab w:val="end" w:pos="1440"/><w:tab w:val="start" w:pos="2160" w:leader="dot"/></w:tabs></w:pPr>';
  const line = `<w:p>${stops}<w:r><w:t>Line</w:t></w:r></w:p>`;
  const arm = await openEngine([], { bodyXml: line.repeat(20) + table([`<w:tc><w:tcPr/>${line}</w:tc>`]) + line.repeat(20) });
  const { engine } = arm, body = engine.paragraphs('body');
  const stored = () => engine.geometryReader.storyIds().flatMap((story) => engine.paragraphs(story)).map(({ properties }) => properties.tabs as unknown[]);
  const before = stored();
  expect(before).toHaveLength(41);
  expect(JSON.stringify(before[0])).toContain('"end"');
  execute(arm, command(arm, 'select', { selection: {
    anchor: { story: 'body', paraId: body[0]!.paraId, offset: 0 }, focus: { story: 'body', paraId: body.at(-1)!.paraId, offset: 4 } } }));
  const writes = spyOn(engine, 'setParagraphAttrs');
  const change = (kind: 'removeTabStop' | 'setTabStops', payload: object) => {
    writes.mockClear();
    expect(execute(arm, command(arm, kind, { ...payload, expectVersion: engine.proposalEngine.version() } as never)).status).toBe('applied');
    // In front of the table, right behind it, the rest, and the cell.
    expect(writes).toHaveBeenCalledTimes(4);
    return stored();
  };
  expect(change('removeTabStop', { positionTwips: 720 })).toEqual(before.map((tabs) => tabs.slice(1)));
  const added = { position: 2880, alignment: 'left' };
  expect(change('setTabStops', { tabs: [{ position: 1440, alignment: 'right' }, { position: 2160, alignment: 'left', leader: 'dot' }, added] }))
    .toEqual(before.map((tabs) => [...tabs.slice(1), added]));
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

test('paragraph_formatting_changes_no_selected_cell_inside_a_content_locked_control', async () => {
  const locked = (lock: string) => `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${table([cell('A') + cell('B')])}</w:sdtContent></w:sdt>`;
  for (const [lock, centered] of [['contentLocked', []], ['sdtContentLocked', []], ['sdtLocked', ['A', 'B']]] as const) {
    const arm = await inCell(paragraph('Before') + locked(lock) + paragraph('After'));
    expect(execute(arm, command(arm, 'selectTableCells', { target: 'row' })).status).toBe('noop');
    expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe(centered.length > 0 ? 'applied' : 'refused');
    expect(arm.engine.geometryReader.storyIds().flatMap((story) => arm.engine.paragraphs(story))
      .filter(({ properties }) => properties.alignment === 'center').map(({ text }) => text).sort()).toEqual([...centered]);
  }
}, TIMEOUT);

test('delete_and_paragraph_formatting_take_every_selected_cell_of_a_table_with_a_late_row', async () => {
  const late = '<w:trPr><w:gridBefore w:val="1"/></w:trPr>' + cell('C');
  const arm = await inCell(paragraph('Before') + table([cell('A') + cell('B'), late]) + paragraph('After'));
  execute(arm, command(arm, 'selectTableCells', { target: 'table' }));
  expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe('applied');
  expect(tableAnchors(payload(arm)!).anchors.map(({ story }) => arm.engine.paragraphs(story!)[0]!.properties.alignment ?? null))
    .toEqual(['center', 'center', 'center']);
  for (const kind of ['deleteForward', 'deleteBackward'] as const) {
    const rows = await inCell(paragraph('Before') + table([cell('A1') + cell('B1') + cell('C1'),
      '<w:trPr><w:gridBefore w:val="1"/></w:trPr>' + cell('D1') + cell('E1')]) + paragraph('After'), 'D1');
    execute(rows, command(rows, 'selectTableCells', { target: 'row' }));
    expect(selectedTexts(rows)).toEqual(['D1', 'E1']);
    expect(execute(rows, command(rows, kind, { count: 1 })).status).toBe('applied');
    expect(cellTexts(rows)).toEqual(['A1', 'B1', 'C1', '', '']);
    expect(rows.engine.undo()).toBe(true);
    expect(cellTexts(rows)).toEqual(['A1', 'B1', 'C1', 'D1', 'E1']);
  }
}, TIMEOUT);

test('paragraph_formatting_of_selected_cells_reaches_the_table_in_one_of_them', async () => {
  const nested = `<w:tc><w:tcPr/>${table([cell('N1') + cell('N2')])}${paragraph('Tail')}</w:tc>`;
  const arm = await inCell(paragraph('Before') + table([nested + cell('B'), cell('C') + cell('D')]) + paragraph('After'), 'N1');
  const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  arm.engine.setCellSelection({ anchor: at, head: { ...at, column: 1 } });
  expect(execute(arm, command(arm, 'setParagraphAttrs', { attrs: { alignment: 'center' } })).status).toBe('applied');
  const centered = arm.engine.geometryReader.storyIds().flatMap((story) => arm.engine.paragraphs(story))
    .filter(({ properties }) => properties.alignment === 'center').map(({ text }) => text);
  expect(centered.sort()).toEqual(['B', 'N1', 'N2', 'Tail']);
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

test('every cell of a table in two text columns has a box where each part of it is drawn', async () => {
  await loadRustDisplayListQueryEngine();
  const long = (text: string, properties = '') => cell(text, properties).replace('</w:tc>', `${paragraph(text).repeat(20)}</w:tc>`);
  const image = paragraph('').replace('<w:t></w:t>', '<w:br/>'.repeat(3));
  const rows = [0, 1, 2, 3, 4, 5].map((row) => cell(`L${row}`) + cell(`R${row}`));
  const nested = table([cell('n') + cell('m')]).replaceAll('w:w="2000"', 'w:w="500"') + paragraph('z');
  const contents: [string, readonly string[], number][] = [['rows', rows, 26], ['a repeated header', [`<w:trPr><w:tblHeader/></w:trPr>${rows[0]}`, ...rows.slice(1)], 26],
    ['long beside short', [rows[0]!, long('A') + cell('B'), rows[2]!], 18], ['short beside long', [rows[0]!, cell('A') + long('B'), rows[2]!], 18], ['two long ones', [rows[0]!, long('A') + long('B'), rows[2]!], 18],
    ['one row, long beside short', [long('A') + cell('B')], 20], ['one row, short beside long', [cell('A') + long('B')], 20], ['one row, two long ones', [long('A') + long('B')], 20],
    ['one row, short text at the bottom', [long('A') + cell('B', '<w:vAlign w:val="bottom"/>')], 20], ['one row, a break before the text', [long('A') + cell('B').replace('<w:p>', `${image.repeat(3)}<w:p>`)], 20],
    ['one row over three pages', [cell('A') + long('B').replace('</w:tc>', `${paragraph('C').repeat(70)}</w:tc>`)], 20], ['a nested table in the later part', [cell('A') + long('B').replace('</w:tc>', `${nested}</w:tc>`)], 20]];
  const all = (xml: string) => xml, upright = (xml: string) => xml.replace(/<w:(top|bottom|insideH) [^>]*>/g, ''), none = (xml: string) => xml.replace(/<w:tblBorders>.*?<\/w:tblBorders>/g, '');
  for (const [name, content, before] of contents) for (const borders of [all, upright, none]) for (const order of ['', '<w:bidiVisual/>']) {
    const drawn = borders(table([...content])).replace('<w:tblPr>', `<w:tblPr>${order}`).replaceAll('w:w="2000"', 'w:w="1500"');
    const arm = await openEngine([], { bodyXml: paragraph('x').repeat(before) + drawn + paragraph('After') });
    const { frame } = layout(arm, { columnCount: 2, columnSpace: 360 });
    const { objects } = await readResidentFrameGeometry(arm.engine, frame, null, 1);
    const at = `${name}, ${borders === all ? 'all' : borders === upright ? 'upright' : 'no'} borders${order && ', right to left'}`;
    // What is painted of the table in each text column of the page, and of each of its cells.
    const column = (x: number) => x < 408 ? 0 : 1;
    const painted = [[Infinity, -Infinity], [Infinity, -Infinity]] as [number, number][];
    const parts = new Map<string, { x: number; y: number; w: number; h: number }>();
    for (const primitive of frame.pages[0]!.page.primitives as TextRunPrimitive[]) {
      if (!primitive.table || primitive.table.parentTableId) continue;
      const { x1, y1, y2 } = primitive as unknown as { x1: number; y1: number; y2: number };
      const { x = 0, y = 0, w = 0, h = 0 } = primitive.clipGroup?.clip ?? {};
      const line = x1 !== undefined;
      if (!line && !primitive.clipGroup?.clip) continue;
      const part = painted[column(line ? x1 : x)]!;
      part[0] = Math.min(part[0], line ? Math.min(y1, y2) : y);
      part[1] = Math.max(part[1], line ? Math.max(y1, y2) : y + h);
      if (!line && primitive.cell) parts.set(`${primitive.cell.row}:${primitive.cell.col}:${column(x)}`, { x, y, w, h });
    }
    expect([at, painted.every(([top, bottom]) => bottom > top)]).toEqual([at, true]);
    const boxes = objects.filter((object) => object.kind === 'cell' && object.cell!.table === 'body#0').flatMap((object) =>
      object.rects.filter((rect) => rect.pageIndex === 0).map((rect) => ({ key: `${object.cell!.row}:${object.cell!.column}:${column(rect.x)}`, ...rect })));
    expect([at, new Set(boxes.map(({ key }) => key)).size]).toEqual([at, boxes.length]);
    for (const box of boxes) {
      const [top, bottom] = painted[column(box.x)]!;
      expect([at, box.key, box.y >= top - 1.5 && box.y + box.height <= bottom + 1.5]).toEqual([at, box.key, true]);
    }
    for (const [key, clip] of parts) {
      const box = boxes.find((candidate) => candidate.key === key);
      expect([at, key, !!box && [box.x - clip.x, box.y - clip.y, box.width - clip.w, box.height - clip.h].every((off) => Math.abs(off) <= 1.5)]).toEqual([at, key, true]);
    }
    // With borders all around, a cell that ended before still has its place beside the others.
    if (borders === all && content.length === 1) expect([at, boxes.map(({ key }) => key).sort()]).toEqual([at, ['0:0:0', '0:0:1', '0:1:0', '0:1:1']]);
  }
}, TIMEOUT * 4);
