import { afterEach, expect, spyOn, test } from 'bun:test';
import {
  TIMEOUT, closeCommandEngines, execute, layOutCommandBody, openCommandEngine, selection,
  type CommandArm,
} from './residentCommandTestSupport';
import type { DocxCommandEnvelope } from './residentCommandProtocol';
import type { YrsCellBorders } from './index';
import { projectDocxEditState } from './residentCommandEditState';
import { readResidentProperties } from './residentProperties';
import { tableAnchors, type TablePayload } from './storyPlainText';
import { unzipContainer } from '../wasm/opc';
import type { TableCommandIntent } from './residentCommandTables';

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (text: string, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr>${paragraph(text)}</w:tc>`;
const table = (rows: string[], columns = 2) => `<w:tbl><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
const body = paragraph('Before') + table([cell('A') + cell('B'), cell('C') + cell('D')]) + paragraph('After');

type Arm = Awaited<ReturnType<typeof openCommandEngine>>;

function tableCommand(arm: CommandArm, kind: string, payload: Record<string, unknown>): DocxCommandEnvelope {
  arm.seq += 1;
  return {
    session: 'd1-worker', incarnation: 1, seq: arm.seq,
    basis: { epoch: 1, version: arm.version }, kind, payload,
  } as unknown as DocxCommandEnvelope;
}

function payload(arm: Arm, story = 'body', index = 0): TablePayload | null {
  return arm.engine.tablePayload(story, index) as unknown as TablePayload | null;
}

function anchors(arm: Arm, story = 'body', index = 0) {
  return tableAnchors(payload(arm, story, index)!).anchors;
}

function cellStory(arm: Arm, text: string): string {
  const story = arm.engine.geometryReader.storyIds()
    .find((story) => story.includes(':t') && arm.engine.paragraphs(story)[0]?.text === text);
  if (!story) throw new Error(`Cell ${text} missing`);
  return story;
}

function cellText(arm: Arm, story: string): string {
  return arm.engine.paragraphs(story).map((paragraph) => paragraph.text).join('\n');
}

async function inCell(text = 'A', bodyXml = body): Promise<Arm> {
  const arm = await openCommandEngine([], { bodyXml });
  const story = cellStory(arm, text);
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'select', { selection: selection(paraId, 0, 0, story) })).status).toBe('noop');
  return arm;
}

async function inCellOn(arm: Arm, text: string): Promise<void> {
  const story = cellStory(arm, text);
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'select', { selection: selection(paraId, 0, 0, story) })).status).toBe('noop');
}

function validFocus(arm: Arm, result: { selection?: unknown }): { story: string; paraId: string; offset: number } {
  const focus = (result.selection as { focus: { story: string; paraId: string; offset: number } } | null)?.focus;
  expect(focus).toBeDefined();
  expect(arm.engine.geometryReader.hasStory(focus!.story)).toBe(true);
  expect(arm.engine.geometryReader.paragraphSpans(focus!.story).some((span) => span.paraId === focus!.paraId)).toBe(true);
  return focus!;
}

function selectCells(arm: Arm, anchor: [number, number], head: [number, number], index = 0): void {
  const at = ([row, column]: [number, number]) => ({ story: 'body', tableIndex: index, row, column });
  arm.engine.setCellSelection({ anchor: at(anchor), head: at(head) });
}

function typedAfterTable(arm: Arm, text: string, ordinal = 0): boolean {
  const segments = arm.engine.geometryReader.storySegments('body');
  const tables = segments.flatMap((segment, index) => segment.kind === 'embed' && segment.embedKind === 'table' ? [index] : []);
  const typed = segments.findIndex((segment) => segment.kind === 'text' && segment.text.includes(text));
  const next = tables[ordinal + 1] ?? Infinity;
  return tables[ordinal] !== undefined && tables[ordinal]! < typed && typed < next;
}

function undo(arm: Arm) {
  return execute(arm, tableCommand(arm, 'undo', {}));
}

function redo(arm: Arm) {
  return execute(arm, tableCommand(arm, 'redo', {}));
}

afterEach(closeCommandEngines);

test('insert_table_row_below_applies_undoes_redoes_and_types', async () => {
  const arm = await inCell();
  const before = JSON.stringify(payload(arm));
  const story = cellStory(arm, 'A');
  const applied = execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' }));
  expect(applied.status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(3);
  expect(validFocus(arm, applied).story).toBe(story);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  validFocus(arm, { selection: arm.state.selection });
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(3);
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(cellText(arm, story)).toBe('xA');
}, TIMEOUT);

test('insert_table_row_above_targets_the_focused_row', async () => {
  const arm = await inCell('C');
  const before = JSON.stringify(payload(arm));
  const story = cellStory(arm, 'C');
  const applied = execute(arm, tableCommand(arm, 'insertTableRow', { side: 'above' }));
  expect(applied.status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(3);
  expect(cellText(arm, story)).toBe('C');
  expect(validFocus(arm, applied).story).toBe(story);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 2, column: 0 }, head: { row: 2, column: 0 } });
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(3);
}, TIMEOUT);

test('insert_table_column_right_applies_undoes_redoes_and_types', async () => {
  const arm = await inCell();
  const before = JSON.stringify(payload(arm));
  const story = cellStory(arm, 'A');
  const applied = execute(arm, tableCommand(arm, 'insertTableColumn', { side: 'right' }));
  expect(applied.status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(3);
  expect(validFocus(arm, applied).story).toBe(story);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(3);
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(cellText(arm, story)).toBe('xA');
}, TIMEOUT);

test('insert_table_column_left_targets_the_focused_column', async () => {
  const arm = await inCell('B');
  const before = JSON.stringify(payload(arm));
  const story = cellStory(arm, 'B');
  const applied = execute(arm, tableCommand(arm, 'insertTableColumn', { side: 'left' }));
  expect(applied.status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(3);
  expect(validFocus(arm, applied).story).toBe(story);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 2 }, head: { row: 0, column: 2 } });
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
}, TIMEOUT);

test('delete_table_row_removes_the_focused_row_and_restores_on_undo', async () => {
  const arm = await inCell('C');
  const before = JSON.stringify(payload(arm));
  const survivor = cellStory(arm, 'A');
  const applied = execute(arm, tableCommand(arm, 'deleteTableRow', {}));
  expect(applied.status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(1);
  expect(validFocus(arm, applied).story).toBe(survivor);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(cellText(arm, cellStory(arm, 'C'))).toBe('C');
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(1);
  const after = execute(arm, tableCommand(arm, 'insertText', { text: 'x' }));
  expect(after.status).toBe('applied');
  expect(cellText(arm, validFocus(arm, after).story).startsWith('x')).toBe(true);
}, TIMEOUT);

test('delete_table_column_removes_the_focused_column_and_restores_on_undo', async () => {
  const arm = await inCell('B');
  const before = JSON.stringify(payload(arm));
  const survivor = cellStory(arm, 'A');
  const applied = execute(arm, tableCommand(arm, 'deleteTableColumn', {}));
  expect(applied.status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(1);
  expect(validFocus(arm, applied).story).toBe(survivor);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
}, TIMEOUT);

test('delete_table_column_from_the_last_column_keeps_the_caret_in_its_row', async () => {
  const arm = await inCell('D');
  const survivor = cellStory(arm, 'C');
  const applied = execute(arm, tableCommand(arm, 'deleteTableColumn', {}));
  expect(applied.status).toBe('applied');
  expect(tableAnchors(payload(arm)!).columns).toBe(1);
  expect(validFocus(arm, applied).story).toBe(survivor);
}, TIMEOUT);

const lateRow = paragraph('Before') + table([
  cell('A') + cell('B') + cell('C'),
  '<w:trPr><w:gridBefore w:val="1"/></w:trPr>' + cell('D') + cell('E'),
], 3) + paragraph('After');
const insetRow = paragraph('Before') + table([
  cell('A') + cell('B') + cell('C') + cell('D'),
  '<w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>' + cell('F') + cell('G'),
], 4) + paragraph('After');
const mergedLateRows = paragraph('Before') + table([
  '<w:trPr><w:gridBefore w:val="1"/></w:trPr>' + cell('A', '<w:vMerge w:val="restart"/>') + cell('B') + cell('C'),
  '<w:trPr><w:gridBefore w:val="1"/></w:trPr>' + cell('', '<w:vMerge/>') + cell('H') + cell('I'),
], 4) + paragraph('After');

const lateCells = [
  { bodyXml: lateRow, text: 'D', column: 1, remaining: [['A', 'C'], ['E']] },
  { bodyXml: lateRow, text: 'E', column: 2, remaining: [['A', 'B'], ['D']] },
  { bodyXml: insetRow, text: 'G', column: 2, remaining: [['A', 'B', 'D'], ['F']] },
];

for (const { bodyXml, text } of [...lateCells, { bodyXml: mergedLateRows, text: 'H' }]) {
  test(`shading targets only ${text} in a row with gridBefore`, async () => {
    const arm = await inCell(text, bodyXml);
    const story = cellStory(arm, text);
    expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FF0000' })).status).toBe('applied');
    const shaded = payload(arm)!.rows.flatMap((row) => row.cells).filter((cell) => cell.tcPr?.backgroundColor);
    expect(shaded).toHaveLength(1);
    expect(shaded[0]).toMatchObject({ story, tcPr: { backgroundColor: 'FF0000' } });
  }, TIMEOUT);
}

for (const { bodyXml, text, column, remaining } of lateCells) {
  test(`deleting the column of ${text} respects gridBefore`, async () => {
    const arm = await inCell(text, bodyXml);
    expect(execute(arm, tableCommand(arm, 'deleteTableColumn', {})).status).toBe('applied');
    expect(payload(arm)!.rows.map((row) => row.cells.map((cell) => cellText(arm, cell.story)))).toEqual(remaining);
  }, TIMEOUT);

  test(`typing, undo and redo keep the caret in ${text} in a row with gridBefore`, async () => {
    const arm = await inCell(text, bodyXml);
    const story = cellStory(arm, text);
    expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
    expect(cellText(arm, story)).toBe('x' + text);
    expect(undo(arm).status).toBe('applied');
    expect(cellText(arm, story)).toBe(text);
    expect(arm.engine.cellSelection()?.head).toMatchObject({ row: 1, column });
    expect(redo(arm).status).toBe('applied');
    expect(cellText(arm, story)).toBe('x' + text);
    expect(arm.engine.cellSelection()?.head).toMatchObject({ row: 1, column });
  }, TIMEOUT);
}

test('delete_table_removes_the_table_and_types_in_the_following_paragraph', async () => {
  const arm = await inCell();
  const applied = execute(arm, tableCommand(arm, 'deleteTable', {}));
  expect(applied.status).toBe('applied');
  expect(payload(arm)).toBeNull();
  const caret = validFocus(arm, applied);
  expect(caret.story).toBe('body');
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(2);
  expect(cellText(arm, cellStory(arm, 'A'))).toBe('A');
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)).toBeNull();
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'T' })).status).toBe('applied');
  expect(arm.engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('TAfter');
}, TIMEOUT);

test('merge_table_cells_merges_split_restores_and_round_trips', async () => {
  const arm = await inCell();
  const before = JSON.stringify(payload(arm));
  const storyA = cellStory(arm, 'A');
  const paraA = arm.engine.paragraphs(storyA)[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', {
    selection: selection(paraA, 0, 0, storyA),
  }))).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
  selectCells(arm, [0, 0], [0, 1]);
  const ranged = execute(arm, tableCommand(arm, 'mergeTableCells', {}));
  expect(ranged.status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(1);
  expect(anchors(arm)[0]).toMatchObject({ column: 0, colspan: 2 });
  expect(validFocus(arm, ranged).story).toBe(storyA);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(cellText(arm, storyA).startsWith('x')).toBe(true);
  expect(execute(arm, tableCommand(arm, 'splitTableCell', { rows: 1, columns: 2 })).status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(2);
  expect(undo(arm).status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(1);
  expect(redo(arm).status).toBe('applied');
  expect(anchors(arm).filter((anchor) => anchor.row === 0)).toHaveLength(2);
  expect(undo(arm).status).toBe('applied');
  expect(undo(arm).status).toBe('applied');
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('merge_table_cells_refuses_a_range_covering_only_one_merged_cell', async () => {
  const arm = await inCell();
  selectCells(arm, [0, 0], [0, 1]);
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', {})).status).toBe('applied');
  expect(anchors(arm)[0]).toMatchObject({ column: 0, colspan: 2 });
  await inCellOn(arm, 'A');
  selectCells(arm, [0, 0], [0, 1]);
  const before = JSON.stringify(payload(arm));
  const version = arm.engine.proposalEngine.version();
  const canUndo = arm.engine.canUndo();
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', {})))
    .toMatchObject({ status: 'refused', reason: 'invalid-selection' });
  expect(arm.engine.proposalEngine.version()).toBe(version);
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(arm.engine.canUndo()).toBe(canUndo);
}, TIMEOUT);

test('split_table_cell_subdivides_and_reports_size_refusals', async () => {
  const arm = await inCell();
  const storyA = cellStory(arm, 'A');
  const version = arm.engine.proposalEngine.version();
  expect(execute(arm, tableCommand(arm, 'splitTableCell', { rows: 1, columns: 1 })))
    .toMatchObject({ status: 'refused', reason: 'invalid-table-size' });
  expect(arm.engine.proposalEngine.version()).toBe(version);
  selectCells(arm, [0, 0], [1, 1]);
  const merged = execute(arm, tableCommand(arm, 'mergeTableCells', {}));
  expect(merged.status).toBe('applied');
  expect(anchors(arm)).toHaveLength(1);
  const mergedJson = JSON.stringify(payload(arm));
  expect(execute(arm, tableCommand(arm, 'splitTableCell', { rows: 1, columns: 2 })))
    .toMatchObject({ status: 'refused', reason: 'invalid-table-size' });
  const split = execute(arm, tableCommand(arm, 'splitTableCell', { rows: 2, columns: 2 }));
  expect(split.status).toBe('applied');
  expect(anchors(arm)).toHaveLength(4);
  expect(validFocus(arm, split).story).toBe(storyA);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(mergedJson);
  expect(redo(arm).status).toBe('applied');
  expect(anchors(arm)).toHaveLength(4);
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(cellText(arm, storyA).startsWith('x')).toBe(true);
}, TIMEOUT);

test('set_table_cell_shading_shades_clears_and_keeps_selection', async () => {
  const arm = await inCell();
  const before = JSON.stringify(payload(arm));
  const kept = arm.state.selection!.focus;
  const shaded = execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FF0000' }));
  expect(shaded.status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: 'FF0000' });
  expect(shaded.selection?.focus).toMatchObject({ story: kept.story, paraId: kept.paraId, offset: kept.offset });
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells[0]!.tcPr).toMatchObject({ backgroundColor: 'FF0000' });
  const storyA = cellStory(arm, 'A');
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(cellText(arm, storyA)).toBe('xA');
  expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: null })).status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells[0]!.tcPr?.backgroundColor).toBeUndefined();
}, TIMEOUT);

test('table_formatting_targets_live_rect_and_preserves_selection', async () => {
  const arm = await inCell();
  const kept = arm.state.selection!.focus;
  const line = { style: 'single', size: 4, color: { rgb: '000000' } };
  selectCells(arm, [0, 0], [0, 0]);
  expect(execute(arm, tableCommand(arm, 'setTableBorders', { borders: { top: line, right: line } })).status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells[0]!.tcPr?.borders).toMatchObject({ top: line, right: line });
  expect(payload(arm)!.rows[0]!.cells[1]!.tcPr?.borders).toMatchObject({ left: line });
  expect((payload(arm)!.rows[0]!.cells[1]!.tcPr?.borders as YrsCellBorders | undefined)?.top).toBeUndefined();
  expect(payload(arm)!.rows[1]!.cells[0]!.tcPr?.borders).toBeUndefined();
  expect(payload(arm)!.rows[1]!.cells[1]!.tcPr?.borders).toBeUndefined();
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).not.toContain('single');
  selectCells(arm, [0, 0], [1, 1]);
  const applied = execute(arm, tableCommand(arm, 'setTableBorders', { borders: { top: line, bottom: line, left: line, right: line, insideH: line, insideV: line } }));
  expect(applied.status).toBe('applied');
  expect(applied.selection?.focus).toMatchObject({ story: kept.story, paraId: kept.paraId, offset: kept.offset });
  for (const row of payload(arm)!.rows) for (const entry of row.cells) {
    expect(entry.tcPr?.borders).toMatchObject({ top: line, bottom: line, left: line, right: line });
  }
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).not.toContain('single');
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells[0]!.tcPr?.borders).toMatchObject({ top: line });
  const storyA = cellStory(arm, 'A');
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(cellText(arm, storyA)).toBe('xA');
  selectCells(arm, [1, 1], [0, 0]);
  const red = { style: 'single', size: 8, color: { rgb: 'FF0000' } };
  expect(execute(arm, tableCommand(arm, 'setTableBorders', { borders: { top: red } })).status).toBe('applied');
  expect(payload(arm)!.rows[0]!.cells[0]!.tcPr?.borders).toMatchObject({ top: red });
  expect(payload(arm)!.rows[0]!.cells[1]!.tcPr?.borders).toMatchObject({ top: red });
}, TIMEOUT);

const setBorders = (arm: Arm, borders: Record<string, unknown>) =>
  execute(arm, tableCommand(arm, 'setTableBorders', { borders })).status;
const cellDiagonals = (arm: Arm) => projectDocxEditState(arm.engine, arm.state).tableContext?.cellDiagonals;

test('diagonal_borders_are_set_reported_and_removed_on_the_selected_cells', async () => {
  const arm = await inCell();
  const line = { style: 'single', size: 4, color: { rgb: '000000' } };
  const before = JSON.stringify(payload(arm));
  expect(cellDiagonals(arm)).toEqual({ down: false, up: false });
  selectCells(arm, [0, 0], [0, 1]);
  expect(setBorders(arm, { tl2br: line })).toBe('applied');
  for (const [index, entry] of payload(arm)!.rows.flatMap((row) => row.cells).entries()) {
    const borders = entry.tcPr?.borders as YrsCellBorders | undefined;
    if (index < 2) expect(borders?.tl2br).toMatchObject(line);
    else expect(borders?.tl2br).toBeUndefined();
  }
  expect(cellDiagonals(arm)).toEqual({ down: true, up: false });
  expect(setBorders(arm, { tl2br: null, tr2bl: line })).toBe('applied');
  expect(cellDiagonals(arm)).toEqual({ down: false, up: true });
  expect(undo(arm).status).toBe('applied');
  expect(cellDiagonals(arm)).toEqual({ down: true, up: false });
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('diagonal_borders_of_a_file_survive_shading_and_border_changes_in_a_save', async () => {
  const side = (name: string) => `<w:${name} w:val="single" w:sz="8" w:space="0" w:color="FF0000"/>`;
  const diagonals = `<w:tcBorders>${side('tl2br')}${side('tr2bl')}</w:tcBorders>`;
  const arm = await inCell('A', paragraph('Before') + table([cell('A', diagonals) + cell('B', diagonals)]) + paragraph('After'));
  const save = async () => {
    const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
    return new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
  };
  expect(cellDiagonals(arm)).toEqual({ down: true, up: true });
  expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FFFF00' })).status).toBe('applied');
  await inCellOn(arm, 'B');
  expect(setBorders(arm, { bottom: { style: 'single', size: 4, color: { rgb: '000000' } } })).toBe('applied');
  const [shaded, bordered] = await save();
  expect(shaded).toContain('FFFF00');
  expect(bordered).toContain('<w:bottom ');
  for (const xml of [shaded, bordered]) {
    for (const name of ['tl2br', 'tr2bl']) expect(xml).toMatch(new RegExp(`<w:${name} [^>]*w:color="FF0000"`));
  }
  expect(setBorders(arm, { tl2br: null, tr2bl: null })).toBe('applied');
  const [kept, removed] = await save();
  expect(kept).toContain('<w:tl2br ');
  expect(removed).not.toMatch(/tl2br|tr2bl/);
}, TIMEOUT);

test('cleared_diagonals_stay_none_over_the_table_style_after_a_save_and_reopen', async () => {
  const line = 'w:val="single" w:sz="8" w:space="0" w:color="FF0000"';
  const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const stylesXml = `<w:styles ${w}><w:style w:type="table" w:styleId="Crossed"><w:name w:val="Crossed"/><w:tcPr><w:tcBorders><w:tl2br ${line}/><w:tr2bl ${line}/></w:tcBorders></w:tcPr></w:style></w:styles>`;
  const styled = table([cell('A', `<w:tcBorders><w:tl2br ${line}/></w:tcBorders>`) + cell('B')])
    .replace('<w:tblGrid>', '<w:tblPr><w:tblStyle w:val="Crossed"/></w:tblPr><w:tblGrid>');
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + styled + paragraph('After'), stylesXml });
  await inCellOn(arm, 'A');
  const none = { style: 'none', size: 0, color: { rgb: '000000' } };
  expect(setBorders(arm, { tl2br: none, tr2bl: none })).toBe('applied');
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const [first, second] = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
  expect(first).toContain('<w:tcBorders><w:tl2br w:val="none"/><w:tr2bl w:val="none"/></w:tcBorders>');
  expect(second).not.toMatch(/tl2br|tr2bl/);
  const reopened = await openCommandEngine([], { bytes: saved });
  await inCellOn(reopened, 'A');
  expect(payload(reopened)!.rows[0]!.cells[0]!.tcPr?.borders).toMatchObject({ tl2br: { style: 'none' }, tr2bl: { style: 'none' } });
  expect(cellDiagonals(reopened)).toEqual({ down: false, up: false });
}, TIMEOUT);

test('table_formatting_refusals_leave_state_unchanged', async () => {
  const arm = await inCell();
  const line = { style: 'single', size: 4, color: { rgb: '000000' } };
  const cases: [Record<string, unknown>, string][] = [
    [{ borders: { top: { style: '', size: 4, color: { rgb: '000000' } } } }, 'invalid-payload'],
    [{ borders: { top: { style: 'single', size: -1, color: { rgb: '000000' } } } }, 'invalid-payload'],
    [{ borders: { top: { style: 'single', size: 4, color: { rgb: 'ZZZZZZ' } } } }, 'invalid-payload'],
    [{ borders: { middle: line } }, 'invalid-payload'],
    [{}, 'invalid-payload'],
  ];
  for (const [extra, reason] of cases) {
    const version = arm.engine.proposalEngine.version();
    const vector = arm.engine.encodeStateVector();
    const before = JSON.stringify(payload(arm));
    expect(execute(arm, tableCommand(arm, 'setTableBorders', extra))).toMatchObject({ status: 'refused', reason });
    expect(arm.engine.proposalEngine.version()).toBe(version);
    expect(arm.engine.encodeStateVector()).toEqual(vector);
    expect(JSON.stringify(payload(arm))).toBe(before);
  }
  arm.state.readOnly = true;
  expect(execute(arm, tableCommand(arm, 'setTableBorders', { borders: { top: line } })))
    .toMatchObject({ status: 'refused', reason: 'read-only' });
  arm.state.readOnly = false;
  expect(execute(arm, tableCommand(arm, 'setTableBorders', { borders: { top: line }, suggesting: { name: 'W', date: '2026-01-01' } })))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
}, TIMEOUT);

test('set_table_properties_patches_tblpr_and_refuses_stale_versions', async () => {
  const arm = await inCell();
  const applied = execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { width: 2500, widthType: 'pct', justification: 'center' },
  }));
  expect(applied.status).toBe('applied');
  expect(payload(arm)!.tblPr).toMatchObject({ width: 2500, widthType: 'pct', justification: 'center' });
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)!.tblPr?.justification).toBeUndefined();
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)!.tblPr).toMatchObject({ width: 2500, widthType: 'pct', justification: 'center' });
  const cleared = execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { width: null, widthType: 'auto', justification: null },
  }));
  expect(cleared.status).toBe('applied');
  expect(payload(arm)!.tblPr?.width).toBeUndefined();
  expect(payload(arm)!.tblPr?.widthType).toBe('auto');
  expect(execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { width: 3000, widthType: 'dxa' },
  })).status).toBe('applied');
  expect(payload(arm)!.tblPr?.width).toBe(3000);
  expect(execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { widthType: 'auto' },
  })).status).toBe('applied');
  expect(payload(arm)!.tblPr?.width).toBeUndefined();
  expect(payload(arm)!.tblPr?.widthType).toBe('auto');
  const version = arm.engine.proposalEngine.version();
  const before = JSON.stringify(payload(arm));
  expect(execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { justification: 'right' }, expectVersion: 'stale',
  }))).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { justification: 'right' }, expectVersion: 'stale',
    selection: selection('missing', 0, 0, 'body'),
  }))).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(arm.engine.proposalEngine.version()).toBe(version);
  expect(JSON.stringify(payload(arm))).toBe(before);
  for (const extra of [{ op: 'patch', patch: { widthType: 'wide' } }, { op: 'patch', patch: { width: -5 } },
    { op: 'patch', patch: { width: 2500.5 } },
    { op: 'rowHeight', patch: {} }, { op: 'patch', patch: { tableLayout: 'fixed' } }] as Record<string, unknown>[]) {
    expect(execute(arm, tableCommand(arm, 'setTableProperties', extra)))
      .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
  expect(execute(arm, tableCommand(arm, 'setTableProperties', {
    op: 'patch', patch: { justification: 'right' }, suggesting: { name: 'W', date: '2026-01-01' },
  }))).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
}, TIMEOUT);

test('set_table_cell_text_direction_turns_the_cell_and_back', async () => {
  const arm = await inCell();
  const turn = (textDirection: unknown) => ({ op: 'format', patch: { cells: { textDirection } } });
  const direction = () => payload(arm)!.rows[0]!.cells[0]!.tcPr?.textDirection;
  expect(direction()).toBeUndefined();
  for (const turned of ['btLr', 'tbRl']) {
    const applied = execute(arm, tableCommand(arm, 'setTableProperties', turn(turned)));
    expect(applied.status).toBe('applied');
    expect(applied.editState?.tableContext?.cellTextDirection).toBe(turned);
    expect(direction()).toBe(turned);
  }
  expect(undo(arm).status).toBe('applied');
  expect(direction()).toBe('btLr');
  expect(redo(arm).status).toBe('applied');
  expect(direction()).toBe('tbRl');
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const reopened = await openCommandEngine([], { bytes: saved });
  expect(payload(reopened)!.rows.map(({ cells }) => cells.map(({ tcPr }) => tcPr?.textDirection ?? null)).flat())
    .toEqual(['tbRl', ...payload(arm)!.rows.flatMap(({ cells }) => cells).slice(1).map(() => null)]);
  expect(execute(arm, tableCommand(arm, 'setTableProperties', turn(null))).status).toBe('applied');
  expect(direction()).toBeUndefined();
  expect(execute(arm, tableCommand(arm, 'setTableProperties', turn(null))).status).toBe('noop');
  for (const bad of ['sideways', 5]) {
    expect(execute(arm, tableCommand(arm, 'setTableProperties', turn(bad))))
      .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
}, TIMEOUT);

test('row_height_and_page_splitting_apply_to_the_selected_rows', async () => {
  const arm = await inCell('C');
  const rows = () => payload(arm)!.rows.map(({ trPr }) => [trPr?.height ?? null, trPr?.heightRule ?? null,
    (trPr?._originalFormatting as { cantSplit?: boolean } | null)?.cantSplit ?? false]);
  const set = (patch: Record<string, unknown>) => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { rows: patch } })).status;
  const plain = [null, null, false];
  expect(set({ height: { exact: 567 }, cantSplit: true })).toBe('applied');
  expect(rows()).toEqual([plain, [567, 'exact', true]]);
  expect(projectDocxEditState(arm.engine, arm.state).tableContext).toMatchObject({ rowIndex: 1,
    rowHeight: { exact: 567 }, rowCantSplit: true, columnWidth: 2000 });
  expect(set({ height: { atLeast: 600 } })).toBe('applied');
  expect(rows()).toEqual([plain, [600, 'atLeast', true]]);
  expect(set({ height: 'auto', cantSplit: false })).toBe('applied');
  expect(rows()).toEqual([plain, plain]);
  expect(undo(arm).status).toBe('applied');
  expect(rows()).toEqual([plain, [600, 'atLeast', true]]);
  selectCells(arm, [0, 0], [1, 0]);
  expect(set({ height: { atLeast: 700 } })).toBe('applied');
  expect(rows()).toEqual([[700, 'atLeast', false], [700, 'atLeast', true]]);
}, TIMEOUT);

test('the_same_table_settings_again_make_no_undo_step', async () => {
  for (const values of [{ op: 'patch', patch: { justification: 'center' } }, { op: 'patch', patch: { width: null, widthType: 'auto' } },
    { op: 'format', patch: { cells: { textDirection: 'btLr' } } },
    { op: 'format', patch: { cells: { margins: { top: 100 }, noWrap: true, verticalAlign: 'center' } } },
    { op: 'format', patch: { table: { justification: 'center' }, rows: { height: { exact: 567 } }, columns: { width: 1500 } } }]) {
    const arm = await inCell('A', sizedTable([2000, 2000], [cell('A') + cell('B')], '<w:tblW w:w="4000" w:type="dxa"/>'));
    const before = payload(arm);
    expect(execute(arm, tableCommand(arm, 'setTableProperties', values)).status).toBe('applied');
    layOutCommandBody(arm.engine);
    expect(execute(arm, tableCommand(arm, 'setTableProperties', values)).status).toBe('noop');
    expect(undo(arm).status).toBe('applied');
    expect(payload(arm)).toEqual(before);
  }
}, TIMEOUT);

test('a_table_of_automatic_width_keeps_the_width_its_file_states', async () => {
  const arm = await inCell('A', sizedTable([2000, 2000], [cell('A') + cell('B')], '<w:tblW w:w="0" w:type="auto"/>'));
  const before = payload(arm), set = (values: Record<string, unknown>) => execute(arm, tableCommand(arm, 'setTableProperties', values)).status;
  expect(before!.tblPr).toMatchObject({ width: 0, widthType: 'auto' });
  expect(set({ op: 'format', patch: { table: {} } })).toBe('noop');
  expect(set({ op: 'patch', patch: { width: null, widthType: 'auto' } })).toBe('noop');
  expect(set({ op: 'format', patch: { table: {}, rows: { cantSplit: true } } })).toBe('applied');
  expect(payload(arm)!.tblPr).toEqual(before!.tblPr);
}, TIMEOUT);

test('equal_rows_are_painted_as_high_as_the_tallest_one_and_stay_so', async () => {
  const padded = '<w:tcMar><w:top w:w="300" w:type="dxa"/><w:bottom w:w="150" w:type="dxa"/></w:tcMar>';
  const bordered = '<w:tcBorders><w:top w:val="single" w:sz="48"/><w:bottom w:val="single" w:sz="48"/></w:tcBorders>';
  const minimum = '<w:trPr><w:trHeight w:val="900" w:hRule="atLeast"/></w:trPr>';
  const arm = await inCell('A', table([cell('A', bordered) + cell('B'), cell('C', padded) + cell('D'),
    minimum + cell('E', padded) + cell('F', bordered), cell('G') + cell('H')]) + paragraph('After'));
  const painted = (): number[] => JSON.parse(arm.native.retained_kernel_inputs_json()).measured[0].measure.rows
    .map(({ height }: { height: number }) => height);
  const equal = () => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'equalRows' }));
  const before = payload(arm)!.rows.map(({ trPr }) => trPr?.height ?? null);
  const tallest = Math.max(...painted());
  expect(equal().status).toBe('applied');
  expect(equal()).toMatchObject({ status: 'refused', reason: 'layout-pending' });
  layOutCommandBody(arm.engine);
  for (const height of painted()) expect(Math.abs(height - tallest)).toBeLessThan(0.1);
  expect(new Set(payload(arm)!.rows.map(({ trPr }) => trPr?.heightRule))).toEqual(new Set(['atLeast']));
  const rows = painted();
  expect(equal().status).toBe('noop');
  layOutCommandBody(arm.engine);
  expect(painted()).toEqual(rows);
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)!.rows.map(({ trPr }) => trPr?.height ?? null)).toEqual(before);
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'equalRows', patch: {} })))
    .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
}, TIMEOUT);

test('equal_rows_refuse_a_height_no_row_may_be_given', async () => {
  const tall = `<w:tc><w:tcPr/><w:p><w:r><w:t>C</w:t>${'<w:br/><w:t>x</w:t>'.repeat(130)}</w:r></w:p></w:tc>`;
  const arm = await inCell('A', table([cell('A') + cell('B'), tall + cell('D')]) + paragraph('After'));
  const before = JSON.stringify(payload(arm));
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'equalRows' })))
    .toMatchObject({ status: 'refused', reason: 'invalid-table-size' });
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

const shownColumns = (arm: Arm): number[] => JSON.parse(arm.native.retained_kernel_inputs_json()).measured
  .find(({ measure }: { measure: { kind: string } }) => measure.kind === 'table').measure.columnWidths
  .map((width: number) => Math.round(width * 15));

test('column_width_keeps_the_other_columns_as_autofit_shows_them_and_survives_a_save', async () => {
  const merged = Array.from({ length: 4 }, (_, row) => cell(`Merged ${row}`, '<w:gridSpan w:val="3"/>'));
  const arm = await inCell('B', table([...merged, cell('Mm'.repeat(20)) + cell('B') + cell('Mm'.repeat(8))], 3) + paragraph('After'));
  const set = (patch: Record<string, unknown>) => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { columns: patch } }));
  const before = payload(arm)!;
  const shown = shownColumns(arm);
  expect(before.grid).toEqual([2000, 2000, 2000]);
  expect(Math.min(Math.abs(shown[0]! - 2000), Math.abs(shown[2]! - 2000))).toBeGreaterThan(100);
  expect(set({ width: 1134 }).status).toBe('applied');
  const widths = [shown[0]!, 1134, shown[2]!];
  const total = widths[0]! + widths[1]! + widths[2]!;
  const after = payload(arm)!;
  expect(after).toMatchObject({ grid: widths, tblPr: { width: total, widthType: 'dxa', tableLayout: 'fixed' } });
  expect(after.rows.map(({ cells }) => cells.map(({ tcPr }) => tcPr?.width))).toEqual([...merged.map(() => [total]), widths]);
  expect(set({ width: 1200 })).toMatchObject({ status: 'refused', reason: 'layout-pending' });
  layOutCommandBody(arm.engine);
  expect(shownColumns(arm)).toEqual(widths);

  const saved = await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false });
  const reopened = await openCommandEngine([], { bytes: new Uint8Array(saved) });
  expect(payload(reopened)).toMatchObject({ grid: widths, tblPr: { width: total, tableLayout: 'fixed' } });
  expect(shownColumns(reopened)).toEqual(widths);

  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)).toEqual(before);
}, TIMEOUT);

test('equal_columns_share_their_shown_width_in_one_write', async () => {
  const arm = await inCell('A', table([cell('A') + cell('Mm'.repeat(20)) + cell('Mm'.repeat(8))], 3) + paragraph('After'));
  const shown = shownColumns(arm);
  selectCells(arm, [0, 0], [0, 1]);
  const [each, all] = [spyOn(arm.engine, 'setColumnWidth'), spyOn(arm.engine, 'setColumnWidths')];
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { columns: { width: 'equal' } } })).status).toBe('applied');
  expect([each.mock.calls.length, all.mock.calls.length]).toEqual([0, 1]);
  const half = Math.round((shown[0]! + shown[1]!) / 2);
  expect(payload(arm)!.grid).toEqual([half, shown[0]! + shown[1]! - half, shown[2]!]);
}, TIMEOUT);

const setSizes = (arm: Arm, part: 'rows' | 'columns' | 'equalRows', patch?: Record<string, unknown>) =>
  execute(arm, tableCommand(arm, 'setTableProperties', part === 'equalRows' ? { op: part } : { op: 'format', patch: { [part]: patch } }));
const shownRows = (arm: Arm): number[] => JSON.parse(arm.native.retained_kernel_inputs_json()).measured
  .find(({ measure }: { measure: { kind: string } }) => measure.kind === 'table').measure.rows
  .map(({ height }: { height: number }) => Math.round(height * 15));
const sizedTable = (grid: number[], rows: string[], properties = '') => paragraph('Before') +
  `<w:tbl><w:tblPr>${properties}</w:tblPr><w:tblGrid>${grid.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>` + paragraph('After');
const FIXED = '<w:tblLayout w:type="fixed"/>';

test('a_selection_ending_in_a_merged_cell_sizes_every_column_of_that_cell', async () => {
  const xml = sizedTable([1000, 2000, 3000], [cell('A') + cell('B', '<w:gridSpan w:val="2"/>'), cell('C') + cell('D') + cell('E')], FIXED);
  for (const [from, to] of [[0, 1], [1, 0]] as const) {
    for (const [width, grid] of [['equal', [2000, 2000, 2000]], [900, [900, 900, 900]]] as const) {
      const arm = await inCell('A', xml);
      selectCells(arm, [0, from], [0, to]);
      expect(setSizes(arm, 'columns', { width }).status).toBe('applied');
      expect(payload(arm)!.grid).toEqual([...grid]);
    }
  }
  const caret = await inCell('B', xml);
  expect(setSizes(caret, 'columns', { width: 1234 }).status).toBe('applied');
  expect(payload(caret)!.grid).toEqual([1000, 1234, 3000]);
}, TIMEOUT);

test('a_selection_ending_in_a_merged_cell_sizes_every_row_of_that_cell', async () => {
  const xml = sizedTable([2000, 2000], [cell('A') + cell('B'), cell('C') + cell('D', '<w:vMerge w:val="restart"/>'),
    cell('E') + cell('', '<w:vMerge/>'), cell('G') + cell('H')], FIXED).replace(paragraph('E'), paragraph('E').repeat(3));
  const typed = await inCell('B', xml);
  selectCells(typed, [0, 1], [1, 1]);
  expect(setSizes(typed, 'rows', { height: { atLeast: 1000 } }).status).toBe('applied');
  expect(payload(typed)!.rows.map(({ trPr }) => trPr?.height ?? null)).toEqual([1000, 1000, 1000, null]);
  const equal = await inCell('B', xml);
  const before = shownRows(equal);
  expect(before[2]).toBeGreaterThan(before[0]! * 2);
  selectCells(equal, [0, 1], [1, 1]);
  expect(setSizes(equal, 'equalRows').status).toBe('applied');
  layOutCommandBody(equal.engine);
  const after = shownRows(equal);
  for (const height of after.slice(0, 3)) expect(Math.abs(height - before[2]!)).toBeLessThanOrEqual(1);
  expect(after[3]).toBe(before[3]);
}, TIMEOUT);

test('a_grid_column_no_row_reaches_takes_no_part_in_column_widths', async () => {
  for (const extra of [500, 0]) {
    for (const [width, widths] of [[1500, [1500, 2000]], ['equal', [2000, 2000]]] as const) {
      const arm = await inCell('A', sizedTable([2000, 2000, extra], [cell('A') + cell('B')]));
      expect(setSizes(arm, 'columns', { width }).status).toBe('applied');
      expect(payload(arm)).toMatchObject({ grid: [...widths, extra], tblPr: { width: widths[0] + widths[1] } });
      layOutCommandBody(arm.engine);
      expect(shownColumns(arm)).toEqual([...widths]);
    }
  }
}, TIMEOUT);

test('the_same_column_widths_again_change_nothing', async () => {
  for (const width of [1500, 'equal']) {
    const arm = await inCell('A', sizedTable([2000, 2000, 500], [cell('A') + cell('B')]));
    expect(setSizes(arm, 'columns', { width }).status).toBe('applied');
    layOutCommandBody(arm.engine);
    expect(setSizes(arm, 'columns', { width }).status).toBe('noop');
    expect(undo(arm).status).toBe('applied');
    expect(payload(arm)!.grid).toEqual([2000, 2000, 500]);
  }
}, TIMEOUT);

test('column_widths_reach_the_widths_of_skipped_columns_in_the_saved_file', async () => {
  const skips = '<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="1000" w:type="dxa"/></w:trPr>';
  const arm = await inCell('A', sizedTable([1000, 2000, 3000], [cell('A') + cell('B') + cell('C'), skips + cell('D') + cell('E')], FIXED));
  expect(setSizes(arm, 'columns', { width: 2500 }).status).toBe('applied');
  const saved = await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false });
  const out = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  expect(out).toContain('<w:wBefore w:w="2500" w:type="dxa"/>');
}, TIMEOUT);

test('table_properties_read_the_shown_column_width_and_the_minimum_that_keeps_the_row_height', async () => {
  const read = (arm: Arm) => readResidentProperties(arm.engine, { kind: 'tableSelection', selection: arm.state.selection! });
  const wide = await inCell('A', sizedTable([2000, 2000], [cell('A') + cell('B')], '<w:tblW w:w="5000" w:type="pct"/>'));
  expect(shownColumns(wide)).not.toEqual([2000, 2000]);
  expect(read(wide)).toMatchObject({ kind: 'table', properties: { widthType: 'pct' }, shownColumnWidth: shownColumns(wide)[0]! });

  const margins = '<w:tcMar><w:top w:w="200" w:type="dxa"/><w:bottom w:w="200" w:type="dxa"/></w:tcMar>';
  const borders = '<w:tblBorders><w:top w:val="single" w:sz="48"/><w:bottom w:val="single" w:sz="48"/><w:insideH w:val="single" w:sz="48"/></w:tblBorders>';
  for (const [properties, own] of [['', margins], [borders, '']] as const) {
    const arm = await inCell('A', sizedTable([2000, 2000], [cell('A', own) + cell('B', own), cell('C', own) + cell('D', own)], properties));
    const before = shownRows(arm);
    const kept = (read(arm) as { keptRowHeight?: number }).keptRowHeight!;
    expect(kept).toBeLessThan(before[0]! - 100);
    expect(setSizes(arm, 'rows', { height: { atLeast: kept } }).status).toBe('applied');
    expect(read(arm)).not.toHaveProperty('shownColumnWidth');
    layOutCommandBody(arm.engine);
    expect(Math.abs(shownRows(arm)[0]! - before[0]!)).toBeLessThanOrEqual(1);
  }
}, TIMEOUT);

test('sizes_that_differ_among_the_selected_cells_are_left_out', async () => {
  const row = (properties: string, cells: string) => properties + cells;
  const arm = await inCell('A', sizedTable([1000, 2500, 2500], [
    row('<w:trPr><w:cantSplit/><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>', cell('A') + cell('B') + cell('C')),
    row('<w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>', cell('D') + cell('E') + cell('F')),
    row('', cell('G', '<w:gridSpan w:val="2"/>') + cell('H'))], FIXED));
  const sizes = () => {
    const { rowHeight, rowCantSplit, columnWidth } = projectDocxEditState(arm.engine, arm.state).tableContext!;
    const shown = readResidentProperties(arm.engine, { kind: 'tableSelection', selection: arm.state.selection! }) as { shownColumnWidth?: number };
    return [rowHeight, rowCantSplit, columnWidth, shown.shownColumnWidth];
  };
  const exact = { exact: 600 };
  expect(sizes()).toEqual([exact, true, 1000, 1000]);
  selectCells(arm, [0, 0], [1, 0]);
  expect(sizes()).toEqual([exact, undefined, 1000, 1000]);
  selectCells(arm, [0, 0], [0, 1]);
  expect(sizes()).toEqual([exact, true, undefined, undefined]);
  selectCells(arm, [0, 0], [2, 0]);
  expect(sizes()).toEqual([undefined, undefined, undefined, undefined]);
  await inCellOn(arm, 'B');
  selectCells(arm, [0, 1], [1, 2]);
  expect(sizes()).toEqual([exact, undefined, 2500, 2500]);
}, TIMEOUT);

test('every_selected_row_is_asked_whether_the_style_keeps_it_on_one_page', async () => {
  const kept = '<w:tblStylePr w:type="band1Horz"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>';
  const banded = stylesXml(`<w:tblPr><w:tblStyleRowBandSize w:val="3"/></w:tblPr>${kept}`);
  const bodyXml = styled(table(['A', 'B', 'C', 'D', 'E', 'F', 'G'].map((text) => cell(text)), 1)).replace('w:noHBand="1"', 'w:noHBand="0"').replace('w:firstRow="1"', 'w:firstRow="0"');
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + bodyXml + paragraph('After'), stylesXml: banded });
  const table0 = { story: 'body', tableIndex: 0 };
  const rows = arm.engine.styleCantSplit(table0, 0, 6);
  expect(rows).toHaveLength(7);
  expect(new Set(rows).size).toBe(2);
  expect(arm.engine.styleCantSplit(table0, 4, 99)).toEqual(rows.slice(4));
  await inCellOn(arm, 'A');
  for (let last = 0; last < 7; last += 1) {
    selectCells(arm, [0, 0], [last, 0]);
    const same = new Set(rows.slice(0, last + 1)).size === 1;
    expect([last, projectDocxEditState(arm.engine, arm.state).tableContext?.rowCantSplit]).toEqual([last, same ? rows[0] : undefined]);
  }
}, TIMEOUT);

test('row_and_column_size_commands_refuse_bad_payloads', async () => {
  const arm = await inCell();
  for (const extra of [
    { op: 'format', patch: { rows: {} } }, { op: 'format', patch: { rows: { height: 500 } } }, { op: 'format', patch: { rows: { height: { atLeast: 0 } } } },
    { op: 'format', patch: { rows: { height: { atLeast: 500, exact: 500 } } } }, { op: 'format', patch: { rows: { height: { exact: 31681 } } } },
    { op: 'format', patch: { rows: { cantSplit: 'yes' } } }, { op: 'equalRows', patch: {} }, { op: 'equalRows', patch: { paintedRowTwips: [0, 1] } },
    { op: 'format', patch: { columns: {} } }, { op: 'format', patch: { columns: { width: 299 } } }, { op: 'format', patch: { columns: { width: 'half' } } },
    { op: 'format', patch: { columns: { width: 1134, paintedColumnTwips: [3000, 1500] } } },
  ]) {
    expect(execute(arm, tableCommand(arm, 'setTableProperties', extra))).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
}, TIMEOUT);

test('row_height_and_page_splitting_survive_a_save', async () => {
  const properties = '<w:trPr><w:cantSplit/><w:trHeight w:val="400"/></w:trPr>';
  const xml = paragraph('Before') + table([cell('A') + cell('B'), cell('C') + cell('D')]).replace('<w:tr>', `<w:tr>${properties}`) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml: xml });
  await inCellOn(arm, 'C');
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { rows: { height: { exact: 567 }, cantSplit: true } } })).status).toBe('applied');
  await inCellOn(arm, 'A');
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { rows: { cantSplit: false } } })).status).toBe('applied');
  const saved = await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false });
  const out = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  const rows = out.match(/<w:tr[ >].*?<\/w:tr>/gs)!;
  expect(rows[0]).not.toContain('<w:cantSplit');
  expect(rows[0]).toContain('w:val="400"');
  expect(rows[1]).toContain('<w:cantSplit/>');
  expect(rows[1]).toMatch(/<w:trHeight (?=[^>]*w:val="567")(?=[^>]*w:hRule="exact")/);
}, TIMEOUT);

const stylesXml = (properties: string) => '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  `<w:style w:type="table" w:styleId="Base"><w:name w:val="Base"/>${properties}</w:style>` +
  '<w:style w:type="table" w:styleId="Look"><w:name w:val="Look"/><w:basedOn w:val="Base"/></w:style></w:styles>';
const styled = (xml: string) => xml.replace('<w:tblGrid>', '<w:tblPr><w:tblStyle w:val="Look"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid>');

test('a_row_kept_whole_by_its_table_style_can_be_allowed_to_break', async () => {
  const [whole, own] = ['', '<w:trPr><w:cantSplit/></w:trPr>'].map((row) => row + cell(row ? 'B' : 'A'));
  const bodyXml = styled(table([whole!, own!, '<w:trPr><w:cantSplit w:val="0"/></w:trPr>' + cell('C'), cell('D')], 1)) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml, stylesXml: stylesXml('<w:trPr><w:cantSplit/></w:trPr>') });
  const cantSplit = () => projectDocxEditState(arm.engine, arm.state).tableContext?.rowCantSplit;
  const set = (value: boolean) => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { rows: { cantSplit: value } } })).status;
  for (const [text, before] of [['A', true], ['B', true], ['C', false]] as const) {
    await inCellOn(arm, text);
    expect([text, cantSplit()]).toEqual([text, before]);
    expect(set(false)).toBe(before ? 'applied' : 'noop');
    expect(cantSplit()).toBe(false);
  }
  await inCellOn(arm, 'D');
  expect(set(true)).toBe('noop');
  await inCellOn(arm, 'C');
  expect(set(true)).toBe('applied');
  expect(cantSplit()).toBe(true);
  const saved = await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false });
  const out = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  const flags = out.match(/<w:tr[ >].*?<\/w:tr>/gs)!.map((row) => row.match(/<w:cantSplit[^>]*>/)?.[0] ?? null);
  expect(flags).toEqual(['<w:cantSplit w:val="0"/>', '<w:cantSplit w:val="0"/>', '<w:cantSplit/>', null]);
  const again = await openCommandEngine([], { bytes: new Uint8Array(saved) });
  await inCellOn(again, 'A');
  expect(projectDocxEditState(again.engine, again.state).tableContext?.rowCantSplit).toBe(false);
}, TIMEOUT);

test('a_row_kept_whole_by_the_header_row_of_its_style_is_read_from_its_place', async () => {
  const bodyXml = styled(table([cell('A'), cell('B')], 1)) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml,
    stylesXml: stylesXml('<w:tblStylePr w:type="firstRow"><w:trPr><w:cantSplit/></w:trPr></w:tblStylePr>') });
  for (const [text, whole] of [['A', true], ['B', false]] as const) {
    await inCellOn(arm, text);
    expect(projectDocxEditState(arm.engine, arm.state).tableContext?.rowCantSplit).toBe(whole);
  }
}, TIMEOUT);

test('several_table_formats_apply_and_undo_as_one_step_or_not_at_all', async () => {
  const arm = await inCell('B');
  const [first] = shownColumns(arm);
  const before = JSON.stringify(payload(arm));
  const format = (patch: Record<string, unknown>, extra: Record<string, unknown> = {}) =>
    execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch, ...extra }));
  const table = { width: 2500, widthType: 'pct' };
  for (const patch of [{}, { table, borders: {} }, { table: { width: -5 } }, { table, rows: {} }, { table, columns: { width: 299 } }]) {
    expect(format(patch), JSON.stringify(patch)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
  const narrow = await inCell('B', body.replaceAll('w:w="2000"', 'w:w="250"'));
  expect(execute(narrow, tableCommand(narrow, 'setTableProperties', { op: 'format', patch: { table, columns: { width: 'equal' } } })))
    .toMatchObject({ status: 'refused', reason: 'invalid-table-size' });
  expect(format({ table, rows: { cantSplit: true } }, { expectVersion: 'stale' })).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(format({ table, rows: { height: { exact: 567 } }, columns: { width: 1134 } }).status).toBe('applied');
  const after = payload(arm)!;
  expect(after).toMatchObject({ grid: [first, 1134], tblPr: { tableLayout: 'fixed', width: 2500, widthType: 'pct' } });
  expect(after.rows.map(({ trPr }) => trPr?.height ?? null)).toEqual([567, null]);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)).toEqual(after);
}, TIMEOUT);

test('set_table_header_rows_repeats_the_leading_rows', async () => {
  const arm = await inCell();
  const headers = () => payload(arm)!.rows.map((row) => row.trPr?.isHeader === true);
  const off = headers().map(() => false);
  const on = off.map((_, index) => index === 0);
  expect(headers()).toEqual(off);
  const applied = execute(arm, tableCommand(arm, 'setTableHeaderRows', { count: 1 }));
  expect(applied.status).toBe('applied');
  expect(applied.editState?.tableContext?.headerRows).toBe(1);
  expect(applied.editState?.tableContext?.selectedRows).toEqual({ first: 0, last: 0 });
  expect(headers()).toEqual(on);
  expect(undo(arm).status).toBe('applied');
  expect(headers()).toEqual(off);
  expect(redo(arm).status).toBe('applied');
  expect(headers()).toEqual(on);
  expect(execute(arm, tableCommand(arm, 'setTableHeaderRows', { count: 0 })).status).toBe('applied');
  expect(headers()).toEqual(off);
  for (const count of [-1, 0.5, '1']) {
    expect(execute(arm, tableCommand(arm, 'setTableHeaderRows', { count })))
      .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
  expect(execute(arm, tableCommand(arm, 'setTableHeaderRows', { count: off.length + 1 })))
    .toMatchObject({ status: 'refused', reason: 'invalid-table-size' });
}, TIMEOUT);

test('table_commands_refuse_outside_cells_readonly_and_bad_payloads_without_mutation', async () => {
  const arm = await openCommandEngine([], { bodyXml: body });
  const kinds: [string, Record<string, unknown>][] = [
    ['insertTableRow', { side: 'below' }],
    ['insertTableColumn', { side: 'right' }],
    ['deleteTableRow', {}],
    ['deleteTableColumn', {}],
    ['deleteTable', {}],
    ['mergeTableCells', {}],
    ['splitTableCell', { rows: 1, columns: 2 }],
    ['setTableCellShading', { color: 'FF0000' }],
    ['setTableBorders', { borders: { top: { style: 'single', size: 4, color: { rgb: '000000' } } } }],
    ['setTableProperties', { op: 'format', patch: { cells: { textDirection: 'btLr' } } }],
    ['setTableHeaderRows', { count: 1 }],
    ['setTableProperties', { op: 'format', patch: { cells: { noWrap: true } } }],
  ];
  for (const [kind, extra] of kinds) {
    const version = arm.engine.proposalEngine.version();
    const vector = arm.engine.encodeStateVector();
    expect(execute(arm, tableCommand(arm, kind, extra)))
      .toMatchObject({ status: 'refused', reason: 'invalid-cell-target' });
    expect(arm.engine.proposalEngine.version()).toBe(version);
    expect(arm.engine.encodeStateVector()).toEqual(vector);
  }
  await inCellOn(arm, 'A');
  for (const [kind, extra] of kinds) {
    arm.state.readOnly = true;
    const version = arm.engine.proposalEngine.version();
    expect(execute(arm, tableCommand(arm, kind, extra)))
      .toMatchObject({ status: 'refused', reason: 'read-only' });
    expect(arm.engine.proposalEngine.version()).toBe(version);
    arm.state.readOnly = false;
  }
  const bad: [string, Record<string, unknown>, string][] = [
    ['insertTableRow', { side: 'sideways' }, 'invalid-payload'],
    ['insertTableColumn', {}, 'invalid-payload'],
    ['splitTableCell', { rows: 0, columns: 2 }, 'invalid-table-size'],
    ['splitTableCell', { rows: 100, columns: 101 }, 'invalid-table-size'],
    ['setTableCellShading', { color: '#FF0000' }, 'invalid-payload'],
    ['setTableCellShading', { color: 'FFF' }, 'invalid-payload'],
    ['setTableCellShading', {}, 'invalid-payload'],
  ];
  for (const [kind, extra, reason] of bad) {
    const version = arm.engine.proposalEngine.version();
    expect(execute(arm, tableCommand(arm, kind, extra))).toMatchObject({ status: 'refused', reason });
    expect(arm.engine.proposalEngine.version()).toBe(version);
  }
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', {})))
    .toMatchObject({ status: 'refused', reason: 'invalid-selection' });
  expect(execute(arm, tableCommand(arm, 'insertTableColumn', { side: 'right', suggesting: { name: 'W', date: '2026-01-01' } })))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
}, TIMEOUT);

const formatCells = (arm: Arm, cells: Record<string, unknown>, extra: Record<string, unknown> = {}, others: Record<string, unknown> = {}) =>
  execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { ...others, cells }, ...extra }));
const cellProperties = (arm: Arm) => payload(arm)!.rows.flatMap((row) => row.cells.map(({ tcPr }) => tcPr));
const tableContext = (arm: Arm) => projectDocxEditState(arm.engine, arm.state).tableContext;

test('cell_format_applies_to_the_selected_cells_and_keeps_the_other_margins', async () => {
  const arm = await inCell();
  expect(tableContext(arm)).toMatchObject({ cellMargins: {}, cellNoWrap: false });
  expect(tableContext(arm)).not.toHaveProperty('cellVerticalAlign');
  expect(formatCells(arm, { margins: { left: 300 } }).status).toBe('applied');
  selectCells(arm, [0, 0], [0, 1]);
  const before = JSON.stringify(payload(arm));
  expect(formatCells(arm, { margins: { top: 200 }, noWrap: true, verticalAlign: 'center' }).status).toBe('applied');
  expect(cellProperties(arm).map((tcPr) => tcPr?.margins ?? null)).toEqual([{ left: 300, top: 200 }, { top: 200 }, null, null]);
  expect(cellProperties(arm).map((tcPr) => [tcPr?.noWrap === true, tcPr?.verticalAlign ?? null]))
    .toEqual([[true, 'center'], [true, 'center'], [false, null], [false, null]]);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  expect(tableContext(arm)).toMatchObject({ cellMargins: { top: 200, left: 300 }, cellNoWrap: true, cellVerticalAlign: 'center' });
  const after = JSON.stringify(payload(arm));
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(after);
}, TIMEOUT);

test('turning_off_no_wrap_that_is_off_makes_no_undo_step', async () => {
  const arm = await inCell();
  const before = arm.engine.encodeState();
  expect(formatCells(arm, { noWrap: false }).status).toBe('noop');
  expect(arm.engine.encodeState()).toEqual(before);
  expect(projectDocxEditState(arm.engine, arm.state).canUndo).toBe(false);
}, TIMEOUT);

test('text_direction_and_margins_in_one_format_are_one_undo_step', async () => {
  const arm = await inCell();
  selectCells(arm, [0, 0], [0, 1]);
  const before = JSON.stringify(payload(arm));
  expect(formatCells(arm, { textDirection: 'btLr', margins: { top: 57 }, verticalAlign: 'center' }).status).toBe('applied');
  const after = JSON.stringify(payload(arm));
  expect(cellProperties(arm).map((tcPr) => [tcPr?.textDirection ?? null, tcPr?.margins ?? null]))
    .toEqual([['btLr', { top: 57 }], ['btLr', { top: 57 }], [null, null], [null, null]]);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(projectDocxEditState(arm.engine, arm.state).canUndo).toBe(false);
  expect(redo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(after);
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const cells = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
  for (const xml of cells.slice(0, 2)) {
    expect(xml).toMatch(/<w:tcMar>.*<\/w:tcMar><w:textDirection w:val="btLr"\/>.*<w:vAlign w:val="center"\/>/);
  }
}, TIMEOUT);

test('cell_format_reaches_every_merged_cell_the_selection_touches', async () => {
  const xml = paragraph('Before') + table([
    cell('Wide', '<w:gridSpan w:val="2"/>') + cell('B'),
    cell('C') + cell('D') + cell('E'),
  ], 3);
  const arm = await inCell('C', xml);
  expect(formatCells(arm, { margins: { left: 40 } }).status).toBe('applied');
  selectCells(arm, [0, 0], [1, 0]);
  expect(formatCells(arm, { margins: { top: 80 } }).status).toBe('applied');
  expect(cellProperties(arm).map((tcPr) => tcPr?.margins ?? null))
    .toEqual([{ top: 80 }, null, { top: 80, left: 40 }, { top: 80 }, null]);
}, TIMEOUT);

test('cell_format_changes_the_table_its_rows_and_its_columns_in_the_same_undo_step', async () => {
  const arm = await inCell('B');
  const [first] = shownColumns(arm);
  const before = JSON.stringify(payload(arm));
  const { story, paraId } = arm.state.selection!.focus;
  selectCells(arm, [0, 1], [1, 1]);
  expect(formatCells(arm, { margins: { bottom: 60 } }, {
    selection: selection(paraId, 0, 0, story), expectVersion: arm.engine.proposalEngine.version(),
  }, { table: { justification: 'center' }, rows: { height: { exact: 567 }, cantSplit: true }, columns: { width: 1500 } }).status).toBe('applied');
  expect(payload(arm)).toMatchObject({ tblPr: { justification: 'center' }, grid: [first, 1500] });
  expect(payload(arm)!.rows.map(({ trPr }) => trPr?.height ?? null)).toEqual([567, 567]);
  expect(cellProperties(arm).map((tcPr) => tcPr?.margins ?? null)).toEqual([null, { bottom: 60 }, null, { bottom: 60 }]);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('cell_format_refusals_leave_the_table_unchanged', async () => {
  const arm = await inCell();
  const before = JSON.stringify(payload(arm));
  const noWrap = { noWrap: true };
  for (const [patch, others] of [[{}], [{ margins: {} }], [{ margins: { top: -1 } }], [{ margins: { top: 1.5 } }],
    [{ margins: { top: 31681 } }], [{ margins: { start: 1 } }], [{ noWrap: 1 }], [{ verticalAlign: 'both' }], [{ width: 5 }],
    [noWrap, { table: { width: -5 } }], [noWrap, { rows: {} }]] as const) {
    expect(formatCells(arm, patch, {}, others), JSON.stringify([patch, others])).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
  expect(formatCells(arm, noWrap, { expectVersion: 'stale' })).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(formatCells(arm, noWrap, { suggesting: { name: 'W', date: '2026-01-01T00:00:00Z' } }))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('the_margins_of_a_cell_come_from_the_cell_its_row_and_its_table', async () => {
  const margins = (tag: string, sides: string) => `<w:${tag}>${sides}</w:${tag}>`;
  const side = (name: string, width: number) => `<w:${name} w:w="${width}" w:type="dxa"/>`;
  const xml = `<w:tbl><w:tblPr>${margins('tblCellMar', side('top', 10) + side('left', 20) + side('right', 30))}</w:tblPr>` +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    `<w:tr><w:tblPrEx>${margins('tblCellMar', side('left', 25))}</w:tblPrEx>` +
    `${cell('A', margins('tcMar', side('top', 15)))}${cell('B')}</w:tr></w:tbl>${paragraph('After')}`;
  const arm = await inCell('A', xml);
  expect(tableContext(arm)?.cellMargins).toEqual({ top: 15, left: 25, right: 30 });
  await inCellOn(arm, 'B');
  expect(tableContext(arm)?.cellMargins).toEqual({ top: 10, left: 25, right: 30 });
  for (const [bidi, sides] of [['', { left: 25, right: 35 }], ['<w:bidiVisual/>', { left: 35, right: 25 }]] as const) {
    const logical = await inCell('A', '<w:tbl><w:tblPr>' + bidi + '</w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      `<w:tr><w:tblPrEx>${margins('tblCellMar', side('start', 25) + side('end', 35))}</w:tblPrEx>${cell('A')}</w:tr></w:tbl>${paragraph('After')}`);
    expect([bidi, tableContext(logical)?.cellMargins]).toEqual([bidi, sides]);
  }
}, TIMEOUT);

test('cell_format_survives_a_save', async () => {
  const arm = await inCell();
  const save = async () => {
    const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
    return new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
  };
  expect(formatCells(arm, { margins: { top: 57, right: 113, bottom: 170, left: 0 }, noWrap: true, verticalAlign: 'bottom' }).status).toBe('applied');
  const [first, second] = await save();
  for (const part of ['<w:noWrap/>', '<w:vAlign w:val="bottom"/>']) expect(first).toContain(part);
  expect(first).toMatch(/<w:tcMar>(?=.*<w:top w:w="57")(?=.*<w:(right|end) w:w="113")(?=.*<w:bottom w:w="170")(?=.*<w:(left|start) w:w="0").*<\/w:tcMar>/);
  expect(second).not.toMatch(/noWrap|vAlign|tcMar/);
  expect(formatCells(arm, { noWrap: false }).status).toBe('applied');
  expect((await save())[0]).not.toContain('noWrap');
}, TIMEOUT);

const noWraps = async (arm: Arm) => {
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']);
  return { saved, flags: xml.match(/<w:tc>.*?<\/w:tc>/gs)!.map((entry) => entry.match(/<w:noWrap[^>]*>/)?.[0] ?? null) };
};

test('no_wrap_from_the_table_style_is_shown_and_can_be_turned_off', async () => {
  const bodyXml = styled(table([
    cell('A') + cell('B', '<w:noWrap/>') + cell('C', '<w:noWrap w:val="0"/>') + cell('D'),
  ], 4)) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml, stylesXml: stylesXml('<w:tcPr><w:noWrap/></w:tcPr>') });
  for (const [text, before] of [['A', true], ['B', true], ['C', false]] as const) {
    await inCellOn(arm, text);
    expect([text, tableContext(arm)?.cellNoWrap]).toEqual([text, before]);
    expect(formatCells(arm, { noWrap: false }).status).toBe(before ? 'applied' : 'noop');
    expect(formatCells(arm, { noWrap: false }).status).toBe('noop');
    expect(tableContext(arm)?.cellNoWrap).toBe(false);
  }
  const off = '<w:noWrap w:val="0"/>';
  const { saved, flags } = await noWraps(arm);
  expect(flags).toEqual([off, off, off, null]);
  const again = await openCommandEngine([], { bytes: saved });
  await inCellOn(again, 'A');
  expect(tableContext(again)?.cellNoWrap).toBe(false);
  expect(formatCells(again, { noWrap: true }).status).toBe('applied');
  expect((await noWraps(again)).flags).toEqual(['<w:noWrap/>', off, off, null]);
}, TIMEOUT);

test('an_own_no_wrap_setting_survives_other_changes_of_its_cell_and_new_rows', async () => {
  const bodyXml = styled(table([cell('A', '<w:noWrap w:val="0"/>') + cell('B')])) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml, stylesXml: stylesXml('<w:tcPr><w:noWrap/></w:tcPr>') });
  await inCellOn(arm, 'A');
  expect(formatCells(arm, { verticalAlign: 'center' }).status).toBe('applied');
  const off = '<w:noWrap w:val="0"/>';
  expect((await noWraps(arm)).flags).toEqual([off, null]);
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  expect((await noWraps(arm)).flags).toEqual([off, null, off, null]);
  expect(execute(arm, tableCommand(arm, 'splitTableCell', { rows: 1, columns: 2 })).status).toBe('applied');
  expect((await noWraps(arm)).flags).toEqual([off, off, null, off, null]);
}, TIMEOUT);

test('cell_format_shading_and_diagonal_borders_keep_each_other_in_schema_order', async () => {
  const line = { style: 'single', size: 4, color: { rgb: '000000' } };
  const settings = { margins: { top: 57, left: 113 }, noWrap: true, verticalAlign: 'center' };
  const arm = await inCell();
  expect(formatCells(arm, settings).status).toBe('applied');
  expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FFFF00' })).status).toBe('applied');
  expect(setBorders(arm, { tl2br: line, tr2bl: line })).toBe('applied');
  await inCellOn(arm, 'B');
  expect(setBorders(arm, { tl2br: line, tr2bl: line })).toBe('applied');
  expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FFFF00' })).status).toBe('applied');
  expect(formatCells(arm, settings).status).toBe('applied');
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const cells = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
  for (const xml of cells.slice(0, 2)) {
    expect(xml).toMatch(/<w:tcBorders>.*<w:tl2br .*<w:tr2bl .*<\/w:tcBorders><w:shd [^>]*FFFF00[^>]*\/><w:noWrap\/><w:tcMar>.*<\/w:tcMar><w:vAlign w:val="center"\/>/);
  }
  const again = await openCommandEngine([], { bytes: saved });
  for (const text of ['A', 'B']) {
    await inCellOn(again, text);
    expect(tableContext(again)).toMatchObject({ cellDiagonals: { down: true, up: true }, cellBackgroundColor: 'FFFF00',
      cellMargins: { top: 57, left: 113 }, cellNoWrap: true, cellVerticalAlign: 'center' });
  }
}, TIMEOUT);

test('cell_format_of_a_merged_cell_reaches_the_cells_it_covers_and_survives_a_reopen', async () => {
  const start = '<w:vMerge w:val="restart"/>';
  const covered = (properties = '') => `<w:tc><w:tcPr><w:vMerge/>${properties}</w:tcPr><w:p/></w:tc>`;
  const own = '<w:noWrap/><w:tcMar><w:left w:w="500" w:type="dxa"/></w:tcMar>';
  const off = '<w:noWrap w:val="0"/>';
  const styleOn = '<w:tcPr><w:noWrap/></w:tcPr>';
  const layouts: [string, string, string | null][] = [
    [styled(table([cell('A', start) + cell('B'), covered(own) + cell('C')])), styleOn, off],
    [styled(table([cell('A', start) + cell('B', start), covered() + covered(), cell('C') + cell('D')])), styleOn, off],
    [styled(table([cell('A') + cell('B'), cell('C') + cell('D')])), styleOn, off],
    [table([cell('A', `${start}<w:noWrap/>`) + cell('B'), covered(own) + cell('C')]), '', null],
  ];
  for (const [index, [xml, style, expected]] of layouts.entries()) {
    const arm = await openCommandEngine([], { bodyXml: xml + paragraph('After'), stylesXml: stylesXml(style) });
    await inCellOn(arm, 'A');
    if (index === 2) {
      selectCells(arm, [0, 0], [1, 0]);
      expect(execute(arm, tableCommand(arm, 'mergeTableCells', {})).status).toBe('applied');
    }
    expect([index, payload(arm)!.rows[0]!.cells[0]!.tcPr?.rowspan, tableContext(arm)?.cellNoWrap]).toEqual([index, 2, true]);
    const before = JSON.stringify(payload(arm));
    expect(formatCells(arm, { noWrap: false, margins: { left: 300 } }).status).toBe('applied');
    expect(undo(arm).status).toBe('applied');
    expect(JSON.stringify(payload(arm))).toBe(before);
    expect(redo(arm).status).toBe('applied');
    const { saved, flags } = await noWraps(arm);
    expect([index, ...flags.slice(0, 4)]).toEqual([index, expected, null, expected, null]);
    const cells = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
    for (const at of [0, 2]) expect(cells[at]!).toMatch(/<w:tcMar><w:(left|start) w:w="300" w:type="dxa"\/><\/w:tcMar>/);
    const again = await openCommandEngine([], { bytes: saved });
    await inCellOn(again, 'A');
    expect([index, payload(again)!.rows[0]!.cells[0]!.tcPr?.rowspan]).toEqual([index, 2]);
    expect(tableContext(again)).toMatchObject({ cellNoWrap: false, cellMargins: { left: 300 } });
    expect(formatCells(again, { noWrap: true }).status).toBe('applied');
    expect((await noWraps(again)).flags.slice(0, 4)).toEqual(['<w:noWrap/>', null, '<w:noWrap/>', null]);
  }
}, TIMEOUT * 2);

test('a_split_cell_and_a_new_row_keep_the_own_margin_and_no_wrap_of_the_source_cell', async () => {
  const own = '<w:noWrap w:val="0"/><w:tcMar><w:left w:w="240" w:type="dxa"/></w:tcMar>';
  for (const turnedOff of [false, true]) {
    const bodyXml = styled(table([cell('A', turnedOff ? own.replace(/<w:noWrap[^>]*>/, '') : own) + cell('B')])) + paragraph('After');
    const arm = await openCommandEngine([], { bodyXml, stylesXml: stylesXml('<w:tcPr><w:noWrap/></w:tcPr>') });
    await inCellOn(arm, 'A');
    if (turnedOff) expect(formatCells(arm, { noWrap: false }).status).toBe('applied');
    expect(execute(arm, tableCommand(arm, 'splitTableCell', { rows: 1, columns: 2 })).status).toBe('applied');
    expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
    const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
    const cells = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']).match(/<w:tc>.*?<\/w:tc>/gs)!;
    const states = cells.map((entry) => [/<w:noWrap w:val="0"\/>/.test(entry), /<w:tcMar><w:left w:w="240" w:type="dxa"\/><\/w:tcMar>/.test(entry)]);
    expect(states).toEqual([[true, true], [true, true], [false, false], [true, true], [true, true], [false, false]]);
  }
}, TIMEOUT);

test('no_wrap_from_a_part_of_the_table_style_is_read_from_the_place_of_the_cell', async () => {
  const bodyXml = styled(table([cell('A') + cell('B'), cell('C') + cell('D')])) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml,
    stylesXml: stylesXml('<w:tblStylePr w:type="firstRow"><w:tcPr><w:noWrap/></w:tcPr></w:tblStylePr>') });
  for (const [text, noWrap] of [['A', true], ['B', true], ['C', false]] as const) {
    await inCellOn(arm, text);
    expect([text, tableContext(arm)?.cellNoWrap]).toEqual([text, noWrap]);
  }
}, TIMEOUT);

test('deleting_the_last_row_removes_the_table_beside_it', async () => {
  const xml = paragraph('Before') + table([cell('Only') + cell('Alone')]) + paragraph('After');
  const arm = await inCell('Only', xml);
  const applied = execute(arm, tableCommand(arm, 'deleteTableRow', {}));
  expect(applied.status).toBe('applied');
  expect(payload(arm)).toBeNull();
  const caret = validFocus(arm, applied);
  expect(caret.story).toBe('body');
  expect(arm.engine.paragraphs('body').find((paragraph) => paragraph.paraId === caret.paraId)?.text).toBe('After');
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(1);
  expect(redo(arm).status).toBe('applied');
  expect(payload(arm)).toBeNull();
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'T' })).status).toBe('applied');
  expect(arm.engine.paragraphs('body').map((paragraph) => paragraph.text)).toContain('TAfter');
}, TIMEOUT);

test('nested_table_commands_target_the_inner_table', async () => {
  const xml = paragraph('Before') + table([
    cell('Outer') + `<w:tc>${paragraph('Host')}${table([cell('Inner A') + cell('Inner B')])}</w:tc>`,
  ]) + paragraph('After');
  const arm = await inCell('Inner A', xml);
  const host = cellStory(arm, 'Host');
  const outerBefore = JSON.stringify(payload(arm));
  const innerBefore = JSON.stringify(payload(arm, host, 0));
  expect(execute(arm, tableCommand(arm, 'insertTableColumn', { side: 'right' })).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(outerBefore);
  expect(tableAnchors(payload(arm, host, 0)!).columns).toBe(3);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm, host, 0))).toBe(innerBefore);
  expect(JSON.stringify(payload(arm))).toBe(outerBefore);
}, TIMEOUT);

test('explicit_selection_targets_that_cell_when_the_caret_is_elsewhere', async () => {
  const arm = await inCell('B');
  const storyC = cellStory(arm, 'C');
  const paraC = arm.engine.paragraphs(storyC)[0]!.paraId;
  const applied = execute(arm, tableCommand(arm, 'insertTableRow', {
    side: 'below', selection: selection(paraC, 0, 0, storyC),
  }));
  expect(applied.status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(3);
  expect(validFocus(arm, applied).story).toBe(storyC);
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(2);
}, TIMEOUT);

test('cell_range_commands_apply_to_every_selected_cell', async () => {
  const arm = await inCell('A');
  selectCells(arm, [0, 0], [1, 1]);
  expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: '00FF00' })).status).toBe('applied');
  expect(payload(arm)!.rows.flatMap((row) => row.cells.map((cell) => cell.tcPr?.backgroundColor))).toEqual(['00FF00', '00FF00', '00FF00', '00FF00']);
  selectCells(arm, [0, 0], [1, 0]);
  const deleted = execute(arm, tableCommand(arm, 'deleteTableRow', {}));
  expect(deleted.status).toBe('applied');
  expect(payload(arm)).toBeNull();
  expect(validFocus(arm, deleted).story).toBe('body');
}, TIMEOUT);

test('undo_of_a_row_holding_the_caret_parks_it_after_the_table', async () => {
  const arm = await inCell('A');
  const before = JSON.stringify(payload(arm));
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  const added = anchors(arm).find((anchor) => anchor.row === 1 && anchor.column === 0)!.story;
  const paraId = arm.engine.paragraphs(added)[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'select', { selection: selection(paraId, 0, 0, added) })).status).toBe('noop');
  const undone = undo(arm);
  expect(undone.status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(validFocus(arm, undone).story).toBe('body');
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(typedAfterTable(arm, 'x')).toBe(true);
}, TIMEOUT);

test('undo_parks_the_caret_after_the_live_table_when_a_table_was_inserted_before_it', async () => {
  const arm = await openCommandEngine([], { bodyXml: body });
  const first = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'select', { selection: selection(first, 6, 6, 'body') })).status).toBe('noop');
  expect(execute(arm, tableCommand(arm, 'insertTable', { rows: 1, columns: 1 })).status).toBe('applied');
  await inCellOn(arm, 'A');
  const tableIndex = arm.engine.geometryReader.storySegments('body')
    .filter((segment) => segment.kind === 'embed' && segment.embedKind === 'table').length - 1;
  expect(tableIndex).toBe(1);
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  const added = anchors(arm, 'body', 1).find((anchor) => anchor.row === 1 && anchor.column === 0)!.story;
  const paraId = arm.engine.paragraphs(added)[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'select', { selection: selection(paraId, 0, 0, added) })).status).toBe('noop');
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm, 'body', 1)!.rows).toHaveLength(2);
  expect(execute(arm, tableCommand(arm, 'insertText', { text: 'x' })).status).toBe('applied');
  expect(typedAfterTable(arm, 'x', 1)).toBe(true);
}, TIMEOUT);

test('undo_in_a_nested_table_parks_the_caret_beside_the_inner_table', async () => {
  const xml = paragraph('Before') + table([
    cell('Outer') + `<w:tc>${paragraph('Host')}${table([cell('Inner A') + cell('Inner B')])}</w:tc>`,
  ]) + paragraph('After');
  const arm = await inCell('Inner A', xml);
  const host = cellStory(arm, 'Host');
  const innerBefore = JSON.stringify(payload(arm, host, 0));
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  const added = anchors(arm, host, 0).find((anchor) => anchor.row === 1 && anchor.column === 0)!.story;
  const paraId = arm.engine.paragraphs(added)[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'select', { selection: selection(paraId, 0, 0, added) })).status).toBe('noop');
  const undone = undo(arm);
  expect(undone.status).toBe('applied');
  expect(JSON.stringify(payload(arm, host, 0))).toBe(innerBefore);
  expect(validFocus(arm, undone).story).toBe(host);
}, TIMEOUT);

test('suggesting_insert_table_row_stamps_a_revision_that_reject_removes', async () => {
  const arm = await inCell();
  const author = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
  const applied = execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below', suggesting: author }));
  expect(applied.status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(3);
  const revisions = arm.engine.geometryReader.listRevisions() as { revisionId: string }[];
  expect(revisions.length).toBeGreaterThan(0);
  const rejected = execute(arm, tableCommand(arm, 'rejectRevision', {
    revisionId: revisions[0]!.revisionId, expectVersion: arm.engine.proposalEngine.version(),
  }));
  expect(rejected.status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(2);
}, TIMEOUT);

test('suggesting_delete_table_row_stamps_a_revision_that_reject_restores', async () => {
  const arm = await inCell('C');
  const author = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
  expect(execute(arm, tableCommand(arm, 'deleteTableRow', { suggesting: author })).status).toBe('applied');
  const revisions = arm.engine.geometryReader.listRevisions() as { revisionId: string }[];
  expect(revisions.length).toBeGreaterThan(0);
  expect(execute(arm, tableCommand(arm, 'rejectRevision', {
    revisionId: revisions[0]!.revisionId, expectVersion: arm.engine.proposalEngine.version(),
  })).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(2);
  expect(cellText(arm, cellStory(arm, 'C'))).toBe('C');
}, TIMEOUT);

const ada = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const bob = { name: 'Bob', date: '2026-01-02T00:00:00Z' };
const rowMarks = (arm: Arm) => payload(arm)!.rows.map((row) => (row.trPr?.trDel as { author: string } | undefined)?.author ?? null);
function resolveBy(arm: Arm, author: string, kind: 'acceptRevision' | 'rejectRevision') {
  return execute(arm, tableCommand(arm, kind, {
    revisionId: arm.engine.geometryReader.listRevisions().find((revision) => revision.author === author)!.revisionId,
    expectVersion: arm.engine.proposalEngine.version(),
  })).status;
}

test('suggesting_the_deletion_of_a_table_marks_the_rows_until_it_is_resolved', async () => {
  const arm = await inCell('C');
  const story = cellStory(arm, 'C');
  const before = JSON.stringify(payload(arm));
  const applied = execute(arm, tableCommand(arm, 'deleteTable', { suggesting: ada }));
  expect(applied.status).toBe('applied');
  expect(rowMarks(arm)).toEqual(['Ada', 'Ada']);
  expect(arm.engine.geometryReader.listRevisions().map(({ kind }) => kind)).toEqual(['tableDel']);
  expect(validFocus(arm, applied).story).toBe(story);

  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  expect(redo(arm).status).toBe('applied');
  expect(resolveBy(arm, 'Ada', 'rejectRevision')).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
  await inCellOn(arm, 'C');
  expect(execute(arm, tableCommand(arm, 'deleteTable', { suggesting: ada })).status).toBe('applied');
  expect(resolveBy(arm, 'Ada', 'acceptRevision')).toBe('applied');
  expect(payload(arm)).toBeNull();
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)!.rows).toHaveLength(2);
}, TIMEOUT);

for (const kind of ['deleteTable'] as const) {
  test(`suggesting_${kind}_keeps_an_earlier_row_deletion`, async () => {
    const arm = await inCell('C');
    expect(execute(arm, tableCommand(arm, 'deleteTableRow', { suggesting: bob })).status).toBe('applied');
    const suggest = () => {
      selectCells(arm, [0, 0], [1, 0]);
      return execute(arm, tableCommand(arm, kind, { suggesting: ada })).status;
    };
    expect(suggest()).toBe('applied');
    expect(rowMarks(arm)).toEqual(['Ada', 'Bob']);
    const marked = JSON.stringify(payload(arm));
    expect(suggest()).toBe('noop');
    expect(JSON.stringify(payload(arm))).toBe(marked);
    expect(resolveBy(arm, 'Ada', 'rejectRevision')).toBe('applied');
    expect(rowMarks(arm)).toEqual([null, 'Bob']);
    expect(resolveBy(arm, 'Bob', 'acceptRevision')).toBe('applied');
    expect(rowMarks(arm)).toEqual([null]);
  }, TIMEOUT);
}

const offset = (row: string) => `<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/></w:trPr>${row}</w:tr>`;
const offsetBody = paragraph('Before') + table([], 4).replace('</w:tbl>', `${offset(cell('A') + cell('B'))}${offset(cell('C') + cell('D'))}</w:tbl>`) + paragraph('After');

test('suggesting_refuses_table_commands_that_record_no_revision', async () => {
  for (const [bodyXml, first] of [[body, 0], [offsetBody, 1]] as const) {
    const arm = await inCell('A', bodyXml);
    const before = arm.engine.encodeState();
    for (const [kind, extra] of [
      ['insertTableColumn', { side: 'right' }], ['deleteTableColumn', {}], ['mergeTableCells', {}], ['splitTableCell', { rows: 1, columns: 2 }],
    ] as const) {
      for (const last of [first, first + 1]) {
        selectCells(arm, [0, first], [1, last]);
        expect([kind, execute(arm, tableCommand(arm, kind, { ...extra, suggesting: ada }))])
          .toMatchObject([kind, { status: 'refused', reason: 'unsupported-suggesting' }]);
      }
    }
    expect(arm.engine.encodeState()).toEqual(before);
    expect(['A', 'B', 'C', 'D'].map((text) => cellText(arm, cellStory(arm, text)))).toEqual(['A', 'B', 'C', 'D']);
  }
}, TIMEOUT);

test('suggesting_delete_table_row_again_is_a_noop_that_keeps_the_first_author', async () => {
  const arm = await inCell('C');
  const suggest = (name: string) => execute(arm, tableCommand(arm, 'deleteTableRow', {
    suggesting: { name, date: '2026-01-01T00:00:00Z' },
  })).status;
  expect(suggest('Writer')).toBe('applied');
  const marked = JSON.stringify(payload(arm));
  expect(suggest('Reviewer')).toBe('noop');
  expect(JSON.stringify(payload(arm))).toBe(marked);
  expect(arm.engine.geometryReader.listRevisions()).toMatchObject([{ author: 'Writer' }]);
}, TIMEOUT);

test('a_new_column_width_keeps_the_tracked_change_of_the_grid', async () => {
  const change = '<w:tblGridChange w:id="9"><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="2500"/></w:tblGrid></w:tblGridChange>';
  const bodyXml = paragraph('Before') + table([cell('A') + cell('B')]).replace('</w:tblGrid>', `${change}</w:tblGrid>`) + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml });
  arm.engine.setColumnWidths({ story: 'body', tableIndex: 0 }, [2600]);
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']);
  expect(xml).toContain(`<w:gridCol w:w="2600"/><w:gridCol w:w="2000"/>${change}</w:tblGrid>`);
}, TIMEOUT);

/** Every table command, each with payloads it takes on a table of two rows and columns. */
const EVERY_TABLE_COMMAND: Record<TableCommandIntent['kind'], Record<string, unknown>[]> = {
  insertTableRow: [{ side: 'below' }], insertTableColumn: [{ side: 'right' }], deleteTableRow: [{}], deleteTableColumn: [{}], deleteTable: [{}],
  mergeTableCells: [{}], splitTableCell: [{ rows: 2, columns: 2 }], setTableCellShading: [{ color: 'FF0000' }],
  setTableBorders: [{ borders: { top: { style: 'single', size: 8, color: { rgb: 'FF0000' } } } }],
  setTableProperties: [{ op: 'patch', patch: { justification: 'center' } }, { op: 'format', patch: { rows: { height: { exact: 567 } } } },
    { op: 'format', patch: { table: { justification: 'center' }, cells: { noWrap: true } } },
    { op: 'format', patch: { cells: { margins: { top: 100 } } } }, { op: 'format', patch: { cells: { verticalAlign: 'center' } } },
    { op: 'format', patch: { cells: { textDirection: 'btLr' } } }],
  setTableHeaderRows: [{ count: 1 }],
  autoFitTable: [{}],
};

test('a fit names the lock of a table that is not laid out yet', async () => {
  for (const [lock, reason] of [['contentLocked', 'locked-target'], ['sdtLocked', 'layout-pending']] as const) {
    const bodyXml = `${paragraph('Before')}<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${table([cell('A') + cell('B')])}</w:sdtContent></w:sdt>${paragraph('After')}`;
    const arm = await openCommandEngine([], { bodyXml });
    await inCellOn(arm, 'A');
    arm.engine.fittedColumnWidths = () => null;
    expect(execute(arm, tableCommand(arm, 'autoFitTable', {}))).toMatchObject({ status: 'refused', reason });
  }
}, TIMEOUT);

test('no table command changes a table whose content control locks its contents', async () => {
  const held = (lock: string) => paragraph('Before') + `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>` +
    `${table([cell('A') + cell('B'), cell('C') + cell('D')])}</w:sdtContent></w:sdt>${paragraph('After')}`;
  for (const [kind, payloads] of Object.entries(EVERY_TABLE_COMMAND)) for (const values of payloads) {
    for (const [lock, status] of [['contentLocked', 'refused'], ['sdtContentLocked', 'refused'], ['sdtLocked', 'applied']] as const) {
      const arm = await openCommandEngine([], { bodyXml: held(lock) });
      const story = cellStory(arm, 'A');
      execute(arm, tableCommand(arm, 'select', { selection: selection(arm.engine.paragraphs(story)[0]!.paraId, 0, 0, story) }));
      if (kind === 'mergeTableCells') execute(arm, tableCommand(arm, 'selectTableCells', { target: 'row' }));
      const vector = arm.engine.encodeStateVector();
      const result = execute(arm, tableCommand(arm, kind, values));
      expect([kind, lock, result.status]).toEqual([kind, lock, status]);
      if (status === 'refused') {
        expect(result).toMatchObject({ reason: 'locked-target' });
        expect(arm.engine.encodeStateVector()).toEqual(vector);
      }
    }
  }
  // An added repeating item holds its table as the first one does.
  const control = (properties: string, content: string) => `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const w15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
  for (const [lock, status] of [['contentLocked', 'refused'], ['sdtLocked', 'applied']] as const) {
    const item = control(`<w:id w:val="11"/><w15:repeatingSectionItem ${w15}/>`, control(`<w:id w:val="12"/><w:lock w:val="${lock}"/>`, table([cell('A') + cell('B'), cell('C') + cell('D')])));
    const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + control(`<w:id w:val="10"/><w15:repeatingSection ${w15}/>`, item) + paragraph('After') });
    const first = arm.engine.controlTargets().find((target) => target.control.controlType === 'repeatingSectionItem')!;
    expect(arm.engine.repeatControlAt(first.at, false)).toBe(true);
    const copy = arm.engine.geometryReader.storyIds().find((id) => id.includes(':repeat:') && arm.engine.paragraphs(id)[0]?.text === 'A')!;
    execute(arm, tableCommand(arm, 'select', { selection: selection(arm.engine.paragraphs(copy)[0]!.paraId, 0, 0, copy) }));
    for (const kind of ['setTableHeaderRows', 'deleteTable'] as const) {
      expect([kind, lock, execute(arm, tableCommand(arm, kind, EVERY_TABLE_COMMAND[kind][0]!)).status]).toEqual([kind, lock, status]);
    }
  }
  // A locked control inside a cell does not hold the table around it.
  const inner = `<w:tc><w:tcPr/><w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>${paragraph('Held')}</w:sdtContent></w:sdt></w:tc>`;
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') + table([inner + cell('B')]) + paragraph('After') });
  const story = arm.engine.geometryReader.storyIds().find((id) => arm.engine.paragraphs(id)[0]?.text === 'Held')!;
  execute(arm, tableCommand(arm, 'select', { selection: selection(arm.engine.paragraphs(story)[0]!.paraId, 0, 0, story) }));
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
}, TIMEOUT * 3);

for (const route of ['every row', 'the table', 'a selection across it'] as const) {
  test(`suggesting_the_removal_of_${route.replaceAll(' ', '_')}_keeps_a_table_with_grid_offsets`, async () => {
    const arm = await inCell('A', offsetBody);
    const [start, end] = arm.engine.paragraphs('body').map(({ paraId }) => paraId);
    selectCells(arm, [0, 1], [1, 2]);
    const across = { anchor: { story: 'body', paraId: start, offset: 0 }, focus: { story: 'body', paraId: end, offset: 5 } };
    const result = route === 'a selection across it'
      ? execute(arm, tableCommand(arm, 'deleteBackward', { selection: across, suggesting: ada }))
      : execute(arm, tableCommand(arm, route === 'every row' ? 'deleteTableRow' : 'deleteTable', { suggesting: ada }));
    expect(result.status).toBe('applied');
    expect(new Set(arm.engine.geometryReader.listRevisions().map(({ author }) => author))).toEqual(new Set(['Ada']));
    expect(['A', 'B', 'C', 'D'].map((text) => cellText(arm, cellStory(arm, text)))).toEqual(['A', 'B', 'C', 'D']);
  }, TIMEOUT);
}
