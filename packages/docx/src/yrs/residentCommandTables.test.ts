import { afterEach, expect, test } from 'bun:test';
import {
  TIMEOUT, closeCommandEngines, execute, openCommandEngine, selection,
  type CommandArm,
} from './residentCommandTestSupport';
import type { DocxCommandEnvelope } from './residentCommandProtocol';
import type { TableCommandIntent } from './residentCommandTables';
import type { YrsCellBorders } from './index';
import { projectDocxEditState } from './residentCommandEditState';
import { tableAnchors, type TablePayload } from './storyPlainText';
import { unzipContainer } from '../wasm/opc';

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
    ['setTableHeaderRows', { count: 1 }],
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
  expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FF0000', suggesting: { name: 'W', date: '2026-01-01' } })))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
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

for (const every of ['table', 'column'] as const) {
  test(`suggesting_the_deletion_of_every_${every}_marks_the_rows_until_it_is_resolved`, async () => {
    const suggesting = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
    const arm = await inCell('C');
    const story = cellStory(arm, 'C');
    const before = JSON.stringify(payload(arm));
    const suggest = () => {
      if (every === 'column') selectCells(arm, [1, 0], [1, 1]);
      return execute(arm, tableCommand(arm, every === 'table' ? 'deleteTable' : 'deleteTableColumn', { suggesting }));
    };
    const resolve = (kind: 'acceptRevision' | 'rejectRevision') => execute(arm, tableCommand(arm, kind, {
      revisionId: arm.engine.geometryReader.listRevisions()[0]!.revisionId, expectVersion: arm.engine.proposalEngine.version(),
    })).status;
    const applied = suggest();
    expect(applied.status).toBe('applied');
    expect(payload(arm)!.rows.map((row) => (row.trPr?.trDel as { author: string }).author)).toEqual(['Writer', 'Writer']);
    expect(arm.engine.geometryReader.listRevisions().map(({ kind }) => kind)).toEqual(['tableDel']);
    expect(validFocus(arm, applied).story).toBe(story);

    expect(undo(arm).status).toBe('applied');
    expect(JSON.stringify(payload(arm))).toBe(before);
    expect(redo(arm).status).toBe('applied');
    expect(resolve('rejectRevision')).toBe('applied');
    expect(JSON.stringify(payload(arm))).toBe(before);
    await inCellOn(arm, 'C');
    expect(suggest().status).toBe('applied');
    expect(resolve('acceptRevision')).toBe('applied');
    expect(payload(arm)).toBeNull();
    expect(undo(arm).status).toBe('applied');
    expect(payload(arm)!.rows).toHaveLength(2);
  }, TIMEOUT);
}

test('suggesting_changes_columns_and_merged_cells_directly_in_one_undo_step', async () => {
  const suggesting = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
  const shape = (arm: Arm) => anchors(arm).map(({ row, column, rowspan, colspan }) => [row, column, rowspan, colspan]);
  for (const [kind, extra] of [
    ['insertTableColumn', { side: 'right' }],
    ['deleteTableColumn', {}],
    ['splitTableCell', { rows: 1, columns: 2 }],
    ['mergeTableCells', {}],
  ] as [string, Record<string, unknown>][]) {
    const direct = await inCell();
    const tracked = await inCell();
    if (kind === 'mergeTableCells') for (const arm of [direct, tracked]) selectCells(arm, [0, 0], [0, 1]);
    const before = shape(tracked);
    expect(execute(direct, tableCommand(direct, kind, extra)).status).toBe('applied');
    expect(execute(tracked, tableCommand(tracked, kind, { ...extra, suggesting })).status).toBe('applied');
    expect(shape(tracked)).not.toEqual(before);
    expect(shape(tracked)).toEqual(shape(direct));
    expect(tracked.engine.geometryReader.listRevisions()).toEqual([]);
    expect(undo(tracked).status).toBe('applied');
    expect(shape(tracked)).toEqual(before);
  }
}, TIMEOUT);

const ada = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const bob = { name: 'Bob', date: '2026-01-02T00:00:00Z' };
const rowMarks = (arm: Arm) => payload(arm)!.rows.map((row) => (['trIns', 'trDel'] as const)
  .map((key) => (row.trPr?.[key] as { author: string } | undefined)?.author ?? '-').join('/'));
function pickCells(arm: Arm, from: [number, number], to: [number, number]): void {
  const story = anchors(arm).find(({ row, column }) => row === from[0] && column === from[1])!.story;
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  execute(arm, tableCommand(arm, 'select', { selection: selection(paraId, 0, 0, story) }));
  selectCells(arm, from, to);
}
const suggestRow = (arm: Arm, kind: 'deleteTableRow' | 'insertTableRow') => execute(arm, tableCommand(arm, kind,
  { ...(kind === 'insertTableRow' ? { side: 'below' } : {}), suggesting: bob })).status;
const resolveBy = (arm: Arm, author: string, kind: 'acceptRevision' | 'rejectRevision') => execute(arm, tableCommand(arm, kind, {
  revisionId: arm.engine.geometryReader.listRevisions().find((revision) => revision.author === author)!.revisionId,
  expectVersion: arm.engine.proposalEngine.version(),
})).status;

for (const every of ['table', 'column'] as const) {
  test(`suggesting_the_deletion_of_every_${every}_keeps_an_earlier_row_deletion`, async () => {
    const arm = await inCell('C');
    expect(suggestRow(arm, 'deleteTableRow')).toBe('applied');
    const suggest = () => {
      if (every === 'column') pickCells(arm, [0, 0], [0, 1]);
      return execute(arm, tableCommand(arm, every === 'table' ? 'deleteTable' : 'deleteTableColumn', { suggesting: ada })).status;
    };
    expect(suggest()).toBe('applied');
    expect(rowMarks(arm)).toEqual(['-/Ada', '-/Bob']);
    expect(undo(arm).status).toBe('applied');
    expect(rowMarks(arm)).toEqual(['-/-', '-/Bob']);
    expect(redo(arm).status).toBe('applied');
    const marked = JSON.stringify(payload(arm));
    expect(suggest()).toBe('noop');
    expect(JSON.stringify(payload(arm))).toBe(marked);
    expect(resolveBy(arm, 'Ada', 'rejectRevision')).toBe('applied');
    expect(rowMarks(arm)).toEqual(['-/-', '-/Bob']);
    expect(resolveBy(arm, 'Bob', 'acceptRevision')).toBe('applied');
    expect(rowMarks(arm)).toEqual(['-/-']);
  }, TIMEOUT);
}

test('suggesting_refuses_to_merge_cells_of_rows_with_different_pending_changes', async () => {
  const merge = (arm: Arm) => execute(arm, tableCommand(arm, 'mergeTableCells', { suggesting: ada }));
  for (const kind of ['deleteTableRow', 'insertTableRow'] as const) {
    const arm = await inCell('C');
    expect(suggestRow(arm, kind)).toBe('applied');
    const before = JSON.stringify(payload(arm));
    const last = payload(arm)!.rows.length - 1;
    pickCells(arm, [last - 1, 0], [last, 0]);
    expect(merge(arm)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
    expect(JSON.stringify(payload(arm))).toBe(before);
    pickCells(arm, [last, 0], [last, 1]);
    expect(merge(arm).status).toBe('applied');
  }

  const separate = await inCell('A');
  for (const text of ['A', 'C']) {
    await inCellOn(separate, text);
    expect(suggestRow(separate, 'deleteTableRow')).toBe('applied');
  }
  pickCells(separate, [0, 0], [1, 0]);
  expect(merge(separate)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });

  const shared = await inCell('A');
  expect(execute(shared, tableCommand(shared, 'deleteTable', { suggesting: bob })).status).toBe('applied');
  pickCells(shared, [0, 0], [1, 0]);
  expect(merge(shared).status).toBe('applied');
  expect(resolveBy(shared, 'Bob', 'acceptRevision')).toBe('applied');
  expect(payload(shared)).toBeNull();
}, TIMEOUT);

test('suggesting_a_merge_reads_the_rows_an_existing_merged_cell_reaches', async () => {
  const merged = paragraph('Before') + table([
    cell('A', '<w:vMerge w:val="restart"/>') + cell('B', '<w:vMerge w:val="restart"/>') + cell('E'),
    cell('', '<w:vMerge/>') + cell('', '<w:vMerge/>') + cell('F'),
  ], 3) + paragraph('After');
  const arm = await inCell('F', merged);
  expect(suggestRow(arm, 'deleteTableRow')).toBe('applied');
  pickCells(arm, [0, 1], [0, 2]);
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', { suggesting: ada })))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  pickCells(arm, [0, 0], [0, 1]);
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', { suggesting: ada })).status).toBe('applied');
}, TIMEOUT);

test('suggesting_a_split_keeps_the_new_rows_under_the_pending_change_of_their_row', async () => {
  for (const [kind, resolve, marks] of [
    ['deleteTableRow', 'acceptRevision', '-/Bob'],
    ['insertTableRow', 'rejectRevision', 'Bob/-'],
  ] as const) {
    const arm = await inCell('C');
    expect(suggestRow(arm, kind)).toBe('applied');
    const last = payload(arm)!.rows.length - 1;
    pickCells(arm, [last, 0], [last, 0]);
    expect(execute(arm, tableCommand(arm, 'splitTableCell', { rows: 2, columns: 1, suggesting: ada })).status).toBe('applied');
    expect(rowMarks(arm).slice(last)).toEqual([marks, marks]);
    expect(resolveBy(arm, 'Bob', resolve)).toBe('applied');
    expect(rowMarks(arm)).toEqual(Array.from({ length: last }, () => '-/-'));
    expect(anchors(arm).map((anchor) => cellText(arm, anchor.story!))).toEqual(['A', 'B', 'C', 'D'].slice(0, last * 2));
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

/** Every table command, each with payloads it takes on a table of two rows and columns. */
const EVERY_TABLE_COMMAND: Record<TableCommandIntent['kind'], Record<string, unknown>[]> = {
  insertTableRow: [{ side: 'below' }], insertTableColumn: [{ side: 'right' }], deleteTableRow: [{}], deleteTableColumn: [{}], deleteTable: [{}],
  mergeTableCells: [{}], splitTableCell: [{ rows: 2, columns: 2 }], setTableCellShading: [{ color: 'FF0000' }],
  setTableBorders: [{ borders: { top: { style: 'single', size: 8, color: { rgb: 'FF0000' } } } }],
  setTableProperties: [{ op: 'patch', patch: { justification: 'center' } }], setTableHeaderRows: [{ count: 1 }],
};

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
