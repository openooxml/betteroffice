import { afterEach, expect, spyOn, test } from 'bun:test';
import {
  TIMEOUT, closeCommandEngines, execute, layOutCommandBody, openCommandEngine, selection,
  type CommandArm,
} from './residentCommandTestSupport';
import type { DocxCommandEnvelope } from './residentCommandProtocol';
import type { YrsCellBorders } from './index';
import { readTableFragment } from './clipboardFragment';
import { projectDocxEditState } from './residentCommandEditState';
import { readResidentProperties } from './residentProperties';
import { tableAnchors, type TablePayload } from './storyPlainText';
import { unzipContainer } from '../wasm/opc';
import { resolveTableTarget, type TableCommandIntent } from './residentCommandTables';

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

test('table_indent_title_and_description_change_undo_and_survive_a_save', async () => {
  const own = '<w:tblInd w:w="300" w:type="dxa"/><w:tblCaption w:val="Old"/><w:tblDescription w:val="Old text"/>';
  for (const properties of ['', own]) {
    const arm = await inCell('A', body.replace('<w:tblGrid>', `<w:tblPr><w:tblW w:w="4000" w:type="dxa"/>${properties}</w:tblPr><w:tblGrid>`));
    const before = JSON.stringify(payload(arm));
    const context = () => projectDocxEditState(arm.engine, arm.state).tableContext;
    const set = (patch: Record<string, unknown>) => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'patch', patch }));
    const saved = async () => {
      const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
      return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).match(/<w:tblPr>.*?<\/w:tblPr>/s)![0];
    };
    expect(context()).toMatchObject(properties
      ? { tableIndent: 300, tableCaption: 'Old', tableDescription: 'Old text' }
      : { tableIndent: 0, tableCaption: '', tableDescription: '' });
    expect(set({ indent: -227, caption: 'Orders & "plan"', description: 'By month' }).status).toBe('applied');
    const changed = { tableIndent: -227, tableCaption: 'Orders & "plan"', tableDescription: 'By month' };
    expect(context()).toMatchObject(changed);
    const xml = await saved();
    expect(xml).toMatch(/<w:tblInd (?=[^>]*w:w="-227")[^>]*w:type="dxa"/);
    expect(xml).toContain('<w:tblCaption w:val="Orders &amp; &quot;plan&quot;"/>');
    expect(xml).toContain('<w:tblDescription w:val="By month"/>');
    expect(xml).toContain('<w:tblW w:w="4000" w:type="dxa"/>');
    expect(undo(arm).status).toBe('applied');
    expect(JSON.stringify(payload(arm))).toBe(before);
    expect(redo(arm).status).toBe('applied');
    expect(context()).toMatchObject(changed);
    expect(set({ indent: null, caption: '', description: null }).status).toBe('applied');
    expect(context()).toMatchObject({ tableIndent: 0, tableCaption: '', tableDescription: '' });
    expect(await saved()).not.toMatch(/tblInd|tblCaption|tblDescription/);
    for (const patch of [{ indent: 1.5 }, { indent: 31681 }, { indent: '5' }, { caption: 1 }, { description: true }, { caption: 'a\ud800b' }]) {
      expect(set(patch)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    }
  }
}, TIMEOUT);

test('cell_spacing_replaces_that_of_the_rows_undoes_and_survives_a_save', async () => {
  const spacing = (twips: number) => `<w:tblCellSpacing w:w="${twips}" w:type="dxa"/>`;
  const borders = '<w:tblBorders><w:top w:val="single" w:sz="8" w:color="0070C0"/><w:insideH w:val="single" w:sz="4" w:color="C00000"/></w:tblBorders>';
  const bodyWith = (own: string) => body.replace('<w:tblGrid>', `<w:tblPr>${own}${borders}</w:tblPr><w:tblGrid>`)
    .replaceAll('<w:tr>', own ? `<w:tr><w:trPr>${own}</w:trPr>` : '<w:tr>');
  // Word writes the spacing on the table and on every row.
  for (const twips of [0, 30]) {
    const arm = await inCell('A', bodyWith(twips ? spacing(twips) : ''));
    const before = JSON.stringify(payload(arm));
    const shown = (on = arm) => projectDocxEditState(on.engine, on.state).tableContext!.tableCellSpacing;
    const set = (cellSpacing: unknown) => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'patch', patch: { cellSpacing } }));
    const saved = async () => {
      const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
      return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
    };
    expect(shown()).toBe(twips);
    expect(set(57).status).toBe('applied');
    expect(shown()).toBe(57);
    const xml = await saved();
    expect(xml.match(/<w:tblCellSpacing [^>]*>/g)).toEqual([spacing(57)]);
    expect(xml).not.toContain('tcBorders');
    expect(shown(await inCell('A', xml.match(/<w:body>(.*)<\/w:body>/s)![1]))).toBe(57);
    expect(undo(arm).status).toBe('applied');
    expect(JSON.stringify(payload(arm))).toBe(before);
    for (const none of [0, null]) {
      expect(set(57).status).toBe('applied');
      expect(set(none).status).toBe('applied');
      expect(shown()).toBe(0);
      expect(await saved()).not.toContain('tblCellSpacing');
    }
    for (const wrong of [-1, 0.5, 15841, '57']) expect(set(wrong)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
}, TIMEOUT);

test('a_table_shows_the_cell_spacing_of_its_style_until_it_has_its_own', async () => {
  const styles = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="table" w:styleId="Web"><w:name w:val="Web"/>' +
    '<w:tblPr><w:tblCellSpacing w:w="20" w:type="dxa"/></w:tblPr></w:style></w:styles>';
  const arm = await openCommandEngine([], { stylesXml: styles, bodyXml: body.replace('<w:tblGrid>', '<w:tblPr><w:tblStyle w:val="Web"/></w:tblPr><w:tblGrid>') });
  await inCellOn(arm, 'A');
  const shown = () => projectDocxEditState(arm.engine, arm.state).tableContext!.tableCellSpacing;
  for (const [cellSpacing, expected] of [[0, 0], [57, 57], [null, 20]]) {
    expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'patch', patch: { cellSpacing } })).status).toBe('applied');
    expect(shown()).toBe(expected!);
  }
}, TIMEOUT);

test('borders_named_start_and_end_stay_beside_a_new_indent_and_title', async () => {
  const line = (side: string, color: string) => `<w:${side} w:val="single" w:sz="8" w:space="0" w:color="${color}"/>`;
  const bodyXml = paragraph('Before') + table([cell('A', `<w:tcBorders>${line('start', 'E00000')}${line('end', '0040E0')}</w:tcBorders>`) + cell('B'), cell('C') + cell('D')])
    .replace('<w:tblGrid>', `<w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblBorders>${line('start', '00A040')}${line('end', 'A000A0')}</w:tblBorders></w:tblPr><w:tblGrid>`) + paragraph('After');
  for (const shading of [false, true]) {
    const arm = await inCell('A', bodyXml);
    expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'patch', patch: { indent: 200, caption: 'Title', description: 'Text' } })).status).toBe('applied');
    if (shading) expect(execute(arm, tableCommand(arm, 'setTableCellShading', { color: 'FFFF00' })).status).toBe('applied');
    const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
    const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
    const [settings, first] = [xml.match(/<w:tblPr>.*?<\/w:tblPr>/s)![0], xml.match(/<w:tc>.*?<\/w:tc>/s)![0]];
    for (const [source, start, end] of [[settings, '00A040', 'A000A0'], [first, 'E00000', '0040E0']] as const) {
      expect(source).toMatch(new RegExp(`<w:(?:start|left) [^>]*w:color="${start}"`));
      expect(source).toMatch(new RegExp(`<w:(?:end|right) [^>]*w:color="${end}"`));
    }
    expect(settings).toMatch(/<w:tblInd (?=[^>]*w:w="200")/);
    expect(settings).toContain('<w:tblCaption w:val="Title"/><w:tblDescription w:val="Text"/>');
    expect(first.includes('FFFF00')).toBe(shading);
  }
}, TIMEOUT);

test('an_indent_and_title_chosen_with_a_row_height_are_one_step', async () => {
  const arm = await inCell();
  const before = JSON.stringify(payload(arm));
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format',
    patch: { table: { indent: 200, caption: 'Title' }, rows: { height: { exact: 567 } } } })).status).toBe('applied');
  const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  expect(xml).toMatch(/<w:tblInd (?=[^>]*w:w="200")/);
  expect(xml).toContain('<w:tblCaption w:val="Title"/>');
  expect(xml.match(/<w:trHeight (?=[^>]*w:val="567")[^>]*w:hRule="exact"/g)).toHaveLength(1);
  expect(undo(arm).status).toBe('applied');
  expect(JSON.stringify(payload(arm))).toBe(before);
}, TIMEOUT);

test('line_breaks_and_tabs_in_a_table_description_survive_a_save', async () => {
  const arm = await inCell();
  const text = 'One & two\nthree\tfour\r\nfive';
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'patch', patch: { caption: 'a\tb', description: text } })).status).toBe('applied');
  const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  expect(xml).toContain('<w:tblCaption w:val="a&#9;b"/>');
  expect(xml).toContain('<w:tblDescription w:val="One &amp; two&#10;three&#9;four&#13;&#10;five"/>');
  const reopened = await inCell('A', xml.match(/<w:body>(.*)<\/w:body>/s)![1]);
  expect(projectDocxEditState(reopened.engine, reopened.state).tableContext).toMatchObject({ tableCaption: 'a\tb', tableDescription: text });
}, TIMEOUT);

test('an_inserted_table_saves_its_indent_and_title', async () => {
  const arm = await inCell();
  const at = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, tableCommand(arm, 'insertTable', { rows: 1, columns: 1, selection: selection(at, 6) })).status).toBe('applied');
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'patch', patch: { indent: 400, caption: 'New' } })).status).toBe('applied');
  const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const tables = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).match(/<w:tbl>.*?<\/w:tbl>/gs)!;
  expect(tables).toHaveLength(2);
  expect(tables[0]).toMatch(/<w:tblInd (?=[^>]*w:w="400")/);
  expect(tables[0]).toContain('<w:tblCaption w:val="New"/>');
  expect(tables[1]).not.toMatch(/tblInd|tblCaption/);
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
    { op: 'patch', patch: { indent: 300, caption: 'Title', description: 'Text' } },
    { op: 'format', patch: { cells: { textDirection: 'btLr' } } },
    { op: 'format', patch: { cells: { margins: { top: 100 }, noWrap: true, verticalAlign: 'center' } } },
    { op: 'format', patch: { table: { justification: 'center', indent: -200 }, rows: { height: { exact: 567 } }, columns: { width: 1500 } } }]) {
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
  for (const [width, grid] of [[1234, [1000, 1234, 1234]], ['equal', [1000, 2500, 2500]]] as const) {
    const caret = await inCell('B', xml);
    expect(setSizes(caret, 'columns', { width }).status).toBe('applied');
    expect(payload(caret)!.grid).toEqual([...grid]);
  }
}, TIMEOUT);

test('a_row_height_ends_at_the_row_a_merged_cell_starts_in', async () => {
  const xml = sizedTable([2000, 2000], [cell('A') + cell('B'), cell('C') + cell('D', '<w:vMerge w:val="restart"/>'),
    cell('E') + cell('', '<w:vMerge/>'), cell('G') + cell('H')], FIXED).replace(paragraph('E'), paragraph('E').repeat(3));
  const typed = await inCell('B', xml);
  selectCells(typed, [0, 1], [1, 1]);
  expect(setSizes(typed, 'rows', { height: { atLeast: 1000 } }).status).toBe('applied');
  const heights = () => payload(typed)!.rows.map(({ trPr }) => trPr?.height ?? null);
  expect(heights()).toEqual([1000, 1000, null, null]);
  expect(projectDocxEditState(typed.engine, typed.state).tableContext!.rowHeight).toEqual({ atLeast: 1000 });
  await inCellOn(typed, 'D');
  expect(setSizes(typed, 'rows', { height: { atLeast: 1200 } }).status).toBe('applied');
  expect(heights()).toEqual([1000, 1200, null, null]);
  selectCells(typed, [0, 1], [1, 1]);
  expect(setSizes(typed, 'rows', { cantSplit: true }).status).toBe('applied');
  expect(payload(typed)!.rows.map(({ trPr }) => (trPr?._originalFormatting as { cantSplit?: boolean } | undefined)?.cantSplit ?? false)).toEqual([true, true, false, false]);
  expect(projectDocxEditState(typed.engine, typed.state).tableContext!.rowCantSplit).toBe(true);
  selectCells(typed, [1, 1], [3, 1]);
  expect(setSizes(typed, 'rows', { height: { atLeast: 1400 } }).status).toBe('applied');
  expect(heights()).toEqual([1000, 1400, 1400, 1400]);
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
  await inCellOn(arm, 'G');
  expect(sizes()).toEqual(['auto', false, undefined, undefined]);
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
    ['setTableProperties', { op: 'sort', patch: { keys: [{ column: 0, direction: 'descending' }], header: false, rows: 'all' } }],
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

const people = paragraph('Before') + table([
  cell('Name') + cell('Amount'), cell('Żak') + cell('5,00 zł'), cell('Łoś') + cell('1 200,00 zł'),
  cell('Lis') + cell('5,00 zł'), cell('Ćma') + cell('30,00 zł'),
]) + paragraph('After');
const unsorted = ['Name', 'Żak', 'Łoś', 'Lis', 'Ćma'];
const firstColumn = (arm: Arm) => payload(arm)!.rows.map((row) => cellText(arm, row.cells[0]!.story));
const sortBy = (arm: Arm, patch: object, extra: object = {}) => execute(arm, tableCommand(arm, 'setTableProperties', {
  op: 'sort', patch: { header: true, rows: 'all', language: 'pl', ...patch }, ...extra,
}));

const tableStyle = (id: string, properties: string) => '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/>${properties}</w:style></w:styles>`;

async function reopened(arm: Arm): Promise<Arm> {
  const saved = await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false });
  return openCommandEngine([], { bytes: new Uint8Array(saved) });
}

test('sorting_by_two_columns_moves_whole_rows_and_undoes_in_one_step', async () => {
  const arm = await inCell('Lis', people);
  const before = payload(arm)!;
  const keys = [{ column: 1, direction: 'descending', type: 'number' }, { column: 0, direction: 'ascending', type: 'text' }];
  const applied = sortBy(arm, { keys });
  expect(applied.status).toBe('applied');
  expect(cellText(arm, validFocus(arm, applied).story)).toBe('Lis');
  const order = ['Name', 'Łoś', 'Ćma', 'Lis', 'Żak'];
  expect(firstColumn(arm)).toEqual(order);
  expect(payload(arm)!.rows).toEqual([0, 2, 4, 3, 1].map((row) => before.rows[row]!));
  const saved = await reopened(arm);
  expect(payload(saved)!.rows.map((row) => row.cells.map((entry) => cellText(saved, entry.story)))).toEqual([
    ['Name', 'Amount'], ['Łoś', '1 200,00 zł'], ['Ćma', '30,00 zł'], ['Lis', '5,00 zł'], ['Żak', '5,00 zł'],
  ]);
  expect(sortBy(arm, { keys }).status).toBe('noop');
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)).toEqual(before);
  expect(redo(arm).status).toBe('applied');
  expect(firstColumn(arm)).toEqual(order);
}, TIMEOUT);

/** The selected rows as the editor shows them, which have to be those the next command takes. */
function selectedRows(arm: Arm): number[] {
  const { first, last } = projectDocxEditState(arm.engine, arm.state).tableContext!.selectedRows!;
  const { anchor, head } = resolveTableTarget(arm.engine, arm.state.selection!)!.range;
  expect([first, last]).toEqual([Math.min(anchor.row, head.row), Math.max(anchor.row, head.row)]);
  return [first, last];
}

test('after_a_sort_the_rows_shown_as_selected_are_those_the_next_command_takes', async () => {
  const keys = [{ column: 0, direction: 'ascending' }];
  for (const caret of ['b', 'a', 'd', 'c']) {
    const arm = await inCell(caret, table(['b', 'a', 'd', 'c'].map((text) => cell(text) + cell('1'))) + paragraph('After'));
    selectCells(arm, [0, 0], [3, 1]);
    expect(sortBy(arm, { keys, header: false, rows: 'selected' }).status).toBe('applied');
    expect(firstColumn(arm)).toEqual(['a', 'b', 'c', 'd']);
    expect(selectedRows(arm)).toEqual([0, 3]);
    expect(sortBy(arm, { keys: [{ column: 0, direction: 'descending' }], header: false, rows: 'selected' }).status).toBe('applied');
    expect(firstColumn(arm)).toEqual(['d', 'c', 'b', 'a']);
    for (const step of [undo, undo, redo]) {
      expect(step(arm).status).toBe('applied');
      selectedRows(arm);
    }
  }
  const watching = await inCell('a', table(['b', 'a', 'd', 'c'].map((text) => cell(text) + cell('1'))) + paragraph('After'));
  selectCells(watching, [0, 0], [2, 0]);
  expect(selectedRows(watching)).toEqual([0, 2]);
  watching.engine.reorderTableRows({ story: 'body', tableIndex: 0 }, [0, 2, 3, 1]);
  expect(selectedRows(watching)).toEqual([3, 3]);
}, TIMEOUT);

test('a_sort_that_cannot_be_made_says_why_and_changes_nothing', async () => {
  const arm = await inCell('Lis', people);
  const by = (column: number, type?: string) => [{ column, direction: 'ascending', ...(type ? { type } : {}) }];
  for (const [patch, reason] of [
    [{ keys: by(1, 'number'), header: false }, 'not-a-number'], [{ keys: by(0, 'date') }, 'not-a-date'],
    [{ keys: by(5) }, 'invalid-cell-target'], [{ keys: by(0), rows: 'selected' }, 'too-few-rows'],
    [{ keys: [] }, 'invalid-payload'], [{ keys: [...by(0), ...by(0), ...by(0), ...by(0)] }, 'invalid-payload'],
    [{ keys: by(0, 'color') }, 'invalid-payload'], [{ keys: by(-1) }, 'invalid-payload'],
    [{ keys: by(0), language: 'en_US' }, 'invalid-payload'], [{ keys: by(0), rows: 'some' }, 'invalid-payload'],
  ] as const) expect([reason, sortBy(arm, patch)]).toMatchObject([reason, { status: 'refused', reason }]);
  const keys = by(0);
  expect(sortBy(arm, { keys }, { suggesting: { name: 'W', date: '2026-01-01' } })).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(sortBy(arm, { keys }, { expectVersion: 'earlier' })).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(firstColumn(arm)).toEqual(unsorted);
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below', suggesting: { name: 'W', date: '2026-01-01' } })).status).toBe('applied');
  expect(sortBy(arm, { keys })).toMatchObject({ status: 'refused', reason: 'pending-revisions' });
  expect(undo(arm).status).toBe('applied');
  expect(execute(arm, tableCommand(arm, 'deleteTable', { suggesting: { name: 'W', date: '2026-01-01' } })).status).toBe('applied');
  expect(sortBy(arm, { keys })).toMatchObject({ status: 'refused', reason: 'pending-revisions' });
  expect(() => arm.engine.reorderTableRows({ story: 'body', tableIndex: 0 }, [0, 2, 1, 3, 4])).toThrow('suggested rows');
  expect(firstColumn(arm)).toEqual(unsorted);

  const merged = await inCell('C', table([cell('A', '<w:gridSpan w:val="2"/>'), cell('B') + cell('C'), cell('D') + cell('E')]) + paragraph('After'));
  expect(sortBy(merged, { keys })).toMatchObject({ status: 'refused', reason: 'merged-cells' });
}, TIMEOUT);

const RANGES: [name: string, start: string, end: string][] = [
  ['bookmark', '<w:bookmarkStart w:id="5" w:name="span"/>', '<w:bookmarkEnd w:id="5"/>'],
  ['comment', '<w:commentRangeStart w:id="0"/>', '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'],
  ['permission', '<w:permStart w:id="9" w:edGrp="everyone"/>', '<w:permEnd w:id="9"/>'],
  ['field', '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>QUOTE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>',
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'],
];
const ranged = (before: string, text: string, after: string) => cell(text).replace('<w:p>', `<w:p>${before}`).replace('</w:p>', `${after}</w:p>`);

test.each(RANGES)('a_%s_over_two_rows_keeps_them_from_being_sorted', async (_, start, end) => {
  const keys = [{ column: 0, direction: 'ascending' }];
  const arm = await inCell('b', table([ranged(start, 'c', ''), cell('b'), ranged('', 'a', end)], 1) + paragraph('After'));
  expect(sortBy(arm, { keys, header: false })).toMatchObject({ status: 'refused', reason: 'range-across-rows' });
  expect(firstColumn(arm).slice(1)).toEqual(['b', 'a']);
  expect(() => arm.engine.reorderTableRows({ story: 'body', tableIndex: 0 }, [2, 1, 0])).toThrow('share a range');

  // Rows 1 and 3 stay, but row 2 would leave the range between them.
  const crossed = await inCell('d', table([cell('c'), ranged(start, 'b', ''), cell('a'), ranged('', 'd', end), cell('e')], 1) + paragraph('After'));
  expect(sortBy(crossed, { keys, header: false })).toMatchObject({ status: 'refused', reason: 'range-across-rows' });
  expect(() => crossed.engine.reorderTableRows({ story: 'body', tableIndex: 0 }, [2, 1, 0, 3, 4])).toThrow('share a range');

  // The rows outside the range can be sorted.
  const beside = await inCell('b', table([ranged(start, 'x', ''), ranged('', 'y', end), cell('b'), cell('a')], 1) + paragraph('After'));
  selectCells(beside, [2, 0], [3, 0]);
  expect(sortBy(beside, { keys, header: false, rows: 'selected' }).status).toBe('applied');
  expect(firstColumn(beside).slice(2)).toEqual(['a', 'b']);
}, TIMEOUT);

test.each(RANGES)('a_%s_within_a_row_does_not_keep_it_from_being_sorted', async (name, start, end) => {
  const arm = await inCell('b', table([ranged(start, 'c', end), cell('b'), cell('a')], 1) + paragraph('After'));
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  expect(payload(arm)!.rows.map((row) => arm.engine.paragraphs(row.cells[0]!.story)[0]!.text.replace('\ufffc', ''))).toEqual(['a', 'b', name === 'field' ? '' : 'c']);
}, TIMEOUT);

test.each(RANGES)('a_%s_around_the_table_does_not_keep_it_from_being_sorted', async (_, start, end) => {
  const outside = (marker: string) => `<w:p>${marker}</w:p>`;
  const arm = await inCell('b', outside(start) + table([cell('c'), cell('b'), cell('a')], 1) + outside(end));
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  expect(firstColumn(arm)).toEqual(['a', 'b', 'c']);
}, TIMEOUT);

test('a_bookmark_between_rows_keeps_the_table_from_being_sorted', async () => {
  const bodyXml = table([cell('c'), cell('b'), cell('a')], 1).replace('</w:tr><w:tr>', '</w:tr><w:bookmarkStart w:id="6" w:name="rows"/><w:tr>')
    .replace('</w:tbl>', '<w:bookmarkEnd w:id="6"/></w:tbl>') + paragraph('After');
  expect(sortBy(await inCell('b', bodyXml), { keys: [{ column: 0, direction: 'ascending' }], header: false }))
    .toMatchObject({ status: 'refused', reason: 'range-across-rows' });
}, TIMEOUT);

test('sorting_the_selected_rows_leaves_the_others', async () => {
  const arm = await inCell('Żak', people);
  selectCells(arm, [1, 0], [3, 1]);
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false, rows: 'selected' }).status).toBe('applied');
  expect(firstColumn(arm)).toEqual(['Name', 'Lis', 'Łoś', 'Żak', 'Ćma']);
}, TIMEOUT);

test('rows_repeated_on_every_page_stay_first', async () => {
  const arm = await inCell('b', (table([cell('x') + cell('1'), cell('b') + cell('2'), cell('a') + cell('3')]) + paragraph('After'))
    .replace('<w:tr>', '<w:tr><w:trPr><w:tblHeader/></w:trPr>'));
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  expect(firstColumn(arm)).toEqual(['x', 'a', 'b']);
}, TIMEOUT);

test('rows_set_to_repeat_stay_first_until_they_repeat_no_longer', async () => {
  const arm = await inCell('c', table([cell('d'), cell('c'), cell('b'), cell('a')], 1) + paragraph('After'));
  const repeat = (count: number) => expect(execute(arm, tableCommand(arm, 'setTableHeaderRows', { count })).status).toBe('applied');
  const sorted = (from: Arm) => [firstColumn(from), payload(from)!.rows.map((row) => row.trPr?.isHeader === true)];
  const by = (direction: string, header: boolean) => expect(sortBy(arm, { keys: [{ column: 0, direction }], header }).status).toBe('applied');
  repeat(2);
  by('ascending', true);
  expect(sorted(arm)).toEqual([['d', 'c', 'a', 'b'], [true, true, false, false]]);
  by('descending', false);
  expect(sorted(arm)).toEqual([['d', 'c', 'b', 'a'], [true, true, false, false]]);
  expect(sorted(await reopened(arm))).toEqual(sorted(arm));
  expect(() => arm.engine.reorderTableRows({ story: 'body', tableIndex: 0 }, [1, 0, 2, 3])).toThrow('headers');
  repeat(0);
  by('ascending', true);
  expect(firstColumn(arm)).toEqual(['d', 'a', 'b', 'c']);
  by('ascending', false);
  expect(sorted(arm)).toEqual([['a', 'b', 'c', 'd'], [false, false, false, false]]);
}, TIMEOUT);

test('a_row_takes_its_height_its_page_setting_and_its_turned_text_along_when_sorted', async () => {
  const arm = await inCell('b', table([cell('c'), cell('b'), cell('a')], 1) + paragraph('After'));
  const format = { op: 'format', patch: { rows: { height: { exact: 567 }, cantSplit: true }, columns: { width: 2600 }, cells: { textDirection: 'btLr' } } };
  expect(execute(arm, tableCommand(arm, 'setTableProperties', format)).status).toBe('applied');
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  await inCellOn(arm, 'c');
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'descending' }], header: true }).status).toBe('applied');
  for (const from of [arm, await reopened(arm)]) {
    const { grid, rows } = payload(from)!;
    expect(grid).toEqual([2600]);
    expect(rows.map((row) => [cellText(from, row.cells[0]!.story), row.trPr?.height ?? null, row.trPr?.heightRule ?? null,
      (row.trPr?._originalFormatting as { cantSplit?: boolean } | null)?.cantSplit ?? false, row.cells[0]!.tcPr?.textDirection ?? null]))
      .toEqual([['a', null, null, false, null], ['c', null, null, false, null], ['b', 567, 'exact', true, 'btLr']]);
  }
}, TIMEOUT);

test('rows_joined_by_a_merge_are_not_sorted', async () => {
  const keys = [{ column: 0, direction: 'descending' }];
  const refused = (arm: Arm) => {
    const before = payload(arm);
    expect(sortBy(arm, { keys, header: false })).toMatchObject({ status: 'refused', reason: 'merged-cells' });
    expect(() => arm.engine.reorderTableRows({ story: 'body', tableIndex: 0 }, [2, 0, 1])).toThrow('merged cells');
    expect(payload(arm)).toEqual(before);
  };
  const arm = await inCell('A', table([cell('A') + cell('B'), cell('C') + cell('D'), cell('E') + cell('F')]) + paragraph('After'));
  selectCells(arm, [0, 0], [1, 1]);
  expect(execute(arm, tableCommand(arm, 'mergeTableCells', {})).status).toBe('applied');
  const saved = await reopened(arm);
  for (const from of [arm, saved]) {
    expect(payload(from)!.rows.map((row) => row.cells.length)).toEqual([1, 0, 2]);
    await inCellOn(from, 'E');
    refused(from);
  }
  // A covered row that holds text of its own keeps its cells, which Word hides.
  const merged = (merge: string, first: string, second: string) => cell(first, merge) + cell(second, merge);
  const hidden = await inCell('E', table([merged('<w:vMerge w:val="restart"/>', 'A', 'B'), merged('<w:vMerge/>', 'C', 'D'), cell('E') + cell('F')]) + paragraph('After'));
  expect(payload(hidden)!.rows.map((row) => row.cells.length)).toEqual([2, 2, 2]);
  refused(hidden);
}, TIMEOUT);

test('a_citation_goes_with_its_row_and_keeps_its_own_data', async () => {
  const mark = (kind: string, held = '') => `<w:r><w:fldChar w:fldCharType="${kind}">${held}</w:fldChar></w:r>`;
  const code = (value: string) => `<w:r><w:instrText xml:space="preserve"> ${value} </w:instrText></w:r>`;
  // As EndNote writes it, with a field of its own data inside. All of them read the same.
  const cite = (of: string) => {
    const held = `<w:fldData xml:space="preserve">${btoa(`data of ${of}`)}</w:fldData>`;
    return `<w:p><w:r><w:t xml:space="preserve">see </w:t></w:r>${mark('begin', held)}${code('ADDIN EN.CITE')}${mark('begin', held)}${code('ADDIN EN.CITE.DATA')}${mark('end')}${mark('separate')}<w:r><w:t>(1)</w:t></w:r>${mark('end')}</w:p>`;
  };
  const bodyXml = cite('before') + table(['c', 'a', 'd', 'b'].map((key) => `${cell(key)}<w:tc><w:tcPr/>${cite(key)}</w:tc>`)) + cite('after');
  const cited = (bytes: Uint8Array) => {
    const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
    const held = (of: string) => [...of.matchAll(/<w:fldData[^>]*>\s*([^<\s]+)/g)].map(([, data]) => atob(data!).replace('data of ', ''));
    const rows = [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gs)].map(([row]) => [/<w:t[ >][^<]*?>?([a-d])<\/w:t>/.exec(row)?.[1], ...held(row)].join(' '));
    return [...rows, ...held(xml.replace(/<w:tbl>.*<\/w:tbl>/s, '')), xml.split('>sxee <').length - 1];
  };
  for (const letters of [0, 1]) {
    const rows = (...keys: string[]) => [...keys.map((key) => `${key} ${key} ${key}`), 'before', 'before', 'after', 'after', letters];
    const arm = await inCell('c', bodyXml);
    const saved = async () => cited(new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false })));
    if (letters) {
      const story = payload(arm)!.rows[3]!.cells[1]!.story;
      arm.engine.insertText({ story, paraId: arm.engine.paragraphs(story)[0]!.paraId!, offset: 1 }, 'x');
    }
    expect(await saved()).toEqual(rows('c', 'a', 'd', 'b'));
    expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
    expect(await saved()).toEqual(rows('a', 'b', 'c', 'd'));
    expect(sortBy(arm, { keys: [{ column: 0, direction: 'descending' }], header: false }).status).toBe('applied');
    expect(await saved()).toEqual(rows('d', 'c', 'b', 'a'));
    expect(undo(arm).status).toBe('applied');
    expect(await saved()).toEqual(rows('a', 'b', 'c', 'd'));
  }
}, TIMEOUT);

test('a_diagonal_border_moves_with_its_cell_and_not_into_a_row_added_beside_it', async () => {
  const line = (side: string) => `<w:tcBorders><w:${side} w:val="single" w:sz="8" w:space="0" w:color="0000FF"/></w:tcBorders>`;
  const arm = await inCell('b', table([cell('c', line('tl2br')), cell('b', line('tr2bl')), cell('a')], 1) + paragraph('After'));
  expect(execute(arm, tableCommand(arm, 'insertTableRow', { side: 'below' })).status).toBe('applied');
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  const drawn = (from: Arm) => payload(from)!.rows.map(({ cells: [entry] }) => {
    const borders = entry!.tcPr?.borders as YrsCellBorders | null | undefined;
    return [cellText(from, entry!.story), !!borders?.tl2br, !!borders?.tr2bl];
  });
  const other = await openCommandEngine(['Other']);
  other.engine.insertTableFragment({ story: 'body', paraId: other.engine.paragraphs('body')[0]!.paraId!, offset: 0 }, readTableFragment({
    tablePayload: arm.engine.tablePayload, storySegments: arm.engine.geometryReader.storySegments,
  }, { story: 'body', tableIndex: 0 }));
  for (const from of [arm, await reopened(arm), other, await reopened(other)]) {
    expect(drawn(from)).toEqual([['', false, false], ['a', false, false], ['b', false, true], ['c', true, false]]);
  }
}, TIMEOUT);

test('sorting_keeps_the_banding_of_the_table_style_and_saves_none_of_it', async () => {
  const stylesXml = tableStyle('Banded', '<w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>' +
    '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="DDEEFF"/></w:tcPr></w:tblStylePr>');
  const own = '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>';
  const bodyXml = table([cell('c') + cell('1'), cell('b', own) + cell('2'), cell('a') + cell('3'), cell('d') + cell('4')])
    .replace('<w:tblGrid>', '<w:tblPr><w:tblStyle w:val="Banded"/><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>') + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml, stylesXml });
  await inCellOn(arm, 'c');
  const fills = (from: Arm) => payload(from)!.rows.map((row) => row.cells.map((entry) => entry.tcPr?.backgroundColor ?? null));
  expect(fills(arm)).toEqual([['DDEEFF', 'DDEEFF'], ['FF0000', null], ['DDEEFF', 'DDEEFF'], [null, null]]);
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  expect(firstColumn(arm)).toEqual(['a', 'b', 'c', 'd']);
  const sorted = [['DDEEFF', 'DDEEFF'], ['FF0000', null], ['DDEEFF', 'DDEEFF'], [null, null]];
  expect(fills(arm)).toEqual(sorted);
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'descending' }], header: false }).status).toBe('applied');
  const descending = [['DDEEFF', 'DDEEFF'], [null, null], ['FF0000', 'DDEEFF'], [null, null]];
  expect(fills(arm)).toEqual(descending);
  expect(fills(await reopened(arm))).toEqual(descending);
}, TIMEOUT);

test.each([
  ['a_theme', '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Test"><a:accent1><a:srgbClr val="00FF00"/></a:accent1></a:clrScheme></a:themeElements></a:theme>', 'CCFFCC'],
  ['no_theme', undefined, null],
])('a_cell_sorted_to_where_one_had_its_own_shading_takes_the_style_color_with_%s', async (_, themeXml, color) => {
  const stylesXml = tableStyle('Banded', '<w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>' +
    '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="D9E2F3" w:themeFill="accent1" w:themeFillTint="33"/></w:tcPr></w:tblStylePr>');
  const bodyXml = table([cell('b', '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>'), cell('a'), cell('c')], 1)
    .replace('<w:tblGrid>', '<w:tblPr><w:tblStyle w:val="Banded"/><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>') + paragraph('After');
  const arm = await openCommandEngine([], { bodyXml, stylesXml, themeXml });
  await inCellOn(arm, 'a');
  const fills = (from: Arm) => payload(from)!.rows.map((row) => row.cells[0]!.tcPr?.backgroundColor ?? null);
  const band = fills(arm)[2];
  expect(band).toMatch(/^[0-9A-F]{6}$/);
  if (color) expect(band).toBe(color);
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  expect(fills(arm)).toEqual([band, 'FF0000', band]);
  expect(fills(await reopened(arm))).toEqual([band, 'FF0000', band]);
}, TIMEOUT);

const direct = (span = '') => `${span}<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="00FF00"/></w:tcBorders>` +
  '<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/><w:vAlign w:val="bottom"/>';
const single = table([cell('c'), cell('f', direct()), cell('b', direct())], 1);
test.each([
  ['an_inserted_row', single, 'insertTableRow', { side: 'below' }, [['b*'], ['c'], ['f*'], ['*']]],
  ['an_inserted_column', single, 'insertTableColumn', { side: 'right' }, [['b*', '*'], ['c', ''], ['f*', '*']]],
  ['a_split_cell', table([cell('c') + cell('d'), cell('f', direct('<w:gridSpan w:val="2"/>')), cell('b', direct()) + cell('e')]),
    'splitTableCell', { rows: 1, columns: 2 }, [['b*', 'e'], ['c', 'd'], ['f*', '*']]],
] as const)('%s_keeps_the_formatting_it_took_over_when_sorted', async (_, rows, kind, change, expected) => {
  const arm = await inCell('f', rows + paragraph('Between') + paragraph('After'));
  expect(execute(arm, tableCommand(arm, kind, change)).status).toBe('applied');
  const paraId = arm.engine.paragraphs('body').find((entry) => entry.text === 'After')!.paraId;
  const copied = readTableFragment({
    tablePayload: arm.engine.tablePayload, storySegments: arm.engine.geometryReader.storySegments,
  }, { story: 'body', tableIndex: 0 });
  arm.engine.insertTableFragment({ story: 'body', paraId, offset: 0 }, copied);
  // The last row goes first, in the table and in its pasted copy.
  const order = expected.length === 4 ? [3, 0, 1, 2] : [2, 0, 1];
  for (const tableIndex of [0, 1]) arm.engine.reorderTableRows({ story: 'body', tableIndex }, order);
  const shown = (from: Arm, index: number) => payload(from, 'body', index)!.rows.map((row) => row.cells.map(({ story, tcPr }) => {
    const { backgroundColor, verticalAlign, borders } = (tcPr ?? {}) as { backgroundColor?: string; verticalAlign?: string; borders?: YrsCellBorders };
    const own = [backgroundColor === 'FF0000', verticalAlign === 'bottom', borders?.top?.color?.rgb === '00FF00'];
    expect(new Set(own).size).toBe(1);
    return cellText(from, story!) + (own[0] ? '*' : '');
  }));
  const saved = await reopened(arm);
  for (const from of [arm, saved]) for (const index of [0, 1]) expect(shown(from, index)).toEqual(expected as unknown as string[][]);
}, TIMEOUT);

test('a_sort_moves_the_no_wrap_and_the_margins_of_a_cell_with_its_row', async () => {
  const margin = (side: string, width: number) => `<w:tcMar><w:${side} w:w="${width}" w:type="dxa"/></w:tcMar>`;
  const own = [['d', ''], ['c', '<w:noWrap/>'], ['b', margin('left', 200)], ['a', '<w:noWrap w:val="0"/>']] as const;
  const arm = await inCell('d', table(own.map(([text, properties]) => cell(text, properties)), 1) + paragraph('After'));
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { cells: { margins: { top: 100 } } } })).status).toBe('applied');
  expect(sortBy(arm, { keys: [{ column: 0, direction: 'ascending' }], header: false }).status).toBe('applied');
  const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']);
  const cells = xml.split('<w:tc>').slice(1).map((each) =>
    [/<w:t>(\w)</.exec(each)?.[1], (each.match(/<w:noWrap[^>]*>|<w:tcMar>.*?<\/w:tcMar>/g) ?? []).join('')]);
  expect(cells).toEqual([...own].reverse().map(([text, properties]) => [text, text === 'd' ? margin('top', 100) : properties]));
}, TIMEOUT);

test('the_edit_state_tells_whether_the_first_row_is_formatted_as_a_header', async () => {
  for (const [look, headerRow] of [
    ['', true], ['<w:tblLook w:val="0400"/>', false], ['<w:tblLook w:val="0020"/>', true], ['<w:tblLook w:firstRow="0" w:noVBand="1"/>', false],
  ] as const) {
    const arm = await inCell('A', body.replace('<w:tblGrid>', `<w:tblPr>${look}</w:tblPr><w:tblGrid>`));
    expect([look, projectDocxEditState(arm.engine, arm.state).tableContext?.headerRow]).toEqual([look, headerRow]);
  }
  // The look of the style counts where the table has none.
  const stylesXml = tableStyle('Plain', '<w:tblPr><w:tblLook w:val="0400"/></w:tblPr>');
  for (const [look, headerRow] of [['', false], ['<w:tblLook w:val="0020"/>', true]] as const) {
    const bodyXml = body.replace('<w:tblGrid>', `<w:tblPr><w:tblStyle w:val="Plain"/>${look}</w:tblPr><w:tblGrid>`);
    const arm = await openCommandEngine([], { bodyXml, stylesXml });
    await inCellOn(arm, 'A');
    expect([look, projectDocxEditState(arm.engine, arm.state).tableContext?.headerRow]).toEqual([look, headerRow]);
  }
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
      ['setTableProperties', { op: 'sort', patch: { keys: [{ column: 0, direction: 'descending' }], header: false, rows: 'all' } }],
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

test('an_exact_column_width_stays_exact_when_columns_come_and_go', async () => {
  const arm = await inCell();
  const sizes = () => { const { grid, tblPr } = payload(arm)!; return [grid, tblPr?.width]; };
  const run = (kind: string, values: Record<string, unknown>) => expect(execute(arm, tableCommand(arm, kind, values)).status).toBe('applied');
  run('setTableProperties', { op: 'format', patch: { columns: { width: 2835 } } });
  run('insertTableColumn', { side: 'right' });
  expect(sizes()).toEqual([[2835, 2835, 2000], 7670]);
  run('undo', {});
  expect(sizes()).toEqual([[2835, 2000], 4835]);
  await inCellOn(arm, 'B');
  run('deleteTableColumn', {});
  expect(sizes()).toEqual([[2835], 2835]);
  run('undo', {});
  expect(sizes()).toEqual([[2835, 2000], 4835]);
  run('redo', {});
  expect(sizes()).toEqual([[2835], 2835]);
}, TIMEOUT);

test('a_column_under_a_heading_leaves_the_others_as_wide_as_they_are_shown', async () => {
  const wide = (text: string, width: number, span = '') => cell(text, `<w:tcW w:w="${width}" w:type="dxa"/>${span}`);
  const xml = sizedTable([2000, 2000, 2000], [wide('Heading', 4000, '<w:gridSpan w:val="2"/>') + wide('X', 2000),
    wide('A', 2000) + wide('B', 2000) + wide('C', 2000)], `<w:tblW w:w="6000" w:type="dxa"/>${FIXED}`);
  for (const [command, values, shown, total, heading] of [
    ['insertTableColumn', { side: 'right' }, [2000, 2000, 2000, 2000], 8000, 6000], ['deleteTableColumn', {}, [2000, 2000], 4000, 2000]] as const) {
    const arm = await inCell('A', xml);
    expect(shownColumns(arm)).toEqual([2000, 2000, 2000]);
    expect(execute(arm, tableCommand(arm, command, values)).status).toBe('applied');
    layOutCommandBody(arm.engine);
    expect(shownColumns(arm)).toEqual([...shown]);
    const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
    const document = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
    const widths = (pattern: RegExp) => [...document.matchAll(pattern)].map((match) => Number(match[1]));
    expect([widths(/<w:tblW [^>]*w:w="(\d+)"/g), widths(/<w:gridCol w:w="(\d+)"/g), widths(/<w:tcW [^>]*w:w="(\d+)"/g).slice(0, 2)])
      .toEqual([[total], [...shown], [heading, 2000]]);
  }
}, TIMEOUT);

test('an_exact_width_covers_every_column_of_a_merged_cell', async () => {
  const merged = paragraph('Before') + table([
    cell('A') + cell('B') + cell('C') + cell('D'),
    cell('E') + cell('F', '<w:gridSpan w:val="2"/>') + cell('G'),
  ], 4) + paragraph('After');
  for (const [anchor, head, grid] of [
    [[0, 0], [1, 1], [900, 900, 900, 2000]],
    [[1, 1], [0, 0], [900, 900, 900, 2000]],
    [[0, 2], [1, 3], [2000, 900, 900, 900]],
    [[1, 1], [1, 1], [2000, 900, 900, 2000]],
    [[0, 1], [0, 1], [2000, 900, 2000, 2000]],
  ] as [[number, number], [number, number], number[]][]) {
    const arm = await inCell(anchor[0] === 0 ? 'ABCD'[anchor[1]]! : 'F', merged);
    selectCells(arm, anchor, head);
    expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { columns: { width: 900 } } })).status).toBe('applied');
    expect(payload(arm)!.grid).toEqual(grid);
    expect(payload(arm)!.tblPr).toMatchObject({ width: grid.reduce((sum, width) => sum + width, 0) });
  }
}, TIMEOUT);

test('an_exact_width_fixes_the_selected_columns', async () => {
  const arm = await inCell();
  const width = (value: unknown) => execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { columns: { width: value } } }));
  const before = payload(arm)!;
  const applied = width(2835);
  expect(applied.status).toBe('applied');
  expect(applied.editState?.tableContext?.columnWidth).toBe(2835);
  const after = payload(arm)!;
  const total = (after.grid as number[]).reduce((sum, column) => sum + column, 0);
  expect(after.grid?.[0]).toBe(2835);
  expect(after.grid?.slice(1)).toEqual(before.grid!.slice(1));
  expect(after.tblPr).toMatchObject({ tableLayout: 'fixed', width: Math.round(total), widthType: 'dxa' });
  expect(after.rows[0]!.cells[0]!.tcPr).toMatchObject({ width: 2835, widthType: 'dxa' });
  expect(undo(arm).status).toBe('applied');
  expect(payload(arm)).toEqual(before);
  expect(execute(arm, tableCommand(arm, 'redo', {})).status).toBe('applied');
  expect(payload(arm)).toEqual(after);
  for (const refused of [0, -5, 1.5, 31_681, '2000']) {
    expect(width(refused)).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  }
}, TIMEOUT);

test('an_exact_column_width_is_saved_and_reopened', async () => {
  const arm = await inCell('Wide', paragraph('Before') + table([cell('Wide')], 1) + paragraph('After'));
  expect(execute(arm, tableCommand(arm, 'setTableProperties', { op: 'format', patch: { columns: { width: 2835 } } })).status).toBe('applied');
  const bytes = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
  const xml = new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
  expect(xml).toContain('<w:tblLayout w:type="fixed"/>');
  expect(xml).toContain('<w:gridCol w:w="2835"/>');
  expect(xml).toMatch(/<w:tblW (?=[^>]*w:w="2835")(?=[^>]*w:type="dxa")/);
  expect(xml).toMatch(/<w:tcW (?=[^>]*w:w="2835")(?=[^>]*w:type="dxa")/);
  expect(payload(await openCommandEngine([], { bytes }))).toMatchObject({ grid: [2835], tblPr: { tableLayout: 'fixed' } });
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
    { op: 'format', patch: { cells: { textDirection: 'btLr' } } },
    { op: 'patch', patch: { indent: 200, caption: 'Title', description: 'Text' } },
    { op: 'sort', patch: { keys: [{ column: 0, direction: 'descending' }], header: false, rows: 'all' } }],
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

test('Tab adds no row to a table whose content control locks its contents and still moves between its cells', async () => {
  for (const [lock, status] of [['contentLocked', 'refused'], ['sdtContentLocked', 'refused'], ['sdtLocked', 'applied']] as const) {
    const held = `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>` +
      `${table([cell('A') + cell('B'), cell('C') + cell('D')])}</w:sdtContent></w:sdt>`;
    const arm = await inCell('C', paragraph('Before') + held + paragraph('After'));
    const tab = () => execute(arm, tableCommand(arm, 'navigateCell', { direction: 'forward', extend: false, createLastRow: true }));
    const moved = tab();
    expect(moved.selection?.focus.story).toBe(cellStory(arm, 'D'));
    const vector = arm.engine.encodeStateVector();
    const result = tab();
    expect([lock, result.status]).toEqual([lock, status]);
    const story = cellStory(arm, 'A');
    expect(payload(arm, story.slice(0, story.lastIndexOf(':t')))!.rows).toHaveLength(status === 'refused' ? 2 : 3);
    if (status === 'refused') {
      expect(result).toMatchObject({ reason: 'locked-target' });
      expect(arm.engine.encodeStateVector()).toEqual(vector);
    }
  }
}, TIMEOUT);

const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"';
const sdt = (properties: string, content: string) => `<w:sdt><w:sdtPr>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const LOCKED = '<w:lock w:val="contentLocked"/>';
/** A locked area with a table of its own, and an open field in it with another one. */
const LOCKED_AREAS: Record<string, (own: string, field: string) => string> = {
  control: (own, field) => sdt(`<w:id w:val="9"/>${LOCKED}`, own + field),
  group: (own, field) => sdt(`<w:id w:val="9"/>${LOCKED}<w:group/>`, own + field),
  section: (own, field) => sdt(`<w:id w:val="9"/>${LOCKED}<w15:repeatingSection ${W15}/>`, sdt(`<w:id w:val="10"/><w15:repeatingSectionItem ${W15}/>`, own + field)),
};

test('an open field in a locked area can be edited, and what stands beside it cannot', async () => {
  for (const [area, xml] of Object.entries(LOCKED_AREAS)) for (const lock of ['', '<w:lock w:val="sdtLocked"/>']) {
    const own = paragraph('Beside') + table([cell('A') + cell('B')]) + paragraph('Behind');
    const field = sdt(`<w:id w:val="11"/>${lock}`, paragraph('Open') + table([cell('C') + cell('D')]) + paragraph('End'));
    const bodyXml = paragraph('Before') + xml(own, field) + paragraph('After');
    for (const [text, open] of [['B', false], ['D', true]] as const) {
      const status = open ? 'applied' : 'refused';
      for (const [kind, values] of [['insertTableRow', { side: 'below' }], ['setTableProperties', { op: 'patch', patch: { justification: 'center' } }],
        ['navigateCell', { direction: 'forward', extend: false, createLastRow: true }]] as const) {
        const arm = await inCell(text, bodyXml);
        const result = execute(arm, tableCommand(arm, kind, values));
        expect([area, lock, text, kind, result.status, 'reason' in result ? result.reason : undefined])
          .toEqual([area, lock, text, kind, status, open ? undefined : 'locked-target']);
      }
    }
    const arm = await openCommandEngine([], { bodyXml });
    const at = (text: string) => {
      const story = arm.engine.geometryReader.storyIds().find((id) => arm.engine.paragraphs(id).some((entry) => entry.text === text))!;
      return { story, paraId: arm.engine.paragraphs(story).find((entry) => entry.text === text)!.paraId };
    };
    for (const [text, open] of [['Beside', false], ['B', false], ['Open', true], ['D', true]] as const) {
      expect([area, lock, text, arm.engine.contentLocked(at(text).story)]).toEqual([area, lock, text, !open]);
    }
    closeCommandEngines();
  }
}, TIMEOUT * 3);

/** What the saved file says after a command, by its payloads in `EVERY_TABLE_COMMAND`. */
const WRITTEN: Partial<Record<TableCommandIntent['kind'], string[]>> = {
  mergeTableCells: ['<w:gridSpan w:val="2"'], setTableCellShading: ['w:fill="FF0000"'], setTableBorders: ['w:color="FF0000"'],
  setTableProperties: ['<w:jc w:val="center"', 'w:val="567"', '<w:noWrap/>', '<w:tcMar><w:top w:w="100"', '<w:vAlign w:val="center"', '<w:textDirection w:val="btLr"'],
  setTableHeaderRows: ['<w:tblHeader'],
};

test('a table changed in an open field of a locked area is saved and opens again the same', async () => {
  const cells = (arm: Arm, story: string) => payload(arm, story)?.rows.map((row) => row.cells.length);
  for (const [area, xml] of Object.entries(LOCKED_AREAS)) {
    const field = sdt('<w:id w:val="11"/>', paragraph('Open') + table([cell('A') + cell('B'), cell('C') + cell('D')]) + paragraph('End'));
    const bodyXml = paragraph('Before') + xml(paragraph('Beside'), field) + paragraph('After');
    for (const [kind, payloads] of Object.entries(EVERY_TABLE_COMMAND)) for (const [index, values] of payloads.entries()) {
      const arm = await inCell('A', bodyXml);
      const held = cellStory(arm, 'A').replace(/:t\d+:r\d+c\d+$/, '');
      if (kind === 'mergeTableCells') execute(arm, tableCommand(arm, 'selectTableCells', { target: 'row' }));
      expect([area, kind, execute(arm, tableCommand(arm, kind, values)).status]).toEqual([area, kind, 'applied']);
      const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
      const reopened = await openCommandEngine([], { bytes: saved });
      expect([area, kind, cells(reopened, held)]).toEqual([area, kind, cells(arm, held)]);
      const written = WRITTEN[kind as TableCommandIntent['kind']]?.[index];
      if (written) expect(new TextDecoder().decode(unzipContainer(saved)['word/document.xml'])).toContain(written);
      expect(reopened.engine.contentLocked(held)).toBe(false);
      expect(reopened.engine.contentLocked(held.slice(0, held.lastIndexOf(':')))).toBe(true);
      closeCommandEngines();
    }
  }
}, TIMEOUT * 6);

test('Tab adds no row in a locked control that was moved into another one and the next command works', async () => {
  const control = (id: number, lock: string, content: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${lock}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const arm = await openCommandEngine([], { bodyXml: paragraph('Before') +
    control(9, '<w:lock w:val="contentLocked"/>', table([cell('A') + cell('B')])) + control(10, '', paragraph('Holder')) + paragraph('After') });
  const held = arm.engine.storySegments('body').find((segment) => segment.kind === 'embed' && segment.payload.story === 'body:sdt0');
  if (held?.kind !== 'embed') throw new Error('Control missing');
  // Its story keeps the name of the first place.
  arm.engine.applyRawOps('body:sdt1', [{ op: 'insertEmbed', index: 0, kind: 'blockSdt', payload: held.payload }]);
  arm.engine.applyRawOps('body', [{ op: 'delete', index: 'Before'.length + 1, len: 1 }]);
  await inCellOn(arm, 'B');
  const vector = arm.engine.encodeStateVector();
  const tab = (direction: 'forward' | 'backward') => execute(arm, tableCommand(arm, 'navigateCell', { direction, extend: false, createLastRow: true }));
  expect(tab('forward')).toMatchObject({ status: 'refused', reason: 'locked-target' });
  expect(tab('backward').selection?.focus.story).toBe(cellStory(arm, 'A'));
  execute(arm, tableCommand(arm, 'selectTableCells', { target: 'row' }));
  const selected = arm.engine.cellSelection();
  expect(selected).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  for (const [kind, side] of [['insertTableRow', 'below'], ['insertTableColumn', 'right']] as const) {
    expect(execute(arm, tableCommand(arm, kind, { side }))).toMatchObject({ status: 'refused', reason: 'locked-target' });
    expect(arm.engine.cellSelection()).toEqual(selected);
  }
  expect(arm.engine.encodeStateVector()).toEqual(vector);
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
