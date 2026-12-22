import { afterEach, expect, test } from 'bun:test';
import {
  closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT,
  type CommandArm,
} from './residentCommandTestSupport';
import { tableAnchors, type TablePayload } from './storyPlainText';

type Arm = Awaited<ReturnType<typeof openCommandEngine>>;

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (inner: string, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr>${inner}</w:tc>`;
const textCell = (text: string, properties = '') => cell(paragraph(text), properties);
const tableOf = (rows: string[][], columns: number) => `<w:tbl><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.map((row) => `<w:tr>${row.join('')}</w:tr>`).join('')}</w:tbl>`;
const bodyOf = (rows: string[][], columns: number) => paragraph('Before') + tableOf(rows, columns) + paragraph('After');

const TEXTS = [['AA', 'AB', 'AC'], ['BA', 'BB', 'BC'], ['CA', 'CB', 'CC']];
const body3 = bodyOf(TEXTS.map((row) => row.map((text) => textCell(text))), 3);
const flat = TEXTS.flat();

function payload(arm: CommandArm): TablePayload {
  const result = arm.engine.tablePayload('body', 0) as unknown as TablePayload | null;
  if (!result) throw new Error('Table missing');
  return result;
}

function anchors(arm: CommandArm) {
  return tableAnchors(payload(arm)).anchors.map((anchor) => {
    if (!anchor.story) throw new Error('Cell story missing');
    return { ...anchor, story: anchor.story };
  });
}

function cellTexts(arm: CommandArm): string[] {
  return anchors(arm).map(({ story }) => arm.engine.paragraphs(story).map((entry) => entry.text).join('\n'));
}

function caretStory(arm: Arm, index: number, offset: number): string {
  const story = anchors(arm)[index]!.story;
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, command(arm, 'select', { selection: selection(paraId, offset, offset, story) })).status).toBe('noop');
  return story;
}

function caretInText(arm: Arm, text: string, offset: number): string {
  const index = anchors(arm).findIndex(({ story }) => arm.engine.paragraphs(story)[0]?.text === text);
  if (index < 0) throw new Error(`Cell ${text} missing`);
  return caretStory(arm, index, offset);
}

function selectRect(arm: CommandArm, anchor: [number, number], head: [number, number]): void {
  const at = ([row, column]: [number, number]) => ({ story: 'body', tableIndex: 0, row, column });
  arm.engine.setCellSelection({ anchor: at(anchor), head: at(head) });
}

function markedDeleted(arm: CommandArm, index: number): string {
  const story = anchors(arm)[index]!.story;
  return arm.engine.storySegments(story)
    .flatMap((segment) => segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []).join('');
}

function segmentsContain(arm: CommandArm, text: string): boolean {
  return arm.engine.geometryReader.storyIds()
    .some((story) => JSON.stringify(arm.engine.storySegments(story)).includes(text));
}

function controlTableBody(lock: string): string {
  const properties = lock ? `<w:lock w:val="${lock}"/>` : '';
  const table = tableOf([[textCell('A'), textCell('B')], [textCell('C'), textCell('D')]], 2);
  return paragraph('Before') +
    `<w:sdt><w:sdtPr><w:id w:val="9"/>${properties}</w:sdtPr><w:sdtContent>${table}</w:sdtContent></w:sdt>` +
    paragraph('After');
}

function controlledCellStories(arm: CommandArm): string[] {
  return arm.engine.geometryReader.storyIds()
    .filter((story) => story.includes(':t') && arm.engine.paragraphs(story).length > 0);
}

async function inControlledTable(lock: string) {
  const arm = await openCommandEngine([], { bodyXml: controlTableBody(lock) });
  const stories = controlledCellStories(arm);
  const story = stories[0]!;
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, command(arm, 'select', { selection: selection(paraId, 1, 1, story) })).status).toBe('noop');
  const tableStory = story.slice(0, story.indexOf(':t'));
  const at = (row: number, column: number) => ({ story: tableStory, tableIndex: 0, row, column });
  arm.engine.setCellSelection({ anchor: at(0, 0), head: at(1, 1) });
  return { arm, stories };
}

afterEach(closeCommandEngines);

test('multi_cell_delete_backward_and_forward_empty_every_covered_cell', async () => {
  for (const kind of ['deleteBackward', 'deleteForward'] as const) {
    const arm = await openCommandEngine([], { bodyXml: body3 });
    const caret = caretStory(arm, 4, 1);
    selectRect(arm, [0, 0], [1, 1]);
    const result = execute(arm, command(arm, kind, {}));
    expect(result.status).toBe('applied');
    expect(cellTexts(arm)).toEqual(['', '', 'AC', '', '', 'BC', 'CA', 'CB', 'CC']);
    expect(arm.engine.paragraphs('body').map((entry) => entry.text)).toEqual(['Before', 'After']);
    expect(payload(arm).rows).toHaveLength(3);
    expect(payload(arm).rows.every((row) => row.cells.length === 3)).toBe(true);
    expect(anchors(arm)).toHaveLength(9);
    for (const { story } of anchors(arm)) expect(arm.engine.paragraphs(story).length).toBeGreaterThan(0);
    expect(result.selection?.focus).toMatchObject({ story: caret, offset: 0 });
    expect(arm.state.selection?.focus.story).toBe(caret);
    expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 1, column: 1 }, head: { row: 1, column: 1 } });
  }
}, TIMEOUT);

test('multi_cell_delete_from_the_other_corner_empties_the_same_rectangle', async () => {
  const arm = await openCommandEngine([], { bodyXml: body3 });
  const caret = caretStory(arm, 4, 1);
  selectRect(arm, [1, 1], [0, 0]);
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['', '', 'AC', '', '', 'BC', 'CA', 'CB', 'CC']);
  expect(arm.state.selection?.focus).toMatchObject({ story: caret, offset: 0 });
}, TIMEOUT);

test('multi_cell_delete_is_one_undo_step_separate_from_typing', async () => {
  const arm = await openCommandEngine([], { bodyXml: body3 });
  caretStory(arm, 0, 1);
  expect(execute(arm, command(arm, 'insertText', { text: 'X' })).status).toBe('applied');
  selectRect(arm, [0, 0], [1, 1]);
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(cellTexts(arm).slice(0, 5)).toEqual(['', '', 'AC', '', '']);
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['AXA', 'AB', 'AC', 'BA', 'BB', 'BC', 'CA', 'CB', 'CC']);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['', '', 'AC', '', '', 'BC', 'CA', 'CB', 'CC']);
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(flat);
}, TIMEOUT);

test('suggested_multi_cell_delete_marks_only_the_covered_cells', async () => {
  const arm = await openCommandEngine([], { bodyXml: body3 });
  const caret = caretStory(arm, 4, 1);
  selectRect(arm, [0, 0], [1, 1]);
  const result = execute(arm, command(arm, 'deleteForward', {
    suggesting: { name: 'Ada', date: '2026-01-01T00:00:00Z' },
  }));
  expect(result.status).toBe('applied');
  expect(cellTexts(arm)).toEqual(flat);
  expect([0, 1, 3, 4].map((index) => markedDeleted(arm, index))).toEqual(['AA', 'AB', 'BA', 'BB']);
  expect([2, 5, 6, 7, 8].map((index) => markedDeleted(arm, index))).toEqual(['', '', '', '', '']);
  expect(result.selection?.focus).toMatchObject({ story: caret, offset: 0 });
}, TIMEOUT);

test('multi_cell_delete_keeps_horizontal_and_vertical_spans', async () => {
  const bodyXml = bodyOf([
    [textCell('HM', '<w:gridSpan w:val="2"/>'), textCell('CC')],
    [textCell('VM', '<w:vMerge w:val="restart"/>'), textCell('EE'), textCell('FF')],
    [cell(paragraph(''), '<w:vMerge/>'), textCell('GG'), textCell('HH')],
  ], 3);
  const arm = await openCommandEngine([], { bodyXml });
  caretInText(arm, 'EE', 1);
  selectRect(arm, [0, 0], [1, 1]);
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['', 'CC', '', '', 'FF', 'GG', 'HH']);
  const after = anchors(arm);
  expect(after.find(({ row, column }) => row === 0 && column === 0)).toMatchObject({ colspan: 2 });
  expect(after.find(({ row, column }) => row === 1 && column === 0)).toMatchObject({ rowspan: 2 });
  expect(payload(arm).rows).toHaveLength(3);
}, TIMEOUT);

test('multi_cell_delete_leaves_one_paragraph_in_a_multi_paragraph_cell', async () => {
  const multi = cell(paragraph('One') + paragraph('Two') + paragraph('Three'));
  const bodyXml = bodyOf([[multi, textCell('BB')], [textCell('CA'), textCell('CB')]], 2);
  const arm = await openCommandEngine([], { bodyXml });
  caretStory(arm, 0, 1);
  selectRect(arm, [0, 0], [0, 1]);
  expect(execute(arm, command(arm, 'deleteForward', {})).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['', '', 'CA', 'CB']);
  expect(arm.engine.paragraphs(anchors(arm)[0]!.story)).toHaveLength(1);
}, TIMEOUT);

test('deleting_a_rectangle_of_empty_cells_is_a_noop_without_an_undo_step', async () => {
  const empty = () => cell(paragraph(''));
  const bodyXml = bodyOf([[empty(), empty()], [empty(), empty()]], 2);
  const arm = await openCommandEngine([], { bodyXml });
  caretStory(arm, 0, 0);
  selectRect(arm, [0, 0], [1, 1]);
  expect(execute(arm, command(arm, 'deleteBackward', {}))).toMatchObject({ status: 'noop' });
  expect(cellTexts(arm)).toEqual(['', '', '', '']);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  expect(arm.engine.canUndo()).toBe(false);
  expect(arm.version).toBe(0);
}, TIMEOUT);

test('multi_cell_delete_keeps_a_locked_control_and_empties_the_plain_cell', async () => {
  const control = `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent><w:r><w:t>Locked</w:t></w:r></w:sdtContent></w:sdt>`;
  const locked = cell(`<w:p><w:r><w:t>Left</w:t></w:r>${control}<w:r><w:t>Right</w:t></w:r></w:p>`);
  const bodyXml = bodyOf([[textCell('Plain'), locked], [textCell('CA'), textCell('CB')]], 2);
  const arm = await openCommandEngine([], { bodyXml });
  caretInText(arm, 'Plain', 1);
  const lockedStory = anchors(arm)[1]!.story;
  selectRect(arm, [0, 0], [0, 1]);
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(arm.engine.paragraphs(anchors(arm)[0]!.story).map((entry) => entry.text)).toEqual(['']);
  expect(arm.engine.paragraphs(lockedStory)).toHaveLength(1);
  const lockedSegments = JSON.stringify(arm.engine.storySegments(lockedStory));
  expect(lockedSegments).toContain('Locked');
  expect(lockedSegments).not.toContain('Left');
  expect(lockedSegments).not.toContain('Right');
  expect(cellTexts(arm).slice(2)).toEqual(['CA', 'CB']);
}, TIMEOUT);

test('a_nested_table_holding_a_locked_control_keeps_the_whole_covered_cell', async () => {
  const locked = `<w:p><w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="sdtContentLocked"/></w:sdtPr><w:sdtContent><w:r><w:t>NestedLocked</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
  const host = cell(paragraph('Host') + tableOf([[cell(locked)]], 1) + paragraph(''));
  const arm = await openCommandEngine([], { bodyXml: bodyOf([[host, textCell('Plain')]], 2) });
  const hostStory = caretInText(arm, 'Host', 1);
  selectRect(arm, [0, 0], [0, 1]);
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(arm.engine.paragraphs(hostStory).map((entry) => entry.text)).toEqual(['Host', '']);
  expect(arm.engine.tablePayload(hostStory, 0)).not.toBeNull();
  expect(segmentsContain(arm, 'NestedLocked')).toBe(true);
  expect(cellTexts(arm)[1]).toBe('');
}, TIMEOUT);

test('an_unlocked_block_control_holding_a_locked_control_keeps_the_whole_covered_cell', async () => {
  const held = `<w:p><w:sdt><w:sdtPr><w:id w:val="10"/><w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent><w:r><w:t>Held</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
  const block = `<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${held}</w:sdtContent></w:sdt>`;
  const host = cell(paragraph('Keep') + block + paragraph(''));
  const arm = await openCommandEngine([], { bodyXml: bodyOf([[host, textCell('Plain')]], 2) });
  const plainStory = caretInText(arm, 'Plain', 1);
  const hostStory = anchors(arm)[0]!.story;
  selectRect(arm, [0, 0], [0, 1]);
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(arm.engine.paragraphs(plainStory).map((entry) => entry.text)).toEqual(['']);
  expect(segmentsContain(arm, 'Held')).toBe(true);
  expect(arm.engine.paragraphs(hostStory).map((entry) => entry.text)).toEqual(['Keep', '']);
  expect(cellTexts(arm)[1]).toBe('');
}, TIMEOUT);

test('a_nested_table_without_a_lock_is_deleted_leaving_one_empty_paragraph', async () => {
  const host = cell(paragraph('Host') + tableOf([[textCell('Inner')]], 1) + paragraph(''));
  const arm = await openCommandEngine([], { bodyXml: bodyOf([[host, textCell('Plain')]], 2) });
  const hostStory = caretInText(arm, 'Host', 1);
  selectRect(arm, [0, 0], [0, 1]);
  const result = execute(arm, command(arm, 'deleteBackward', {}));
  expect(result.status).toBe('applied');
  expect(arm.engine.paragraphs(hostStory).map((entry) => entry.text)).toEqual(['']);
  expect(arm.engine.tablePayload(hostStory, 0)).toBeNull();
  expect(cellTexts(arm)).toEqual(['', '']);
  expect(result.selection?.focus).toMatchObject({ story: hostStory, offset: 0 });
}, TIMEOUT);

test('deleting_a_table_inside_a_content_locked_block_control_is_a_noop', async () => {
  for (const lock of ['sdtContentLocked', 'contentLocked']) {
    const { arm, stories } = await inControlledTable(lock);
    expect(execute(arm, command(arm, 'deleteBackward', {}))).toMatchObject({ status: 'noop' });
    expect(stories.map((story) => arm.engine.paragraphs(story).map((entry) => entry.text).join('')))
      .toEqual(['A', 'B', 'C', 'D']);
    expect(arm.engine.canUndo()).toBe(false);
    expect(arm.version).toBe(0);
    expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
  }
}, TIMEOUT);

test('deleting_a_table_inside_an_unlocked_block_control_empties_its_cells', async () => {
  const { arm, stories } = await inControlledTable('');
  expect(execute(arm, command(arm, 'deleteBackward', {})).status).toBe('applied');
  expect(stories.map((story) => arm.engine.paragraphs(story).map((entry) => entry.text).join('')))
    .toEqual(['', '', '', '']);
}, TIMEOUT);

test('multi_cell_delete_converges_with_peers_inside_and_outside_the_rectangle', async () => {
  const a = await openCommandEngine([], { bodyXml: body3 });
  const checkpoint = a.engine.encodeState();
  const b = await openCommandEngine([], { bodyXml: body3, clientId: 8102, checkpoint });
  const c = await openCommandEngine([], { bodyXml: body3, clientId: 8103, checkpoint });
  caretStory(b, 2, 2);
  expect(execute(b, command(b, 'insertText', { text: 'Y' })).status).toBe('applied');
  caretStory(c, 4, 2);
  expect(execute(c, command(c, 'insertText', { text: 'X' })).status).toBe('applied');
  caretStory(a, 0, 1);
  selectRect(a, [0, 0], [1, 1]);
  expect(execute(a, command(a, 'deleteBackward', {})).status).toBe('applied');
  const arms = [a, b, c];
  const updates = arms.map((from) => arms.map((to) => from === to ? null : from.engine.encodeStateAsUpdate(to.engine.encodeStateVector())));
  arms.forEach((to, target) => updates.forEach((row) => {
    const update = row[target];
    if (update) to.engine.applyUpdate(update);
  }));
  const expected = ['', '', 'ACY', '', 'X', 'BC', 'CA', 'CB', 'CC'];
  for (const arm of arms) expect(cellTexts(arm)).toEqual(expected);
}, TIMEOUT);

test('readonly_refuses_multi_cell_delete_and_insert_text_keeps_its_present_result', async () => {
  const readonly = await openCommandEngine([], { bodyXml: body3 });
  caretStory(readonly, 0, 1);
  selectRect(readonly, [0, 0], [1, 1]);
  readonly.state.readOnly = true;
  expect(execute(readonly, command(readonly, 'deleteBackward', {}))).toMatchObject({ status: 'refused', reason: 'read-only' });
  expect(cellTexts(readonly)).toEqual(flat);
  expect(readonly.engine.canUndo()).toBe(false);

  const arm = await openCommandEngine([], { bodyXml: body3 });
  caretStory(arm, 0, 1);
  selectRect(arm, [0, 0], [1, 1]);
  expect(execute(arm, command(arm, 'insertText', { text: 'X' })).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['AXA', 'AB', 'AC', 'BA', 'BB', 'BC', 'CA', 'CB', 'CC']);
  expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 0 } });
}, TIMEOUT);
