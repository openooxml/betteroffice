import { afterEach, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm } from '../wasm/opc';
import { createYrsSession } from './index';
import { projectDocxEditState } from './residentCommandEditState';
import {
  closeCommandEngines, command, execute, openCommandEngine, selection, TIMEOUT,
  type CommandArm,
} from './residentCommandTestSupport';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import { readResidentCellSelectionRects, readResidentFrameGeometry } from './residentObjectGeometry';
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

function payload(arm: CommandArm, story = 'body'): TablePayload {
  const result = arm.engine.tablePayload(story, 0) as unknown as TablePayload | null;
  if (!result) throw new Error('Table missing');
  return result;
}

function anchors(arm: CommandArm, story = 'body') {
  return tableAnchors(payload(arm, story)).anchors.map((anchor) => {
    if (!anchor.story) throw new Error('Cell story missing');
    return { ...anchor, story: anchor.story };
  });
}

function cellTexts(arm: CommandArm, story = 'body'): string[] {
  return anchors(arm, story).map(({ story: cellStory }) => arm.engine.paragraphs(cellStory).map((entry) => entry.text).join('\n'));
}

function caretStory(arm: Arm, index: number, offset: number, tableStory = 'body'): string {
  const story = anchors(arm, tableStory)[index]!.story;
  const paraId = arm.engine.paragraphs(story)[0]!.paraId;
  expect(execute(arm, command(arm, 'select', { selection: selection(paraId, offset, offset, story) })).status).toBe('noop');
  return story;
}

function caretInText(arm: Arm, text: string, offset: number): string {
  const index = anchors(arm).findIndex(({ story }) => arm.engine.paragraphs(story)[0]?.text === text);
  if (index < 0) throw new Error(`Cell ${text} missing`);
  return caretStory(arm, index, offset);
}

function selectRect(arm: CommandArm, anchor: [number, number], head: [number, number], story = 'body'): void {
  const at = ([row, column]: [number, number]) => ({ story, tableIndex: 0, row, column });
  arm.engine.setCellSelection({ anchor: at(anchor), head: at(head) });
}

function markedDeleted(arm: CommandArm, index: number): string {
  const story = anchors(arm)[index]!.story;
  return arm.engine.storySegments(story)
    .flatMap((segment) => segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []).join('');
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
  // VM reaches into the third row, so the selection takes in GG beside it.
  expect(cellTexts(arm)).toEqual(['', 'CC', '', '', 'FF', '', 'HH']);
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

test('a suggestion strikes selected cells around a control that another person has struck already', async () => {
  const struck = '<w:del w:id="5" w:author="Bob" w:date="2026-01-01T00:00:00Z"><w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent><w:r><w:delText>gone</w:delText></w:r></w:sdtContent></w:sdt></w:del>';
  const ada = { name: 'Ada', date: '2026-01-02T00:00:00Z' }, own = `<w:ins w:id="6" w:author="Ada" w:date="2026-01-01T00:00:00Z">${struck}</w:ins>`;
  for (const [suggesting, held, goes] of [[ada, struck, true], [undefined, struck, false], [ada, own, false]] as const) {
    const arm = await openCommandEngine([], { bodyXml: bodyOf([[textCell('Plain'), cell(`<w:p><w:r><w:t>Left</w:t></w:r>${held}</w:p>`)]], 2) });
    caretInText(arm, 'Plain', 1);
    selectRect(arm, [0, 0], [0, 1]);
    const marks = () => anchors(arm).flatMap(({ story }) => arm.engine.storySegments(story)).filter(({ kind }) => kind !== 'pilcrow')
      .map((segment) => [segment.kind === 'text' ? segment.text : segment.kind, (segment.attributes.del as { author?: string } | undefined)?.author ?? null]);
    expect(marks()).toEqual([['Plain', null], ['Left', null], ['embed', 'Bob']]);
    const result = execute(arm, command(arm, 'deleteBackward', suggesting ? { suggesting } : {}));
    expect([result.status, result.reason]).toEqual(goes ? ['applied', undefined] : ['refused', 'locked-target']);
    expect(marks()).toEqual(goes ? [['Plain', 'Ada'], ['Left', 'Ada'], ['embed', 'Bob']] : [['Plain', null], ['Left', null], ['embed', 'Bob']]);
    closeCommandEngines();
  }
}, TIMEOUT);

test('a_cell_holding_a_control_locked_against_deletion_keeps_every_selected_cell', async () => {
  const lockedText = (lock: string) => `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent><w:r><w:t>Locked</w:t></w:r></w:sdtContent></w:sdt>`;
  const places: Record<string, (control: string) => string> = {
    line: (control) => `<w:p><w:r><w:t>Left</w:t></w:r>${control}<w:r><w:t>Right</w:t></w:r></w:p>`,
    'nested table': (control) => paragraph('Host') + tableOf([[cell(`<w:p>${control}</w:p>`)]], 1) + paragraph(''),
    'block without a line behind it': (control) => `${paragraph('Keep')}<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:p>${control}</w:p></w:sdtContent></w:sdt>`,
    'unlocked block': (control) => `${paragraph('Keep')}<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:p>${control}</w:p></w:sdtContent></w:sdt>${paragraph('')}`,
  };
  for (const lock of ['sdtLocked', 'sdtContentLocked', 'contentLocked']) for (const [place, holding] of Object.entries(places)) {
    for (const kind of ['deleteBackward', 'deleteForward'] as const) {
      const arm = await openCommandEngine([], { bodyXml: bodyOf([[textCell('Plain'), cell(holding(lockedText(lock)))], [textCell('CA'), textCell('CB')]], 2) });
      caretInText(arm, 'Plain', 1);
      selectRect(arm, [0, 0], [0, 1]);
      const before = JSON.stringify([arm.engine.proposalEngine.version(), arm.engine.cellSelection()]);
      const result = execute(arm, command(arm, kind, {}));
      if (lock === 'contentLocked') {
        expect([place, lock, result.status, cellTexts(arm)[0]]).toEqual([place, lock, 'applied', '']);
      } else {
        expect([place, lock, result.status, result.reason]).toEqual([place, lock, 'refused', 'locked-target']);
        expect(JSON.stringify([arm.engine.proposalEngine.version(), arm.engine.cellSelection()])).toBe(before);
        expect(cellTexts(arm)[0]).toBe('Plain');
        expect(arm.engine.canUndo()).toBe(false);
      }
      closeCommandEngines();
    }
  }
}, TIMEOUT * 2);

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

test('deleting_a_table_inside_a_content_locked_block_control_is_refused', async () => {
  for (const lock of ['sdtContentLocked', 'contentLocked']) {
    const { arm, stories } = await inControlledTable(lock);
    expect(execute(arm, command(arm, 'deleteBackward', {}))).toMatchObject({ status: 'refused', reason: 'locked-target' });
    expect(stories.map((story) => arm.engine.paragraphs(story).map((entry) => entry.text).join('')))
      .toEqual(['A', 'B', 'C', 'D']);
    expect(arm.engine.canUndo()).toBe(false);
    expect(arm.version).toBe(0);
    expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });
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

async function partTablesBytes(partTable = bodyOf([[textCell('ABC'), textCell('DEF')]], 2)): Promise<Uint8Array> {
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'
  ))));
  const parts = new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
      '<Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
      '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
      '</Types>'
    )],
    ['_rels/.rels', toBytes(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>'
    )],
    ['word/_rels/document.xml.rels', toBytes(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header.xml"/>' +
      '<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer.xml"/>' +
      '<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>' +
      '</Relationships>'
    )],
    ['word/document.xml', toBytes(
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
      '<w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
      '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>' +
      '</w:body></w:document>'
    )],
    ['word/header.xml', toBytes(`<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${partTable}</w:hdr>`)],
    ['word/footer.xml', toBytes(`<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${partTable}</w:ftr>`)],
    ['word/footnotes.xml', toBytes(`<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1">${partTable}</w:footnote></w:footnotes>`)],
  ]);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

test('delete_in_header_footer_and_footnote_tables_deletes_one_character_in_the_caret_cell', async () => {
  const arm = await openCommandEngine([], { bytes: await partTablesBytes() });
  for (const story of ['hf:rIdHeader', 'hf:rIdFooter', 'fn:1'] as const) {
    const caret = caretStory(arm, 0, 1, story);
    selectRect(arm, [0, 0], [0, 1], story);
    const forward = execute(arm, command(arm, 'deleteForward', {}));
    expect(forward.status).toBe('applied');
    expect(cellTexts(arm, story)).toEqual(['AC', 'DEF']);
    expect(forward.selection?.focus).toMatchObject({ story: caret, offset: 1 });

    selectRect(arm, [0, 0], [0, 1], story);
    const backward = execute(arm, command(arm, 'deleteBackward', {}));
    expect(backward.status).toBe('applied');
    expect(cellTexts(arm, story)).toEqual(['C', 'DEF']);
    expect(backward.selection?.focus).toMatchObject({ story: caret, offset: 0 });
  }
}, TIMEOUT);

test('the edges of a header, a footer or a note that ends with a table, or holds only one, are in its cells', async () => {
  const table = tableOf([[textCell('One'), textCell('Two')]], 2);
  const marks = '<w:sdt><w:sdtPr><w:id w:val="10"/></w:sdtPr><w:sdtContent><w:bookmarkStart w:id="1" w:name="mark"/><w:bookmarkEnd w:id="1"/></w:sdtContent></w:sdt>';
  for (const [content, first, last] of [[table, 'One', 'Two'], [table + marks, 'One', 'Two'], [marks + table, 'One', 'Two'], [paragraph('Top') + table, 'Top', 'Two'], [table + paragraph('Foot'), 'Foot', 'Foot']] as const) {
    const arm = await openCommandEngine([], { bytes: await partTablesBytes(content) });
    for (const story of ['hf:rIdHeader', 'hf:rIdFooter', 'fn:1'] as const) for (const direction of ['backward', 'forward'] as const) {
      caretStory(arm, 0, 1, story);
      execute(arm, command(arm, 'navigate', { unit: 'document-boundary', direction, extend: false }));
      const { anchor, focus } = arm.state.selection!;
      const text = arm.engine.paragraphs(focus.story).find(({ paraId }) => paraId === focus.paraId)!.text;
      expect([content, story, direction, text]).toEqual([content, story, direction, direction === 'backward' ? first : last]);
      expect(anchor).toMatchObject({ story: focus.story, paraId: focus.paraId, offset: focus.offset });
      expect(focus.offset === 0).toBe(direction === 'backward');
    }
    closeCommandEngines();
  }
}, TIMEOUT);

test('the end of a header whose last cell has lost its text is in the cell in front of it', async () => {
  const bytes = await partTablesBytes(tableOf([[textCell('One'), textCell('Two')]], 2)), story = 'hf:rIdHeader';
  const a = await createYrsSession({ clientId: 9301 }), b = await createYrsSession({ clientId: 9302 });
  const sync = () => { a.applyUpdate(b.encodeStateAsUpdate(a.encodeStateVector())); b.applyUpdate(a.encodeStateAsUpdate(b.encodeStateVector())); };
  try {
    a.openDocx(bytes, true);
    a.beginUndoCapture();
    b.openDocx(bytes, false);
    b.loadState(a.encodeState());
    b.beginUndoCapture();
    a.splitCell({ story, tableIndex: 0, row: 0, column: 1 }, 1, 2);
    sync();
    b.insertRow({ story, tableIndex: 0, row: 0, column: 0 }, 'above');
    sync();
    expect(a.undo()).toBe(true);
    sync();
    const arm = await openCommandEngine([], { bytes, checkpoint: b.encodeState(), clientId: 9305 });
    const { engine } = arm, cells = anchors(arm, story);
    expect(engine.geometryReader.storyIds()).not.toContain(cells.at(-1)!.story);
    caretStory(arm, cells.findIndex((cell) => engine.paragraphs(cell.story)[0]?.text === 'One'), 1, story);
    execute(arm, command(arm, 'navigate', { unit: 'document-boundary', direction: 'forward', extend: false }));
    expect(execute(arm, command(arm, 'insertText', { text: 'x' })).status).toBe('applied');
    expect(engine.geometryReader.storyIds().flatMap((id) => engine.paragraphs(id)).map(({ text }) => text)).toContain('Twox');
  } finally { a.destroy(); b.destroy(); }
}, TIMEOUT);

async function partTablesFrame(partTable?: string) {
  const arm = await openCommandEngine([], { bytes: await partTablesBytes(partTable) });
  arm.engine.layoutDocumentWithRegionsRetained(JSON.stringify({
    bodyStory: 'body', notes: { contents: [{ id: 1, noteKind: 'footnote', height: 0 }] },
    regions: { sections: [{ sectionId: 'main', headerFooterRefs: { headerDefault: 'rIdHeader', footerDefault: 'rIdFooter' } }] },
    measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
  }));
  const extras = JSON.stringify({ headersFooters: JSON.parse(arm.resident.retainedHeadersFootersJson()!) });
  const frame = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame(extras, 0)));
  const { objects } = await readResidentFrameGeometry(arm.resident, frame, null, 1);
  return { arm, frame, objects };
}

test('selected_cells_in_header_footer_and_footnote_tables_report_the_box_of_every_cell', async () => {
  const { arm, frame, objects } = await partTablesFrame();
  for (const story of ['hf:rIdHeader', 'hf:rIdFooter', 'fn:1'] as const) {
    selectRect(arm, [0, 0], [0, 1], story);
    const boxes = anchors(arm, story).flatMap(({ story: cellStory }) => objects
      .filter((object) => object.kind === 'cell' && object.story === cellStory)
      .flatMap(({ rects }) => rects.map(({ pageIndex, x, y, width, height }) => ({ pageIndex, x, y, width, height }))));
    expect(boxes).toHaveLength(2);
    expect(readResidentCellSelectionRects(arm.resident, frame, arm.engine.cellSelection())).toEqual(boxes);
  }
}, TIMEOUT);

test('selected_cells_in_header_footer_and_footnote_tables_report_no_box_where_a_row_skips_a_column', async () => {
  const row = (...texts: string[]) => texts.map((text) => textCell(text));
  const late = (...texts: string[]) => ['<w:trPr><w:gridBefore w:val="1"/></w:trPr>', ...row(...texts)];
  for (const rows of [[row('A1', 'B1', 'C1'), late('B2', 'C2'), row('A3', 'B3', 'C3')], [late('B1', 'C1'), late('B2', 'C2')]]) {
    const { arm, frame } = await partTablesFrame(bodyOf(rows, 3));
    for (const story of ['hf:rIdHeader', 'hf:rIdFooter', 'fn:1'] as const) for (const [anchor, head] of [
      [[0, 0], [2, 2]], [[0, 0], [1, 1]], [[1, 1], [1, 2]], [[0, 1], [1, 2]],
    ] as Array<[[number, number], [number, number]]>) {
      if (rows.length === 2 && anchor[1] === 0) continue;
      selectRect(arm, anchor, head, story);
      expect(readResidentCellSelectionRects(arm.resident, frame, arm.engine.cellSelection())).toEqual([]);
    }
  }
}, TIMEOUT);

test('single_cell_delete_asks_the_engine_for_the_cell_selection_once', async () => {
  const host = cell(paragraph('Host') + tableOf([[textCell('Inner'), textCell('Peer')]], 2) + paragraph(''));
  const bodyXml = bodyOf([
    [textCell('Plain'), textCell('Merged', '<w:gridSpan w:val="2"/>'), textCell('R0C3')],
    [host, textCell('B2'), textCell('B3'), textCell('B4')],
    ['<w:trPr><w:gridBefore w:val="1"/></w:trPr>', textCell('Lead', '<w:gridSpan w:val="2"/>'), textCell('Shift')],
  ], 4);
  const arm = await openCommandEngine([], { bodyXml });
  const hostStory = anchors(arm)[3]!.story;
  const cases = [
    { tableStory: 'body', index: 0, columnIndex: 0 },
    { tableStory: 'body', index: 1, columnIndex: 1 },
    { tableStory: hostStory, index: 0, columnIndex: 0 },
    { tableStory: 'body', index: 8, columnIndex: 3 },
  ] as const;

  for (const { tableStory, index, columnIndex } of cases) {
    const story = anchors(arm, tableStory)[index]!.story;
    const length = arm.engine.paragraphs(story)[0]!.text.length;
    const runDelete = (kind: 'deleteBackward' | 'deleteForward', countCall: boolean) => {
      const read = arm.native.cell_selection;
      let calls = 0;
      arm.native.cell_selection = () => {
        calls += 1;
        return read.call(arm.native);
      };
      let result: ReturnType<typeof execute>;
      try {
        result = execute(arm, command(arm, kind, {}));
      } finally {
        arm.native.cell_selection = read;
      }
      expect(result.status).toBe('applied');
      if (countCall) expect(calls).toBe(1);
      arm.engine.setCellSelection(arm.engine.cellSelection()!);
      const expected = projectDocxEditState(arm.engine, arm.state).tableContext;
      expect(expected).toMatchObject({ story: tableStory, columnIndex });
      expect(result.editState?.tableContext).toEqual(expected);
    };

    caretStory(arm, index, length - 1, tableStory);
    runDelete('deleteBackward', false);
    runDelete('deleteBackward', true);
    runDelete('deleteBackward', true);
    runDelete('deleteForward', true);
  }
}, TIMEOUT);

test('cell_selection_follows_a_collaborators_row_between_two_deletes', async () => {
  const a = await openCommandEngine([], { bodyXml: body3 });
  const b = await openCommandEngine([], { bodyXml: body3, clientId: 8102, checkpoint: a.engine.encodeState() });
  const story = caretStory(a, 3, 2);
  expect(execute(a, command(a, 'deleteBackward', {})).status).toBe('applied');
  expect(a.engine.paragraphs(story)[0]!.text).toBe('B');
  expect(a.engine.cellSelection()).toMatchObject({ anchor: { row: 1, column: 0 }, head: { row: 1, column: 0 } });

  caretStory(b, 3, 0);
  expect(execute(b, command(b, 'insertTableRow', { side: 'above' })).status).toBe('applied');
  a.engine.applyUpdate(b.engine.encodeStateAsUpdate(a.engine.encodeStateVector()));

  expect(a.engine.cellSelection()).toMatchObject({ anchor: { row: 2, column: 0 }, head: { row: 2, column: 0 } });
  const second = execute(a, command(a, 'deleteBackward', {}));
  expect(second.status).toBe('applied');
  expect(a.engine.paragraphs(story)[0]!.text).toBe('');
  expect(second.editState?.tableContext).toMatchObject({ rowIndex: 2, columnIndex: 0 });

  expect(execute(a, command(a, 'insertTableRow', { side: 'above' })).status).toBe('applied');
  expect(a.engine.cellSelection()).toMatchObject({ anchor: { row: 3, column: 0 }, head: { row: 3, column: 0 } });
  expect(a.engine.undo()).toBe(true);
  expect(a.engine.cellSelection()).toMatchObject({ anchor: { row: 2, column: 0 }, head: { row: 2, column: 0 } });
}, TIMEOUT);

test('delete_after_a_click_in_a_table_with_a_late_row_removes_one_character', async () => {
  const bodyXml = bodyOf([
    [textCell('A1'), textCell('B1'), textCell('C1')],
    ['<w:trPr><w:gridBefore w:val="1"/></w:trPr>', textCell('D1'), textCell('E1')],
  ], 3);
  const nested = tableOf([
    [textCell('N1'), textCell('N2'), textCell('N3')],
    ['<w:trPr><w:gridBefore w:val="1"/></w:trPr>', textCell('N4'), textCell('N5')],
  ], 3);
  const nestedBodyXml = bodyOf([[cell(nested + paragraph('Tail')), textCell('Peer')]], 2);
  for (const kind of ['deleteBackward', 'deleteForward'] as const) {
    const arm = await openCommandEngine([], { bodyXml });
    selectRect(arm, [0, 0], [1, 2]);
    caretStory(arm, 3, kind === 'deleteBackward' ? 2 : 0);
    expect(arm.engine.cellSelection()).toMatchObject({ anchor: { row: 1, column: 1 }, head: { row: 1, column: 1 } });
    const result = execute(arm, command(arm, kind, {}));
    expect(result.status).toBe('applied');
    expect(cellTexts(arm)).toEqual(['A1', 'B1', 'C1', kind === 'deleteBackward' ? 'D' : '1', 'E1']);

    const nestedArm = await openCommandEngine([], { bodyXml: nestedBodyXml });
    const hostStory = anchors(nestedArm)[0]!.story;
    caretStory(nestedArm, 0, 1);
    selectRect(nestedArm, [0, 0], [0, 1]);
    caretStory(nestedArm, 3, kind === 'deleteBackward' ? 2 : 0, hostStory);
    expect(nestedArm.engine.cellSelection()).toMatchObject({
      anchor: { story: hostStory, row: 1, column: 1 },
      head: { story: hostStory, row: 1, column: 1 },
    });
    const nestedResult = execute(nestedArm, command(nestedArm, kind, {}));
    expect(nestedResult.status).toBe('applied');
    expect(cellTexts(nestedArm, hostStory)).toEqual(['N1', 'N2', 'N3', kind === 'deleteBackward' ? 'N' : '4', 'N5']);
    expect(cellTexts(nestedArm)).toEqual(['Tail', 'Peer']);
  }
}, TIMEOUT);

test('word_and_line_deletes_ignore_the_cell_selection', async () => {
  const arm = await openCommandEngine([], { bodyXml: bodyOf([[textCell('A1'), textCell('B1')]], 2) });
  caretStory(arm, 0, 2);
  for (const inputTime of [100, 200, 300]) {
    expect(execute(arm, command(arm, 'navigate', { unit: 'word', direction: 'forward', extend: true }, { inputTime })).status).toBe('noop');
    const deleted = execute(arm, command(arm, 'deleteForward', {}, { inputTime }));
    expect(deleted.status).toBe('noop');
    expect(cellTexts(arm)).toEqual(['A1', 'B1']);
    expect(deleted.editState?.tableContext?.hasMultiCellSelection).toBe(false);
  }
  caretStory(arm, 1, 0);
  for (const inputTime of [100, 200, 300]) {
    expect(execute(arm, command(arm, 'navigate', { unit: 'word', direction: 'backward', extend: true }, { inputTime })).status).toBe('noop');
    const deleted = execute(arm, command(arm, 'deleteBackward', {}, { inputTime }));
    expect(deleted.status).toBe('noop');
    expect(cellTexts(arm)).toEqual(['A1', 'B1']);
    expect(deleted.editState?.tableContext?.hasMultiCellSelection).toBe(false);
  }
  caretStory(arm, 0, 2);
  expect(execute(arm, command(arm, 'navigate', { unit: 'character', direction: 'forward', extend: true }, { inputTime: 100 })).status).toBe('noop');
  expect(execute(arm, command(arm, 'deleteForward', {}, { inputTime: 200 })).status).toBe('applied');
  expect(cellTexts(arm)).toEqual(['', '']);

  const row = bodyOf([[textCell('A1'), textCell('B1'), textCell('C1')]], 3);
  for (const unit of ['word', 'line'] as const) {
    for (const [direction, kind] of [['backward', 'deleteBackward'], ['forward', 'deleteForward']] as const) {
      const fresh = await openCommandEngine([], { bodyXml: row });
      caretStory(fresh, 0, 1);
      selectRect(fresh, [0, 0], [0, 1]);
      expect(execute(fresh, command(fresh, 'navigate', { unit, direction, extend: true }, { inputTime: 100 })).status).toBe('noop');
      expect(execute(fresh, command(fresh, kind, {}, { inputTime: 100 })).status).toBe('applied');
      expect(cellTexts(fresh)).toEqual([direction === 'backward' ? '1' : 'A', 'B1', 'C1']);
    }
  }
}, TIMEOUT);
