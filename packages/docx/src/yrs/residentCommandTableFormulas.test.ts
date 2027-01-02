import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { projectDocxEditState } from './residentCommandEditState';
import { TIMEOUT, closeCommandEngines, command, execute, openCommandEngine, selection, type OpenedCommandArm } from './residentCommandTestSupport';
import type { DocxCommandPayloads } from './residentCommandProtocol';
import type { TablePayload } from './storyPlainText';

afterEach(closeCommandEngines);

const POLISH = { 'divide-by-zero': 'Dzielenie przez zero', 'not-a-number': 'To nie jest liczba' };
const run = (text: string, properties = '') => `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (content: string, properties = '') => `<w:tc><w:tcPr>${properties}</w:tcPr><w:p>${content}</w:p></w:tc>`;
const table = (rows: string[][]) => `<w:p>${run('Before')}</w:p><w:tbl><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(rows[0]!.length)}</w:tblGrid>` +
  `${rows.map((row) => `<w:tr>${row.join('')}</w:tr>`).join('')}</w:tbl><w:p>${run('After')}</w:p>`;
/** A formula as Word saves it, with field data and proofing off. */
const field = (code: string, result: string, lock = '') =>
  `<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:fldChar w:fldCharType="begin"${lock}><w:fldData xml:space="preserve">CNDJ6nn5us4RjIIAqgBLqQsC</w:fldData></w:fldChar></w:r>` +
  `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
  `${run(result, '<w:b/><w:noProof/>')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const amounts = table([[cell(run('a')), cell(run('10,50'))], [cell(run('b')), cell(run('1 200'))], [cell(run('Total')), cell(run('x', '<w:b/>'))]]);

const open = (bodyXml: string) => openCommandEngine([], { bodyXml });
const story = (arm: OpenedCommandArm, row: number, column: number) =>
  (arm.engine.tablePayload('body', 0) as unknown as TablePayload).rows[row]!.cells[column]!.story;
const at = (arm: OpenedCommandArm, row: number, column: number, anchor = 0, focus = anchor) =>
  selection(arm.engine.paragraphs(story(arm, row, column))[0]!.paraId, anchor, focus, story(arm, row, column));
/** What a cell shows, with the results of its fields. */
const shown = (arm: OpenedCommandArm, row: number, column: number) => arm.engine.geometryReader.storySegments(story(arm, row, column))
  .map((part) => part.kind === 'text' ? part.text : part.kind === 'embed' ? part.payload.displayText : '').join('');
const type = (arm: OpenedCommandArm, row: number, column: number, text: string) =>
  expect(execute(arm, command(arm, 'insertText', { text, selection: at(arm, row, column) })).status).toBe('applied');

type Formulas = Extract<DocxCommandPayloads['setTableProperties'], { op: 'formula' | 'updateFormulas' }>;
const send = (arm: OpenedCommandArm, payload: object, where: ReturnType<typeof at>, extra: object = {}) =>
  execute(arm, command(arm, 'setTableProperties', { ...payload, ...extra, selection: where } as Formulas));
const formula = (arm: OpenedCommandArm, patch: object, where: ReturnType<typeof at>, extra: object = {}) =>
  send(arm, { op: 'formula', patch: { language: 'pl', errors: POLISH, ...patch } }, where, extra);
const update = (arm: OpenedCommandArm, language = 'pl', extra: object = {}) =>
  send(arm, { op: 'updateFormulas', patch: { language, errors: POLISH } }, at(arm, 0, 0), extra);

const save = async (arm: OpenedCommandArm) => new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
const reopened = async (arm: OpenedCommandArm) => openCommandEngine([], { bytes: await save(arm) });
async function savedBody(arm: OpenedCommandArm): Promise<string> {
  return new TextDecoder().decode(unzipContainer(await save(arm))['word/document.xml']);
}

test('a_formula_is_saved_as_a_field_and_updated_after_the_cells_change', async () => {
  const arm = await open(amounts);
  const format = "# ##0,00 'zł'";
  const inserted = formula(arm, { formula: '=SUM(ABOVE)', format }, at(arm, 2, 1, 0, 1));
  expect(inserted.status).toBe('applied');
  expect(inserted.selection?.focus).toMatchObject({ story: story(arm, 2, 1), offset: 1 });
  expect(shown(arm, 2, 1)).toBe('1\u00a0210,50 zł');
  expect(projectDocxEditState(arm.engine, arm.state).tableContext?.cellFormula).toEqual({ formula: '=SUM(ABOVE)', format });
  const saved = await savedBody(arm);
  expect(saved).toMatch(/<w:fldChar[^>]*w:fldCharType="begin".*?<w:instrText[^>]*> =SUM\(ABOVE\) \\# &quot;# ##0,00 &apos;zł&apos;&quot; <\/w:instrText>.*?w:fldCharType="separate"/s);
  expect(saved).toMatch(/<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>1\u00a0210,50 zł<\/w:t>.*?w:fldCharType="end"/s);

  const again = await reopened(arm);
  expect(shown(again, 2, 1)).toBe('1\u00a0210,50 zł');
  expect(update(again).status).toBe('noop');
  type(again, 0, 1, '1');
  expect(update(again).status).toBe('applied');
  expect(shown(again, 2, 1)).toBe('1\u00a0310,50 zł');
  expect(execute(again, command(again, 'undo', {})).status).toBe('applied');
  expect([shown(again, 2, 1), shown(again, 0, 1)]).toEqual(['1\u00a0210,50 zł', '110,50']);
  expect(execute(again, command(again, 'redo', {})).status).toBe('applied');
  const third = await reopened(again);
  expect([shown(third, 2, 1), update(third).status]).toEqual(['1\u00a0310,50 zł', 'noop']);

  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(shown(arm, 2, 1)).toBe('x');
}, TIMEOUT);

test('an_update_changes_nothing_in_the_file_but_the_results', async () => {
  const xml = (value: string, sum: string, twice: string) => table([
    [cell(run('a')), cell(run(value))], [cell(run('b')), cell(run('2'))],
    [cell(run('Sum ') + field('=SUM(ABOVE)', '0', ' w:fldLock="1"')), cell(run('net ') + field('=SUM(ABOVE) \\# "0,00"', sum) + run(' zł'))],
    [cell(run('Twice')), cell(field('=PRODUCT(B1:B2)', twice))],
  ]);
  const arm = await open(xml('1', '9,00', '9'));
  const original = await savedBody(arm);
  type(arm, 0, 1, '3');
  const typed = await savedBody(arm);
  expect(typed.slice(typed.indexOf('Sum '))).toBe(original.slice(original.indexOf('Sum ')));
  expect(update(arm).status).toBe('applied');
  expect([shown(arm, 2, 0), shown(arm, 2, 1), shown(arm, 3, 1)]).toEqual(['Sum 0', 'net 33,00 zł', '62']);
  const updated = await savedBody(arm);
  expect(updated.slice(updated.indexOf('Sum '))).toBe(original.slice(original.indexOf('Sum '))
    .replace('>9,00<', '>33,00<').replace('>9<', '>62<'));
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(await savedBody(arm)).toBe(typed);
}, TIMEOUT);

test('the_formula_of_a_cell_is_changed_in_place_and_shows_the_errors_of_its_values', async () => {
  const arm = await open(amounts);
  for (const [text, result] of [['=B1/B2', '0,01x'], ['=B1/0', '!Dzielenie przez zerox'], ['=A1+1', '!To nie jest liczba: A1 ax'], ['=9^99', '!Number Too Largex']]) {
    expect(formula(arm, { formula: text }, at(arm, 2, 1)).status).toBe('applied');
    expect(shown(arm, 2, 1)).toBe(result!);
    expect(shown(await reopened(arm), 2, 1)).toBe(result!);
  }
  expect(send(arm, { op: 'formula', patch: { formula: '=B1/0' } }, at(arm, 2, 1)).status).toBe('applied');
  expect(shown(arm, 2, 1)).toBe('!Zero Dividex');
  expect(update(arm).status).toBe('applied');
  expect(shown(arm, 2, 1)).toBe('!Dzielenie przez zerox');
}, TIMEOUT);

test('a_formula_that_cannot_be_read_says_why_and_changes_nothing', async () => {
  const arm = await open(table([
    [cell(run('a')), cell(run('1.234')), cell(field('=1+1', '7', ' w:fldLock="1"'))], [cell(run('b')), cell(run('2')), cell(run('c'))],
  ]));
  const before = await savedBody(arm);
  expect(update(arm)).toMatchObject({ status: 'refused', reason: 'no-formulas' });
  for (const [patch, reason] of [
    [{ formula: '=SUM(ABOVE' }, 'formula-syntax'], [{ formula: '=SUMA(ABOVE)' }, 'formula-unknown-function'], [{ formula: '=ROUND(1)' }, 'formula-argument-count'],
    [{ formula: '=Total' }, 'formula-unsupported'], [{ formula: '=1', format: '0 a 0' }, 'formula-picture'], [{ formula: '=B9' }, 'formula-missing-cell'],
    [{ formula: '=C2' }, 'formula-cycle'], [{ formula: '=B1' }, 'formula-ambiguous-number'],
    [{ formula: '=1', format: '0\uffff' }, 'invalid-payload'], [{ formula: '=1\ufffe' }, 'invalid-payload'], [{ formula: '=1', format: '0\ud800' }, 'invalid-payload'],
    [{ formula: '=INT(2^0,5*2^0,5)' }, 'formula-inexact'],
    [{ formula: 'SUM(ABOVE)' }, 'invalid-payload'], [{ formula: '=1 \\* Roman' }, 'invalid-payload'], [{ formula: '=1', format: '0"' }, 'invalid-payload'],
    [{ formula: '=1', language: 'en_US' }, 'invalid-payload'], [{ formula: '=1', errors: { other: 'x' } }, 'invalid-payload'], [{}, 'invalid-payload'],
  ] as const) expect([patch, formula(arm, patch, at(arm, 1, 2))]).toMatchObject([patch, { status: 'refused', reason }]);
  expect(formula(arm, { formula: '=1' }, at(arm, 0, 2))).toMatchObject({ status: 'refused', reason: 'formula-locked' });
  const suggesting = { suggesting: { name: 'W', date: '2026-01-01' } };
  expect(formula(arm, { formula: '=1' }, at(arm, 1, 2), suggesting)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(update(arm, 'pl', suggesting)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  const cells = (column: number) => ({ story: 'body', tableIndex: 0, row: 1, column });
  arm.engine.setCellSelection({ anchor: cells(1), head: cells(2) });
  expect(formula(arm, { formula: '=1' }, at(arm, 1, 1))).toMatchObject({ status: 'refused', reason: 'single-cell-required' });
  expect(await savedBody(arm)).toBe(before);
}, TIMEOUT);

test('one_formula_that_cannot_be_read_leaves_every_result_as_it_is', async () => {
  for (const [language, code, reason] of [
    ['en', '=SUM(', 'syntax'], ['en', '=FOO(B1)', 'unknown-function'], ['en', '=Total', 'unsupported'], ['pl', '=ROUND(B1/7,2)', 'argument-count'], ['pl', '=A1', 'ambiguous-number'],
  ] as const) {
    const arm = await open(table([[cell(run('1.234')), cell(run('2'))], [cell(run('y')), cell(field('=B1*3', '5'))], [cell(run('z')), cell(field(code, '7'))]]));
    expect([code, update(arm, language)]).toMatchObject([code, { status: 'refused', reason: `formula-${reason}` }]);
    expect([shown(arm, 1, 1), shown(arm, 2, 1)]).toEqual(['5', '7']);
  }
}, TIMEOUT);

test('a_formula_that_holds_another_field_is_left_to_word', async () => {
  const inner = field('PAGE', '1');
  const nested = field('=2*', '2').replace('=2* </w:instrText></w:r>', `=2* </w:instrText></w:r>${inner}`);
  const arm = await open(table([[cell(run('1')), cell(nested)], [cell(run('2')), cell(field('=A1*3', '5'))]]));
  const before = await savedBody(arm);
  expect(update(arm)).toMatchObject({ status: 'refused', reason: 'formula-unsupported' });
  expect(formula(arm, { formula: '=1' }, at(arm, 0, 1))).toMatchObject({ status: 'refused', reason: 'formula-unsupported' });
  expect(formula(arm, { formula: '=B1' }, at(arm, 1, 0))).toMatchObject({ status: 'refused', reason: 'formula-unsupported' });
  expect(await savedBody(arm)).toBe(before);
}, TIMEOUT);

test('a_formula_is_not_calculated_from_an_old_result_but_from_a_locked_one', async () => {
  const rows = (amount: string, lock = '') => table([[cell(run(amount)), cell(field('=A1*2', '7', lock)), cell(run(''))]]);
  const refused = await open(rows('1.234'));
  const before = await savedBody(refused);
  expect(formula(refused, { formula: '=B1*100' }, at(refused, 0, 2))).toMatchObject({ status: 'refused', reason: 'formula-ambiguous-number' });
  expect(await savedBody(refused)).toBe(before);
  for (const [xml, result] of [[rows('3'), '600'], [rows('1.234', ' w:fldLock="1"'), '700']]) {
    const arm = await open(xml!);
    expect(formula(arm, { formula: '=B1*100' }, at(arm, 0, 2)).status).toBe('applied');
    expect(shown(arm, 0, 2)).toBe(result!);
  }
}, TIMEOUT);

test('a_changed_formula_keeps_its_switches_or_is_refused', async () => {
  const arm = await open(table([[cell(run('7')), cell(field('=A1 \\* Roman', 'VII'))], [cell(field('=A1 \\# "0,0" \\* MERGEFORMAT', '7,0')), cell(run('x'))]]));
  const before = await savedBody(arm);
  expect(formula(arm, { formula: '=A1' }, at(arm, 0, 1))).toMatchObject({ status: 'refused', reason: 'formula-unsupported' });
  expect(await savedBody(arm)).toBe(before);
  expect(formula(arm, { formula: '=A1+1', format: '0,00' }, at(arm, 1, 0)).status).toBe('applied');
  expect(shown(arm, 1, 0)).toBe('8,00');
  expect(await savedBody(arm)).toContain('> =A1+1 \\# &quot;0,00&quot; \\* MERGEFORMAT <');
}, TIMEOUT);

test('of_several_formulas_in_a_cell_the_one_at_the_cursor_is_changed', async () => {
  const xml = table([[cell(run('5')), cell(field('=A1+1', '6') + run(' oraz ') + field('=A1+2', '7'))]]);
  for (const [anchor, focus, own, result] of [[0, 0, '=A1+1', '8 oraz 7'], [1, 1, '=A1+1', '8 oraz 7'], [7, 7, '=A1+2', '6 oraz 8'], [8, 7, '=A1+2', '6 oraz 8']] as const) {
    const arm = await open(xml);
    arm.state.selection = at(arm, 0, 1, anchor, focus);
    expect(projectDocxEditState(arm.engine, arm.state).tableContext?.cellFormula?.formula).toBe(own);
    expect(formula(arm, { formula: '=A1+3' }, at(arm, 0, 1, anchor, focus)).status).toBe('applied');
    expect(shown(arm, 0, 1)).toBe(result);
    expect(shown(await reopened(arm), 0, 1)).toBe(result);
  }
  const arm = await open(xml);
  const before = await savedBody(arm);
  for (const [anchor, focus] of [[4, 4], [0, 8]] as const) {
    arm.state.selection = at(arm, 0, 1, anchor, focus);
    expect(projectDocxEditState(arm.engine, arm.state).tableContext).not.toHaveProperty('cellFormula');
    expect(formula(arm, { formula: '=A1+3' }, at(arm, 0, 1, anchor, focus))).toMatchObject({ status: 'refused', reason: 'formula-choice-required' });
  }
  expect(await savedBody(arm)).toBe(before);
}, TIMEOUT);

test('merged_cells_and_rows_suggested_for_deletion_are_read_as_they_stand', async () => {
  const deleted = '<w:trPr><w:del w:id="9" w:author="W" w:date="2026-01-01T00:00:00Z"/></w:trPr>';
  const arm = await open(table([
    [cell(run('1'), '<w:gridSpan w:val="2"/>'), cell(run('2'), '<w:vMerge w:val="restart"/>')],
    [cell(run('3')), cell(run('4')), cell('', '<w:vMerge/>')],
    [cell(run('100')), cell(run('200')), cell(run('300'))],
    [cell(run('5')), cell(''), cell('')],
  ]).replace('<w:gridCol w:w="2000"/></w:tblGrid>', '<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>')
    .replace(`<w:tr>${cell(run('100'))}`, `<w:tr>${deleted}${cell(run('100'))}`));
  for (const [column, text, result] of [[1, '=SUM(ABOVE)', '5'], [2, '=SUM(ABOVE)', '2'], [2, '=B1*10', '20'], [2, '=SUM(1:3)', '10'], [2, '=A3', '0']] as const) {
    expect(formula(arm, { formula: text }, at(arm, 3, column)).status).toBe('applied');
    expect([text, shown(arm, 3, column)]).toEqual([text, result]);
  }
}, TIMEOUT);

test('english_and_polish_numbers_are_read_in_their_language', async () => {
  for (const [language, values, format, result] of [
    ['en', ['1,234.56', '$10.00'], '#,##0.00', '1,244.56'], ['pl', ['1 234,56', '10,00 zł'], '# ##0,00', '1\u00a0244,56'], ['pl', ['1,234.56', '10,00'], '', '1244,56'],
  ] as const) {
    const arm = await open(table([...values.map((value) => [cell(run(value))]), [cell('')]]));
    expect(formula(arm, { formula: '=SUM(ABOVE)', language, ...(format ? { format } : {}) }, at(arm, 2, 0)).status).toBe('applied');
    expect([values, shown(arm, 2, 0)]).toEqual([values, result]);
  }
  const mixed = await open(table([[cell(run('1,250'))], [cell(run('1,234.56'))], [cell('')]]));
  expect(formula(mixed, { formula: '=SUM(ABOVE)' }, at(mixed, 2, 0))).toMatchObject({ status: 'refused', reason: 'formula-ambiguous-number' });
  expect(formula(mixed, { formula: '=SUM(ABOVE)', language: 'en' }, at(mixed, 2, 0)).status).toBe('applied');
  expect(shown(mixed, 2, 0)).toBe('2484.56');
}, TIMEOUT);

test('a_nested_table_is_updated_on_its_own', async () => {
  const inner = table([[cell(run('2')), cell(field('=A1*3', '0'))]]).replaceAll(/<w:p><w:r><w:t[^>]*>(?:Before|After)<.*?<\/w:p>/g, '');
  const arm = await open(table([[cell(run('4')), cell(run('x')).replace('<w:p>', `${inner}<w:p>`)], [cell(run('5')), cell(field('=SUM(LEFT)', '0'))]]));
  const nested = (arm.engine.tablePayload(story(arm, 0, 1), 0) as unknown as TablePayload).rows[0]!.cells[1]!.story;
  const result = () => arm.engine.geometryReader.storySegments(nested).flatMap((part) => part.kind === 'embed' ? [part.payload.displayText] : []);
  expect(send(arm, { op: 'updateFormulas', patch: {} }, selection(arm.engine.paragraphs(nested)[0]!.paraId, 0, 0, nested)).status).toBe('applied');
  expect([result(), shown(arm, 1, 1)]).toEqual([['6'], '0']);
  expect(update(arm).status).toBe('applied');
  expect([result(), shown(arm, 1, 1)]).toEqual([['6'], '5']);
}, TIMEOUT);

test('suggested_text_is_read_and_text_suggested_for_deletion_is_not', async () => {
  const by = 'w:author="W" w:date="2026-01-01T00:00:00Z"';
  const inserted = (id: number, content: string) => `<w:ins w:id="${id}" ${by}>${content}</w:ins>`;
  const deleted = `<w:del w:id="9" ${by}><w:r><w:delText>70</w:delText></w:r></w:del>`;
  const arm = await open(table([[cell(run('4')), cell(deleted + inserted(8, run('5')))], [cell(field('=A1+B1', '0')), cell(inserted(7, field('=A1*3', '0')))]]));
  const original = await savedBody(arm);
  expect(update(arm).status).toBe('applied');
  expect(shown(arm, 1, 0)).toBe('9');
  expect(await savedBody(arm)).toBe(original.replace('>0</w:t>', '>9</w:t>'));
}, TIMEOUT);

test('a_formula_that_reads_a_cell_that_reads_it_is_refused', async () => {
  const arm = await open(table([[cell(field('=B1+1', '1')), cell('')]]));
  expect(formula(arm, { formula: '=A1' }, at(arm, 0, 1))).toMatchObject({ status: 'refused', reason: 'formula-cycle' });
}, TIMEOUT);

test('the_rows_and_columns_a_formula_names_stay_as_written', async () => {
  const arm = await open(table([[cell(run('1')), cell(run('2'))], [cell(field('=SUM(ABOVE)', '1')), cell(field('=A1*10', '10'))]]));
  expect(execute(arm, command(arm, 'insertTableRow', { side: 'above', selection: at(arm, 0, 0) })).status).toBe('applied');
  type(arm, 0, 0, '7');
  expect(update(arm).status).toBe('applied');
  expect([shown(arm, 2, 0), shown(arm, 2, 1)]).toEqual(['8', '70']);
}, TIMEOUT);

test('other_fields_and_what_stands_beside_them_are_saved_as_they_were', async () => {
  const other = `${field('MACROBUTTON  Go  Now', 'Now')}${field('SEQ x \\* ARABIC', '4')}`;
  const arm = await open(table([[cell(run('1')), cell(other)], [cell(field('=A1*2', '0')), cell(run('b'))]]));
  const original = await savedBody(arm);
  expect(update(arm).status).toBe('applied');
  expect(await savedBody(arm)).toBe(original.replace('>0</w:t>', '>2</w:t>'));
}, TIMEOUT);
