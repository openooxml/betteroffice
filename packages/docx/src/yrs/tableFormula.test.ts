import { expect, test } from 'bun:test';
import { formatNumber, FormulaError, TableFormulas, type FormulaCellPart } from './tableFormula';
import type { TablePayload } from './storyPlainText';

/** Rows of cell texts; the formula stands in the cell that holds `?`. */
function calculate(rows: string[][], instruction: string, headers = 0, language = 'pl'): string {
  const texts = new Map<string, FormulaCellPart[]>();
  let own = '';
  const table: TablePayload = {
    grid: rows[0]!.map(() => 1000),
    rows: rows.map((cells, row) => ({
      trPr: { isHeader: row < headers },
      cells: cells.map((text, column) => {
        const story = `r${row}c${column}`;
        if (text === '?') own = story;
        texts.set(story, text.startsWith('=') ? [{ instruction: text, result: 'stored' }] : [text === '?' ? '' : text, '\n']);
        return { story };
      }),
    })),
  };
  return new TableFormulas(table, (story) => texts.get(story)!, language).calculate(own, instruction);
}

function failure(run: () => unknown): FormulaError | null {
  try {
    run();
  } catch (error) {
    if (error instanceof FormulaError) return error;
    throw error;
  }
  return null;
}
const refusal = (run: () => unknown) => failure(run)?.code ?? 'none';

test('positions_start_beside_the_formula_and_stop_at_text_or_a_blank', () => {
  const column = [['Kwota'], ['1'], [''], ['10,50'], ['20'], [''], ['?'], ['3'], ['4'], ['razem'], ['5']];
  expect(calculate(column, '=SUM(ABOVE)')).toBe('30,5');
  expect(calculate(column, '=SUM(BELOW)')).toBe('7');
  expect(calculate([['2', 'x', '3', '4', '?', '', '5']], '=SUM(LEFT)')).toBe('7');
  expect(calculate([['2', 'x', '3', '4', '?', '', '5']], '=SUM(RIGHT)')).toBe('5');
  expect(calculate([['2024'], ['1'], ['2'], ['?']], '=SUM(ABOVE)', 1)).toBe('3');
});

test('cells_ranges_rows_and_columns_are_read_past_text_and_blanks', () => {
  const rows = [['Lp', '10', '1 234,50 zł'], ['', '20', 'brak'], ['30', '?', '5%']];
  for (const [formula, value] of [
    ['=A3+B1*2', '50'], ['=SUM(A1:C2)', '1264,5'], ['=SUM(b:b)', '30'], ['=SUM(1:1)', '1244,5'], ['=R3C1-R1C2', '20'],
    ['=SUM(A3;B1:B2;5)', '65'], ['=C3*200', '10'], ['=A2+1', '1'], ['=SUM(A1;A3)', '30'], ['=COUNT(A1:C3)', '5'],
  ]) expect(calculate(rows, formula!)).toBe(value!);
});

test('arithmetic_and_functions_follow_the_documented_list', () => {
  for (const [formula, value] of [
    ['=2+3*4', '14'], ['=(2+3)*4', '20'], ['=2^3-1', '7'], ['=-5+10%', '-4,9'], ['=7/2', '3,5'], ['=1/3', '0,33'],
    ['=SUM(1;2;3)', '6'], ['=AVERAGE(1;2)', '1,5'], ['=PRODUCT(2;3;4)', '24'], ['=MIN(3;1;2)', '1'], ['=MAX(3;1;2)', '3'], ['=COUNT(3;1)', '2'],
    ['=ROUND(2,345;2)', '2,35'], ['=ROUND(1234;-2)', '1200'], ['=INT(5,67)', '5'], ['=ABS(-5)', '5'], ['=MOD(7;4)', '3'], ['=SIGN(-3)', '-1'],
    ['=IF(1>2;10;20)', '20'], ['=IF(0,1+0,2=0,3;1;0)', '1'], ['=AND(1;0)', '0'], ['=OR(1;0)', '1'], ['=NOT(0)', '1'],
    ['=TRUE+TRUE()', '2'], ['=FALSE', '0'], ['=DEFINED(1/0)', '0'], ['=DEFINED(1)', '1'], ['=1<>2', '1'], ['=sum(1.5;2)', '3,5'],
  ]) expect(calculate([['?']], formula!)).toBe(value!);
});

test('decimal_amounts_are_calculated_exactly', () => {
  const rows = [['0,29', '100', '0,30', '0,10'], ['5,30', '5,00', '290', '1000'], ['100000000000001', '100000000000000', '-0,29', '0,1%'], ['?', '', '', '']];
  for (const [formula, value] of [
    ['=INT(A1*B1)', '29'], ['=ROUND(A1*B1;0)', '29'], ['=MOD(C1;D1)', '0'], ['=INT((A2-B2)*10)', '3'], ['=INT(C2/D2*100)', '29'], ['=INT(C3*B1)', '-29'],
    ['=MOD(-C1-0,05;D1)', '-0,05'], ['=MOD(7;-4)', '3'], ['=A3-B3', '1'], ['=IF(A3>B3;100;0)', '100'], ['=IF(A3=B3;100;0)', '0'], ['=MAX(A3;B3)-B3', '1'],
    ['=IF(1/3*3=1;1;0)', '1'], ['=IF(A1+0,01=C1;1;0)', '1'], ['=INT(1000^(1/3))', '10'], ['=2^-2', '0,25'], ['=(1+5%/12)^360 \\# "0,000000"', '4,467744'],
    ['=D3*1000', '1'], ['=2^0,5 \\# "0,0000"', '1,4142'], ['=1^99999', '1'],
  ]) expect([formula, calculate(rows, formula!)]).toEqual([formula, value]);
  for (const [formula, code] of [['=0^-1', 'divide-by-zero'], ['=(-8)^0,5', 'too-large'], ['=9^99999', 'too-large'], ['=9^9999/9^9998', 'too-large']]) {
    expect([formula, refusal(() => calculate(rows, formula!))]).toEqual([formula, code]);
  }
  for (const [formula, value] of [
    ['=INT((29^0,5)^2)', '29'], ['=IF((100000000000001^2)^0,5>100000000000000;100;0)', '100'], ['=IF(10^-5001>0;100;0)', '100'],
    ['=0,0225^0,5', '0,15'], ['=8^(-2/3)', '0,25'], ['=(-1)^99999', '-1'], ['=0^0,5', '0'], ['=INT(2^0,5*1000)', '1414'], ['=ROUND(2^0,5;3)*1000', '1414'],
    ['=IF(3^0,5>2^0,5;1;0)', '1'], ['=MOD(2^0,5;1) \\# "0,0000"', '0,4142'], ['=ABS(1-2^0,5) \\# "0,0000"', '0,4142'], ['=1/2^0,5 \\# "0,0000"', '0,7071'],
    ['=2^0,5*2^0,5', '2'], ['=2^(2^0,5) \\# "0,0000"', '2,6651'],
  ]) expect([formula, calculate(rows, formula!)]).toEqual([formula, value]);
  // Whole only without the rounding of a root, so any of these could be one off.
  for (const formula of ['=INT(2^0,5*2^0,5)', '=IF(2^0,5*2^0,5=2;1;0)', '=ROUND(2^0,5*2^0,5/4;0)', '=1/(2^0,5*2^0,5-2)']) {
    expect([formula, refusal(() => calculate(rows, formula))]).toEqual([formula, 'inexact']);
  }
  const tiny = `-0,${'0'.repeat(323)}1`;
  expect(calculate([[tiny, '-0', '?']], '=A1*10^324')).toBe('-1');
  expect(calculate([[tiny, '-0', '?']], '=IF(A1<B1;1;0)')).toBe('1');
  const shares = Array.from({ length: 300 }, () => ['99,50%']);
  expect(calculate([...shares, ['?']], '=PRODUCT(ABOVE) \\# "0,00000"')).toBe('0,22229');
});

test('very_small_and_very_large_numbers_are_not_lost_on_the_way', () => {
  for (const [formula, value] of [
    ['=ROUND((10^-303)^0,5*10^152;2)', '3,16'], ['=ROUND((10^-303)^0,001;2)', '0,5'], ['=ROUND((10^-400)^0,001;2)', '0,4'], ['=ROUND((3*10^-4001)^0,0001;3)', '0,398'],
    ['=ROUND((3*10^4001)^0,0001;3)', '2,513'], ['=ROUND((10^-303)^-0,001;2)', '2,01'], ['=ROUND((-(3*10^-400))^3*10^1200;0)', '-27'],
    ['=ROUND(2^0,5*10^-303*10^303;2)', '1,41'], ['=ROUND((2^0,5*10^-303)^0,001;3)', '0,498'], ['=IF(0,5^(10^9+0,5)<10^-200;1;0)', '1'],
    ['=ROUND(10^-302;301)*10^302', '0'], ['=ROUND(10^-302;302)*10^302', '1'], ['=ROUND(10^300;-301)/10^300', '0'], ['=ROUND(6*10^300;-301)/10^300', '10'],
    ['=IF(ROUND(1/3;301)*3=1;100;0)', '0'], ['=IF(ROUND(1/3;5000)*3=1;100;0)', '0'], ['=ROUND(2,5;10^9)', '2,5'], ['=ROUND(2,5;-10^9)', '0'],
  ]) expect([formula, calculate([['?']], formula!)]).toEqual([formula, value]);
  // Too many digits to keep, which the number itself would not say.
  for (const [formula, code] of [['=ROUND(1/3;10^9)', 'too-complex'], ['=ROUND(2^0,5;400)', 'inexact'], ['=(1-10^-17)^(3*10^19)', 'inexact']]) {
    expect([formula, refusal(() => calculate([['?']], formula!))]).toEqual([formula, code]);
  }
});

test('a_power_rounded_to_zero_in_binary_can_still_determine_the_amount', () => {
  const power = '(1-9/10^17)^(7*10^18)';
  expect(calculate([['?']], `=ROUND(${power}*10^274;2)`)).toBe('2,48');
  expect(calculate([['?']], `=ROUND(${power}*10^274,2)`, 0, 'en')).toBe('2.48');
  expect(calculate([['?']], `=IF(${power}>10^-275;100;0)`)).toBe('100');
  expect(calculate([['?']], '=ROUND((1+2/10^16)^(-32*10^17)*10^278;2)')).toBe('1,13');
  expect(calculate([['?']], '=IF((1-9/10^17)^(7*10^20)<10^-200;100;0)')).toBe('100');
  expect(refusal(() => calculate([['?']], `=IF(${power}>24801411660927/10^287;100;0)`))).toBe('inexact');
  expect(refusal(() => calculate([['?']], '=ROUND((1-9/10^17)^(7*10^17)*10^27;2)'))).toBe('inexact');
});

test('pictures_format_with_polish_and_english_separators', () => {
  for (const [value, picture, shown] of [
    [1234567.891, '# ##0,00', '1\u00a0234\u00a0567,89'], [5, '# ##0,00', '5,00'], [1234.5, '#,##0.00', '1,234.50'], [1234.5, '#.##0,00', '1.234,50'],
    [1234.5, "0,00 'zł'", '1234,50 zł'], [-1234.5, '0,0', '-1234,5'], [12, '0000', '0012'], [1.005, '0,00', '1,01'], [999.999, '# ##0,00', '1\u00a0000,00'],
    [0.5, '#,##', ',5'], [-5, "0,00;(0,00);'brak'", '(5,00)'], [0, "0,00;(0,00);'brak'", 'brak'], [15, '0%', '15%'], [5, '+0', '+5'], [1234, '#,##0', '1,234'],
  ] as const) expect(formatNumber(value, picture, 'pl')).toBe(shown);
  expect(calculate([['1200'], ['34,5'], ['?']], '=SUM(ABOVE) \\# "# ##0,00 \'zł\'" \\* MERGEFORMAT')).toBe('1\u00a0234,50 zł');
});

test('errors_are_named_and_never_become_a_number', () => {
  const rows = [['1', '12 szt.', 'brak'], ['1.234', '?'], ['01.02.2025', '=B4'], ['=B3', '=B3']];
  for (const [formula, code] of [
    ['=SUM(', 'syntax'], ['=1+', 'syntax'], ['=1 2', 'syntax'], ['=A1:A2', 'syntax'], ['=SUM(ABOVE', 'syntax'], ['=ABOVE', 'syntax'], ['=1#2', 'syntax'],
    ['=SUMA(A1)', 'unknown-function'], ['=Razem*2', 'unsupported'], ['=1 \\* Roman', 'unsupported'], ['=ROUND(1)', 'argument-count'], ['=1 \\# "0 0 a 0"', 'picture'],
    ['=D1', 'missing-cell'], ['=C2', 'missing-cell'], ['=SUM(A1:A9)', 'missing-cell'], ['=B2', 'cycle'], ['=B3', 'cycle'], ['=A4', 'cycle'],
    ['=1/0', 'divide-by-zero'], ['=MOD(1;0)', 'divide-by-zero'], ['=AVERAGE(5:5)', 'missing-cell'],
    ['=B1', 'not-a-number'], ['=SUM(ABOVE)', 'not-a-number'], ['=A2', 'ambiguous-number'], ['=A3', 'not-a-number'], ['=C1+1', 'not-a-number'], ['=9^99', 'too-large'],
  ]) expect([formula, refusal(() => calculate(rows, formula!))]).toEqual([formula, code]);
  expect(refusal(() => calculate([['?']], '=SUM(ABOVE)'))).toBe('no-cells');
});

test('errors_are_shown_in_the_words_given_and_else_in_those_of_word', () => {
  const rows = [['1', '12 szt.', '?']];
  const polish = { 'divide-by-zero': 'Dzielenie przez zero', 'not-a-number': 'To nie jest liczba', 'missing-cell': 'Brak komórki' };
  for (const [formula, given, own] of [
    ['=1/0', '!Dzielenie przez zero', '!Zero Divide'], ['=B1', '!To nie jest liczba: B1 12 szt.', '!Not a Number: B1 12 szt.'],
    ['=9^99', '!Number Too Large', '!Number Too Large'], ['=A9', '!Brak komórki: A9', '!Not In Table: A9'], ['=SUM(A1:A9)', '!Brak komórki: 9:9', '!Not In Table: 9:9'],
    ['=SUM(A1:F1)', '!Brak komórki: F:F', '!Not In Table: F:F'], ['=C1', '!Circular Reference: C1', '!Circular Reference: C1'],
    ['=SUM(ABOVE)', '!No Cells', '!No Cells'], ['=SUM(', null, null],
  ] as const) {
    const error = failure(() => calculate(rows, formula));
    expect([formula, error?.text(polish), error?.text()]).toEqual([formula, given, own]);
  }
});

test('a_formula_reads_other_formulas_as_they_are_now', () => {
  expect(calculate([['2'], ['=A1*10'], ['?']], '=SUM(A1:A2)')).toBe('22');
  expect(calculate([['2'], ['=Zakladka'], ['?']], '=A1')).toBe('2');
  // The result it holds may be that of other values.
  for (const [cells, code] of [[['2', '=ROUND(A1/7,2)'], 'argument-count'], [['2', '=Zakladka'], 'unsupported'], [['1.234', '=A1*2'], 'ambiguous-number']] as const) {
    expect(refusal(() => calculate([...cells.map((text) => [text]), ['?']], '=A2*100'))).toBe(code);
    expect(calculate([...cells.map((text) => [text]), ['?']], '=5')).toBe('5');
  }
});

test('the_result_of_another_formula_is_never_ambiguous', () => {
  for (const [language, inner, value] of [
    ['pl', '=5,5/4 \\# "0,000"', '2,75'], ['pl', '=5500/4 \\# "#,##0"', '2750'], ['pl', '=-5,5/4 \\# "0,000 \'zł\'"', '-2,75'], ['pl', '=1/8 \\# "0.000"', '0,25'],
    ['de', '=5,5/4 \\# "0,000"', '2,75'], ['de', '=5500/4 \\# "#.##0"', '2750'], ['en', '=5.5/4 \\# "0.000"', '2.75'], ['en', '=5500/4 \\# "#,##0"', '2750'],
  ] as const) expect([language, inner, calculate([[inner, '?']], '=A1*2', 0, language)]).toEqual([language, inner, value]);
  // The same text typed into the cell could be either.
  expect(refusal(() => calculate([['1.375', '?']], '=A1*2'))).toBe('ambiguous-number');
});

test('three_decimals_are_a_fraction_unless_a_cell_of_the_table_is_written_the_other_way', () => {
  const total = '=SUM(ABOVE)';
  for (const [language, rows, formula, shown] of [
    ['pl', [['1,250'], ['0,5'], ['?']], total, '1,75'], ['pl', [['0,125'], ['1,234.56'], ['?']], total, '1234,685'],
    ['pl', [['1,000', '12,5', '?']], '=A1*B1', '12,5'], ['pl', [['Waga (1,234.56)'], ['1,250'], ['?']], total, '1,25'],
    ['en', [['1.250'], ['0.5'], ['?']], total, '1.75'], ['en', [['1,250'], ['1,234.56'], ['?']], total, '2484.56'],
  ] as [string, string[][], string, string][]) expect([rows, calculate(rows, formula, 0, language)]).toEqual([rows, shown]);
  for (const [language, rows, formula] of [
    ['pl', [['1,250'], ['1,234.56'], ['?']], total], ['pl', [['1,234,567'], ['1,250'], ['?']], total], ['pl', [['20.50'], ['1,250'], ['?']], total],
    ['pl', [['1,250', '1,234.56', '?']], '=SUM(LEFT)'], ['pl', [['1,250', '1,234.56', '?']], '=SUM(A1:B1)'],
    ['pl', [['1,250', ''], ['1,234.56', '?']], '=A1*2'], ['pl', [['1,000', '12.5', '?']], '=A1*B1'], ['pl', [['1,000', '12.5', '?']], '=PRODUCT(LEFT)'],
    ['pl', [['1,000', '?'], ['', '12.5']], '=A1*2'], ['en', [['1.000', '12,5', '?']], '=A1*B1'], ['pl', [['1,250'], ['?']], `${total} \\# "#,##0"`],
    ['en', [['1.250'], ['1.234,56'], ['?']], total], ['en', [['1.250'], ['1.234.567'], ['?']], total], ['en', [['1,250'], ['1.234,56'], ['?']], total],
  ] as [string, string[][], string][]) {
    expect([language, rows, refusal(() => calculate(rows, formula, 0, language))]).toEqual([language, rows, 'ambiguous-number']);
  }
});

test('cells_with_and_without_a_currency_are_added', () => {
  expect(calculate([['10'], ['$20'], ['30'], ['?']], '=SUM(ABOVE)', 0, 'en')).toBe('60');
  expect(calculate([["=5,5/4 \\# \"'€'0,000\"", '?']], '=A1*2')).toBe('2,75');
  expect(refusal(() => calculate([['1.234'], ['?']], '=DEFINED(A1)'))).toBe('ambiguous-number');
});

test('merged_cells_count_once_and_are_named_by_their_place_in_the_row', () => {
  const texts: Record<string, string> = { a: '1', b: '2', c: '3', d: '4', e: '5', own: '' };
  const table: TablePayload = {
    grid: [1000, 1000, 1000],
    rows: [
      { cells: [{ story: 'a', tcPr: { colspan: 2 } }, { story: 'b', tcPr: { rowspan: 2 } }] },
      { cells: [{ story: 'c' }, { story: 'd' }] },
      { cells: [{ story: 'e' }, { story: 'x' }, { story: 'own' }] },
    ],
  };
  const formulas = new TableFormulas(table, (story) => [texts[story] ?? ''], 'en');
  for (const [formula, value] of [['=B1', '2'], ['=B2', '4'], ['=SUM(ABOVE)', '2'], ['=SUM(1:2)', '10'], ['=SUM(A1:B2)', '10']]) {
    expect([formula, formulas.calculate('own', formula!)]).toEqual([formula, value]);
  }
  expect(formulas.calculate('x', '=SUM(ABOVE)')).toBe('5');
});

test('english_formulas_take_commas_between_arguments', () => {
  const rows = [['4', '7', '14', '?']];
  for (const [formula, value] of [
    ['=SUM(1,2,3)', '6'], ['=MAX(A1,10,20)', '20'], ['=ROUND(C1/3,2)', '4.67'], ['=IF(C1>5,10,20)', '10'], ['=SUM(1.5,2.25)', '3.75'], ['=SUM(1.5;2)', '3.5'],
    ['=C1/4', '3.5'], ['=A1*1000 \\# "#,##0"', '4,000'], ['=C1/4 \\# "#.###"', '3.5'], ['=A1*1000 \\# "$###,##0"', '$4,000'], ['=A1 \\# "$#,##0.00"', '$4.00'],
  ]) expect([formula, calculate(rows, formula!, 0, 'en')]).toEqual([formula, value]);
  // The comma would be both a decimal mark and a separator.
  for (const [language, formula] of [
    ['en', '=SUM(1,5;2)'], ['pl', '=SUM(1,2,3)'], ['pl', '=MAX(A1,10,20)'], ['pl', '=IF(C1>5,10,20)'], ['de', '=A1*1.234'], ['en', '=A1*1,5'],
  ] as const) expect([language, formula, refusal(() => calculate(rows, formula, 0, language))]).toEqual([language, formula, 'syntax']);
  expect(calculate(rows, '=A1*1.234', 0, 'pl')).toBe('4,936');
});

test('a_circle_through_the_formula_itself_is_found', () => {
  const rows = [['=B1+1', '5'], ['3', '']];
  const texts = (story: string): FormulaCellPart[] => {
    const [row, column] = story.split(' ').map(Number);
    return story === '0 1' ? [{ instruction: '=A1', result: '5' }] : rows[row!]![column!]!.startsWith('=')
      ? [{ instruction: rows[row!]![column!]!, result: '6' }] : [rows[row!]![column!]!];
  };
  const table = { rows: rows.map((cells, row) => ({ cells: cells.map((_, column) => ({ story: `${row} ${column}` })) })) } as TablePayload;
  expect(refusal(() => new TableFormulas(table, texts, 'en').calculate('0 1', '=A1'))).toBe('cycle');
});

test('long_columns_are_calculated_and_formulas_without_end_are_refused', () => {
  const rows = 3000;
  const column = (code: (row: number) => string) => {
    const table = { rows: Array.from({ length: rows }, (_, row) => ({ cells: [{ story: `v${row}` }, { story: `f${row}` }] })) } as TablePayload;
    return new TableFormulas(table, (story) => {
      const row = Number(story.slice(1));
      return story.startsWith('v') ? ['1'] : [{ instruction: code(row), result: '0' }];
    }, 'en');
  };
  const running = column((row) => row ? `=B${row}+A${row + 1}` : '=A1');
  expect(running.calculate(`f${rows - 1}`, `=B${rows - 1}+A${rows}`)).toBe('3000');
  const totals = column((row) => `=SUM(A1:A${row + 1})`);
  expect(totals.calculate(`f${rows - 1}`, '=SUM(LEFT)+B2999')).toBe('3000');
  expect(refusal(() => column((row) => row === rows - 1 ? '=1' : `=B${row + 2}+1`).calculate('f0', '=B2+1'))).toBe('too-complex');
  expect(refusal(() => column((row) => row ? `=DEFINED(B${row})+B${row}` : '=1/0').calculate('f2999', '=DEFINED(B2999)+B2999'))).toBe('divide-by-zero');
  expect(refusal(() => column(() => '=SUM(A:A;A:A;A:A;A:A)').calculate('f0', '=SUM(A:A)+B2'))).toBe('too-complex');
}, 20_000);

test('codes_and_pictures_have_a_limit', () => {
  const alone = (formula: string) => refusal(() => calculate([['1', '?']], formula, 0, 'en'));
  for (const [formula, code] of [
    [`=${'('.repeat(30)}1${')'.repeat(30)}`, 'none'], [`=${'('.repeat(900)}1${')'.repeat(900)}`, 'too-complex'], [`=${'-'.repeat(900)}1`, 'too-complex'],
    [`=${'ABS('.repeat(300)}1${')'.repeat(300)}`, 'too-complex'], [`=1${'+1'.repeat(900)}`, 'none'], [`=1${'%'.repeat(1500)}`, 'none'], [`=1${'+1'.repeat(1000)}`, 'too-complex'],
    [`=R1C${'9'.repeat(400)}`, 'unsupported'], [`=A${'9'.repeat(400)}`, 'unsupported'], ['=R1C999999999', 'missing-cell'],
    [`=1 \\# "0.${'0'.repeat(90)}"`, 'none'], [`=1 \\# "0.${'0'.repeat(120)}"`, 'picture'],
  ]) expect([formula, alone(formula!)]).toEqual([formula, code]);
  expect([calculate([['?']], '=ROUND(1.25,400)', 0, 'en'), calculate([['?']], '=ROUND(1.25,-400)', 0, 'en')]).toEqual(['1.25', '0']);
});

test('an_error_names_the_start_of_a_cell_on_one_line', () => {
  const long = `3 pcs\n${'\u{1f600}'.repeat(80)}`;
  expect(failure(() => calculate([[long, '?']], '=A1', 0, 'en'))?.text()).toBe(`!Not a Number: A1 3 pcs ${'\u{1f600}'.repeat(34)}`);
});
