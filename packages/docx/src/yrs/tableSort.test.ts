import { expect, test } from 'bun:test';
import { readTableDate, sortRows, type DocxTableSortKey } from './tableSort';

const sorted = (values: string[], key: Partial<DocxTableSortKey> = {}, language = 'pl') => {
  const order = sortRows(values.map((value) => [value]), [{ column: 0, direction: 'ascending', ...key }], language);
  return typeof order === 'string' ? order : order.map((index) => values[index]);
};

test('text_follows_the_polish_alphabet_and_blanks_come_before_it', () => {
  expect(sorted(['Żak', '', 'Łoś', 'Lis', 'ćma', 'Cis', 'Zorza'])).toEqual(['', 'Cis', 'ćma', 'Lis', 'Łoś', 'Zorza', 'Żak']);
  expect(sorted(['b', '', 'a'], { direction: 'descending' })).toEqual(['b', 'a', '']);
  expect(sorted(['10', '9'], { type: 'text' })).toEqual(['10', '9']);
});

test('numbers_and_dates_are_compared_by_value', () => {
  expect(sorted(['1 200,00 zł', '99,50 zł', '-5 zł'])).toEqual(['-5 zł', '99,50 zł', '1 200,00 zł']);
  expect(sorted(['2.03.2025', '15 stycznia 2025 r.', '2024-12-31', 'III 2024'])).toEqual(['III 2024', '2024-12-31', '15 stycznia 2025 r.', '2.03.2025']);
  expect(readTableDate('31.02.2025', 'pl')).toBeNull();
  expect(readTableDate('1.02.2025 r., godz. 9:30', 'pl')! - readTableDate('1 lutego 2025', 'pl')!).toBe(570 * 60_000);
});

test('numbers_and_letters_are_ordered_as_in_the_language', () => {
  expect(sorted(['$1,000', '$999', '$20.50'], {}, 'en')).toEqual(['$20.50', '$999', '$1,000']);
  expect(sorted(['1.000', '999'], {}, 'de')).toEqual(['999', '1.000']);
  expect(sorted(['12', '1,250', '0,5'])).toEqual(['0,5', '1,250', '12']);
  expect(sorted(['12', '1.250', '0.5'], {}, 'en')).toEqual(['0.5', '1.250', '12']);
  for (const [language, values] of [['pl', ['1.234', '2']], ['pl', ['1.234', '2.345']], ['pl', ['1,250', '1,234.56']], ['pl', ['$1,000', '$999']], ['en', ['1.250', '1.234,56']]] as const) {
    for (const type of [undefined, 'number'] as const) expect([values, sorted([...values], { type }, language)]).toEqual([values, 'ambiguous-number']);
  }
  expect(sorted(['zebra', 'öl', 'ost'], {}, 'sv')).toEqual(['ost', 'zebra', 'öl']);
});

test('numbers_in_brackets_are_negative_and_every_digit_counts', () => {
  for (const [language, ...values] of [
    ['en', '(100)', '(20)', '50'], ['en', '(50%)', '(10%)', '5%'], ['en', '($100)', '$(20)', '$5'], ['pl', '(100 zł)', '(20) zł', '5 zł'],
    ['de', '(1.234,50)', '(20)', '1.234,5', '9.007.199.254.740.992', '9.007.199.254.740.993'],
    ['en', '-.125', '.125', '.5'], ['pl', '-,125', ',25', '0,5'], ['en', '-9007199254740993', '-9007199254740992', '0', '9007199254740992', '9007199254740993'],
    ['pl', '61109010140000071219812874', '61109010140000071219812875', '71109010140000071219812874'], ['en', '0.1', '0.10000000000000000001', '0.2'],
  ] as const) for (const type of [undefined, 'number'] as const) expect(sorted([...values].reverse(), { type }, language)).toEqual([...values]);
  const small = `0.${'0'.repeat(330)}1`;
  expect(sorted(['0', small, `-${small}`, '-0'], {}, 'en')).toEqual([`-${small}`, '0', '-0', small]);
  expect(sorted([`0.${'0'.repeat(200_000)}1`, '2', '0'], {}, 'en')).toHaveLength(3);
  for (const text of ['(-100)', '(-$100)', '($-100)', '$(-100)']) for (const type of [undefined, 'number'] as const) {
    expect([text, sorted([text, '$50'], { type }, 'en')]).toEqual([text, 'ambiguous-number']);
  }
  expect(sorted(['(100', '50'], {}, 'en')).toBe('not-a-number');
});

test('numbers_are_read_in_the_digits_and_groups_of_the_language', () => {
  for (const [language, values] of [
    ['ar', ['٩', '١٠', '١٬٢٣٤٫٥', '١٢٬٣٤٥']], ['fa', ['۹۹٫۵', '۱۰۰']], ['hi', ['९९,९९९', '१,२५,०००', '12,34,567']],
    ['en', ['99,999', '1,25,000', '12,34,567.50']], ['pl', ['9', '1,25,000']], ['de-CH', ['999', '1’234', '1’234’567']],
    ['ar', ['\u200f-٥', '\u200f٣']], ['ar', ['٪٣', '٤٪']],
  ] as const) {
    for (const type of [undefined, 'number'] as const) expect(sorted([...values].reverse(), { type }, language)).toEqual([...values]);
  }
  expect(sorted(['٣/٢/٢٠٢٥', '٢/٤/٢٠٢٥'], { type: 'date' }, 'fr')).toEqual(['٣/٢/٢٠٢٥', '٢/٤/٢٠٢٥']);
  for (const wrong of ['1,2,345', '1,25,00', '1.25.000']) expect([wrong, sorted([wrong, '2'], { type: 'number' }, 'en')]).toEqual([wrong, 'not-a-number']);
});

test('a_fraction_needs_no_whole_part', () => {
  expect(sorted(['1', '.5', '-.5'], { type: 'number' }, 'en')).toEqual(['-.5', '.5', '1']);
  expect(sorted(['1', ',5', '0,25'])).toEqual(['0,25', ',5', '1']);
  expect(sorted(['$1', '$.25'], {}, 'en')).toEqual(['$.25', '$1']);
  expect(sorted(['.5.5', '1'], { type: 'number' }, 'en')).toBe('not-a-number');
});

test('years_of_two_digits_are_read_as_in_word', () => {
  for (const [text, year, month, day] of [
    ['01.02.25', 2025, 2, 1], ['31.12.29', 2029, 12, 31], ['1.01.30', 1930, 1, 1], ['1-2-99', 1999, 2, 1], ['1/2/00 r.', 2000, 2, 1], ['29.02.24, 10:30', 2024, 2, 29],
  ] as const) {
    const date = new Date(readTableDate(text, 'pl') ?? NaN);
    expect([text, date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate()]).toEqual([text, year, month, day]);
  }
  // No such day, a mixed separator, three digits, and a day that could be a year.
  for (const text of ['29.02.25', '1.02-25', '1.02.025', '25-02-01-1', '2 marca 25']) expect([text, readTableDate(text, 'pl')]).toEqual([text, null]);
  expect(sorted(['01.02.25', '15.01.25', '03.12.99', '1.01.2024'])).toEqual(['03.12.99', '1.01.2024', '15.01.25', '01.02.25']);
});

test('short_dates_are_ordered_by_date_unless_one_value_is_no_date', () => {
  for (const [dates, ordered] of [
    [['31.12.24', '15.10.23', '12.11.24'], ['15.10.23', '12.11.24', '31.12.24']],
    [['5/1/24', '3/2/23', '1/12/24'], ['3/2/23', '5/1/24', '1/12/24']],
    [['31-12-24', '15-10-23', '12-11-24'], ['15-10-23', '12-11-24', '31-12-24']],
    [['31.12.24', '', '31.12.23'], ['', '31.12.23', '31.12.24']],
    [['3.12.25', '15.1.25', '01.02.25', '1.5.24 r.', '1.5.24, 9:30'], ['1.5.24 r.', '1.5.24, 9:30', '15.1.25', '01.02.25', '3.12.25']],
  ]) expect(sorted(dates!)).toEqual(ordered!);
  // A last part of one digit, or no such day or month, shows that all of them are section numbers.
  for (const sections of [['1.2.3', '1.2.10', '1.10.1'], ['1.1.12', '1.2.9', '1.2.10', '1.10.12', '2.1.10'], ['1.2.10', '1.10.12', '1.13.10', '2.1.10']]) {
    expect(sorted([...sections].reverse())).toEqual(sections);
  }
});

test('values_of_another_kind_are_refused', () => {
  expect(sorted(['1', 'x'], { type: 'number' })).toBe('not-a-number');
  expect(sorted(['1', 'x'])).toBe('not-a-number');
  expect(sorted(['1 zł', '2 EUR'])).toBe('mixed-units');
  expect(sorted(['1.01.2025', 'x'], { type: 'date' })).toBe('not-a-date');
});

/** What Word for Mac 16.118 makes of a column: the values, ascending, descending. Its own button is the one without a type. */
const SORTED_BY_WORD = [
  ['text', 'c|a|b', 'a|b|c', 'c|b|a'],
  ['text', 'b|A||10|9|a|(100)|é|z|e|f|.5|B|ä|Z|ö|o|a b|a-b|ab|_x|100|ss|ż|l|ł|m', '|_x|.5|(100)|10|100|9|A|a|ä|a b|a-b|ab|b|B|e|é|f|l|ł|m|o|ö|ss|z|Z|ż', 'ż|z|Z|ss|ö|o|m|ł|l|f|é|e|b|B|ab|a-b|a b|ä|A|a|9|100|10|(100)|.5|_x|'],
  ['number', '10|9||-3|(100)|1,250|2.5|0||.5', '||(100)|-3|0|.5|2.5|9|10|1,250', '1,250|10|9|2.5|.5|0|-3|(100)||'],
  ['text', '10|9||-3|(100)|1,250|2.5|0||$5|50%|.5|1e3', '||-3|.5|(100)|$5|0|1,250|10|1e3|2.5|50%|9', '9|50%|2.5|1e3|10|1,250|0|$5|(100)|.5|-3||'],
  ['date', '3/14/2025|1/2/2024||12/31/2023|2024-06-01|March 2, 2025|2 March 2025|1/2/25', '|12/31/2023|1/2/2024|2024-06-01|1/2/25|March 2, 2025|2 March 2025|3/14/2025', '3/14/2025|March 2, 2025|2 March 2025|1/2/25|2024-06-01|1/2/2024|12/31/2023|'],
  ['text', 'a|A|a|A|B|b', 'a|A|a|A|B|b', 'B|b|a|A|a|A'],
  ['text', 'x|x|x|w|x', 'w|x|x|x|x', 'x|x|x|x|w'],
  ['text', ' b|a| |c', ' |a| b|c', 'c| b|a| '],
  [undefined, '10|9||100|-3', '|-3|9|10|100', '100|10|9|-3|'],
  [undefined, '3/14/2025|1/2/2024||12/31/2023', '|12/31/2023|1/2/2024|3/14/2025', '3/14/2025|1/2/2024|12/31/2023|'],
  [undefined, '9||100', '|9|100', '100|9|'],
  ['text', 'e|é|ê|E|É|eb|ea|éa', 'e|E|é|É|ê|ea|éa|eb', 'eb|éa|ea|ê|é|É|e|E'],
  ['text', 'a10|a9|a1|A2', 'a1|a10|A2|a9', 'a9|A2|a10|a1'],
] as const;

test('rows_are_ordered_as_in_word', () => {
  for (const [type, given, ascending, descending] of SORTED_BY_WORD) {
    const values = given.split('|').map((value) => value.trim());
    for (const [direction, expected] of [['ascending', ascending], ['descending', descending]] as const) {
      expect([type, direction, sorted(values, { type, direction }, 'en')]).toEqual([type, direction, expected.split('|').map((value) => value.trim())]);
    }
  }
  const rows = [['x', '2'], ['y', '1'], ['x', '10'], ['', '5'], ['y', '3'], ['x', ''], ['X', '7']];
  const keys = (way: 'ascending' | 'descending') => [{ column: 0, direction: 'ascending', type: 'text' }, { column: 1, direction: way, type: 'number' }] as const;
  expect(sortRows(rows, keys('ascending'), 'en')).toEqual([3, 5, 0, 6, 2, 1, 4]);
  expect(sortRows(rows, keys('descending'), 'en')).toEqual([3, 2, 6, 0, 5, 4, 1]);
});

test('dates_beside_a_word_are_not_ordered_by_their_letters', () => {
  for (const dates of [['3/14/2025', 'soon', '', '1/2/2024'], ['2 March 2025', 'May 2024', '?'], ['13/2/2025', '2/13/2025'], ['3/14/2025', '2024-06-01', 'soon']]) {
    expect([dates, sorted(dates, {}, 'en')]).toEqual([dates, 'not-a-date']);
  }
  for (const [given, expected] of [
    [['later', 'May 2024', 'call back'], ['call back', 'later', 'May 2024']], [['soon', 'May 2024'], ['May 2024', 'soon']],
    [['2025.1.10', '2025.1.2', '2025.1.0'], ['2025.1.0', '2025.1.2', '2025.1.10']], [['2025-01-10', 'soon', '2024-12-31'], ['2024-12-31', '2025-01-10', 'soon']],
  ] as const) expect(sorted([...given], {}, 'en')).toEqual([...expected]);
  for (const dates of [['14.03.2025', 'bald', '2.01.2024'], ['٣/٢/٢٠٢٥', '؟', '٢/٤/٢٠٢٥']]) expect([dates, sorted(dates, {}, 'de')]).toEqual([dates, 'not-a-date']);
});

test('later_columns_order_equal_rows_and_the_rest_keep_their_order', () => {
  const rows = [['b', '1', 'x'], ['a', '2', 'x'], ['b', '3', 'x'], ['a', '2', 'y']];
  expect(sortRows(rows, [{ column: 0, direction: 'ascending' }, { column: 1, direction: 'descending', type: 'number' }], 'pl')).toEqual([1, 3, 2, 0]);
});

test('dates_are_read_as_in_the_language', () => {
  expect(sorted(['March 2, 2025', 'Feb 14, 2025', '1 January 2025', 'May 2024'], {}, 'en')).toEqual(['May 2024', '1 January 2025', 'Feb 14, 2025', 'March 2, 2025']);
  expect(sorted(['2. März 2025', '14. Februar 2025', 'Dezember 2024'], {}, 'de')).toEqual(['Dezember 2024', '14. Februar 2025', '2. März 2025']);
  const slashed = ['3/2/2025', '2/4/2025'];
  expect(sorted(slashed, {}, 'en')).toEqual(['2/4/2025', '3/2/2025']);
  expect(sorted(slashed, {}, 'fr')).toEqual(['3/2/2025', '2/4/2025']);
  // Only one order fits every value.
  expect(sorted(['3/2/2025', '2/4/2025', '31/1/2025'], {}, 'en')).toEqual(['31/1/2025', '3/2/2025', '2/4/2025']);
  expect(sorted(['3/14/2025', '31/1/2025'], { type: 'date' }, 'en')).toBe('not-a-date');
  expect(sorted(['2/4/2025', '2.03.2025'], {}, 'en')).toEqual(['2/4/2025', '2.03.2025']);
});
