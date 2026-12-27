import { expect, test } from 'bun:test';
import { readTableDate, sortRows, type DocxTableSortKey } from './tableSort';

const sorted = (values: string[], key: Partial<DocxTableSortKey> = {}, language = 'pl') => {
  const order = sortRows(values.map((value) => [value]), [{ column: 0, direction: 'ascending', ...key }], language);
  return typeof order === 'string' ? order : order.map((index) => values[index]);
};

test('text_follows_the_polish_alphabet_and_blanks_stay_last', () => {
  expect(sorted(['Żak', '', 'Łoś', 'Lis', 'ćma', 'Cis', 'Zorza'])).toEqual(['Cis', 'ćma', 'Lis', 'Łoś', 'Zorza', 'Żak', '']);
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
  const started = performance.now();
  expect(sorted([`0.${'0'.repeat(200_000)}1`, '2', '0'], {}, 'en')).toHaveLength(3);
  expect(performance.now() - started).toBeLessThan(2000);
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
    [['31.12.24', '', '31.12.23'], ['31.12.23', '31.12.24', '']],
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
