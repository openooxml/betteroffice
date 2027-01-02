import { expect, test } from 'bun:test';
import { readTableNumber, writtenOtherwise } from './tableNumber';

const read = (text: string, language: string, mixed = false, near?: number) => {
  const number = readTableNumber(text, language, mixed, near);
  return typeof number === 'object' && number ? number.value : number;
};
const expectRead = (cases: readonly (readonly [string, string, number | string | null])[]) => {
  for (const [language, text, value] of cases) expect([language, text, read(text, language)]).toEqual([language, text, value]);
};

test('separators_follow_the_language', () => {
  expectRead([
    ['pl', '1 234,56', 1234.56], ['pl', '1\u00a0234,50 zł', 1234.5], ['pl', '1.234,50', 1234.5], ['pl', '1.234.567', 1234567], ['pl', '-2,5', -2.5],
    ['pl', '(3,00)', -3], ['pl', '12.5', 12.5], ['pl', '15%', 0.15], ['pl', '7 PLN', 7], ['pl', '1,234.56', 1234.56], ['pl', '1,250', 1.25],
    ['en', '1,234.56', 1234.56], ['en', '1,000', 1000], ['en', '1.234', 1.234], ['en', '12,5', 12.5], ['en', '1 200,50', 1200.5],
    ['de', '1.000', 1000], ['de', '0,125', 0.125], ['pt-BR', '1.234.567', 1234567], ['fr', '1\u202f234,5', 1234.5], ['ja', '1,000', 1000],
  ]);
  for (const text of ['', 'none', 'No. 5']) expect(read(text, 'pl')).toBeNull();
  expect([readTableNumber('1,50', 'pl', false), readTableNumber('7,5%', 'pl', false)]).toMatchObject([{ value: 1.5, decimals: 2, unit: null }, { value: 0.075, decimals: 3, unit: '%' }]);
});

test('a_number_that_may_be_a_thousand_or_a_fraction_is_ambiguous', () => {
  expectRead(([
    ['pl', '1.234'], ['pl', '0.125'], ['de', '1234.567'], ['en', '0,125'], ['en', '1234,567'],
    ['pl', '$12,500'], ['pl', '€ 1,250'], ['pl', '-$12,500'], ['pl', '($12,500)'], ['de', '€1,250'],
  ] as const).map(([language, text]) => [language, text, 'ambiguous-number'] as const));
  expectRead([['pl', '1,250 €', 1.25], ['pl', '$12,50', 12.5], ['pl', '€0,125', 0.125], ['pl', '$1,234.50', 1234.5], ['nl', '€ 1.250', 1250], ['en', '$12,500', 12500]]);
  expect([read('1,250', 'pl', true), read('1,250', 'en', true), read('1,25', 'pl', true)]).toEqual(['ambiguous-number', 'ambiguous-number', 1.25]);
  expect([read('1.234', 'pl', false, 1.234), read('1.234', 'pl', false, 1234), read('$1,250', 'pl', true, 1250)]).toEqual([1.234, 1234, 1250]);
});

test('what_starts_like_a_number_is_never_skipped_as_text', () => {
  expectRead([
    ['en', '-$1,250.50', -1250.5], ['en', '$-5', -5], ['en', '($3.00)', -3], ['en', 'R$ 5', 5], ['en', 'EUR 20', 20], ['en', '%20', 0.2],
    ...['$20.00 net', '3 pcs', '01.02.2025', '$1,00,0', '1,2,345', '1,25,00', '1.25.000', '$5 USD', '-$-5', '.5.5', '$1.2.3', '0,125.50']
      .map((text) => ['en', text, 'not-a-number'] as const),
  ]);
});

test('numbers_of_another_convention_are_recognized', () => {
  for (const [language, text, otherwise] of [
    ['pl', '1,234.56', true], ['pl', '1,234,567', true], ['pl', '12.5', true], ['pl', '1 234,56', false], ['pl', '1,234', false], ['pl', '1.234', false],
    ['en', '1.234,56', true], ['en', '1,234.56', false], ['en', 'text 1.234,56', false],
  ] as const) expect([language, text, writtenOtherwise(text, language)]).toEqual([language, text, otherwise]);
});

test('numbers_are_read_in_the_digits_and_groups_of_the_language', () => {
  expectRead([
    ['ar', '١٠', 10], ['ar', '١٬٢٣٤٫٥', 1234.5], ['ar', '١٢٬٣٤٥', 12345], ['ar', '\u200f-٥', -5], ['ar', '٪٣', 0.03], ['ar', '٤٪', 0.04],
    ['fa', '۹۹٫۵', 99.5], ['hi', '९९,९९९', 99999], ['hi', '१,२५,०००', 125000], ['hi', '12,34,567', 1234567],
    ['en', '1,25,000', 125000], ['en', '12,34,567.50', 1234567.5], ['pl', '1,25,000', 125000], ['de-CH', '1’234', 1234], ['de-CH', "1'234'567", 1234567],
  ]);
});

test('a_fraction_needs_no_whole_part', () => {
  expectRead([['en', '.5', 0.5], ['en', '-.5', -0.5], ['pl', ',5', 0.5], ['en', '$.25', 0.25]]);
});

test('the_unit_of_a_number_is_named_alike', () => {
  for (const [text, unit] of [['7 PLN', 'zł'], ['7 zł', 'zł'], ['$5', '$'], ['5 eur', 'EUR'], ['5%', '%'], ['5', null]] as const) {
    expect([text, readTableNumber(text, 'pl', false)]).toMatchObject([text, { unit }]);
  }
});
