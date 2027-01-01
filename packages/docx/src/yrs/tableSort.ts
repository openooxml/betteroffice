import { compareTableNumbers, latinDigits, readTableNumber, writtenOtherwise } from './tableNumber';

/** Order of table rows by one column; without `type` the values decide between date, number and text. */
export interface DocxTableSortKey {
  /** Zero-based column. */
  column: number;
  direction: 'ascending' | 'descending';
  type?: 'text' | 'number' | 'date';
}

const ROMAN = ['i', 'ii', 'iii', 'iv', 'v', 'vi', 'vii', 'viii', 'ix', 'x', 'xi', 'xii'];

interface DateWords {
  months: ReadonlyMap<string, number>;
  /** `3/14/2025`, as in American English. */
  monthFirst: boolean;
}

const DATE_WORDS = new Map<string, DateWords>();

/** Month names of `language` and English, alone and beside a day, long and short, and Roman numerals. */
function dateWords(language: string): DateWords {
  let words = DATE_WORDS.get(language);
  if (!words) {
    const months = new Map(ROMAN.map((name, month) => [name, month]));
    for (const locale of ['en', language]) for (const length of ['long', 'short'] as const) for (const day of [undefined, 'numeric'] as const) {
      const format = new Intl.DateTimeFormat([locale, 'en'], { month: length, day, timeZone: 'UTC', numberingSystem: 'latn', calendar: 'gregory' });
      for (let month = 0; month < 12; month += 1) {
        const name = format.formatToParts(Date.UTC(2025, month, 1)).find((part) => part.type === 'month')!.value;
        months.set(name.replace(/\.$/, '').toLowerCase(), month);
      }
    }
    const order = new Intl.DateTimeFormat([language, 'en']).formatToParts(0).map((part) => part.type);
    words = { months, monthFirst: order.indexOf('month') < order.indexOf('day') && order.indexOf('day') < order.indexOf('year') };
    DATE_WORDS.set(language, words);
  }
  return words;
}

/** As in Word, a year of two digits is one from 1930 to 2029. */
const fullYear = (year: string) => Number(year) + (year.length > 2 ? 0 : Number(year) < 30 ? 2000 : 1900);

const DATE = new RegExp(String.raw`^(?:(?<one>\d{1,2})(?<gap>[.\-/])(?<two>\d{1,2})\k<gap>(?<end>\d{4}|\d{2})|` +
  String.raw`(?<iso>\d{4})(?<isoGap>[.\-/])(?<isoMonth>\d{1,2})\k<isoGap>(?<isoDay>\d{1,2})|` +
  String.raw`(?:(?<day>\d{1,2})\.? )?(?<name>\p{L}+)\.? (?:(?<later>\d{1,2}),? )?(?<year>\d{4}))` +
  String.raw`(?: ?r\.?)?(?:,? (?:godz\. ?)?(?<hours>\d{1,2})[:.](?<minutes>\d{2}))?$`, 'iu');

/**
 * Milliseconds of a date: `2.03.2025`, `2.03.25`, `2025-03-02`, `2 March 2025`, `March 2, 2025` or `III 2025`,
 * with or without a time. `monthFirst` reads `3/2/25` as March 2; with dots the day always comes first.
 */
export function readTableDate(text: string, language: string, monthFirst = dateWords(language).monthFirst): number | null {
  const found = DATE.exec(latinDigits(text).replace(/\s+/g, ' ').trim())?.groups;
  if (!found) return null;
  const { one, gap, two, end, iso, isoMonth, isoDay, day, name, later, year, hours = 0, minutes = 0 } = found;
  if (day !== undefined && later !== undefined) return null;
  const swapped = monthFirst && gap !== '.';
  const at = [
    fullYear((end ?? iso ?? year)!),
    name === undefined ? Number((swapped ? one : two) ?? isoMonth) - 1 : dateWords(language).months.get(name.toLowerCase()) ?? -1,
    Number((swapped ? two : one) ?? isoDay ?? day ?? later ?? 1), Number(hours), Number(minutes),
  ] as const;
  const date = new Date(Date.UTC(...at));
  return [date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate(), date.getUTCHours(), date.getUTCMinutes()]
    .every((part, index) => part === at[index]) ? date.getTime() : null;
}

/** The dates of a column, or `null` when one of its values is none. The other order of day and month is tried when that of `language` does not fit. */
function readDates(texts: readonly string[], language: string): (number | null)[] | null {
  const { monthFirst } = dateWords(language);
  for (const order of [monthFirst, !monthFirst]) {
    const dates = texts.map((text) => readTableDate(text, language, order));
    if (dates.every((date, index) => date !== null || !texts[index])) return dates;
  }
  return null;
}

/**
 * Whether more than half of the values are dates with all digits of the year, which their letters would put in another
 * order. A section number such as `1.2.10` is none, and dates and versions that begin with the year, such as
 * `2025.1.10`, are in order as text too.
 */
function mostlyDates(texts: readonly string[], language: string): boolean {
  const values = texts.filter(Boolean);
  const dates = values.filter((text) => /\p{Nd}{4}/u.test(text) && [true, false].some((order) => readTableDate(text, language, order) !== null));
  return dates.length * 2 > values.length && !dates.every((text) => /^\p{Nd}{4}/u.test(text));
}

/** Compares two rows by index, or the reason the values of a column cannot be compared so. */
function comparer(
  texts: readonly string[], { direction, type }: DocxTableSortKey, language: string,
): ((a: number, b: number) => number) | string {
  const sign = direction === 'ascending' ? 1 : -1;
  // As in Word, an empty cell is less than every value.
  const ordered = (compare: (a: number, b: number) => number) => (a: number, b: number) =>
    sign * (texts[a] && texts[b] ? compare(a, b) : Number(!!texts[a]) - Number(!!texts[b]));
  if (type === 'date' || !type) {
    // `1.2.10` is a date too, unless a value beside it, such as `1.2.3`, is none.
    const dates = readDates(texts, language);
    if (dates) return ordered((a, b) => dates[a]! - dates[b]!);
    if (type || mostlyDates(texts, language)) return 'not-a-date';
  }
  const mixed = texts.some((text) => writtenOtherwise(text, language));
  const read = texts.map((text) => readTableNumber(text, language, mixed));
  const numbers = read.map((number) => typeof number === 'string' ? null : number);
  const ambiguous = read.includes('ambiguous-number');
  if (type === 'number' || (!type && (ambiguous || numbers.some(Boolean)))) {
    if (ambiguous) return 'ambiguous-number';
    if (texts.some((text, index) => text && !numbers[index])) return 'not-a-number';
    const units = new Set(numbers.flatMap((number) => number ? [number.unit] : []));
    return units.size > 1 ? 'mixed-units' : ordered((a, b) => compareTableNumbers(numbers[a]!, numbers[b]!));
  }
  const collator = new Intl.Collator([language, 'en'], { numeric: type === undefined, sensitivity: 'accent' });
  return ordered((a, b) => collator.compare(texts[a]!, texts[b]!));
}

/** The new order of `rows`, blanks before every value and equal rows as they were, or the reason it cannot be told. */
export function sortRows(rows: readonly (readonly string[])[], keys: readonly DocxTableSortKey[], language: string): number[] | string {
  const compares: ((a: number, b: number) => number)[] = [];
  for (const key of keys) {
    const compare = comparer(rows.map((row) => row[key.column]!), key, language);
    if (typeof compare === 'string') return compare;
    compares.push(compare);
  }
  return rows.map((_, index) => index).sort((a, b) =>
    compares.reduce((order, compare) => order || compare(a, b), 0));
}
