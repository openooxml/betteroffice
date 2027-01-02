import { numberMarks } from '../utils/numberMarks';

export interface TableNumber {
  value: number;
  /** The digits before and after the decimal mark, which `value` rounds when there are many. */
  digits: readonly [whole: string, fraction: string];
  /** How many digits are written after the decimal mark, closing zeros too; two more for a percentage, as in `value`. */
  decimals: number;
  /** `%`, `zł` or another currency; the value of a percentage is already a fraction. */
  unit: string | null;
}

const UNIT = String.raw`(?:%|zł|pln|eur|usd|gbp|chf|\p{L}{0,3}\p{Sc})`;
const NUMBER = new RegExp(String.raw`^(?<sign>[+\-−]?) ?(?:(?<before>${UNIT}) ?(?<inner>[+\-−]?) ?)?` +
  String.raw`(?<whole>\d{1,3}(?<gap>[ .,])\d{3}(?:\k<gap>\d{3})*|\d{1,2}(?:,\d{2})+,\d{3}|\d+)(?:(?<mark>[.,])(?<fraction>\d+))?` +
  String.raw`(?: ?(?<after>${UNIT}))?$`, 'iu');
const BRACKETS = new RegExp(String.raw`^(${UNIT}?) ?\(([^()]+)\) ?(${UNIT}?)$`, 'iu');
const STARTS_LIKE_A_NUMBER = new RegExp(String.raw`^[(+\-− ]*(?:${UNIT}[(+\-− ]*)?[.,]?\d`, 'iu');

/** `text` with the decimal digits of any script as Latin ones. */
export function latinDigits(text: string): string {
  return text.replace(/\p{Nd}/gu, (digit) => {
    const code = digit.codePointAt(0)!;
    // The zero of a script ends in 0 or, where no digit does, in 6.
    const zero = /\p{Nd}/u.test(String.fromCodePoint(code & ~15)) ? 0 : 6;
    return code > 0xffff ? digit : String((code & 15) - zero);
  });
}

/** `text` with Latin digits, a missing whole part as 0 and its marks as `language` writes them with those digits. */
function plainNumber(text: string, language: string): string {
  const { decimal, group } = numberMarks(language);
  return latinDigits(text).replace(/[\u200e\u200f\u061c]/g, '').replace(/٫/g, decimal).replace(/٬/g, group).replace(/٪/g, '%')
    .replace(/(\d)['’](?=\d{3})/g, '$1 ').replace(/[\u00a0\u202f\t ]+/g, ' ').trim()
    .replace(/^([^\d.,]*)(?=[.,]\d)/, (before) => `${before}0`);
}

function numberParts(text: string, language: string) {
  const plain = plainNumber(text, language);
  const [, before, inside, after] = BRACKETS.exec(plain) ?? [];
  const bracketed = inside !== undefined;
  const found = NUMBER.exec(bracketed ? `${before} ${inside.trim()} ${after}`.trim() : plain)?.groups;
  // `1,25,000`, as in India, has commas only.
  const gap = found?.gap ?? (/,\d\d,/.test(found?.whole ?? '') ? ',' : undefined);
  return { bracketed, found: found && { ...found, gap } as Partial<Record<string, string>> };
}

/** Whether `text` can only be a number of another convention than that of `language`, as `1,234.56`, `1,234,567` and `12.5` in Polish. */
export function writtenOtherwise(text: string, language: string): boolean {
  const { whole = '', gap, mark } = numberParts(text, language).found ?? {};
  const { decimal } = numberMarks(language);
  return mark === undefined ? whole.length > 7 && gap === decimal : mark !== gap && mark !== decimal;
}

/**
 * The number a cell shows: thousands and fractions as in `language`, `( )` or a minus for a
 * negative one, and `%` or a currency on either side. Separators of another language are read
 * where they cannot be mistaken. `null` for text. What starts like a number and is none, such as
 * `3 pcs` or a date, is `not-a-number`. What may be a thousand or a fraction is `ambiguous-number`:
 * `1.234` in Polish, `$1,234` too, and `1,234` when `mixed` says that a cell beside it is
 * {@link writtenOtherwise}. So is a minus in brackets.
 * `near`, the value the text was made from, settles a thousand or a fraction.
 */
export function readTableNumber(
  text: string, language: string, mixed: boolean, near?: number
): TableNumber | 'not-a-number' | 'ambiguous-number' | null {
  if (!STARTS_LIKE_A_NUMBER.test(plainNumber(text, language))) return null;
  const { bracketed, found } = numberParts(text, language);
  if (!found) return 'not-a-number';
  const { decimal, group } = numberMarks(language);
  const { sign, before, inner, gap, mark, after } = found;
  let { whole = '', fraction = '' } = found;
  if ((before && after) || (sign && inner)) return 'not-a-number';
  if (bracketed && (sign || inner)) return 'ambiguous-number';
  const grouped = gap !== undefined && gap !== ' ';
  const zero = whole.startsWith('0');
  // English puts the currency first, so `$1,250` may be a thousand where the comma is the decimal mark.
  const doubtful = mixed || (decimal === ',' && before !== undefined && before !== '%');
  if (grouped && whole.length <= 7 && mark === undefined) {
    const [high = '', low = ''] = whole.split(gap);
    const off = (size: string) => Math.abs(Math.abs(near!) - Number(size));
    if (near === undefined ? gap === decimal && (zero || !doubtful) : off(`${high}.${low}`) < off(high + low)) [whole, fraction] = [high, low];
    else if (near === undefined && (gap !== group || zero || mixed)) return 'ambiguous-number';
  } else if ((grouped && zero) || (mark !== undefined && mark === gap)) return 'not-a-number';
  else if (near === undefined && mark !== undefined && mark !== decimal && fraction.length === 3) return 'ambiguous-number';
  let end = fraction.length;
  while (fraction[end - 1] === '0') end -= 1;
  const digits = [whole.replace(/[ .,]/g, '').replace(/^0+/, ''), fraction.slice(0, end)] as const;
  const size = Number(`${digits[0] || '0'}.${digits[1] || '0'}`);
  const value = bracketed || /[-−]/.test(`${sign}${inner ?? ''}`) ? -size : size;
  const unit = before ?? after;
  if (unit === '%') return { value: value / 100, digits, decimals: fraction.length + 2, unit };
  return { value, digits, decimals: fraction.length, unit: unit ? /^(?:zł|pln)$/i.test(unit) ? 'zł' : unit.toUpperCase() : null };
}

/** Whether a number has a minus, which `value` keeps where it rounds to zero. */
export const isBelowZero = ({ value }: TableNumber): boolean => value < 0 || Object.is(value, -0);

/** Compares two numbers of the same unit by all of their digits. */
export function compareTableNumbers(a: TableNumber, b: TableNumber): number {
  if (a.value !== b.value) return a.value < b.value ? -1 : 1;
  const [whole, fraction] = a.digits, [otherWhole, otherFraction] = b.digits;
  const order = whole.length - otherWhole.length || compareText(whole, otherWhole) || compareText(fraction, otherFraction);
  const [below, otherBelow] = [isBelowZero(a), isBelowZero(b)];
  // Too small for `value` to tell from zero; zero itself has no digits, with or without a minus.
  if (below !== otherBelow) return whole + fraction + otherWhole + otherFraction ? (below ? -1 : 1) : 0;
  return below ? -order : order;
}

const compareText = (a: string, b: string) => Number(a > b) - Number(a < b);
