export interface TableNumber {
  value: number;
  /** `%`, `zł` or another currency; the value of a percentage is already a fraction. */
  unit: string | null;
}

const UNIT = String.raw`(?:%|zł|pln|eur|usd|gbp|chf|\p{L}{0,3}\p{Sc})`;
const NUMBER = new RegExp(String.raw`^(?<open>\()?(?<sign>[+\-−]?) ?(?:(?<before>${UNIT}) ?(?<inner>[+\-−]?) ?)?` +
  String.raw`(?<whole>\d{1,3}(?<gap>[ .,])\d{3}(?:\k<gap>\d{3})*|\d{1,2}(?:,\d{2})+,\d{3}|\d+)(?:(?<mark>[.,])(?<fraction>\d+))?` +
  String.raw`(?<close>\))?(?: ?(?<after>${UNIT}))?$`, 'iu');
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

const MARKS = new Map<string, { decimal: string; group: string }>();

/** How `language` writes numbers with Latin digits; a space stands for any group mark other than a dot or a comma. */
function numberMarks(language: string) {
  let marks = MARKS.get(language);
  if (!marks) {
    const parts = new Intl.NumberFormat([language, 'en'], { numberingSystem: 'latn' }).formatToParts(1234567.8);
    const mark = (type: 'decimal' | 'group') => parts.find((part) => part.type === type)?.value;
    const group = mark('group');
    marks = { decimal: mark('decimal') === ',' ? ',' : '.', group: group === '.' || group === ',' ? group : ' ' };
    MARKS.set(language, marks);
  }
  return marks;
}

/** `text` with Latin digits, a missing whole part as 0 and its marks as `language` writes them with those digits. */
function plainNumber(text: string, language: string): string {
  const { decimal, group } = numberMarks(language);
  return latinDigits(text).replace(/[\u200e\u200f\u061c]/g, '').replace(/٫/g, decimal).replace(/٬/g, group).replace(/٪/g, '%')
    .replace(/(\d)['’](?=\d{3})/g, '$1 ').replace(/[\u00a0\u202f\t ]+/g, ' ').trim()
    .replace(/^([^\d.,]*)(?=[.,]\d)/, (before) => `${before}0`);
}

function numberParts(text: string, language: string) {
  const parts = NUMBER.exec(plainNumber(text, language))?.groups;
  // `1,25,000`, as in India, has commas only.
  return parts && { ...parts, gap: parts.gap ?? (/,\d\d,/.test(parts.whole ?? '') ? ',' : undefined) } as Partial<Record<string, string>>;
}

/** Whether `text` can only be a number of another convention than that of `language`, as `1,234.56`, `1,234,567` and `12.5` in Polish. */
export function writtenOtherwise(text: string, language: string): boolean {
  const { whole = '', gap, mark } = numberParts(text, language) ?? {};
  const { decimal } = numberMarks(language);
  return mark === undefined ? whole.length > 7 && gap === decimal : mark !== gap && mark !== decimal;
}

/**
 * The number a cell shows: thousands and fractions as in `language`, `( )` or a minus for a
 * negative one, and `%` or a currency on either side. Separators of another language are read
 * where they cannot be mistaken. `null` for text. What starts like a number and is none, such as
 * `3 pcs` or a date, is `not-a-number`. What may be a thousand or a fraction is `ambiguous-number`:
 * `1.234` in Polish, `$1,234` too, and `1,234` when `mixed` says that a cell beside it is
 * {@link writtenOtherwise}.
 */
export function readTableNumber(text: string, language: string, mixed: boolean): TableNumber | 'not-a-number' | 'ambiguous-number' | null {
  if (!STARTS_LIKE_A_NUMBER.test(plainNumber(text, language))) return null;
  const found = numberParts(text, language);
  if (!found) return 'not-a-number';
  const { decimal, group } = numberMarks(language);
  const { open, sign, before, inner, gap, mark, close, after } = found;
  let { whole = '', fraction = '' } = found;
  if (!!open !== !!close || (before && after) || (sign && inner)) return 'not-a-number';
  const grouped = gap !== undefined && gap !== ' ';
  const zero = whole.startsWith('0');
  // English puts the currency first, so `$1,250` may be a thousand where the comma is the decimal mark.
  const doubtful = mixed || (decimal === ',' && before !== undefined && before !== '%');
  if (grouped && whole.length <= 7 && mark === undefined) {
    if (gap === decimal && (zero || !doubtful)) [whole = '', fraction = ''] = whole.split(gap);
    else if (gap !== group || zero || mixed) return 'ambiguous-number';
  } else if ((grouped && zero) || (mark !== undefined && mark === gap)) return 'not-a-number';
  else if (mark !== undefined && mark !== decimal && fraction.length === 3) return 'ambiguous-number';
  const size = Number(`${whole.replace(/[ .,]/g, '')}.${fraction || '0'}`);
  const value = /[-−]/.test(`${sign}${inner ?? ''}`) !== !!open ? -size : size;
  const unit = before ?? after;
  if (unit === '%') return { value: value / 100, unit };
  return { value, unit: unit ? /^(?:zł|pln)$/i.test(unit) ? 'zł' : unit.toUpperCase() : null };
}
