import type { Viewport } from '@betteroffice/xlsx';

export type FormatConventions = NonNullable<Viewport['formatConventions']>;

export function formatConventions(locale?: string): FormatConventions | undefined {
  if (locale === undefined) return undefined;
  if (!Intl.NumberFormat.supportedLocalesOf(locale).length) throw new RangeError('Unsupported formatLocale');
  const parts = new Intl.NumberFormat(locale, { numberingSystem: 'latn', useGrouping: true }).formatToParts(1234567.89);
  const decimal = parts.find(part => part.type === 'decimal')?.value;
  const group = parts.find(part => part.type === 'group')?.value;
  if (!decimal || !group || decimal.length !== 1 || group.length !== 1 || decimal === group) {
    throw new RangeError('Unsupported formatLocale separators');
  }
  return decimal === '.' && group === ',' ? undefined : { decimal, group };
}
