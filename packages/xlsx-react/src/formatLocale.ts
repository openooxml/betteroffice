import { useMemo, useRef } from 'react';
import type { Viewport } from '@betteroffice/xlsx';

export type FormatConventions = NonNullable<Viewport['formatConventions']>;

function dateConventions(locale: string): FormatConventions['dates'] {
  const formatter = (options: Intl.DateTimeFormatOptions) =>
    new Intl.DateTimeFormat(locale, { ...options, timeZone: 'UTC', calendar: 'gregory', numberingSystem: 'latn' });
  const sample = Date.UTC(2001, 1, 3, 4, 5, 6);
  const pattern = (dateStyle: 'short' | 'full') => {
    const parts = formatter({ dateStyle }).formatToParts(sample);
    if (!['day', 'month', 'year'].every(type => parts.some(part => part.type === type))) return '';
    return parts.map(({ type, value }) => {
      const width = value.startsWith('0') ? 2 : 1;
      switch (type) {
        case 'day': return 'd'.repeat(width);
        case 'month': return 'm'.repeat(/^\d+$/.test(value) ? width : 4);
        case 'weekday': return 'dddd';
        case 'year': return 'yyyy';
        default: {
          const text = value.replace(/[\u061c\u200e\u200f]/g, '').replace(/\s/g, ' ');
          return /^[/.,\s-]*$/.test(text) ? text : '"' + text.replace(/"/g, '"\\""') + '"';
        }
      }
    }).join('');
  };
  const names = (field: 'month' | 'weekday', width: 'short' | 'long') => {
    const format = formatter({ [field]: width });
    const list = Array.from({ length: field === 'month' ? 12 : 7 }, (_, i) =>
      format.format(field === 'month' ? Date.UTC(2023, i, 1) : Date.UTC(2023, 0, i + 1)));
    return language !== 'en' && list.every(name => /\p{L}/u.test(name)) ? list : undefined;
  };
  const language = new Intl.Locale(locale).language;
  const months = names('month', 'long');
  const full = formatter({ dateStyle: 'full' });
  const genitive = months?.map((_, i) => full.formatToParts(Date.UTC(2023, i, 1)).find(part => part.type === 'month')!.value);
  const clock = formatter({ timeStyle: 'medium' }).formatToParts(sample);
  const dates = {
    language,
    shortDate: pattern('short').replace(/"[^"]*"$/, ''),
    longDate: pattern('full'),
    time: (clock.some(part => part.type === 'hour' && part.value.startsWith('0')) ? 'hh' : 'h') + ':mm:ss' +
      (clock.some(part => part.type === 'dayPeriod') ? ' AM/PM' : ''),
    months, monthsShort: names('month', 'short'),
    monthsGenitive: genitive?.some((name, i) => /\p{L}/u.test(name) && name !== months![i]) ? genitive : undefined,
    weekdays: names('weekday', 'long'), weekdaysShort: names('weekday', 'short'),
  };
  return dates.shortDate && dates.longDate ? dates : undefined;
}

/** The conventions of `formatLocale` with the formula language of `formulaLocale`, or undefined when both are the default. */
export function inputConventions(formatLocale?: string, formulaLocale?: string): FormatConventions | undefined {
  const conventions = formatConventions(formatLocale);
  if (formulaLocale === undefined) return conventions;
  const { baseName, language } = new Intl.Locale(formulaLocale);
  if (language === 'en') return conventions;
  return { ...conventions ?? { decimal: '.', group: ',' }, formulaLocale: baseName };
}

/**
 * `inputConventions` of an editor with `file` open. Once formulas had a language in that file, English is named as
 * well: the workbook reads conditions such as `">0,5"` in the last language it was told.
 */
export function useInputConventions(formatLocale?: string, formulaLocale?: string, file?: unknown): FormatConventions | undefined {
  const named = useRef<{ file: unknown } | null>(null);
  return useMemo(() => {
    const conventions = inputConventions(formatLocale, formulaLocale);
    if (conventions?.formulaLocale) named.current = { file };
    else if (named.current?.file !== file) named.current = null;
    else if (named.current) return { ...conventions ?? { decimal: '.', group: ',' }, formulaLocale: 'en' };
    return conventions;
  }, [formatLocale, formulaLocale, file]);
}

export function formatConventions(locale?: string): FormatConventions | undefined {
  if (locale === undefined) return undefined;
  if (!Intl.NumberFormat.supportedLocalesOf(locale).length) throw new RangeError('Unsupported formatLocale');
  const parts = new Intl.NumberFormat(locale, { numberingSystem: 'latn', useGrouping: true }).formatToParts(1234567.89);
  const decimal = parts.find(part => part.type === 'decimal')?.value;
  const group = parts.find(part => part.type === 'group')?.value;
  if (!decimal || !group || decimal.length !== 1 || group.length !== 1 || decimal === group) {
    throw new RangeError('Unsupported formatLocale separators');
  }
  const { language, region } = new Intl.Locale(locale).maximize();
  if (language === 'en' && region === 'US') return undefined;
  const dates = dateConventions(locale);
  if (dates) return { decimal, group, dates };
  return decimal === '.' && group === ',' ? undefined : { decimal, group };
}

/** Conventions to write an input with: a plugin that rewrote what was typed writes its formulas in English. */
export function writtenConventions(conventions: FormatConventions, asTyped: boolean): FormatConventions {
  return asTyped ? conventions : { ...conventions, formulaLocale: undefined };
}
