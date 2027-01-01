import { expect, test } from 'bun:test';
import { formatConventions, inputConventions, writtenConventions } from './formatLocale';
import { sameViewport } from './worker/PeerlessWorkerPaintSource';

test('uses regional calendar fields even with US number separators', () => {
  expect(formatConventions()).toBeUndefined();
  expect(formatConventions('en-US')).toBeUndefined();
  expect(formatConventions('en')).toBeUndefined();
  for (const [locale, shortDate, february, sunday] of [
    ['de-DE', 'dd.mm.yyyy', 'Februar', 'Sonntag'],
    ['fr-FR', 'dd/mm/yyyy', 'février', 'dimanche'],
    ['de-CH', 'dd.mm.yyyy', 'Februar', 'Sonntag'],
    ['ja-JP', 'yyyy/mm/dd', '2月', '日曜日'],
  ]) {
    const dates = formatConventions(locale)?.dates;
    expect(dates?.language).toBe(locale.split('-')[0]);
    expect(dates?.shortDate).toBe(shortDate);
    expect(dates?.longDate).toContain('dddd');
    expect(dates?.longDate).toContain('yyyy');
    expect(dates?.time).toMatch(/^hh?:mm:ss$/);
    expect(dates?.months?.[1]).toBe(february);
    expect(dates?.weekdays?.[0]).toBe(sunday);
    expect(dates?.monthsShort).toHaveLength(12);
    expect(dates?.weekdaysShort).toHaveLength(7);
  }
});

test('keeps region patterns typeable and names spelled out', () => {
  const dates = (locale: string) => formatConventions(locale)?.dates;
  expect(dates('en-GB')).toEqual({ language: 'en', shortDate: 'dd/mm/yyyy', longDate: 'dddd, d mmmm yyyy', time: 'hh:mm:ss' });
  expect(dates('zh-CN')?.longDate).toBe('yyyy"年"m"月"d"日"dddd');
  expect(dates('ko-KR')?.shortDate).toBe('yyyy. m. d.');
  expect(dates('ko-KR')?.longDate).toMatch(/^yyyy"년 "(mmmm |m"월 ")d"일 "dddd$/);
  expect(dates('bg-BG')?.shortDate).toBe('d.mm.yyyy');
  expect(dates('lt-LT')?.monthsShort).toBeUndefined();
  for (const locale of ['sk-SK', 'sl-SI', 'cs-CZ', 'hr-HR']) expect(dates(locale)?.shortDate).toMatch(/^[dmy. ]+$/);
  expect(dates('pl-PL')?.months?.[11]).toBe('grudzień');
  expect(dates('pl-PL')?.monthsGenitive?.[11]).toBe('grudnia');
  for (const locale of ['de-DE', 'fr-FR', 'ja-JP', 'zh-CN']) expect(dates(locale)?.monthsGenitive).toBeUndefined();
  expect(dates('ar-EG')?.shortDate).not.toMatch(/[\u061c\u200e\u200f"]/);
});

test('adds the formula language only when it is not English', () => {
  expect(inputConventions()).toBeUndefined();
  expect(inputConventions(undefined, 'en-GB')).toBeUndefined();
  expect(inputConventions('nl-NL')).toEqual(formatConventions('nl-NL'));
  expect(inputConventions(undefined, 'nl')).toEqual({ decimal: '.', group: ',', formulaLocale: 'nl' });
  expect(inputConventions('de-DE', 'nl-NL-u-nu-latn')).toEqual({ ...formatConventions('de-DE')!, formulaLocale: 'nl-NL' });
  expect(() => inputConventions(undefined, 'nl_NL')).toThrow(RangeError);
  const conventions = inputConventions(undefined, 'nl')!;
  expect(writtenConventions(conventions, true)).toBe(conventions);
  expect(writtenConventions(conventions, false).formulaLocale).toBeUndefined();
});

test('distinguishes calendar changes with identical number separators', () => {
  const viewport = (locale: string) => ({
    x: 0, y: 0, width: 800, height: 600, formatConventions: formatConventions(locale),
  });
  const british = viewport('en-GB');
  const japanese = viewport('ja-JP');
  expect(sameViewport(british, structuredClone(british))).toBe(true);
  expect(sameViewport(british, japanese)).toBe(false);
  const renamed = structuredClone(japanese);
  renamed.formatConventions!.dates!.months![1] = 'Feb';
  expect(sameViewport(japanese, renamed)).toBe(false);
});
