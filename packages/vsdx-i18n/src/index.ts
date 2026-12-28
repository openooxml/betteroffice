import enJson from '../en.json';
import {
  createT as createSharedT,
  deepMerge as mergeLocale,
} from '@betteroffice/shared/i18n/runtime';

export type LocaleStrings = typeof en;
export type LocaleCode = 'en';
export const en = enJson;
export const locales: Record<LocaleCode, PartialLocaleStrings> = { en };

export type DeepPartial<T> = { [K in keyof T]?: T[K] extends object ? DeepPartial<T[K]> : T[K] | null };
export type PartialLocaleStrings = DeepPartial<LocaleStrings> & { _lang?: LocaleCode | (string & {}) };
export type Translations = PartialLocaleStrings;
type DotPath<T, Prefix extends string = ''> = { [K in keyof T & string]: T[K] extends Record<string, unknown> ? DotPath<T[K], `${Prefix}${K}.`> : `${Prefix}${K}` }[keyof T & string];
export type TranslationKey = DotPath<LocaleStrings>;
export function deepMerge(
  base: Record<string, unknown>,
  override: Record<string, unknown> | undefined
): Record<string, unknown> {
  return mergeLocale(base, override);
}
export type TFunction = (key: TranslationKey, vars?: Record<string, string | number>) => string;
export function createT(strings: LocaleStrings, lang = 'en'): TFunction {
  return createSharedT<TranslationKey>(strings, lang);
}
export type DiagnosticCategory = 'integrity' | 'fidelity';
export function diagnosticMessage(t: TFunction, category: DiagnosticCategory, code: string): string { const key = `diagnostics.${category}.${code}` as TranslationKey; const message = t(key); return message === key ? t('diagnostics.unknown', { category, code }) : message; }
