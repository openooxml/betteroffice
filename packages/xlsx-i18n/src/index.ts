/**
 * Shared locale data, types, and runtime helpers for @betteroffice/xlsx-react.
 *
 * @packageDocumentation
 * @public
 */

import enJson from '../en.json';
import arJson from '../ar.json';
import daJson from '../da.json';
import deJson from '../de.json';
import esJson from '../es.json';
import frJson from '../fr.json';
import heJson from '../he.json';
import hiJson from '../hi.json';
import idJson from '../id.json';
import itJson from '../it.json';
import jaJson from '../ja.json';
import koJson from '../ko.json';
import nlJson from '../nl.json';
import plJson from '../pl.json';
import ptBRJson from '../pt-BR.json';
import ruJson from '../ru.json';
import trJson from '../tr.json';
import ukJson from '../uk.json';
import viJson from '../vi.json';
import zhCNJson from '../zh-CN.json';
import zhTWJson from '../zh-TW.json';

/** A constant of its own: the built types then spell the texts out instead of including the JSON file. */
const english = enJson;
type EnglishStrings = typeof english;
/** A complete translation. No text joins these types in a patch release: `failedToSave` is only in the locale files so far. */
export type LocaleStrings = Omit<EnglishStrings, 'editor'> & { editor: Omit<EnglishStrings['editor'], 'failedToSave'> };
export type LocaleCode =
  | 'en'
  | 'ar'
  | 'da'
  | 'de'
  | 'es'
  | 'fr'
  | 'he'
  | 'hi'
  | 'id'
  | 'it'
  | 'ja'
  | 'ko'
  | 'nl'
  | 'pl'
  | 'pt-BR'
  | 'ru'
  | 'tr'
  | 'uk'
  | 'vi'
  | 'zh-CN'
  | 'zh-TW';

export const en: LocaleStrings = english;
export const ar: PartialLocaleStrings = arJson;
export const da: PartialLocaleStrings = daJson;
export const de: PartialLocaleStrings = deJson;
export const es: PartialLocaleStrings = esJson;
export const fr: PartialLocaleStrings = frJson;
export const he: PartialLocaleStrings = heJson;
export const hi: PartialLocaleStrings = hiJson;
export const id: PartialLocaleStrings = idJson;
export const it: PartialLocaleStrings = itJson;
export const ja: PartialLocaleStrings = jaJson;
export const ko: PartialLocaleStrings = koJson;
export const nl: PartialLocaleStrings = nlJson;
export const pl: PartialLocaleStrings = plJson;
export const ptBR: PartialLocaleStrings = ptBRJson;
export const ru: PartialLocaleStrings = ruJson;
export const tr: PartialLocaleStrings = trJson;
export const uk: PartialLocaleStrings = ukJson;
export const vi: PartialLocaleStrings = viJson;
export const zhCN: PartialLocaleStrings = zhCNJson;
export const zhTW: PartialLocaleStrings = zhTWJson;

export const locales: Record<LocaleCode, PartialLocaleStrings> = {
  en,
  ar,
  da,
  de,
  es,
  fr,
  he,
  hi,
  id,
  it,
  ja,
  ko,
  nl,
  pl,
  'pt-BR': ptBR,
  ru,
  tr,
  uk,
  vi,
  'zh-CN': zhCN,
  'zh-TW': zhTW,
};

export type DeepPartial<T> = {
  [K in keyof T]?: T[K] extends object ? DeepPartial<T[K]> : T[K] | null;
};

export type PartialLocaleStrings = DeepPartial<LocaleStrings> & {
  _lang?: LocaleCode | (string & {});
};

export type Translations = PartialLocaleStrings;

type DotPath<T, Prefix extends string = ''> = {
  [K in keyof T & string]: T[K] extends Record<string, unknown>
    ? DotPath<T[K], `${Prefix}${K}.`>
    : `${Prefix}${K}`;
}[keyof T & string];

export type TranslationKey = DotPath<LocaleStrings>;

// The locale-free helpers live in their own entry so a host that loads the
// published dist over HTTP (no bundler, no tree-shaking) can use them without
// pulling every dictionary. Re-exported here for compatibility.
export { createT, deepMerge } from './runtime';
export type { TFunction } from './runtime';
