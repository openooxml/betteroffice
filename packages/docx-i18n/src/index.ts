/**
 * Locale data, types, and runtime helpers for the @betteroffice/docx-react
 * editor.
 *
 * Import everything from the package root. `sideEffects: false` lets
 * consumer bundlers tree-shake unused locales.
 *
 * ```ts
 * import {
 *   en, de, pl, tr, he, ptBR, zhCN,    // typed locale data
 *   locales,                            // record keyed by BCP-47 tag
 *   deepMerge, createT,                 // build a t() for custom hosts
 *   type LocaleStrings,                 // shape of `en` (source of truth)
 *   type Translations,                  // shape of a community partial
 *   type TranslationKey,                // every valid `t()` key
 *   type LocaleCode,                    // 'en' | 'de' | 'pt-BR' | ...
 * } from '@betteroffice/docx-i18n';
 * ```
 *
 * The React editor wraps `createT` in its own bindings (`LocaleProvider`
 * and the `i18n` prop); use those for app code. Reach for `createT`
 * directly when building a host that does not use React.
 *
 * @packageDocumentation
 * @public
 */

// ─── GENERATED START — `bun run i18n:codegen` ───
// DO NOT EDIT — this block is rewritten from the on-disk
// `packages/docx-i18n/*.json` filenames whenever `bun run i18n:codegen`
// runs (and `bun run i18n:new <lang>` runs it automatically).
// `bun run i18n:validate` fails CI if hand-edits drift from the
// JSON files. Edit the JSON, not this block.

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

/**
 * Full locale string set, auto-derived from `en.json` (the source of truth).
 * Every other locale is a `PartialLocaleStrings` against this shape.
 *
 * @public
 */
export type LocaleStrings = typeof en;

/**
 * Every locale code shipped from this package. Pass to `locales[code]`
 * for runtime lookup; assign to `_lang` to drive `Intl.PluralRules`.
 *
 * Custom codes are accepted at runtime ({@link PartialLocaleStrings._lang}
 * widens to any string), but the shipped union is the IDE-completion list.
 *
 * @public
 */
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

/** English (`en`) — the source of truth, 100% covered. @public */
export const en = enJson;

/** Arabic (`ar`). Community-maintained; null leaves fall back to English. @public */
export const ar: PartialLocaleStrings = arJson;

/** Danish (`da`). Community-maintained; null leaves fall back to English. @public */
export const da: PartialLocaleStrings = daJson;

/** German (`de`). Community-maintained; null leaves fall back to English. @public */
export const de: PartialLocaleStrings = deJson;

/** Spanish (`es`). Community-maintained; null leaves fall back to English. @public */
export const es: PartialLocaleStrings = esJson;

/** French (`fr`). Community-maintained; null leaves fall back to English. @public */
export const fr: PartialLocaleStrings = frJson;

/** Hebrew (`he`). Community-maintained; null leaves fall back to English. @public */
export const he: PartialLocaleStrings = heJson;

/** Hindi (`hi`). Community-maintained; null leaves fall back to English. @public */
export const hi: PartialLocaleStrings = hiJson;

/** Indonesian (`id`). Community-maintained; null leaves fall back to English. @public */
export const id: PartialLocaleStrings = idJson;

/** Italian (`it`). Community-maintained; null leaves fall back to English. @public */
export const it: PartialLocaleStrings = itJson;

/** Japanese (`ja`). Community-maintained; null leaves fall back to English. @public */
export const ja: PartialLocaleStrings = jaJson;

/** Korean (`ko`). Community-maintained; null leaves fall back to English. @public */
export const ko: PartialLocaleStrings = koJson;

/** Dutch (`nl`). Community-maintained; null leaves fall back to English. @public */
export const nl: PartialLocaleStrings = nlJson;

/** Polish (`pl`). Community-maintained; null leaves fall back to English. @public */
export const pl: PartialLocaleStrings = plJson;

/** Portuguese (Brazil) (`pt-BR`). Community-maintained; null leaves fall back to English. @public */
export const ptBR: PartialLocaleStrings = ptBRJson;

/** Russian (`ru`). Community-maintained; null leaves fall back to English. @public */
export const ru: PartialLocaleStrings = ruJson;

/** Turkish (`tr`). Community-maintained; null leaves fall back to English. @public */
export const tr: PartialLocaleStrings = trJson;

/** Ukrainian (`uk`). Community-maintained; null leaves fall back to English. @public */
export const uk: PartialLocaleStrings = ukJson;

/** Vietnamese (`vi`). Community-maintained; null leaves fall back to English. @public */
export const vi: PartialLocaleStrings = viJson;

/** Simplified Chinese (`zh-CN`). Community-maintained; null leaves fall back to English. @public */
export const zhCN: PartialLocaleStrings = zhCNJson;

/** Traditional Chinese (`zh-TW`). Community-maintained; null leaves fall back to English. @public */
export const zhTW: PartialLocaleStrings = zhTWJson;

/**
 * Every shipped locale, keyed by BCP-47 tag. Use for runtime locale
 * pickers and "look up the locale matching this user preference" code:
 *
 * ```ts
 * <DocxEditor i18n={locales[userLocale]} />
 * ```
 *
 * Importing `locales` defeats the per-locale tree-shake — the bundler
 * sees a static reference to every locale. If you only need one or two,
 * import them by name (`import { en, de } from '...'`) instead.
 *
 * @public
 */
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
// ─── GENERATED END ───

/**
 * Recursive Partial that allows `null` at leaves to signal "not yet
 * translated, fall back to English." Community translations use this shape;
 * `bun run i18n:fix` keeps every locale aligned to `en.json` with `null`
 * placeholders for missing keys.
 *
 * @public
 */
export type DeepPartial<T> = {
  [K in keyof T]?: T[K] extends object ? DeepPartial<T[K]> : T[K] | null;
};

/**
 * Partial locale strings — what consumers pass to the editor's `i18n` prop.
 * Missing keys fall back to English. Optional `_lang` carries the BCP-47
 * tag used by `Intl.PluralRules`; shipped codes autocomplete but custom
 * strings are accepted.
 *
 * @public
 */
export type PartialLocaleStrings = DeepPartial<LocaleStrings> & {
  // `string & {}` keeps the literal-union completions for `LocaleCode`
  // while still accepting arbitrary strings at runtime.
  _lang?: LocaleCode | (string & {});
};

/**
 * Alias for `PartialLocaleStrings`. Prefer this name when typing the
 * consumer-facing `i18n` prop or function parameter.
 *
 * @public
 */
export type Translations = PartialLocaleStrings;

type DotPath<T, Prefix extends string = ''> = {
  [K in keyof T & string]: T[K] extends Record<string, unknown>
    ? DotPath<T[K], `${Prefix}${K}.`>
    : `${Prefix}${K}`;
}[keyof T & string];

/**
 * Every valid dot-notation key into `LocaleStrings`, e.g. `'toolbar.bold'`
 * or `'dialogs.findReplace.matchCount'`. Pass to `t(key, vars?)` for
 * compile-time-checked translation lookup.
 *
 * @public
 */
export type TranslationKey = DotPath<LocaleStrings>;
// The locale-free helpers live in their own entry so a host that loads the
// published dist over HTTP (no bundler, no tree-shaking) can use them without
// pulling all twenty dictionaries. Re-exported here for compatibility.
export { createT, deepMerge } from './runtime';
export type { TFunction } from './runtime';
