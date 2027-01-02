/**
 * Locale-free runtime helpers for @betteroffice/docx-i18n.
 *
 * `createT` and `deepMerge` never touch locale data, but they used to live in
 * the package root, next to the twenty shipped dictionaries. A host that loads
 * the published ESM over HTTP without a bundler (no tree-shaking) therefore had
 * to download every locale to get them. This entry carries the helpers and
 * nothing else; the root keeps re-exporting them, so existing imports are
 * unaffected.
 *
 * ```ts
 * import { createT, deepMerge } from '@betteroffice/docx-i18n/runtime';
 * import { en } from '@betteroffice/docx-i18n/en';
 * import type { LocaleStrings } from '@betteroffice/docx-i18n';
 * const overrides = { formattingBar: { bold: 'Bold text' } };
 * const t = createT(deepMerge(en, overrides) as LocaleStrings, 'en');
 * ```
 *
 * @packageDocumentation
 * @public
 */

import type { LocaleStrings, TranslationKey } from './index';
import { createT as createSharedT, deepMerge as mergeDeep } from '@betteroffice/shared/i18n/runtime';

/**
 * Deep-merge a partial locale over a base locale. Null leaves in the
 * override are treated as "not translated" and fall back to the base.
 * Adapters call this once when the `i18n` prop changes, then hand the
 * result to {@link createT}.
 *
 * @public
 */
export function deepMerge(
  base: Record<string, unknown>,
  override: Record<string, unknown> | undefined
): Record<string, unknown> {
  return mergeDeep(base, override);
}

/**
 * The signature of `t()`: look up a translation by dot-notation key,
 * interpolate `{vars}`, and resolve ICU plurals.
 *
 * @public
 */
export type TFunction = (key: TranslationKey, vars?: Record<string, string | number>) => string;

/**
 * Build a typed `t(key, vars?)` function from a merged locale.
 *
 * - **Lookup**: dot-notation paths against the locale tree
 *   (`'toolbar.bold'`, `'dialogs.findReplace.matchCount'`).
 * - **Interpolation**: `{name}` placeholders read from `vars`.
 * - **Plurals**: ICU `{count, plural, =0 {none} one {# item} other {# items}}`
 *   with `Intl.PluralRules` for CLDR categories and `=N` for exact matches.
 * - **Fallback**: missing keys return the key string itself, useful for
 *   spotting un-translated UI in development.
 *
 * The React editor wraps this for its components; use it directly when
 * building a host that does not use React (server-rendered docs, CLI, etc.).
 *
 * @example
 * ```ts
 * import { deepMerge, createT, en, de } from '@betteroffice/docx-i18n';
 * const merged = deepMerge(en, de) as LocaleStrings;
 * const t = createT(merged, 'de');
 * t('toolbar.bold');                          // → 'Fett'
 * t('dialogs.findReplace.matchCount', { current: 3, total: 15 });
 * ```
 *
 * @public
 */
export function createT(strings: LocaleStrings, lang = 'en'): TFunction {
  return createSharedT<TranslationKey>(strings, lang);
}
