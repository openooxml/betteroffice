/**
 * Locale-free runtime helpers for @betteroffice/xlsx-i18n.
 *
 * `createT` and `deepMerge` never touch locale data, but they live in the
 * package root next to every shipped dictionary, and the root entry imports all
 * of them statically. A host that loads the published ESM over HTTP without a
 * bundler (no tree-shaking) therefore has to download every locale to reach
 * them. This entry carries the helpers and nothing else; the root keeps
 * re-exporting them, so existing imports are unaffected.
 *
 * ```ts
 * import type { LocaleStrings } from '@betteroffice/xlsx-i18n';
 * import { createT, deepMerge } from '@betteroffice/xlsx-i18n/runtime';
 * import { en } from '@betteroffice/xlsx-i18n/en';
 * const overrides = { toolbar: { save: 'Save workbook' } };
 * const t = createT(deepMerge(en, overrides) as LocaleStrings, 'en');
 * t('toolbar.save');
 * ```
 *
 * @packageDocumentation
 * @public
 */

import type { LocaleStrings, TranslationKey } from './index';
import { createT as createSharedT, deepMerge as mergeDeep } from '@betteroffice/shared/i18n/runtime';

export function deepMerge(
  base: Record<string, unknown>,
  override: Record<string, unknown> | undefined
): Record<string, unknown> {
  return mergeDeep(base, override);
}

export type TFunction = (key: TranslationKey, vars?: Record<string, string | number>) => string;

export function createT(strings: LocaleStrings, lang = 'en'): TFunction {
  return createSharedT<TranslationKey>(strings, lang);
}
