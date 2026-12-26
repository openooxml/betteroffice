/**
 * Locale-free translation helpers.
 *
 * @packageDocumentation
 * @example
 * ```ts
 * import { createT, deepMerge } from '@betteroffice/pptx-i18n/runtime';
 * import en from '@betteroffice/pptx-i18n/en';
 * import type { LocaleStrings } from '@betteroffice/pptx-i18n';
 *
 * const overrides = { toolbar: { save: 'Save presentation' } };
 * const t = createT(deepMerge(en, overrides) as LocaleStrings);
 * t('toolbar.save');
 * ```
 */
import type { LocaleStrings, TFunction, TranslationKey } from './index';
import { createT as createSharedT, deepMerge as mergeDeep } from '@betteroffice/shared/i18n/runtime';

export type { TFunction };

export function deepMerge(
  base: Record<string, unknown>,
  override: Record<string, unknown> | undefined
): Record<string, unknown> {
  return mergeDeep(base, override);
}

export function createT(strings: LocaleStrings, lang = 'en'): TFunction {
  return createSharedT<TranslationKey>(strings, lang);
}
