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

type AnyRecord = Record<string, unknown>;

function isRecord(v: unknown): v is AnyRecord {
  return v !== null && typeof v === 'object' && !Array.isArray(v);
}

export function deepMerge(base: AnyRecord, override: AnyRecord | undefined): AnyRecord {
  if (!override) return base;
  const result: AnyRecord = { ...base };
  for (const key of Object.keys(override)) {
    const overVal = override[key];
    if (overVal === null) continue;
    if (isRecord(base[key]) && isRecord(overVal)) {
      result[key] = deepMerge(base[key], overVal);
    } else if (overVal !== undefined) {
      result[key] = overVal;
    }
  }
  return result;
}

function lookupKey(obj: AnyRecord, path: string): string | undefined {
  let current: unknown = obj;
  for (const part of path.split('.')) {
    if (!isRecord(current)) return undefined;
    current = current[part];
  }
  return typeof current === 'string' ? current : undefined;
}

function parseBranches(branchStr: string): Record<string, string> {
  const parsed: Record<string, string> = {};
  const regex = /(=\d+|\w+)\s*\{([^}]*)\}/g;
  let match;
  while ((match = regex.exec(branchStr)) !== null) {
    parsed[match[1]] = match[2];
  }
  return parsed;
}

function formatMessage(
  template: string,
  vars?: Record<string, string | number>,
  lang?: string
): string {
  if (!vars) return template;

  const result = template.replace(
    /\{(\w+),\s*plural,((?:[^{}]|\{[^{}]*\})*)\}/g,
    (full, varName, branchStr) => {
      const count = Number(vars[varName]);
      if (isNaN(count)) return full;
      const parsed = parseBranches(branchStr);
      const exact = parsed[`=${count}`];
      if (exact !== undefined) return exact.replace(/#/g, String(count));
      let category: string;
      try {
        category = new Intl.PluralRules(lang || 'en').select(count);
      } catch {
        category = count === 1 ? 'one' : 'other';
      }
      const text = parsed[category] ?? parsed['other'] ?? '';
      return text.replace(/#/g, String(count));
    }
  );

  return result.replace(/\{(\w+)\}/g, (_, key) => {
    const val = vars[key];
    return val !== undefined ? String(val) : `{${key}}`;
  });
}

export type TFunction = (
  key: TranslationKey,
  vars?: Record<string, string | number>
) => string;

export function createT(strings: LocaleStrings, lang = 'en'): TFunction {
  return (key, vars) => {
    const value = lookupKey(strings as AnyRecord, key);
    return formatMessage(value ?? key, vars, lang);
  };
}
