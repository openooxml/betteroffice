import { createContext, useContext, useMemo } from 'react';
import type { ReactNode } from 'react';
import { createT, deepMerge } from '@betteroffice/docx-i18n/runtime';
import { en } from '@betteroffice/docx-i18n/en';
import type { LocaleStrings, TFunction, Translations } from '@betteroffice/docx-i18n';

const LocaleContext = createContext<LocaleStrings>(en);
const LangContext = createContext<string>('en');

export interface LocaleProviderProps {
  i18n?: Translations;
  children: ReactNode;
}

export function resolvedLocale(lang: unknown): string {
  if (typeof lang !== 'string') return 'en';
  try {
    return Intl.getCanonicalLocales(lang)[0] ?? 'en';
  } catch {
    return 'en';
  }
}

export function LocaleProvider({ i18n, children }: LocaleProviderProps) {
  const lang = resolvedLocale(i18n?._lang);
  const merged = useMemo(
    () => deepMerge(en as Record<string, unknown>, i18n as Record<string, unknown> | undefined),
    [i18n]
  );
  return (
    <LangContext.Provider value={lang}>
      <LocaleContext.Provider value={merged as LocaleStrings}>{children}</LocaleContext.Provider>
    </LangContext.Provider>
  );
}

export function useTranslation(): { t: TFunction; lang: string } {
  const strings = useContext(LocaleContext);
  const lang = useContext(LangContext);
  const t = useMemo(() => createT(strings, lang), [strings, lang]);
  return { t, lang };
}
