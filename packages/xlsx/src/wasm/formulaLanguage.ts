import type { OpenWorkbookOptions } from './loader';

/** The language formulas are shown in: conditions such as `">0,5"` are read in it too. */
export interface FormulaLanguageOptions extends OpenWorkbookOptions {
  formulaLocale?: string;
}
