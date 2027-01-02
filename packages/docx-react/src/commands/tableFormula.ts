import type { TFunction, TranslationKey } from '@betteroffice/docx-i18n';
import type { DocxCommandResult } from './types';

const REASONS: Readonly<Record<string, TranslationKey>> = {
  'no-formulas': 'table.formula.reasons.noFormulas',
  'single-cell-required': 'table.formula.reasons.singleCell',
  'formula-choice-required': 'table.formula.reasons.chooseFormula',
  'formula-locked': 'table.formula.reasons.locked',
  'formula-ambiguous-number': 'table.formula.reasons.ambiguousNumber',
  'formula-syntax': 'table.formula.reasons.syntax',
  'formula-unknown-function': 'table.formula.reasons.unknownFunction',
  'formula-argument-count': 'table.formula.reasons.argumentCount',
  'formula-picture': 'table.formula.reasons.picture',
  'formula-unsupported': 'table.formula.reasons.unsupported',
  'formula-missing-cell': 'table.formula.reasons.missingCell',
  'formula-no-cells': 'table.formula.reasons.noCells',
  'formula-cycle': 'table.formula.reasons.cycle',
  'formula-too-complex': 'table.formula.reasons.tooComplex',
  'formula-inexact': 'table.formula.reasons.inexact',
  'unsupported-suggesting': 'commands.reasons.suggestingUnsupported',
  'invalid-cell-target': 'commands.reasons.unsupportedSelection',
  'invalid-selection': 'commands.reasons.unsupportedSelection',
  'read-only': 'commands.reasons.readOnly',
};

/** Why the document refused a formula, in words: the worker names its reason with a code. */
export function formulaRefusal(
  { code, message }: Extract<DocxCommandResult, { ok: false }>['failure'],
  t: TFunction
): string {
  const reason = REASONS[message] ?? (code === 'target-changed' ? 'commands.reasons.targetChanged'
    : code === 'command-failed' && 'commands.reasons.commandFailed');
  return reason ? t(reason) : message;
}

/** What a cell shows instead of a result, in the language of the editor. */
export const formulaErrors = (t: (key: TranslationKey) => string) => ({
  'missing-cell': t('table.formula.errors.missingCell'),
  'no-cells': t('table.formula.errors.noCells'),
  cycle: t('table.formula.errors.cycle'),
  'divide-by-zero': t('table.formula.errors.divideByZero'),
  'not-a-number': t('table.formula.errors.notANumber'),
  'too-large': t('table.formula.errors.tooLarge'),
});
