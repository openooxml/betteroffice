import type { TFunction, TranslationKey } from '@betteroffice/docx-i18n';
import type { DocxCommandResult, DocxTableAction, DocxTableValue } from './types';

export type TableSort = Extract<DocxTableAction, { type: 'sortTable' }>;
export type TableSortTarget = Pick<DocxTableValue, 'columnIndex' | 'columnCount' | 'selectedRowCount' | 'headerRow'>;

/** Sorts by the column at the cursor: the selected rows where there are several, else every row below the header. */
export function sortAtCursor(table: TableSortTarget | null | undefined, direction: TableSort['keys'][number]['direction']): TableSort {
  const { columnIndex = 0, selectedRowCount = 1, headerRow = true } = table ?? {};
  const selected = selectedRowCount > 1;
  return {
    type: 'sortTable',
    keys: [{ column: columnIndex, direction }],
    header: !selected && headerRow,
    rows: selected ? 'selected' : 'all',
  };
}

const REASONS: Readonly<Record<string, TranslationKey>> = {
  'merged-cells': 'commands.reasons.mergedCells',
  'pending-revisions': 'commands.reasons.pendingRevisions',
  'too-few-rows': 'commands.reasons.tooFewRows',
  'range-across-rows': 'commands.reasons.rangeAcrossRows',
  'not-a-number': 'commands.reasons.notANumber',
  'ambiguous-number': 'commands.reasons.ambiguousNumber',
  'not-a-date': 'commands.reasons.notADate',
  'mixed-units': 'commands.reasons.mixedUnits',
  'unsupported-suggesting': 'commands.reasons.suggestingUnsupported',
  'invalid-cell-target': 'commands.reasons.unsupportedSelection',
  'invalid-selection': 'commands.reasons.unsupportedSelection',
  'read-only': 'commands.reasons.readOnly',
};

/** Why the document refused a sort, in words: the worker names its reason with a code. */
export function sortRefusal(
  { code, message }: Extract<DocxCommandResult, { ok: false }>['failure'],
  t: TFunction
): string {
  const reason = REASONS[message] ?? (code === 'target-changed' ? 'commands.reasons.targetChanged'
    : code === 'command-failed' && 'commands.reasons.commandFailed');
  return reason ? t(reason) : message;
}
