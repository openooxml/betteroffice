import type { TFunction, TranslationKey } from '@betteroffice/docx-i18n';
import type { DocxCommandResult, DocxTableAction, DocxTableLook } from './types';

/** The style options of Word in two groups, rows and columns. Banding is on while its `no` flag is off. */
export const TABLE_STYLE_OPTIONS: readonly (readonly { part: keyof DocxTableLook; on: boolean; labelKey: TranslationKey }[])[] = [
  [
    { part: 'firstRow', on: true, labelKey: 'table.styleOptions.headerRow' },
    { part: 'lastRow', on: true, labelKey: 'table.styleOptions.totalRow' },
    { part: 'noHBand', on: false, labelKey: 'table.styleOptions.bandedRows' },
  ],
  [
    { part: 'firstColumn', on: true, labelKey: 'table.styleOptions.firstColumn' },
    { part: 'lastColumn', on: true, labelKey: 'table.styleOptions.lastColumn' },
    { part: 'noVBand', on: false, labelKey: 'table.styleOptions.bandedColumns' },
  ],
];

/** Word's built-in styles by the name that a file keeps in every language. */
const STYLE_NAMES: Readonly<Record<string, TranslationKey>> = {
  'Table Grid': 'table.styles.tableGrid',
  'Grid Table Light': 'table.styles.gridTableLight',
  'Plain Table 1': 'table.styles.plainTable1',
  'Plain Table 2': 'table.styles.plainTable2',
  'Plain Table 3': 'table.styles.plainTable3',
  'Plain Table 4': 'table.styles.plainTable4',
  'Grid Table 1 Light Accent 1': 'table.styles.gridTable1Light',
  'Grid Table 4 Accent 1': 'table.styles.gridTable4Accent1',
  'Grid Table 5 Dark Accent 1': 'table.styles.gridTable5Dark',
  'List Table 3 Accent 2': 'table.styles.listTable3Accent2',
  'List Table 4 Accent 3': 'table.styles.listTable4Accent3',
  'Grid Table 4 Accent 5': 'table.styles.gridTable4Accent5',
  'Grid Table 4 Accent 6': 'table.styles.gridTable4Accent6',
};

export function tableStyleLabel(name: string, t: TFunction): string {
  return STYLE_NAMES[name] ? t(STYLE_NAMES[name]) : name;
}

/** Whether `action` changes the style of the table or its style options. */
export function changesTableStyle(action: DocxTableAction): boolean {
  return typeof action === 'object' &&
    (action.type === 'applyTableStyle' || (action.type === 'tableProperties' && action.props.look !== undefined));
}

const REASONS: Readonly<Record<string, TranslationKey>> = {
  'unknown-table-style': 'commands.reasons.unknownTableStyle',
  'unsupported-suggesting': 'commands.reasons.suggestingUnsupported',
  'unsupported-collaboration': 'commands.reasons.tableStyleShared',
  'invalid-cell-target': 'commands.reasons.unsupportedSelection',
  'invalid-selection': 'commands.reasons.unsupportedSelection',
  'read-only': 'commands.reasons.readOnly',
};

/** Why the document refused a table style, in words: the worker names its reason with a code. */
export function tableStyleRefusal(
  { code, message }: Extract<DocxCommandResult, { ok: false }>['failure'],
  t: TFunction
): string {
  const reason = REASONS[message] ?? (code === 'command-failed' && 'commands.reasons.commandFailed');
  return reason ? t(reason) : message;
}
