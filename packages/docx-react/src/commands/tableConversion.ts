import type { TFunction, TranslationKey } from '@betteroffice/docx-i18n';
import type { DocxCommandResult } from './types';

type Reasons = Readonly<Record<string, TranslationKey>>;

const SHARED_REASONS: Reasons = {
  'unsupported-suggesting': 'commands.reasons.suggestingUnsupported',
  'invalid-selection': 'commands.reasons.unsupportedSelection',
  'read-only': 'commands.reasons.readOnly',
  'locked-target': 'commands.reasons.lockedContent',
  'unsupported-collaboration': 'commands.reasons.collaborationUnsupported',
};

export const TABLE_TO_TEXT_REASONS: Reasons = {
  ...SHARED_REASONS,
  'pending-revisions': 'commands.reasons.pendingRevisions',
  'unsupported-content': 'commands.reasons.tableContentNotKept',
  'list-item': 'commands.reasons.listItemNotKept',
  'invalid-cell-target': 'commands.reasons.unsupportedSelection',
};

export const TEXT_TO_TABLE_REASONS: Reasons = {
  ...SHARED_REASONS,
  'text-selection-required': 'commands.reasons.textSelectionRequired',
  'partial-paragraph': 'commands.reasons.wholeParagraphsRequired',
  'pending-revisions': 'commands.reasons.textPendingRevisions',
  'unsupported-content': 'commands.reasons.textContentNotKept',
  'table-in-selection': 'commands.reasons.tableInSelection',
  'bookmark-in-selection': 'commands.reasons.bookmarkInSelection',
  'table-too-large': 'commands.reasons.tableTooLarge',
};

/** Why the document refused a conversion, in words: the worker names its reason with a code. */
export function conversionRefusal(
  { code, message }: Extract<DocxCommandResult, { ok: false }>['failure'],
  reasons: Reasons,
  t: TFunction
): string {
  const reason = reasons[message] ?? (code === 'command-failed' && 'commands.reasons.commandFailed');
  return reason ? t(reason) : message;
}
