import type { TFunction, TranslationKey } from '@betteroffice/docx-i18n';
import type { DocxCommandResult } from './types';

const REASONS: Readonly<Record<string, TranslationKey>> = {
  'pending-revisions': 'commands.reasons.pendingRevisions',
  'unsupported-content': 'commands.reasons.tableContentNotKept',
  'list-item': 'commands.reasons.listItemNotKept',
  'unsupported-suggesting': 'commands.reasons.suggestingUnsupported',
  'invalid-cell-target': 'commands.reasons.unsupportedSelection',
  'invalid-selection': 'commands.reasons.unsupportedSelection',
  'read-only': 'commands.reasons.readOnly',
  'locked-target': 'commands.reasons.lockedContent',
  'unsupported-collaboration': 'commands.reasons.collaborationUnsupported',
};

/** Why the document refused a conversion, in words: the worker names its reason with a code. */
export function conversionRefusal(
  { code, message }: Extract<DocxCommandResult, { ok: false }>['failure'],
  t: TFunction
): string {
  const reason = REASONS[message] ?? (code === 'command-failed' && 'commands.reasons.commandFailed');
  return reason ? t(reason) : message;
}
