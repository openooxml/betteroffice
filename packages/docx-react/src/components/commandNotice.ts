import type { TranslationKey } from '@betteroffice/docx-i18n';
import { toast } from 'sonner';
import type { TicketOutcome } from '../../../../shared/office-session/commands/types';
import type { DocxCommandEnvironment } from '../commands/evaluate';

/** Whether a refusal of this `kind` is told elsewhere: in the notice about tables, at the picture, or by the program that sent a batch. */
function toldElsewhere(kind: string): boolean {
  return kind === 'applyEdits' || kind === 'moveEmbed' || (kind !== 'insertTable' && kind.includes('Table'));
}

/** What a person reads about a command of this `kind` that changed nothing, or not all of its target. */
function noticeOf(kind: string, { reason }: TicketOutcome): TranslationKey | undefined {
  return reason === 'locked-target' && !toldElsewhere(kind) ? 'commands.reasons.lockedContent' : undefined;
}

/** Says in one quiet notice what a command could not change; the next one takes its place. */
export function tellOutcome(kind: string, outcome: TicketOutcome, translate: DocxCommandEnvironment['translate']): void {
  const text = noticeOf(kind, outcome);
  if (text) toast(translate(text), { id: 'docx-command' });
}
