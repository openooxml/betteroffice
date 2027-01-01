import { toast } from 'sonner';
import { refusalNotice, type DocxCommandEnvironment } from '../commands/evaluate';
import type { DocxCommandResult } from '../commands/types';

/** Tells the person whose press on Accept or Reject decided nothing, unless another document has taken the place of theirs. */
export function tellRefusedReview(result: DocxCommandResult, translate: DocxCommandEnvironment['translate']): void {
  if (result.ok || result.failure.code === 'document-replaced') return;
  const { failure } = result;
  toast(refusalNotice(failure.message === 'stale-version' ? { ...failure, code: 'target-changed' } : failure, translate), { id: 'docx-review' });
}
