import type { Comment } from '@betteroffice/docx/types/content';
import type { DocxDocumentRead, YrsSession } from '@betteroffice/docx/yrs';
import type { DocxEditorSaveInfo } from '../../DocxEditor';

export interface WorkerOpenSave {
  available(): boolean;
  sourceReplaced?(): boolean;
  documentProjection?(comments: Comment[]): Omit<Extract<DocxDocumentRead, { kind: 'document' }>, 'kind'>;
  save(comments: Comment[], peer?: YrsSession, onSaveReport?: (info?: DocxEditorSaveInfo) => void): Promise<ArrayBuffer>;
}

const savers = new WeakMap<YrsSession, WorkerOpenSave>();

export function registerWorkerOpenSave(session: YrsSession, save: WorkerOpenSave): () => void {
  savers.set(session, save);
  return () => {
    if (savers.get(session) === save) savers.delete(session);
  };
}

export function workerOpenSave(session: YrsSession): WorkerOpenSave | null {
  return savers.get(session) ?? null;
}
