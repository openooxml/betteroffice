import { ENGINE_LOAD_FAILED, isEngineLoadError } from '../../../../shared/office-session/engineLoad';
import { WorkerInputNotReadyError } from '../commands/workerInputErrors';
import { LEGACY_SYNC_API } from '../runtimeOptions';
import { asError } from './asError';

/** @experimental */
export class XlsxPeerNotReadyError extends WorkerInputNotReadyError {
  constructor() {
    super();
    this.name = 'XlsxPeerNotReadyError';
  }
}

/** @experimental */
export class XlsxWorkerEditorCollaborationError extends Error {
  readonly code = 'collaboration-unavailable';
  constructor() {
    super('Collaboration is unavailable in the worker editor');
    this.name = 'XlsxWorkerEditorCollaborationError';
  }
}

export class XlsxWorkerSessionFailedError extends Error {
  /** `engine-load-failed` when the engine could not be loaded. */
  readonly code: 'worker-session-failed' | 'engine-load-failed';
  constructor(readonly cause: unknown) {
    super(`Workbook worker session failed: ${asError(cause).message}`);
    this.code = isEngineLoadError(cause) ? ENGINE_LOAD_FAILED : 'worker-session-failed';
    this.name = 'XlsxWorkerSessionFailedError';
  }
}

export class XlsxAsyncApiSyncAccessError extends Error {
  readonly code = 'sync-api-unavailable';
  constructor(readonly member: string, readonly alternative: string) {
    super(`${member} is unavailable with the default async API; use ${alternative} or set ${LEGACY_SYNC_API}={true} for the deprecated sync API`);
    this.name = 'XlsxAsyncApiSyncAccessError';
  }
}
