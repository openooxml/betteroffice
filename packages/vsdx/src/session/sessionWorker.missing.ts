import { missingWebWorker } from '@betteroffice/shared/office-session/webWorker';

export function createSessionWorker(): never {
  throw Object.assign(missingWebWorker('openDiagram'), { code: 'WorkerUnavailable' });
}
