import { missingWebWorker } from '../../../../shared/office-session/webWorker';

export function createSessionWorker(): never {
  throw Object.assign(missingWebWorker('openDiagram'), { code: 'WorkerUnavailable' });
}
