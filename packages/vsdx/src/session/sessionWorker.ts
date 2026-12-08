import { createDeferredSessionWorker } from '../../../../shared/office-session/deferredWorker';
import { createSessionWorker as createWebWorker } from './sessionWorker.browser';

export function createSessionWorker(): Worker {
  if (typeof Worker === 'function' || typeof globalThis.process?.getBuiltinModule !== 'function') {
    return createWebWorker();
  }
  return createDeferredSessionWorker(async () => (await import('#session-worker')).createSessionWorker(), 'openDiagram');
}
