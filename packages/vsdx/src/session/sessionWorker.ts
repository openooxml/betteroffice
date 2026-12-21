import { createSessionWorker as createWebWorker } from './sessionWorker.browser';

export async function createSessionWorker(): Promise<Worker> {
  try {
    if (typeof Worker === 'function' || typeof globalThis.process?.getBuiltinModule !== 'function') {
      return createWebWorker();
    }
    return (await import('#session-worker')).createSessionWorker();
  } catch (cause) {
    if (cause instanceof Error && 'code' in cause && cause.code === 'WorkerUnavailable') throw cause;
    throw Object.assign(new Error(cause instanceof Error ? cause.message : String(cause)), {
      code: 'WorkerUnavailable', cause,
    });
  }
}
