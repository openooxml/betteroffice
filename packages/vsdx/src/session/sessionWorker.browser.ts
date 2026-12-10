import { createSessionWorker as unavailable } from './sessionWorker.missing';

export function createSessionWorker(): Worker {
  if (typeof Worker !== 'function') return unavailable();
  return new Worker(new URL('./vsdxSessionWorker.mjs', import.meta.url), { type: 'module' });
}
