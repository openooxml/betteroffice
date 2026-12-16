import { createSessionWorker as createThreadWorker } from '@betteroffice/shared/office-session/nodeSessionWorker';

export function createSessionWorker(): Worker {
  return createThreadWorker(new URL('./pptxSessionWorker.node.mjs', import.meta.url), { type: 'module' }, 'openPresentation');
}
