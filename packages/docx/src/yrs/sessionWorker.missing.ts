import { missingWebWorker } from '@betteroffice/shared/office-session/webWorker';

export function createSessionWorker(): Worker {
  throw missingWebWorker('createYrsSession');
}
