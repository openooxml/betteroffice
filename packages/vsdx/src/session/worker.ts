import type { SessionScope } from '@betteroffice/shared/office-session/transport';
import { bootWorker, type WorkerBootScope } from '@betteroffice/shared/office-session/workerBoot';

bootWorker(
  self as unknown as SessionScope & WorkerBootScope,
  () => import('./workerStart').then((module) => module.startSessionWorker),
  (message) => ({ protocol: 1, kind: 'failure', code: 'crash', message }),
  'betteroffice.vsdx.worker',
);
