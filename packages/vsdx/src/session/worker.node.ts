import { sessionWorkerScope } from '@betteroffice/shared/office-session/nodeSessionScope';
import type { SessionScope } from '@betteroffice/shared/office-session/transport';
import { startSessionWorker } from './workerStart';

const scope = sessionWorkerScope();
startSessionWorker(typeof scope.addEventListener === 'function' ? scope : self as unknown as SessionScope);
