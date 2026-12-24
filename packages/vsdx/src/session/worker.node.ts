import { sessionWorkerScope } from '../../../../shared/office-session/nodeSessionScope';
import type { SessionScope } from '../../../../shared/office-session/transport';
import { startSessionWorker } from './workerStart';

const scope = sessionWorkerScope();
startSessionWorker(typeof scope.addEventListener === 'function' ? scope : self as unknown as SessionScope);
