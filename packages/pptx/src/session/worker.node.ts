import { sessionWorkerScope } from '@betteroffice/shared/office-session/nodeSessionScope';
import { startSessionWorker } from './workerStart';

startSessionWorker(sessionWorkerScope());
