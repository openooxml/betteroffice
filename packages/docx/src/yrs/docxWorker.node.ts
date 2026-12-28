import { sessionWorkerScope } from '@betteroffice/shared/office-session/nodeSessionScope';
import { startWorker } from './residentEngineWorker';

startWorker(sessionWorkerScope() as unknown as DedicatedWorkerGlobalScope);
