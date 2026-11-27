import { isMainThread, Worker } from 'node:worker_threads';
import * as yrs from '@betteroffice/docx-native/yrs';
import { depths, editAndReopen, refuseAndRecover, shapes } from '../../packages/docx/src/yrs/deepNestingSupport.mjs';

if (isMainThread) {
  const worker = new Worker(new URL(import.meta.url));
  worker.on('error', (error) => {
    console.error(error);
    process.exitCode = 1;
  });
  worker.on('exit', (code) => {
    if (code !== 0) process.exitCode = code;
  });
} else {
  for (const shape of shapes) {
    for (const depth of depths) await editAndReopen(yrs, shape, depth);
    await refuseAndRecover(yrs, shape);
  }
}
