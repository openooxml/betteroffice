import Module, { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { isMainThread, Worker, workerData } from 'node:worker_threads';
import { checkPreflight, depths, depths128, editAndReopen, refuseAndRecover, shapes } from '../../packages/docx/src/yrs/deepNestingSupport.mjs';

async function check(bound) {
  const require = createRequire(import.meta.url);
  const entry = require.resolve('./index.js');
  if (bound === 128) {
    const addon = new URL('./target/betteroffice-docx-native-nesting-128.node', import.meta.url);
    const loader = new Module(entry);
    loader.exports = require(fileURLToPath(addon));
    loader.loaded = true;
    require.cache[entry] = loader;
  }
  const yrs = await import('@betteroffice/docx-native/yrs');
  const { font_preflight: preflight } = require(entry);
  for (const shape of shapes) {
    for (const depth of bound === 128 ? depths128 : depths) {
      await editAndReopen(yrs, shape, depth);
    }
    await refuseAndRecover(yrs, shape, bound);
    await checkPreflight(preflight, shape, bound);
  }
}

if (isMainThread) {
  const bound = process.argv[2] === '128' ? 128 : 64;
  if (bound === 128) await check(bound);
  const worker = new Worker(new URL(import.meta.url), { workerData: bound });
  worker.on('error', (error) => {
    console.error(error);
    process.exitCode = 1;
  });
  worker.on('exit', (code) => {
    if (code !== 0) process.exitCode = code;
  });
} else {
  await check(workerData);
}
