import { test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import * as nativeYrs from '@betteroffice/docx-native/yrs';
import {
  depths, editAndReopen, openWithLargeUnreferencedHeader, refuseAndRecover, shapes,
} from '../../packages/docx/src/yrs/deepNestingSupport.mjs';

const yrs = nativeYrs as unknown as Parameters<typeof editAndReopen>[0];

for (const shape of shapes) {
  for (const depth of depths) {
    test(`native opens, lays out, edits, saves and reopens ${shape} at depth ${depth}`,
      () => editAndReopen(yrs, shape, depth), 30_000);
  }
  test(`native refuses ${shape} at depth 65 and recovers on the same session`,
    () => refuseAndRecover(yrs, shape, 64));
}

test('native opens a shallow document with a large unreferenced header',
  () => openWithLargeUnreferencedHeader(yrs), 30_000);

test('native nesting on a Node worker with default resource limits', () => {
  const script = fileURLToPath(new URL('./deepNesting.worker.mjs', import.meta.url));
  const result = spawnSync('node', [script], { encoding: 'utf8', timeout: 120_000 });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(result.stderr || `Node worker exited with ${result.signal}`);
}, 125_000);
