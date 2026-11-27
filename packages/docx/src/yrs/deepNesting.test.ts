import { test } from 'bun:test';
import { fontPreflight } from '../wasm/preflight';
import * as yrs from './index';
import {
  checkPreflight, depths, editAndReopen, openWithLargeUnreferencedHeader, refuseAndRecover, shapes,
} from './deepNestingSupport.mjs';

for (const shape of shapes) {
  for (const depth of depths) {
    test(`opens, lays out, edits, saves and reopens ${shape} at depth ${depth}`,
      () => editAndReopen(yrs, shape, depth), 30_000);
  }
  test(`refuses ${shape} at depth 65 and recovers on the same session`,
    () => refuseAndRecover(yrs, shape, 64));
  test(`preflights ${shape} at depth 64 and refuses depth 65`,
    () => checkPreflight(fontPreflight, shape, 64));
}

test('opens a shallow document with a large unreferenced header',
  () => openWithLargeUnreferencedHeader(yrs), 30_000);
