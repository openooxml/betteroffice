import { test } from 'bun:test';
import * as yrs from './index';
import { depths, editAndReopen, refuseAndRecover, shapes } from './deepNestingSupport.mjs';

for (const shape of shapes) {
  for (const depth of depths) {
    test(`wasm opens and saves ${shape} at depth ${depth}`, () => editAndReopen(yrs, shape, depth));
  }
  test(`wasm refuses ${shape} above the nesting bound`, () => refuseAndRecover(yrs, shape));
}
