import { expect, spyOn, test } from 'bun:test';
import { parseWasmState } from '../../wasm/parse';
import { queryWasmState } from '../../wasm/query';
import { getRustTextEngine } from '../measure/rustMeasureSource';
import { loadRustDisplayListQueryEngine } from './rustDisplayList';

test.each([
  ['display-list queries', queryWasmState, loadRustDisplayListQueryEngine],
  ['text measurement', parseWasmState, getRustTextEngine],
] as const)('%s load again after a failed download', async (_name, state, load) => {
  const preload = spyOn(state, 'preload').mockRejectedValueOnce(new TypeError('Load failed'));
  try {
    await expect(load()).rejects.toThrow('Load failed');
    expect(await load()).toBeObject();
    expect(preload).toHaveBeenCalledTimes(2);
  } finally {
    preload.mockRestore();
  }
});
