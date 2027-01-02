import { expect, test } from 'bun:test';
import { applySharedState, isSharedStateRefusal } from './sharedState';

const thrown = (error: unknown) => {
  try {
    applySharedState(() => { throw error; });
  } catch (caught) {
    return caught;
  }
  throw new Error('nothing was thrown');
};

test('a refused shared state is told from a file that does not open, also when it is wrapped', () => {
  const refusal = new Error('invalid update');
  expect(isSharedStateRefusal(refusal)).toBe(false);
  expect(thrown(refusal)).toBe(refusal);
  expect(isSharedStateRefusal(refusal)).toBe(true);
  expect(isSharedStateRefusal(Object.assign(new Error('failed'), { cause: refusal }))).toBe(true);
  expect(isSharedStateRefusal('invalid update')).toBe(false);
});

test('a trap of the engine, a full memory and an error with a code of its own stay what they are', () => {
  expect(isSharedStateRefusal(thrown(new RangeError('Array buffer allocation failed')))).toBe(false);
  expect(isSharedStateRefusal(thrown(new WebAssembly.RuntimeError('unreachable')))).toBe(false);
  expect(thrown(Object.assign(new Error('full'), { code: 'out-of-memory' }))).toMatchObject({ code: 'out-of-memory' });
});
