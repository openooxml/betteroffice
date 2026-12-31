import { expect, mock, test } from 'bun:test';
import { testScope } from './testScope';

const act = mock(async (callback: () => Promise<void>) => {
  await callback();
});
const { until } = testScope(act, 40);

const outcome = (call: Promise<void>) =>
  call.then(
    () => null,
    (error: unknown) => (error instanceof Error ? Bun.stripANSI(error.message) : String(error))
  );

test('until with a wait budget fails naming the budget instead of polling 300 times', async () => {
  const acts = act.mock.calls.length;
  const failure = await outcome(until(() => false));
  expect(failure).toContain('40 ms wait budget');
  expect(failure).not.toContain('Received: false');
  expect(act.mock.calls.length - acts).toBeLessThan(300);
});
