import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, test } from 'bun:test';
import { selectionClock } from '../../../../e2e/browser/plugin-host/selection-clock';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook } = await import('@testing-library/react');
const { useSlowSave } = await import('./useSlowSave');

let clock: ReturnType<typeof selectionClock>;
beforeEach(() => { clock = selectionClock(); });
afterEach(() => { cleanup(); clock.restore(); });
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

function save() {
  let finish!: () => void;
  const promise = new Promise<void>((resolve) => { finish = resolve; });
  return { promise, finish: () => act(async () => { finish(); await promise; }) };
}
const elapse = (ms: number) => act(async () => { await clock.tick(ms); });

test('a second save keeps the notice after the first one ends', async () => {
  const owner = {};
  const { result } = renderHook(() => useSlowSave(owner, null));
  const slow = () => result.current[0];
  const [first, second] = [save(), save()];
  act(() => result.current[1](first.promise));
  await elapse(10_000);
  act(() => { result.current[1](second.promise); result.current[1](first.promise); });
  await elapse(19_999);
  expect(slow()).toBe(false);
  await elapse(1);
  expect(slow()).toBe(true);
  await elapse(10_000);
  await first.finish();
  expect(slow()).toBe(true);
  await second.finish();
  expect(slow()).toBe(false);
});

test('another workbook or a stop forgets the saves before it', async () => {
  const { result, rerender } = renderHook(({ owner, error }: { owner: object; error: Error | null }) => useSlowSave(owner, error),
    { initialProps: { owner: { file: 1 }, error: null as Error | null } });
  const old = save();
  act(() => result.current[1](old.promise));
  await elapse(30_000);
  expect(result.current[0]).toBe(true);
  const owner = { file: 2 };
  rerender({ owner, error: null });
  expect(result.current[0]).toBe(false);
  act(() => result.current[1](new Promise(() => {})));
  rerender({ owner, error: new Error('Worker stopped') });
  await elapse(30_000);
  expect(result.current[0]).toBe(false);
});
