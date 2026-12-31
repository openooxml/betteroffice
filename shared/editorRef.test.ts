import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { createRef, type Ref } from 'react';
import { useEditorRef } from './editorRef';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, renderHook } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const open = () => true;

function mountRef(initialProps: Ref<object>) {
  return renderHook((ref: Ref<object>) => useEditorRef(ref), { initialProps });
}

test('exchanges refs without repeating readiness and honors callback cleanup', () => {
  const object = createRef<object>();
  const callback = mock((_api: object | null) => {});
  const dispose = mock(() => {});
  const withCleanup = mock((_api: object | null) => dispose);
  const { result, rerender, unmount } = mountRef(object);
  const api = {};
  const ready = mock((value: object) => { expect(object.current).toBe(value); });
  const close = result.current(() => api, ready, open);
  rerender(callback);
  expect(object.current).toBeNull();
  expect(callback.mock.calls[0]![0]).toBe(api);
  rerender(withCleanup);
  expect(callback.mock.calls).toEqual([[api], [null]]);
  expect(withCleanup.mock.calls[0]![0]).toBe(api);
  rerender(object);
  expect(dispose).toHaveBeenCalledTimes(1);
  expect(withCleanup).toHaveBeenCalledTimes(1);
  expect(object.current).toBe(api);
  expect(ready).toHaveBeenCalledTimes(1);
  close();
  expect(object.current).toBeNull();
  unmount();
  expect(dispose).toHaveBeenCalledTimes(1);
});

test('creates the API for a late ref and ignores stale cleanup after replacement', () => {
  const ref = createRef<object>();
  const { result, rerender, unmount } = mountRef(null);
  const create = mock(() => ({}));
  const closeFirst = result.current(create, undefined, open);
  expect(create).not.toHaveBeenCalled();
  rerender(ref);
  expect(create).toHaveBeenCalledTimes(1);
  const first = ref.current;
  const second = {};
  const cleanup = mock(() => {});
  const closeSecond = result.current(() => second, () => cleanup, open);
  expect(ref.current).not.toBe(first);
  closeFirst();
  expect(ref.current).toBe(second);
  unmount();
  expect(ref.current).toBeNull();
  closeSecond();
  closeSecond();
  expect(cleanup).toHaveBeenCalledTimes(1);
});

test('an error of the ref or of onReady is reported and leaves the other and the ref alone', () => {
  const api = {};
  const errors: unknown[] = [];
  const report = (error: unknown) => { errors.push(error); };
  const object = createRef<object>();
  const first = mountRef(object);
  const closeFirst = first.result.current(() => api, () => { throw 'ready'; }, open, report);
  expect(object.current).toBe(api);
  closeFirst();
  expect(object.current).toBeNull();
  const ready = mock((_api: object) => {});
  const second = mountRef(() => { throw 'ref'; });
  second.result.current(() => api, ready, open, report);
  expect(ready.mock.calls).toEqual([[api]]);
  expect(errors).toEqual(['ready', 'ref']);
  second.rerender(object);
  expect(object.current).toBe(api);
  const third = mountRef(object);
  expect(() => third.result.current(() => api, () => { throw new Error('ready'); }, open)).toThrow('ready');
});

test('a file closed by the ref callback gets no onReady, one closed by onReady runs its cleanup once', () => {
  let isOpen = true;
  const ready = mock((_api: object) => {});
  const calls: unknown[] = [];
  const first = mountRef((value) => { calls.push(value); if (value) isOpen = false; });
  first.result.current(() => ({}), ready, () => isOpen);
  expect(ready).not.toHaveBeenCalled();
  expect(calls).toEqual([{}, null]);
  isOpen = true;
  const cleanup = mock(() => {});
  const object = createRef<object>();
  const close = mountRef(object).result.current(() => ({}), () => { isOpen = false; return cleanup; }, () => isOpen);
  expect(cleanup).toHaveBeenCalledTimes(1);
  expect(object.current).toBeNull();
  close();
  expect(cleanup).toHaveBeenCalledTimes(1);
});
