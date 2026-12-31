import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, jest, mock, test } from 'bun:test';
import { useEffect } from 'react';
import { useAutosave } from '../../../shared/autosave/useAutosave';
import type { XlsxAsyncEditorProps } from './XlsxEditor.types';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, waitFor } = await import('@testing-library/react');

const workerEditor = mock((_props: XlsxAsyncEditorProps) => null);
mock.module('./worker/XlsxWorkerEditor', () => ({ XlsxWorkerEditor: workerEditor, prefetchPeerlessXlsxEditor() {} }));

const { XlsxEditor } = await import('./XlsxEditor');

const restorers: (() => void)[] = [];

beforeEach(() => {
  workerEditor.mockClear();
  for (const [name, value] of [['Worker', class {}], ['OffscreenCanvas', class {}]] as const) {
    const original = Object.getOwnPropertyDescriptor(globalThis, name);
    Object.defineProperty(globalThis, name, { configurable: true, writable: true, value });
    restorers.push(() => {
      if (original) Object.defineProperty(globalThis, name, original);
      else Reflect.deleteProperty(globalThis, name);
    });
  }
});

afterEach(() => {
  cleanup();
  workerEditor.mockImplementation(() => null);
  for (const restore of restorers.splice(0)) restore();
});

afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

test('forwards autosave props and the original callbacks to the deferred workbook editor', () => {
  const autosave = { idleMs: 20 };
  const onSaveState = mock(() => {});
  const onDocumentChange = mock(() => {});
  const onReady = mock(() => {});
  render(<XlsxEditor file={Uint8Array.of(1)} autosave={autosave}
    onSaveState={onSaveState} onDocumentChange={onDocumentChange} onReady={onReady} />);

  const calls = workerEditor.mock.calls;
  expect(calls[calls.length - 1]?.[0]).toMatchObject({
    autosave, onSaveState, onDocumentChange, onReady,
  });
  expect(onSaveState).not.toHaveBeenCalled();
});

test('drops a pending save and runs ready cleanup as soon as a Blob replaces the workbook', async () => {
  let edit!: (version: string) => void;
  const saved = mock(() => {});
  const dispose = mock(() => {});
  const ready = mock(() => dispose);
  const state = mock(() => {});
  const file = Uint8Array.of(1);
  workerEditor.mockImplementation(function Session(props) {
    useAutosave({
      autosave: props.autosave, onSaveState: props.onSaveState,
      subscribe: (changed) => { edit = changed; return () => {}; },
      save: async () => { props.onSave?.(file); return file.length; },
    }, props.file);
    useEffect(() => props.onReady?.({} as XlsxAsyncEditorApi), [props.file]);
    return null;
  });
  const props = { autosave: { idleMs: 100 }, onSave: saved, onSaveState: state, onReady: ready };
  const view = render(<XlsxEditor {...props} file={file} />);
  jest.useFakeTimers();
  try {
    edit('1');
    expect(state).toHaveBeenCalledWith('dirty', expect.anything());
    view.rerender(<XlsxEditor {...props} file={new Blob([Uint8Array.of(2)])} />);
    expect(dispose).toHaveBeenCalledTimes(1);
    await act(async () => { jest.advanceTimersByTime(100); });
  } finally { jest.useRealTimers(); }
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(2));
  expect(saved).not.toHaveBeenCalled();
  expect(state).not.toHaveBeenCalledWith('saving', expect.anything());
});
