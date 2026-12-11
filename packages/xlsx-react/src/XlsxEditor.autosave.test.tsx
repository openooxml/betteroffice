import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, mock, test } from 'bun:test';
import type { XlsxAsyncEditorProps } from './XlsxEditor.types';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, render } = await import('@testing-library/react');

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
  render(<XlsxEditor file={Uint8Array.of(1)} autosave={autosave} autosavePaused
    onSaveState={onSaveState} onDocumentChange={onDocumentChange} onReady={onReady} />);

  expect(workerEditor.mock.calls.at(-1)?.[0]).toMatchObject({
    autosave, autosavePaused: true, onSaveState, onDocumentChange, onReady,
  });
  expect(onSaveState).not.toHaveBeenCalled();
});
