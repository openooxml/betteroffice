/**
 * Autosave wiring on the workbook shell: the host sets a policy, the editor
 * reports a change, and the async API's own `save()` runs once during the idle
 * window. The worker editor is replaced by a marker so the test exercises the
 * shell's autosave wiring, not the engine.
 */
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, describe, expect, it, mock } from 'bun:test';
import { useEffect } from 'react';
import type { AutosaveState } from '../../../shared/autosave/autosave';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, waitFor } = await import('@testing-library/react');

type MarkerProps = {
  onReady?: (api: XlsxAsyncEditorApi) => void;
  onDocumentChange?: (change: { version: string }) => void;
};

const saveBytes = mock(async () => new Uint8Array([1, 2, 3, 4]));
let mounted: MarkerProps | null = null;
const workerEditor = mock((props: MarkerProps) => {
  useEffect(() => {
    mounted = props;
    props.onReady?.({ save: saveBytes } as unknown as XlsxAsyncEditorApi);
  }, []);
  return <div data-testid="worker-editor" />;
});
mock.module('./worker/XlsxWorkerEditor', () => ({ XlsxWorkerEditor: workerEditor, prefetchPeerlessXlsxEditor() {} }));
mock.module('./worker/LegacyXlsxWorkerEditor', () => ({ LegacyXlsxWorkerEditor: workerEditor }));

const { XlsxEditor } = await import('./XlsxEditor');

const restorers: (() => void)[] = [];

beforeEach(() => {
  mounted = null;
  saveBytes.mockClear();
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

function edit(versions: string[]) {
  act(() => {
    for (const version of versions) mounted?.onDocumentChange?.({ version });
  });
}

describe('XlsxEditor autosave', () => {
  it('saves a burst of edits once through the async save, and reports each state', async () => {
    const states: AutosaveState[] = [];
    const sizes: number[] = [];
    const view = render(
      <XlsxEditor
        file={new Uint8Array([1])}
        autosave={{ idleMs: 20, maxMs: 1_000 }}
        onSaveState={(state, info) => {
          states.push(state);
          if (state === 'saved') sizes.push(info.bytes ?? -1);
        }}
      />
    );
    await waitFor(() => expect(mounted).not.toBeNull());
    await waitFor(() => expect(states).toEqual(['idle']));

    edit(['v1', 'v2', 'v3']);
    expect(states).toEqual(['idle', 'dirty']);

    await waitFor(() => expect(saveBytes).toHaveBeenCalledTimes(1));
    expect(states).toEqual(['idle', 'dirty', 'saving', 'saved']);
    expect(sizes).toEqual([4]);

    // No second write for the same burst.
    await new Promise((resolve) => setTimeout(resolve, 80));
    expect(saveBytes).toHaveBeenCalledTimes(1);
    view.unmount();
  });

  it('saves nothing without the policy, and nothing after unmount', async () => {
    const quiet = render(<XlsxEditor file={new Uint8Array([1])} />);
    await waitFor(() => expect(mounted).not.toBeNull());
    edit(['v1']);
    await new Promise((resolve) => setTimeout(resolve, 80));
    expect(saveBytes).not.toHaveBeenCalled();
    quiet.unmount();

    const torn = render(<XlsxEditor file={new Uint8Array([1])} autosave={{ idleMs: 60, maxMs: 1_000 }} />);
    await waitFor(() => expect(mounted).not.toBeNull());
    edit(['v1']);
    torn.unmount();
    await new Promise((resolve) => setTimeout(resolve, 200));
    expect(saveBytes).not.toHaveBeenCalled();
  });

  it('holds saves while the host pauses autosave', async () => {
    const states: AutosaveState[] = [];
    const view = render(
      <XlsxEditor
        file={new Uint8Array([1])}
        autosave={{ idleMs: 20, maxMs: 1_000 }}
        autosavePaused
        onSaveState={(state) => states.push(state)}
      />
    );
    await waitFor(() => expect(mounted).not.toBeNull());
    edit(['v1']);
    await new Promise((resolve) => setTimeout(resolve, 80));
    expect(saveBytes).not.toHaveBeenCalled();
    expect(states).toEqual(['idle', 'dirty']);

    view.rerender(
      <XlsxEditor file={new Uint8Array([1])} autosave={{ idleMs: 20, maxMs: 1_000 }} onSaveState={(state) => states.push(state)} />
    );
    await waitFor(() => expect(saveBytes).toHaveBeenCalledTimes(1));
  });
});
