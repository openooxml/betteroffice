/**
 * Autosave wiring on the document shell: the host sets a policy, the editor
 * reports a change, and the ref's own `save()` runs once during the idle
 * window. The peerless editor is replaced by a marker so the test exercises the
 * shell's autosave wiring, not the worker engine.
 */
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, describe, expect, it, mock } from 'bun:test';
import { forwardRef, useEffect, useImperativeHandle, type ForwardedRef } from 'react';
import type { AutosaveState } from '../../../../shared/autosave/autosave';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from './DocxEditor/internals/engineChoice';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, waitFor } = await import('@testing-library/react');

type MarkerProps = {
  onDocumentChange?: (change: { version: string }) => void;
};

const saveBuffer = mock(async () => new ArrayBuffer(16));
let mounted: MarkerProps | null = null;
const LazyPeerlessDocxEditor = forwardRef(function Marker(props: MarkerProps, ref: ForwardedRef<unknown>) {
  useEffect(() => {
    mounted = props;
  }, []);
  useImperativeHandle(ref, () => ({ save: () => saveBuffer() }), []);
  return <div data-testid="docx-editor" />;
});
class DocxWorkerEditorChunkLoadError extends Error {}
mock.module('./DocxEditor/peerless/PeerlessDocxEditorLoader', () => ({
  LazyPeerlessDocxEditor,
  DocxWorkerEditorChunkLoadError,
  docxPeerlessEditorLoader: { load: () => Promise.reject(new Error('not loaded')) },
}));

const { DocxEditor } = await import('./DocxEditor');

beforeEach(() => {
  mounted = null;
  saveBuffer.mockClear();
  resetEngineChoiceForTests();
  setMissingWorkerCapabilitiesForTests([]);
});

afterEach(() => {
  cleanup();
  resetEngineChoiceForTests();
});

afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

function edit(versions: string[]) {
  act(() => {
    for (const version of versions) mounted?.onDocumentChange?.({ version });
  });
}

describe('DocxEditor autosave', () => {
  it('saves a burst of edits once through the ref save, and still reports the change', async () => {
    const states: AutosaveState[] = [];
    const changes: string[] = [];
    const sizes: number[] = [];
    const view = render(
      <DocxEditor
        documentBuffer={new Uint8Array([1])}
        autosave={{ idleMs: 20, maxMs: 1_000 }}
        onDocumentChange={(change) => changes.push(change.version)}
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
    expect(changes).toEqual(['v1', 'v2', 'v3']);

    await waitFor(() => expect(saveBuffer).toHaveBeenCalledTimes(1));
    expect(states).toEqual(['idle', 'dirty', 'saving', 'saved']);
    expect(sizes).toEqual([16]);

    await new Promise((resolve) => setTimeout(resolve, 80));
    expect(saveBuffer).toHaveBeenCalledTimes(1);
    view.unmount();
  });

  it('saves nothing without the policy, and nothing after unmount', async () => {
    const quiet = render(<DocxEditor documentBuffer={new Uint8Array([1])} />);
    await waitFor(() => expect(mounted).not.toBeNull());
    edit(['v1']);
    await new Promise((resolve) => setTimeout(resolve, 80));
    expect(saveBuffer).not.toHaveBeenCalled();
    quiet.unmount();

    const torn = render(<DocxEditor documentBuffer={new Uint8Array([1])} autosave={{ idleMs: 60, maxMs: 1_000 }} />);
    await waitFor(() => expect(mounted).not.toBeNull());
    edit(['v1']);
    torn.unmount();
    await new Promise((resolve) => setTimeout(resolve, 200));
    expect(saveBuffer).not.toHaveBeenCalled();
  });

  it('reports an error state and retries a failing save a bounded number of times', async () => {
    const failure = new Error('no disk');
    saveBuffer.mockImplementation(async () => {
      throw failure;
    });
    const states: AutosaveState[] = [];
    const errors: unknown[] = [];
    render(
      <DocxEditor
        documentBuffer={new Uint8Array([1])}
        autosave={{ idleMs: 10, maxMs: 1_000, retryMs: 10, maxRetries: 1 }}
        onSaveState={(state, info) => {
          states.push(state);
          if (info.error) errors.push(info.error);
        }}
      />
    );
    await waitFor(() => expect(mounted).not.toBeNull());
    edit(['v1']);
    await waitFor(() => expect(saveBuffer).toHaveBeenCalledTimes(2));
    await new Promise((resolve) => setTimeout(resolve, 200));
    expect(saveBuffer).toHaveBeenCalledTimes(2);
    expect(states.at(-1)).toBe('error');
    expect(errors).toEqual([failure, failure]);
  });
});
