import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, mock, test } from 'bun:test';
import { forwardRef, useImperativeHandle } from 'react';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from './DocxEditor/internals/engineChoice';
import type { DocxEditorProps, DocxEditorRef } from './DocxEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, render } = await import('@testing-library/react');

const api = {} as DocxEditorRef;
let mounted: DocxEditorProps | undefined;
const LazyPeerlessDocxEditor = forwardRef<DocxEditorRef, DocxEditorProps>(function Marker(props, ref) {
  mounted = props;
  useImperativeHandle(ref, () => api, []);
  return null;
});
class DocxWorkerEditorChunkLoadError extends Error {}
mock.module('./DocxEditor/peerless/PeerlessDocxEditorLoader', () => ({
  LazyPeerlessDocxEditor,
  DocxWorkerEditorChunkLoadError,
  docxPeerlessEditorLoader: { load: () => Promise.reject(new Error('not loaded')) },
}));

const { DocxEditor } = await import('./DocxEditor');

beforeEach(() => {
  mounted = undefined;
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

test('forwards autosave props and the original change callback to the deferred editor', () => {
  const autosave = { idleMs: 20 };
  const onSaveState = mock(() => {});
  const onDocumentChange = mock(() => {});
  render(<DocxEditor documentBuffer={Uint8Array.of(1)} autosave={autosave} autosavePaused
    onSaveState={onSaveState} onDocumentChange={onDocumentChange} />);

  expect(mounted).toMatchObject({ autosave, autosavePaused: true, onSaveState, onDocumentChange });
  expect(onSaveState).not.toHaveBeenCalled();
});

test('runs the React 19 callback ref cleanup with autosave enabled', () => {
  const detached = mock(() => {});
  const ref = mock((_value: DocxEditorRef | null) => detached);
  const view = render(<DocxEditor documentBuffer={Uint8Array.of(1)} autosave onSave={() => {}} ref={ref} />);

  expect(ref).toHaveBeenCalledWith(api);
  view.unmount();
  expect(ref).toHaveBeenCalledTimes(1);
  expect(detached).toHaveBeenCalledTimes(1);
});
