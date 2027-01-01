import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { StrictMode, useEffect } from 'react';
import { runInNewContext } from 'node:vm';
import { renderToString } from 'react-dom/server';
import * as pptx from '@betteroffice/pptx';
import type { PptxAsyncEditorInternalProps, PptxWorkerViewerProps } from './PptxEditor';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import type { PptxWorkerEditorProps } from './worker/PptxWorkerEditor';
import { definePptxPlugin } from './plugins/definePptxPlugin';
import { resetPptxEngineWarningsForTests } from './engineWarnings';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render: renderEditor, waitFor, within } = await import('@testing-library/react');
const { PptxWorkerEditor: originalEditor } = await import('./worker/PptxWorkerEditor');
const { PptxSessionViewer: originalViewer } = await import('./viewer/PptxSessionViewer');
let editorMounts = 0;

mock.module('./worker/PptxWorkerEditor', () => ({
  PptxWorkerEditor: (props: Omit<PptxWorkerEditorProps, 'readOnly'> & { readOnly?: boolean }) => {
    useEffect(() => { editorMounts += 1; }, []);
    return <div data-testid="worker-editor" data-read-only={props.readOnly ?? false}
      data-plugins={props.plugins?.length ?? 0} data-on-change={props.onChange !== undefined} />;
  },
}));
mock.module('./viewer/PptxSessionViewer', () => ({
  PptxSessionViewer: (props: PptxWorkerViewerProps) =>
    <div data-testid="worker-viewer" data-read-only={props.readOnly}
      data-plugins={props.plugins?.length ?? 0} />,
}));
const { PptxEditor, pptxPeerlessEditorLoader } = await import('./PptxEditor');

const file = new Uint8Array([1]);
const plugin = definePptxPlugin({ id: 'reader', createState: () => null });
const warnings = {
  legacy: '[PptxEditor] `legacySyncApi` keeps the deprecated synchronous API on the in-thread engine, removed in 1.0.0. Omit it to use the async editor.',
  deprecated: '[PptxEditor] `experimentalWorkerOpen={false}` selects the deprecated in-thread engine. Omit it and `legacySyncApi` to use the worker-owned async editor.',
  collaboration: '[PptxEditor] the legacy hybrid runtime does not support `collaboration`; using the deprecated in-thread engine.',
  worker: '[PptxEditor] `Worker` is not available in this environment; using the deprecated in-thread engine.',
};
const restorers: (() => void)[] = [];
let warn: ReturnType<typeof spyOn<typeof console, 'warn'>>;
let open: ReturnType<typeof spyOn<typeof pptx, 'openPresentation'>>;

function workerSurface() {
  const canvas = Object.getOwnPropertyDescriptor(globalThis, 'OffscreenCanvas');
  Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, value: class {} });
  const original = pptxPeerlessEditorLoader.load;
  const surface = mock((props: PptxAsyncEditorInternalProps) => {
    useEffect(() => {
      if (!props.file) return;
      let active = true;
      let dispose: void | (() => void);
      void Promise.resolve().then(() => {
        if (active) dispose = props.onReady?.({} as PptxAsyncEditorApi);
      });
      return () => { active = false; if (typeof dispose === 'function') dispose(); };
    }, [props.file]);
    return <div data-testid="worker-surface" />;
  });
  const load = mock(async () => ({ PeerlessPptxSurface: surface }));
  pptxPeerlessEditorLoader.load = load;
  restorers.push(() => {
    pptxPeerlessEditorLoader.load = original;
    if (canvas) Object.defineProperty(globalThis, 'OffscreenCanvas', canvas);
    else Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
  });
  return { surface, load };
}

function availableWorker(): void {
  Object.defineProperty(globalThis, 'Worker', { configurable: true, writable: true, value: class {} });
}

async function render(ui: Parameters<typeof renderEditor>[0]) {
  let view!: ReturnType<typeof renderEditor>;
  await act(async () => { view = renderEditor(ui); });
  return view;
}

function expectInThread(view: ReturnType<typeof renderEditor>): void {
  const content = within(view.container);
  expect(content.queryByTestId('worker-editor')).toBeNull();
  expect(content.queryByTestId('worker-viewer')).toBeNull();
  expect(content.getByRole('application')).toBeDefined();
}

beforeEach(() => {
  editorMounts = 0;
  resetPptxEngineWarningsForTests();
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  availableWorker();
  warn = spyOn(console, 'warn').mockImplementation(() => {});
  const init = spyOn(pptx, 'initWasm').mockResolvedValue(undefined);
  open = spyOn(pptx, 'openPresentation').mockImplementation(() => { throw new Error('In-thread open'); });
  restorers.push(() => warn.mockRestore(), () => init.mockRestore(), () => open.mockRestore(),
    () => {
      if (worker) Object.defineProperty(globalThis, 'Worker', worker);
      else Reflect.deleteProperty(globalThis, 'Worker');
    });
});
afterEach(async () => {
  await act(async () => {});
  cleanup();
  for (const restore of restorers.reverse()) restore();
  restorers.length = 0;
  resetPptxEngineWarningsForTests();
});
afterAll(async () => {
  mock.module('./worker/PptxWorkerEditor', () => ({ PptxWorkerEditor: originalEditor }));
  mock.module('./viewer/PptxSessionViewer', () => ({ PptxSessionViewer: originalViewer }));
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

test('renders bytes on a server without a Blob constructor', () => {
  workerSurface();
  const original = Object.getOwnPropertyDescriptor(globalThis, 'Blob');
  try {
    Reflect.deleteProperty(globalThis, 'Blob');
    expect(() => renderToString(<PptxEditor file={file} />)).not.toThrow();
  } finally {
    if (original) Object.defineProperty(globalThis, 'Blob', original);
  }
});

test('passes views through synchronously, wraps buffers once and treats null as omitted', async () => {
  const { surface } = workerSurface();
  const view = await render(<PptxEditor />);
  const current = () => surface.mock.calls[surface.mock.calls.length - 1]![0].file;
  expect(current()).toBeUndefined();
  view.rerender(<PptxEditor file={null} />);
  expect(current()).toBeUndefined();
  const foreign: Uint8Array = runInNewContext('new Uint8Array([1])');
  for (const input of [foreign, Buffer.from(file), file.subarray(0)]) {
    surface.mockClear();
    view.rerender(<PptxEditor file={input} />);
    expect(surface).toHaveBeenCalledTimes(1);
    expect(current()).toBe(input);
  }
  view.rerender(<PptxEditor file={file.buffer} />);
  const wrapped = current();
  expect(wrapped?.buffer).toBe(file.buffer);
  view.rerender(<PptxEditor file={file.buffer} readOnly />);
  expect(current()).toBe(wrapped);
});

for (const route of ['default', 'in-thread', 'legacy'] as const) {
  test(`passes each binary input to the ${route} session`, async () => {
    const { surface, load } = workerSurface();
    const foreign: ArrayBuffer = runInNewContext('(bytes) => new Uint8Array(bytes).buffer')([...file]);
    expect(foreign).not.toBeInstanceOf(ArrayBuffer);
    for (const input of [file, file.buffer, foreign, new Blob([file]), new File([file], 'slides.pptx')]) {
      const view = await render(route === 'legacy' ? <PptxEditor legacySyncApi file={input} />
        : <PptxEditor file={input} experimentalWorkerOpen={route === 'in-thread' ? false : undefined} />);
      await waitFor(() => expect(route === 'default' ? surface : open).toHaveBeenCalledTimes(1));
      const received = route === 'default' ? surface.mock.calls[0]![0].file : open.mock.calls[0]![0];
      expect(received).toBeInstanceOf(Uint8Array);
      expect(received).toEqual(file);
      if (input === file) expect(received).toBe(input);
      view.unmount();
      surface.mockClear();
      open.mockClear();
    }
    expect(load.mock.calls.length > 0).toBe(route === 'default');
  }, 30_000);
}

test('reads one File once and opens it once under StrictMode', async () => {
  workerSurface();
  const input = new File([file], 'slides.pptx');
  const read = spyOn(input, 'arrayBuffer');
  restorers.push(() => read.mockRestore());
  const ready = mock(() => {});
  const ui = (readOnly: boolean) => <StrictMode><PptxEditor file={input} readOnly={readOnly} onReady={ready} /></StrictMode>;
  const view = await render(ui(false));
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  view.rerender(ui(true));
  expect(read).toHaveBeenCalledTimes(1);
  expect(ready).toHaveBeenCalledTimes(1);
});

function pendingBlob() {
  let resolve!: (buffer: ArrayBuffer) => void;
  let reject!: (error: Error) => void;
  const pending = new Promise<ArrayBuffer>((done, fail) => { resolve = done; reject = fail; });
  const arrayBuffer = mock(() => pending);
  return { file: { arrayBuffer } as unknown as Blob, arrayBuffer, resolve, reject };
}

test('retires the old editor immediately and ignores a late Blob after replacement', async () => {
  const { surface } = workerSurface();
  const cleanupReady = mock(() => {});
  const ready = mock(() => cleanupReady);
  const onError = mock(() => {});
  const first = pendingBlob();
  const next = pendingBlob();
  const ui = (input: Uint8Array | Blob) => <PptxEditor file={input} loadingIndicator="Reading" onReady={ready} onError={onError} />;
  const view = renderEditor(ui(file));
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  view.rerender(ui(first.file));
  expect(view.container.textContent).toBe('Reading');
  expect(cleanupReady).toHaveBeenCalledTimes(1);
  await waitFor(() => expect(first.arrayBuffer).toHaveBeenCalledTimes(1));
  view.rerender(ui(next.file));
  expect(view.container.textContent).toBe('Reading');
  expect(ready).toHaveBeenCalledTimes(1);
  await act(async () => { next.resolve(file.buffer); });
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(2));
  await act(async () => { first.resolve(Uint8Array.of(9).buffer); });
  expect(surface.mock.calls[surface.mock.calls.length - 1]![0].file).toEqual(file);
  expect(ready).toHaveBeenCalledTimes(2);
  expect(onError).not.toHaveBeenCalled();
});

test('prefetches during a read and ignores rejected reads after replacement and unmount', async () => {
  const { load, surface } = workerSurface();
  const first = pendingBlob();
  const next = pendingBlob();
  const onError = mock(() => {});
  const view = renderEditor(<PptxEditor file={first.file} onError={onError} />);
  expect(view.getByRole('status')).toBeDefined();
  await waitFor(() => expect(first.arrayBuffer).toHaveBeenCalledTimes(1));
  expect(load).toHaveBeenCalled();
  view.rerender(<PptxEditor file={next.file} onError={onError} />);
  await waitFor(() => expect(next.arrayBuffer).toHaveBeenCalledTimes(1));
  await act(async () => { first.reject(new Error('stale')); });
  view.unmount();
  await act(async () => { next.reject(new Error('unmounted')); });
  expect(onError).not.toHaveBeenCalled();
  expect(surface).not.toHaveBeenCalled();
});

test('reports only the current read error to the latest handler and retries after null', async () => {
  const { surface } = workerSurface();
  const input = pendingBlob();
  const failure = new DOMException('Cannot read', 'NotReadableError');
  const stale = mock(() => {});
  const current = mock((_error: Error) => { throw new Error('host'); });
  const ready = mock(() => {});
  const ui = (onError: (error: Error) => void) => <StrictMode>
    <PptxEditor file={input.file} onError={onError} onReady={ready} />
  </StrictMode>;
  const view = renderEditor(ui(stale));
  await waitFor(() => expect(input.arrayBuffer).toHaveBeenCalledTimes(1));
  view.rerender(ui(current));
  await act(async () => { input.reject(failure); });
  expect(view.getByRole('alert').dataset.failure).toBe('open');
  view.rerender(ui(current));
  expect(input.arrayBuffer).toHaveBeenCalledTimes(1);
  expect(stale).not.toHaveBeenCalled();
  expect(current.mock.calls).toEqual([[failure]]);
  expect(current.mock.calls[0]![0]).toBe(failure);
  expect(ready).not.toHaveBeenCalled();
  view.rerender(<StrictMode><PptxEditor file={null} /></StrictMode>);
  expect(view.queryByRole('alert')).toBeNull();
  input.arrayBuffer.mockResolvedValue(file.buffer);
  view.rerender(ui(current));
  await waitFor(() => expect(surface.mock.calls.some(([props]) => props.file?.[0] === file[0])).toBe(true));
  expect(input.arrayBuffer).toHaveBeenCalledTimes(2);
  expect(current).toHaveBeenCalledTimes(1);
});

test('recovers from a thrown read when given a different Blob', async () => {
  const { surface } = workerSurface();
  const failure = new Error('unreadable');
  const input = { arrayBuffer() { throw failure; } } as unknown as Blob;
  const onError = mock((_error: Error) => {});
  const view = renderEditor(<PptxEditor file={input} onError={onError} />);
  await waitFor(() => expect(view.getByRole('alert').dataset.failure).toBe('open'));
  await waitFor(() => expect(onError.mock.calls).toEqual([[failure]]));
  view.rerender(<PptxEditor file={new Blob([file])} onError={onError} />);
  await waitFor(() => expect(surface).toHaveBeenCalled());
  expect(view.queryByRole('alert')).toBeNull();
  expect(onError).toHaveBeenCalledTimes(1);
});

test('selects the worker editor and viewer with experimentalWorkerOpen', async () => {
  const view = await render(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  expect(view.getByTestId('worker-editor').getAttribute('data-read-only')).toBe('false');
  view.rerender(<PptxEditor legacySyncApi file={new Uint8Array([2])} fonts={[]} readOnly experimentalWorkerOpen />);
  expect(view.getByTestId('worker-viewer').getAttribute('data-read-only')).toBe('true');
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
});

test('runs the in-thread engine for legacySyncApi without experimentalWorkerOpen', async () => {
  const view = await render(<PptxEditor legacySyncApi file={file} fonts={[]} />);
  expectInThread(view);
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} readOnly />);
  expectInThread(view);
  expect(editorMounts).toBe(0);
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
});

test('warns once for the deprecated engine across mounts and rerenders', async () => {
  const editor = <PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen={false} />;
  const first = await render(editor);
  expectInThread(first);
  first.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen={false} readOnly />);
  expectInThread(first);
  first.unmount();
  expectInThread(await render(editor));
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.deprecated]]);
});

test('warns once in StrictMode', async () => {
  const view = await render(<StrictMode><PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen={false} /></StrictMode>);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.deprecated]]);
});

test('falls back for collaboration before checking Worker', async () => {
  Reflect.deleteProperty(globalThis, 'Worker');
  const collaboration = { clientId: 1 };
  const view = await render(<PptxEditor legacySyncApi file={file} fonts={[]} collaboration={collaboration} readOnly experimentalWorkerOpen />);
  expectInThread(view);
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} collaboration={collaboration} experimentalWorkerOpen />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.collaboration]]);
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} collaboration={collaboration} experimentalWorkerOpen={false} />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.collaboration], [warnings.deprecated]]);
});

test('pins the missing-Worker fallback until the file changes', async () => {
  Reflect.deleteProperty(globalThis, 'Worker');
  const view = await render(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  expectInThread(view);
  availableWorker();
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  expectInThread(view);
  view.rerender(<PptxEditor legacySyncApi file={new Uint8Array([2])} fonts={[]} experimentalWorkerOpen />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.worker]]);
});

test('pins the worker engine until the file changes', async () => {
  const view = await render(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  Reflect.deleteProperty(globalThis, 'Worker');
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(1);
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
  view.rerender(<PptxEditor legacySyncApi file={new Uint8Array([2])} fonts={[]} experimentalWorkerOpen />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.worker]]);
});

test('keeps the missing-Worker fallback across clientId and font changes', async () => {
  Reflect.deleteProperty(globalThis, 'Worker');
  const view = await render(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={[]} clientId={1} />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.worker]]);
  availableWorker();
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={[]} clientId={2} />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.worker]]);
  const fonts = [{ family: 'Test', bytes: new Uint8Array([3]) }];
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} clientId={2} />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.worker]]);
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={new Uint8Array([2])} fonts={fonts} clientId={2} />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.worker]]);
});

test('hosts plugins in a read-only worker editor and promotes a viewer when plugins arrive', async () => {
  const view = await render(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={[]} readOnly plugins={[plugin]} />);
  const marker = view.getByTestId('worker-editor');
  expect(marker.getAttribute('data-read-only')).toBe('true');
  expect(marker.getAttribute('data-plugins')).toBe('1');
  const next = new Uint8Array([2]);
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={next} fonts={[]} readOnly plugins={[]} />);
  expect(view.getByTestId('worker-viewer')).toBeDefined();
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={next} fonts={[]} readOnly plugins={[plugin]} />);
  expect(view.getByTestId('worker-editor').getAttribute('data-plugins')).toBe('1');
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={next} fonts={[]} readOnly />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(2);
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
});

test('keeps read-only onChange in the worker editor and promotes a viewer when it arrives', async () => {
  const onChange = mock(() => {});
  const view = await render(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={[]} readOnly onChange={onChange} />);
  expect(view.getByTestId('worker-editor').getAttribute('data-read-only')).toBe('true');
  expect(view.getByTestId('worker-editor').getAttribute('data-on-change')).toBe('true');
  const next = new Uint8Array([2]);
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={next} fonts={[]} readOnly />);
  expect(view.getByTestId('worker-viewer')).toBeDefined();
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={next} fonts={[]} readOnly onChange={onChange} />);
  expect(view.getByTestId('worker-editor').getAttribute('data-on-change')).toBe('true');
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
});

test('re-picks the engine when experimentalWorkerOpen is dropped on the same file', async () => {
  const view = await render(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} />);
  expectInThread(view);
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={[]} experimentalWorkerOpen />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(2);
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
});

test('re-picks the engine when the false opt-out toggles on the same file', async () => {
  const fonts: PptxWorkerEditorProps['fonts'] = [];
  const view = await render(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(1);
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
  view.rerender(<PptxEditor legacySyncApi file={file} fonts={fonts} experimentalWorkerOpen={false} />);
  expectInThread(view);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.deprecated]]);
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(2);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.deprecated]]);
});

test('re-picks the engine when collaboration is added, replaced and removed on the same file', async () => {
  const fonts: PptxWorkerEditorProps['fonts'] = [];
  const view = await render(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(1);
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
  await act(async () => {
    view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} collaboration={{ clientId: 1 }} />);
  });
  expectInThread(view);
  expect(pptx.openPresentation).toHaveBeenCalledTimes(1);
  expect(pptx.openPresentation).toHaveBeenLastCalledWith(file, {
    clientId: 1, fonts, initialUpdate: undefined,
  });
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.collaboration]]);
  await act(async () => {
    view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} collaboration={{ clientId: 2 }} />);
  });
  expectInThread(view);
  expect(pptx.openPresentation).toHaveBeenCalledTimes(2);
  expect(pptx.openPresentation).toHaveBeenLastCalledWith(file, {
    clientId: 2, fonts, initialUpdate: undefined,
  });
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.collaboration]]);
  view.rerender(<PptxEditor legacySyncApi experimentalWorkerOpen file={file} fonts={fonts} />);
  expect(view.getByTestId('worker-editor')).toBeDefined();
  expect(editorMounts).toBe(2);
  expect(warn.mock.calls).toEqual([[warnings.legacy], [warnings.collaboration]]);
});

test('legacy sync API warns once across hybrid mounts and StrictMode', async () => {
  const editor = <StrictMode><PptxEditor legacySyncApi file={file} fonts={[]} /></StrictMode>;
  const first = await render(editor);
  expectInThread(first);
  first.rerender(editor);
  first.unmount();
  expectInThread(await render(editor));
  expect(warn.mock.calls).toEqual([[warnings.legacy]]);
});
