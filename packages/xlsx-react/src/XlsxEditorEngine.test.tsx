import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, describe, expect, it, mock, spyOn } from 'bun:test';
import * as xlsx from '@betteroffice/xlsx';
import { runInNewContext } from 'node:vm';
import { renderToString } from 'react-dom/server';
import { createRef, StrictMode, useEffect, useState } from 'react';
import type { XlsxInThreadEditorProps } from './XlsxEditor';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import { xlsxCommandController } from './commands/createXlsxCommandStore';
import { defineXlsxPlugin } from './plugins/defineXlsxPlugin';
import type { XlsxPluginError } from './plugins/types';
import { LEGACY_SYNC_API } from './runtimeOptions';
import { XlsxWorkerEditorChunkLoadError } from './worker/XlsxWorkerEditorChunkLoadError';
import { MOUNTED } from './__fixtures__/mounted';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
const file = new Uint8Array([1, 2, 3]);
const restorers: (() => void)[] = [];
const warn = mock((..._messages: unknown[]) => {});
let editorInstances = 0;
const mounts = mock(() => {});
const unmounts = mock(() => {});

type MarkerProps = Pick<XlsxInThreadEditorProps, 'readOnly' | 'plugins' | 'pluginGrants' | 'onPluginError' | 'onReady'> & {
  backend?: 'legacy' | 'peerless'; file?: Uint8Array;
};
const workerEditor = mock((props: MarkerProps) => {
  const [instance] = useState(() => ++editorInstances);
  const [backend] = useState(() => props.backend ?? 'legacy');
  useEffect(() => {
    mounts();
    const cleanup = props.onReady?.({ mediaBytes: async () => undefined } as unknown as Parameters<NonNullable<MarkerProps['onReady']>>[0]);
    return () => {
      unmounts();
      if (typeof cleanup === 'function') cleanup();
    };
  }, []);
  return <div data-testid="worker-editor" data-instance={instance}
    data-read-only={props.readOnly ?? false} data-plugins={props.plugins?.length ?? 0} data-backend={backend} />;
});
const prefetchPeerlessXlsxEditor = mock(() => {});
mock.module('./worker/XlsxWorkerEditor', () => ({ XlsxWorkerEditor: workerEditor, prefetchPeerlessXlsxEditor }));
mock.module('./worker/LegacyXlsxWorkerEditor', () => ({ LegacyXlsxWorkerEditor: workerEditor }));
mock.module('./viewer/XlsxSessionViewer', () => ({
  XlsxSessionViewer: (props: MarkerProps) => <div data-testid="worker-viewer"
    data-read-only={props.readOnly} data-plugins={props.plugins?.length ?? 0} />,
}));
const { resetXlsxEngineWarningsForTests } = await import('./engineWarnings');
const { XlsxEditor } = await import('./XlsxEditor');
const { xlsxEditorLoaders } = await import('./XlsxEditorLoader');
const originalLoaders = { ...xlsxEditorLoaders };

function availableWorker() {
  Object.defineProperty(globalThis, 'Worker', { configurable: true, writable: true, value: class {} });
}

function expectInThread(view: ReturnType<typeof render>) {
  expect(view.queryByTestId('worker-editor')).toBeNull();
  expect(view.queryByTestId('worker-viewer')).toBeNull();
  expect(view.getByTestId('xlsx-scroll')).toBeDefined();
}

function inThreadWorkbook() {
  const info = { sheetIds: ['sheet:0'], sheetNames: ['Sheet'], activeSheet: 0,
    contentWidth: 4000, contentHeight: 6000, frozenRows: 0, frozenCols: 0, initialScrollX: 0, initialScrollY: 0 };
  const displayList = mock((): xlsx.DisplayList => ({ width: 800, height: 600, commands: [] }));
  const handle = {
    sheetInfo: () => info, sheetCount: () => 1,
    cell: () => ({ a1: 'A1', input: '', isFormula: false }),
    onUpdate: () => () => {}, listProposals: () => [], dispose: mock(() => {}),
    historyState: () => ({ canUndo: true, canRedo: false }),
    selectionFormatting: () => null, mergedRanges: () => [],
    version: () => '0', displayList,
  } as unknown as xlsx.WorkbookHandle;
  const init = spyOn(xlsx, 'initWasm').mockResolvedValue(undefined);
  const open = spyOn(xlsx, 'openWorkbook').mockReturnValue(handle);
  restorers.push(() => open.mockRestore(), () => init.mockRestore());
  return { open, init, displayList, handle };
}

function inThreadPainting() {
  const frames = new Map<number, FrameRequestCallback>();
  let nextFrame = 0;
  const originalRaf = globalThis.requestAnimationFrame;
  const originalCancel = globalThis.cancelAnimationFrame;
  globalThis.requestAnimationFrame = (callback) => { const id = ++nextFrame; frames.set(id, callback); return id; };
  globalThis.cancelAnimationFrame = (id) => { frames.delete(id); };
  restorers.push(() => {
    globalThis.requestAnimationFrame = originalRaf;
    globalThis.cancelAnimationFrame = originalCancel;
  });
  for (const [name, value] of [['clientWidth', 800], ['clientHeight', 600]] as const) {
    const original = Object.getOwnPropertyDescriptor(HTMLElement.prototype, name);
    Object.defineProperty(HTMLElement.prototype, name, { configurable: true, get: () => value });
    restorers.push(() => {
      if (original) Object.defineProperty(HTMLElement.prototype, name, original);
      else Reflect.deleteProperty(HTMLElement.prototype, name);
    });
  }
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({} as CanvasRenderingContext2D);
  const paint = spyOn(xlsx, 'paintDisplayList').mockImplementation(() => {});
  restorers.push(() => context.mockRestore(), () => paint.mockRestore());
  return { tick: async () => act(async () => {
    const callbacks = [...frames.values()];
    frames.clear();
    for (const callback of callbacks) callback(0);
  }) };
}

beforeEach(() => {
  resetXlsxEngineWarningsForTests();
  const originalCanvas = Object.getOwnPropertyDescriptor(globalThis, 'OffscreenCanvas');
  Object.defineProperty(globalThis, 'OffscreenCanvas', { configurable: true, writable: true, value: class {} });
  restorers.push(() => {
    if (originalCanvas) Object.defineProperty(globalThis, 'OffscreenCanvas', originalCanvas);
    else Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
  });
  const originalWorker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  availableWorker();
  const warning = spyOn(console, 'warn').mockImplementation(warn);
  const init = spyOn(xlsx, 'initWasm').mockImplementation(() => new Promise(() => {}));
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
  restorers.push(() => {
    if (originalWorker) Object.defineProperty(globalThis, 'Worker', originalWorker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  }, () => warning.mockRestore(), () => init.mockRestore(), () => context.mockRestore());
  warn.mockClear();
  workerEditor.mockClear();
  prefetchPeerlessXlsxEditor.mockClear();
  mounts.mockClear();
  unmounts.mockClear();
  editorInstances = 0;
});
afterEach(async () => {
  await act(async () => { cleanup(); });
  for (const restore of restorers.reverse()) restore();
  restorers.length = 0;
  Object.assign(xlsxEditorLoaders, originalLoaders);
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

describe('XlsxEditor engine dispatch', () => {
  it('renders bytes on a server without a Blob constructor', () => {
    const original = Object.getOwnPropertyDescriptor(globalThis, 'Blob');
    try {
      Reflect.deleteProperty(globalThis, 'Blob');
      expect(() => renderToString(<XlsxEditor file={file} />)).not.toThrow();
    } finally {
      if (original) Object.defineProperty(globalThis, 'Blob', original);
    }
  });

  it('passes views through synchronously, wraps buffers once and treats null as omitted', () => {
    const view = render(<XlsxEditor />);
    const current = () => workerEditor.mock.calls[workerEditor.mock.calls.length - 1]![0].file;
    expect(current()).toBeUndefined();
    view.rerender(<XlsxEditor file={null} />);
    expect(current()).toBeUndefined();
    const foreign: Uint8Array = runInNewContext('new Uint8Array([1, 2, 3])');
    for (const input of [foreign, Buffer.from(file), file.subarray(1)]) {
      workerEditor.mockClear();
      view.rerender(<XlsxEditor file={input} />);
      expect(workerEditor).toHaveBeenCalledTimes(1);
      expect(current()).toBe(input);
    }
    view.rerender(<XlsxEditor file={file.buffer} />);
    const wrapped = current();
    expect(wrapped?.buffer).toBe(file.buffer);
    view.rerender(<XlsxEditor file={file.buffer} readOnly />);
    expect(current()).toBe(wrapped);
  });

  for (const route of ['default', 'in-thread', 'legacy'] as const) {
    it(`opens each binary input on the ${route} route`, async () => {
      const { open } = inThreadWorkbook();
      const foreign: ArrayBuffer = runInNewContext('(bytes) => new Uint8Array(bytes).buffer')([...file]);
      expect(foreign).not.toBeInstanceOf(ArrayBuffer);
      for (const input of [file, file.buffer, foreign, new Blob([file]), new File([file], 'book.xlsx')]) {
        const ready = mock(() => {});
        const view = render(route === 'legacy' ? <XlsxEditor legacySyncApi file={input} onReady={ready} />
          : <XlsxEditor file={input} experimentalWorkerOpen={route === 'in-thread' ? false : undefined} onReady={ready} />);
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
        const received = route === 'default' ? workerEditor.mock.calls[0]![0].file : open.mock.calls[0]![0];
        expect(received).toBeInstanceOf(Uint8Array);
        expect(received).toEqual(file);
        if (input === file) expect(received).toBe(input);
        view.unmount();
        workerEditor.mockClear();
        open.mockClear();
      }
    }, 30_000);
  }

  it('reads one File once and opens it once under StrictMode', async () => {
    const { open } = inThreadWorkbook();
    const input = new File([file], 'book.xlsx');
    const read = spyOn(input, 'arrayBuffer');
    restorers.push(() => read.mockRestore());
    const ready = mock(() => {});
    const ui = (readOnly: boolean) => <StrictMode><XlsxEditor file={input} readOnly={readOnly}
      experimentalWorkerOpen={false} onReady={ready} /></StrictMode>;
    const view = render(ui(false));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    view.rerender(ui(true));
    expect(read).toHaveBeenCalledTimes(1);
    expect(open).toHaveBeenCalledTimes(1);
    expect(ready).toHaveBeenCalledTimes(1);
    expect(prefetchPeerlessXlsxEditor).not.toHaveBeenCalled();
  });

  function pendingBlob() {
    let resolve!: (buffer: ArrayBuffer) => void;
    let reject!: (error: Error) => void;
    const pending = new Promise<ArrayBuffer>((done, fail) => { resolve = done; reject = fail; });
    const arrayBuffer = mock(() => pending);
    return { file: { arrayBuffer } as unknown as Blob, arrayBuffer, resolve, reject };
  }

  it('retires the old editor immediately and ignores a late Blob after replacement', async () => {
    const cleanupReady = mock(() => {});
    const ready = mock(() => cleanupReady);
    const onError = mock(() => {});
    const first = pendingBlob();
    const next = pendingBlob();
    const ui = (input: Uint8Array | Blob) => <XlsxEditor file={input} loadingIndicator="Reading" onReady={ready} onError={onError} />;
    const view = render(ui(file));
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
    expect(workerEditor.mock.calls[workerEditor.mock.calls.length - 1]![0].file).toEqual(file);
    expect(ready).toHaveBeenCalledTimes(2);
    expect(onError).not.toHaveBeenCalled();
  });

  it('prefetches during a read and ignores rejected reads after replacement and unmount', async () => {
    const first = pendingBlob();
    const next = pendingBlob();
    const onError = mock(() => {});
    const view = render(<XlsxEditor file={first.file} onError={onError} />);
    expect(view.container.textContent).toBe('');
    await waitFor(() => expect(first.arrayBuffer).toHaveBeenCalledTimes(1));
    expect(prefetchPeerlessXlsxEditor).toHaveBeenCalled();
    view.rerender(<XlsxEditor file={next.file} onError={onError} />);
    await waitFor(() => expect(next.arrayBuffer).toHaveBeenCalledTimes(1));
    await act(async () => { first.reject(new Error('stale')); });
    view.unmount();
    await act(async () => { next.reject(new Error('unmounted')); });
    expect(onError).not.toHaveBeenCalled();
    expect(workerEditor).not.toHaveBeenCalled();
  });

  it('reports only the current read error to the latest handler and retries after null', async () => {
    const input = pendingBlob();
    const failure = new DOMException('Cannot read', 'NotReadableError');
    const stale = mock(() => {});
    const current = mock((_error: Error) => { throw new Error('host'); });
    const ready = mock(() => {});
    const ui = (onError: (error: Error) => void) => <StrictMode>
      <XlsxEditor file={input.file} onError={onError} onReady={ready} />
    </StrictMode>;
    const view = render(ui(stale));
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
    view.rerender(<StrictMode><XlsxEditor file={null} /></StrictMode>);
    expect(view.queryByRole('alert')).toBeNull();
    input.arrayBuffer.mockResolvedValue(file.buffer);
    view.rerender(ui(current));
    await waitFor(() => expect(workerEditor.mock.calls.some(([props]) => props.file?.[0] === file[0])).toBe(true));
    expect(input.arrayBuffer).toHaveBeenCalledTimes(2);
    expect(current).toHaveBeenCalledTimes(1);
  });

  it('recovers from a thrown read when given a different Blob', async () => {
    const failure = new Error('unreadable');
    const input = { arrayBuffer() { throw failure; } } as unknown as Blob;
    const onError = mock((_error: Error) => {});
    const view = render(<XlsxEditor file={input} onError={onError} />);
    await waitFor(() => expect(view.getByRole('alert').dataset.failure).toBe('open'));
    await waitFor(() => expect(onError.mock.calls).toEqual([[failure]]));
    view.rerender(<XlsxEditor file={new Blob([file])} onError={onError} />);
    await waitFor(() => expect(workerEditor).toHaveBeenCalled());
    expect(view.queryByRole('alert')).toBeNull();
    expect(onError).toHaveBeenCalledTimes(1);
  });

  it('mounts the default worker-only editor without a main-thread engine', () => {
    const host = inThreadWorkbook();
    const view = render(<XlsxEditor file={file} />);
    expect(view.getByTestId('worker-editor').getAttribute('data-backend')).toBe('peerless');
    expect(host.open).not.toHaveBeenCalled();
    expect(host.init).not.toHaveBeenCalled();
    expect(warn).not.toHaveBeenCalled();
  });

  it('mounts the hybrid only with legacySyncApi and experimentalWorkerOpen and warns once across remounts', async () => {
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen file={file} />);
    await waitFor(() => expect(view.getByTestId('worker-editor').getAttribute('data-backend')).toBe('legacy'));
    view.unmount();
    const remount = render(<XlsxEditor legacySyncApi experimentalWorkerOpen file={file} />);
    await waitFor(() => expect(remount.getByTestId('worker-editor').getAttribute('data-backend')).toBe('legacy'));
    expect(warn).toHaveBeenCalledTimes(1);
    expect(warn.mock.calls[0]?.[0]).toContain('removed in 1.0.0');
  });

  it('mounts the hybrid editor for a read-only workbook that allows host proposals', async () => {
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly allowHostProposals file={file} />);
    await waitFor(() => expect(view.getByTestId('worker-editor').getAttribute('data-read-only')).toBe('true'));
    expect(view.queryByTestId('worker-viewer')).toBeNull();
    view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file} />);
    expect(view.getByTestId('worker-editor')).toBeDefined();
  });

  it('mounts the hybrid viewer for a read-only workbook without host proposals', async () => {
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file} />);
    await waitFor(() => expect(view.getByTestId('worker-viewer')).toBeDefined());
    expect(view.queryByTestId('worker-editor')).toBeNull();
  });

  it('reports each plugin once in the legacy read-only worker viewer', async () => {
    const plugins = ['acme.first', 'acme.second'].map((id) => defineXlsxPlugin({ id, createState: () => null }));
    const errors: XlsxPluginError[] = [];
    const view = render(<StrictMode><XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
      plugins={plugins} onPluginError={(error) => { errors.push(error); }} /></StrictMode>);
    await waitFor(() => expect(errors).toHaveLength(2));
    expect(view.getByTestId('worker-viewer')).toBeDefined();
    expect(view.queryByTestId('worker-editor')).toBeNull();
    expect(errors).toMatchObject(plugins.map((plugin) => ({
      pluginId: plugin.id, generation: null, phase: 'definition', error: { code: 'unsupported-policy' },
    })));
    await act(async () => {
      view.rerender(<StrictMode><XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
        plugins={plugins} onPluginError={(error) => { errors.push(error); }} /></StrictMode>);
    });
    expect(errors).toHaveLength(2);
  });

  it('reports once when the host rerenders with a new plugins array from onPluginError', async () => {
    const errors: XlsxPluginError[] = [];
    function Host() {
      const [, setCount] = useState(0);
      return <XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
        plugins={[defineXlsxPlugin({ id: 'acme.inline', createState: () => null })]}
        onPluginError={(error) => { errors.push(error); setCount((value) => value + 1); }} />;
    }
    render(<Host />);
    await waitFor(() => expect(errors).toHaveLength(1));
    await act(async () => { await new Promise((resolve) => setTimeout(resolve, 50)); });
    expect(errors).toHaveLength(1);
  });

  it('reports a plugin again in the legacy viewer after it is removed and re-added', async () => {
    const [first, second] = ['acme.first', 'acme.second'].map((id) => defineXlsxPlugin({ id, createState: () => null }));
    const errors: XlsxPluginError[] = [];
    const onPluginError = (error: XlsxPluginError) => { errors.push(error); };
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
      plugins={[first!, second!]} onPluginError={onPluginError} />);
    await waitFor(() => expect(errors).toHaveLength(2));
    await act(async () => {
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
        plugins={[first!]} onPluginError={onPluginError} />);
    });
    expect(errors).toHaveLength(2);
    await act(async () => {
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
        plugins={[first!, second!]} onPluginError={onPluginError} />);
    });
    expect(errors).toHaveLength(3);
    expect(errors[2]?.pluginId).toBe('acme.second');
  });

  it('reports plugins again in the legacy viewer when the file changes', async () => {
    const plugins = ['acme.first', 'acme.second'].map((id) => defineXlsxPlugin({ id, createState: () => null }));
    const errors: XlsxPluginError[] = [];
    const onPluginError = (error: XlsxPluginError) => { errors.push(error); };
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
      plugins={plugins} onPluginError={onPluginError} />);
    await waitFor(() => expect(errors).toHaveLength(2));
    await act(async () => {
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={new Uint8Array([4, 5, 6])}
        plugins={plugins} onPluginError={onPluginError} />);
    });
    expect(view.getByTestId('worker-viewer')).toBeDefined();
    expect(errors).toHaveLength(4);
    expect(errors.slice(2).map((error) => error.pluginId)).toEqual(['acme.first', 'acme.second']);
  });

  it('reports a plugin again in the legacy viewer when its revision changes', async () => {
    const errors: XlsxPluginError[] = [];
    const onPluginError = (error: XlsxPluginError) => { errors.push(error); };
    const withRevision = (revision?: string | number) =>
      [defineXlsxPlugin({ id: 'acme.revised', revision, createState: () => null })];
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
      plugins={withRevision(1)} onPluginError={onPluginError} />);
    await waitFor(() => expect(errors).toHaveLength(1));
    for (const [revision, count] of [[2, 2], ['2', 3], [undefined, 4], ['', 5], ['', 5]] as const) {
      await act(async () => {
        view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
          plugins={withRevision(revision)} onPluginError={onPluginError} />);
      });
      expect(errors).toHaveLength(count);
    }
    expect(errors.every((error) => error.pluginId === 'acme.revised')).toBe(true);
  });

  it('reports duplicate id and revision entries once in the legacy viewer', async () => {
    const plugins = [1, 2].map(() => defineXlsxPlugin({ id: 'acme.twin', revision: 1, createState: () => null }));
    const errors: XlsxPluginError[] = [];
    const onPluginError = (error: XlsxPluginError) => { errors.push(error); };
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
      plugins={plugins} onPluginError={onPluginError} />);
    await waitFor(() => expect(errors).toHaveLength(1));
    await act(async () => {
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
        plugins={[...plugins]} onPluginError={onPluginError} />);
    });
    expect(errors).toHaveLength(1);
    expect(errors[0]?.pluginId).toBe('acme.twin');
  });

  it('reports again in the legacy viewer for a new file opened after editor mode', async () => {
    const plugins = ['acme.first', 'acme.second'].map((id) => defineXlsxPlugin({ id, createState: () => null }));
    const errors: XlsxPluginError[] = [];
    const onPluginError = (error: XlsxPluginError) => { errors.push(error); };
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file}
      plugins={plugins} onPluginError={onPluginError} />);
    await waitFor(() => expect(errors).toHaveLength(2));
    await act(async () => {
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen file={file}
        plugins={plugins} onPluginError={onPluginError} />);
    });
    await waitFor(() => expect(view.getByTestId('worker-editor')).toBeDefined());
    expect(errors).toHaveLength(2);
    await act(async () => {
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={new Uint8Array([4, 5, 6])}
        plugins={plugins} onPluginError={onPluginError} />);
    });
    await waitFor(() => expect(view.getByTestId('worker-viewer')).toBeDefined());
    expect(errors).toHaveLength(4);
  });

  it('logs unsupported legacy viewer plugins when onPluginError is absent', async () => {
    const plugins = ['acme.first', 'acme.second'].map((id) => defineXlsxPlugin({ id, createState: () => null }));
    const messages: unknown[][] = [];
    const originalError = console.error;
    console.error = (...args: unknown[]) => { messages.push(args); };
    try {
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file} plugins={plugins} />);
      await waitFor(() => expect(messages).toHaveLength(2));
      expect(view.getByTestId('worker-viewer')).toBeDefined();
      expect(messages.map(([message]) => message)).toEqual(plugins.map((plugin) =>
        `[XlsxEditor] plugin "${plugin.id}" failed (definition)`));
      for (const [, error] of messages) expect(error).toMatchObject({ code: 'unsupported-policy' });
      await act(async () => {
        view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen readOnly file={file} plugins={plugins} />);
      });
      expect(messages).toHaveLength(2);
      view.unmount();
    } finally {
      console.error = originalError;
    }
  });

  it('runs the in-thread engine for legacySyncApi without experimentalWorkerOpen', async () => {
    const view = render(<XlsxEditor legacySyncApi file={file} />);
    await waitFor(() => expectInThread(view), MOUNTED);
    view.rerender(<XlsxEditor legacySyncApi file={file} readOnly />);
    expectInThread(view);
    expect(mounts).not.toHaveBeenCalled();
    expect(warn).toHaveBeenCalledTimes(1);
    expect(warn.mock.calls[0]?.[0]).toContain('removed in 1.0.0');
  });

  it('keeps experimentalWorkerOpen=true on the async default', () => {
    const view = render(<XlsxEditor file={file} experimentalWorkerOpen />);
    expect(view.getByTestId('worker-editor').getAttribute('data-backend')).toBe('peerless');
    expect(warn).not.toHaveBeenCalled();
  });

  const missingWorkerWarning = '[XlsxEditor] `Worker` is not available in this environment; using the deprecated in-thread engine.';
  for (const [missing, warning] of [
    [['Worker'], missingWorkerWarning],
    [['OffscreenCanvas'], '[XlsxEditor] `OffscreenCanvas` is not available in this environment; using the deprecated in-thread engine.'],
    [['Worker', 'OffscreenCanvas'], missingWorkerWarning],
    [[], '[XlsxEditor] `experimentalWorkerOpen={false}` selects the deprecated in-thread engine. Omit it and `legacySyncApi` to use the worker-owned async editor.'],
  ] as const) {
    it(`falls back to the in-thread async API for ${missing.join(' and ') || 'experimentalWorkerOpen={false}'} and warns once`, async () => {
      for (const capability of missing) Reflect.deleteProperty(globalThis, capability);
      const host = inThreadWorkbook();
      const ready = mock((_api: XlsxAsyncEditorApi) => {});
      const props = { file, onReady: ready, experimentalWorkerOpen: missing.length === 0 ? false : undefined };
      const view = render(<XlsxEditor {...props} />);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
      expectInThread(view);
      const api = ready.mock.calls[0]![0];
      expect(api.hydrated).toBe(true);
      expect('handle' in api).toBe(false);
      expect(api.save).toBeFunction();
      await api.whenHydrated();
      expect(host.open).toHaveBeenCalledTimes(1);
      await act(async () => { view.rerender(<XlsxEditor {...props} readOnly plugins={[]} />); });
      expect(ready).toHaveBeenCalledTimes(1);
      expect(host.open).toHaveBeenCalledTimes(1);
      view.unmount();
      render(<XlsxEditor {...props} />);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
      expect(warn.mock.calls).toEqual([[warning]]);
    });
  }

  for (const engine of ['legacy', 'inThread'] as const) {
    it(`opens the ${engine} lazy editor once across rerenders and cleans up on unmount`, async () => {
      const host = inThreadWorkbook();
      const dispose = mock(() => {});
      const ready = mock(() => dispose);
      const load = spyOn(xlsxEditorLoaders, engine);
      restorers.push(() => load.mockRestore());
      const props = engine === 'legacy' ? { file, [LEGACY_SYNC_API]: true as const }
        : { file, experimentalWorkerOpen: false as const };
      const view = render(<XlsxEditor {...props} onReady={ready} />);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
      expect(load).toHaveBeenCalledTimes(1);
      expect(host.open).toHaveBeenCalledTimes(1);
      await act(async () => { view.rerender(<XlsxEditor {...props} onReady={ready} readOnly plugins={[]} />); });
      expect(ready).toHaveBeenCalledTimes(1);
      expect(dispose).not.toHaveBeenCalled();
      expect(host.open).toHaveBeenCalledTimes(1);
      expect(load).toHaveBeenCalledTimes(1);
      view.unmount();
      expect(dispose).toHaveBeenCalledTimes(1);
    });

    for (const failure of ['rejected', 'thrown'] as const) {
      it(`reports a ${failure} ${engine} chunk once and retries after remount`, async () => {
        inThreadWorkbook();
        const cause = new TypeError('Chunk fetch failed');
        const load = spyOn(xlsxEditorLoaders, engine);
        if (failure === 'rejected') load.mockRejectedValueOnce(cause);
        else load.mockImplementationOnce(() => { throw cause; });
        const errors = spyOn(console, 'error').mockImplementation(() => {});
        restorers.push(() => load.mockRestore(), () => errors.mockRestore());
        const onError = mock((_error: Error) => { throw new Error('Host callback failed'); });
        const ready = mock(() => {});
        const props = engine === 'legacy' ? { file, [LEGACY_SYNC_API]: true as const }
          : { file, experimentalWorkerOpen: false as const };
        const failed = render(<StrictMode>
          {engine === 'legacy'
            ? <XlsxEditor file={file} {...{ [LEGACY_SYNC_API]: true as const }} onReady={ready} onError={onError} />
            : <XlsxEditor file={file} experimentalWorkerOpen={false} onReady={ready} onError={onError} style={{ height: 123 }} />}
        </StrictMode>);
        await waitFor(() => expect(failed.queryByTestId('xlsx-error')).not.toBeNull());
        expect(failed.getByRole('alert').getAttribute('data-failure')).toBe('load');
        if (engine !== 'legacy') expect(failed.getByRole('alert').style.height).toBe('123px');
        expect(onError).toHaveBeenCalledTimes(1);
        expect(onError.mock.calls[0]![0]).toBeInstanceOf(XlsxWorkerEditorChunkLoadError);
        expect(onError.mock.calls[0]![0]).toMatchObject({ code: 'chunk-load-failed', cause });
        expect(ready).not.toHaveBeenCalled();
        failed.unmount();
        render(<XlsxEditor {...props} onReady={ready} onError={onError} />);
        await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
        expect(load).toHaveBeenCalledTimes(2);
        expect(onError).toHaveBeenCalledTimes(1);
      });
    }

    it(`ignores a rejected ${engine} chunk after unmount`, async () => {
      let reject!: (cause: unknown) => void;
      const pending = new Promise<never>((_resolve, fail) => { reject = fail; });
      const load = spyOn(xlsxEditorLoaders, engine).mockReturnValue(pending);
      const errors = spyOn(console, 'error').mockImplementation(() => {});
      restorers.push(() => load.mockRestore(), () => errors.mockRestore());
      const onError = mock((_error: Error) => {});
      const props = engine === 'legacy' ? { file, [LEGACY_SYNC_API]: true as const }
        : { file, experimentalWorkerOpen: false as const };
      const view = render(<XlsxEditor {...props} onError={onError} />);
      await act(async () => {});
      expect(load).toHaveBeenCalledTimes(1);
      view.unmount();
      await act(async () => { reject(new TypeError('Unmounted chunk failure')); });
      expect(onError).not.toHaveBeenCalled();
      expect(errors).not.toHaveBeenCalled();
    });
  }

  it('shows the supplied indicator while the in-thread chunk loads and keeps the pending editor on rerender', async () => {
    const host = inThreadWorkbook();
    let resolve!: () => void;
    const pending = new Promise<void>((done) => { resolve = done; });
    const load = spyOn(xlsxEditorLoaders, 'inThread').mockImplementation(() => pending.then(originalLoaders.inThread));
    restorers.push(() => load.mockRestore());
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const props = { file, experimentalWorkerOpen: false as const, onReady: ready,
      loadingIndicator: <span>Opening workbook</span> };
    const view = render(<XlsxEditor {...props} />);
    expect(view.queryByText('Opening workbook')).not.toBeNull();
    view.rerender(<XlsxEditor {...props} readOnly plugins={[]} />);
    expect(view.queryByText('Opening workbook')).not.toBeNull();
    expect(host.open).not.toHaveBeenCalled();
    resolve();
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    expect(view.queryByText('Opening workbook')).toBeNull();
    expect(load).toHaveBeenCalledTimes(1);
    expect(host.open).toHaveBeenCalledTimes(1);
  });

  it('publishes the fallback API to a ref alone and exchanges it without reopening', async () => {
    const host = inThreadWorkbook();
    const ref = createRef<XlsxAsyncEditorApi>();
    const props = { file, experimentalWorkerOpen: false as const };
    const view = render(<XlsxEditor {...props} ref={ref} />);
    expect(ref.current).toBeNull();
    await waitFor(() => expect(ref.current?.hydrated).toBe(true), MOUNTED);
    const api = ref.current!;
    const callback = mock((_api: XlsxAsyncEditorApi | null) => {});
    view.rerender(<XlsxEditor {...props} ref={callback} />);
    expect(ref.current).toBeNull();
    expect(callback.mock.calls[0]![0]).toBe(api);
    expect(host.open).toHaveBeenCalledTimes(1);
    await api.flushPendingInput();
    expect(await api.readPositionAtPoint(-1, -1)).toBeNull();
    const reason = () => api.commands.getState('bold').disabledReason?.code;
    expect(reason()).not.toBe('cell-selection-required');
    await act(async () => { await api.clearSelection(); });
    expect(reason()).toBe('cell-selection-required');
    view.unmount();
    expect(callback).toHaveBeenLastCalledWith(null);
    await expect(api.clearSelection()).rejects.toMatchObject({ code: 'document-replaced' });
  });

  it('retains the worker-only session when readOnly and plugins change', () => {
    const ready = mock((_api: XlsxAsyncEditorApi) => {});
    const view = render(<XlsxEditor file={file} readOnly onReady={ready} />);
    const editor = view.getByTestId('worker-editor');
    view.rerender(<XlsxEditor file={file} plugins={[]} onReady={ready} />);
    expect(view.getByTestId('worker-editor')).toBe(editor);
    expect(mounts).toHaveBeenCalledTimes(1);
    expect(unmounts).not.toHaveBeenCalled();
  });

  for (const reason of ['Worker', 'OffscreenCanvas', 'experimentalWorkerOpen'] as const) {
    it(`rejects retired fallback commands after workbook replacement (${reason})`, async () => {
      if (reason !== 'experimentalWorkerOpen') Reflect.deleteProperty(globalThis, reason);
      const host = inThreadWorkbook();
      const undo = mock<xlsx.WorkbookHandle['undo']>(() => ({ applied: true, sheetInfo: host.handle.sheetInfo() }));
      const replacement = { ...host.handle, undo } as xlsx.WorkbookHandle;
      const ready = mock((_api: XlsxAsyncEditorApi) => {});
      const props = { onReady: ready, experimentalWorkerOpen: reason === 'experimentalWorkerOpen' ? false : undefined };
      const view = render(<XlsxEditor {...props} file={file} />);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
      const retired = ready.mock.calls[0]![0];
      const prepared = xlsxCommandController(retired.commands)!.prepare('undo');
      host.open.mockReturnValue(replacement);
      view.rerender(<XlsxEditor {...props} file={new Uint8Array([4, 5, 6])} />);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
      await expect(retired.whenHydrated()).rejects.toMatchObject({ code: 'document-replaced' });
      await expect(retired.commands.execute('undo', null)).rejects.toMatchObject({ code: 'document-replaced' });
      await expect(retired.commands.execute('bold', null)).rejects.toMatchObject({ code: 'document-replaced' });
      await expect(prepared.execute(null)).rejects.toMatchObject({ code: 'document-replaced' });
      expect(() => xlsxCommandController(retired.commands)!.prepare('undo')).toThrow('The workbook was replaced');
      expect(undo).not.toHaveBeenCalled();
      const current = ready.mock.calls[1]![0];
      await act(async () => {
        await expect(current.commands.execute('undo', null)).resolves.toMatchObject({ ok: true });
      });
      expect(undo).toHaveBeenCalledTimes(1);
      view.unmount();
      await expect(current.commands.execute('undo', null)).rejects.toMatchObject({ code: 'document-replaced' });
      expect(undo).toHaveBeenCalledTimes(1);
    });
  }

  it('opens default collaboration in the worker-only editor', () => {
    const host = inThreadWorkbook();
    const view = render(<XlsxEditor file={file} collaboration={{}} />);
    expect(view.getByTestId('worker-editor').getAttribute('data-backend')).toBe('peerless');
    expect(host.open).not.toHaveBeenCalled();
    expect(warn).not.toHaveBeenCalled();
  });

  it('keeps the explicit legacy in-thread API synchronous', async () => {
    inThreadWorkbook();
    const ready = mock((_api: xlsx.WorkbookHandle) => {});
    render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file} onReady={(api) => ready(api.handle)} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    expect(ready.mock.calls[0]![0].version()).toBe('0');
    expect(warn).toHaveBeenCalledTimes(2);
  });

  it('shows in-thread display failures without reopening', async () => {
    const host = inThreadWorkbook();
    const painting = inThreadPainting();
    const view = render(<XlsxEditor file={file} experimentalWorkerOpen={false} />);
    await waitFor(() => expect(host.displayList).toHaveBeenCalled(), MOUNTED);
    const failure = new Error('Rendering failed');
    host.displayList.mockImplementation(() => { throw failure; });
    act(() => fireEvent.scroll(view.getByTestId('xlsx-scroll')));
    await painting.tick();
    expect(host.open).toHaveBeenCalledTimes(1);
    expect(view.getByTestId('xlsx-render-error').textContent).toContain(failure.message);
  });
});
