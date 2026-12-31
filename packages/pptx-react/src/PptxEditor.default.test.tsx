import { FONT_FALLBACK_MESSAGE } from './fontFaces';
import { expect, mock, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { act, render, waitFor } from '@testing-library/react';
import { createRef, useCallback, useEffect, useState } from 'react';
import type { AsyncCollaborationReplica } from '@betteroffice/pptx';
import { CollaborationProvider, type CollaborationTransportEvent } from '@betteroffice/pptx';
import { deck, fonts, open, story } from './worker/peerlessTestHarness';
import * as wasm from '../../pptx/src/wasm/loader';
import { workerEditorSessionOpener } from './worker/useEditableSessionPresentation';
import { peerlessSessionOpener } from './worker/usePeerlessPresentation';
import { PptxEditor } from './PptxEditor';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import * as peerlessEditorApi from './worker/createPeerlessEditorApi';
import { resetPptxEngineWarningsForTests } from './engineWarnings';

for (const worker of [true, false]) {
  test(`${worker ? 'worker' : 'in-thread'} editor shows how to reconnect when sharing ends`, async () => {
    let notify!: (event: { status: string; ended?: 'reload' }) => void;
    const plain = { peers: [], setCursor() {}, onPresence: () => () => {}, ended: 'retry' };
    const source = {
      ...plain,
      onStatus(listener: typeof notify) { notify = listener; return () => {}; },
      connect() { notify({ status: 'connecting' }); },
    };
    const ui = (presence: typeof plain, readOnly = false) => <PptxEditor fonts={[]} experimentalWorkerOpen={worker}
      showToolbar={false} readOnly={readOnly} collaboration={{ clientId: 41, presence }} />;
    const view = render(ui(source));
    const line = await view.findByTestId('connection-ended');
    expect(line.getAttribute('role')).toBe('status');
    expect(line.textContent).toContain('What you type now');
    act(() => view.getByRole('button', { name: 'Connect again' }).click());
    expect(view.queryByTestId('connection-ended')).toBeNull();
    act(() => notify({ status: 'disconnected', ended: 'reload' }));
    expect(view.getByTestId('connection-ended').textContent).toContain('Save a copy first.');
    expect(view.getByRole('button', { name: 'Reload page' })).toBeTruthy();
    view.rerender(ui(source, true));
    expect(view.getByTestId('connection-ended').textContent).toContain('Save a copy first.');
    expect(view.queryByRole('button', { name: 'Reload page' })).toBeNull();
    view.rerender(ui(plain));
    expect(view.getByRole('application', { name: 'Presentation slide editor' })).toBeTruthy();
    expect(view.queryByTestId('connection-ended')).toBeNull();
  });
}

test('default readiness uses one worker engine and no eager main-thread engine', async () => {
  const hybrid = spyOn(workerEditorSessionOpener, 'open');
  const engines = spyOn(wasm, 'openPresentation');
  const warn = spyOn(console, 'warn');
  try {
    const { api, view } = await open();
    expect(view.getByTestId('pptx-worker-editor')).toBeTruthy();
    expect(hybrid).not.toHaveBeenCalled();
    expect(engines).toHaveBeenCalledTimes(1);
    expect(warn).not.toHaveBeenCalled();
    expect(() => Reflect.get(api, 'handle')).toThrow('handleAsync');
    expect(() => Reflect.get(api, 'handle')).toThrow('legacySyncApi');
    expect(await api.save()).toBeInstanceOf(Uint8Array);
    expect(await api.saveAsync()).toBeInstanceOf(Uint8Array);
    expect((await story(api)).paragraphs).not.toHaveLength(0);
  } finally { hybrid.mockRestore(); engines.mockRestore(); warn.mockRestore(); }
});

test('save hands its bytes to onSave once without downloading, like the deprecated saveAsync alias', async () => {
  const onSave = mock((_bytes: Uint8Array) => {});
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  try {
    const { api } = await open({ onSave });
    const saved = await api.save();
    expect(saved).toBeInstanceOf(Uint8Array);
    expect(saved.byteLength).toBeGreaterThan(0);
    expect(onSave).toHaveBeenCalledTimes(1);
    expect(onSave.mock.calls[0]![0]).toBe(saved);
    expect(click).not.toHaveBeenCalled();
    expect(await api.saveAsync()).toEqual(saved);
    expect(onSave).toHaveBeenCalledTimes(2);
    expect(click).not.toHaveBeenCalled();
  } finally { click.mockRestore(); }
});

test('a frozen editor api still saves and notifies onSave once', async () => {
  const onSave = mock((_bytes: Uint8Array) => {});
  const { api } = await open({ onSave });
  Object.freeze(api);
  await expect(Promise.resolve().then(() => api.save())).resolves.toBeInstanceOf(Uint8Array);
  expect(onSave).toHaveBeenCalledTimes(1);
});

test('the editor api save property is the notifying one and its shape matches the raw api', async () => {
  const created = spyOn(peerlessEditorApi, 'createPeerlessEditorApi');
  try {
    const onSave = mock((_bytes: Uint8Array) => {});
    const { api } = await open({ onSave });
    const raw = created.mock.results[created.mock.results.length - 1]!.value as PptxAsyncEditorApi;
    expect(api).not.toBe(raw);
    for (const key of ['save', 'saveAsync'] as const) {
      const descriptor = Object.getOwnPropertyDescriptor(api, key)!;
      expect(descriptor.value).toBe(api[key]);
      expect(descriptor.value).not.toBe(raw[key]);
    }
    expect(await Object.getOwnPropertyDescriptor(api, 'save')!.value()).toBeInstanceOf(Uint8Array);
    expect(onSave).toHaveBeenCalledTimes(1);
    expect(await Object.getOwnPropertyDescriptor(api, 'saveAsync')!.value()).toBeInstanceOf(Uint8Array);
    expect(onSave).toHaveBeenCalledTimes(2);
    expect(Object.keys(api)).toEqual(Object.keys(raw));
    expect(Reflect.ownKeys(api)).toEqual(Reflect.ownKeys(raw));
    for (const key of Reflect.ownKeys(raw)) expect(key in api).toBe(true);
    expect('x' in api).toBe('x' in raw);
    for (const key of ['commands', 'hydrated', 'failure', 'handle'] as const) {
      expect(typeof Object.getOwnPropertyDescriptor(api, key)!.get).toBe('function');
    }
    expect(api.hydrated).toBe(true);
  } finally { created.mockRestore(); }
});

for (const experimentalWorkerOpen of [undefined, false] as const) {
  const engine = experimentalWorkerOpen === false ? 'in-thread' : 'default';
  test(`${engine} ref shares the ready API and clears between presentations`, async () => {
    const ref = createRef<PptxAsyncEditorApi>();
    const onSave = mock((_bytes: Uint8Array) => {});
    const cleanup = mock(() => {});
    const onReady = mock((api: PptxAsyncEditorApi) => {
      expect(ref.current).toBe(api);
      return cleanup;
    });
    const file = await deck();
    const props = { fonts, experimentalWorkerOpen, ref, onReady, onSave };
    const view = render(<PptxEditor {...props} file={file} />);
    expect(ref.current).toBeNull();
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
    const first = onReady.mock.calls[0]![0];
    expect(ref.current).toBe(first);
    const saved = await ref.current!.save();
    expect(onSave).toHaveBeenCalledTimes(1);
    expect(onSave.mock.calls[0]![0]).toBe(saved);
    view.rerender(<PptxEditor {...props} file={file.slice()} />);
    expect(ref.current).toBeNull();
    expect(cleanup).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(2));
    expect(ref.current).toBe(onReady.mock.calls[1]![0]);
    expect(ref.current).not.toBe(first);
    view.unmount();
    expect(ref.current).toBeNull();
    expect(cleanup).toHaveBeenCalledTimes(2);
  });

  test(`${engine} publishes to a ref alone and switches refs without reopening`, async () => {
    const props = { fonts, experimentalWorkerOpen, file: await deck() };
    const ref = createRef<PptxAsyncEditorApi>();
    const detach = mock(() => {});
    const callback = mock((_api: PptxAsyncEditorApi | null) => detach);
    const engines = spyOn(wasm, 'openPresentation');
    try {
      const view = render(<PptxEditor {...props} ref={ref} />);
      await waitFor(() => expect(ref.current?.hydrated).toBe(true));
      const api = ref.current;
      view.rerender(<PptxEditor {...props} ref={callback} />);
      expect(ref.current).toBeNull();
      expect(callback.mock.calls[0]![0]).toBe(api);
      view.rerender(<PptxEditor {...props} ref={ref} />);
      expect(detach).toHaveBeenCalledTimes(1);
      expect(callback).toHaveBeenCalledTimes(1);
      expect(ref.current).toBe(api);
      expect(engines).toHaveBeenCalledTimes(1);
      view.unmount();
      expect(ref.current).toBeNull();
    } finally { engines.mockRestore(); }
  });
}

for (const operation of ['handle', 'host'] as const) {
  test(`onReady ${operation} failures reach onError and the console once`, async () => {
    const initial = await open();
    initial.view.unmount();
    const diagnostic = spyOn(console, 'error').mockImplementation(() => {});
    const hostError = new Error('Host initialization failed');
    const onError = mock((_error: Error) => { throw new Error('Host error handler failed'); });
    const onReady = mock((api: PptxAsyncEditorApi) => {
      if (operation === 'handle') Reflect.get(api, 'handle');
      throw hostError;
    });
    const view = render(<PptxEditor fonts={[]} file={initial.bytes} onReady={onReady} onError={onError} />);
    try {
      await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
      await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
      const error = onError.mock.calls[0][0];
      if (operation === 'host') expect(error).toBe(hostError);
      else expect(error.message).toContain('legacySyncApi');
      expect(diagnostic.mock.calls.filter((call) => call.includes(error))).toHaveLength(1);
      await act(async () => { view.rerender(<PptxEditor fonts={[]} file={initial.bytes} onReady={onReady} onError={onError} />); });
      expect(onReady).toHaveBeenCalledTimes(1);
      expect(onError).toHaveBeenCalledTimes(1);
    } finally { view.unmount(); diagnostic.mockRestore(); }
  });
}

for (const capability of ['Worker', 'OffscreenCanvas'] as const) {
  test(`missing ${capability} keeps the fallback replica and provider stable when presence arrives`, async () => {
    const initial = await open();
    initial.view.unmount();
    const descriptor = Object.getOwnPropertyDescriptor(globalThis, capability);
    Object.defineProperty(globalThis, capability, { configurable: true, value: undefined });
    const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
    const publications: (AsyncCollaborationReplica | null)[] = [];
    const providers: CollaborationProvider[] = [];
    const apis: PptxAsyncEditorApi[] = [];
    const errors: Error[] = [];
    let connections = 0;
    let disconnections = 0;
    function Host() {
      const [replica, setReplica] = useState<AsyncCollaborationReplica | null>(null);
      const [presence, setPresence] = useState<CollaborationProvider>();
      const publish = useCallback((value: AsyncCollaborationReplica | null) => {
        publications.push(value);
        if (publications.length < 10) setReplica(value);
      }, []);
      useEffect(() => {
        if (!replica) return;
        const listeners = new Set<(event: CollaborationTransportEvent) => void>();
        const provider = new CollaborationProvider(replica, {
          connect() { connections++; for (const listener of listeners) listener({ type: 'open' }); },
          disconnect() { disconnections++; },
          send() { return true; },
          onEvent(listener) { listeners.add(listener); return () => { listeners.delete(listener); }; },
        });
        providers.push(provider);
        setPresence(provider);
        provider.connect();
        return () => { provider.destroy(); setPresence(undefined); };
      }, [replica]);
      return <PptxEditor fonts={fonts} file={initial.bytes} collaboration={{ clientId: 700, onReplica: publish, presence }}
        onReady={(api) => { apis.push(api); }} onError={(error) => { errors.push(error); }} />;
    }
    const view = render(<Host />);
    try {
      await waitFor(() => expect(providers.length).toBeGreaterThan(0));
      await act(async () => { view.rerender(<Host />); await new Promise((resolve) => setTimeout(resolve, 20)); });
      expect(publications).toHaveLength(1);
      expect(providers).toHaveLength(1);
      expect(connections).toBe(1);
      expect(disconnections).toBe(0);
      expect(apis).toHaveLength(1);
      expect(errors).toEqual([]);
      expect(await publications[0]!.encodeStateVector()).toBeInstanceOf(Uint8Array);
      expect(await apis[0]!.saveAsync()).toBeInstanceOf(Uint8Array);
      view.unmount();
      expect(publications).toEqual([expect.anything(), null]);
      expect(disconnections).toBe(1);
    } finally {
      view.unmount();
      if (descriptor) Object.defineProperty(globalThis, capability, descriptor);
      else Reflect.deleteProperty(globalThis, capability);
    }
  });
}

test('in-thread room changes connect a desktop-style provider host without a disposed replica', async () => {
  const initial = await open();
  initial.view.unmount();
  const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
  const providers: { roomId: string; replica: AsyncCollaborationReplica; provider: CollaborationProvider }[] = [];
  const connections: string[] = [];
  const disconnections: string[] = [];
  const releases: Promise<unknown>[] = [];
  const errors: Error[] = [];
  function Host({ roomId }: { roomId: string }) {
    const [replica, setReplica] = useState<AsyncCollaborationReplica | null>(null);
    const [presence, setPresence] = useState<CollaborationProvider>();
    useEffect(() => {
      if (!replica) return;
      const listeners = new Set<(event: CollaborationTransportEvent) => void>();
      const provider = new CollaborationProvider(replica, {
        connect() { connections.push(roomId); for (const listener of listeners) listener({ type: 'open' }); },
        disconnect() { disconnections.push(roomId); },
        send() { return true; },
        onEvent(listener) { listeners.add(listener); return () => { listeners.delete(listener); }; },
      });
      providers.push({ roomId, replica, provider });
      setPresence(provider);
      const unsubscribe = provider.onError((error) => { errors.push(error); });
      provider.connect();
      return () => {
        releases.push(replica.encodeStateVector().catch((error) => { errors.push(error); }));
        unsubscribe(); provider.destroy(); setPresence(undefined);
      };
    }, [replica, roomId]);
    return <PptxEditor experimentalWorkerOpen={false} fonts={fonts} file={initial.bytes}
      collaboration={{ roomId, clientId: 700, onReplica: setReplica, presence }}
      onError={(error) => { errors.push(error); }} />;
  }
  const view = render(<Host roomId="A" />);
  try {
    await waitFor(() => expect(connections).toEqual(['A']));
    const old = providers[0]!.replica;
    expect(() => view.rerender(<Host roomId="B" />)).not.toThrow();
    await waitFor(() => expect(providers[providers.length - 1]!.replica).not.toBe(old));
    const current = providers[providers.length - 1]!;
    expect(current.roomId).toBe('B');
    expect(current.provider.status).toBe('connected');
    expect(connections[connections.length - 1]).toBe('B');
    expect(disconnections).toContain('A');
    expect(errors).toEqual([]);
    expect(await current.replica.encodeStateVector()).toBeInstanceOf(Uint8Array);
    await expect(old.encodeStateVector()).rejects.toThrow();
    view.unmount();
    await Promise.all(releases);
    expect(errors).toEqual([]);
    expect(disconnections.filter((room) => room === 'B')).toHaveLength(connections.filter((room) => room === 'B').length);
  } finally { view.unmount(); }
});

test('an onReady that throws is reported and leaves the ref of the open presentation', async () => {
  const ref = createRef<PptxAsyncEditorApi>();
  const failure = new Error('app');
  const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
  const log = spyOn(console, 'error').mockImplementation(() => {});
  try {
    const view = render(<PptxEditor file={await deck()} fonts={fonts} ref={ref} onError={onError}
      onReady={() => { throw failure; }} />);
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
    expect(onError.mock.calls[0]).toEqual([failure, { recoverable: true }]);
    expect(await ref.current!.version()).toBeString();
    view.unmount();
    expect(ref.current).toBeNull();
  } finally { log.mockRestore(); }
});

test('a cleanup that throws does not keep the in-thread presentation open', async () => {
  const engines = spyOn(wasm, 'openPresentation');
  const log = spyOn(console, 'error').mockImplementation(() => {});
  try {
    const ready = mock(() => () => { throw new Error('cleanup'); });
    const view = render(<PptxEditor file={await deck()} fonts={fonts} experimentalWorkerOpen={false} onReady={ready} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    const dispose = spyOn(engines.mock.results[engines.mock.results.length - 1]!.value as wasm.PresentationHandle, 'dispose');
    try { view.unmount(); } catch {}
    expect(dispose).toHaveBeenCalledTimes(1);
  } finally { engines.mockRestore(); log.mockRestore(); }
});

for (const change of ['room', 'disconnect'] as const) {
  test(`in-thread collaboration ${change} disposes the old session and drops its edits`, async () => {
    const initial = await open();
    initial.view.unmount();
    const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
    const apis: PptxAsyncEditorApi[] = [];
    const ref = createRef<PptxAsyncEditorApi>();
    const publications: (AsyncCollaborationReplica | null)[] = [];
    const publish = (value: AsyncCollaborationReplica | null) => { publications.push(value); };
    const seen: unknown[] = [];
    const Host = ({ roomId }: { roomId?: string }) => {
      useEffect(() => { seen.push(ref.current); }, [roomId]);
      return editor(roomId);
    };
    const ui = (roomId?: string) => <Host roomId={roomId} />;
    const editor = (roomId?: string) => <PptxEditor ref={ref} experimentalWorkerOpen={false} fonts={fonts} file={initial.bytes} clientId={700}
      collaboration={roomId ? { roomId, clientId: 700, onReplica: publish } : undefined}
      onReady={(api) => { apis.push(api); }} />;
    const view = render(ui('first'));
    try {
      await waitFor(() => expect(apis).toHaveLength(1));
      const old = apis[0]!;
      const access = await old.handleAsync();
      const snapshot = await access.snapshot();
      await act(async () => { await access.setSlideNotes(snapshot.slides[0]!.id, 'ROOM_A'); });
      expect((await access.snapshot()).slides[0]!.notes).toBe('ROOM_A');
      view.rerender(ui(change === 'room' ? 'second' : undefined));
      expect(seen).toEqual([null, null]);
      expect(ref.current).toBeNull();
      await waitFor(() => expect(apis).toHaveLength(2));
      expect(ref.current).toBe(apis[1]!);
      expect((await (await apis[1]!.handleAsync()).snapshot()).slides[0]!.notes).toBe(snapshot.slides[0]!.notes);
      await expect(old.saveAsync()).rejects.toThrow('no longer open');
      await expect(publications[0]!.encodeStateVector()).rejects.toThrow();
      expect(publications.slice(0, 2)).toEqual([expect.anything(), null]);
      if (change === 'room') expect(publications[2]).not.toBe(publications[0]);
      view.unmount();
      expect(publications[publications.length - 1]).toBeNull();
    } finally { view.unmount(); }
  });
}

test('initialSlide clamps on open and later changes preserve edits and the session', async () => {
  const opener = spyOn(peerlessSessionOpener, 'open');
  try {
    const options = { initialSlide: Number.MAX_SAFE_INTEGER };
    const { api, client, view, ui } = await open(options);
    const starts = opener.mock.calls.length;
    expect(client.state.frame?.slideIndex).toBe(1);
    const before = await story(api);
    const result = await api.applyEdits({ expectVersion: await api.version(), steps: [{
      op: 'insertText', target: { kind: 'range', slideId: before.slideId, shapeId: before.shapeId, storyId: before.storyId, start: 0, end: 0 }, at: 'start', text: 'kept ',
    }] });
    expect(result.ok).toBe(true);
    const version = await api.version();
    options.initialSlide = 1;
    await act(async () => { view.rerender(ui()); });
    expect(opener).toHaveBeenCalledTimes(starts);
    expect(client.state.frame?.slideIndex).toBe(1);
    expect(await api.version()).toBe(version);
    expect(JSON.stringify(await story(api))).toContain('kept ');
  } finally { opener.mockRestore(); }
});

test('a real editor keeps one collaboration session across replica publication and equivalent options', async () => {
  const initial = await open();
  initial.view.unmount();
  const opener = spyOn(peerlessSessionOpener, 'open');
  opener.mockClear();
  const publications: (AsyncCollaborationReplica | null)[] = [];
  function Host() {
    const [replica, setReplica] = useState<AsyncCollaborationReplica | null>(null);
    const publish = useCallback((value: AsyncCollaborationReplica | null) => {
      publications.push(value);
      if (publications.length < 7) setReplica(value);
    }, []);
    return <>
      <output data-testid="replica">{replica ? 'published' : 'waiting'}</output>
      <PptxEditor fonts={[]} file={initial.bytes} collaboration={{ clientId: 7, onReplica: publish }} />
    </>;
  }
  const view = render(<Host />);
  try {
    await waitFor(() => expect(publications.some(Boolean)).toBe(true));
    await act(async () => { view.rerender(<Host />); await new Promise((resolve) => setTimeout(resolve, 20)); });
    expect(opener).toHaveBeenCalledTimes(1);
    expect(view.getByTestId('replica').textContent).toBe('published');
    expect(publications).toHaveLength(1);
    expect(await publications[0]!.encodeStateVector()).toBeInstanceOf(Uint8Array);
    view.unmount();
    expect(publications).toEqual([expect.anything(), null]);
  } finally { view.unmount(); opener.mockRestore(); }
});

const missingWorkerWarning = '[PptxEditor] `Worker` is not available in this environment; using the deprecated in-thread engine.';
for (const [missing, warning] of [
  [['Worker'], missingWorkerWarning],
  [['OffscreenCanvas'], '[PptxEditor] `OffscreenCanvas` is not available in this environment; using the deprecated in-thread engine.'],
  [['Worker', 'OffscreenCanvas'], missingWorkerWarning],
  [[], '[PptxEditor] `experimentalWorkerOpen={false}` selects the deprecated in-thread engine. Omit it and `legacySyncApi` to use the worker-owned async editor.'],
] as const) {
  test(`${missing.join(' and ') || 'experimentalWorkerOpen={false}'} falls back to the in-thread async API and warns once`, async () => {
    const { view, bytes } = await open();
    view.unmount();
    resetPptxEngineWarningsForTests();
    const descriptors = missing.map((capability) => [capability, Object.getOwnPropertyDescriptor(globalThis, capability)] as const);
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const opener = spyOn(peerlessSessionOpener, 'open');
    opener.mockClear();
    const hybrid = spyOn(workerEditorSessionOpener, 'open');
    let api: PptxAsyncEditorApi | undefined;
    try {
      for (const capability of missing) Object.defineProperty(globalThis, capability, { configurable: true, value: undefined });
      const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
      const props = { fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }], file: bytes,
        experimentalWorkerOpen: missing.length === 0 ? false : undefined,
        onReady: (value: PptxAsyncEditorApi) => { api = value; } };
      const fallback = render(<PptxEditor {...props} />);
      await waitFor(() => expect(api).toBeDefined());
      expect(fallback.queryByTestId('pptx-worker-editor')).toBeNull();
      expect(opener).not.toHaveBeenCalled();
      expect(hybrid).not.toHaveBeenCalled();
      expect('handle' in api!).toBe(false);
      expect(await api!.save()).toBeInstanceOf(Uint8Array);
      expect(await api!.saveAsync()).toBeInstanceOf(Uint8Array);
      expect(await api!.goToSlide(2)).toBe(true);
      await act(async () => { fallback.rerender(<PptxEditor {...props} readOnly />); });
      const access = await api!.handleAsync();
      await expect(access.deleteSlide('slide')).rejects.toMatchObject({ code: 'read-only' });
      fallback.unmount();
      api = undefined;
      render(<PptxEditor {...props} />);
      await waitFor(() => expect(api).toBeDefined());
      expect(warn.mock.calls).toEqual([[warning]]);
    } finally {
      for (const [capability, descriptor] of descriptors) {
        if (descriptor) Object.defineProperty(globalThis, capability, descriptor);
        else Reflect.deleteProperty(globalThis, capability);
      }
      warn.mockRestore(); opener.mockRestore(); hybrid.mockRestore(); resetPptxEngineWarningsForTests();
    }
  });
}

for (const worker of [true, false]) {
  test(`${worker ? 'peerless' : 'in-thread'} failed fonts warn once per open file`, async () => {
    const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
    class FailedFace {
      async load() { throw new Error('Browser font rejected'); }
    }
    Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: FailedFace });
    const errors = mock((_error: Error) => {});
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const warnings = () => warn.mock.calls.filter(([message]) => message === FONT_FALLBACK_MESSAGE);
    try {
      const bytes = await deck();
      const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
      const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
      let api: PptxAsyncEditorApi | undefined;
      const ready = mock((value: PptxAsyncEditorApi) => { api = value; });
      const view = render(<PptxEditor fonts={fonts} file={bytes} experimentalWorkerOpen={worker}
        onReady={ready} onError={errors} />);
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
      await waitFor(() => expect(warnings()).toHaveLength(1));
      expect(warn).toHaveBeenCalledWith(FONT_FALLBACK_MESSAGE);
      expect(await api!.save()).toBeInstanceOf(Uint8Array);
      view.rerender(<PptxEditor fonts={fonts} experimentalWorkerOpen={worker} file={bytes} onError={errors} />);
      expect(warnings()).toHaveLength(1);
      view.rerender(<PptxEditor fonts={fonts} experimentalWorkerOpen={worker} file={bytes.slice()} onError={errors} />);
      await waitFor(() => expect(warnings()).toHaveLength(2));
      expect(errors).not.toHaveBeenCalled();
    } finally {
      warn.mockRestore();
      if (descriptor) Object.defineProperty(globalThis, 'FontFace', descriptor);
      else Reflect.deleteProperty(globalThis, 'FontFace');
    }
  });
}

for (const worker of [true, false]) {
  test(`${worker ? 'peerless' : 'in-thread'} empty fonts produce no font warning`, async () => {
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    const ready = mock(() => {});
    const bytes = await deck();
    const view = render(<PptxEditor fonts={[]} file={bytes} experimentalWorkerOpen={worker} onReady={ready} />);
    try {
      await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
      expect(warn.mock.calls.filter(([message]) => message === FONT_FALLBACK_MESSAGE)).toHaveLength(0);
    } finally {
      view.unmount();
      warn.mockRestore();
    }
  });
}

test('failed browser faces warn once and keep the worker editor ready', async () => {
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
  class FailedFace {
    async load() { throw new Error('Browser font rejected'); }
  }
  Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: FailedFace });
  const errors = mock((_error: Error) => {});
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const { api, view, ui } = await open({
      fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }], onError: errors,
    });
    expect(warn).toHaveBeenCalledTimes(1);
    expect(warn).toHaveBeenCalledWith(FONT_FALLBACK_MESSAGE);
    expect(await api.save()).toBeInstanceOf(Uint8Array);
    view.rerender(ui());
    expect(warn).toHaveBeenCalledTimes(1);
    expect(errors).not.toHaveBeenCalled();
  } finally {
    warn.mockRestore();
    if (descriptor) Object.defineProperty(globalThis, 'FontFace', descriptor);
    else Reflect.deleteProperty(globalThis, 'FontFace');
  }
});

for (const worker of [true, false]) {
  for (const change of ['unmount', 'file'] as const) {
    test(`${worker ? 'peerless' : 'in-thread'} drops a pending font warning after ${change}`, async () => {
      const bytes = await deck();
      const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
      const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
      const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
      const failures: (() => void)[] = [];
      class PendingFace {
        load() {
          return new Promise<never>((_resolve, reject) => {
            failures.push(() => reject(new Error('Font blocked')));
          });
        }
      }
      Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: PendingFace });
      const errors = mock((_error: Error) => {});
      const warn = spyOn(console, 'warn').mockImplementation(() => {});
      const ready = mock(() => {});
      const ui = (file: Uint8Array) => <PptxEditor file={file} fonts={fonts}
        experimentalWorkerOpen={worker} onError={errors} onReady={ready} />;
      const replacement = bytes.slice();
      const view = render(ui(bytes));
      try {
        await waitFor(() => expect(failures).toHaveLength(1));
        warn.mockClear();
        if (change === 'unmount') view.unmount();
        else {
          view.rerender(ui(replacement));
          await waitFor(() => expect(failures).toHaveLength(2));
        }
        await act(async () => { failures[0]!(); });
        expect(errors).not.toHaveBeenCalled();
        expect(warn).not.toHaveBeenCalled();
        if (change === 'file') {
          await act(async () => { failures[1]!(); });
          await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
          expect(warn).toHaveBeenCalledTimes(1);
          expect(warn).toHaveBeenCalledWith(FONT_FALLBACK_MESSAGE);
          expect(errors).not.toHaveBeenCalled();
          await act(async () => { view.rerender(ui(replacement)); });
          expect(warn).toHaveBeenCalledTimes(1);
        }
      } finally {
        warn.mockRestore();
        view.unmount();
        for (const fail of failures) fail();
        if (descriptor) Object.defineProperty(globalThis, 'FontFace', descriptor);
        else Reflect.deleteProperty(globalThis, 'FontFace');
      }
    });
  }
}
