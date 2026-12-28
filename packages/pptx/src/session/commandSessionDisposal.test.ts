import { configureFontCdn } from '@betteroffice/fonts';
import { expect, mock, test, spyOn } from 'bun:test';
import { getFontCdnConfiguration, setFontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import type { FontPackReply } from '@betteroffice/shared/office-session/optionalFontPacks';
import { isClientMessage, type ClientMessage } from '@betteroffice/shared/office-session/protocol';
import { OFFICE_SESSION_SILENCE_MS } from '@betteroffice/shared/office-session/client';
import { ENGINE_SILENCE_MS, isEngineLoadError } from '@betteroffice/shared/office-session/engineLoad';
import { createPptxWorkerSession } from './commandSession';
import type { PresentationCommandOpenOptions, PresentationCommandOpenResult } from './commandProtocol';
import { createPresentationCommandProjection } from './commandSharedAdapter';
import { fontMode, getOrCreatePreparedFontWorker } from './preparedFontWorkers';

function heldWorker(onPost?: (message: unknown) => void) {
  const events = new EventTarget();
  const listeners = new Map<string, Set<EventListenerOrEventListenerObject>>();
  const calls: Extract<ClientMessage, { kind: 'call' }>[] = [];
  const arrivals = new Map<string, () => void>();
  const terminate = mock(() => {});
  const worker = {
    postMessage(message: unknown) {
      onPost?.(message);
      if (!isClientMessage(message) || message.kind !== 'call') return;
      calls.push(message);
      arrivals.get(message.method)?.();
      if (message.method !== 'openCommandEditor') return;
      const input = message.args[1] as PresentationCommandOpenOptions;
      const state: PresentationCommandOpenResult = {
        session: input.session, incarnation: input.incarnation, epoch: 1, throughSeq: 0, version: 'v0',
        selection: null, outcomes: [], dirtySlideIds: [], activeSlideId: 'slide',
        slides: [{ id: 'slide', index: 0, name: null, layoutPartPath: null }],
        size: { width: 960, height: 540 }, frame: null,
        editState: { readOnly: false, canUndo: false, canRedo: false, toolbar: { target: null,
          storedMarks: {}, formatting: null, alignment: null, hyperlink: null, table: null, canEditText: false } },
      };
      const projection = createPresentationCommandProjection();
      projection.initialize(state.version);
      queueMicrotask(() => events.dispatchEvent(new MessageEvent('message', { data: {
        protocol: 1, kind: 'reply', id: message.id, ok: true, value: { ...state, shared: projection.ack(state) },
      } })));
    },
    addEventListener(type: string, listener: EventListenerOrEventListenerObject) {
      const active = listeners.get(type) ?? new Set<EventListenerOrEventListenerObject>();
      listeners.set(type, active);
      active.add(listener);
      events.addEventListener(type, listener);
    },
    removeEventListener(type: string, listener: EventListenerOrEventListenerObject) {
      listeners.get(type)?.delete(listener);
      events.removeEventListener(type, listener);
    },
    terminate,
  } as unknown as Worker;
  return { worker, terminate, calls,
    dispatchMessage(data: unknown) { events.dispatchEvent(new MessageEvent('message', { data })); },
    dispatchError(message?: string) { events.dispatchEvent(Object.assign(new Event('error'), { message })); },
    listenerCount: () => [...listeners.values()].reduce((count, active) => count + active.size, 0),
    waitFor(method: string) {
      if (calls.some((call) => call.method === method)) return Promise.resolve();
      return new Promise<void>((resolve) => { arrivals.set(method, resolve); });
    },
  };
}

test('a host-supplied worker factory receives one reply per font pack request', async () => {
  const replies: FontPackReply[] = [];
  let resolveReply!: () => void;
  const replied = new Promise<void>((resolve) => { resolveReply = resolve; });
  const endpoint = heldWorker((message) => {
    const reply = message as FontPackReply;
    if (reply.kind === 'font-pack-reply') {
      replies.push(reply);
      resolveReply();
    }
  });
  const session = createPptxWorkerSession(new Uint8Array(), { worker: () => endpoint.worker });
  try {
    await session.ready;
    endpoint.dispatchMessage({ protocol: 1, kind: 'font-pack-request', id: 'intl-request', pack: 'intl' });
    expect(session.failure).toBeUndefined();
    await replied;
    expect(replies).toEqual([expect.objectContaining({ protocol: 1, kind: 'font-pack-reply', id: 'intl-request' })]);
  } finally { await session.dispose(); }
});

test.each([[undefined, true], ['', true], ['Out of memory', false]])('a worker error with message %p is a failed load: %p', async (message, load) => {
  const endpoint = heldWorker();
  const session = createPptxWorkerSession(new Uint8Array(), { worker: () => {
    queueMicrotask(() => endpoint.dispatchError(message));
    return endpoint.worker;
  } });
  const error = await session.ready.then(() => undefined, (error: unknown) => error);
  expect(error).toMatchObject({ name: 'SessionFailure', code: 'crash', message: message || 'Session worker crashed' });
  expect(isEngineLoadError(error)).toBe(load);
  await session.dispose();
});

test.each([false, true])('silence of an adopted font worker counts as a failed engine load only if it still waits (%s)', async (waits) => {
  const events = new EventTarget();
  const worker = { postMessage() {}, terminate() {}, addEventListener: events.addEventListener.bind(events),
    removeEventListener: events.removeEventListener.bind(events) } as unknown as Worker;
  const bytes = new Uint8Array();
  getOrCreatePreparedFontWorker(bytes, fontMode(), () => ({ retired: () => false, shared: () => false, take: () => worker,
    handle() { throw new Error('Not used'); } }));
  const timer = spyOn(globalThis, 'setTimeout');
  try {
    const failed = createPptxWorkerSession(bytes).ready.then(() => undefined, (error: unknown) => error);
    await new Promise<void>((resolve) => { setImmediate(resolve); });
    if (waits) events.dispatchEvent(new MessageEvent('message', { data: { protocol: 1, kind: 'wasm-accept' } }));
    (timer.mock.calls.filter(([, ms]) => ms === (waits ? ENGINE_SILENCE_MS : OFFICE_SESSION_SILENCE_MS)).pop()![0] as () => void)();
    const error = await failed;
    expect(error).toMatchObject({ code: 'silence' });
    expect(isEngineLoadError(error)).toBe(waits);
  } finally { timer.mockRestore(); }
});

for (const method of ['edit', 'readEditor', 'thumbnailFrame', 'renderCommandPng'] as const) {
  test(`disposing with a pending ${method} call does not leak a rejection`, async () => {
    const endpoint = heldWorker();
    const onError = mock(() => {});
    const failure = mock(() => {});
    const unhandled = mock((_reason: unknown) => {});
    process.on('unhandledRejection', unhandled);
    const session = createPptxWorkerSession(new Uint8Array(), { worker: () => endpoint.worker, onError });
    let pending: Promise<unknown> | undefined;
    try {
      const client = await session.ready;
      session.subscribeFailure(failure);
      pending = method === 'edit'
        ? client.dispatch({ kind: 'setSelection', payload: { selection: null, inputTime: 1, undoGroup: 'selection' } })
        : method === 'readEditor' ? client.read() : method === 'thumbnailFrame' ? client.thumbnail('slide')
          : client.renderPng!({ slide: 0 });
      await endpoint.waitFor(method);
      const disposal = session.dispose();
      expect(session.dispose()).toBe(disposal);
      expect(endpoint.terminate).toHaveBeenCalled();
      await disposal;
      await new Promise<void>((resolve) => setTimeout(resolve, 0));
      expect(unhandled).not.toHaveBeenCalled();
      expect(await pending.then(() => undefined, (error: unknown) => error))
        .toMatchObject({ name: 'SessionFailure', code: 'disposed' });
      expect(session.failure).toBeUndefined();
      expect(failure).not.toHaveBeenCalled();
      expect(onError).not.toHaveBeenCalled();
      expect(endpoint.terminate).toHaveBeenCalledTimes(1);
      expect(endpoint.listenerCount()).toBe(0);
    } finally {
      void pending?.catch(() => {});
      await session.dispose();
      process.off('unhandledRejection', unhandled);
    }
  });
}

test('disposing before open settles ready and removes connection listeners', async () => {
  const endpoint = heldWorker();
  const unhandled = mock((_reason: unknown) => {});
  process.on('unhandledRejection', unhandled);
  const session = createPptxWorkerSession(new Uint8Array(), { worker: () => endpoint.worker });
  try {
    await session.dispose();
    await new Promise<void>((resolve) => setTimeout(resolve, 0));
    expect(unhandled).not.toHaveBeenCalled();
    await expect(session.ready).rejects.toMatchObject({ name: 'PptxWorkerEditorDisposedError' });
    expect(endpoint.terminate).toHaveBeenCalledTimes(1);
    expect(endpoint.listenerCount()).toBe(0);
  } finally {
    await session.dispose();
    process.off('unhandledRejection', unhandled);
  }
});

test('worker open forwards the configured CDN and explicit disable state', async () => {
  const previous = getFontCdnConfiguration();
  try {
    for (const baseUrl of ['https://worker-fonts.example/root/', false] as const) {
      configureFontCdn({ baseUrl, timeoutMs: 5678 });
      const endpoint = heldWorker();
      const session = createPptxWorkerSession(new Uint8Array(), { worker: () => endpoint.worker });
      try {
        await session.ready;
        const open = endpoint.calls.find((call) => call.method === 'openCommandEditor')!;
        expect((open.args[1] as PresentationCommandOpenOptions).fontCdn).toEqual({ baseUrl, timeoutMs: 5678 });
      } finally { await session.dispose(); }
    }
  } finally { setFontCdnConfiguration(previous); }
});

test('worker open omits font CDN configuration when none was configured', async () => {
  const previous = getFontCdnConfiguration();
  setFontCdnConfiguration(undefined);
  const endpoint = heldWorker();
  const session = createPptxWorkerSession(new Uint8Array(), { worker: () => endpoint.worker });
  try {
    await session.ready;
    const open = endpoint.calls.find((call) => call.method === 'openCommandEditor')!;
    expect(open.args[1]).not.toHaveProperty('fontCdn');
  } finally {
    await session.dispose();
    setFontCdnConfiguration(previous);
  }
});

