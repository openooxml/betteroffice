import { expect, mock, spyOn, test } from 'bun:test';
import { createPeerlessShellController, DocxEditorNotReadyError, LEGACY_SYNC_API_PROP, WorkerReadSupersededError } from './shellController';
import { createPeerlessViewStore, type PeerlessViewSnapshot } from './viewStore';
import type { PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { PLAIN_CONTEXT } from '../../../commands/testing';
import type { DocxCommandResult, DocxTableAction } from '../../../commands/types';
import { admitIntent, createInputAdmission } from './inputAdmission';
import type { DocxWorkerEditSession } from '@betteroffice/docx/worker';
import type { PeerlessEchoIntent, PeerlessEchoPainter } from './echoPainter';
import type { CommandTicket } from '../../../../../../shared/office-session/commands/types';
import { normalizeInputEvent } from './inputEvents';
import { toolbarFixture } from './toolbarCommands.testing';

function fixture(presentedThroughSeq = 0) {
  const viewStore = createPeerlessViewStore({
    identity: { session: 'worker', incarnation: 1, epoch: 1 }, version: 0,
    throughSeq: 0, presentedThroughSeq, workerSelection: null, anchors: null,
    editState: { readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
      canUndo: true, canRedo: false, hyperlink: null, tableContext: null }, geometry: null,
  });
  const flush = mock(async () => {});
  const binding = { viewStore, admission: {}, session: { flush } } as unknown as PeerlessEditSessionBinding;
  const read = mock(async () => ({ status: 'ok', version: '0', value: { version: '0', paragraphs: [] } }));
  const controller = createPeerlessShellController({ read: read as never, focus() {}, zoom: 1 });
  return { controller, binding, viewStore, flush, read };
}

function shellFixture() {
  const base = fixture();
  const identity = base.viewStore.getSnapshot().identity;
  let view: PeerlessViewSnapshot = { ...base.viewStore.getSnapshot(), geometry: {
    identity, documentVersion: '0', coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
    layoutEpoch: 1, documentWidth: 600, layoutProvisional: false, reservations: { version: '0', key: '1' },
    pages: [{ page: { pageId: '1', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 600, height: 800 },
      transform: [1, 0, 0, 1, 0, 0], displayPage: { pageIndex: 0, width: 600, height: 800, primitives: [] } }],
    caret: null, selectionFocus: null, selectionRects: [], parts: [],
    objects: { version: '0', frameEpoch: 1, layoutRevision: 1, objects: [], selection: [], unbuiltPages: [] },
  } };
  const listeners = new Set<() => void>();
  const binding = { ...base.binding, viewStore: { ...base.viewStore, getSnapshot: () => view,
    subscribe(listener: () => void) { listeners.add(listener); return () => { listeners.delete(listener); }; } } };
  base.controller.attach(binding);
  return { ...base, binding, present(next: PeerlessViewSnapshot) { view = next; for (const listener of listeners) listener(); } };
}

test('disposing a ready shell does not publish an empty document', () => {
  const { controller, binding, viewStore } = fixture();
  controller.attach(binding);
  const view = controller.getSnapshot().view;
  const published = mock(() => controller.getShellSnapshot().status);
  controller.subscribeShell(published);
  controller.dispose();
  expect(published.mock.results.map(result => result.value)).toEqual(['ready']);
  expect(controller.getSnapshot().view).toBe(view);
  viewStore.dispose();
});

test('scoped plain-text paste starts reading before worker input admission', async () => {
  const { controller, binding } = fixture();
  const navigatorDescriptor = Object.getOwnPropertyDescriptor(globalThis, 'navigator');
  const text = Promise.resolve('plain');
  const readText = mock(() => text);
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { clipboard: { readText } } });
  let clipboardText: Promise<string> | undefined;
  let gesture = true;
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1,
    perform: async (_id, _args, read) => { clipboardText = read; return { ok: true, status: 'executed' }; } });
  controller.attach(binding);
  const scoped = controller.commands.scoped({ gesture: () => gesture, deny: () => null, subscribe: () => () => {} });
  try {
    const pending = scoped.execute('pasteAsPlainText', null);
    expect(readText).toHaveBeenCalledTimes(1);
    expect(clipboardText).toBeUndefined();
    gesture = false;
    expect(await pending).toMatchObject({ ok: true });
    expect(clipboardText).toBe(text);
    expect(await scoped.execute('pasteAsPlainText', null)).toMatchObject({
      ok: false, failure: { code: 'unsupported-policy' },
    });
    expect(readText).toHaveBeenCalledTimes(1);
  } finally {
    controller.dispose();
    if (navigatorDescriptor) Object.defineProperty(globalThis, 'navigator', navigatorDescriptor);
    else Reflect.deleteProperty(globalThis, 'navigator');
  }
});

test('shell snapshots retain paint-only frames while full subscribers see every newest view', () => {
  const { controller, present } = shellFixture();
  const shell = controller.getShellSnapshot();
  const frames: PeerlessViewSnapshot[] = [];
  const remove = controller.subscribe(() => { frames.push(controller.getSnapshot().view!); });
  const shellListener = mock(() => {});
  const refresh = spyOn(controller.commands, 'refresh');
  const removeShell = controller.subscribeShell(shellListener);
  for (let index = 0; index < 40; index++) {
    const view = structuredClone(controller.getSnapshot().view!);
    view.geometry!.frameEpoch++;
    view.geometry!.objects!.frameEpoch++;
    view.geometry!.pages[0]!.displayPage!.sectionIndex = index;
    present(view);
    expect(controller.getSnapshot().view).toBe(view);
    expect(controller.getShellSnapshot()).toBe(shell);
    expect(controller.getSnapshot().view!.geometry!.pages[0]!.displayPage!.sectionIndex).toBe(index);
  }
  expect(frames).toHaveLength(40);
  expect(new Set(frames).size).toBe(40);
  expect(shellListener).not.toHaveBeenCalled();
  expect(refresh).not.toHaveBeenCalled();
  remove(); removeShell();
  present({ ...controller.getSnapshot().view!, version: 1 });
  expect(frames).toHaveLength(40);
  expect(shellListener).not.toHaveBeenCalled();
  refresh.mockRestore();
});

test('the caret a click shows before its answer reaches the page and leaves the shell and its commands alone', () => {
  const { controller, present } = shellFixture();
  const shell = controller.getShellSnapshot();
  const shellListener = mock(() => {});
  const removeShell = controller.subscribeShell(shellListener);
  const refresh = spyOn(controller.commands, 'refresh');
  const caret = { source: 'click' as const, throughSeq: 1, pageIndex: 0, rect: { x: 1, y: 2, width: 1, height: 12 } };
  for (const provisionalCaret of [caret, { ...caret, throughSeq: 2 }, null]) {
    present({ ...controller.getSnapshot().view!, provisionalCaret });
    expect(controller.getSnapshot().view!.provisionalCaret).toBe(provisionalCaret);
  }
  expect(controller.getShellSnapshot()).toBe(shell);
  expect(shellListener).not.toHaveBeenCalled();
  expect(refresh).not.toHaveBeenCalled();
  present({ ...controller.getSnapshot().view!, throughSeq: 1 });
  expect(shellListener).toHaveBeenCalledTimes(1);
  removeShell();
  refresh.mockRestore();
});

test('a click that its worker never answers leaves the commands evaluated anew by the worker that follows', () => {
  const { controller, present } = shellFixture();
  const refresh = spyOn(controller.commands, 'refresh');
  const view = controller.getSnapshot().view!;
  present({ ...view, provisionalCaret: { source: 'click', throughSeq: 1, pageIndex: 0, rect: { x: 1, y: 2, width: 1, height: 12 } } });
  expect(refresh).not.toHaveBeenCalled();
  present({ ...view, provisionalCaret: null, identity: { ...view.identity, incarnation: view.identity.incarnation + 1 } });
  expect(refresh).toHaveBeenCalledTimes(1);
  expect(controller.getShellSnapshot().view!.identity.incarnation).toBe(view.identity.incarnation + 1);
  refresh.mockRestore();
});

const shellChanges: [string, (view: PeerlessViewSnapshot) => void][] = [
  ['identity session', view => { view.identity.session = 'replacement'; }],
  ['identity incarnation', view => { view.identity.incarnation++; }],
  ['identity epoch', view => { view.identity.epoch++; }],
  ['version', view => { view.version++; }],
  ['throughSeq', view => { view.throughSeq++; }],
  ['versionSinceSeq', view => { view.versionSinceSeq = 1; }],
  ['presentedThroughSeq', view => { view.presentedThroughSeq++; }],
  ['workerSelection', view => { view.workerSelection = { anchor: { story: 'body', paraId: 'p', offset: 0 }, focus: { story: 'body', paraId: 'p', offset: 1 } }; }],
  ['anchors', view => { view.anchors = { anchor: Uint8Array.of(1), focus: Uint8Array.of(2) }; }],
  ['editState', view => { view.editState!.canUndo = false; }],
  ['geometry', view => { view.geometry = null; }],
  ['documentVersion', view => { view.geometry!.documentVersion = '1'; }],
  ['geometry identity', view => { view.geometry!.identity = { ...view.identity, epoch: 2 }; }],
  ['coversThroughSeq', view => { view.geometry!.coversThroughSeq++; }],
  ['layoutRevision', view => { view.geometry!.layoutRevision++; }],
  ['layoutEpoch', view => { view.geometry!.layoutEpoch!++; }],
  ['documentWidth', view => { view.geometry!.documentWidth!++; }],
  ['layoutProvisional', view => { view.geometry!.layoutProvisional = true; }],
  ['reservations', view => { view.geometry!.reservations!.key = '2'; }],
  ['caret', view => { view.geometry!.caret = { x: 1, y: 2, width: 1, height: 12 }; }],
  ['selectionFocus', view => { view.geometry!.selectionFocus = { x: 1, y: 2, width: 1, height: 12 }; }],
  ['selectionRects', view => { view.geometry!.selectionRects = [{ x: 1, y: 2, width: 10, height: 12 }]; }],
  ['parts', view => { view.geometry!.parts = [{ kind: 'header', story: 'hf:1', pageIndex: 0, pageId: '1', x: 0, y: 0, width: 600, height: 20 }]; }],
  ['objects', view => { view.geometry!.objects!.unbuiltPages.push(0); }],
  ['page count', view => { view.geometry!.pages = []; }],
  ['page identity', view => { view.geometry!.pages[0]!.page.pageId = '2'; }],
  ['page index', view => { view.geometry!.pages[0]!.page.pageIndex = 1; }],
  ...(['x', 'y', 'width', 'height'] as const).map((key): [string, (view: PeerlessViewSnapshot) => void] =>
    [`page bounds ${key}`, view => { view.geometry!.pages[0]!.bounds[key]++; }]),
  ['page transform', view => { view.geometry!.pages = view.geometry!.pages.map(page => ({ ...page, transform: [2, 0, 0, 2, 0, 0] as const })); }],
];

for (const [name, change] of shellChanges) {
  test(`shell snapshots change for ${name}`, () => {
    const { controller, present } = shellFixture();
    const previous = controller.getShellSnapshot();
    const listener = mock(() => {});
    controller.subscribeShell(listener);
    const next = structuredClone(controller.getSnapshot().view!);
    change(next);
    present(next);
    expect(controller.getShellSnapshot()).not.toBe(previous);
    expect(listener).toHaveBeenCalledTimes(1);
  });
}

test('shell snapshots change for status, preview, painted preview, error, mode and document replacement', () => {
  const { controller, binding } = shellFixture();
  let previous = controller.getShellSnapshot();
  const changed = () => { expect(controller.getShellSnapshot()).not.toBe(previous); previous = controller.getShellSnapshot(); };
  controller.opening('first'); changed();
  const preview = { frame: new ArrayBuffer(0), documentPreview: true } as never;
  controller.preview(preview); changed();
  controller.previewPresented(preview); changed();
  controller.failOpening(new Error('open failed')); changed();
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, mode: 'viewing' }); changed();
  controller.attach(binding); changed();
  controller.opening('second'); changed();
  controller.attach(binding); changed();
});

test('font selection prepares measurement before formatting and rejects replacement', async () => {
  const { controller, binding, viewStore } = fixture();
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, selection: null,
    editState: { ...state.editState!, toolbar: PLAIN_CONTEXT } });
  const order: string[] = [];
  const format = mock(() => { order.push('format'); return { status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }; });
  const fonts = { faces: [], families: ['Times New Roman'], chains: { 'times new roman|0|0': [0] } };
  const submit = mock(() => { order.push('environment'); return { status: 'submitted', ticket: { ack: Promise.resolve({ status: 'noop' }) } }; });
  binding.commands = { format, submit } as never;
  const prepareFontFamily = mock(async (family: string): Promise<typeof fonts | void> => { order.push(family); return fonts; });
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, prepareFontFamily });
  controller.attach(binding);
  expect(await controller.commands.store.execute('fontFamily', { family: 'Times New Roman' })).toMatchObject({ ok: true });
  expect(order).toEqual(['Times New Roman', 'environment', 'format']);
  expect(submit).toHaveBeenCalledWith({ kind: 'setFontEnvironment', payload: fonts }, { fence: true });
  prepareFontFamily.mockImplementation(async () => { controller.detach(binding); });
  expect(await controller.commands.store.execute('fontFamily', { family: 'Arial' })).toMatchObject({ ok: false });
  expect(format).toHaveBeenCalledTimes(1);
});

test('preview remains read-only until the command frame is presented', () => {
  const { controller, binding, viewStore } = fixture(-1);
  controller.opening();
  const preview = { frame: Uint8Array.of(1), documentPreview: true } as never;
  controller.preview(preview);
  expect(controller.getSnapshot()).toMatchObject({ status: 'opening', preview, previewPainted: false });
  controller.previewPresented(preview);
  expect(controller.getSnapshot().previewPainted).toBe(true);
  expect(controller.commands.store.getState('undo').enabled).toBe(false);
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, presentedThroughSeq: -1, selection: null });
  controller.attach(binding);
  expect(controller.getSnapshot().preview).toBe(preview);
  viewStore.installFrameGeometry({ identity: state.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1, pages: [], caret: null, selectionRects: [] });
  expect(controller.getSnapshot()).toMatchObject({ status: 'ready', preview: null });
  controller.empty();
  controller.previewPresented(preview);
  expect(controller.getSnapshot()).toMatchObject({ status: 'empty', preview: null, previewPainted: false });
});

test('save includes navigation and typing deferred behind the first acknowledgement', async () => {
  const { controller, binding, viewStore } = fixture();
  const order: string[] = [];
  const tickets: CommandTicket[] = [];
  const onSave = mock(() => {});
  const report = { keptUnchanged: { structure: 1, paragraphs: [] } };
  let release!: () => void;
  let text = '';
  const session = {
    state: { epoch: 1, version: 0, throughSeq: 0, presentedThroughSeq: 0, selection: null, editState: undefined },
    submit(kind, payload, options) {
      const seq = tickets.length + 1;
      const ack = (seq === 1 ? new Promise<void>((resolve) => { release = resolve; }) : Promise.resolve()).then(() => {
        order.push(kind);
        if (kind === 'insertText') text += (payload as { text: string }).text;
        session.state.throughSeq = seq;
        viewStore.installFrameGeometry({ identity: viewStore.getSnapshot().identity, coversThroughSeq: seq,
          frameEpoch: seq, layoutRevision: seq, pages: [], caret: { x: 12, y: 10, width: 1, height: 20 }, selectionRects: [] });
        return { status: 'applied' as const, seq };
      });
      if (options?.after) expect(options.after.seq).toBe(seq - 1);
      const ticket = { id: seq, seq, ack, presented: Promise.resolve('presented' as const) };
      tickets.push(ticket);
      return ticket;
    },
    flush: async () => { await Promise.all(tickets.map((ticket) => ticket.ack)); },
  } satisfies Pick<DocxWorkerEditSession<PeerlessEchoIntent>, 'state' | 'submit' | 'flush'>;
  binding.session = session as DocxWorkerEditSession<PeerlessEchoIntent>;
  binding.admission = createInputAdmission({ session: binding.session, viewStore,
    echoPainter: { disable() {}, preview: () => undefined } as unknown as PeerlessEchoPainter });
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onSave,
    save: async onSaveReport => {
      order.push('save');
      onSaveReport(report);
      return new TextEncoder().encode(text).buffer;
    } });
  controller.attach(binding);
  admitIntent(binding.admission, { kind: 'insertText', payload: { text: 'x' } });
  admitIntent(binding.admission, normalizeInputEvent({ eventId: 1, inputTime: 0,
    source: 'keydown', key: 'ArrowUp', code: 'ArrowUp', shift: false, alt: false, ctrl: false, meta: false },
    { composing: false, compositionId: null, lastHandledEventId: null, trailingCompositionText: null }).intents[0]!);
  admitIntent(binding.admission, { kind: 'insertText', payload: { text: 'y' } });
  expect(tickets).toHaveLength(1);
  const saved = controller.ref.save();
  await Promise.resolve();
  release();
  const buffer = await saved;
  expect(new TextDecoder().decode(buffer!)).toBe('xy');
  expect(onSave).toHaveBeenCalledWith(buffer, {
    keptUnchanged: report.keptUnchanged,
    structureDropped: undefined,
  });
  expect(order).toEqual(['insertText', 'navigate', 'insertText', 'save']);
  binding.admission.dispose();
});

test('refreshPageNumbers resolves the worker result and refuses modes without submitting', async () => {
  const { controller, binding, present } = shellFixture();
  let seq = 6;
  let resolveAck!: (value: { status: string; seq: number }) => void;
  const submit = mock(() => ({ status: 'submitted', ticket: { seq: ++seq, ack: new Promise<{ status: string; seq: number }>((resolve) => { resolveAck = resolve; }) } }));
  binding.commands = { submit } as never;
  for (const [status, result] of [
    ['noop', { ok: false as const, reason: 'no-source' as const }],
    ['applied', { ok: true as const, changed: 2 }],
  ] as const) {
    const pending = controller.ref.refreshPageNumbers();
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(submit).toHaveBeenLastCalledWith({ kind: 'refreshPageNumbers', payload: {} }, { fence: true });
    const view = structuredClone(controller.getSnapshot().view!);
    view.editState!.pageNumbers = { seq, result };
    present(view);
    resolveAck({ status, seq });
    await expect(pending).resolves.toEqual(result);
  }

  submit.mockClear();
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, readOnly: true });
  await expect(controller.ref.refreshPageNumbers()).resolves.toEqual({ ok: false, reason: 'read-only' });
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, mode: 'viewing' });
  await expect(controller.ref.refreshPageNumbers()).resolves.toEqual({ ok: false, reason: 'read-only' });
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, mode: 'suggesting' });
  await expect(controller.ref.refreshPageNumbers()).resolves.toEqual({ ok: false, reason: 'suggesting' });
  expect(submit).not.toHaveBeenCalled();
  controller.dispose();
});

test('layout waits issued while the worker opens settle on the first complete layout, a failure or unmount', async () => {
  const { controller, binding, viewStore } = fixture(-1);
  const subscribe = viewStore.subscribe;
  let subscriptions = 0;
  viewStore.subscribe = (listener) => { subscriptions += 1; const stop = subscribe(listener); return () => { subscriptions -= 1; stop(); }; };
  const turns = () => new Promise((resolve) => setTimeout(resolve, 0));
  const page = (pageIndex: number) => ({ page: { pageId: String(pageIndex), pageIndex },
    bounds: { x: 0, y: pageIndex * 800, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] as const });
  const identity = viewStore.getSnapshot().identity;
  controller.opening();
  let pages: number | Error | undefined;
  controller.ref.whenLayoutComplete().then((count) => { pages = count; }, (error: Error) => { pages = error; });
  await turns();
  expect(pages).toBeUndefined();
  controller.attach(binding);
  viewStore.installFrameGeometry({ identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1, layoutProvisional: true,
    pages: [page(0)], caret: null, selectionRects: [] });
  expect(controller.getSnapshot().status).toBe('ready');
  await turns();
  expect(pages).toBeUndefined();
  viewStore.installFrameGeometry({ identity, coversThroughSeq: 0, frameEpoch: 2, layoutRevision: 2,
    pages: [page(0), page(1)], caret: null, selectionRects: [] });
  await turns();
  expect(pages).toBe(2);
  expect(subscriptions).toBe(1);

  controller.opening();
  const failed = controller.ref.whenLayoutComplete();
  controller.fail(new Error('Broken package'));
  await expect(failed).rejects.toThrow('Broken package');
  await expect(controller.ref.whenLayoutComplete()).rejects.toThrow('Broken package');

  controller.opening();
  const closed = controller.ref.whenLayoutComplete();
  await turns();
  controller.dispose();
  await expect(closed).rejects.toThrow('closed');
});

test('worker state opens shell command gates without a legacy document or session', () => {
  const { controller, binding } = fixture();
  expect(controller.commands.store.getState('undo').enabled).toBe(false);
  controller.attach(binding);
  expect(controller.getSnapshot().status).toBe('ready');
  expect(controller.commands.store.getState('undo').enabled).toBe(true);
  expect(controller.commands.store.getState('redo').enabled).toBe(false);
  controller.detach(binding);
  expect(controller.commands.store.getState('undo').enabled).toBe(false);
});

test('worker text color preserves theme shades and automatic clearing', async () => {
  const { controller, binding, viewStore } = fixture();
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, selection: null,
    editState: { ...state.editState!, toolbar: PLAIN_CONTEXT } });
  const format = mock((_intent: unknown, _options: unknown) => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  binding.commands = { format } as never;
  controller.attach(binding);
  expect(await controller.commands.store.execute('textColor', { color: { themeColor: 'accent1', themeTint: '80' } })).toMatchObject({ ok: true });
  expect(await controller.commands.store.execute('textColor', { color: 'auto' })).toMatchObject({ ok: true });
  expect(format.mock.calls.map(([intent]) => intent)).toEqual([
    { kind: 'formatRange', payload: { delta: { color: { themeColor: 'accent1' }, other: { textColor: { themeColor: 'accent1', themeTint: '80' } } } } },
    { kind: 'formatRange', payload: { delta: { color: null, other: { textColor: null } } } },
  ]);
});

test('worker highlightColor formats and clears through formatRange', async () => {
  const { controller, format, parity } = toolbarFixture();
  parity('highlightColor');
  for (const color of ['yellow', 'none']) {
    expect(await controller.commands.store.execute('highlightColor', { color })).toMatchObject({ ok: true });
    expect(format).toHaveBeenLastCalledWith({ kind: 'formatRange', payload: { delta: { highlight: color === 'none' ? null : color } } }, { fence: true });
  }
});

function announceLikeTheEditor(controller: ReturnType<typeof fixture>['controller']) {
  let seen: unknown = null;
  controller.subscribeShell(() => {
    const token = controller.getShellSnapshot().readyFor;
    if (token === seen) return;
    seen = token;
    if (token) setTimeout(() => controller.announceReady(token));
  });
}

const laterTurn = () => new Promise(resolve => setTimeout(resolve, 0));

function paintFirstPage(viewStore: ReturnType<typeof fixture>['viewStore'], frameEpoch: number) {
  viewStore.installFrameGeometry({ identity: viewStore.getSnapshot().identity, coversThroughSeq: 0,
    frameEpoch, layoutRevision: frameEpoch, pages: [{ page: { pageId: '1', pageIndex: 0 },
      bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] }], caret: null, selectionRects: [] });
}

test('onReady receives the ref once, on a later turn after the first page paints', async () => {
  const { controller, binding, viewStore } = fixture(-1);
  const order: string[] = [];
  const onReady = mock((_api: unknown) => { order.push('ready'); });
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onReady,
    onFirstPagePainted: () => { order.push('painted'); } } as Parameters<typeof controller.update>[0]);
  announceLikeTheEditor(controller);
  controller.opening();
  controller.attach(binding);
  await laterTurn();
  expect(order).toEqual([]);
  paintFirstPage(viewStore, 2);
  expect(order).toEqual(['painted']);
  expect(controller.getSnapshot().readyFor).toBe(binding);
  await laterTurn();
  expect(order).toEqual(['painted', 'ready']);
  expect(onReady.mock.calls[0]![0]).toBe(controller.ref);
  paintFirstPage(viewStore, 3);
  controller.announceReady(binding);
  await laterTurn();
  expect(onReady).toHaveBeenCalledTimes(1);
});

test('onReady cleanup runs once when the callback closes the file', () => {
  const { controller, binding, viewStore } = fixture(-1);
  const cleanup = mock(() => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onReady() {
    controller.empty();
    return cleanup;
  } });
  controller.attach(binding);
  paintFirstPage(viewStore, 2);
  controller.announceReady(binding);
  expect(cleanup).toHaveBeenCalledTimes(1);
  controller.dispose();
  expect(cleanup).toHaveBeenCalledTimes(1);
});

test('onReady skips the preview paint and fires on a later turn once the opened document paints, when its reads resolve', async () => {
  const { controller, binding, viewStore, read } = fixture(-1);
  const order: string[] = [];
  let identities!: Promise<unknown>;
  const onReady = mock((api: typeof controller.ref) => { order.push('ready'); identities = api.getParagraphIdentities(); });
  controller.update({ read: read as never, focus() {}, zoom: 1, onReady,
    onFirstPagePainted: () => { order.push('painted'); } } as Parameters<typeof controller.update>[0]);
  announceLikeTheEditor(controller);
  controller.opening();
  const preview = { frame: Uint8Array.of(1), documentPreview: true } as never;
  controller.preview(preview);
  controller.previewPresented(preview);
  controller.painted();
  expect(order).toEqual(['painted']);
  expect(controller.getSnapshot().readyFor).toBeNull();
  await laterTurn();
  expect(order).toEqual(['painted']);
  controller.attach(binding);
  await laterTurn();
  expect(order).toEqual(['painted']);
  paintFirstPage(viewStore, 2);
  expect(order).toEqual(['painted']);
  await laterTurn();
  expect(order).toEqual(['painted', 'ready']);
  expect(onReady.mock.calls[0]![0]).toBe(controller.ref);
  expect(await identities.then(() => 'resolved', (error: Error) => error.name)).toBe('resolved');
  paintFirstPage(viewStore, 3);
  await laterTurn();
  expect(onReady).toHaveBeenCalledTimes(1);
});

test('onReady is not called when onFirstPagePainted closes the editor', async () => {
  const { controller, binding, viewStore, read } = fixture(-1);
  const onReady = mock((_api: unknown) => {});
  const painted = mock(() => { controller.dispose(); });
  controller.update({ read: read as never, focus() {}, zoom: 1, onReady,
    onFirstPagePainted: painted } as Parameters<typeof controller.update>[0]);
  announceLikeTheEditor(controller);
  controller.opening();
  controller.attach(binding);
  paintFirstPage(viewStore, 2);
  expect(painted).toHaveBeenCalledTimes(1);
  await laterTurn();
  expect(onReady).not.toHaveBeenCalled();
});

test('a document replaced inside onFirstPagePainted gets no onReady, and its replacement gets one on a later turn once it paints', async () => {
  const first = fixture(-1);
  const second = fixture(-1);
  const { controller } = first;
  const order: unknown[] = [];
  let replace = true;
  controller.update({ read: first.read as never, focus() {}, zoom: 1, onReady: (api: unknown) => { order.push(api); },
    onFirstPagePainted: () => { order.push('painted'); if (replace) { replace = false; controller.opening({}); } } } as Parameters<typeof controller.update>[0]);
  announceLikeTheEditor(controller);
  controller.opening({});
  controller.attach(first.binding);
  paintFirstPage(first.viewStore, 2);
  expect(replace).toBe(false);
  await laterTurn();
  expect(order).toEqual(['painted']);
  expect(controller.getSnapshot().status).toBe('opening');
  controller.attach(second.binding);
  await laterTurn();
  expect(order).toEqual(['painted']);
  paintFirstPage(second.viewStore, 2);
  expect(order).toEqual(['painted', 'painted']);
  await laterTurn();
  expect(order).toEqual(['painted', 'painted', controller.ref]);
  paintFirstPage(second.viewStore, 3);
  await laterTurn();
  expect(order).toHaveLength(3);
});

test('worker insertBreak stays a loud sync-API failure', () => {
  const { controller } = toolbarFixture();
  expect(() => controller.ref.insertBreak({ paraId: 'p1', type: 'page' })).toThrow(LEGACY_SYNC_API_PROP);
});

test('font readiness updates choices and callbacks while screen paint waits for accepted geometry', async () => {
  const { controller, binding, viewStore } = fixture(-1);
  const onFontsLoaded = mock(() => {});
  const onFirstPagePainted = mock(() => {});
  const onMemoryPressure = mock(() => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onFontsLoaded, onFirstPagePainted, onMemoryPressure,
    fontFamilies: ['Host face'], memoryBudget: { warningBytes: 10, criticalBytes: 20 } });
  controller.opening();
  controller.fontEnvironment({ phase: 'ready', revision: 1, families: ['Custom face'] });
  expect(onFontsLoaded).toHaveBeenCalledTimes(1);
  expect(onFirstPagePainted).not.toHaveBeenCalled();
  expect(controller.environment().fonts.map(option => option.label)).toEqual(['Host face', 'Custom face']);
  controller.fontEnvironment({ phase: 'presentation', revision: 1, families: ['Custom face'], frameEpoch: 2 });
  expect(onFirstPagePainted).not.toHaveBeenCalled();
  controller.memory([{ label: 'docx-edit', bufferBytes: 30, liveBytes: 12 }]);
  expect(controller.ref.getMemoryStats()).toMatchObject({ main: [], worker: [{ label: 'docx-edit', liveBytes: 12 }] });
  expect(onMemoryPressure).toHaveBeenCalledWith(expect.objectContaining({ level: 'warning' }));
  controller.attach(binding);
  viewStore.installFrameGeometry({ identity: viewStore.getSnapshot().identity, coversThroughSeq: 0,
    frameEpoch: 2, layoutRevision: 2, pages: [{ page: { pageId: '1', pageIndex: 0 },
      bounds: { x: 0, y: 0, width: 600, height: 800 }, transform: [1, 0, 0, 1, 0, 0] }], caret: null, selectionRects: [] });
  expect(onFirstPagePainted).toHaveBeenCalledTimes(1);
  controller.fontEnvironment({ phase: 'ready', revision: 1, families: ['Custom face'] });
  expect(onFontsLoaded).toHaveBeenCalledTimes(1);
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, selection: null,
    editState: { ...state.editState!, toolbar: PLAIN_CONTEXT } });
  const format = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  binding.commands = { format } as never;
  expect(await controller.commands.store.execute('fontFamily', { family: 'Custom face' })).toMatchObject({ ok: true });
  expect(format).toHaveBeenCalledWith({ kind: 'formatRange', payload: { delta: { fontFamily: { ascii: 'Custom face', hAnsi: 'Custom face' } } } }, { fence: true });
});

test('sync model APIs fail loudly and async reads flush worker input', async () => {
  const { controller, binding, flush, read } = fixture();
  controller.attach(binding);
  for (const member of ['getDocument', 'getEditorRef', 'getSelectionInfo', 'findInDocument', 'getPageContent', 'onContentChange']) {
    expect(() => (controller.ref as unknown as Record<string, () => unknown>)[member]!()).toThrow(LEGACY_SYNC_API_PROP);
  }
  expect(await controller.ref.readParagraphs({} as never)).toEqual({ version: '0', paragraphs: [] } as never);
  expect(flush).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledTimes(1);
});

test('version waits for composition and returns the native read version', async () => {
  const { controller, binding, flush, read } = fixture();
  const composition = Promise.withResolvers<void>();
  const waiting = Promise.withResolvers<void>();
  binding.admission.whenCompositionSettled = () => {
    waiting.resolve();
    return composition.promise;
  };
  read.mockResolvedValueOnce({ status: 'ok', version: 'read-version', value: { version: '0', paragraphs: [] } });
  controller.attach(binding);
  const pending = controller.ref.version();
  await waiting.promise;
  expect(flush).not.toHaveBeenCalled();
  expect(read).not.toHaveBeenCalled();
  composition.resolve();
  expect(await pending).toBe('read-version');
  expect(flush).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledWith({ kind: 'readParagraphs', request: { view: 'accepted', paraIds: [] } });
});

test.each(['readRevisions', 'readReview'] as const)('%s flushes input and groups the sites at the reply version', async (kind) => {
  const { controller, binding, flush, read } = fixture();
  const range = { story: 'body', start: { paraId: 'p', offset: 6 }, end: { paraId: 'p', offset: 10 } };
  const sites = [
    { revisionId: '123:4', kind: 'deletion', author: 'Ann', date: '2026-09-29T12:00:00Z', story: 'body', preview: 'beta', range },
    { revisionId: '123:4', kind: 'insertion', author: 'Ann', date: '2026-09-29T12:00:00Z', story: 'body', preview: 'BETA', range },
  ];
  const comments = [{ id: 1, parentId: null, author: 'Bea', date: null, text: 'Check', done: false, anchors: [range] }];
  read.mockImplementation((async () => ({ status: 'ok', version: 'read-version',
    value: kind === 'readReview' ? { revisions: sites, comments } : sites })) as never);
  controller.attach(binding);
  expect(await controller.ref[kind]()).toEqual({ version: 'read-version', revisions: [{ id: '123:4', kind: 'deletion', author: 'Ann',
    date: '2026-09-29T12:00:00Z', preview: 'beta BETA',
    sites: [{ kind: 'deletion', range, preview: 'beta' }, { kind: 'insertion', range, preview: 'BETA' }] }],
    ...(kind === 'readReview' ? { comments } : {}) });
  expect(flush).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledTimes(1);
  expect(read).toHaveBeenCalledWith({ kind });
});

test('readShape reads the shape with an id, or the selected one, with its version', async () => {
  const { controller, binding, read } = fixture();
  const shape = { id: '4', preset: 'rect', width: 9525 };
  read.mockImplementation((async () => ({ status: 'ok', version: 'read-version', value: shape })) as never);
  controller.attach(binding);
  expect(await controller.ref.readShape({ id: '4' })).toEqual({ version: 'read-version', shape } as never);
  expect(read).toHaveBeenLastCalledWith({ kind: 'shape', id: '4' });
  await controller.ref.readShape();
  expect(read).toHaveBeenLastCalledWith({ kind: 'shape', selection: null });
});

test('readReview reports a controlled comment list with the ranges the document holds', async () => {
  const { controller, binding, read } = fixture();
  const range = { story: 'body', start: { paraId: 'p', offset: 0 }, end: { paraId: 'p', offset: 3 } };
  read.mockImplementation((async () => ({ status: 'ok', version: '0', value: { revisions: [], comments: [
    { id: 1, parentId: null, author: 'File', date: null, text: 'File', done: false, anchors: [range] },
    { id: 2, parentId: null, author: 'File', date: null, text: 'Dropped', done: false, anchors: [range] },
  ] } })) as never);
  controller.update({ read: read as never, focus() {}, zoom: 1, hostComments: [
    { id: 1, author: 'Host', content: [], done: true }, { id: 9, parentId: 1, author: 'Host', content: [] },
  ] });
  controller.attach(binding);
  expect((await controller.ref.readReview()).comments).toEqual([
    { id: 1, parentId: null, author: 'Host', date: null, text: '', done: true, anchors: [range] },
    { id: 9, parentId: 1, author: 'Host', date: null, text: '', done: false, anchors: [range] },
  ]);
});

test('readReview rejects before the worker is ready', async () => {
  const { controller, binding, read } = fixture(-1);
  controller.opening();
  controller.attach(binding);
  await expect(controller.ref.readReview()).rejects.toBeInstanceOf(DocxEditorNotReadyError);
  expect(read).not.toHaveBeenCalled();
});

test('readReview rejects a reply from a replaced document', async () => {
  const { controller, binding, read } = fixture();
  const next = fixture();
  const started = Promise.withResolvers<void>();
  const reply = Promise.withResolvers<{ version: string; value: { revisions: []; comments: [] } }>();
  read.mockImplementationOnce((() => { started.resolve(); return reply.promise; }) as never);
  controller.attach(binding);
  const pending = controller.ref.readReview();
  await started.promise;
  controller.opening('replacement');
  controller.attach(next.binding);
  reply.resolve({ version: 'old', value: { revisions: [], comments: [] } });
  await expect(pending).rejects.toBeInstanceOf(WorkerReadSupersededError);
});

test.each([
  ['reviewAccept', 'readRevisions'], ['reviewReject', 'readRevisions'],
  ['reviewAccept', 'readReview'], ['reviewReject', 'readReview'],
] as const)('onReady can execute %s by an id returned by %s', async (command, kind) => {
  const { controller, binding, viewStore, read } = fixture(-1);
  const range = { story: 'body', start: { paraId: 'p', offset: 0 }, end: { paraId: 'p', offset: 3 } };
  const sites = [{ revisionId: '123:4', kind: 'insertion', author: 'Ann', date: null, preview: 'New', range }];
  read.mockImplementation((async () => ({ status: 'ok', version: '0',
    value: kind === 'readReview' ? { revisions: sites, comments: [] } : sites })) as never);
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  binding.commands = { submit } as never;
  let decision: Promise<DocxCommandResult> | undefined;
  controller.update({ read: read as never, focus() {}, zoom: 1, onReady(api) {
    decision = api[kind]().then(({ revisions }) => api.commands.execute(command, { revisionId: revisions[0]!.id }));
  } });
  announceLikeTheEditor(controller);
  controller.opening();
  controller.attach(binding);
  paintFirstPage(viewStore, 2);
  await laterTurn();
  expect(controller.trackedChanges()).toBeNull();
  expect(await decision).toEqual({ ok: true, status: 'executed' });
  expect(submit).toHaveBeenCalledWith(
    { kind: command === 'reviewAccept' ? 'acceptRevision' : 'rejectRevision', payload: { revisionId: '123:4', expectVersion: '0' } },
    { fence: true }
  );
});

test('a revision id read from a previous document is refused after replacement', async () => {
  const { controller, binding, read } = fixture();
  const next = fixture();
  const range = { story: 'body', start: { paraId: 'p', offset: 0 }, end: { paraId: 'p', offset: 3 } };
  const sites = [{ revisionId: '123:4', kind: 'insertion', author: 'Ann', date: null, preview: 'New', range }];
  read.mockImplementationOnce((async () => ({ status: 'ok', version: '0', value: sites })) as never);
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  next.binding.commands = { submit } as never;
  controller.opening('first');
  controller.attach(binding);
  const { revisions: [revision] } = await controller.ref.readRevisions();
  const args = { revisionId: revision!.id };
  expect(controller.ref.commands.getState('reviewAccept', args)).toMatchObject({ enabled: true });

  controller.opening('second');
  controller.attach(next.binding);
  expect(await controller.ref.commands.execute('reviewAccept', args))
    .toMatchObject({ ok: false, failure: { code: 'revision-not-found' } });
  expect(submit).not.toHaveBeenCalled();
});

test('scrollToChange matches a string revision id exactly and reports unknown ids', async () => {
  const { controller, binding } = fixture();
  const known = new Set(['123:4', '7']);
  const scrollToReviewTarget = mock(async (target: { kind: string; revisionId?: string }) =>
    target.kind === 'revision' && known.has(target.revisionId ?? ''));
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, scrollToReviewTarget: scrollToReviewTarget as never });
  controller.attach(binding);
  expect(await controller.ref.scrollToChange('123:4')).toBe(true);
  expect(scrollToReviewTarget).toHaveBeenCalledWith({ kind: 'revision', revisionId: '123:4' });
  expect(await controller.ref.scrollToChange('unknown')).toBe(false);
  expect(await controller.ref.scrollToChange(7)).toBe(true);
});

test('document change listeners fire once per applied version, not per frame', () => {
  const { controller, binding, viewStore } = fixture();
  controller.attach(binding);
  const listener = mock((_change: { version: string }) => {});
  controller.ref.onDocumentChange(listener);
  const identity = viewStore.getSnapshot().identity;
  for (const version of [1, 2]) {
    viewStore.acceptWorkerState(identity, { ...viewStore.getSnapshot(), epoch: 1, version, throughSeq: version, selection: null });
    viewStore.installFrameGeometry({ identity, coversThroughSeq: version, frameEpoch: version, layoutRevision: version, pages: [], caret: null, selectionRects: [] });
  }
  expect(listener.mock.calls).toEqual([[{ version: '1' }], [{ version: '2' }]]);
});

test('a multi-edit applyEdits batch fires one document change', async () => {
  const { controller, binding, viewStore } = fixture();
  let submitted!: () => void;
  let ackBatch!: (outcome: { seq: number }) => void;
  const started = new Promise<void>(resolve => { submitted = resolve; });
  const ack = new Promise<{ seq: number }>(resolve => { ackBatch = resolve; });
  binding.commands = { submit: () => { submitted(); return { status: 'submitted', ticket: { seq: 1, ack } }; } } as never;
  controller.attach(binding);
  const listener = mock((_change: { version: string }) => {});
  controller.ref.onDocumentChange(listener);
  const steps = [
    { op: 'insertText', target: { kind: 'search', text: 'a' }, at: 'end', text: 'x' },
    { op: 'insertText', target: { kind: 'search', text: 'b' }, at: 'end', text: 'y' },
  ];
  const pending = controller.ref.applyEdits({ expectVersion: '0', steps } as never);
  await started;
  const identity = viewStore.getSnapshot().identity;
  viewStore.acceptWorkerState(identity, { ...viewStore.getSnapshot(), epoch: 1, version: 1, throughSeq: 1, selection: null,
    editState: { ...viewStore.getSnapshot().editState!, batch: { seq: 1, result: { ok: true } as never } } });
  ackBatch({ seq: 1 });
  expect(await pending).toMatchObject({ ok: true });
  expect(listener.mock.calls).toEqual([[{ version: '1' }]]);
});

test('replacement during a worker read rejects instead of returning the prior document', async () => {
  const { controller, binding, read } = fixture();
  let finish!: () => void;
  let begin!: () => void;
  const started = new Promise<void>((resolve) => { begin = resolve; });
  read.mockImplementation(async () => { await new Promise<void>((resolve) => { finish = resolve; begin(); }); return { status: 'ok', version: '0', value: { version: '0', paragraphs: [] } }; });
  controller.attach(binding);
  const pending = controller.ref.readParagraphs({} as never);
  await started;
  controller.detach(binding);
  finish();
  await expect(pending).rejects.toThrow('replaced');
});

test('worker selection and version events ignore geometry-only updates and unsubscribe independently', () => {
  const { controller, binding, viewStore } = fixture();
  const onDocumentChange = mock(() => {});
  const onSelectionChange = mock(() => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onDocumentChange, onSelectionChange });
  controller.attach(binding);
  const documentListener = mock(() => {});
  const selectionListener = mock(() => {});
  controller.ref.onDocumentChange(documentListener);
  const remove = controller.ref.onSelectionChange(selectionListener);
  const selection = { anchor: { story: 'body', paraId: 'a', offset: 1 }, focus: { story: 'body', paraId: 'b', offset: 2 } };
  const identity = viewStore.getSnapshot().identity;
  viewStore.acceptWorkerState(identity, { ...viewStore.getSnapshot(), epoch: 1, version: 1, throughSeq: 1, selection });
  expect(onDocumentChange).toHaveBeenCalledWith({ version: '1' });
  expect(documentListener).toHaveBeenCalledWith({ version: '1' });
  expect(selectionListener).toHaveBeenCalledWith(expect.objectContaining({ hasSelection: true, isMultiParagraph: true,
    startParagraphIndex: -1, endParagraphIndex: -1 }));
  expect(onSelectionChange).toHaveBeenCalledTimes(1);
  viewStore.installFrameGeometry({ identity, coversThroughSeq: 1, frameEpoch: 1, layoutRevision: 1, pages: [], caret: null, selectionRects: [] });
  expect(documentListener).toHaveBeenCalledTimes(1);
  expect(selectionListener).toHaveBeenCalledTimes(1);
  remove();
  viewStore.acceptWorkerState(identity, { ...viewStore.getSnapshot(), epoch: 1, version: 1, throughSeq: 2, selection: null });
  expect(selectionListener).toHaveBeenCalledTimes(1);
  expect(onSelectionChange).toHaveBeenLastCalledWith(null);
});

test('a throwing change subscriber cannot block worker readiness or other subscribers', () => {
  const { controller, binding, viewStore } = fixture();
  const onError = mock(() => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onError,
    onDocumentChange: () => { throw new Error('host callback failed'); } });
  controller.attach(binding);
  const listener = mock(() => {});
  controller.ref.onDocumentChange(listener);
  viewStore.acceptWorkerState(viewStore.getSnapshot().identity, { ...viewStore.getSnapshot(), epoch: 1, version: 1, throughSeq: 1,
    selection: null });
  expect(listener).toHaveBeenCalledWith({ version: '1' });
  expect(onError).toHaveBeenCalledTimes(1);
  expect(controller.getSnapshot().status).toBe('ready');
});

test('shell history commands use the worker command binding and inspect refusals', async () => {
  const { controller, binding } = fixture();
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  binding.commands = { submit } as never;
  controller.attach(binding);
  expect(await controller.commands.store.execute('undo', null)).toMatchObject({ ok: true, status: 'executed' });
  expect(submit).toHaveBeenCalledWith({ kind: 'undo', payload: {} }, { fence: true });
  submit.mockImplementation(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason: 'read-only' }) } }));
  expect(await controller.commands.store.execute('undo', null)).toMatchObject({ ok: false });
});

test('history availability follows authoritative worker state', () => {
  const { controller, binding, viewStore } = fixture();
  controller.attach(binding);
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { epoch: 1, version: 1, throughSeq: 1, presentedThroughSeq: 0, selection: null,
    editState: { ...state.editState!, canUndo: false, canRedo: true } });
  expect(controller.commands.store.getState('undo').enabled).toBe(false);
  expect(controller.commands.store.getState('redo').enabled).toBe(true);
});

test('toolbar marks enter the shared input tail before preceding acknowledgements', async () => {
  const { controller, binding, viewStore, flush } = fixture();
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, selection: null,
    editState: { ...state.editState!, toolbar: PLAIN_CONTEXT } });
  const format = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  binding.commands = { format } as never;
  flush.mockImplementation(() => new Promise<void>(() => {}));
  controller.attach(binding);
  for (const mark of ['bold', 'italic', 'underline'] as const) {
    expect(controller.commands.store.getState(mark).enabled).toBe(true);
    expect(await controller.commands.store.execute(mark, null)).toEqual({ ok: true, status: 'executed' });
    expect(format).toHaveBeenLastCalledWith({ kind: 'toggleMark', payload: { mark: { type: mark } } }, { fence: true });
  }
  expect(flush).not.toHaveBeenCalled();
  format.mockImplementation(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason: 'read-only' }) } }));
  expect(await controller.commands.store.execute('bold', null)).toMatchObject({ ok: false, failure: { code: 'read-only' } });
});

test('table navigation uses the controller admission and creates a final row only when editing forward', () => {
  const { controller, binding } = fixture();
  const submit = mock((_intent: unknown) => ({ status: 'ignored', reason: 'empty-composition' }));
  binding.commands = { submit } as never;
  binding.admission.getSnapshot = () => ({ readOnly: false } as never);
  controller.attach(binding);
  controller.navigateCell('forward');
  controller.navigateCell('backward');
  expect(submit.mock.calls.map(([intent]) => intent)).toEqual([
    { kind: 'navigateCell', payload: { direction: 'forward', extend: false, createLastRow: true } },
    { kind: 'navigateCell', payload: { direction: 'backward', extend: false, createLastRow: false } },
  ]);
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, readOnly: true });
  controller.navigateCell('forward');
  expect(submit.mock.calls.at(-1)![0]).toMatchObject({ payload: { createLastRow: false } });
});

test('table selection dispatches selectTableCells as fenced selection input', async () => {
  const { controller, binding, viewStore } = fixture();
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, selection: null,
    editState: { ...state.editState!, tableContext: { story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0,
      rowCount: 2, columnCount: 2, hasMultiCellSelection: false, canSplitCell: true } } });
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'noop' }) } }));
  binding.commands = { submit } as never;
  controller.attach(binding);
  expect(controller.environment().supportedCommands?.has('tableAction')).toBe(true);
  expect(controller.environment().tableActions).toEqual(new Set(['autoFitContents', 'selectTable', 'selectRow', 'selectColumn',
    'addRowAbove', 'addRowBelow', 'addColumnLeft', 'addColumnRight', 'deleteRow', 'deleteColumn', 'deleteTable',
    'mergeCells', 'splitCell', 'cellFillColor', 'borderAll', 'borderOutside', 'borderInside', 'borderNone',
    'borderTop', 'borderBottom', 'borderLeft', 'borderRight', 'borderDiagonalDown', 'borderDiagonalUp', 'borderColor', 'borderWidth', 'cellBorder', 'applyTableStyle',
    'tableProperties', 'openTableProperties', 'cellMargins', 'cellVerticalAlign', 'toggleNoWrap', 'rowHeight', 'rowCantSplit', 'distributeRows', 'columnWidth', 'distributeColumns', 'toggleHeaderRow',
    'cellTextDirection', 'sortTable', 'openTableSort', 'tableFormula', 'openTableFormula', 'updateTableFormulas']));
  expect(await controller.commands.store.execute('tableAction', 'selectTable')).toMatchObject({ ok: true, status: 'noop' });
  expect(await controller.commands.store.execute('tableAction', 'selectRow')).toMatchObject({ ok: true });
  expect(await controller.commands.store.execute('tableAction', 'selectColumn')).toMatchObject({ ok: true });
  const calls = submit.mock.calls as unknown as Array<[unknown, unknown]>;
  expect(calls.map(([intent, options]) => ({ intent, options }))).toEqual([
    { intent: { kind: 'selectTableCells', payload: { target: 'table' } }, options: { source: 'selection', fence: true } },
    { intent: { kind: 'selectTableCells', payload: { target: 'row' } }, options: { source: 'selection', fence: true } },
    { intent: { kind: 'selectTableCells', payload: { target: 'column' } }, options: { source: 'selection', fence: true } },
  ]);
  expect(await controller.commands.store.execute('tableAction', 'deleteRow')).toMatchObject({ ok: true, status: 'noop' });
  expect(calls.at(-1)).toEqual([{ kind: 'deleteTableRow', payload: {} }, { fence: true }]);
});

function tableFixture(tableContext: Record<string, unknown> = {}) {
  const { controller, binding, viewStore, read } = fixture();
  const state = viewStore.getSnapshot();
  viewStore.acceptWorkerState(state.identity, { ...state, epoch: 1, selection: null,
    editState: { ...state.editState!, tableContext: { story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0,
      rowCount: 3, columnCount: 3, hasMultiCellSelection: true, canSplitCell: true, rowSpan: 1, columnSpan: 1, ...tableContext } } });
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } }));
  binding.commands = { submit } as never;
  controller.attach(binding);
  let frameEpoch = 0;
  /** Shows a table of 2 rows and 2 columns in document `documentVersion`. */
  const show = (documentVersion: string, coversThroughSeq = 0) => {
    const stamp = { frameEpoch: ++frameEpoch, layoutRevision: frameEpoch };
    viewStore.installFrameGeometry({ ...stamp, identity: state.identity, coversThroughSeq, documentVersion, pages: [],
      objects: { ...stamp, version: documentVersion, unbuiltPages: [], objects: [[0, 0], [0, 1], [1, 0], [1, 1]].map(([row, column]) => ({ kind: 'cell',
        cell: { table: 'body#0', row, column, rowspan: 1, colspan: 1, columns: 2, exact: true },
        rects: [{ pageIndex: 0, x: column! * 100, y: row! * 20, width: column ? 60 : 100, height: row ? 40 : 20 }] })) } } as never);
  };
  show('native');
  return { controller, binding, viewStore, submit, read, show };
}

test('table structure actions submit the worker table commands without a selection', async () => {
  const { controller, submit } = tableFixture();
  expect(controller.environment().tableActions).toEqual(new Set(['autoFitContents', 'selectTable', 'selectRow', 'selectColumn',
    'addRowAbove', 'addRowBelow', 'addColumnLeft', 'addColumnRight', 'deleteRow', 'deleteColumn', 'deleteTable',
    'mergeCells', 'splitCell', 'cellFillColor', 'borderAll', 'borderOutside', 'borderInside', 'borderNone',
    'borderTop', 'borderBottom', 'borderLeft', 'borderRight', 'borderDiagonalDown', 'borderDiagonalUp', 'borderColor', 'borderWidth', 'cellBorder', 'applyTableStyle',
    'tableProperties', 'openTableProperties', 'cellMargins', 'cellVerticalAlign', 'toggleNoWrap', 'rowHeight', 'rowCantSplit', 'distributeRows', 'columnWidth', 'distributeColumns', 'toggleHeaderRow',
    'cellTextDirection', 'sortTable', 'openTableSort', 'tableFormula', 'openTableFormula', 'updateTableFormulas']));
  const cases: Array<[unknown, unknown]> = [
    ['addRowAbove', { kind: 'insertTableRow', payload: { side: 'above' } }],
    ['addRowBelow', { kind: 'insertTableRow', payload: { side: 'below' } }],
    ['addColumnLeft', { kind: 'insertTableColumn', payload: { side: 'left' } }],
    ['addColumnRight', { kind: 'insertTableColumn', payload: { side: 'right' } }],
    ['deleteRow', { kind: 'deleteTableRow', payload: {} }],
    ['deleteColumn', { kind: 'deleteTableColumn', payload: {} }],
    ['deleteTable', { kind: 'deleteTable', payload: {} }],
    ['mergeCells', { kind: 'mergeTableCells', payload: {} }],
    [{ type: 'cellFillColor', color: '#FF0000' }, { kind: 'setTableCellShading', payload: { color: 'FF0000' } }],
    [{ type: 'cellFillColor', color: null }, { kind: 'setTableCellShading', payload: { color: null } }],
    [{ type: 'cellTextDirection', direction: 'btLr' }, { kind: 'setTableProperties', payload: { op: 'format', patch: { cells: { textDirection: 'btLr' } } } }],
    [{ type: 'cellTextDirection', direction: null }, { kind: 'setTableProperties', payload: { op: 'format', patch: { cells: { textDirection: null } } } }],
  ];
  for (const [action] of cases) {
    expect(await controller.commands.store.execute('tableAction', action as never)).toMatchObject({ ok: true, status: 'executed' });
  }
  expect((submit.mock.calls as unknown as Array<[unknown, unknown]>).map(([intent, options]) => ({ intent, options })))
    .toEqual(cases.map(([, intent]) => ({ intent, options: { fence: true } })));
  submit.mockImplementation(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason: 'invalid-cell-target' }) } }));
  expect(await controller.commands.store.execute('tableAction', 'deleteRow')).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
});

test('cell settings submit one worker command for the selected cells', async () => {
  const { controller, submit, viewStore } = tableFixture();
  const run = async (action: unknown, patch: unknown) => {
    expect(await controller.commands.store.execute('tableAction', action as never)).toMatchObject({ ok: true, status: 'executed' });
    expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableProperties', payload: { op: 'format', patch: { cells: patch } } });
  };
  await run({ type: 'cellMargins', margins: { top: 56.7, left: 0, right: undefined } }, { margins: { top: 57, left: 0 } });
  await run({ type: 'cellVerticalAlign', align: 'bottom' }, { verticalAlign: 'bottom' });
  await run({ type: 'toggleNoWrap' }, { noWrap: true });
  const current = viewStore.getSnapshot();
  viewStore.acceptWorkerState(current.identity, { ...current, epoch: 1, selection: null, editState: { ...current.editState!,
    tableContext: { ...current.editState!.tableContext!, cellMargins: { left: 300 }, cellNoWrap: true, cellVerticalAlign: 'center' } } });
  expect(controller.commands.store.getState('tableAction').value)
    .toMatchObject({ cellMargins: { left: 300 }, cellNoWrap: true, cellVerticalAlign: 'center' });
  await run({ type: 'toggleNoWrap' }, { noWrap: false });
  submit.mockClear();
  for (const action of [{ type: 'cellMargins', margins: {} }, { type: 'cellMargins', margins: { top: -1 } },
    { type: 'cellMargins', margins: { start: 5 } }, { type: 'cellVerticalAlign', align: 'both' }]) {
    expect(await controller.commands.store.execute('tableAction', action as never)).toMatchObject({ ok: false });
  }
  expect(submit).not.toHaveBeenCalled();
});

test('the header row toggle covers the selected rows', async () => {
  for (const [context, count] of [
    [{}, 1],
    [{ headerRows: 1 }, 0],
    [{ selectedRows: { first: 0, last: 1 } }, 2],
    [{ rowIndex: 1, headerRows: 1 }, 2],
    [{ rowIndex: 1, headerRows: 2 }, 1],
    [{ rowIndex: 1, headerRows: 1, selectedRows: { first: 0, last: 1 } }, 2],
    [{ rowIndex: 1, headerRows: 2, selectedRows: { first: 0, last: 1 } }, 0],
  ] as const) {
    const { controller, submit } = tableFixture(context);
    expect(await controller.commands.store.execute('tableAction', { type: 'toggleHeaderRow' })).toMatchObject({ ok: true });
    expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableHeaderRows', payload: { count } });
  }
});

test('diagonal border actions draw a missing line and remove a drawn one', async () => {
  const pen = { style: 'single', size: 4, color: { rgb: '000000' } };
  const none = { style: 'none', size: 0, color: { rgb: '000000' } };
  for (const drawn of [false, true]) {
    const { controller, submit } = tableFixture({ cellDiagonals: { down: drawn, up: !drawn } });
    expect(await controller.commands.store.execute('tableAction', 'borderDiagonalDown')).toMatchObject({ ok: true, status: 'executed' });
    expect(await controller.commands.store.execute('tableAction', 'borderDiagonalUp')).toMatchObject({ ok: true, status: 'executed' });
    expect((submit.mock.calls as unknown as Array<[unknown]>).map(([intent]) => intent)).toEqual([
      { kind: 'setTableBorders', payload: { borders: { tl2br: drawn ? none : pen } } },
      { kind: 'setTableBorders', payload: { borders: { tr2bl: drawn ? pen : none } } },
    ]);
  }
});

test('table border actions submit hybrid presets and pen state', async () => {
  const { controller, submit, viewStore } = tableFixture();
  const pen = { style: 'single', size: 4, color: { rgb: '000000' } };
  const all = (border: typeof pen) => ({ top: border, bottom: border, left: border, right: border, insideH: border, insideV: border });
  const none = { style: 'none', size: 0, color: { rgb: '000000' } };
  const cases: Array<[unknown, unknown]> = [
    ['borderAll', { kind: 'setTableBorders', payload: { borders: all(pen) } }],
    ['borderOutside', { kind: 'setTableBorders', payload: { borders: { top: pen, bottom: pen, left: pen, right: pen } } }],
    ['borderInside', { kind: 'setTableBorders', payload: { borders: { insideH: pen, insideV: pen } } }],
    ['borderNone', { kind: 'setTableBorders', payload: { borders: { ...all(none), tl2br: none, tr2bl: none } } }],
    ['borderTop', { kind: 'setTableBorders', payload: { borders: { top: pen } } }],
    ['borderBottom', { kind: 'setTableBorders', payload: { borders: { bottom: pen } } }],
    ['borderLeft', { kind: 'setTableBorders', payload: { borders: { left: pen } } }],
    ['borderRight', { kind: 'setTableBorders', payload: { borders: { right: pen } } }],
  ];
  for (const [action] of cases) {
    expect(await controller.commands.store.execute('tableAction', action as never)).toMatchObject({ ok: true, status: 'executed' });
  }
  expect((submit.mock.calls as unknown as Array<[unknown, unknown]>).map(([intent, options]) => ({ intent, options })))
    .toEqual(cases.map(([, intent]) => ({ intent, options: { fence: true } })));
  submit.mockClear();
  const red = { style: 'single', size: 4, color: { rgb: 'FF0000' } };
  expect(await controller.commands.store.execute('tableAction', { type: 'borderColor', color: '#FF0000' })).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders', payload: { borders: all(red) } });
  const wide = { style: 'single', size: 12, color: { rgb: 'FF0000' } };
  expect(await controller.commands.store.execute('tableAction', { type: 'borderWidth', size: 12 })).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders', payload: { borders: all(wide) } });
  expect(await controller.commands.store.execute('tableAction', 'borderTop')).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders', payload: { borders: { top: wide } } });
  expect(await controller.commands.store.execute('tableAction', { type: 'cellBorder', side: 'left', style: 'double', size: 6, color: '#00FF00' })).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders',
    payload: { borders: { left: { style: 'double', size: 6, color: { rgb: '00FF00' } } } } });
  expect(await controller.commands.store.execute('tableAction', 'borderTop')).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders', payload: { borders: { top: wide } } });
  const grid = { style: 'single', size: 4, color: { rgb: '000000' } };
  expect(await controller.commands.store.execute('tableAction', { type: 'applyTableStyle', styleId: 'TableGrid' })).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders', payload: { borders: all(grid) } });
  submit.mockClear();
  expect(await controller.commands.store.execute('tableAction', { type: 'applyTableStyle', styleId: 'TableNormal' })).toMatchObject({ ok: true, status: 'noop' });
  expect(await controller.commands.store.execute('tableAction', { type: 'applyTableStyle', styleId: 'MissingStyle' })).toMatchObject({ ok: true, status: 'noop' });
  expect(submit).not.toHaveBeenCalled();
  const current = viewStore.getSnapshot();
  viewStore.acceptWorkerState(current.identity, { ...current, epoch: 1, selection: null,
    editState: { ...current.editState!, tableContext: { ...current.editState!.tableContext!,
      cellBorderColor: { rgb: '112233' } } } });
  const synced = { style: 'single', size: 12, color: { rgb: '112233' } };
  expect(await controller.commands.store.execute('tableAction', { type: 'borderWidth', size: 12 })).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders', payload: { borders: all(synced) } });
  expect(await controller.commands.store.execute('tableAction', { type: 'borderColor', color: '#FF0000' })).toMatchObject({ ok: true });
  expect(await controller.commands.store.execute('tableAction', 'borderTop')).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableBorders',
    payload: { borders: { top: { style: 'single', size: 12, color: { rgb: 'FF0000' } } } } });
});

test('formulas are submitted with the language and the errors of the editor', async () => {
  const cellFormula = { formula: '=SUM(LEFT)', format: '0.00' };
  const { controller, submit, read } = tableFixture({ cellFormula });
  expect(controller.commands.store.getState('tableAction').value).toMatchObject({ cellFormula });
  const formula: DocxTableAction = { type: 'tableFormula', formula: '=SUM(ABOVE)', format: '0,00' };
  for (const [i18n, language, zero] of [
    [undefined, 'en', 'Zero Divide'], [{ _lang: 'pl', table: { formula: { errors: { divideByZero: 'Dzielenie przez zero' } } } }, 'pl', 'Dzielenie przez zero'],
  ] as const) {
    controller.update({ read: read as never, focus() {}, zoom: 1, i18n } as never);
    const shared = { language, errors: expect.objectContaining({ 'divide-by-zero': zero, cycle: 'Circular Reference' }) };
    for (const [action, payload] of [
      [formula, { op: 'formula', patch: { ...shared, formula: '=SUM(ABOVE)', format: '0,00' } }], [{ type: 'updateTableFormulas' }, { op: 'updateFormulas', patch: shared }],
    ] as const) {
      expect(await controller.commands.store.execute('tableAction', action)).toMatchObject({ ok: true });
      expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableProperties', payload });
    }
  }
  submit.mockClear();
  for (const wrong of [{ formula: '' }, { formula: 5 }, { format: 5 }]) {
    expect(await controller.commands.store.execute('tableAction', { ...formula, ...wrong } as never)).toMatchObject({ ok: false, failure: { code: 'invalid-arguments' } });
  }
  const openTableFormula = mock(() => {});
  controller.update({ read: read as never, focus() {}, zoom: 1, openTableFormula } as never);
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableFormula' })).toMatchObject({ ok: true, status: 'opened' });
  expect(openTableFormula).toHaveBeenCalledTimes(1);
  controller.update({ read: read as never, focus() {}, zoom: 1, mode: 'suggesting' } as never);
  for (const action of [formula, { type: 'openTableFormula' }, { type: 'updateTableFormulas' }] as DocxTableAction[]) {
    expect(controller.commands.store.getState('tableAction', action)).toMatchObject({ enabled: false, disabledReason: { code: 'suggesting-unsupported' } });
  }
  expect(submit).not.toHaveBeenCalled();
});

test('sorting submits the rows and columns with the language of the editor', async () => {
  const { controller, submit, read } = tableFixture({ columnIndex: 2, headerRow: false, cells: { anchor: { row: 2 }, head: { row: 1 } } });
  expect(controller.commands.store.getState('tableAction').value)
    .toMatchObject({ columnIndex: 2, columnCount: 3, selectedRowCount: 2, headerRow: false });
  const sort = { keys: [{ column: 2, direction: 'descending', type: 'number' }], header: true, rows: 'all' } as const;
  for (const [i18n, language] of [[undefined, 'en'], [{ _lang: 'pl' }, 'pl']] as const) {
    controller.update({ read: read as never, focus() {}, zoom: 1, i18n } as never);
    expect(await controller.commands.store.execute('tableAction', { type: 'sortTable', ...sort, keys: [...sort.keys] })).toMatchObject({ ok: true });
    expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableProperties', payload: { op: 'sort', patch: { ...sort, language } } });
  }
  submit.mockClear();
  for (const wrong of [{ keys: [] }, { keys: [{ column: -1, direction: 'ascending' }] }, { keys: [{ column: 0, direction: 'up' }] }, { rows: 'some' }]) {
    expect(await controller.commands.store.execute('tableAction', { type: 'sortTable', ...sort, ...wrong } as never)).toMatchObject({ ok: false, failure: { code: 'invalid-arguments' } });
  }
  const openTableSort = mock(() => {});
  controller.update({ read: read as never, focus() {}, zoom: 1, openTableSort } as never);
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableSort' })).toMatchObject({ ok: true, status: 'opened' });
  expect(openTableSort).toHaveBeenCalledTimes(1);
  controller.update({ read: read as never, focus() {}, zoom: 1, mode: 'suggesting' } as never);
  const actions: DocxTableAction[] = [{ type: 'openTableSort' }, { type: 'sortTable', ...sort, keys: [...sort.keys] }];
  for (const action of actions) {
    expect(controller.commands.store.getState('tableAction', action)).toMatchObject({ enabled: false, disabledReason: { code: 'suggesting-unsupported' } });
  }
  expect(submit).not.toHaveBeenCalled();
});

test('worker route refuses a table action it does not know', async () => {
  const { controller, submit } = tableFixture();
  for (const action of [{ type: 'unknownTableAction' }]) {
    expect(controller.commands.store.getState('tableAction', action as never))
      .toMatchObject({ enabled: false, disabledReason: { code: 'unsupported-command' } });
    expect(await controller.commands.store.execute('tableAction', action as never)).toMatchObject({ ok: false });
  }
  expect(submit).not.toHaveBeenCalled();
});

test('row and column size actions submit the table size commands', async () => {
  const { controller, submit } = tableFixture();
  for (const [action, payload] of [
    [{ type: 'rowHeight', height: 567, rule: 'exact' }, { op: 'format', patch: { rows: { height: { exact: 567 } } } }],
    [{ type: 'rowHeight', height: 567 }, { op: 'format', patch: { rows: { height: { atLeast: 567 } } } }],
    [{ type: 'rowHeight', height: null }, { op: 'format', patch: { rows: { height: 'auto' } } }],
    [{ type: 'rowHeight', height: 400, rule: 'auto' }, { op: 'format', patch: { rows: { height: 'auto' } } }],
    [{ type: 'rowCantSplit', cantSplit: true }, { op: 'format', patch: { rows: { cantSplit: true } } }],
    [{ type: 'columnWidth', width: 1134 }, { op: 'format', patch: { columns: { width: 1134 } } }],
    [{ type: 'distributeColumns' }, { op: 'format', patch: { columns: { width: 'equal' } } }],
  ] as const) {
    expect(await controller.commands.store.execute('tableAction', action)).toMatchObject({ ok: true });
    expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableProperties', payload });
  }
  submit.mockClear();
  for (const action of [{ type: 'rowHeight', height: -1 }, { type: 'columnWidth', width: 0 }] as const) {
    expect(await controller.commands.store.execute('tableAction', action)).toMatchObject({ ok: false });
  }
  expect(submit).not.toHaveBeenCalled();
});

test('making rows or columns equal and fitting a table wait until the current document is laid out', async () => {
  const { controller, binding, submit, viewStore, show } = tableFixture({ rowCount: 2, columnCount: 2 });
  const sent = () => (submit.mock.calls as unknown as unknown[][]).map(([intent]) => intent);
  const equalColumns = { kind: 'setTableProperties', payload: { op: 'format', patch: { columns: { width: 'equal' } } } };
  expect(await controller.commands.store.execute('tableAction', { type: 'distributeRows' })).toMatchObject({ ok: true });
  expect(await controller.commands.store.execute('tableAction', { type: 'distributeColumns' })).toMatchObject({ ok: true });
  expect(await controller.commands.store.execute('tableAction', { type: 'autoFitContents' })).toMatchObject({ ok: true });
  expect(sent()).toEqual([{ kind: 'setTableProperties', payload: { op: 'equalRows' } }, equalColumns, { kind: 'autoFitTable', payload: {} }]);

  submit.mockClear();
  const edited = viewStore.getSnapshot();
  viewStore.acceptWorkerState(edited.identity, { ...edited, epoch: 1, selection: null, version: edited.version + 1, throughSeq: 1 });
  const waiting = controller.commands.store.execute('tableAction', { type: 'distributeColumns' });
  await new Promise((resolve) => setTimeout(resolve, 5));
  expect(submit).not.toHaveBeenCalled();
  show('edited', 1);
  expect(await waiting).toMatchObject({ ok: true });
  expect(sent()).toEqual([equalColumns]);

  submit.mockClear();
  const later = viewStore.getSnapshot();
  viewStore.acceptWorkerState(later.identity, { ...later, epoch: 1, selection: null, version: later.version + 1, throughSeq: 2 });
  const replaced = controller.commands.store.execute('tableAction', { type: 'distributeRows' });
  await new Promise((resolve) => setTimeout(resolve, 5));
  controller.attach({ ...binding } as never);
  expect(await replaced).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
  expect(submit).not.toHaveBeenCalled();
});

test('size commands given together run one after another, each on the layout the one before leads to', async () => {
  const { controller, submit, viewStore, show } = tableFixture({ rowCount: 2, columnCount: 2 });
  let seq = 0;
  let laidOut = 0;
  const edit = () => {
    const view = viewStore.getSnapshot();
    seq += 1;
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: null, version: seq, throughSeq: seq });
  };
  submit.mockImplementation((() => {
    if (laidOut !== seq) return { status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason: 'layout-pending' }) } };
    edit();
    return { status: 'submitted', ticket: { ack: Promise.resolve({ status: 'applied' }) } };
  }) as never);
  edit();
  const both = [{ type: 'distributeRows' }, { type: 'distributeColumns' }].map((action) => controller.commands.store.execute('tableAction', action as never));
  for (const calls of [1, 2]) {
    laidOut = seq;
    show(`layout ${seq}`, seq);
    await new Promise((resolve) => setTimeout(resolve, 5));
    expect(submit).toHaveBeenCalledTimes(calls);
  }
  expect(await Promise.all(both)).toMatchObject([{ ok: true }, { ok: true }]);
});

test('a size command waiting for the layout stops when the document may not be edited any more', async () => {
  for (const [now, code] of [[{ readOnly: true }, 'read-only'], [{ mode: 'viewing' }, 'viewing-mode'], [{ mode: 'suggesting' }, 'suggesting-unsupported'], [{}, null]] as const) {
    const { controller, submit, viewStore, show } = tableFixture({ rowCount: 2, columnCount: 2 });
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: null, version: 1, throughSeq: 1 });
    const waiting = controller.commands.store.execute('tableAction', { type: 'distributeColumns' });
    await new Promise((resolve) => setTimeout(resolve, 5));
    controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, ...now } as never);
    show('laid out', 1);
    expect(await waiting).toMatchObject(code ? { ok: false, failure: { code } } : { ok: true });
    expect(submit).toHaveBeenCalledTimes(code ? 0 : 1);
  }
});

test('a size command waiting for the layout keeps its table and stops when another one is selected', async () => {
  const { controller, submit, viewStore, show } = tableFixture({ rowCount: 2, columnCount: 2 });
  const at = (story: string, offset = 0) => ({ anchor: { story, paraId: 'p1', offset }, focus: { story, paraId: 'p1', offset } });
  let seq = 0;
  const edit = (selection: ReturnType<typeof at>, typed = true) => {
    const view = viewStore.getSnapshot();
    if (typed) seq += 1;
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection, version: view.version + (typed ? 1 : 0), throughSeq: seq });
  };
  for (const [type, payload] of [['distributeRows', { op: 'equalRows' }], ['distributeColumns', { op: 'format' }], ['autoFitContents', {}]] as const) {
    for (const [next, ok] of [[at('body:t0:r0c0', 3), true], [at('body:t1:r0c0'), false]] as const) {
      submit.mockClear();
      edit(at('body:t0:r0c0'));
      const waiting = controller.commands.store.execute('tableAction', { type });
      await new Promise((resolve) => setTimeout(resolve, 5));
      edit(next, false);
      show(`layout ${type} ${ok}`, seq);
      if (ok) {
        expect(await waiting).toMatchObject({ ok: true });
        expect((submit.mock.calls as unknown as unknown[][])[0]![0]).toMatchObject({ payload: { ...payload, selection: next } });
      } else {
        expect(await waiting).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
        expect(submit).not.toHaveBeenCalled();
      }
    }
  }
});

test('a size command waiting for the layout stops when the cell selection is extended meanwhile', async () => {
  const { controller, submit, viewStore, show } = tableFixture({ rowCount: 2, columnCount: 3 });
  const selection = { anchor: { story: 'body:t0:r0c0', paraId: 'p1', offset: 0 }, focus: { story: 'body:t0:r0c0', paraId: 'p1', offset: 0 } };
  const select = (columnIndex: number, seq: number) => {
    const view = viewStore.getSnapshot();
    const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection, version: seq, throughSeq: seq, editState: { ...view.editState!,
      tableContext: { ...view.editState!.tableContext!, columnIndex, cells: { anchor: at, head: { ...at, column: columnIndex } } } } });
  };
  for (const [extended, ok] of [[1, true], [2, false]] as const) {
    submit.mockClear();
    select(1, extended);
    const waiting = controller.commands.store.execute('tableAction', { type: 'distributeColumns' });
    await new Promise((resolve) => setTimeout(resolve, 5));
    select(extended, extended);
    show(`layout ${extended}`, extended);
    expect(await waiting).toMatchObject(ok ? { ok: true } : { ok: false, failure: { code: 'target-changed' } });
    expect(submit).toHaveBeenCalledTimes(ok ? 1 : 0);
  }
});

test('table properties apply sizes together with the table settings', async () => {
  const { controller, submit, read, viewStore, show } = tableFixture({ rowCount: 2, columnCount: 2, rowHeight: { atLeast: 400 }, rowCantSplit: true, columnWidth: 2000 });
  const view = viewStore.getSnapshot();
  const selection = { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } };
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection });
  const openTableProperties = mock((_initial: unknown, _apply: (props: unknown, change?: unknown) => Promise<unknown>, _sizes: unknown) => {});
  read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
  const readAt = mock(async () => ({ status: 'ok', version: 'native', value: { kind: 'table', properties: { justification: 'center' }, shownColumnWidth: 4680, keptRowHeight: 200, exactRowHeight: 280 } }));
  const onTableChangeRefused = mock(() => {});
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1, openTableProperties, onTableChangeRefused } as never);
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true });
  const [, apply, sizes] = openTableProperties.mock.calls[0]!;
  expect(sizes).toEqual({ rowHeight: { atLeast: 400 }, rowCantSplit: true, columnWidth: 4680, shownRowHeight: 280, keptRowHeight: 200 });
  expect(await apply({ justification: 'left' }, { rows: { cantSplit: false }, columns: { width: 1500 } })).toMatchObject({ ok: true });
  expect((submit.mock.calls as unknown as unknown[][]).map(([intent]) => intent)).toEqual([{ kind: 'setTableProperties', payload: {
    op: 'format', patch: { table: { justification: 'left' }, rows: { cantSplit: false }, columns: { width: 1500 } },
    expectVersion: 'native', selection } }]);
  expect(onTableChangeRefused).not.toHaveBeenCalled();

  submit.mockImplementation(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason: 'layout-pending' }) } }));
  for (const action of [{ type: 'distributeRows' }, { type: 'columnWidth', width: 1500 }, { type: 'distributeColumns' }, { type: 'autoFitContents' }] as const) {
    expect(await controller.commands.store.execute('tableAction', action))
      .toMatchObject({ ok: false, failure: { message: 'The table is not laid out yet.' } });
  }
  expect(onTableChangeRefused).toHaveBeenCalledTimes(4);
  await controller.commands.store.execute('tableAction', { type: 'openTableProperties' });
  expect(await openTableProperties.mock.calls[1]![1]({}, { columns: { width: 1500 } })).toMatchObject({ ok: false });
  expect(onTableChangeRefused).toHaveBeenCalledTimes(5);

  show('changed while opening');
  readAt.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { kind: 'table', properties: { justification: 'center' } } }) as never);
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true });
  expect((openTableProperties.mock.calls[2]![2] as { shownRowHeight?: number }).shownRowHeight).toBeUndefined();
});

test('table properties leave the sizes alone when other cells are selected meanwhile', async () => {
  for (const [extended, change, ok] of [[true, { rows: { cantSplit: true } }, false], [true, undefined, true], [false, { rows: { cantSplit: true } }, true]] as const) {
    const { controller, submit, read, viewStore } = tableFixture({ rowCount: 2, columnCount: 2, columnIndex: 0 });
    const selection = { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } };
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection });
    const openTableProperties = mock((_initial: unknown, _apply: (props: unknown, change?: unknown) => Promise<unknown>, _sizes: unknown) => {});
    read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
    const readAt = mock(async () => ({ status: 'ok', version: 'native', value: { kind: 'table', properties: {} } }));
    controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1, openTableProperties } as never);
    expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true });
    const opened = viewStore.getSnapshot();
    const at = { story: 'body', tableIndex: 0, row: 0, column: 0 };
    if (extended) viewStore.acceptWorkerState(opened.identity, { ...opened, epoch: 1, selection, editState: { ...opened.editState!,
      tableContext: { ...opened.editState!.tableContext!, rowIndex: 1, cells: { anchor: at, head: { ...at, row: 1 } } } } });
    expect(await openTableProperties.mock.calls[0]![1]({ justification: 'left' }, change)).toMatchObject(ok ? { ok: true } : { ok: false, failure: { code: 'target-changed' } });
    expect(submit).toHaveBeenCalledTimes(ok ? 1 : 0);
  }
});

test('table structure gates follow last row and column, merge selection and suggesting mode', async () => {
  const single = tableFixture({ rowCount: 1, columnCount: 1, hasMultiCellSelection: false });
  expect(single.controller.commands.store.getState('tableAction', 'deleteRow'))
    .toMatchObject({ enabled: false, disabledReason: { code: 'last-row' } });
  expect(single.controller.commands.store.getState('tableAction', 'deleteColumn'))
    .toMatchObject({ enabled: false, disabledReason: { code: 'last-column' } });
  expect(single.controller.commands.store.getState('tableAction', 'mergeCells'))
    .toMatchObject({ enabled: false, disabledReason: { code: 'multiple-cells-required' } });

  const { controller } = tableFixture();
  expect(await controller.commands.store.execute('editingMode', { mode: 'suggesting' })).toMatchObject({ ok: true });
  for (const action of ['addRowAbove', 'addRowBelow', 'deleteRow', 'deleteTable'] as const) {
    expect(controller.commands.store.getState('tableAction', action)).toMatchObject({ enabled: true });
  }
  for (const action of ['addColumnLeft', 'addColumnRight', 'deleteColumn', 'mergeCells', 'splitCell'] as const) {
    expect(controller.commands.store.getState('tableAction', action))
      .toMatchObject({ enabled: false, disabledReason: { code: 'suggesting-unsupported' } });
  }
  expect(controller.commands.store.getState('tableAction', { type: 'cellFillColor', color: 'FF0000' }))
    .toMatchObject({ enabled: false, disabledReason: { code: 'suggesting-unsupported' } });
});

test('splitCell opens the dialog with span defaults and submits splitTableCell on apply', async () => {
  const { controller, submit } = tableFixture({ rowSpan: 1, columnSpan: 2 });
  let captured: { defaults: unknown; apply(rows: number, columns: number): Promise<unknown> } | undefined;
  const openSplitCell = mock((defaults: unknown, apply: (rows: number, columns: number) => Promise<unknown>) => {
    captured = { defaults, apply };
  });
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, openSplitCell } as never);
  expect(await controller.commands.store.execute('tableAction', 'splitCell')).toMatchObject({ ok: true, status: 'opened' });
  expect(openSplitCell).toHaveBeenCalledTimes(1);
  expect(captured!.defaults).toEqual({ initialRows: 1, initialCols: 2, minRows: 1, minCols: 2 });
  expect(submit).not.toHaveBeenCalled();
  expect(await captured!.apply(1, 3)).toMatchObject({ ok: true, status: 'executed' });
  expect((submit.mock.calls as unknown as Array<[unknown, unknown]>).map(([intent, options]) => ({ intent, options })))
    .toEqual([{ intent: { kind: 'splitTableCell', payload: { rows: 1, columns: 3 } }, options: { fence: true } }]);
});

test('table properties open waits for admitted input', async () => {
  const { controller, binding, submit, read, viewStore } = tableFixture();
  const view = viewStore.getSnapshot();
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } } });
  const order: string[] = [];
  let releaseTyping!: () => void;
  const typing = new Promise<void>((resolve) => { releaseTyping = resolve; });
  let submissions = 0;
  const session = {
    state: { epoch: 1, version: 0, throughSeq: 0, presentedThroughSeq: 0, selection: null, editState: undefined },
    submit(kind: string) {
      order.push(kind);
      submissions += 1;
      const seq = submissions;
      return { id: seq, seq,
        ack: (seq === 1 ? typing : Promise.resolve()).then(() => ({ status: 'applied' as const, seq })),
        presented: Promise.resolve('presented' as const) };
    },
    flush: async () => {},
  };
  binding.session = session as never;
  binding.admission = createInputAdmission({ session: session as never, viewStore,
    echoPainter: { disable() {}, preview: () => undefined } as never });
  admitIntent(binding.admission, { kind: 'insertText', payload: { text: 'x' } });
  const composition = binding.admission.reserveComposition();
  admitIntent(binding.admission, { kind: 'insertText', payload: { text: 'y' } });
  let captured: { initial: unknown; apply(props: unknown, change?: unknown): Promise<unknown> } | undefined;
  const openTableProperties = mock((initial: unknown, apply: (props: unknown, change?: unknown) => Promise<unknown>) => {
    captured = { initial, apply };
  });
  read.mockImplementation(async () => { order.push('read'); return { status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }; });
  const readAt = mock(async () => { order.push('readAt'); return { status: 'ok', version: 'native',
    value: { kind: 'table', properties: { width: 2500, widthType: 'pct', justification: 'center' } } }; });
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1, openTableProperties } as never);
  const opening = controller.commands.store.execute('tableAction', { type: 'openTableProperties' });
  await new Promise((resolve) => setTimeout(resolve, 0));
  await new Promise((resolve) => setTimeout(resolve, 0));
  expect(openTableProperties).not.toHaveBeenCalled();
  expect(readAt).not.toHaveBeenCalled();
  releaseTyping();
  binding.admission.settleComposition(composition.slot, { text: 'z', target: composition.target });
  expect(await opening).toMatchObject({ ok: true, status: 'opened' });
  expect(order).toEqual(['insertText', 'replaceSelection', 'insertText', 'read', 'readAt']);
  expect(openTableProperties).toHaveBeenCalledTimes(1);
  expect(captured!.initial).toEqual({ width: 2500, widthType: 'pct', justification: 'center' });
  expect(readAt).toHaveBeenCalledWith({ kind: 'properties', target: { kind: 'tableSelection', selection: { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } } } }, 'native');
  expect(submit).not.toHaveBeenCalled();
  expect(await captured!.apply({ width: null, widthType: 'auto', justification: 'left' })).toMatchObject({ ok: true });
  expect((submit.mock.calls as unknown as Array<[unknown, unknown]>).map(([intent, options]) => ({ intent, options }))).toEqual([{
    intent: { kind: 'setTableProperties', payload: { op: 'patch', patch: { width: null, widthType: 'auto', justification: 'left' }, expectVersion: 'native', selection: { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } } } },
    options: { fence: true },
  }]);
  submit.mockClear();
  const at = { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } };
  for (const [table, change] of [
    [{}, { cells: { margins: { left: 90 } } }],
    [{ justification: 'left' }, { cells: { margins: { top: 5 } }, rows: { cantSplit: true } }],
  ]) {
    expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true });
    expect(await captured!.apply(table, change)).toMatchObject({ ok: true });
    expect((submit.mock.calls.at(-1) as unknown[])[0])
      .toEqual({ kind: 'setTableProperties', payload: { op: 'format', patch: { table, ...change }, expectVersion: 'native', selection: at } });
  }
  expect(submit).toHaveBeenCalledTimes(2);
  binding.admission.dispose();
});

test('table properties show the cell margins, and show and change the indent, title and description', async () => {
  const { controller, submit, read, viewStore } = tableFixture();
  const at = { anchor: { story: 'body', paraId: 'p1', offset: 0 }, focus: { story: 'body', paraId: 'p1', offset: 0 } };
  const current = viewStore.getSnapshot();
  const table = { tableIndent: -200, tableCaption: 'Orders', tableDescription: '', cellMargins: { top: 0, left: 108 } };
  viewStore.acceptWorkerState(current.identity, { ...current, epoch: 1, selection: at,
    editState: { ...current.editState!, tableContext: { ...current.editState!.tableContext!, ...table } } });
  expect(controller.commands.store.getState('tableAction').value).toMatchObject(table);
  read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
  const readAt = mock(async () => ({ status: 'ok', version: 'native',
    value: { kind: 'table', properties: { width: null, widthType: 'auto', justification: 'left' } } }));
  let captured: { initial: unknown; apply(props: unknown): Promise<unknown>; sizes: unknown } | undefined;
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1,
    openTableProperties: (initial: unknown, apply: (props: unknown) => Promise<unknown>, sizes: unknown) => { captured = { initial, apply, sizes }; } } as never);
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true });
  expect(captured!.initial).toEqual({ width: null, widthType: 'auto', justification: 'left', indent: -200, caption: 'Orders', description: '' });
  expect(captured!.sizes).toMatchObject({ cellMargins: { top: 0, left: 108 } });
  const props = { indent: 300, caption: null, description: 'By month' };
  expect(await captured!.apply(props)).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0])
    .toEqual({ kind: 'setTableProperties', payload: { op: 'patch', patch: props, expectVersion: 'native', selection: at } });
  expect(await controller.commands.store.execute('tableAction', { type: 'tableProperties', props })).toMatchObject({ ok: true });
  expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'setTableProperties', payload: { op: 'patch', patch: props } });
});

test('table properties apply rejects changed origin', async () => {
  const { controller, binding, submit, read, viewStore } = tableFixture();
  const view = viewStore.getSnapshot();
  const at = (offset: number) => ({ anchor: { story: 'body', paraId: 'p1', offset }, focus: { story: 'body', paraId: 'p1', offset } });
  const moveSelection = (offset: number) => {
    const current = viewStore.getSnapshot();
    viewStore.acceptWorkerState(current.identity, { ...current, epoch: 1, selection: at(offset) });
  };
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: at(0) });
  let captured: { apply(props: unknown): Promise<unknown> } | undefined;
  const openTableProperties = mock((_initial: unknown, apply: (props: unknown) => Promise<unknown>) => { captured = { apply }; });
  read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
  const readAt = mock(async () => ({ status: 'ok', version: 'native',
    value: { kind: 'table', properties: { width: 2500, widthType: 'pct', justification: 'center' } } }));
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1, openTableProperties } as never);
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true, status: 'opened' });
  moveSelection(1);
  expect(await captured!.apply({ width: 100, widthType: 'dxa', justification: 'right' }))
    .toMatchObject({ ok: false, failure: { code: 'target-changed' } });
  expect(submit).not.toHaveBeenCalled();
  moveSelection(0);
  readAt.mockImplementation(async () => {
    moveSelection(1);
    return { status: 'ok', version: 'native',
      value: { kind: 'table', properties: { width: 2500, widthType: 'pct', justification: 'center' } } };
  });
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' }))
    .toMatchObject({ ok: false, failure: { code: 'target-changed' } });
  expect(openTableProperties).toHaveBeenCalledTimes(1);
  expect(submit).not.toHaveBeenCalled();
  moveSelection(0);
  readAt.mockImplementation(async () => ({ status: 'ok', version: 'native',
    value: { kind: 'table', properties: { width: 2500, widthType: 'pct', justification: 'center' } } }));
  expect(await controller.commands.store.execute('tableAction', { type: 'openTableProperties' })).toMatchObject({ ok: true, status: 'opened' });
  controller.detach(binding);
  controller.attach({ ...binding } as never);
  expect(await captured!.apply({ width: 100, widthType: 'dxa', justification: 'right' }))
    .toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
  expect(submit).not.toHaveBeenCalled();
});

test('internal modes remain switchable after viewing and update mutation author context', async () => {
  const { controller, binding } = fixture();
  const author = mock((_name: string | null) => {});
  binding.admission.setSuggesting = author;
  controller.attach(binding);
  expect(await controller.commands.store.execute('editingMode', { mode: 'suggesting' })).toMatchObject({ ok: true });
  expect(controller.environment().mode).toBe('suggesting');
  expect(author).toHaveBeenLastCalledWith('User');
  expect(await controller.commands.store.execute('editingMode', { mode: 'viewing' })).toMatchObject({ ok: true });
  expect(controller.commands.store.getState('undo').enabled).toBe(false);
  expect(controller.commands.store.getState('editingMode', { mode: 'editing' }).enabled).toBe(true);
  expect(await controller.commands.store.execute('editingMode', { mode: 'editing' })).toMatchObject({ ok: true });
  expect(author).toHaveBeenLastCalledWith(null);
});

test('controlled mode requests notify the host and preserve the committed prop', async () => {
  const { controller, binding } = fixture();
  const onModeChange = mock(() => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, mode: 'editing', onModeChange });
  controller.attach(binding);
  expect(await controller.commands.store.execute('editingMode', { mode: 'suggesting' })).toMatchObject({ ok: true, status: 'requested' });
  expect(onModeChange).toHaveBeenCalledWith('suggesting');
  expect(controller.environment().mode).toBe('editing');
});

test('queries pin the native version and refuse commands after replacement', async () => {
  const { controller, binding, read } = fixture();
  const readAt = mock(async () => ({ status: 'ok', version: 'native', value: { metadata: {}, geometry: [], frameEpoch: 1, layoutRevision: 1 } }));
  read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'noop' }) } }));
  binding.commands = { submit } as never;
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1 });
  controller.attach(binding);
  const query = await controller.query({ kind: 'partSnapshot' });
  expect(readAt).toHaveBeenCalledWith({ kind: 'partSnapshot' }, 'native');
  expect(await controller.applyQuery(query, { kind: 'setWatermark', payload: { watermark: null, expectVersion: query.version } }))
    .toMatchObject({ ok: true, status: 'noop' });
  expect((submit.mock.calls[0] as unknown[])[0]).toMatchObject({ kind: 'setWatermark', payload: { watermark: null, expectVersion: 'native' } });
  controller.detach(binding);
  controller.attach({ ...binding } as PeerlessEditSessionBinding);
  expect(await controller.applyQuery(query, { kind: 'setWatermark', payload: { watermark: null, expectVersion: query.version } }))
    .toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
  expect(submit).toHaveBeenCalledTimes(1);
});

function versionedFixture() {
  const base = fixture();
  let native = 'native-0';
  base.read.mockImplementation(async () => ({ status: 'ok', version: native, value: { version: native, paragraphs: [] } }));
  const readAt = mock(async (_request: { kind: string }, version: string): Promise<{ status: 'ok'; version: string; value: unknown } | { status: 'superseded' }> =>
    version === native ? { status: 'ok', version, value: { styles: [], fontFamilies: [] } } : { status: 'superseded' });
  base.controller.update({ read: base.read as never, readAt: readAt as never, focus() {}, zoom: 1 });
  base.controller.attach(base.binding);
  const edit = (next: string) => {
    native = next;
    const view = base.viewStore.getSnapshot();
    base.viewStore.acceptWorkerState(view.identity, { epoch: view.identity.epoch, version: view.version + 1, throughSeq: view.throughSeq + 1,
      presentedThroughSeq: view.presentedThroughSeq, selection: null, editState: view.editState });
  };
  return { ...base, readAt, edit, moveWorker: (next: string) => { native = next; } };
}

test('queries at one document version share a single version probe', async () => {
  const { controller, read, readAt, edit } = versionedFixture();
  await Promise.all(Array.from({ length: 3 }, () => controller.query({ kind: 'toolbarMetadata' })));
  for (let index = 0; index < 3; index++) await controller.query({ kind: 'toolbarMetadata' });
  expect(readAt).toHaveBeenCalledTimes(6);
  expect(read.mock.calls.length).toBeLessThanOrEqual(1);
  edit('native-1');
  for (let index = 0; index < 3; index++) expect((await controller.query({ kind: 'toolbarMetadata' })).version).toBe('native-1');
  expect(readAt).toHaveBeenCalledTimes(9);
  expect(read.mock.calls.length).toBeLessThanOrEqual(2);
});

test('a query whose document changes before the reply is refused, not applied to the newer document', async () => {
  const { controller, readAt, edit } = versionedFixture();
  await controller.query({ kind: 'toolbarMetadata' });
  let reply!: () => void;
  let asked!: () => void;
  const reached = new Promise<void>(resolve => { asked = resolve; });
  readAt.mockImplementationOnce((_request, version) => new Promise(resolve => {
    asked();
    reply = () => resolve({ status: 'ok', version, value: { styles: [], fontFamilies: [] } });
  }));
  const applied = mock((_query: unknown) => {});
  const pending = controller.query({ kind: 'toolbarMetadata' }).then(applied);
  await reached;
  edit('native-1');
  reply();
  await expect(pending).rejects.toThrow('superseded');
  expect(applied).not.toHaveBeenCalled();
  const fresh = await controller.query({ kind: 'toolbarMetadata' });
  expect(fresh.version).toBe('native-1');
  expect(readAt.mock.calls.at(-1)![1]).toBe('native-1');
});

test('a query reads again at the worker version when the worker moved ahead of the view', async () => {
  const { controller, readAt, moveWorker } = versionedFixture();
  expect((await controller.query({ kind: 'toolbarMetadata' })).version).toBe('native-0');
  moveWorker('native-1');
  const query = await controller.query({ kind: 'toolbarMetadata' });
  expect(query.version).toBe('native-1');
  expect(readAt.mock.calls.at(-1)![1]).toBe('native-1');
});

test('part queries pin the native version and refuse commands after replacement', async () => {
  const { controller, binding, read } = fixture();
  const readAt = mock(async () => ({ status: 'ok', version: 'native', value: { metadata: {}, geometry: [], frameEpoch: 1, layoutRevision: 1 } }));
  read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
  const submit = mock(() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'noop' }) } }));
  binding.commands = { submit } as never;
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1 });
  controller.attach(binding);
  const query = await controller.query({ kind: 'partSnapshot' });
  expect(readAt).toHaveBeenCalledWith({ kind: 'partSnapshot' }, 'native');
  expect(await controller.applyQuery(query, { kind: 'openPart', payload: { kind: 'footnote', noteId: 4, page: 1, section: 'final', expectVersion: query.version } }))
    .toMatchObject({ ok: true, status: 'noop' });
  expect((submit.mock.calls[0] as unknown[])[0]).toMatchObject({ kind: 'openPart', payload: { noteId: 4, expectVersion: 'native' } });
  controller.detach(binding);
  controller.attach({ ...binding } as PeerlessEditSessionBinding);
  expect(await controller.applyQuery(query, { kind: 'ensurePart', payload: { kind: 'header', page: 0, section: 'final', expectVersion: query.version } }))
    .toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
  expect(submit).toHaveBeenCalledTimes(1);
});

test('superseded part queries do not expose chrome metadata', async () => {
  const { controller, binding, read } = fixture();
  const readAt = mock(async () => ({ status: 'superseded' }));
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1 });
  controller.attach(binding);
  await expect(controller.query({ kind: 'partSnapshot' })).rejects.toThrow('superseded');
});

test('control projection reads survive geometry refreshes in the same command epoch', async () => {
  const { controller, binding, viewStore, read } = fixture();
  read.mockImplementation(async () => ({ status: 'ok', version: 'native', value: { version: 'native', paragraphs: [] } }));
  const readAt = mock(async () => {
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState({ ...view.identity }, { epoch: view.identity.epoch, version: view.version,
      throughSeq: view.throughSeq, presentedThroughSeq: view.presentedThroughSeq, selection: null, editState: { ...view.editState! } });
    return { status: 'ok', version: 'native', value: { version: 'native', frameEpoch: 2, layoutRevision: 1, controls: [] } };
  });
  controller.update({ read: read as never, readAt: readAt as never, focus() {}, zoom: 1 });
  controller.attach(binding);
  await expect(controller.query({ kind: 'contentControlHandles' })).resolves.toMatchObject({ version: 'native', value: { controls: [] } });
});

test('table gridlines toggle as view state and report it as active', async () => {
  const { controller, binding } = fixture();
  const onTableGridlines = mock((_visible: boolean) => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onTableGridlines } as never);
  controller.attach(binding);
  expect(controller.commands.store.getState('tableGridlines')).toMatchObject({ enabled: true, active: false });
  expect(await controller.commands.store.execute('tableGridlines', null)).toMatchObject({ ok: true });
  expect(onTableGridlines.mock.calls).toEqual([[true]]);
  expect(controller.commands.store.getState('tableGridlines').active).toBe(true);
  expect(await controller.commands.store.execute('tableGridlines', null)).toMatchObject({ ok: true });
  expect(onTableGridlines.mock.calls).toEqual([[true], [false]]);
});

for (const lifecycle of ['empty', 'dispose'] as const) {
  test(`${lifecycle} releases unacknowledged batch commit callbacks`, async () => {
    const { controller, binding } = fixture();
    const applied = mock(() => {});
    let retained: Map<unknown, unknown> | undefined;
    const original = Map.prototype.set;
    const set = spyOn(Map.prototype, 'set').mockImplementation(function (this: Map<unknown, unknown>, key: unknown, value: unknown) {
      if ((value as { applied?: unknown } | null)?.applied === applied) retained = this;
      return original.call(this, key, value);
    });
    let submitted!: () => void;
    const started = new Promise<void>(resolve => { submitted = resolve; });
    binding.commands = { submit: () => {
      submitted();
      return { status: 'submitted', ticket: { seq: 1, ack: new Promise(() => {}) } };
    } } as never;
    try {
      controller.attach(binding);
      void controller.applyEdits({ expectVersion: '0', steps: [] }, () => null, applied);
      await started;
      expect(retained?.size).toBe(1);
      controller[lifecycle]();
      expect(retained?.size).toBe(0);
      expect(applied).not.toHaveBeenCalled();
    } finally { set.mockRestore(); controller.dispose(); }
  });
}

test('font readiness revisions restart with the recovered worker incarnation', () => {
  const { controller, binding, viewStore } = fixture();
  const onFontsLoaded = mock(() => {});
  controller.update({ read: async () => ({} as never), focus() {}, zoom: 1, onFontsLoaded });
  controller.attach(binding);
  const state = viewStore.getSnapshot();
  controller.fontEnvironment({ ...state.identity, phase: 'ready', revision: 8, families: ['Old face'] });
  const identity = { ...state.identity, incarnation: 2 };
  viewStore.acceptWorkerState(identity, { ...state, epoch: 1, selection: null });
  controller.fontEnvironment({ ...identity, phase: 'ready', revision: 1, families: ['Recovered face'] });
  controller.fontEnvironment({ ...identity, phase: 'ready', revision: 1, families: ['Recovered face'] });
  expect(onFontsLoaded).toHaveBeenCalledTimes(2);
});
