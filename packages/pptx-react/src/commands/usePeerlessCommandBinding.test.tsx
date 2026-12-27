import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, spyOn, test } from 'bun:test';
import type { PresentationCommandIntent, PresentationCommandOutcome } from '@betteroffice/pptx/worker';
import { capturePeerlessPicturePaste } from '../worker/peerlessPicturePaste';
import { createPeerlessViewStore } from '../worker/peerlessViewStore';
import { peerlessImagePreparation } from '../worker/usePeerlessInsertion';
import type { PeerlessPresentation } from '../worker/usePeerlessPresentation';
import { pptxCommandController } from './createPptxCommandStore';
import { DEFAULT_FONT_FAMILIES } from './evaluate';
import { usePeerlessCommandBinding } from './usePeerlessCommandBinding';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, renderHook } = await import('@testing-library/react');
const restore: (() => void)[] = [];
afterEach(() => {
  cleanup();
  for (const reset of restore.splice(0)) reset();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const png = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7N8AAAAASUVORK5CYII=', 'base64'));

function item(values: Record<string, BlobPart | DOMException>) {
  return { types: Object.keys(values), getType: mock(async (type: string) => {
    const value = values[type];
    if (value instanceof DOMException) throw value;
    return new Blob([value], { type });
  }) };
}

function pasteCommands(items: unknown[] | null, readText = mock(async () => 'replacement')) {
  const read = mock(async () => items);
  const clipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: items ? { read, readText } : { readText } });
  restore.push(() => {
    if (clipboard) Object.defineProperty(navigator, 'clipboard', clipboard);
    else Reflect.deleteProperty(navigator, 'clipboard');
  });
  const selection = { slideId: 'slide', shapeId: 'shape', storyId: 'story', anchor: 0, focus: 3, affinity: 'downstream' };
  const frame = { slideId: 'slide', slideIndex: 0, slideRevision: 0, coversThroughSeq: 0,
    documentEpoch: 1, incarnation: 'worker', epoch: 1, version: 'v1', media: [],
    displayList: new TextEncoder().encode(JSON.stringify({ contractVersion: 1, width: 960, height: 540,
      background: { kind: 'solid', color: '#ffffff' }, primitives: [] })).buffer };
  const state = {
    selection, frame, throughSeq: 0, version: 'v1', session: 'session', incarnation: 'worker', epoch: 1,
    size: { width: 960, height: 540 }, slides: [{ id: 'slide' }, { id: 'other' }], dirtySlideIds: [],
    editState: { readOnly: false, canUndo: false, canRedo: false,
      toolbar: { target: selection, formatting: null, alignment: null, table: null } },
  };
  const idle = () => () => {};
  const pictureOutcome: Omit<PresentationCommandOutcome, 'seq'> = { status: 'applied', committed: true };
  let seq = 0;
  const dispatch = mock(async (intent: PresentationCommandIntent) => ({
    ...state, throughSeq: ++seq, frame: { ...frame, coversThroughSeq: seq },
    outcomes: [intent.kind === 'insertPicture' ? { seq, ...pictureOutcome }
      : { seq, status: 'applied', committed: intent.kind !== 'setSelection' }],
  }));
  const client = { state, dispatch, subscribe: idle, subscribeFrame: idle, subscribeMedia: idle, subscribeFailure: idle };
  const onError = mock((_error: Error) => {});
  const store = createPeerlessViewStore(client as never, { paintFrame() {}, paintEcho() {}, restoreLine() {} }, { onError });
  restore.push(() => store.dispose());
  const run = { current: true, inputEnabled: true, require() {}, client, store } as unknown as PeerlessPresentation;
  const focus = mock(() => {});
  const capturePicturePaste = mock(() => capturePeerlessPicturePaste(run, { blocked: () => false, onError }));
  const hook = renderHook(() => usePeerlessCommandBinding(run, {
    tool: 'select', setTool() {}, openPicture() {}, capturePicturePaste, save: async () => {}, focus,
    zoom: 1, setZoom() {}, review: { open: false, selectedId: null, diff: false, presenting: false },
    proposals: [], setReview() {}, exportPng: async () => {},
  }));
  return { commands: hook.result.current, read, readText, dispatch, focus, onError, frame, capturePicturePaste, pictureOutcome };
}

test('scoped plain-text paste starts the clipboard read synchronously', async () => {
  let reject!: (error: unknown) => void;
  const clipboardRead = new Promise<string>((_resolve, fail) => { reject = fail; });
  const readText = mock(() => clipboardRead);
  const { commands, read, capturePicturePaste } = pasteCommands([item({ 'image/png': png })], readText);
  let gesture = true;
  const scoped = pptxCommandController(commands)!.scoped({
    gesture: () => gesture, deny: () => null, subscribe: () => () => {},
  });
  expect(scoped.getState('pasteAsPlainText').enabled).toBe(true);
  const pending = scoped.execute('pasteAsPlainText', null);
  expect(readText).toHaveBeenCalledTimes(1);
  gesture = false;
  reject(new DOMException('Unavailable', 'NotAllowedError'));
  expect(await pending).toMatchObject({ ok: false, failure: { code: 'clipboard-unavailable' } });
  expect(await scoped.execute('pasteAsPlainText', null)).toMatchObject({
    ok: false, failure: { code: 'unsupported-policy' },
  });
  expect(readText).toHaveBeenCalledTimes(1);
  expect(read).not.toHaveBeenCalled();
  expect(capturePicturePaste).not.toHaveBeenCalled();
});

const jpeg = Uint8Array.of(0xff, 0xd8, 0xff, 0xc0, 0, 11, 8, 0, 1, 0, 1, 1, 1, 0x11, 0, 0xff, 0xd9);

function stubPrepare() {
  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockImplementation(async file => ({
    bytes: await file.arrayBuffer(), contentType: file.type, width: 10, height: 10,
  }));
  restore.push(() => prepare.mockRestore());
}

for (const [type, bytes, name, html] of [
  ['image/png', png, 'image.png', ''],
  ['image/jpeg', jpeg, 'image.jpg', '<img src="photo.jpg">'],
] as const) {
  test(`paste reads once and inserts ${type} ${html ? 'from Copy Image' : 'alone'}`, async () => {
    stubPrepare();
    const picture = item({ [type]: bytes });
    const later = item({ 'image/png': png, 'text/html': '<table></table>' });
    const { commands, read, readText, dispatch, focus, onError } = pasteCommands(
      html ? [picture, item({ 'text/html': html }), later] : [picture]);
    const result = commands.execute('paste', null);
    expect(read).toHaveBeenCalledTimes(1);
    expect(await result).toEqual({ ok: true, status: 'executed' });
    expect(read).toHaveBeenCalledTimes(1);
    expect(readText).not.toHaveBeenCalled();
    expect(picture.getType).toHaveBeenCalledTimes(1);
    expect(later.getType).not.toHaveBeenCalled();
    expect(dispatch.mock.calls[0]![0]).toMatchObject({ kind: 'insertPicture', payload: {
      slideId: 'slide', name, contentType: type, undoGroup: 'picture', rect: { x: 475, y: 265, width: 10, height: 10 },
    } });
    expect(dispatch.mock.calls[1]![0].kind).toBe('setSelection');
    expect(onError).not.toHaveBeenCalled();
    expect(focus).not.toHaveBeenCalled();
  });
}

test('paste reads a chosen picture while queued and reports a failed read once', async () => {
  stubPrepare();
  const picture = item({ 'image/png': new DOMException('', 'DataError') });
  const { commands, capturePicturePaste, focus, onError } = pasteCommands([picture]);
  let finish!: (file: File) => void;
  const pending = new Promise<File>(resolve => { finish = resolve; });
  const first = capturePicturePaste()!(() => pending);
  const second = commands.execute('paste', null);
  await new Promise(resolve => setTimeout(resolve, 0));
  expect(picture.getType).toHaveBeenCalledTimes(1);
  expect(onError).not.toHaveBeenCalled();
  finish(new File([png], 'image.png', { type: 'image/png' }));
  expect(await first).toBe('executed');
  expect(await second).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]![0].message).toBe('Unsupported picture type or size');
  expect(focus).not.toHaveBeenCalled();
});

test('paste prefers real text even when it matches the synthetic picture name', async () => {
  const picture = item({ 'image/png': png });
  const later = item({ 'text/plain': 'later' });
  const { commands, dispatch, read, readText, focus } = pasteCommands([picture, item({ 'text/plain': 'image.png' }), later]);
  expect(await commands.execute('paste', null)).toEqual({ ok: true, status: 'executed' });
  expect(focus).toHaveBeenCalledTimes(1);
  expect(dispatch).toHaveBeenCalledTimes(1);
  expect(dispatch.mock.calls[0]![0]).toMatchObject({ kind: 'replaceText', payload: { text: 'image.png' } });
  expect(picture.getType).not.toHaveBeenCalled();
  expect(later.getType).not.toHaveBeenCalled();
  expect(read).toHaveBeenCalledTimes(1);
  expect(readText).not.toHaveBeenCalled();
});

test('paste skips the image of an HTML table without plain text', async () => {
  const picture = item({ 'image/png': png });
  const html = item({ 'text/html': '<table><tr><td><img></td></tr></table>' });
  const { commands, dispatch, read, readText } = pasteCommands([picture, html]);
  expect(await commands.execute('paste', null)).toEqual({ ok: true, status: 'noop' });
  expect(html.getType).toHaveBeenCalledTimes(1);
  expect(picture.getType).not.toHaveBeenCalled();
  expect(dispatch).not.toHaveBeenCalled();
  expect(read).toHaveBeenCalledTimes(1);
  expect(readText).not.toHaveBeenCalled();
});

test('paste uses readable plain text when accompanying HTML is unreadable', async () => {
  const picture = item({ 'image/png': png });
  const { commands, dispatch, readText } = pasteCommands([picture, item({
    'text/plain': 'https://example.com/image.png', 'text/html': new DOMException('', 'DataError'),
  })]);
  expect(await commands.execute('paste', null)).toEqual({ ok: true, status: 'executed' });
  expect(dispatch.mock.calls[0]![0]).toMatchObject({ kind: 'replaceText', payload: { text: 'https://example.com/image.png' } });
  expect(picture.getType).not.toHaveBeenCalled();
  expect(readText).not.toHaveBeenCalled();
});

for (const type of ['text/plain', 'text/html']) {
  test(`paste fails without reading the picture when ${type} is unreadable`, async () => {
    const picture = item({ 'image/png': png });
    const { commands, dispatch, read, readText } = pasteCommands([item({ [type]: new DOMException('', 'NotAllowedError') }), picture]);
    expect(await commands.execute('paste', null)).toMatchObject({ ok: false, failure: { code: 'clipboard-unavailable' } });
    expect(dispatch).not.toHaveBeenCalled();
    expect(picture.getType).not.toHaveBeenCalled();
    expect(read).toHaveBeenCalledTimes(1);
    expect(readText).not.toHaveBeenCalled();
  });
}

for (const mode of ['read', 'missing', 'DataError', 'pasteAsPlainText']) {
  test(`text paste uses the same replacement and undo group with ${mode}`, async () => {
    const html = item({ 'text/html': '<img>' });
    const { commands, read, readText, dispatch } = pasteCommands(mode === 'missing' ? null :
      mode === 'pasteAsPlainText' ? [item({ 'image/png': png })] : [html, item({ 'text/plain': 'replacement' })]);
    if (mode === 'DataError') read.mockRejectedValueOnce(new DOMException('', mode));
    const pending = commands.execute(mode === 'pasteAsPlainText' ? mode : 'paste', null);
    const usesRead = mode === 'read' || mode === 'DataError';
    expect(usesRead ? read : readText).toHaveBeenCalledTimes(1);
    expect(await pending).toEqual({ ok: true, status: 'executed' });
    expect(read).toHaveBeenCalledTimes(usesRead ? 1 : 0);
    expect(readText).toHaveBeenCalledTimes(mode === 'read' ? 0 : 1);
    expect(html.getType).not.toHaveBeenCalled();
    expect(dispatch).toHaveBeenCalledTimes(1);
    expect(dispatch.mock.calls[0]![0]).toMatchObject({ kind: 'replaceText', payload: {
      at: { source: 'confirmed', selection: { anchor: 0, focus: 3 } }, text: 'replacement', undoGroup: expect.stringMatching(/^paste-\d+$/),
    } });
  });
}

test('a denied paste never retries with readText', async () => {
  const { commands, read, readText, dispatch } = pasteCommands([]);
  read.mockRejectedValueOnce(new DOMException('', 'NotAllowedError'));
  expect(await commands.execute('paste', null)).toMatchObject({ ok: false, failure: { code: 'clipboard-unavailable' } });
  expect(read).toHaveBeenCalledTimes(1);
  expect(readText).not.toHaveBeenCalled();
  expect(dispatch).not.toHaveBeenCalled();
});

test('a slide change during the clipboard read refuses the picture once', async () => {
  const { commands, read, readText, frame, dispatch, focus, onError } = pasteCommands([]);
  let resolve!: (items: unknown[]) => void;
  read.mockImplementationOnce(() => new Promise<unknown[]>(done => { resolve = done; }));
  const pending = commands.execute('paste', null);
  expect(read).toHaveBeenCalledTimes(1);
  frame.slideId = 'other';
  resolve([item({ 'image/png': png })]);
  expect(await pending).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]![0].message).toBe('Picture target changed');
  expect(dispatch).not.toHaveBeenCalled();
  expect(focus).not.toHaveBeenCalled();
  expect(readText).not.toHaveBeenCalled();
});

test('a broken picture reports once and fails paste', async () => {
  const { commands, read, readText, dispatch, focus, onError } = pasteCommands([item({ 'image/png': 'bad' })]);
  expect(await commands.execute('paste', null)).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]![0].message).toBe('Unsupported picture type or size');
  expect(dispatch).not.toHaveBeenCalled();
  expect(focus).not.toHaveBeenCalled();
  expect(read).toHaveBeenCalledTimes(1);
  expect(readText).not.toHaveBeenCalled();
});

for (const [reason, code] of [['bad-target', 'target-changed'], ['invalid-payload', 'command-failed']] as const) {
  test(`paste returns ${code} for ${reason} without repeating the worker report`, async () => {
    stubPrepare();
    const { commands, pictureOutcome, onError, focus } = pasteCommands([item({ 'image/png': png })]);
    Object.assign(pictureOutcome, { status: 'refused', committed: false, reason });
    expect(await commands.execute('paste', null)).toMatchObject({ ok: false, failure: { code } });
    expect(onError).toHaveBeenCalledTimes(1);
    expect(focus).not.toHaveBeenCalled();
  });
}

test('a bad-target refusal reports that the target changed', async () => {
  const view = {
    selection: null, composition: null, pending: [], waitingInputCount: 0,
    confirmed: { frame: { slideId: 'slide' } },
    editState: { readOnly: false, canUndo: false, canRedo: false,
      toolbar: { target: null, formatting: null, alignment: null, table: null } },
  };
  const dispatch = mock(async () => ({
    outcomes: [{ seq: 1, status: 'refused', reason: 'bad-target', committed: false }],
    editState: view.editState,
  }));
  const run = {
    current: true, require() {},
    client: { state: { version: 'v1', slides: [{ id: 'slide', layoutPartPath: null }, { id: 'other', layoutPartPath: null }] } },
    store: {
      getSnapshot: () => view,
      dispatch,
      subscribeEditState: () => () => {},
      subscribePresentation: () => () => {},
    },
  } as unknown as PeerlessPresentation;
  const hook = renderHook(() => usePeerlessCommandBinding(run, {
    tool: 'select', setTool() {}, openPicture() {}, capturePicturePaste: () => null, save: async () => {}, focus() {},
    zoom: 1, setZoom() {}, review: { open: false, selectedId: null, diff: false, presenting: false },
    proposals: [], setReview() {}, exportPng: async () => {},
  }));
  expect(await hook.result.current.execute('deleteSlide', null)).toMatchObject({
    ok: false, failure: { code: 'target-changed' },
  });
  expect(dispatch).toHaveBeenCalledTimes(1);
});

test('the font menu lists the fontFamilies prop, or the default families without it', () => {
  const view = {
    selection: null, composition: null, pending: [], waitingInputCount: 0,
    confirmed: { frame: { slideId: 'slide' } },
    editState: { readOnly: false, canUndo: false, canRedo: false,
      toolbar: { target: null, formatting: null, alignment: null, table: null } },
  };
  const run = {
    current: true, require() {},
    client: { state: { version: 'v1', slides: [{ id: 'slide', layoutPartPath: null }] } },
    store: { getSnapshot: () => view, subscribeEditState: () => () => {}, subscribePresentation: () => () => {} },
  } as unknown as PeerlessPresentation;
  const hook = renderHook(({ fontFamilies }: { fontFamilies?: readonly string[] }) => usePeerlessCommandBinding(run, {
    tool: 'select', setTool() {}, openPicture() {}, capturePicturePaste: () => null, save: async () => {}, focus() {},
    zoom: 1, setZoom() {}, review: { open: false, selectedId: null, diff: false, presenting: false },
    proposals: [], setReview() {}, exportPng: async () => {}, fontFamilies,
  }), { initialProps: {} });
  const families = () => hook.result.current.getState('fontFamily').options?.map((option) => option.args.family);
  expect(families()).toEqual([...DEFAULT_FONT_FAMILIES]);
  hook.rerender({ fontFamilies: ['Brand Sans', 'Brand Serif'] });
  expect(families()).toEqual(['Brand Sans', 'Brand Serif']);
});
