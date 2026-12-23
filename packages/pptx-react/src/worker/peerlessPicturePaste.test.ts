import { expect, mock, test } from 'bun:test';
import { capturePeerlessPicturePaste, pastePeerlessPictures } from './peerlessPicturePaste';
import { createPeerlessViewStore } from './peerlessViewStore';
import type { PeerlessPresentation } from './usePeerlessPresentation';

const PNG = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7N8AAAAASUVORK5CYII=', 'base64'));

function fakeRun(overrides: { inputEnabled?: boolean; readOnly?: boolean; composition?: boolean; slide?: boolean } = {}) {
  const snapshot = {
    confirmed: overrides.slide === false ? null : { frame: { slideId: 'slide' }, displayList: { width: 960, height: 540 } },
    selection: null, composition: overrides.composition ? { id: 'c', selection: null, text: '' } : null,
    editState: { readOnly: overrides.readOnly ?? false },
  };
  const run = {
    inputEnabled: overrides.inputEnabled ?? true, current: true,
    client: { state: { version: 'v0', slides: [{ id: 'slide' }], size: { width: 9144000, height: 5143500 } } },
    store: { getSnapshot: () => snapshot, fence: () => Promise.resolve(),
      dispatch: mock(() => Promise.reject(new Error('unexpected dispatch'))) },
    require() {},
  };
  return run as unknown as PeerlessPresentation & { current: boolean };
}

function pasteEvent(files: unknown[], text = '') {
  const event = {
    clipboardData: { files, getData: (type: string) => (type === 'text/plain' ? text : '') },
    preventDefault: mock(() => {}),
  };
  return event as unknown as ClipboardEvent & { preventDefault: ReturnType<typeof mock> };
}

function realRun() {
  const frame = { slideId: 'slide', slideIndex: 0, slideRevision: 0, coversThroughSeq: 0,
    documentEpoch: 1, incarnation: 'worker', epoch: 1, version: 'v0',
    displayList: new TextEncoder().encode(JSON.stringify({ contractVersion: 1, width: 960, height: 540,
      background: { kind: 'solid', color: '#ffffff' }, primitives: [] })).buffer, media: [] };
  const dispatch = mock(() => Promise.reject(new Error('unexpected dispatch')));
  const idle = () => () => {};
  const client = { state: { session: 'session', incarnation: 'worker', epoch: 1, throughSeq: 0, version: 'v0',
      selection: null, editState: { readOnly: false, canUndo: false, canRedo: false,
        toolbar: { target: null, storedMarks: {}, formatting: null, alignment: null, hyperlink: null, table: null, canEditText: true } },
      outcomes: [], dirtySlideIds: [], frame, activeSlideId: 'slide',
      size: { width: 9144000, height: 5143500 },
      slides: [{ id: 'slide', index: 0, name: null, layoutPartPath: null }] },
    dispatch, subscribe: idle, subscribeFrame: idle, subscribeMedia: idle, subscribeFailure: idle };
  const store = createPeerlessViewStore(client as never,
    { paintFrame() {}, paintEcho() {}, restoreLine() {} });
  const run = { inputEnabled: true, current: true,
    client: { state: { version: 'v0', slides: [{ id: 'slide' }], size: { width: 9144000, height: 5143500 } } },
    store, require() {} };
  return { run: run as unknown as PeerlessPresentation & { current: boolean }, dispatch, frame };
}

const pictureFile = (name = 'picture.png') => ({ name, type: 'image/png', size: PNG.byteLength,
  arrayBuffer: () => Promise.resolve(PNG.buffer.slice(PNG.byteOffset, PNG.byteOffset + PNG.byteLength)) }) as unknown as File;

async function flush() { await new Promise((resolve) => setTimeout(resolve, 0)); await new Promise((resolve) => setTimeout(resolve, 0)); }

test('picture paste stays out of the way when it may not insert', () => {
  const cases: { files: unknown[]; text?: string; reviewing?: boolean;
    run?: Parameters<typeof fakeRun>[0] }[] = [
    { files: [], text: 'hello' },
    { files: [pictureFile()], text: 'hello' },
    { files: [pictureFile()], reviewing: true },
    { files: [pictureFile()], run: { composition: true } },
    { files: [pictureFile()], run: { readOnly: true } },
    { files: [pictureFile()], run: { inputEnabled: false } },
    { files: [pictureFile()], run: { slide: false } },
  ];
  for (const entry of cases) {
    const event = pasteEvent(entry.files, entry.text ?? '');
    const onError = mock((_error: Error) => {});
    const handled = pastePeerlessPictures(fakeRun(entry.run), event,
      { blocked: () => entry.reviewing ?? false, onError });
    expect(handled).toBe(false);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(onError).not.toHaveBeenCalled();
  }
});

test('refused picture reports one error and dispatches nothing', async () => {
  const bad = { name: 'bad.png', type: 'image/png', size: 3,
    arrayBuffer: () => Promise.resolve(new Uint8Array([1, 2, 3]).buffer) } as unknown as File;
  const { run, dispatch } = realRun();
  const onError = mock((_error: Error) => {});
  const event = pasteEvent([bad]);
  expect(pastePeerlessPictures(run, event, { blocked: () => false, onError })).toBe(true);
  expect(event.preventDefault).toHaveBeenCalledTimes(1);
  await flush();
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]![0]).toBeInstanceOf(Error);
  expect(onError.mock.calls[0]![0].message).toBe('Unsupported picture type or size');
  expect(dispatch).not.toHaveBeenCalled();
});

test('a command waits for event paste and checks the live block before reading its picture', async () => {
  const { run, dispatch } = realRun();
  let blocked = false;
  const onError = mock((_error: Error) => {});
  const options = { blocked: () => blocked, onError };
  let finish!: (bytes: ArrayBuffer) => void;
  const bytes = new Promise<ArrayBuffer>(resolve => { finish = resolve; });
  const pending = { ...pictureFile(), arrayBuffer: () => bytes };
  expect(pastePeerlessPictures(run, pasteEvent([pending]), options)).toBe(true);
  const read = mock(async () => pictureFile());
  const result = capturePeerlessPicturePaste(run, options)!(read);
  await flush();
  expect(read).not.toHaveBeenCalled();
  blocked = true;
  finish(new ArrayBuffer(0));
  expect(await result).toBe('target-changed');
  expect(read).not.toHaveBeenCalled();
  expect(dispatch).not.toHaveBeenCalled();
  expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['Unsupported picture type or size', 'Picture target changed']);
});

test('a slide change during a large event paste preserves the next file refusal', async () => {
  const { run, dispatch, frame } = realRun();
  const onError = mock((_error: Error) => {});
  const options = { blocked: () => false, onError };
  const large = new Uint8Array(8 * 1024 * 1024);
  large.set(PNG);
  let finish!: (bytes: ArrayBuffer) => void;
  const pending = { ...pictureFile(), size: large.byteLength,
    arrayBuffer: () => new Promise<ArrayBuffer>(resolve => { finish = resolve; }) };
  const bad = new File(['bad'], 'bad.png', { type: 'image/png' });
  expect(pastePeerlessPictures(run, pasteEvent([pending]), options)).toBe(true);
  expect(pastePeerlessPictures(run, pasteEvent([bad]), options)).toBe(true);
  await flush();
  frame.slideId = 'other';
  finish(large.buffer);
  await flush();
  expect(onError.mock.calls.map(([error]) => error.message)).toEqual(['Picture target changed', 'Unsupported picture type or size']);
  expect(dispatch).not.toHaveBeenCalled();
});

test('run ending while a picture is read stays silent', async () => {
  let resolve!: (value: ArrayBuffer) => void;
  const pending = { name: 'picture.png', type: 'image/png', size: PNG.byteLength,
    arrayBuffer: () => new Promise<ArrayBuffer>((done) => { resolve = done; }) } as unknown as File;
  const { run } = realRun();
  const onError = mock((_error: Error) => {});
  expect(pastePeerlessPictures(run, pasteEvent([pending]), { blocked: () => false, onError })).toBe(true);
  await flush();
  run.current = false;
  resolve(PNG.buffer.slice(PNG.byteOffset, PNG.byteOffset + PNG.byteLength));
  await flush();
  expect(onError).not.toHaveBeenCalled();
});
