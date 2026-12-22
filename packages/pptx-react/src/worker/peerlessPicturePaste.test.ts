import { expect, mock, spyOn, test } from 'bun:test';
import type { PresentationCommandSelected } from '@betteroffice/pptx/worker';
import { pastePeerlessPictures } from './peerlessPicturePaste';
import { peerlessImagePreparation } from './usePeerlessInsertion';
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
      { reviewing: entry.reviewing ?? false, onError });
    expect(handled).toBe(false);
    expect(event.preventDefault).not.toHaveBeenCalled();
    expect(onError).not.toHaveBeenCalled();
  }
});

test('refused picture reports one error and dispatches nothing', async () => {
  const bad = { name: 'bad.png', type: 'image/png', size: 3,
    arrayBuffer: () => Promise.resolve(new Uint8Array([1, 2, 3]).buffer) } as unknown as File;
  const run = fakeRun();
  const onError = mock((_error: Error) => {});
  const event = pasteEvent([bad]);
  expect(pastePeerlessPictures(run, event, { reviewing: false, onError })).toBe(true);
  expect(event.preventDefault).toHaveBeenCalledTimes(1);
  await flush();
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]![0]).toBeInstanceOf(Error);
  expect(onError.mock.calls[0]![0].message).toBe('Unsupported picture type or size');
  expect((run.store.dispatch as ReturnType<typeof mock>).mock.calls).toHaveLength(0);
});

test('run ending while a picture is read stays silent', async () => {
  let resolve!: (value: ArrayBuffer) => void;
  const pending = { name: 'picture.png', type: 'image/png', size: PNG.byteLength,
    arrayBuffer: () => new Promise<ArrayBuffer>((done) => { resolve = done; }) } as unknown as File;
  const run = fakeRun();
  const onError = mock((_error: Error) => {});
  expect(pastePeerlessPictures(run, pasteEvent([pending]), { reviewing: false, onError })).toBe(true);
  await flush();
  run.current = false;
  resolve(PNG.buffer.slice(PNG.byteOffset, PNG.byteOffset + PNG.byteLength));
  await flush();
  expect(onError).not.toHaveBeenCalled();
});

const textSelection = (focus: number): PresentationCommandSelected =>
  ({ slideId: 'slide', shapeId: 'box', storyId: 'story', anchor: 0, focus, affinity: 'downstream' });

function mutableRun() {
  let selection: PresentationCommandSelected | null = textSelection(0);
  const dispatch = mock(() => Promise.resolve({}));
  const state = { version: 'v0', slides: [{ id: 'slide' }], size: { width: 9144000, height: 5143500 } };
  const run = {
    inputEnabled: true, current: true,
    client: { state },
    store: {
      getSnapshot: () => ({
        confirmed: { frame: { slideId: 'slide' }, displayList: { width: 960, height: 540 } },
        selection, composition: null, editState: { readOnly: false },
      }),
      fence: () => Promise.resolve(), dispatch,
    },
    require() {},
  };
  return { run: run as unknown as PeerlessPresentation & { current: boolean }, dispatch, state,
    setSelection: (value: PresentationCommandSelected | null) => { selection = value; } };
}

function deferredPictureFile() {
  let resolve!: (value: ArrayBuffer) => void;
  const file = { name: 'picture.png', type: 'image/png', size: PNG.byteLength,
    arrayBuffer: () => new Promise<ArrayBuffer>((done) => { resolve = done; }) } as unknown as File;
  return { file, resolve: () => resolve(PNG.buffer.slice(PNG.byteOffset, PNG.byteOffset + PNG.byteLength)) };
}

function stubPrepare() {
  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockResolvedValue({
    bytes: PNG.buffer.slice(PNG.byteOffset, PNG.byteOffset + PNG.byteLength),
    contentType: 'image/png', width: 10, height: 10 });
  return () => prepare.mockRestore();
}

test('version changing while a picture is read still dispatches it', async () => {
  const restore = stubPrepare();
  try {
    const { run, dispatch, state } = mutableRun();
    const deferred = deferredPictureFile();
    const onError = mock((_error: Error) => {});
    expect(pastePeerlessPictures(run, pasteEvent([deferred.file]), { reviewing: false, onError })).toBe(true);
    await flush();
    state.version = 'v1';
    deferred.resolve();
    await flush();
    expect(dispatch).toHaveBeenCalledTimes(1);
    expect(onError).not.toHaveBeenCalled();
  } finally { restore(); }
});

test('selection changing while a picture is read refuses it once', async () => {
  const restore = stubPrepare();
  try {
    const { run, dispatch, setSelection } = mutableRun();
    const deferred = deferredPictureFile();
    const onError = mock((_error: Error) => {});
    expect(pastePeerlessPictures(run, pasteEvent([deferred.file]), { reviewing: false, onError })).toBe(true);
    await flush();
    setSelection(textSelection(2));
    deferred.resolve();
    await flush();
    expect(dispatch).not.toHaveBeenCalled();
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]![0].message).toBe('Picture target changed');
  } finally { restore(); }
});
