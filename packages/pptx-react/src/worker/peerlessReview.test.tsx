import { expect, mock, test } from 'bun:test';
import { deferred, mockClipboard, open, replyControl, singleSlideDeck, story, type, whenClient } from './peerlessTestHarness';
import { openPresentation, type AsyncCollaborationReplica } from '@betteroffice/pptx';
import { PptxWorkerUnsupportedError } from '@betteroffice/pptx/worker';

const { act, fireEvent } = await import('@testing-library/react');
const reviewDeck = await singleSlideDeck();

function composition(input: HTMLElement, kind: string, text = ''): void {
  const event = new Event(kind, { bubbles: true });
  Object.defineProperty(event, 'data', { value: text });
  input.dispatchEvent(event);
}

async function collaborators() {
  const connected = deferred<AsyncCollaborationReplica>();
  const local = await open({ file: reviewDeck, showToolbar: false, defaultFonts: false,
    collaboration: { clientId: 2001, onReplica: (value) => { if (value) connected.resolve(value); } } });
  const replica = await connected.wait('local collaboration replica');
  const localStory = await story(local.api);
  await local.api.selectText({ slide: 1, shapeId: localStory.shapeId, storyId: localStory.storyId, start: 2, end: 2 });
  const vector = await replica.encodeStateVector();
  const remote = openPresentation(local.bytes, { clientId: 2002 });
  try {
    remote.setCollaborative();
    remote.insertText(localStory.storyId, 2, 'R');
    return { local, replica, update: remote.encodeStateAsUpdate(vector) };
  } finally { remote.dispose(); }
}

test('remote merge preserves IME text and permits the next composition', async () => {
  const { local, replica, update } = await collaborators();
  const input = local.view.getByRole('textbox', { name: 'Slide text' });
  await act(async () => {
    composition(input, 'compositionstart');
    composition(input, 'compositionupdate', '漢');
    await local.api.flushPendingInput();
    await replica.applyUpdate(update);
    composition(input, 'compositionend', '漢');
    await local.api.flushPendingInput();
  });
  const merged = (await story(local.api)).text;
  expect(merged).toContain('R');
  expect(merged).toContain('漢');
  await act(async () => {
    composition(input, 'compositionstart');
    composition(input, 'compositionupdate', '字');
    composition(input, 'compositionend', '字');
    await local.api.flushPendingInput();
  });
  // The stage is already in the story when the remote edit lands at the same place, so the merge orders
  // it exactly as it orders typed text.
  const composed = (await story(local.api)).text;
  expect(composed).toContain('漢');
  expect(composed).toContain('字');
  expect(composed).toContain('R');
  const typed = await collaborators();
  const typedInput = typed.local.view.getByRole('textbox', { name: 'Slide text' });
  await act(async () => {
    type(typedInput, '漢');
    await typed.local.api.flushPendingInput();
    await typed.replica.applyUpdate(typed.update);
    await typed.local.api.flushPendingInput();
    type(typedInput, '字');
    await typed.local.api.flushPendingInput();
  });
  expect(composed).toBe((await story(typed.local.api)).text);
});

test('local typing chains after an unacknowledged remote merge', async () => {
  const { local, replica, update } = await collaborators();
  replyControl.hold();
  const merging = replica.applyUpdate(update);
  try {
    await replyControl.pending();
    expect(replyControl.count()).toBe(1);
    act(() => { type(local.view.getByRole('textbox', { name: 'Slide text' }), 'NEXT'); });
  } finally { replyControl.release(); }
  await act(async () => { await merging; await local.api.flushPendingInput(); });
  const text = (await story(local.api)).text;
  expect(text).toContain('R');
  expect(text).toContain('NEXT');
});

test('copy writes selected text and cut deletes it through a worker command', async () => {
  const { api, view, client } = await open();
  const selected = await story(api);
  await api.selectText({ slide: 1, shapeId: selected.shapeId, storyId: selected.storyId, start: 0, end: 5 });
  const copied = deferred();
  const writeText = mock(async (_text: string) => { copied.resolve(); });
  mockClipboard(writeText);
  const input = view.getByRole('textbox', { name: 'Slide text' });
  act(() => { fireEvent.keyDown(input, { key: 'c', ctrlKey: true }); });
  await copied.wait('copy to write to the clipboard');
  expect(writeText).toHaveBeenCalledWith('alpha');
  expect((await story(api)).text).toBe(selected.text);
  const throughSeq = client.state.throughSeq;
  act(() => { fireEvent.keyDown(input, { key: 'x', metaKey: true }); });
  await whenClient(client, `cut throughSeq > ${throughSeq}`, () => client.state.throughSeq > throughSeq);
  expect(writeText).toHaveBeenCalledTimes(2);
  expect((await story(api)).text).toBe(selected.text.slice(5));
  await act(async () => { await api.commands.execute('undo', null); });
  expect((await story(api)).text).toBe(selected.text);
});

test('legacy sync members throw typed refusals naming their async replacements', async () => {
  const { api } = await open();
  const legacy = api as unknown as { handle: unknown };
  for (const [operation, alternative, invoke] of [
    ['handle', 'handleAsync()', () => legacy.handle],
  ] as const) {
    expect(invoke).toThrow(PptxWorkerUnsupportedError);
    try { invoke(); } catch (error) {
      expect(error).toMatchObject({ code: 'sync-api-unavailable', operation });
      expect((error as Error).message).toContain(alternative);
    }
  }
});

test('cut waits for an unresolved selection before reading and deleting text', async () => {
  const { api, view, client } = await open();
  const selected = await story(api);
  const writeText = mock(async (_text: string) => {});
  mockClipboard(writeText);
  replyControl.hold();
  try {
    const selecting = api.selectText({ slide: 1, shapeId: selected.shapeId, storyId: selected.storyId, start: 0, end: 5 });
    await replyControl.pending();
    expect(replyControl.count()).toBe(1);
    act(() => { fireEvent.keyDown(view.getByRole('textbox', { name: 'Slide text' }), { key: 'x', ctrlKey: true }); });
    expect(writeText).not.toHaveBeenCalled();
    const throughSeq = client.state.throughSeq;
    replyControl.release();
    await act(async () => { await selecting; });
    await whenClient(client, `cut throughSeq > ${throughSeq + 1}`, () => client.state.throughSeq > throughSeq + 1);
    expect(writeText).toHaveBeenCalledWith('alpha');
    expect((await story(api)).text).toBe(selected.text.slice(5));
  } finally { replyControl.release(); }
});
