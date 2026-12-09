import { open, story, type } from './peerlessTestHarness';
import { expect, spyOn, test } from 'bun:test';
import type { PptxAsyncEditorAccess } from './createPeerlessEditorApi';
import { peerlessInputReference, type PeerlessViewStore } from './peerlessViewStore';
import { peerlessViewStoreFactory } from './usePeerlessPresentation';
const { act, fireEvent } = await import('@testing-library/react');

const before = 'alpha beta\nx\nalpha beta';

async function openAtCaret(options?: Parameters<typeof open>[0], end = 0) {
  const { create } = peerlessViewStoreFactory;
  let store!: PeerlessViewStore;
  const factory = spyOn(peerlessViewStoreFactory, 'create').mockImplementation((...args) => (store = create(...args)));
  const value = await open(options).finally(() => factory.mockRestore());
  const target = await story(value.api);
  const { slideId } = value.client.state.frame!;
  const handle = await value.api.handleAsync();
  await act(async () => {
    await value.api.selectText({ slide: 1, shapeId: target.shapeId, storyId: target.storyId, start: 0, end });
    value.view.getByLabelText('Slide text').focus();
  });
  const input = value.view.getByLabelText('Slide text');
  return { ...value, store, handle, input, slideId, shapeId: target.shapeId };
}

function refusedFill({ handle, slideId, shapeId }: Awaited<ReturnType<typeof openAtCaret>>) {
  return handle.setShapeFill(slideId, shapeId, 12 as never).then(
    () => 'applied', (error: { code: string }) => error.code);
}

async function typeAround(run: (handle: PptxAsyncEditorAccess, slideId: string, shapeId: string) => Promise<unknown>,
  first = 'a', second = 'be') {
  const value = await openAtCaret();
  const { handle, input, slideId, shapeId } = value;
  let outcome = 'applied';
  await act(async () => {
    for (const letter of first) type(input, letter);
    const mutation = run(handle, slideId, shapeId).catch((error: unknown) => {
      outcome = (error as { code?: string }).code ?? String(error);
    });
    for (const letter of second) type(input, letter);
    await mutation;
    await value.api.flushPendingInput();
  });
  return { outcome, text: (await story(value.api)).text };
}

test('typing survives a mutation refused for an invalid argument', async () => {
  expect(await typeAround((handle, slide, shape) => handle.setShapeFill(slide, shape, 12 as never)))
    .toEqual({ outcome: 'invalid-arguments', text: `abe${before}` });
});

test('typing survives a mutation of a shape that is gone', async () => {
  const result = await typeAround((handle, slide) => handle.removeShape(slide, 'missing'));
  expect(result.outcome).not.toBe('applied');
  expect(result.text).toBe(`abe${before}`);
});

test('typing over a selected word survives a refused host call', async () => {
  const value = await openAtCaret({}, 5);
  let outcome = '';
  await act(async () => {
    const refused = refusedFill(value);
    type(value.input, 'b');
    type(value.input, 'e');
    outcome = await refused;
    await value.api.flushPendingInput();
  });
  expect(outcome).toBe('invalid-arguments');
  expect((await story(value.api)).text).toBe(before.replace('alpha', 'be'));
});

test('a valid mutation between keystrokes applies and keeps the typing', async () => {
  expect(await typeAround((handle, slide, shape) => handle.setShapeFill(slide, shape, 'FF0000')))
    .toEqual({ outcome: 'applied', text: `abe${before}` });
});

test('typing survives an invalid applyEdits request', async () => {
  const { api, input } = await openAtCaret();
  await act(async () => {
    const edit = api.applyEdits({ steps: [] } as never);
    type(input, 'a');
    expect(await edit).toMatchObject({ ok: false, failure: { message: 'invalid-payload' } });
    await api.flushPendingInput();
  });
  expect((await story(api)).text).toBe(`a${before}`);
});

for (const [key, inputType, expected] of [
  ['Enter', 'insertParagraph', `a\n${before}`],
  ['Backspace', 'deleteContentBackward', before],
] as const) {
  test(`${key} survives a refused host call`, async () => {
    const value = await openAtCaret();
    await act(async () => {
      type(value.input, 'a');
      const mutation = refusedFill(value);
      fireEvent(value.input, new InputEvent('beforeinput', { inputType, bubbles: true, cancelable: true }));
      expect(await mutation).toBe('invalid-arguments');
      await value.api.flushPendingInput();
    });
    expect((await story(value.api)).text).toBe(expected);
  });
}

for (const timing of ['before', 'behind'] as const) {
  test(`composition started ${timing} a refused host call commits exactly once`, async () => {
    const value = await openAtCaret();
    const { api, input } = value;
    const start = () => {
      fireEvent.compositionStart(input);
      fireEvent(input, Object.assign(new Event('compositionupdate', { bubbles: true }), { data: '漢' }));
    };
    await act(async () => {
      if (timing === 'before') {
        start();
        await api.flushPendingInput();
      }
      const mutation = refusedFill(value);
      if (timing === 'behind') start();
      expect(await mutation).toBe(timing === 'before' ? 'target-changed' : 'invalid-arguments');
      expect(value.store.getSnapshot().composition?.text).toBe('漢');
      fireEvent(input, Object.assign(new Event('compositionend', { bubbles: true }), { data: '漢' }));
      type(input, '漢');
      await api.flushPendingInput();
    });
    expect((await story(api)).text).toBe(`漢${before}`);
  });
}

test('a composition commit already queued at refusal writes text once and ends the composition', async () => {
  const value = await openAtCaret();
  const { api, input, store } = value;
  await act(async () => {
    fireEvent.compositionStart(input);
    await api.flushPendingInput();
    const mutation = refusedFill(value);
    fireEvent(input, Object.assign(new Event('compositionend', { bubbles: true }), { data: '漢' }));
    type(input, '漢');
    expect(await mutation).toBe('target-changed');
    await api.flushPendingInput();
    expect(store.getSnapshot().inputFailure).toBeUndefined();
  });
  expect((await story(api)).text).toBe(`漢${before}`);
});

test('keys between and after two refused host calls stay in order', async () => {
  const value = await openAtCaret();
  await act(async () => {
    type(value.input, 'a');
    const first = refusedFill(value);
    type(value.input, 'b');
    const second = refusedFill(value);
    type(value.input, 'c');
    expect(await Promise.all([first, second])).toEqual(['invalid-arguments', 'invalid-arguments']);
    await value.api.flushPendingInput();
  });
  expect((await story(value.api)).text).toBe(`abc${before}`);
});

test('typing after a refusal and before its frame uses the confirmed caret', async () => {
  const value = await openAtCaret();
  let typed = false;
  const unsubscribe = value.store.subscribePresentation(() => {
    const { appliedThroughSeq, presentedThroughSeq } = value.store.getSnapshot();
    if (typed || appliedThroughSeq <= presentedThroughSeq) return;
    typed = true;
    type(value.input, 'a');
  });
  try {
    await act(async () => {
      expect(await refusedFill(value)).toBe('invalid-arguments');
      await value.api.flushPendingInput();
    });
    expect(typed).toBe(true);
    expect((await story(value.api)).text).toBe(`a${before}`);
  } finally { unsubscribe(); }
});

test('a read-only host still cancels queued edits and blocks typing', async () => {
  const value = await openAtCaret({ readOnly: true });
  await act(async () => {
    type(value.input, 'a');
    expect(await refusedFill(value)).toBe('read-only');
    const host = value.store.dispatch({ kind: 'invoke', payload: { method: 'setShapeFill',
      args: [value.slideId, value.shapeId, 'FF0000'], inputTime: 1, undoGroup: 'host' } }, { reportRefusal: false });
    const queued = value.store.dispatch({ kind: 'insertText', payload: { text: 'b',
      at: peerlessInputReference(value.store)!, inputTime: 2, undoGroup: 'typing' } }, { reportRefusal: false });
    expect((await host).outcomes).toMatchObject([{ status: 'refused', reason: 'read-only' }]);
    expect((await queued).outcomes).toMatchObject([{ status: 'cancelled', reason: 'dependency-refused' }]);
    await value.api.flushPendingInput();
  });
  expect((await story(value.api)).text).toBe(before);
});

test('undo removes the contiguous typing on both sides of a refused host call', async () => {
  const value = await openAtCaret();
  await act(async () => {
    type(value.input, 'a');
    const mutation = refusedFill(value);
    type(value.input, 'b');
    expect(await mutation).toBe('invalid-arguments');
    await value.api.flushPendingInput();
  });
  expect((await story(value.api)).text).toBe(`ab${before}`);
  await act(async () => {
    expect(await value.api.commands.execute('undo', null)).toMatchObject({ ok: true });
    await value.api.flushPendingInput();
  });
  expect((await story(value.api)).text).toBe(before);
});

test.each([false, true])('the mounted editor creates its queue without typing echo, collaboration %p', async (collaboration) => {
  const { create } = peerlessViewStoreFactory;
  const seen: unknown[] = [];
  peerlessViewStoreFactory.create = (client, painters, options, allows) => {
    seen.push(options?.echoEnabled);
    return create(client, painters, options, allows);
  };
  try { await open(collaboration ? { collaboration: { clientId: 9121 } } : {}); }
  finally { peerlessViewStoreFactory.create = create; }
  expect(seen.length).toBeGreaterThan(0);
  expect(seen.every((value) => value === undefined)).toBe(true);
});
