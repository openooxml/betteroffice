import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef } from 'react';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import {
  createYrsInputPositionMap, createYrsSession, displayPositionToYrsLoc, yrsLocToDisplayPosition, type YrsLoc, type YrsSession,
} from '@betteroffice/docx/yrs';
import { YrsInput, type YrsInputRef } from './YrsInput';
import { presenceCursor } from './internals/presenceCursor';
import { endEmptiedSelection } from './yrsCommands';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
const sessions: YrsSession[] = [];

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(resolve(
  import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm'
)))), 30_000);
afterEach(() => {
  cleanup();
  for (const session of sessions.splice(0)) session.destroy();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

/** Two people in one document, this one in the editor without a worker. */
async function pair() {
  const session = await createYrsSession({ clientId: 1 });
  const colleague = await createYrsSession({ clientId: 2 });
  sessions.push(session, colleague);
  session.loadStories([{ storyId: 'body', paragraphs: [{ text: 'Seed' }, { text: 'Next' }] }]);
  colleague.loadState(session.encodeState());
  const paraId = session.paragraphs('body')[0]!.paraId;
  const at = (offset: number) => ({ story: 'body', paraId, offset });
  const input = createRef<YrsInputRef>();
  const map = (story = 'body') => createYrsInputPositionMap(story, session.paragraphSpans(story));
  const view = render(
    <YrsInput
      ref={input}
      enabled
      readOnly={false}
      seedSelection={false}
      session={session}
      inputPositionMap={map}
      displayPositionToLoc={(position, story) => displayPositionToYrsLoc(map(story), position)}
      locToDisplayPosition={(loc) => yrsLocToDisplayPosition(map(loc.story), loc)}
      onStateChange={() => {}}
      onDirectInput={() => {}}
    />
  );
  return {
    session, input, at,
    meanwhile(edit: (colleague: YrsSession) => void) {
      edit(colleague);
      act(() => { session.applyUpdate(colleague.encodeStateAsUpdate(session.encodeStateVector())); });
    },
    async press(key: string) {
      fireEvent.keyDown(view.getByTestId('yrs-input'), { key });
      await act(async () => { await input.current!.flushPendingInput(); });
    },
    async type(value: string) {
      fireEvent.input(view.getByTestId('yrs-input'), { target: { value } });
      await act(async () => { await input.current!.flushPendingInput(); });
    },
    text: () => session.paragraphs('body').map(({ text }) => text).join('/'),
  };
}

for (const key of ['Delete', 'Backspace']) for (const back of [false, true]) {
  test(`in-thread ${key} takes the chosen word and not what a colleague typed behind it${back ? ', chosen from its end' : ''}`, async () => {
    const { session, at, meanwhile, press, text } = await pair();
    session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
    meanwhile((colleague) => { colleague.insertText(at(3), 'XY'); });
    expect(text()).toBe('SeeXYd/Next');
    await press(key);
    expect(text()).toBe('SXYd/Next');
  });

  test(`in-thread ${key} on a word a colleague took out only leaves a caret${back ? ', chosen from its end' : ''}`, async () => {
    const { session, at, meanwhile, press, text } = await pair();
    session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
    meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
    await press(key);
    expect(text()).toBe('Sd/Next');
    await press(key);
    expect(text()).toBe(key === 'Delete' ? 'S/Next' : 'd/Next');
  });
}

test('in-thread typing where a colleague took out the chosen word goes on behind itself', async () => {
  const { session, at, meanwhile, type, text } = await pair();
  session.setSelection(at(1), at(3));
  meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
  await type('N');
  await type('M');
  expect(text()).toBe('SNMd/Next');
});

for (const back of [false, true]) test(`in-thread typing goes behind what a colleague wrote in place of the chosen word and more${back ? ', chosen from its end' : ''}`, async () => {
  const { session, at, meanwhile, type, press, text } = await pair();
  session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
  meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(4) }); });
  meanwhile((colleague) => { colleague.insertText(at(1), 'good'); });
  await press('Backspace');
  expect(text()).toBe('Sgood/Next');
  await type('N');
  expect(text()).toBe('SgoodN/Next');
});

test('a drag that waits for the input in flight chooses what it was made over', async () => {
  const { session, input, at, meanwhile, text } = await pair();
  const shown = (offset: number) => yrsLocToDisplayPosition(createYrsInputPositionMap('body', session.paragraphSpans('body')), at(offset))!;
  for (const [anchor, head] of [[1, 3], [3, 1]] as const) {
    const choose = input.current!.captureSelectionFromDisplay!(shown(anchor), shown(head), 'body', 'range');
    meanwhile((colleague) => { colleague.insertText(at(3), 'X'); });
    act(() => { choose(); });
    expect(session.selection()).toMatchObject({ anchor: { offset: anchor }, head: { offset: head } });
  }
  expect(text()).toBe('SeeXXd/Next');
});

test('an undo ends the mark of a word a colleague took out', async () => {
  const { session, at, meanwhile, press, text } = await pair();
  session.beginUndoCapture();
  session.insertText(at(4), 's');
  session.setSelection(at(1), at(3));
  meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
  expect(session.undo()).toBe(true);
  expect(text()).toBe('Sd/Next');
  await press('Backspace');
  expect(text()).toBe('d/Next');
});

test('a format of one\'s own ends the mark of a word a colleague took out', async () => {
  const { session, at, meanwhile, press, text } = await pair();
  session.setSelection(at(1), at(3));
  meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
  endEmptiedSelection(session);
  await press('Backspace');
  expect(text()).toBe('d/Next');
});

test('an update that brings nothing leaves a choice to the undo of what a program did to it', async () => {
  const { session, at } = await pair();
  for (const back of [false, true]) {
    session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
    session.addUndoBoundary();
    session.replaceRange({ story: 'body', start: at(1), end: at(3) }, 'bar');
    session.addUndoBoundary();
    session.applyUpdate(session.encodeState());
    session.undo();
    expect(session.selection()).toMatchObject({ anchor: { offset: back ? 3 : 1 }, head: { offset: back ? 1 : 3 } });
  }
});

test('a colleague is shown what is left of a choice when a program wrote behind a letter of theirs', async () => {
  for (const back of [false, true]) {
    const { session, at, meanwhile } = await pair();
    const colleague = sessions.at(-1)!;
    session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
    meanwhile((colleague) => { colleague.insertText(at(2), 'P'); });
    session.replaceRange({ story: 'body', start: at(3), end: at(4) }, 'X');
    colleague.applyUpdate(session.encodeStateAsUpdate(colleague.encodeStateVector()));
    const { anchor, head } = session.selection()!;
    expect([anchor.offset, head.offset]).toEqual(back ? [2, 1] : [1, 2]);
    expect(colleague.resolveSelection(presenceCursor(session).cursor!)).toEqual({ anchor, head });
  }
});

test('a comment and a decided change end the mark of a word a colleague took out', async () => {
  const acts: ((session: YrsSession, at: (offset: number) => YrsLoc) => void)[] = [
    (session, at) => { session.addComment([{ story: 'body', start: at(0), end: at(1) }], 'Ada', '2026-01-02T00:00:00Z', 'Note'); },
    (session, at) => { session.acceptChange({ story: 'body', start: at(0), end: at(1) }); },
    (session, at) => { session.rejectChange({ story: 'body', start: at(0), end: at(1) }); },
  ];
  for (const act of acts) {
    const { session, at, meanwhile } = await pair();
    session.setSelection(at(1), at(3));
    meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
    expect(session.selection()!.emptied).toBe(true);
    act(session, at);
    expect(session.selection()!.emptied).toBeUndefined();
  }
});

test('a colleague who types behind the chosen word is shown the word alone as chosen', async () => {
  const { session, at, meanwhile } = await pair();
  const colleague = sessions.at(-1)!;
  for (const back of [false, true]) {
    session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
    const next = { story: 'body', paraId: session.paragraphs('body')[1]!.paraId, offset: 0 };
    meanwhile((colleague) => { colleague.insertText(next, 'X'); });
    const before = presenceCursor(session);
    meanwhile((colleague) => { colleague.insertText(next, 'X'); });
    expect(presenceCursor(session).key).toBe(before.key);
    meanwhile((colleague) => { colleague.insertText(at(3), 'X'); });
    const { cursor, key } = presenceCursor(session);
    expect(key).not.toBe(before.key);
    expect(colleague.resolveSelection(cursor!)).toMatchObject({ anchor: { offset: back ? 3 : 1 }, head: { offset: back ? 1 : 3 } });
  }
});

test('a drag over a word that a colleague takes out before it is chosen leaves what stands beside it', async () => {
  const { session, input, at, meanwhile, press, text } = await pair();
  const shown = (offset: number) => yrsLocToDisplayPosition(createYrsInputPositionMap('body', session.paragraphSpans('body')), at(offset))!;
  const choose = input.current!.captureSelectionFromDisplay!(shown(1), shown(3), 'body', 'range');
  meanwhile((colleague) => {
    colleague.insertText(at(2), 'X');
    colleague.deleteRange({ story: 'body', start: at(3), end: at(4) });
    colleague.deleteRange({ story: 'body', start: at(1), end: at(2) });
  });
  act(() => { choose(); });
  expect(text()).toBe('SXd/Next');
  await press('Delete');
  expect(text()).toBe('SXd/Next');
  await press('Delete');
  expect(text()).toMatch(/^S(X|d)\/Next$/);
});

test('what the worker typed for this editor ends the mark of a word a colleague took out', async () => {
  const { session, at, meanwhile, press, text } = await pair();
  session.setSelection(at(1), at(3));
  meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
  const worker = await createYrsSession({ clientId: 3 });
  sessions.push(worker);
  worker.loadState(session.encodeState());
  worker.insertText(at(1), 'N');
  act(() => { session.applyLocalUpdate(worker.encodeStateAsUpdate(session.encodeStateVector())); });
  expect(text()).toBe('SNd/Next');
  await press('Backspace');
  expect(text()).toBe('Sd/Next');
});

for (const back of [false, true]) test(`in-thread typing goes where the choice was made to${back ? ', from its end' : ''}, when a colleague wrote behind it and took it out`, async () => {
  const { session, at, meanwhile, type, text } = await pair();
  session.setSelection(at(back ? 3 : 1), at(back ? 1 : 3));
  meanwhile((colleague) => { colleague.insertText(at(3), 'X'); });
  meanwhile((colleague) => { colleague.deleteRange({ story: 'body', start: at(1), end: at(3) }); });
  await type('N');
  expect(text()).toBe(back ? 'SNXd/Next' : 'SXNd/Next');
});
