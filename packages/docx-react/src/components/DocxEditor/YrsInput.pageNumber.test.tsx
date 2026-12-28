import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef } from 'react';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import {
  createYrsInputPositionMap,
  createYrsSession,
  displayPositionToYrsLoc,
  yrsLocToDisplayPosition,
  type YrsLoc,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import { makeDocx } from '../../../../docx/src/yrs/__fixtures__/structureKeptDocx';
import { YrsInput, type YrsInputRef } from './YrsInput';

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

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const mark = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
const page = `${mark('begin')}${run('<w:instrText> PAGEREF One \\h </w:instrText>')}${mark('separate')}${run('<w:t>123</w:t>')}${mark('end')}`;

/** An editor without a worker for a line with this content in its link, behind the blocks in `before`. */
async function edit(content: string, before = '') {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(makeDocx(`${before}<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="One">${content}</w:hyperlink></w:p>`), true);
  const { paraId } = session.paragraphs('body')[0]!;
  const input = createRef<YrsInputRef>();
  const map = (story = 'body') => createYrsInputPositionMap(story, session.paragraphSpans(story));
  const next: unknown[] = [];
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
      nextParagraphStyleId={(style) => { next.push(style); return null; }}
      onStateChange={() => {}}
      onDirectInput={() => {}}
    />
  );
  const at = (offset: number) => yrsLocToDisplayPosition(map(), { story: 'body', paraId, offset })!;
  const selected = () => { const { anchor, head } = session.selection()!; return [anchor.offset, head.offset]; };
  const press = async (key: string, ctrlKey = false, shiftKey = false) => {
    fireEvent.keyDown(view.getByTestId('yrs-input'), { key, ctrlKey, shiftKey });
    await act(async () => { await input.current!.flushPendingInput(); });
  };
  return { session, paraId, input, next, at, selected, press };
}

test('words, the whole line and Enter at its end count a linked page number as one unit', async () => {
  const { session, paraId, input, next, at, selected, press } = await edit(
    `${run('<w:t xml:space="preserve">Intro </w:t>')}${page}${run('<w:t xml:space="preserve"> more</w:t>')}`);
  act(() => input.current!.selectParagraphAtDisplay(at(2)));
  expect(selected()).toEqual([0, 12]);
  act(() => input.current!.selectWordAtDisplay(at(9)));
  expect(selected()).toEqual([8, 12]);
  act(() => input.current!.selectWordAtDisplay(at(6)));
  expect(selected()).toEqual([6, 7]);
  session.setSelection({ story: 'body', paraId, offset: 6 });
  await press('ArrowRight', true);
  expect(selected()).toEqual([8, 8]);
  session.setSelection({ story: 'body', paraId, offset: 12 });
  await press('Enter');
  expect(next).toEqual(['TOC1']);
}, 30_000);

const table = '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';

test('selecting the words behind a table leaves the table out', async () => {
  const { session, paraId, input, at, selected, press } = await edit(run('<w:t>Old words</w:t>'), table);
  act(() => input.current!.selectParagraphAtDisplay(at(3)));
  expect(selected()).toEqual([1, 10]);
  act(() => input.current!.selectWordAtDisplay(at(3)));
  expect(selected()).toEqual([1, 4]);
  act(() => input.current!.captureSelectionFromDisplay!(at(3), at(3), 'body', 'paragraph')());
  expect(selected()).toEqual([1, 10]);
  for (const [key, ctrl] of [['ArrowLeft', true], ['Home', false]] as const) {
    session.setSelection({ story: 'body', paraId, offset: 4 });
    await press(key, ctrl, true);
    expect(selected()).toEqual([4, 1]);
  }
  await press('ArrowLeft', false, true);
  expect(selected()).toEqual([4, 1]);
}, 30_000);

test('no three keys behind a table select it from in front', async () => {
  const { session, paraId, press } = await edit(run('<w:t>Old words</w:t>'), `<w:p>${run('<w:t>Front</w:t>')}</w:p>${table}`);
  const [front, behind] = session.paragraphs('body');
  expect(behind!.paraId).not.toBe(paraId);
  type State = { anchor: YrsLoc; head: YrsLoc };
  const seen = new Set<string>();
  const wrong: string[] = [];
  let edge: { state: State; keys: string }[] = [];
  const visit = (state: State, keys: string) => {
    if (seen.has(JSON.stringify(state))) return;
    seen.add(JSON.stringify(state));
    edge.push({ state, keys });
    // Only the later end of a selection from the line in front may stand there.
    const ends = [state.anchor, state.head];
    if (keys && ends.every((at) => at.paraId === behind!.paraId) && ends.some((at) => at.offset < 1)) wrong.push(keys);
  };
  for (const [at, length] of [[front!, 5], [behind!, 10]] as const) for (const offset of [0, 1, 2, 4, length]) {
    const caret = { story: 'body', paraId: at.paraId, offset };
    visit({ anchor: caret, head: caret }, '');
  }
  for (let step = 0; step < 3; step++) {
    const from = edge;
    edge = [];
    for (const { state, keys } of from) for (const [key, ctrl] of [['ArrowLeft', false], ['ArrowLeft', true], ['ArrowRight', false], ['ArrowRight', true], ['Home', false], ['End', false]] as const) for (const shift of [false, true]) {
      session.setSelection(state.anchor, state.head);
      await press(key, ctrl, shift);
      const { anchor, head } = session.selection()!;
      const plain = ({ story, paraId: id, offset }: YrsLoc) => ({ story, paraId: id, offset });
      visit({ anchor: plain(anchor), head: plain(head) }, `${keys} ${ctrl ? 'Control+' : ''}${shift ? 'Shift+' : ''}${key}`);
    }
  }
  expect(seen.size).toBeGreaterThan(100);
  expect(wrong).toEqual([]);
}, 60_000);

test('an empty line behind a table is selected without the table', async () => {
  const { session, input, at, selected, press } = await edit('', table);
  expect(session.paragraphSpans('body')[0]!.length).toBe(1);
  act(() => input.current!.selectParagraphAtDisplay(at(1)));
  expect(selected()).toEqual([1, 1]);
  await press('Home', false, true);
  expect(selected()).toEqual([1, 1]);
}, 30_000);

test('Shift+Right reaches the last empty line behind a table', async () => {
  const { session, press } = await edit('', `<w:p>${run('<w:t>Front</w:t>')}</w:p>${table}`);
  const [front, behind] = session.paragraphs('body');
  for (const ctrl of [false, true]) {
    session.setSelection({ story: 'body', paraId: front!.paraId, offset: 5 });
    for (const offset of [0, 1, 1]) {
      await press('ArrowRight', ctrl, true);
      expect(session.selection()!.head).toMatchObject({ paraId: behind!.paraId, offset });
    }
  }
}, 30_000);

test('the caret passes and Delete removes a linked page number behind a line break', async () => {
  const { session, paraId, selected, press } = await edit(`${run('<w:br/>')}${page}`);
  session.setSelection({ story: 'body', paraId, offset: 1 });
  await press('ArrowRight');
  expect(selected()).toEqual([2, 2]);
  await press('ArrowLeft');
  expect(selected()).toEqual([1, 1]);
  await press('Delete');
  expect(session.paragraphSegments('body', paraId)!.filter(segment => segment.kind === 'embed').map(segment => segment.embedKind)).toEqual(['break']);
}, 30_000);
