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

/** An editor without a worker for a line with this content in its link. */
async function edit(content: string) {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(makeDocx(`<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:hyperlink w:anchor="One">${content}</w:hyperlink></w:p>`), true);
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
  const press = async (key: string, ctrlKey = false) => {
    fireEvent.keyDown(view.getByTestId('yrs-input'), { key, ctrlKey });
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
