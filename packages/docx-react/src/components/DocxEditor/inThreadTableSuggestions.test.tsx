import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef } from 'react';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { DocxEditor, type DocxEditorRef } from '../../index';
import { orphanedCommentDocument } from './__fixtures__/orphanedCommentDocument';
import { testScope } from './__fixtures__/testScope';
import { LEGACY_SYNC_API_PROP } from './peerless/contracts';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act: rtlAct, cleanup, render } = await import('@testing-library/react');
const { act, until } = testScope(rtlAct);

beforeAll(async () => {
  if (!window.document.fonts) Object.defineProperty(window.document, 'fonts', {
    value: { addEventListener() {}, removeEventListener() {}, ready: Promise.resolve() }, configurable: true,
  });
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm'))));
}, 30_000);
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

async function openInTable() {
  const ref = createRef<DocxEditorRef>();
  render(<DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} experimentalWorkerOpen={false} mode="suggesting" author="Ada"
    documentBuffer={orphanedCommentDocument({ multiRange: true })} />);
  await until(() => !!ref.current?.getEditorRef()?.getYrsSession() && ref.current.getComments().some(({ id }) => id === 0));
  const editor = ref.current!.getEditorRef()!;
  await act(async () => { expect(editor.scrollToCommentId(0)).toBe(true); });
  return { editor, session: editor.getYrsSession()! };
}

test('in-thread suggesting marks the rows of a deleted table', async () => {
  const { editor, session } = await openInTable();
  await act(async () => { expect(editor.applyYrsCommand({ type: 'tableDelete' })).toBe(true); });
  expect(session.listRevisions()).toMatchObject([{ kind: 'tableDel', author: 'Ada' }]);
  expect(session.tablePayload('body', 0)?.rows).toHaveLength(1);
  await act(async () => { expect(editor.undo()).toBe(true); });
  expect(session.listRevisions()).toEqual([]);
}, 20_000);

test('in-thread suggesting refuses table commands that record no revision', async () => {
  const { editor, session } = await openInTable();
  await act(async () => {
    expect(editor.applyYrsCommand({ type: 'tableSelect', target: 'table' })).toBe(true);
    const before = session.encodeState();
    for (const command of [
      { type: 'tableInsertColumn', side: 'right' }, { type: 'tableDeleteColumn' }, { type: 'tableMergeCells' },
      { type: 'tableSplitCell', rows: 1, columns: 2 },
    ] as const) expect(editor.applyYrsCommand(command)).toBe(false);
    expect(session.encodeState()).toEqual(before);
  });
}, 20_000);

test('in-thread suggesting refuses an equation, which records no revision the editor shows again', async () => {
  const { editor, session } = await openInTable();
  const before = session.encodeState();
  await act(async () => {
    expect(editor.applyYrsCommand({ type: 'insertEquation', omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' })).toBe(false);
  });
  expect(session.encodeState()).toEqual(before);
}, 20_000);
