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

test('in-thread suggesting refuses to merge a row with a suggested one', async () => {
  const ref = createRef<DocxEditorRef>();
  render(<DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} experimentalWorkerOpen={false} mode="suggesting" author="Ada"
    documentBuffer={orphanedCommentDocument({ multiRange: true })} />);
  await until(() => !!ref.current?.getEditorRef()?.getYrsSession() && ref.current.getComments().some(({ id }) => id === 0));
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  await act(async () => {
    expect(editor.scrollToCommentId(0)).toBe(true);
    expect(editor.applyYrsCommand({ type: 'tableInsertRow', side: 'below' })).toBe(true);
    expect(editor.applyYrsCommand({ type: 'tableSelect', target: 'table' })).toBe(true);
    const before = JSON.stringify(session.tablePayload('body', 0));
    expect(editor.applyYrsCommand({ type: 'tableMergeCells' })).toBe(false);
    expect(JSON.stringify(session.tablePayload('body', 0))).toBe(before);
  });
}, 20_000);

for (const [name, commands] of [
  ['the table', [{ type: 'tableDelete' }]],
  ['every column', [{ type: 'tableSelect', target: 'table' }, { type: 'tableDeleteColumn' }]],
] as const) {
  test(`in-thread suggesting marks the rows when ${name} is deleted`, async () => {
    const ref = createRef<DocxEditorRef>();
    render(<DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} experimentalWorkerOpen={false} mode="suggesting" author="Ada"
      documentBuffer={orphanedCommentDocument({ multiRange: true })} />);
    await until(() => !!ref.current?.getEditorRef()?.getYrsSession() && ref.current.getComments().some(({ id }) => id === 0));
    const editor = ref.current!.getEditorRef()!;
    const session = editor.getYrsSession()!;
    await act(async () => {
      expect(editor.scrollToCommentId(0)).toBe(true);
      for (const command of commands) expect(editor.applyYrsCommand(command)).toBe(true);
    });
    expect(session.listRevisions()).toMatchObject([{ kind: 'tableDel', author: 'Ada' }]);
    expect(session.tablePayload('body', 0)?.rows).toHaveLength(1);
    await act(async () => { expect(editor.undo()).toBe(true); });
    expect(session.listRevisions()).toEqual([]);
  }, 20_000);
}
