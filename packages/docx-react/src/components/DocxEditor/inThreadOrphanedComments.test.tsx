import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef } from 'react';
import { parseDocx } from '@betteroffice/docx/docx';
import type { Comment } from '@betteroffice/docx/types/content';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { DocxEditor, type DocxEditorRef } from '../../index';
import { orphanedCommentDocument } from './__fixtures__/orphanedCommentDocument';
import { testScope } from './__fixtures__/testScope';
import { LEGACY_SYNC_API_PROP } from './peerless/contracts';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act: rtlAct, cleanup, render } = await import('@testing-library/react');
const { act, settle, until } = testScope(rtlAct);

beforeAll(async () => {
  if (!window.document.fonts) Object.defineProperty(window.document, 'fonts', {
    value: { addEventListener() {}, removeEventListener() {}, ready: Promise.resolve() }, configurable: true,
  });
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm'))));
}, 30_000);
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('in-thread cleanup drops the list entries through undo and the next editor save', async () => {
  const ref = createRef<DocxEditorRef>();
  const changes: Comment[][] = [];
  const deleted: number[] = [];
  const view = render(<DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} experimentalWorkerOpen={false}
    documentBuffer={orphanedCommentDocument()} downloadOnSave={false} commentsSidebarOpen
    onCommentsChange={comments => changes.push(comments)} onCommentDelete={comment => deleted.push(comment.id)} />);
  const card = (id: number) => view.container.querySelector(`.docx-unified-sidebar [data-comment-id="${id}"]`);
  await until(() => !!ref.current?.getEditorRef()?.getYrsSession() && !!card(0) &&
    ref.current.getComments().some(comment => comment.id === 2));
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  expect(session.resolveComment('0')).not.toHaveLength(0);
  const body = session.paragraphs('body')[0]!;
  await act(async () => {
    expect(await ref.current!.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId: body.paraId }, at: 'start', text: '!' }],
    })).toMatchObject({ ok: true, applied: true });
  });
  await until(() => deleted.includes(2));
  const neverAnchoredPruned = !ref.current!.getComments().some(comment => comment.id === 2);
  console.log(`FACT first unrelated edit pruned the never-anchored file comment = ${neverAnchoredPruned}`);
  expect(neverAnchoredPruned).toBe(true);
  expect(card(0)).not.toBeNull();

  await act(async () => {
    expect(editor.scrollToCommentId(0)).toBe(true);
    expect(editor.applyYrsCommand({ type: 'tableDelete' })).toBe(true);
  });
  await until(() => deleted.includes(0) && !card(0));
  await act(async () => { expect(editor.undo()).toBe(true); });
  await settle(450);
  expect(session.resolveComment('0')).not.toHaveLength(0);
  const hostComments = changes.at(-1);
  const inHost = hostComments?.some(comment => comment.id === 0) ?? false;
  console.log(`FACT after undo the host list contains the comment = ${inHost}`);
  expect(hostComments).toBeDefined();
  expect(inHost).toBe(false);
  expect(ref.current!.getComments().some(comment => comment.id === 0)).toBe(inHost);
  const inSidebar = !!card(0);
  console.log(`FACT after undo the sidebar renders the comment = ${inSidebar}`);
  expect(inSidebar).toBe(false);
  let saved: ArrayBuffer | null = null;
  await act(async () => { saved = await ref.current!.save(); });
  expect(saved).not.toBeNull();
  const reopened = await parseDocx(saved!, { preloadFonts: false });
  const inFile = reopened.package.document.comments?.some(comment => comment.id === 0) ?? false;
  console.log(`FACT the saved and reopened file contains the comment = ${inFile}`);
  expect(inFile).toBe(false);
}, 20_000);
