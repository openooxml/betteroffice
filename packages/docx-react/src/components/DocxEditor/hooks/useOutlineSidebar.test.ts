import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createYrsSession, readOutlineHeadings } from '@betteroffice/docx/yrs';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { sidebarDocx } from '../../../../../docx/src/yrs/__fixtures__/sidebarDocx';
import type { PagedEditorRef } from '../PagedEditor';
import { collectYrsHeadings } from './useOutlineSidebar';

const ROOT = resolve(import.meta.dir, '../../../../../..');

beforeAll(() =>
  preloadEditWasm(
    new Uint8Array(
      readFileSync(resolve(ROOT, 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm'))
    )
  ),
  30_000
);

test('the outline lists the headings the engine classifies', async () => {
  const session = await createYrsSession({ clientId: 91001 });
  try {
    session.openDocx(
      new Uint8Array(
        readFileSync(
          resolve(ROOT, 'crates/docx-edit/tests/fixtures/structured-export/principal.docx')
        )
      ),
      true
    );
    const editor = {
      getYrsSession: () => session,
      yrsLocToDisplayPosition: () => 3,
    } as unknown as PagedEditorRef;
    expect(collectYrsHeadings(editor).map(({ text, level }) => [text, level])).toEqual([
      ['Structured export', 0],
      ['Direct outline', 1],
      ['Inherited from Heading1', 0],
      ['Built-in style fallback', 1],
      ['Numbered heading', 0],
    ]);
  } finally {
    session.destroy();
  }
});

test('editor and viewer outlines omit suggested deletions and wholly deleted headings', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(sidebarDocx(), true);
    const author = { name: 'Reviewer', date: '2026-10-03T00:00:00Z' };
    session.deleteRange({
      story: 'body',
      start: { paraId: '00000001', offset: 0 },
      end: { paraId: '00000001', offset: ' First heading '.length },
    }, author);
    session.deleteRange({
      story: 'body',
      start: { paraId: '00000004', offset: 0 },
      end: { paraId: '00000004', offset: 'Second '.length },
    }, author);
    const editor = {
      getYrsSession: () => session,
      yrsLocToDisplayPosition: () => 3,
    } as unknown as PagedEditorRef;
    const viewer = readOutlineHeadings(session, session.version())!;
    const expected = [['heading', 1]];
    expect(viewer.map(({ text, level }) => [text, level])).toEqual(expected);
    expect(collectYrsHeadings(editor).map(({ text, level }) => [text, level])).toEqual(expected);
  } finally {
    session.destroy();
  }
});
