import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createYrsSession, readOutlineHeadings } from '@betteroffice/docx/yrs';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { sidebarDocx } from '../../../../../docx/src/yrs/__fixtures__/sidebarDocx';
import { makeDocx } from '../../../../../docx/src/yrs/__fixtures__/structureKeptDocx';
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

test('editor and viewer outlines show a linked page number in a heading', async () => {
  const session = await createYrsSession();
  try {
    const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    session.openDocx(makeDocx(`<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:hyperlink w:anchor="One"><w:r><w:t xml:space="preserve">Page </w:t></w:r>` +
      `${mark('begin')}<w:r><w:instrText> PAGEREF One </w:instrText></w:r>${mark('separate')}<w:r><w:t>12</w:t></w:r>${mark('end')}</w:hyperlink></w:p>`), true);
    const editor = {
      getYrsSession: () => session,
      yrsLocToDisplayPosition: () => 3,
    } as unknown as PagedEditorRef;
    expect(collectYrsHeadings(editor).map(({ text }) => text)).toEqual(['Page 12']);
    expect(readOutlineHeadings(session, session.version())!.map(({ text }) => text)).toEqual(['Page 12']);
  } finally {
    session.destroy();
  }
});

test('editor outline keeps a rejected host deletion and hides an ordinary deletion', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(sidebarDocx(), true);
    session.deleteRange({
      story: 'body',
      start: { paraId: '00000004', offset: 0 },
      end: { paraId: '00000004', offset: 'Second '.length },
    }, { name: 'Reviewer', date: '2026-10-03T00:00:00Z' });
    const proposed = session.proposeChanges({
      expectVersion: session.version(),
      proposals: [{
        id: 'remove-first',
        paragraph: {
          kind: 'persisted',
          story: { partUri: '/word/document.xml', kind: 'body' },
          paraId: '00000001',
        },
        suggest: { author: 'Assistant', date: '2026-10-04T00:00:00Z' },
        op: 'replaceText',
        search: 'First ',
        replaceWith: '',
      }],
    });
    if (!proposed.ok) throw new Error(proposed.failure.message);
    const rejected = session.setProposalStates({
      expectVersion: session.version(),
      expectPreviewVersion: proposed.snapshot.previewVersion,
      changes: [{ id: 'remove-first', state: 'rejected' }],
    });
    if (!rejected.ok) throw new Error(rejected.failure.message);
    const editor = {
      getYrsSession: () => session,
      yrsLocToDisplayPosition: () => 3,
    } as unknown as PagedEditorRef;
    expect(collectYrsHeadings(editor).map(({ text, level }) => [text, level])).toEqual([
      ['First heading', 0], ['heading', 1],
    ]);
  } finally {
    session.destroy();
  }
});
