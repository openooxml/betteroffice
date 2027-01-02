import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { createRef, useState, type RefObject } from 'react';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import type { Document } from '@betteroffice/docx/types/document';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import { saveYrsDocx, type YrsSession, type YrsStoryRange } from '@betteroffice/docx/yrs';
import { preloadOpcWasm, unzipContainer } from '../../../../docx/src/wasm/opc';
import { PagedEditor, type PagedEditorRef } from './PagedEditor';
import type { PagedEditorCommandBridge } from './hooks/usePagedEditorRefApi';
import { useYrsCoreSession, type YrsCoreSession } from './hooks/useYrsCoreSession';
import type { DocxEditorCollaborationOptions } from './types';
import { yrsCellStory } from './yrsCommands';

const { act, cleanup, render } = await import('@testing-library/react');

const WASM = resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm');
const OPC_WASM = resolve(import.meta.dir, '../../../../docx/src/wasm/generated/opc/ooxml_opc_bg.wasm');
const FONT = resolve(import.meta.dir, '../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

let fontBytes: ArrayBuffer;

beforeAll(async () => {
  if (!window.document.fonts) {
    Object.defineProperty(window.document, 'fonts', {
      value: { addEventListener: () => {}, removeEventListener: () => {} },
      configurable: true,
    });
  }
  await preloadEditWasm(new Uint8Array(readFileSync(WASM)));
  fontBytes = readFileSync(FONT).buffer as ArrayBuffer;
}, 30_000);
afterEach(() => {
  cleanup();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const run = (text: string, size?: number) =>
  `<w:r>${size ? `<w:rPr><w:sz w:val="${size}"/></w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (runs: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${runs}</w:p></w:tc>`;

/** Body text above a 2x2 table: Alpha at 10pt, Beta at 14pt, Gamma unsized, Delta half at 14pt. `lock` puts it into a content control. */
function fixture(lock?: string): Uint8Array {
  const plain =
    '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    `<w:tr>${cell(run('Alpha', 20))}${cell(run('Beta', 28))}</w:tr>` +
    `<w:tr>${cell(run('Gamma'))}${cell(run('Del', 28) + run('ta'))}</w:tr></w:tbl>`;
  const table = lock ? `<w:sdt><w:sdtPr><w:id w:val="9"/><w:lock w:val="${lock}"/></w:sdtPr><w:sdtContent>${plain}</w:sdtContent></w:sdt>` : plain;
  const secondTable = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(run('Other table'))}</w:tr></w:tbl>`;
  const lateTable = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${cell(run('Late'))}</w:tr></w:tbl>`;
  const parts = new Map<string, Uint8Array>();
  parts.set(
    '[Content_Types].xml',
    toBytes(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    )
  );
  parts.set(
    '_rels/.rels',
    toBytes(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    )
  );
  parts.set(
    'word/document.xml',
    toBytes(`<w:document xmlns:w="${W}"><w:body><w:p>${run('Body text')}</w:p>${table}<w:p>${run('After')}</w:p>${secondTable}<w:p/>${lateTable}<w:sectPr/></w:body></w:document>`)
  );
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function Harness({
  editorRef,
  bridgeRef,
  coreRef,
  collaboration,
  lock,
}: {
  editorRef: RefObject<PagedEditorRef | null>;
  bridgeRef: { current: PagedEditorCommandBridge | null };
  coreRef: { current: YrsCoreSession | null };
  collaboration?: DocxEditorCollaborationOptions;
  lock?: string;
}) {
  const [host, setHost] = useState<Document | null>(null);
  const [bytes] = useState(() => fixture(lock));
  const core = useYrsCoreSession(true, host, null, bytes, 0, collaboration, {
    onHostDocument: (next) => setHost(next.document),
  });
  coreRef.current = host ? core : null;
  return (
    <PagedEditor
      ref={editorRef}
      document={host}
      yrsCore={core}
      commandBridgeRef={bridgeRef}
      measurementFontProvider={{ resolve: () => () => Promise.resolve(fontBytes) }}
    />
  );
}

async function until(done: () => boolean): Promise<void> {
  const deadline = Date.now() + 5000;
  while (!done() && Date.now() < deadline) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 10));
    });
  }
  expect(done()).toBe(true);
}

function whole(session: YrsSession, story: string): YrsStoryRange {
  const spans = session.paragraphSpans(story);
  const last = spans[spans.length - 1]!;
  return { story, start: { paraId: spans[0]!.paraId, offset: 0 }, end: { paraId: last.paraId, offset: last.length } };
}

async function opened(collaboration?: DocxEditorCollaborationOptions, lock?: string) {
  const editorRef = createRef<PagedEditorRef>();
  const bridgeRef: { current: PagedEditorCommandBridge | null } = { current: null };
  const coreRef: { current: YrsCoreSession | null } = { current: null };
  render(<Harness editorRef={editorRef} bridgeRef={bridgeRef} coreRef={coreRef} collaboration={collaboration} lock={lock} />);
  await until(() => !!coreRef.current?.session && !!editorRef.current?.getYrsSession() && !!bridgeRef.current);
  const session = coreRef.current!.session!;
  const table = { story: lock ? 'body:sdt0' : 'body', tableIndex: 0 };
  const cells = [[0, 0], [0, 1], [1, 0], [1, 1]].map(([row, column]) => yrsCellStory(session, { ...table, row: row!, column: column! })!);
  const body = session.paragraphs('body').find((paragraph) => paragraph.text === 'Body text')!.paraId;
  const bodyText: YrsStoryRange = { story: 'body', start: { paraId: body, offset: 0 }, end: { paraId: body, offset: 9 } };
  const caretIn = (story: string, offset = 0) => {
    act(() => {
      session.setSelection({ story, paraId: session.paragraphs(story)[0]!.paraId, offset });
      editorRef.current!.syncYrsInputState(false);
    });
  };
  return {
    session,
    bridge: bridgeRef.current!,
    editor: () => editorRef.current!,
    table,
    cells,
    bodyText,
    caretIn,
    sizes: () => cells.map((story) => session.selectionContext(whole(session, story)).fontSize),
    marks: (mark: 'bold' | 'italic') => cells.map((story) => session.selectionContext(whole(session, story))[mark]),
  };
}

test('select table, then a toolbar size and bold, format every cell and undo one action at a time', async () => {
  const { session, bridge, editor, cells, bodyText, caretIn, sizes, marks } = await opened();
  expect(sizes()).toEqual([20, 28, null, null]);
  caretIn(cells[0]!);
  act(() => {
    expect(bridge.command({ type: 'tableSelect', target: 'table' })).toBe(true);
  });
  expect(session.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 1, column: 1 } });

  act(() => {
    expect(bridge.format({ type: 'fontSize', value: 12 })).toBe(true);
  });
  expect(sizes()).toEqual([24, 24, 24, 24]);
  act(() => {
    expect(bridge.format('bold')).toBe(true);
  });
  expect(marks('bold')).toEqual([true, true, true, true]);
  expect(session.selectionContext(bodyText)).toMatchObject({ bold: false, fontSize: null });

  act(() => {
    expect(editor().undo()).toBe(true);
  });
  expect(marks('bold')).toEqual([false, false, false, false]);
  expect(sizes()).toEqual([24, 24, 24, 24]);
  act(() => {
    expect(editor().undo()).toBe(true);
  });
  expect(sizes()).toEqual([20, 28, null, null]);
});

test('a table in a locked control refuses every table command, keeps its selected cells and lets the next edit through', async () => {
  const { session, bridge, cells, caretIn } = await opened(undefined, 'contentLocked');
  caretIn(cells[0]!);
  act(() => {
    expect(bridge.command({ type: 'tableSelect', target: 'row' })).toBe(true);
  });
  const selected = session.cellSelection();
  expect(selected).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });
  const before = session.encodeStateVector();
  for (const command of [
    { type: 'tableInsertRow', side: 'below' }, { type: 'tableInsertColumn', side: 'right' },
    { type: 'tableDeleteRow' }, { type: 'tableDeleteColumn' }, { type: 'tableDelete' }, { type: 'tableMergeCells' },
    { type: 'tableSplitCell', rows: 2, columns: 1 }, { type: 'tableCellShading', color: 'FF0000' },
    { type: 'tableCellTextDirection', direction: 'btLr' }, { type: 'tableToggleHeaderRow' },
    { type: 'tableProperties', properties: { justification: 'center' } },
    { type: 'tableSetBorders', borders: { top: { style: 'single', size: 8, color: { rgb: 'FF0000' } } } },
  ] as const) {
    act(() => {
      expect([command.type, bridge.command(command)]).toEqual([command.type, false]);
    });
    expect([command.type, session.cellSelection()]).toEqual([command.type, selected]);
  }
  expect(session.encodeStateVector()).toEqual(before);
  caretIn('body');
  act(() => {
    expect(bridge.command({ type: 'insertTable', rows: 1, columns: 1 })).toBe(true);
  });
  expect(session.encodeStateVector()).not.toEqual(before);
});

test('table properties keep whole widths and undo in one step', async () => {
  const plain = await opened();
  const properties = () => (plain.session.tablePayload('body', 0) as { tblPr: Record<string, unknown> }).tblPr;
  plain.caretIn(plain.cells[0]!);
  act(() => {
    expect(plain.bridge.command({ type: 'tableProperties', properties: { width: 5000.4, widthType: 'dxa', justification: 'center' } })).toBe(true);
  });
  expect(properties()).toMatchObject({ width: 5000, widthType: 'dxa', justification: 'center' });
  act(() => {
    expect(plain.editor().undo()).toBe(true);
  });
  expect(properties()).toMatchObject({ width: 6000, widthType: 'dxa' });
  expect(properties().justification ?? null).toBeNull();
});

test('table toolbar formatting converges with a concurrent cell insertion and undoes without removing it', async () => {
  const a = await opened({ clientId: 8101 });
  const b = await opened({ clientId: 8102, initialUpdate: a.session.encodeState() });
  const read = ({ session, cells }: typeof a) => cells.map((story) => session.storySegments(story)
    .filter((segment) => segment.kind === 'text')
    .flatMap(({ text, attributes }) => Array.from(text, (character) => ({ character, attributes }))));
  const exchange = () => {
    const fromA = a.session.encodeStateAsUpdate(b.session.encodeStateVector());
    const fromB = b.session.encodeStateAsUpdate(a.session.encodeStateVector());
    act(() => {
      a.session.applyUpdate(fromB);
      b.session.applyUpdate(fromA);
    });
  };

  a.caretIn(a.cells[0]!);
  act(() => {
    expect(a.bridge.command({ type: 'tableSelect', target: 'table' })).toBe(true);
    expect(a.bridge.format('bold')).toBe(true);
  });
  b.caretIn(b.cells[2]!, 2);
  await act(async () => {
    b.editor().insertText('X');
    await b.editor().flushPendingInput();
  });
  const typed = read(b);

  exchange();
  const merged = read(a);
  expect(read(b)).toEqual(merged);
  expect(merged.map((cell) => cell.map(({ character }) => character).join('')))
    .toEqual(['Alpha', 'Beta', 'GaXmma', 'Delta']);
  for (const { character, attributes } of merged.flat()) {
    if (character !== 'X') expect(attributes).toMatchObject({ bold: true });
  }

  act(() => {
    expect(a.editor().undo()).toBe(true);
  });
  expect(read(a)).toEqual(typed);
  exchange();
  expect(read(a)).toEqual(typed);
  expect(read(b)).toEqual(typed);
}, 20_000);

test('a dragged range of cells takes the toolbar formatting on each of its cells only', async () => {
  const { session, bridge, table, cells, caretIn, sizes, marks } = await opened();
  caretIn(cells[1]!);
  act(() => {
    session.setCellSelection({ anchor: { ...table, row: 0, column: 1 }, head: { ...table, row: 1, column: 1 } });
    expect(bridge.format('italic')).toBe(true);
    expect(bridge.format({ type: 'fontSize', value: 9 })).toBe(true);
  });
  expect(marks('italic')).toEqual([false, true, false, true]);
  expect(sizes()).toEqual([20, 18, null, 18]);
});

test('an equation in selected cells leaves the caret behind it and no cell selected', async () => {
  const { session, bridge, table, cells, caretIn, marks } = await opened();
  caretIn(cells[0]!, 5);
  act(() => {
    session.setCellSelection({ anchor: { ...table, row: 0, column: 0 }, head: { ...table, row: 0, column: 1 } });
    expect(bridge.command({ type: 'insertEquation', omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' })).toBe(true);
  });
  const cell = { row: 0, column: 0 };
  expect(session.cellSelection()).toMatchObject({ anchor: cell, head: cell });
  expect(session.selection()?.head).toMatchObject({ story: cells[0]!, offset: 6 });
  act(() => {
    expect(bridge.format('bold')).toBe(true);
  });
  expect(marks('bold')).toEqual([false, false, false, false]);
  expect(bridge.toolbarSelection(false)?.context.bold).toBe(true);
});

test('an equation at a caret selects no cell, also in a row that starts behind the first column', async () => {
  const { session, bridge, table, cells, caretIn } = await opened();
  const late = yrsCellStory(session, { ...table, tableIndex: 2, row: 0, column: 1 })!;
  for (const story of [cells[0]!, late]) {
    caretIn(story, 2);
    act(() => {
      expect(bridge.command({ type: 'insertEquation', omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' })).toBe(true);
    });
    expect(session.storySegments(story).filter((segment) => segment.kind === 'embed' && segment.embedKind === 'math')).toHaveLength(1);
    expect(session.cellSelection()).toBeNull();
  }
});

test('an equation in another table leaves the selected cells as they are', async () => {
  const { session, bridge, table, caretIn } = await opened();
  const selected = { anchor: { ...table, row: 0, column: 0 }, head: { ...table, row: 0, column: 1 } };
  act(() => { session.setCellSelection(selected); });
  caretIn(yrsCellStory(session, { ...table, tableIndex: 1, row: 0, column: 0 })!, 1);
  act(() => {
    expect(bridge.command({ type: 'insertEquation', omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' })).toBe(true);
  });
  expect(session.cellSelection()).toMatchObject(selected);
});

test('a caret without a cell range still stores the formatting for the next typed text', async () => {
  const { session, bridge, editor, cells, bodyText, caretIn, marks } = await opened();
  act(() => {
    session.setSelection({ story: 'body', ...bodyText.start, offset: 4 });
    editor().syncYrsInputState(false);
    expect(bridge.format('bold')).toBe(true);
  });
  expect(session.selectionContext(bodyText).bold).toBe(false);
  expect(bridge.toolbarSelection(false)?.context.bold).toBe(true);

  caretIn(cells[0]!);
  act(() => {
    expect(bridge.format('italic')).toBe(true);
  });
  expect(marks('italic')).toEqual([false, false, false, false]);
  expect(bridge.toolbarSelection(false)?.context.italic).toBe(true);
});

test('a caret in another table stores bold without changing the selected cells', async () => {
  const { session, bridge, table, cells, caretIn, marks } = await opened();
  caretIn(cells[0]!);
  act(() => {
    expect(bridge.command({ type: 'tableSelect', target: 'row' })).toBe(true);
  });
  const other = yrsCellStory(session, { ...table, tableIndex: 1, row: 0, column: 0 })!;
  caretIn(other, 1);
  expect(session.cellSelection()).toMatchObject({ anchor: { row: 0, column: 0 }, head: { row: 0, column: 1 } });

  act(() => {
    expect(bridge.format('bold')).toBe(true);
  });
  expect(marks('bold')).toEqual([false, false, false, false]);
  expect(session.selectionContext(whole(session, other)).bold).toBe(false);
  expect(bridge.toolbarSelection(false)?.context.bold).toBe(true);
});

test('table properties set by a program are saved and undone', async () => {
  await preloadOpcWasm(new Uint8Array(readFileSync(OPC_WASM)));
  const { session, bridge, editor, cells, caretIn } = await opened();
  const table = async () => {
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(bytes))['word/document.xml']);
    return /<w:tblPr>.*?<\/w:tblPr>/s.exec(xml)![0];
  };
  const before = await table();
  caretIn(cells[0]!);
  act(() => {
    expect(bridge.command({ type: 'tableProperties', properties: { indent: 300, caption: 'Orders', justification: 'left' } })).toBe(true);
  });
  const after = await table();
  expect(after).toContain('<w:tblInd w:w="300" w:type="dxa"/>');
  expect(after).toContain('<w:tblCaption w:val="Orders"/>');
  expect(after).toContain('<w:jc w:val="left"/>');
  for (const patch of [{ indent: NaN }, { indent: -Infinity }, { width: Infinity }]) {
    expect(() => session.setTableProperties({ story: 'body', tableIndex: 0 }, patch)).toThrow('invalid table property');
  }
  expect(await table()).toBe(after);
  act(() => {
    expect(editor().undo()).toBe(true);
  });
  expect(await table()).toBe(before);
});
