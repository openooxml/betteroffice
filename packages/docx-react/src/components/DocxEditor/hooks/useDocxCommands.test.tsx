import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, describe, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import type { DisplayList } from '@betteroffice/docx/layout/render';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import {
  createYrsInputPositionMap,
  createYrsSession,
  displayPositionToYrsLoc,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import { DocxCommandAdmissionError, docxCommandController } from '../../../commands/createDocxCommandStore';
import type { DocxCommandResult } from '../../../commands/types';
import type { PagedEditorRef } from '../PagedEditor';
import { createYrsPositionProjection } from '../internals/yrsPositionProjection';
import type { YrsInputRef } from '../YrsInput';
import * as workerOpenReplica from '../internals/workerOpenReplica';
import { awaitWorkerOpenReplica, deferWorkerOpenReplica, holdWorkerOpenDocument, workerOpenReplicaPending, workerOpenReplicaStarted } from '../internals/workerOpenReplica';
import { applyYrsToolbarFormatting, currentYrsToolbarSelection } from '../yrsToolbar';
import {
  useDocxCommandBinding,
  type DocxCommandInputs,
  type DocxImageInsert,
} from './useDocxCommands';
import { useFindReplaceBridge } from './useFindReplaceBridge';
import { useTableDialogs } from './useTableDialogs';
import type { DocxPrintJob } from './useFileIO';
import { usePagedEditorCommandBridge, type PagedEditorCommandBridge } from './usePagedEditorRefApi';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook } = await import('@testing-library/react');

const quiet = console.error;
const sessions: YrsSession[] = [];

beforeAll(async () => {
  await preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  );
}, 30_000);
afterEach(() => {
  cleanup();
  mock.restore();
  console.error = quiet;
  for (const session of sessions.splice(0)) session.destroy();
});
afterAll(async () => {
  await act(async () => { await new Promise<void>((resolve) => setImmediate(resolve)); });
  if (ownsDom) await GlobalRegistrator.unregister();
});

async function newSession(text = 'Hello world') {
  const session = await createYrsSession({ clientId: 900 + sessions.length });
  sessions.push(session);
  const { paraId } = session.createStory('body', text);
  session.beginUndoCapture();
  session.setSelection({ story: 'body', paraId, offset: 0 }, { story: 'body', paraId, offset: 5 });
  return { session, paraId };
}

const code = (result: DocxCommandResult) => (result.ok ? result.status : result.failure.code);

/** A binding over a real session, with a hand-driven input queue and editor bridge. */
function mount(initial: YrsSession, overrides: Partial<DocxCommandInputs> = {}) {
  let session = initial;
  let hold: Promise<void> = Promise.resolve();
  const opened: string[] = [];
  const bridge = {
    session: () => session,
    rootStory: () => 'body',
    hasPendingInput: () => false,
    hasSelection: () => session.selection() !== null,
    toolbarSelection: () => {
      const paragraphs = session.paragraphs('body');
      const map = createYrsInputPositionMap(
        'body',
        paragraphs.map((paragraph) => ({ paraId: paragraph.paraId, length: paragraph.text.length }))
      );
      return currentYrsToolbarSelection(session, map);
    },
    selectedImage: () => null,
    imagePosition: () => null,
    subscribe: () => () => {},
    format: () => true,
    command: () => true,
    history: () => false,
    select: () => true,
    runAfterPendingInput<T>(operation: () => T | Promise<T>): Promise<T> {
      const admitted = session;
      return hold.then(() => {
        if (session !== admitted) throw new DocxCommandAdmissionError('document-replaced');
        return operation();
      });
    },
  } as unknown as PagedEditorCommandBridge & Record<string, unknown>;
  const editor = {
    isWorkerViewer: () => false,
    getYrsSession: () => session,
    syncYrsInputState: () => true,
    yrsLocToDisplayPosition: (loc: { paraId: string; offset: number }) => {
      const index = session.paragraphs('body').findIndex((p) => p.paraId === loc.paraId);
      return index < 0 ? null : index * 1000 + loc.offset + 1;
    },
    scrollToPosition: () => {},
    focus: () => {},
  } as unknown as PagedEditorRef;
  const noop = () => {};
  const inputs: DocxCommandInputs = {
    pagedEditorRef: { current: editor },
    bridgeRef: { current: bridge },
    isLoading: false,
    parseError: null,
    document: { package: {} } as never,
    get session() {
      return session;
    },
    readOnly: false,
    mode: 'editing',
    modeControlled: false,
    onModeChange: undefined,
    setEditingMode: noop,
    sidebarOpen: false,
    sidebarControlled: false,
    sidebarHasSetter: false,
    setShowCommentsSidebar: noop,
    setExpandedSidebarItem: noop,
    zoom: 1,
    setZoom: noop,
    showFileOpen: false,
    showHelpMenu: false,
    partEditing: false,
    fontFamilies: undefined,
    documentFonts: [],
    theme: null,
    i18n: undefined,
    isDark: false,
    displayListQueries: null,
    getCachedStyleResolver: () => ({} as never),
    hyperlinkDialog: {
      openInsert: () => opened.push('link'),
      openEdit: () => opened.push('link'),
    } as never,
    findReplace: {
      openFind: () => opened.push('find'),
      openReplace: () => opened.push('replace'),
      setMatches: noop,
      goToMatch: noop,
      state: { isOpen: true },
    } as never,
    save: async () => 'saved',
    reservePrint: () => ({ prepare: async () => {}, print: () => true, cancel: noop }),
    renderedDisplayList: () => Promise.reject(new Error('Not rendered')),
    openDocument: noop,
    pickImage: noop,
    tableAction: () => false,
    openImageProperties: noop,
    openPageSetup: noop,
    openParagraphSpacing: () => opened.push('paragraphSpacingDialog'),
    openWatermark: noop,
    refreshTrackedChanges: noop,
    ...overrides,
  };
  const hook = renderHook(() => {
    const commands = useDocxCommandBinding(inputs);
    const find = useFindReplaceBridge({
      pagedEditorRef: inputs.pagedEditorRef,
      findReplace: inputs.findReplace,
      complete: (write) => commands.complete('replace', write),
    });
    return { commands, find };
  });
  return {
    hook,
    bridge,
    opened,
    paged: editor as unknown as Record<string, unknown>,
    get store() {
      return hook.result.current.commands.controller.store;
    },
    replaceDocument(next: YrsSession) {
      session = next;
    },
    /** Holds accepted input until the returned release runs. */
    holdInput(): () => void {
      let release!: () => void;
      hold = new Promise<void>((resolve) => {
        release = resolve;
      });
      return release;
    },
  };
}

function heldReplica(
  session: YrsSession,
  hydrate: Parameters<typeof deferWorkerOpenReplica>[1],
  fallback: Parameters<typeof deferWorkerOpenReplica>[2],
  request: () => void
) {
  holdWorkerOpenDocument(session, () => {
    request();
    return deferWorkerOpenReplica(session, hydrate, fallback, () => {});
  });
  return {
    get started() { return workerOpenReplicaStarted(session); },
    cancel: () => workerOpenReplica.failWorkerOpenReplica(session, new Error('The document changed')),
  };
}

describe('editor command binding', () => {
  test('paragraphSpacing executes through the toolbar adapter and exposes the changed spacing', async () => {
    const { session } = await newSession();
    const editor = mount(session);
    const format = spyOn(editor.bridge, 'format').mockImplementation((action) => {
      const map = createYrsInputPositionMap('body', session.paragraphs('body').map((paragraph) => ({
        paraId: paragraph.paraId, length: paragraph.text.length,
      })));
      return applyYrsToolbarFormatting(session, map, action);
    });
    expect(await editor.store.execute('paragraphSpacing', { before: 240 })).toEqual({ ok: true, status: 'executed' });
    expect(format).toHaveBeenCalledWith({ type: 'paragraphSpacing', before: 240 });
    expect(editor.store.getState('paragraphSpacing').value).toEqual({ before: 240, after: 0 });
  });

  test('paste as plain text applies after input typed before it, which lands while the clipboard is read', async () => {
    const { session } = await newSession();
    const editor = mount(session);
    const { paged } = editor;
    const location = session.selection()!.head;
    let landed = false;
    const land = () => {
      if (landed) return;
      landed = true;
      session.setSelection({ ...location, offset: location.offset + 1 }, { ...location, offset: location.offset + 1 });
    };
    let release!: () => void;
    const pending = new Promise<void>((resolve) => { release = () => { land(); resolve(); }; });
    paged.flushPendingInput = () => pending;
    const pasted = mock((_text: string) => {});
    paged.pasteContent = pasted;
    let insideGesture = true;
    const clipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: async () => { expect(insideGesture).toBe(true); land(); return 'RICH'; } },
    });
    try {
      const scoped = docxCommandController(editor.store)!.scoped({
        gesture: () => insideGesture, deny: () => null, subscribe: () => () => {},
      });
      const result = scoped.execute('pasteAsPlainText', null);
      expect(landed).toBe(true);
      insideGesture = false;
      setTimeout(release, 0);
      expect(await result).toEqual({ ok: true, status: 'executed' });
      expect(pasted).toHaveBeenCalledTimes(1);
      expect(pasted.mock.calls[0]![0]).toBe('RICH');
    } finally {
      if (clipboard) Object.defineProperty(navigator, 'clipboard', clipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  test('fitting a table to its contents is refused where no table command does it', async () => {
    const { session } = await newSession();
    const apply = mock(() => true);
    const tables = renderHook(() => useTableDialogs({ pagedEditorRef: { current: null },
      borderSpecRef: { current: { style: 'single', size: 4, color: { rgb: '000000' } } }, apply, complete: () => {} }));
    const editor = mount(session, { tableAction: (action) => tables.result.current.handleTableAction(action) });
    const read = editor.bridge.toolbarSelection;
    spyOn(editor.bridge, 'toolbarSelection').mockImplementation((map) => ({
      ...read(map)!, tableContext: { isInTable: true, rowCount: 2, columnCount: 2 },
    }));
    expect(await editor.store.execute('tableAction', 'addRowBelow')).toEqual({ ok: true, status: 'executed' });
    expect(editor.store.getState('tableAction', { type: 'autoFitContents' }))
      .toMatchObject({ enabled: false, disabledReason: { code: 'unsupported-command' } });
    expect(code(await editor.store.execute('tableAction', { type: 'autoFitContents' }))).toBe('unsupported-command');
    expect(apply).toHaveBeenCalledTimes(1);
  });

  for (const [id, args] of [['insertLink', null], ['insertEquation', { omml: '<m:oMath/>' }], ['paragraphSpacingDialog', null], ['fontSize', { points: 14 }]] as const) {
    test(`${id} goes on with the chosen word when a colleague typed right behind it meanwhile, and with no other`, async () => {
      const { session, paraId } = await newSession();
      const colleague = await createYrsSession({ clientId: 4712 });
      try {
        const editor = mount(session);
        for (const [back, whole] of [[false, false], [true, false], [false, true]] as const) {
          const [from, to] = [0, 5].map((offset) => ({ story: 'body', paraId, offset }));
          session.setSelection(back ? to! : from!, back ? from! : to!);
          const open = editor.hook.result.current.commands.controller.defer(id, args as never, 'selection');
          colleague.loadState(session.encodeState());
          if (whole) colleague.deleteRange({ story: 'body', start: from!, end: to! });
          else colleague.insertText(to!, 'XY');
          session.applyUpdate(colleague.encodeStateAsUpdate(session.encodeStateVector()));
          const write = mock(() => ({ ok: true as const, status: 'executed' as const }));
          if (whole) session.setSelection(to!);
          expect(code(await open.complete(write))).toBe(whole ? 'target-changed' : 'executed');
          expect(write).toHaveBeenCalledTimes(whole ? 0 : 1);
        }
      } finally { colleague.destroy(); }
    });
  }

  test('a dialog goes on with the chosen word when a program took letters out of it and that was undone meanwhile', async () => {
    const { session, paraId } = await newSession();
    const editor = mount(session);
    const [from, letter, to] = [0, 1, 5].map((offset) => ({ story: 'body', paraId, offset }));
    session.setSelection(from!, to!);
    session.addUndoBoundary();
    session.deleteRange({ story: 'body', start: from!, end: letter! });
    session.addUndoBoundary();
    const open = editor.hook.result.current.commands.controller.defer('insertLink', null, 'selection');
    session.undo();
    expect(code(await open.complete(() => ({ ok: true as const, status: 'executed' as const })))).toBe('executed');
  });

  test('a dialog opened over what a program left of a word does not go on with that after the undo', async () => {
    const { session, paraId } = await newSession();
    const editor = mount(session);
    const [from, letter, to] = [0, 1, 5].map((offset) => ({ story: 'body', paraId, offset }));
    session.setSelection(from!, to!);
    session.addUndoBoundary();
    session.deleteRange({ story: 'body', start: from!, end: letter! });
    session.addUndoBoundary();
    const open = editor.hook.result.current.commands.controller.defer('insertLink', null, 'selection');
    session.undo();
    session.setSelection(letter!, to!);
    const write = mock(() => ({ ok: true as const, status: 'executed' as const }));
    expect(code(await open.complete(write))).toBe('target-changed');
    expect(write).not.toHaveBeenCalled();
  });

  test('paragraph spacing dialog refuses completion after the target changes', async () => {
    const { session } = await newSession();
    const editor = mount(session);
    await act(async () => { expect(await editor.store.execute('paragraphSpacingDialog', null)).toEqual({ ok: true, status: 'opened' }); });
    expect(editor.opened).toContain('paragraphSpacingDialog');
    const location = session.selection()!.head;
    session.setSelection({ ...location, offset: 1 }, { ...location, offset: 1 });
    const write = mock(() => ({ ok: true as const, status: 'executed' as const }));
    const result = await editor.hook.result.current.commands.complete('paragraphSpacingDialog', write);
    expect(code(result)).toBe('target-changed');
    expect(write).not.toHaveBeenCalled();
  });

  for (const readOnly of [true, false]) {
    test(`worker viewer mutations refuse ${readOnly ? 'read-only' : 'viewing-mode'} without input admission`, async () => {
      const { session } = await newSession();
      const hydrate = mock(async () => () => {});
      const request = mock(() => {});
      const fallback = mock(() => {});
      const replica = heldReplica(session, hydrate, fallback, request);
      const editor = mount(session, {
        readOnly, mode: 'viewing', experimentalWorkerOpen: true,
        pagedEditorRef: { current: { isWorkerViewer: () => true } as PagedEditorRef },
      });
      const admit = spyOn(editor.bridge, 'runAfterPendingInput').mockImplementation(async (operation) => {
        await awaitWorkerOpenReplica(session);
        return operation();
      });
      const accept = spyOn(session, 'acceptChange');
      const reject = spyOn(session, 'rejectChange');
      const listing = spyOn(session, 'listRevisions');
      for (const id of ['bold', 'insertPageBreak', 'reviewAccept', 'reviewReject'] as const) {
        const result = editor.store.execute(id, id === 'reviewAccept' || id === 'reviewReject' ? { revisionId: 'revision' } : null);
        expect(admit).not.toHaveBeenCalled();
        expect(code(await result)).toBe(readOnly ? 'read-only' : 'viewing-mode');
      }
      expect(code(await editor.store.execute('reviewReject', null))).toBe(readOnly ? 'read-only' : 'viewing-mode');
      expect(accept).not.toHaveBeenCalled();
      expect(reject).not.toHaveBeenCalled();
      expect(listing).not.toHaveBeenCalled();
      expect(admit).not.toHaveBeenCalled();
      expect(replica.started).toBe(false);
      expect(request).not.toHaveBeenCalled();
      expect(hydrate).not.toHaveBeenCalled();
      expect(fallback).not.toHaveBeenCalled();
    });
  }

  test('viewer revision navigation refuses without reading or admitting the edit peer', async () => {
    const { session } = await newSession();
    const request = mock(() => {});
    const hydrate = mock(async () => () => {});
    const replica = heldReplica(session, hydrate, () => {}, request);
    const editor = mount(session, {
      mode: 'viewing', experimentalWorkerOpen: true, viewerSession: true,
      pagedEditorRef: { current: { isWorkerViewer: () => false } as PagedEditorRef },
    });
    const admit = spyOn(editor.bridge, 'runAfterPendingInput').mockImplementation(() => new Promise<never>(() => {}));
    const listing = spyOn(session, 'listRevisions');
    for (const id of ['reviewNext', 'reviewPrevious'] as const) {
      expect(editor.store.getState(id)).toMatchObject({ enabled: false, disabledReason: { code: 'no-revisions' } });
      const result = editor.store.execute(id, null);
      expect(admit).not.toHaveBeenCalled();
      expect(code(await result)).toBe('no-revisions');
    }
    expect(listing).not.toHaveBeenCalled();
    expect(replica.started).toBe(false);
    expect(request).not.toHaveBeenCalled();
    expect(hydrate).not.toHaveBeenCalled();
  });

  test('viewer session revision decisions refuse after worker read routing ends', async () => {
    const { session } = await newSession();
    const editor = mount(session, {
      mode: 'viewing', viewerSession: true,
      pagedEditorRef: { current: { isWorkerViewer: () => false } as PagedEditorRef },
    });
    const admit = spyOn(editor.bridge, 'runAfterPendingInput').mockImplementation(() => new Promise<never>(() => {}));
    const listing = spyOn(session, 'listRevisions');
    for (const id of ['reviewAccept', 'reviewReject'] as const) {
      const result = editor.store.execute(id, { revisionId: 'revision' });
      expect(admit).not.toHaveBeenCalled();
      expect(code(await result)).toBe('viewing-mode');
    }
    expect(listing).not.toHaveBeenCalled();
  });

  test('revision navigation stops at two changes side by side and decides the one it stopped at', async () => {
    for (const [id, order] of [['reviewNext', [0, 1]], ['reviewPrevious', [1, 0]]] as const) {
      const { session, paraId } = await newSession();
      session.insertText({ story: 'body', paraId, offset: 2 }, 'one', { name: 'Ada', date: '2026-01-01T00:00:00Z' });
      session.insertText({ story: 'body', paraId, offset: 5 }, 'two', { name: 'Bob', date: '2026-01-02T00:00:00Z' });
      const revisions = session.listRevisions();
      expect(revisions.map(({ range }) => [range.start.offset, range.end.offset])).toEqual([[2, 5], [5, 8]]);
      const editor = mount(session, {
        pagedEditorRef: { current: { isWorkerViewer: () => false, syncYrsInputState: () => {}, getSelectionRange: () => {
          const selected = session.selection();
          const [anchor, head] = selected ? [selected.anchor.offset + 1, selected.head.offset + 1] : [0, 0];
          return selected && { from: Math.min(anchor, head), to: Math.max(anchor, head) };
        } } as unknown as PagedEditorRef },
      });
      const select = spyOn(editor.bridge, 'select').mockImplementation((anchor, head) => { session.setSelection(anchor, head!); return true; });
      session.setSelection({ story: 'body', paraId, offset: id === 'reviewNext' ? 0 : 9 }, { story: 'body', paraId, offset: id === 'reviewNext' ? 0 : 9 });
      for (const at of order) {
        expect(code(await editor.store.execute(id, null))).toBe('executed');
        const { range } = revisions[at]!;
        expect(select).toHaveBeenLastCalledWith({ story: 'body', ...range.start }, { story: 'body', ...range.end });
      }
      expect(code(await editor.store.execute('reviewAccept', null))).toBe('executed');
      expect(session.listRevisions().map(({ revisionId }) => revisionId)).toEqual([revisions[order[0]]!.revisionId]);
    }
  });

  test('a program that goes to one of two changes in the same place says which one the toolbar means', async () => {
    const { session, paraId } = await newSession();
    const range = { story: 'body', start: { paraId, offset: 1 }, end: { paraId, offset: 4 } };
    session.insertText({ story: 'body', paraId, offset: 1 }, 'one', { name: 'Ada', date: '2026-01-01T00:00:00Z' });
    session.formatRange(range, { bold: true }, { name: 'Bob', date: '2026-01-02T00:00:00Z' });
    const ids = session.listRevisions().map(({ revisionId }) => revisionId);
    expect(ids).toHaveLength(2);
    const editor = mount(session, { pagedEditorRef: { current: { isWorkerViewer: () => false, syncYrsInputState: () => {}, getSelectionRange: () => null } as unknown as PagedEditorRef } });
    const { stopAtRevision, markedRevision } = editor.hook.result.current.commands;
    session.setSelection({ story: 'body', ...range.start }, { story: 'body', ...range.end });
    for (const id of [...ids, ids[0]!]) {
      stopAtRevision(id);
      expect(markedRevision()).toBe(id);
    }
    expect(code(await editor.store.execute('reviewReject', null))).toBe('executed');
    expect(session.listRevisions().some(({ revisionId }) => revisionId === ids[0])).toBe(false);
  });

  test('a change the toolbar stopped at is meant until the selection moves, also when it comes back', async () => {
    const { session, paraId } = await newSession();
    session.insertText({ story: 'body', paraId, offset: 1 }, 'one', { name: 'Ada', date: '2026-01-01T00:00:00Z' });
    session.insertText({ story: 'body', paraId, offset: 4 }, 'two', { name: 'Bob', date: '2026-01-02T00:00:00Z' });
    const [first, second] = session.listRevisions().map(({ revisionId }) => revisionId);
    const editor = mount(session, { pagedEditorRef: { current: { isWorkerViewer: () => false, syncYrsInputState: () => {}, getSelectionRange: () => null } as unknown as PagedEditorRef } });
    spyOn(editor.bridge, 'select').mockImplementation((anchor, head) => { session.setSelection(anchor, head!); return true; });
    const { markedRevision } = editor.hook.result.current.commands;
    for (const id of [second, first, second]) {
      expect(code(await editor.store.execute('reviewPrevious', null))).toBe('executed');
      expect(markedRevision()).toBe(id);
    }
    const { anchor, head } = session.selection()!;
    session.setSelection({ story: 'body', paraId, offset: 0 }, { story: 'body', paraId, offset: 0 });
    expect(markedRevision()).toBeUndefined();
    session.setSelection(anchor, head);
    expect(markedRevision()).toBeUndefined();
  });

  test('editor revision navigation remains ordered and selects document revisions', async () => {
    const { session, paraId } = await newSession();
    session.insertText({ story: 'body', paraId, offset: 5 }, ' new', { name: 'Reviewer', date: '2026-01-01T00:00:00Z' });
    const [revision] = session.listRevisions();
    const editor = mount(session, {
      pagedEditorRef: { current: { isWorkerViewer: () => false, getSelectionRange: () => null } as unknown as PagedEditorRef },
    });
    const admit = spyOn(editor.bridge, 'runAfterPendingInput');
    const select = spyOn(editor.bridge, 'select');
    for (const id of ['reviewNext', 'reviewPrevious'] as const) {
      expect(code(await editor.store.execute(id, null))).toBe('executed');
      expect(select).toHaveBeenLastCalledWith(
        { story: revision.range.story, ...revision.range.start },
        { story: revision.range.story, ...revision.range.end }
      );
    }
    expect(admit).toHaveBeenCalledTimes(2);
  });

  test('editor revision decisions remain ordered after pending input', async () => {
    const { session } = await newSession();
    const editor = mount(session);
    const admit = spyOn(editor.bridge, 'runAfterPendingInput');
    const release = editor.holdInput();
    let settled = false;
    const accept = editor.store.execute('reviewAccept', { revisionId: 'revision' });
    const reject = editor.store.execute('reviewReject', null).then((result) => { settled = true; return result; });
    expect(admit).toHaveBeenCalledTimes(2);
    await Promise.resolve();
    expect(settled).toBe(false);
    release();
    expect(code(await accept)).toBe('revision-not-found');
    expect(code(await reject)).toBe('revision-required');
  });

  async function workerViewer(selectedText: Promise<string>) {
    const session = await createYrsSession({ clientId: 950 + sessions.length });
    sessions.push(session);
    const hydrate = mock(async () => () => {});
    const request = mock(() => {});
    const replica = heldReplica(session, hydrate, () => {}, request);
    const readSelectedText = mock(() => selectedText);
    const openFind = mock(() => {});
    const openReplace = mock(() => {});
    const editor = mount(session, {
      experimentalWorkerOpen: true,
      mode: 'viewing',
      pagedEditorRef: { current: {
        isWorkerViewer: () => true,
        getYrsSession: () => session,
        readSelectedText,
      } as unknown as PagedEditorRef },
      findReplace: { openFind, openReplace, state: { isOpen: true } } as never,
    });
    editor.bridge.toolbarSelection = () => null;
    editor.bridge.hasSelection = () => false;
    const admit = mock(async () => { throw new Error('unexpected replica admission'); });
    editor.bridge.runAfterPendingInput = admit;
    return { ...editor, session, replica, hydrate, request, readSelectedText, openFind, openReplace, admit };
  }

  test('worker viewer find opens with worker selected text while the replica stays pending', async () => {
    const editor = await workerViewer(Promise.resolve('Selected text'));
    try {
      const pending = editor.store.execute('find', null);
      expect(pending).toBeInstanceOf(Promise);
      expect(code(await pending)).toBe('opened');
      expect(editor.openFind).toHaveBeenCalledWith('Selected text');
      expect(editor.readSelectedText).toHaveBeenCalledTimes(1);
      expect(editor.admit).not.toHaveBeenCalled();
      expect(editor.request).not.toHaveBeenCalled();
      expect(editor.hydrate).not.toHaveBeenCalled();
      expect(workerOpenReplicaPending(editor.session)).toBe(true);
    } finally {
      editor.replica.cancel();
    }
  });

  test('worker viewer replace is refused without requesting the replica', async () => {
    const editor = await workerViewer(Promise.resolve('Selected text'));
    try {
      expect(code(await editor.store.execute('replace', null))).toBe('viewing-mode');
      expect(editor.openReplace).not.toHaveBeenCalled();
      expect(editor.readSelectedText).not.toHaveBeenCalled();
      expect(editor.admit).not.toHaveBeenCalled();
      expect(editor.request).not.toHaveBeenCalled();
      expect(editor.hydrate).not.toHaveBeenCalled();
      expect(workerOpenReplicaPending(editor.session)).toBe(true);
    } finally {
      editor.replica.cancel();
    }
  });

  test('worker viewer find bounds its selected-text read to 500 ms', async () => {
    const editor = await workerViewer(new Promise(() => {}));
    try {
      expect(code(await editor.store.execute('find', null))).toBe('opened');
      expect(editor.openFind).toHaveBeenCalledWith('');
      expect(editor.admit).not.toHaveBeenCalled();
      expect(editor.request).not.toHaveBeenCalled();
      expect(editor.hydrate).not.toHaveBeenCalled();
    } finally {
      editor.replica.cancel();
    }
  });

  test('worker viewer find opens empty when its selected-text read rejects', async () => {
    const selectedText = Promise.reject(new Error('read failed'));
    void selectedText.catch(() => {});
    const editor = await workerViewer(selectedText);
    try {
      expect(code(await editor.store.execute('find', null))).toBe('opened');
      expect(editor.openFind).toHaveBeenCalledWith('');
      expect(editor.request).not.toHaveBeenCalled();
      expect(editor.hydrate).not.toHaveBeenCalled();
    } finally {
      editor.replica.cancel();
    }
  });

  test('editor find and replace prefill from the synchronous Yrs selection', async () => {
    const { session } = await newSession();
    const openFind = mock(() => {});
    const openReplace = mock(() => {});
    const editor = mount(session, { findReplace: { openFind, openReplace, state: { isOpen: true } } as never });
    expect(code(await editor.store.execute('find', null))).toBe('opened');
    expect(openFind).toHaveBeenCalledWith('Hello');
    expect(code(await editor.store.execute('replace', null))).toBe('opened');
    expect(openReplace).toHaveBeenCalledWith('Hello');
  });

  test('engine refusals fail the command instead of reporting a no-op', async () => {
    const { session } = await newSession();
    console.error = () => {};
    const editor = mount(session);
    editor.bridge.format = () => {
      throw new Error('refused');
    };
    editor.bridge.command = () => {
      throw new Error('refused');
    };
    expect(editor.store.getState('bold').enabled).toBe(true);
    expect(code(await editor.store.execute('bold', null))).toBe('command-failed');
    expect(code(await editor.store.execute('insertPageBreak', null))).toBe('command-failed');
  });

  test('deferred paste refuses a changed version at resume', async () => {
    const { session, paraId } = await newSession();
    const editor = mount(session);
    const pending = editor.hook.result.current.commands.controller.defer('paste', null, 'paste');
    const write = mock(() => ({ ok: true as const, status: 'executed' as const }));
    const release = editor.holdInput();
    const result = pending.complete(write);
    const selection = session.selection();
    session.setParagraphAttr(paraId, 'alignment', 'right');
    expect(session.selection()).toEqual(selection);
    release();
    expect(code(await result)).toBe('target-changed');
    expect(write).not.toHaveBeenCalled();
  });

  test.each(['editor-unavailable', 'document-replaced'] as const)(
    'a deferred paste reports %s before checking the paste target',
    async reason => {
      const { session } = await newSession();
      const editor = mount(session);
      const pending = editor.hook.result.current.commands.controller.defer('paste', null, 'paste');
      if (reason === 'editor-unavailable') editor.bridge.session = () => null;
      else editor.replaceDocument((await newSession('Another document')).session);
      const write = mock(() => ({ ok: true as const, status: 'executed' as const }));
      expect(code(await pending.complete(write))).toBe(reason);
      expect(write).not.toHaveBeenCalled();
    }
  );

  test('a link dialog completes only against the document and selection it opened with', async () => {
    const { session, paraId } = await newSession();
    const editor = mount(session);
    let writes = 0;
    const write = (): DocxCommandResult => {
      writes += 1;
      return { ok: true, status: 'executed' };
    };
    const complete = () => editor.hook.result.current.commands.complete('link', write);

    expect(code(await editor.store.execute('insertLink', null))).toBe('opened');
    expect(editor.opened).toEqual(['link']);
    const release = editor.holdInput();
    const pending = complete();
    session.insertText({ story: 'body', paraId, offset: 0 }, '>> ');
    release();
    expect(code(await pending)).toBe('executed');
    expect(writes).toBe(1);

    session.setSelection(
      { story: 'body', paraId, offset: 9 },
      { story: 'body', paraId, offset: 11 }
    );
    expect(code(await complete())).toBe('target-changed');

    await editor.store.execute('insertLink', null);
    const { session: replacement } = await newSession('Another document');
    editor.replaceDocument(replacement);
    expect(code(await complete())).toBe('document-replaced');
    expect(writes).toBe(1);
  });

  test('each image picker keeps the document and selection it opened with through decoding', async () => {
    const { session, paraId } = await newSession();
    const picks: DocxImageInsert[] = [];
    const editor = mount(session, { pickImage: (insert) => picks.push(insert) });
    const inserted: unknown[] = [];
    editor.bridge.command = (command: unknown) => inserted.push(command) > 0;
    const image = { src: 'data:image/png;base64,', rId: 'rId_img' };

    expect(code(await editor.store.execute('insertImage', null))).toBe('opened');
    session.setSelection({ story: 'body', paraId, offset: 9 });
    await editor.store.execute('insertImage', null);
    expect(code(await picks[0](image))).toBe('target-changed');
    expect(code(await picks[1](image))).toBe('executed');

    await editor.store.execute('insertImage', null);
    const { session: replacement } = await newSession('Another document');
    editor.replaceDocument(replacement);
    await editor.store.execute('insertImage', null);
    expect(picks).toHaveLength(4);
    expect(code(await picks[2](image))).toBe('document-replaced');
    expect(code(await picks[3](image))).toBe('executed');
    expect(inserted).toHaveLength(2);
  });

  test('a shape reports what the engine refuses', async () => {
    const { session } = await newSession();
    const editor = mount(session);
    const commands: unknown[] = [];
    editor.bridge.command = (command: unknown) => commands.push(command) > 0;
    const shape = { preset: 'rect', width: 914400, height: 457200 } as const;
    expect(code(await editor.store.execute('insertShape', shape))).toBe('executed');
    expect(code(await editor.store.execute('setShape', { id: '4', width: 9525 }))).toBe('executed');
    expect(commands).toEqual([{ type: 'insertShape', shape }, { type: 'setShape', id: '4', change: { width: 9525 } }]);
    const message = 'invalid shape: wrap needs a position';
    editor.bridge.command = () => { throw message; };
    expect(await editor.store.execute('insertShape', shape)).toEqual({ ok: false, failure: { code: 'invalid-arguments', message } });
    expect(await editor.store.execute('setShape', { wrap: 'square' })).toEqual({ ok: false, failure: { code: 'invalid-arguments', message } });
    editor.bridge.command = () => { throw Object.assign(new Error('locked'), { code: 'locked-target' }); };
    expect(code(await editor.store.execute('insertShape', shape))).toBe('noop');
    expect(code(await editor.store.execute('setShape', { id: '4', width: 9525 }))).toBe('noop');
  });

  test('an equation reports what the engine refuses', async () => {
    const { session } = await newSession();
    const editor = mount(session);
    const commands: unknown[] = [];
    editor.bridge.command = (command: unknown) => commands.push(command) > 0;
    const args = { omml: '<m:oMath/>' };
    expect(code(await editor.store.execute('insertEquation', args))).toBe('executed');
    expect(commands).toEqual([{ type: 'insertEquation', ...args }]);
    const message = 'invalid equation: m:oMath is empty';
    editor.bridge.command = () => { throw message; };
    expect(await editor.store.execute('insertEquation', args)).toEqual({ ok: false, failure: { code: 'invalid-arguments', message } });
    editor.bridge.command = () => { throw Object.assign(new Error('locked'), { code: 'locked-target' }); };
    expect(code(await editor.store.execute('insertEquation', args))).toBe('noop');
  });

  test('replace finds its target again after preceding input and refuses a moved one', async () => {
    const { session, paraId } = await newSession('foo bar foo');
    const editor = mount(session);
    await editor.store.execute('find', null);
    const { find } = editor.hook.result.current;
    act(() => {
      find.handleFind('foo', { matchCase: false, matchWholeWord: false });
    });
    const release = editor.holdInput();
    let replaced: Promise<boolean> | undefined;
    act(() => {
      replaced = find.handleReplace('baz');
    });
    session.insertText({ story: 'body', paraId, offset: 0 }, 'X');
    release();
    expect(await replaced!).toBe(true);
    expect(session.paragraphs('body')[0].text).toBe('Xbaz bar foo');

    session.setSelection(
      { story: 'body', paraId, offset: 5 },
      { story: 'body', paraId, offset: 8 }
    );
    expect(await find.handleReplace('qux')).toBe(false);
    expect(session.paragraphs('body')[0].text).toBe('Xbaz bar foo');

    expect(
      await find.handleReplaceAll('foo', 'qux', { matchCase: false, matchWholeWord: false })
    ).toBe(1);
    expect(session.paragraphs('body')[0].text).toBe('Xbaz bar qux');
  });

  for (const held of [true, false]) {
    test(`viewer print skips peer admission with ${held ? 'a held document' : 'a loaded replica'}`, async () => {
      const { session } = await newSession();
      const hydrate = mock(async () => () => {});
      const request = mock(() => {});
      const replica = held
        ? heldReplica(session, hydrate, () => {}, request)
        : deferWorkerOpenReplica(session, hydrate, () => {}, () => {});
      if (!held) {
        const loaded = replica as ReturnType<typeof deferWorkerOpenReplica>;
        loaded.start();
        await loaded.ready;
      }
      const helpers = [
        spyOn(workerOpenReplica, 'requestWorkerOpenReplica'),
        spyOn(workerOpenReplica, 'awaitWorkerOpenReplica'),
        spyOn(workerOpenReplica, 'ensureWorkerOpenReplica'),
      ];
      const displayList = { pages: [] } as unknown as DisplayList;
      const prepare = mock(async (_list: DisplayList) => {});
      const print = mock(() => true);
      const cancel = mock(() => {});
      const editor = mount(session, {
        mode: 'viewing', viewerSession: true, experimentalWorkerOpen: true,
        reservePrint: () => ({ prepare, print, cancel }),
        renderedDisplayList: async () => displayList,
      });
      const admit = spyOn(editor.bridge, 'runAfterPendingInput').mockImplementation(() => new Promise<never>(() => {}));
      const printing = editor.store.execute('print', null);
      expect(admit).not.toHaveBeenCalled();
      expect(code(await printing)).toBe('executed');
      expect(prepare).toHaveBeenCalledWith(displayList);
      expect(print).toHaveBeenCalledTimes(1);
      expect(cancel).not.toHaveBeenCalled();
      expect(replica.started).toBe(!held);
      expect(request).not.toHaveBeenCalled();
      expect(hydrate).toHaveBeenCalledTimes(held ? 0 : 1);
      for (const helper of helpers) expect(helper).not.toHaveBeenCalled();
    });
  }

  test('print reserves its window at once and prints only after input and rendering settle', async () => {
    const { session } = await newSession();
    const events: string[] = [];
    let rendered!: (displayList: DisplayList) => void;
    const displayList = { pages: [] } as unknown as DisplayList;
    const job: DocxPrintJob = {
      prepare: async (list) => {
        events.push(list === displayList ? 'prepared' : 'wrong list');
      },
      print: () => {
        events.push('printed');
        return true;
      },
      cancel: () => events.push('cancelled'),
    };
    const editor = mount(session, {
      reservePrint: () => {
        events.push('reserved');
        return job;
      },
      renderedDisplayList: () => {
        events.push('rendering');
        return new Promise<DisplayList>((resolve) => {
          rendered = resolve;
        });
      },
    });
    const release = editor.holdInput();
    const printing = editor.store.execute('print', null);
    expect(events).toEqual(['reserved']);
    release();
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(events).toEqual(['reserved', 'rendering']);
    rendered(displayList);
    expect(code(await printing)).toBe('executed');
    expect(events).toEqual(['reserved', 'rendering', 'prepared', 'printed']);
  });

  test('print closes its window instead of printing a document replaced while its pages render', async () => {
    const { session } = await newSession();
    const { session: replacement } = await newSession('Another document');
    const events: string[] = [];
    let prepared!: () => void;
    const editor = mount(session, {
      reservePrint: () => ({
        prepare: () => {
          events.push('preparing');
          return new Promise<void>((resolve) => {
            prepared = resolve;
          });
        },
        print: () => {
          events.push('printed');
          return true;
        },
        cancel: () => events.push('cancelled'),
      }),
      renderedDisplayList: async () => ({ pages: [] }) as unknown as DisplayList,
    });
    const printing = editor.store.execute('print', null);
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(events).toEqual(['preparing']);
    editor.replaceDocument(replacement);
    prepared();
    expect(code(await printing)).toBe('document-replaced');
    expect(events).toEqual(['preparing', 'cancelled']);
  });

  test('print reports rendering and input failures and closes its window', async () => {
    const { session } = await newSession();
    console.error = () => {};
    const events: string[] = [];
    const editor = mount(session, {
      reservePrint: () => ({
        prepare: async () => {},
        print: () => true,
        cancel: () => events.push('cancelled'),
      }),
      renderedDisplayList: () => Promise.reject(new Error('The document did not finish rendering')),
    });
    expect(code(await editor.store.execute('print', null))).toBe('command-failed');
    expect(events).toEqual(['cancelled']);

    editor.bridge.runAfterPendingInput = () =>
      Promise.reject(new DocxCommandAdmissionError('input-failed'));
    expect(code(await editor.store.execute('print', null))).toBe('input-failed');
    expect(events).toEqual(['cancelled', 'cancelled']);
  });

  test('accepts and rejects header and footer revisions by id', async () => {
    const { session } = await newSession();
    const header = session.createStory('hf:rId7', 'Header');
    const footer = session.createStory('hf:rId8', 'Footer');
    const author = { name: 'Reviewer', date: '2026-01-01T00:00:00Z' };
    session.insertText({ story: 'hf:rId7', paraId: header.paraId, offset: 6 }, ' new', author);
    session.insertText({ story: 'hf:rId8', paraId: footer.paraId, offset: 6 }, ' old', author);
    const [inHeader, inFooter] = session.listRevisions();
    const editor = mount(session);
    expect(editor.store.getState('reviewNext').enabled).toBe(false);
    expect(editor.store.getState('reviewAccept', { revisionId: inHeader.revisionId }).enabled).toBe(
      true
    );

    expect(
      code(await editor.store.execute('reviewAccept', { revisionId: inHeader.revisionId }))
    ).toBe('executed');
    expect(
      code(await editor.store.execute('reviewReject', { revisionId: inFooter.revisionId }))
    ).toBe('executed');
    expect(session.listRevisions()).toEqual([]);
    expect(session.paragraphs('hf:rId7')[0].text).toBe('Header new');
    expect(session.paragraphs('hf:rId8')[0].text).toBe('Footer');
    const gone = await editor.store.execute('reviewAccept', { revisionId: inHeader.revisionId });
    expect(code(gone)).toBe('revision-not-found');
  });

  test('accepting everything by id goes on with a change of the file that is listed once the one around it is accepted', async () => {
    const { session } = await newSession();
    const revision = (revisionId: string) => ({ revisionId, kind: 'pPrDel', story: 'body' }) as unknown as ReturnType<YrsSession['listRevisions']>[number];
    let listed = [revision('7')];
    spyOn(session, 'listRevisions').mockImplementation(() => listed);
    const accept = spyOn(session, 'acceptChange').mockImplementation(((target: { revisionId: string }) => {
      listed = (target.revisionId === '7' ? ['8', '77:1'] : ['77:1']).map(revision);
      return { revisionIds: [target.revisionId] };
    }) as never);
    await mount(session).hook.result.current.commands.acceptReviewChanges([7]);
    expect(accept.mock.calls.map(([target]) => target)).toEqual([{ revisionId: '7' }, { revisionId: '8' }]);
  });
});

describe('editor command bridge', () => {
  test('viewer admission drains viewer input without replica waits or pending-replica state', async () => {
    const { session } = await newSession();
    const release = mock(() => { throw new Error('unexpected viewer release'); });
    holdWorkerOpenDocument(session, release);
    let drained!: () => void;
    const pending = new Promise<void>((resolve) => { drained = resolve; });
    let inputPending = true;
    const input = {
      hasPendingInput: () => inputPending,
      runAfterPendingInput: mock(async (operation: () => unknown) => {
        await pending;
        inputPending = false;
        return operation();
      }),
    };
    const helpers = [
      spyOn(workerOpenReplica, 'requestWorkerOpenReplica'),
      spyOn(workerOpenReplica, 'awaitWorkerOpenReplica'),
      spyOn(workerOpenReplica, 'ensureWorkerOpenReplica'),
    ];
    const bridgeRef: { current: PagedEditorCommandBridge | null } = { current: null };
    const bump = mock(() => {});
    renderHook(() => usePagedEditorCommandBridge({
      bridgeRef, viewerSession: true, experimentalWorkerOpen: true, bumpInputEpoch: bump,
      yrsInputRef: { current: input as unknown as YrsInputRef }, session, rootStory: 'body',
      inputPositionMap: () => null, latestSelectionRef: { current: null }, listenersRef: { current: new Set() },
      getPositionProjection: () => null, displayPositionToLoc: () => null,
      format: () => false, command: () => false, syncYrsInputState: () => true,
      yrsLocToDisplayPosition: () => null, scrollToPositionImpl: () => {},
    }));
    const operation = mock(() => 42);
    expect(bridgeRef.current!.hasPendingInput()).toBe(true);
    const admitted = bridgeRef.current!.runAfterPendingInput(operation);
    expect(operation).not.toHaveBeenCalled();
    drained();
    expect(await admitted).toBe(42);
    expect(bridgeRef.current!.hasPendingInput()).toBe(false);
    expect(input.runAfterPendingInput).toHaveBeenCalledTimes(1);
    expect(bump).not.toHaveBeenCalled();
    expect(release).not.toHaveBeenCalled();
    for (const helper of helpers) expect(helper).not.toHaveBeenCalled();
  });

  test('an image handle follows its own image among images sharing a relationship id', async () => {
    const { session, paraId } = await newSession('ABCDE');
    const image = { src: 'data:image/png;base64,', rId: 'rIdShared' };
    session.insertImage({ story: 'body', paraId, offset: 2 }, image);
    session.insertImage({ story: 'body', paraId, offset: 1 }, image);
    const projection = () => createYrsPositionProjection(session, 'body');
    const toLoc = (position: number) => {
      const target = projection()!.targetAt(position);
      const map = createYrsInputPositionMap(target.story, session.paragraphSpans(target.story));
      return displayPositionToYrsLoc(map, target.displayPosition);
    };
    const bridgeRef: { current: PagedEditorCommandBridge | null } = { current: null };
    renderHook(() =>
      usePagedEditorCommandBridge({
        bridgeRef,
        yrsInputRef: { current: null },
        session,
        rootStory: 'body',
        inputPositionMap: () => null,
        latestSelectionRef: { current: null },
        listenersRef: { current: new Set() },
        getPositionProjection: projection,
        displayPositionToLoc: toLoc,
        format: () => false,
        command: () => false,
        syncYrsInputState: () => true,
        yrsLocToDisplayPosition: (loc) => projection()?.positionForLoc(loc) ?? null,
        scrollToPositionImpl: () => {},
      })
    );
    const bridge = bridgeRef.current!;
    const second = bridge.imageHandle(4)!;
    session.insertText({ story: 'body', paraId, offset: 0 }, '>> ');
    const pos = bridge.imagePosition(second)!;
    expect(pos).toBe(7);
    const colleague = await createYrsSession({ clientId: 4711 });
    try {
      colleague.loadState(session.encodeState());
      colleague.insertText({ story: 'body', paraId, offset: 7 }, 'XY');
      session.applyUpdate(colleague.encodeStateAsUpdate(session.encodeStateVector()));
    } finally { colleague.destroy(); }
    expect(bridge.imagePosition(second)).toBe(7);

    session.setImageGeometryAt(toLoc(pos)!, {
      widthEmu: 1,
      heightEmu: 1,
      other: { alt: 'second' },
    });
    const alts = session
      .storySegments('body')
      .flatMap((segment) => (segment.kind === 'embed' ? [segment.payload.alt ?? null] : []));
    expect(alts).toEqual([null, 'second']);

    const removed = { story: 'body', start: { paraId, offset: 6 }, end: { paraId, offset: 7 } };
    session.deleteRange(removed);
    expect(bridge.imagePosition(second)).toBeNull();
  });
});

test('viewer sidebar commands stay available without document reads', async () => {
  const { session } = await newSession();
  const reads = [
    spyOn(session, 'selection'), spyOn(session, 'paragraphs'),
    spyOn(session, 'listRevisions'), spyOn(session, 'version'),
    spyOn(session, 'canUndo'), spyOn(session, 'canRedo'),
  ];
  let opened = false;
  try {
    const editor = mount(session, {
      viewerSession: true, readOnly: true, mode: 'viewing',
      setShowCommentsSidebar: (next) => { opened = typeof next === 'function' ? next(opened) : next; },
    });
    expect(editor.store.getState('commentsSidebar').enabled).toBe(true);
    await act(async () => {
      expect(code(await editor.store.execute('commentsSidebar', null))).toBe('executed');
    });
    expect(opened).toBe(true);
    for (const read of reads) expect(read).not.toHaveBeenCalled();
  } finally {
    for (const read of reads) read.mockRestore();
  }
});
