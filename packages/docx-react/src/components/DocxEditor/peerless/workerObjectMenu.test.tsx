import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { en } from '@betteroffice/docx-i18n';
import type { DocxCommandPayload, DocxWorkerEditSession } from '@betteroffice/docx/worker';
import type { DocxClipboardFragment } from '@betteroffice/docx/yrs';
import type { CommandTicket, TicketOutcome } from '../../../../../../shared/office-session/commands/types';
import * as clipboardHtml from '../internals/clipboardHtml';
import type { PeerlessEchoIntent } from './echoPainter';
import { createInputAdmission } from './inputAdmission';
import * as inputEvents from './inputEvents';
import { PeerlessInput } from './PeerlessInput';
import { createPeerlessViewStore } from './viewStore';
import { useWorkerContextMenu } from './useWorkerContextMenu';
import { loadMenuList } from '../../../../../../shared/react-toolbar/menuListLoader';

await loadMenuList();

const translate = (key: string) => {
  const value = key.split('.').reduce<unknown>((node, part) => (node as Record<string, unknown> | undefined)?.[part], en);
  return typeof value === 'string' ? value : key;
};

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, fireEvent } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { await new Promise(resolve => setTimeout(resolve, 10)); if (ownsDom) GlobalRegistrator.unregister(); });

test('image context resize targets the clicked physical handle rather than the previous caret', async () => {
  const surface = document.createElement('div');
  surface.className = 'paged-editor__page';
  surface.dataset.pageIndex = '0';
  surface.getBoundingClientRect = () => ({ left: 0, top: 0, width: 200, height: 200 } as DOMRect);
  document.body.appendChild(surface);
  const snapshot = { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1,
    workerSelection: null, geometry: { frameEpoch: 2, layoutRevision: 3, documentVersion: 'native',
      pages: [{ page: { pageId: 'p', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 200, height: 200 } }],
      objects: { version: 'native', frameEpoch: 2, layoutRevision: 3, objects: [
        { kind: 'image', handle: 'first', story: 'body', rects: [{ pageIndex: 0, x: 0, y: 0, width: 40, height: 20 }] },
        { kind: 'image', handle: 'second', story: 'body', rects: [{ pageIndex: 0, x: 60, y: 0, width: 40, height: 20 }] },
      ] } } };
  const submit = mock(async (_intent: unknown) => ({ ok: true }));
  const binding = { viewStore: { getSnapshot: () => snapshot } };
  let menu!: ReturnType<typeof useWorkerContextMenu>;
  function Host() {
    menu = useWorkerContextMenu({ binding: () => binding,
      environment: () => ({ readOnly: false, mode: 'editing', translate }),
      commands: { getState: () => ({ enabled: false }), getDescriptor: () => ({ shortcuts: [] }) }, clipboard: async () => {}, submit,
    } as unknown as Parameters<typeof useWorkerContextMenu>[0]);
    return menu.element;
  }
  const view = render(<Host />);
  await act(async () => { menu.open({ target: surface, clientX: 80, clientY: 10, preventDefault() {}, stopPropagation() {} } as never); });
  fireEvent.click(view.getByRole('menuitem', { name: 'Resize image' }));
  const dialog = view.getByRole('dialog', { name: 'Resize image' });
  fireEvent.change(view.getByLabelText('Width (px)'), { target: { value: '80' } });
  fireEvent.change(view.getByLabelText('Height (px)'), { target: { value: '40' } });
  await act(async () => { fireEvent.click(dialog.querySelector('button[type=submit]')!); });
  expect(submit.mock.calls[0]![0]).toEqual({ kind: 'resizeObject', payload: { handle: 'second', expectVersion: 'native', widthEmu: 762000, heightEmu: 381000 } });
  surface.remove();
});

describe('update page numbers in the context menu', () => {
  const NAME = 'Update page numbers';
  const caret = { story: 'body', paraId: 'caret', offset: 0 };
  const open = async (over: { surface?: HTMLElement; mode?: string; inside?: string; result?: unknown } = {}) => {
    const snapshot = { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1,
      workerSelection: { anchor: caret, focus: caret }, editState: { tableContext: null }, geometry: { frameEpoch: 2, layoutRevision: 3,
        documentVersion: 'native', pages: [{ page: { pageId: '7', pageIndex: 0 }, bounds: { x: 0, y: 0, width: 400, height: 400 } }] } };
    const current = { snapshot };
    const binding = { viewStore: { getSnapshot: () => current.snapshot } };
    const read = mock(async (request: { kind: string; paraId?: string }) => request.kind === 'pointPosition'
      ? { target: { kind: 'range', story: 'body', start: { paraId: 'pointed', offset: 1 } } } : request.paraId === (over.inside ?? 'pointed'));
    const updatePageNumbers = mock(async () => over.result ?? { ok: true, changed: 1 });
    const onError = mock((_error: Error) => {});
    let menu!: ReturnType<typeof useWorkerContextMenu>;
    function Host() {
      menu = useWorkerContextMenu({ binding: () => binding, environment: () => ({ readOnly: false, mode: over.mode ?? 'editing', translate }),
        commands: { getState: () => ({ enabled: true }), getDescriptor: () => ({ shortcuts: [] }) }, clipboard: async () => {},
        read, updatePageNumbers, onError,
      } as unknown as Parameters<typeof useWorkerContextMenu>[0]);
      return menu.element;
    }
    const view = render(<Host />);
    const target = over.surface ?? document.createElement('div');
    await act(async () => { menu.open({ target, clientX: 50, clientY: 10, preventDefault() {}, stopPropagation() {} } as never); });
    return { view, read, updatePageNumbers, onError, current };
  };
  const page = () => {
    const surface = document.createElement('div');
    surface.className = 'paged-editor__page';
    surface.dataset.pageIndex = '0';
    surface.getBoundingClientRect = () => ({ left: 0, top: 0, width: 200, height: 200 } as DOMRect);
    return surface;
  };

  test('asks about the paragraph under the pointer, not the one with the caret', async () => {
    const { view, read, updatePageNumbers } = await open({ surface: page() });
    expect(read.mock.calls.map(([request]) => request)).toMatchObject([
      { kind: 'pointPosition', expectVersion: 'native', nativePoint: { page: { pageId: '7' }, x: 100, y: 20, frameEpoch: 2, layoutRevision: 3 } },
      { kind: 'isInContents', story: 'body', paraId: 'pointed' },
    ]);
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: NAME })); });
    expect(updatePageNumbers).toHaveBeenCalledTimes(1);
  });

  test('asks about the caret when the menu opens away from a page', async () => {
    const { view, read } = await open({ inside: 'caret' });
    expect(read.mock.calls.map(([request]) => request)).toEqual([{ kind: 'isInContents', story: 'body', paraId: 'caret' }] as never);
    expect(view.queryByRole('menuitem', { name: NAME })).not.toBeNull();
  });

  test('is absent outside a table of contents and while suggesting or viewing', async () => {
    expect((await open({ surface: page(), inside: 'other' })).view.queryByRole('menuitem', { name: NAME })).toBeNull();
    cleanup();
    for (const mode of ['suggesting', 'viewing']) {
      const { view, read } = await open({ surface: page(), mode });
      expect(view.queryByRole('menuitem', { name: NAME })).toBeNull();
      expect(read).not.toHaveBeenCalled();
      cleanup();
    }
  });

  test('still updates after another person edited while the menu was open', async () => {
    const { view, updatePageNumbers, onError, current } = await open({ surface: page() });
    current.snapshot = { ...current.snapshot, version: 2 };
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: NAME })); });
    expect(updatePageNumbers).toHaveBeenCalledTimes(1);
    expect(onError).not.toHaveBeenCalled();
  });

  test('reports a refusal', async () => {
    const { view, onError } = await open({ surface: page(), result: { ok: false, reason: 'unsettled' } });
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: NAME })); });
    expect(onError.mock.calls[0]![0].message).toBe('Page numbers were not updated: unsettled');
  });
});

test.each(['edited', 'replaced', 'readOnly'] as const)('object dialog refuses a target after it becomes %s', async reason => {
  const surface = document.createElement('div');
  surface.className = 'paged-editor__page';
  surface.dataset.pageIndex = '0';
  surface.getBoundingClientRect = () => ({ left: 0, top: 0, width: 400, height: 400 } as DOMRect);
  document.body.appendChild(surface);
  const snapshot = { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1,
    workerSelection: null, geometry: { frameEpoch: 2, layoutRevision: 3, documentVersion: 'native',
      pages: [{ page: { pageId: 'p', pageIndex: 0 }, bounds: { width: 200, height: 200 } }],
      objects: { version: 'native', frameEpoch: 2, layoutRevision: 3, objects: [
        { kind: 'image', handle: 'image', rects: [{ pageIndex: 0, x: 60, y: 0, width: 40, height: 20 }] },
      ] } } };
  let binding = { viewStore: { getSnapshot: () => snapshot } };
  let readOnly = false;
  const submit = mock(async (_intent: unknown) => ({ ok: true }));
  const onError = mock((_error: Error) => {});
  let menu!: ReturnType<typeof useWorkerContextMenu>;
  function Host() {
    menu = useWorkerContextMenu({ binding: () => binding,
      environment: () => ({ readOnly, mode: 'editing', translate }),
      commands: { getState: () => ({ enabled: false }), getDescriptor: () => ({ shortcuts: [] }) }, clipboard: async () => {}, submit, onError,
    } as unknown as Parameters<typeof useWorkerContextMenu>[0]);
    return menu.element;
  }
  const view = render(<Host />);
  await act(async () => { menu.open({ target: surface, clientX: 160, clientY: 20, preventDefault() {}, stopPropagation() {} } as never); });
  fireEvent.click(view.getByRole('menuitem', { name: 'Resize image' }));
  if (reason === 'edited') snapshot.version += 1;
  else if (reason === 'replaced') binding = { viewStore: binding.viewStore };
  else readOnly = true;
  const dialog = view.getByRole('dialog', { name: 'Resize image' });
  await act(async () => { fireEvent.click(dialog.querySelector('button[type=submit]')!); });
  expect(submit).not.toHaveBeenCalled();
  expect(onError).toHaveBeenCalledTimes(1);
  expect(view.getByRole('dialog', { name: 'Resize image' })).toBeDefined();
  surface.remove();
});

const range = (story: string, from: number, to: number, sticky: number) => ({
  anchor: { story, paraId: `${story}:p0`, offset: from, sticky: new Uint8Array([0, sticky, from]) },
  focus: { story, paraId: `${story}:p0`, offset: to, sticky: new Uint8Array([0, sticky, to]) },
});
const inTable = (tableIndex: number, rowIndex: number) => ({ tableContext: { story: 'body', tableIndex, rowIndex, columnIndex: 0,
  rowCount: 2, columnCount: 2, hasMultiCellSelection: false, canSplitCell: false } });

async function clickAfterRepublish(label: string, republish: (snapshot: Record<string, unknown>) => void) {
  const snapshot: Record<string, unknown> = { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1,
    workerSelection: range('body:t0:r0c0', 0, 2, 1), editState: inTable(0, 0), geometry: null };
  const submit = mock((_command: unknown) => {});
  const execute = mock(async (..._args: unknown[]) => ({ ok: true }));
  const clipboard = mock(async (_cut: boolean) => {});
  const onError = mock((_error: Error) => {});
  const binding = { viewStore: { getSnapshot: () => snapshot }, commands: { submit } };
  let menu!: ReturnType<typeof useWorkerContextMenu>;
  function Host() {
    menu = useWorkerContextMenu({ binding: () => binding,
      environment: () => ({ readOnly: false, mode: 'editing', translate: (key: string) => key }),
      commands: { getState: () => ({ enabled: true }), getDescriptor: () => ({ shortcuts: [] }), execute }, clipboard, onError,
    } as unknown as Parameters<typeof useWorkerContextMenu>[0]);
    return menu.element;
  }
  const view = render(<Host />);
  await act(async () => { menu.open({ target: document.body, clientX: 0, clientY: 0, preventDefault() {}, stopPropagation() {} } as never); });
  republish(snapshot);
  await act(async () => { fireEvent.click(view.getByRole('menuitem', { name: label })); });
  return { submit, execute, clipboard, onError };
}

test('context menu acts after a version bump and a sticky-only selection republish', async () => {
  const table = await clickAfterRepublish('table.selectTable', snapshot => Object.assign(snapshot,
    { version: 2, workerSelection: range('body:t0:r1c0', 0, 2, 9), editState: inTable(0, 1) }));
  expect(table.onError).not.toHaveBeenCalled();
  expect(table.execute).toHaveBeenCalledWith('tableAction', 'selectTable');
  const copied = await clickAfterRepublish('contextMenu.copy', snapshot => Object.assign(snapshot,
    { version: 2, workerSelection: range('body:t0:r0c0', 0, 2, 9) }));
  expect(copied.onError).not.toHaveBeenCalled();
  expect(copied.clipboard).toHaveBeenCalledWith(false);
  const cleared = await clickAfterRepublish('contextMenu.delete', snapshot => Object.assign(snapshot,
    { workerSelection: range('body:t0:r0c0', 0, 2, 9) }));
  expect(cleared.onError).not.toHaveBeenCalled();
  expect(cleared.submit.mock.calls[0]![0]).toEqual({ kind: 'replaceSelection',
    payload: { text: '', selection: range('body:t0:r0c0', 0, 2, 1) } });
});

test.each(['cut', 'copy'] as const)('context menu %s uses the clipboard adapter for the opened range', async action => {
  const result = await clickAfterRepublish(`contextMenu.${action}`, snapshot => Object.assign(snapshot,
    { workerSelection: range('body:t0:r0c0', 0, 2, 9) }));
  expect(result.clipboard).toHaveBeenCalledWith(action === 'cut');
  expect(result.onError).not.toHaveBeenCalled();
});

test.each([
  ['cut, after a document edit', 'contextMenu.cut', { version: 2 }],
  ['cut, another range', 'contextMenu.cut', { workerSelection: range('body:t0:r0c0', 0, 1, 1) }],
  ['copy, another range', 'contextMenu.copy', { workerSelection: range('body:t0:r0c0', 0, 1, 1) }],
  ['copy, reopened session', 'contextMenu.copy', { identity: { session: 's', incarnation: 2, epoch: 1 } }],
  ['select table, caret in another table', 'table.selectTable', { editState: inTable(1, 0), workerSelection: range('body:t1:r0c0', 0, 2, 1) }],
  ['delete row, caret in another row', 'table.deleteRow', { editState: inTable(0, 1), workerSelection: range('body:t0:r1c0', 0, 2, 1) }],
  ['delete table, after a document edit', 'table.deleteTable', { version: 2 }],
  ['delete, after a document edit', 'contextMenu.delete', { version: 2 }],
  ['delete, another range', 'contextMenu.delete', { workerSelection: range('body:t0:r0c0', 0, 1, 1) }],
  ['delete, reopened session', 'contextMenu.delete', { identity: { session: 's', incarnation: 1, epoch: 2 } }],
] as const)('context menu refuses a changed target: %s', async (_case, label, change) => {
  const result = await clickAfterRepublish(label, snapshot => Object.assign(snapshot, change));
  expect(result.execute).not.toHaveBeenCalled();
  expect(result.submit).not.toHaveBeenCalled();
  expect(result.clipboard).not.toHaveBeenCalled();
  expect(result.onError).toHaveBeenCalledWith(expect.objectContaining({ message: 'Context menu target changed' }));
});

describe('worker context paste', () => {
  const restore: Array<() => void> = [];
  afterEach(() => { for (const reset of restore.splice(0)) reset(); });

  function mountMenu() {
    const pending = Promise.withResolvers<string>();
    const read = spyOn(navigator.clipboard, 'readText').mockReturnValue(pending.promise);
    const fragment = spyOn(clipboardHtml, 'readClipboardFragment').mockResolvedValue(null);
    restore.push(() => read.mockRestore(), () => fragment.mockRestore());
    const identity = { session: 's', incarnation: 1, epoch: 1 };
    let text = 'abc';
    let offset = 1;
    const caret = () => range('body', offset, offset, 1);
    const viewStore = createPeerlessViewStore({ identity, version: 0, throughSeq: 0, presentedThroughSeq: 0,
      workerSelection: caret(), anchors: null, editState: undefined, geometry: null });
    const submitted: Array<{ kind: string; payload: DocxCommandPayload; after?: CommandTicket; ticket: CommandTicket;
      resolve(outcome: TicketOutcome): void }> = [];
    const session: DocxWorkerEditSession<PeerlessEchoIntent> = {
      backend: 'worker',
      state: { epoch: 1, version: 0, throughSeq: 0, presentedThroughSeq: 0, selection: caret(), editState: undefined },
      submit(kind, payload, options) {
        const seq = submitted.length + 1;
        const ack = Promise.withResolvers<TicketOutcome>();
        const ticket: CommandTicket = { id: seq, seq, ack: ack.promise, presented: Promise.resolve('presented') };
        submitted.push({ kind, payload, after: options?.after, ticket, resolve: ack.resolve });
        return ticket;
      },
      subscribe: () => () => {}, whenPresented: async () => 'presented', flush: async () => {}, dispose: async () => {},
    };
    const admission = createInputAdmission({ session, viewStore,
      echoPainter: { disable() {}, preview: () => undefined } as never });
    let binding = { viewStore, admission };
    const env = { readOnly: false, mode: 'editing', translate };
    let connected = true;
    const recordPaste = mock(() => {});
    const onPaste = mock(() => {});
    const onPasteRefused = mock(() => {});
    const onError = mock((_error: Error) => {});
    let menu!: ReturnType<typeof useWorkerContextMenu>;
    function Host() {
      menu = useWorkerContextMenu({ binding: () => connected ? binding : null, environment: () => env,
        commands: { getState: () => ({ enabled: true }), getDescriptor: () => ({ shortcuts: [] }) },
        clipboard: async () => {}, recordPaste, onPaste, onPasteRefused, onError,
      } as unknown as Parameters<typeof useWorkerContextMenu>[0]);
      return <div onContextMenu={menu.open}><PeerlessInput admission={admission} viewStore={viewStore} />{menu.element}</div>;
    }
    const view = render(<Host />);
    const input = view.getByRole('textbox');
    const open = () => fireEvent.contextMenu(input);
    const click = (name = 'Paste as Plain Text') => fireEvent.click(view.getByRole('menuitem', { name }));
    const publish = () => {
      session.state.selection = caret();
      viewStore.acceptWorkerState(identity, session.state);
    };
    const answer = async (status: 'applied' | 'refused' = 'applied') => {
      await act(async () => {
        while (session.state.throughSeq < submitted.length) {
          const { kind, payload, resolve } = submitted[session.state.throughSeq]!;
          session.state.throughSeq++;
          if (status === 'applied') {
            if (kind === 'navigate') offset += 'direction' in payload && payload.direction === 'forward' ? 1 : -1;
            else {
              const inserted = 'text' in payload ? payload.text : 'fragment' in payload ? payload.fragment.paragraphs[0]!.text : '';
              const at = 'selection' in payload ? payload.selection?.focus.offset ?? offset : offset;
              text = text.slice(0, at) + inserted + text.slice(at);
              offset = at + inserted.length;
              session.state.version++;
            }
          }
          publish();
          resolve({ status, seq: session.state.throughSeq });
        }
      });
      return text;
    };
    return { input, open, click, view, read, fragment, pending, submitted, answer, admission, env, onError, onPasteRefused, onPaste,
      recordPaste, snapshot: viewStore.getSnapshot, disconnect() { connected = false; },
      replaceBinding() { binding = { viewStore, admission }; },
      type(data: string) {
        fireEvent(input, new InputEvent('beforeinput', { bubbles: true, cancelable: true, inputType: 'insertText', data }));
      },
      peerInsert(prefix: string) {
        text = prefix + text;
        offset += prefix.length;
        session.state.version++;
        session.state.selectionCause = 'remote';
        act(publish);
      },
      shortcut: () => menu.input('pasteAsPlainText', pending.promise),
    };
  }

  test('right-click paste reads formatted content first and falls back to plain text', async () => {
    const h = mountMenu();
    const formatted = Promise.withResolvers<null>();
    h.fragment.mockReturnValueOnce(formatted.promise);
    h.open();
    expect(h.fragment).not.toHaveBeenCalled();
    h.click('Paste');
    expect(h.fragment).toHaveBeenCalledWith({ formatted: true });
    expect(h.read).not.toHaveBeenCalled();
    await act(async () => formatted.resolve(null));
    expect(h.read).toHaveBeenCalledTimes(1);
    await act(async () => h.pending.resolve('X'));
    expect(h.submitted[0]!.payload).toEqual({ text: 'X' });
    expect(await h.answer()).toBe('aXbc');
    expect(h.onPaste).toHaveBeenCalledTimes(1);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    expect(h.onError).not.toHaveBeenCalled();
  });

  test.each(['before', 'during', 'after'] as const)('ArrowRight acknowledged %s the clipboard read moves the paste caret', async timing => {
    const h = mountMenu();
    fireEvent.keyDown(h.input, { key: 'ArrowRight' });
    fireEvent.keyUp(h.input, { key: 'ArrowRight' });
    expect(h.submitted.map(entry => entry.kind)).toEqual(['navigate']);
    h.open();
    if (timing === 'before') await h.answer();
    h.click();
    expect(h.read).toHaveBeenCalledTimes(1);
    if (timing === 'during') await h.answer();
    await act(async () => h.pending.resolve('X'));
    expect(h.submitted.map(entry => entry.kind)).toEqual(['navigate', 'replaceSelection']);
    if (timing === 'after') expect(h.submitted[1]!.after).toBe(h.submitted[0]!.ticket);
    expect(await h.answer()).toBe('abXc');
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    expect(h.onError).not.toHaveBeenCalled();
  });

  test('typing admitted before the menu click precedes the paste', async () => {
    const h = mountMenu();
    h.open();
    h.type('1');
    expect(h.submitted[0]!.kind).toBe('insertText');
    h.click();
    await act(async () => h.pending.resolve('X'));
    expect(h.submitted[1]!.after).toBe(h.submitted[0]!.ticket);
    expect(await h.answer()).toBe('a1Xbc');
  });

  test('a pending read lets each key through immediately and the paste follows the last key', async () => {
    const h = mountMenu();
    h.open();
    h.click();
    expect(h.read).toHaveBeenCalledTimes(1);
    h.type('1');
    expect(h.submitted.map(entry => entry.kind)).toEqual(['insertText']);
    expect(await h.answer()).toBe('a1bc');
    h.type('2');
    expect(h.submitted.map(entry => entry.kind)).toEqual(['insertText', 'insertText']);
    await act(async () => h.pending.resolve('X'));
    expect(h.submitted[2]!.after).toBe(h.submitted[1]!.ticket);
    expect(await h.answer()).toBe('a12Xbc');
    expect(h.onError).not.toHaveBeenCalled();
  });

  test('a read that never resolves leaves the menu closed and allows typing and a later paste', async () => {
    const h = mountMenu();
    h.open();
    h.click();
    expect(h.read).toHaveBeenCalledTimes(1);
    expect(h.view.queryByRole('menu')).toBeNull();
    h.type('1');
    expect(await h.answer()).toBe('a1bc');
    h.read.mockResolvedValueOnce('X');
    h.open();
    await act(async () => { h.click(); });
    expect(await h.answer()).toBe('a1Xbc');
    expect(h.onPaste).toHaveBeenCalledTimes(1);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
  });

  test.each(['empty', 'rejected'] as const)('%s reads trigger both refusal callbacks and leave typing unaffected', async reason => {
    const h = mountMenu();
    h.open();
    h.click();
    h.type('1');
    await act(async () => {
      if (reason === 'empty') h.pending.resolve('');
      else h.pending.reject(new Error('Permission denied'));
    });
    h.type('2');
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
    expect(h.onPaste).not.toHaveBeenCalled();
    expect(h.submitted.map(entry => entry.kind)).toEqual(['insertText', 'insertText']);
    expect(await h.answer()).toBe('a12bc');
  });

  test.each(['Paste', 'Paste as Plain Text'])('%s follows the selection transformed by a peer during the read', async label => {
    const h = mountMenu();
    const pending = Promise.withResolvers<DocxClipboardFragment>();
    h.fragment.mockReturnValueOnce(pending.promise);
    h.open();
    h.click(label);
    const formatted = label === 'Paste';
    expect(formatted ? h.fragment : h.read).toHaveBeenCalledTimes(1);
    h.peerInsert('peer');
    const fragment = { paragraphs: [{ text: 'X' }] };
    await act(async () => {
      if (formatted) pending.resolve(fragment);
      else h.pending.resolve('X');
    });
    expect(formatted ? h.read : h.fragment).not.toHaveBeenCalled();
    expect(h.submitted[0]!.kind).toBe(formatted ? 'pasteFragment' : 'replaceSelection');
    expect(h.submitted[0]!.payload).toEqual(formatted ? { fragment } : { text: 'X' });
    expect(await h.answer()).toBe('peeraXbc');
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    expect(h.onError).not.toHaveBeenCalled();
  });

  test.each([
    ['Paste', 'binding'], ['Paste', 'epoch'], ['Paste', 'readOnly'],
    ['Paste as Plain Text', 'binding'], ['Paste as Plain Text', 'epoch'], ['Paste as Plain Text', 'readOnly'],
  ] as const)('%s skips clipboard reads when %s changes before the click', async (label, change) => {
    const readFragment = clipboardHtml.readClipboardFragment;
    const h = mountMenu();
    h.fragment.mockImplementation(readFragment);
    const read = spyOn(navigator.clipboard, 'read').mockResolvedValue([]);
    restore.push(() => read.mockRestore());
    h.open();
    if (change === 'binding') h.replaceBinding();
    else if (change === 'epoch') h.snapshot().identity.epoch++;
    else h.env.readOnly = true;
    await act(async () => { h.click(label); });
    expect(read).not.toHaveBeenCalled();
    expect(h.read).not.toHaveBeenCalled();
    expect(h.submitted).toHaveLength(0);
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  test.each(['epoch', 'incarnation', 'session', 'readOnly', 'viewing', 'disconnected'] as const)(
    'reports a change to %s during the read without submitting', async change => {
      const h = mountMenu();
      h.open();
      h.click();
      expect(h.read).toHaveBeenCalledTimes(1);
      if (change === 'disconnected') h.disconnect();
      else if (change === 'readOnly') h.env.readOnly = true;
      else if (change === 'viewing') h.env.mode = 'viewing';
      else if (change === 'session') h.snapshot().identity.session = 'replacement';
      else h.snapshot().identity[change]++;
      await act(async () => h.pending.resolve('X'));
      expect(h.submitted).toHaveLength(0);
      expect(h.onPaste).not.toHaveBeenCalled();
      expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
      expect(h.onError).toHaveBeenCalledTimes(1);
    });

  test.each(['Paste', 'Paste as Plain Text'])('a worker refusal of %s is reported once per paste', async label => {
    const h = mountMenu();
    h.fragment.mockResolvedValueOnce({ paragraphs: [{ text: 'X' }] });
    h.open();
    h.click(label);
    await act(async () => h.pending.resolve('X\nY'));
    expect(h.submitted.length).toBe(label === 'Paste' ? 1 : 3);
    await h.answer('refused');
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  async function readMenuPaste(h: ReturnType<typeof mountMenu>, label: string) {
    const formatted = Promise.withResolvers<DocxClipboardFragment>();
    h.fragment.mockReturnValueOnce(formatted.promise);
    h.open();
    h.click(label);
    await act(async () => {
      if (label === 'Paste') formatted.resolve({ paragraphs: [{ text: 'X' }] });
      else h.pending.resolve('X');
    });
  }

  test.each([
    ['Paste', 'onPaste'], ['Paste as Plain Text', 'onPaste'], ['Paste', 'recordPaste'],
  ] as const)('%s reports a thrown %s error without refusing the paste', async (label, callback) => {
    const h = mountMenu();
    const error = new Error(callback);
    h[callback].mockImplementationOnce(() => { throw error; });
    await readMenuPaste(h, label);
    expect(h.submitted.map(entry => entry.kind)).toEqual([label === 'Paste' ? 'pasteFragment' : 'replaceSelection']);
    expect(await h.answer()).toBe('aXbc');
    expect(h.onPaste).toHaveBeenCalledTimes(callback === 'recordPaste' ? 0 : 1);
    expect(h.onError).toHaveBeenCalledTimes(1);
    expect(h.onError.mock.calls[0]![0]).toBe(error);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
  });

  test.each(['Paste', 'Paste as Plain Text'])('%s reports a worker refusal after onPaste throws', async label => {
    const h = mountMenu();
    const error = new Error('onPaste');
    h.onPaste.mockImplementationOnce(() => { throw error; });
    await readMenuPaste(h, label);
    expect(h.onError.mock.calls[0]![0]).toBe(error);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    await h.answer('refused');
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(2);
    expect(h.onError.mock.calls[1]![0].message).toBe('Paste was refused');
  });

  test.each([
    ['Paste', 'onPaste'], ['Paste as Plain Text', 'onPaste'], ['Paste', 'recordPaste'],
  ] as const)('%s reports a worker refusal after %s and onError both throw', async (label, callback) => {
    const h = mountMenu();
    const callbackError = new Error(callback);
    const handlerError = new Error('onError');
    const rejections: unknown[] = [];
    const originalThen = Promise.prototype.then;
    const thenSpy = spyOn(Promise.prototype, 'then').mockImplementation(function (this: Promise<unknown>, ...args: Parameters<typeof originalThen>) {
      const result = originalThen.call(this, ...args);
      void originalThen.call(result, undefined, reason => {
        if (reason !== handlerError) throw reason;
        rejections.push(reason);
      });
      return result;
    } as typeof originalThen);
    restore.push(() => thenSpy.mockRestore());
    h[callback].mockImplementationOnce(() => { throw callbackError; });
    h.onError.mockImplementationOnce(() => { throw handlerError; });
    await readMenuPaste(h, label);
    expect(h.submitted.map(entry => entry.kind)).toEqual([label === 'Paste' ? 'pasteFragment' : 'replaceSelection']);
    expect(h.onError).toHaveBeenCalledTimes(1);
    expect(h.onError.mock.calls[0]![0]).toBe(callbackError);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    await h.answer('refused');
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(2);
    expect(h.onError.mock.calls[1]![0].message).toBe('Paste was refused');
    expect(rejections).toEqual([handlerError]);
  });

  async function admitMenuPaste(h: ReturnType<typeof mountMenu>, label: string) {
    await readMenuPaste(h, label);
    expect(h.onPaste).toHaveBeenCalledTimes(1);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    expect(h.onError).not.toHaveBeenCalled();
  }

  test.each(['Paste', 'Paste as Plain Text'])('%s cancelled behind ArrowDown after refused typing reports once', async label => {
    const h = mountMenu();
    h.type('1');
    fireEvent.keyDown(h.input, { key: 'ArrowDown' });
    fireEvent.keyUp(h.input, { key: 'ArrowDown' });
    await admitMenuPaste(h, label);
    expect(h.admission.getSnapshot().pendingInputs).toBe(3);
    await h.answer('refused');
    expect(h.submitted.map(entry => entry.kind)).toEqual(['insertText']);
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  test.each(['Paste', 'Paste as Plain Text'])('%s held during composition reports once on disposal', async label => {
    const h = mountMenu();
    h.admission.reserveComposition();
    await admitMenuPaste(h, label);
    expect(h.admission.getSnapshot().heldIntents).toBe(1);
    await act(async () => h.admission.dispose());
    expect(h.submitted).toHaveLength(0);
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  test.each(['Paste', 'Paste as Plain Text'])('%s held during composition reports once on read-only release', async label => {
    const h = mountMenu();
    const { slot } = h.admission.reserveComposition();
    await admitMenuPaste(h, label);
    expect(h.admission.getSnapshot().heldIntents).toBe(1);
    await act(async () => {
      h.admission.setReadOnly(true);
      h.admission.settleComposition(slot, null);
    });
    expect(h.submitted.map(entry => entry.kind)).toEqual(['setReadOnly']);
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  test('clipboard text normalized to no intents reports once without submitting', async () => {
    const h = mountMenu();
    h.open();
    h.click();
    const normalize = spyOn(inputEvents, 'normalizeInputEvent').mockImplementationOnce((_event, state) =>
      ({ state, intents: [], preventDefault: false, fence: true }));
    restore.push(() => normalize.mockRestore());
    await act(async () => h.pending.resolve('\r'));
    expect(normalize).toHaveBeenCalledTimes(1);
    expect(h.submitted).toHaveLength(0);
    expect(h.onPaste).not.toHaveBeenCalled();
    expect(h.onPasteRefused).toHaveBeenCalledTimes(1);
    expect(h.onError).toHaveBeenCalledTimes(1);
  });

  test('the paste shortcut still fails when the selection changes during the read', async () => {
    const h = mountMenu();
    const result = h.shortcut();
    h.peerInsert('peer');
    h.pending.resolve('X');
    expect(await result).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
    expect(h.submitted).toHaveLength(0);
    expect(h.onPasteRefused).not.toHaveBeenCalled();
    expect(h.onError).not.toHaveBeenCalled();
  });
});
