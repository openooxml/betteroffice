import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, spyOn, test } from 'bun:test';
import { armClipboardGesture } from '../../../../../../shared/keyboard/nativeGesture';
import type { DocxCommandPayload, DocxCommandSelection, DocxWorkerEditSession } from '@betteroffice/docx/worker';
import type { CommandTicket, SubmitOptions, TicketOutcome } from '../../../../../../shared/office-session/commands/types';
import type { PeerlessEchoIntent, PeerlessEchoPainter } from './echoPainter';
import type { PeerlessFrameGeometry, PeerlessViewSnapshot, PeerlessViewStore } from './viewStore';
import { Activity } from 'react';
import { PeerlessInput, type PeerlessInputProps, type PeerlessPasteRecorder } from './PeerlessInput';
import { clipboardFragmentHtml, parseClipboardHtml, readClipboardFragment } from '../internals/clipboardHtml';
import type { DocxClipboardFragment, DocxTableFragment } from '@betteroffice/docx/yrs';
import { admitIntent, createInputAdmission, submitFormattingIntent, submitInputIntent, submitPasteFragment, type PeerlessInputAdmission } from './inputAdmission';
import { clipboardFragmentPlainText, plainTextClipboardFragment } from '../pasteOptions/pasteText';
import { installCompositionEventPolyfill } from './compositionEventPolyfill.testing';
import { PLAIN_CONTEXT } from '../../../commands/testing';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const restoreCompositionEvent = installCompositionEventPolyfill();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
await import('../pasteOptions/PasteOptionsControl');
afterEach(cleanup);
afterAll(async () => {
  restoreCompositionEvent();
  if (ownsDom) await GlobalRegistrator.unregister();
});

function mount(readOnly = false, callbacks: Pick<PeerlessInputProps, 'onCompositionChange' | 'onRecoverableText' | 'onClipboard' | 'clipboardReady' | 'onNavigateCell' | 'onPasteFragment' | 'onPasteRefused' | 'pasteRecorder' | 'caretHostRef' | 'zoom' | 'autoFocus'> = {}) {
  const submitted: string[] = [];
  const entries: Array<{
    payload: DocxCommandPayload; options: SubmitOptions<PeerlessEchoIntent>; ticket: CommandTicket;
    settle(outcome: TicketOutcome, selection?: DocxCommandSelection): void; reject(error: unknown): void;
  }> = [];
  const waiters: Array<{ count: number; resolve(): void }> = [];
  const waitForSubmitted = (count: number) => submitted.length >= count ? Promise.resolve()
    : new Promise<void>((resolve) => { waiters.push({ count, resolve }); });
  const listeners = new Set<() => void>();
  const recoveringListeners = new Set<() => void>();
  let recovering = false;
  const snapshot: PeerlessViewSnapshot = {
    identity: { session: 'test', incarnation: 1, epoch: 1 }, version: 0,
    throughSeq: 0, presentedThroughSeq: 0, workerSelection: null, anchors: null, geometry: null,
    editState: { readOnly, toolbar: null, effectiveFormatting: null, storedMarks: null,
      canUndo: false, canRedo: false, hyperlink: null, tableContext: null },
  };
  const viewStore: PeerlessViewStore = {
    subscribe: (listener) => { listeners.add(listener); return () => { listeners.delete(listener); }; },
    getSnapshot: () => snapshot, getServerSnapshot: () => snapshot,
    acceptWorkerState() {}, installFrameGeometry(geometry) {
      snapshot.geometry = geometry;
      for (const listener of listeners) listener();
    }, setProvisionalCaret() {}, dispose() {},
    setRecovering(next) {
      if (recovering === next) return;
      recovering = next;
      for (const listener of recoveringListeners) listener();
    },
    subscribeRecovering: (listener) => { recoveringListeners.add(listener); return () => { recoveringListeners.delete(listener); }; },
    getRecovering: () => recovering,
  };
  const session: DocxWorkerEditSession<PeerlessEchoIntent> = {
    backend: 'worker', state: { epoch: 1, version: 0, throughSeq: 0,
      presentedThroughSeq: 0, selection: null, editState: snapshot.editState },
    submit(kind, payload, options = {}) {
      submitted.push(kind);
      let settle!: (outcome: TicketOutcome) => void;
      let reject!: (error: unknown) => void;
      const ticket: CommandTicket = { id: submitted.length, seq: submitted.length,
        ack: new Promise((resolve, fail) => { settle = resolve; reject = fail; }), presented: new Promise(() => {}) };
      entries.push({ payload, options, ticket, reject, settle(outcome, selection) {
        if (selection) {
          snapshot.workerSelection = selection;
          snapshot.throughSeq = outcome.seq ?? 0;
          session.state.selection = selection;
          session.state.throughSeq = outcome.seq ?? 0;
        }
        settle(outcome);
      } });
      if ((kind === 'insertText' || kind === 'replaceSelection') && 'text' in payload &&
        /[\r\n\u000B\u2028\u2029]/u.test(payload.text)) {
        settle({ status: 'refused', seq: ticket.seq, reason: 'invalid-text' });
      }
      for (const waiter of waiters) if (submitted.length >= waiter.count) waiter.resolve();
      return ticket;
    },
    subscribe: () => () => {}, whenPresented: async () => 'presented',
    flush: async () => {}, dispose: async () => {},
  };
  const echoPainter: PeerlessEchoPainter = {
    installContext() {}, restoreBackground: () => false, preview: () => undefined,
    paint() {}, drop() {}, reconcile() {}, disable() {}, dispose() {},
  };
  const admission = createInputAdmission({ session, viewStore, echoPainter });
  const view = render(<PeerlessInput admission={admission} viewStore={viewStore} {...callbacks} />,
    callbacks.caretHostRef?.current ? { container: callbacks.caretHostRef.current } : undefined);
  return { textarea: view.getByRole('textbox') as HTMLTextAreaElement, admission, submitted, entries,
    snapshot, session, viewStore, waitForSubmitted, unmount: view.unmount,
    refresh: () => view.rerender(<PeerlessInput admission={admission} viewStore={viewStore} {...callbacks} />) };
}

function beforeinput(textarea: HTMLTextAreaElement, inputType: string, data: string | null = null) {
  act(() => { textarea.dispatchEvent(new InputEvent('beforeinput', {
    bubbles: true, cancelable: true, inputType, data,
  })); });
}

test('scroll does not measure the caret host or write input styles or register a scroll listener', () => {
  const scroller = document.createElement('div');
  const host = document.createElement('div');
  host.style.position = 'relative';
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const listen = spyOn(window, 'addEventListener');
  const bounds = spyOn(host, 'getBoundingClientRect');
  const input = mount(false, { caretHostRef: { current: host }, zoom: 1.5 });
  const style = input.textarea.style;
  try {
    const geometry: PeerlessFrameGeometry = {
      identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
      pages: [], caret: { x: 80, y: 200, width: 1, height: 12 }, selectionRects: [],
    };
    act(() => { input.viewStore.installFrameGeometry(geometry); input.refresh(); });
    expect(style.position).toBe('absolute');
    expect(style.left).toBe('120px');
    expect(style.top).toBe('300px');
    expect(style.height).toBe('18px');
    expect(listen.mock.calls.filter(([type]) => type === 'scroll')).toEqual([]);
    bounds.mockClear();
    const placed = input.textarea.getAttribute('style');
    act(() => {
      for (let step = 1; step <= 40; step++) {
        scroller.scrollTop = step * 5;
        fireEvent.scroll(scroller);
      }
      fireEvent.scroll(window);
    });
    expect(bounds).not.toHaveBeenCalled();
    expect(input.textarea.getAttribute('style')).toBe(placed);
    expect(style.top).toBe('300px');
    act(() => {
      input.viewStore.installFrameGeometry({ ...geometry, caret: null,
        selectionFocus: { x: 90, y: 250, width: 1, height: 14 } });
      input.refresh();
    });
    expect(style.left).toBe('135px');
    expect(style.top).toBe('375px');
    expect(style.height).toBe('21px');
    const moved = input.textarea.getAttribute('style');
    input.textarea.style.top = '0px';
    fireEvent(window, new Event('resize'));
    expect(input.textarea.getAttribute('style')).toBe(moved);
  } finally {
    input.unmount();
    input.admission.dispose();
    listen.mockRestore();
    bounds.mockRestore();
    scroller.remove();
  }
});

test('input coordinates inherit host zoom and update with editor zoom', () => {
  const host = document.createElement('div');
  host.style.position = 'relative';
  host.style.zoom = '1.25';
  document.body.appendChild(host);
  const callbacks = { caretHostRef: { current: host }, zoom: 1.5 };
  const input = mount(false, callbacks);
  try {
    act(() => {
      input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: 0,
        frameEpoch: 1, layoutRevision: 1, pages: [], caret: { x: 80, y: 200, width: 1, height: 12 }, selectionRects: [] });
      input.refresh();
    });
    expect(input.textarea.style.left).toBe('120px');
    expect(input.textarea.style.top).toBe('300px');
    expect(input.textarea.style.height).toBe('18px');
    callbacks.zoom = 2;
    act(input.refresh);
    expect(input.textarea.style.left).toBe('160px');
    expect(input.textarea.style.top).toBe('400px');
    expect(input.textarea.style.height).toBe('24px');
  } finally { input.unmount(); input.admission.dispose(); host.remove(); }
});

test('a missing caret host keeps viewport coordinates', () => {
  const input = mount(false, { caretHostRef: { current: null }, zoom: 1.5 });
  try {
    act(() => {
      input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: 0,
        frameEpoch: 1, layoutRevision: 1, pages: [], caret: null, selectionRects: [{ x: 20, y: 40, width: 60, height: 12 }] });
      input.refresh();
    });
    expect(input.textarea.style.position).toBe('fixed');
    expect(input.textarea.style.left).toBe('30px');
    expect(input.textarea.style.top).toBe('60px');
    expect(input.textarea.style.height).toBe('18px');
  } finally { input.unmount(); input.admission.dispose(); }
});

test('autofocus prevents browser scrolling', () => {
  const focus = spyOn(HTMLTextAreaElement.prototype, 'focus');
  const input = mount(false, { autoFocus: true });
  try {
    expect(document.activeElement).toBe(input.textarea);
    expect(focus.mock.calls).toEqual([[{ preventScroll: true }]]);
  } finally { input.unmount(); input.admission.dispose(); focus.mockRestore(); }
});

test('autofocus applies on mount only, so enabling editing later keeps focus where the user put it', () => {
  const input = mount();
  input.unmount();
  const other = document.createElement('input');
  document.body.appendChild(other);
  const view = render(<PeerlessInput admission={input.admission} viewStore={input.viewStore} autoFocus={false} />);
  try {
    other.focus();
    view.rerender(<PeerlessInput admission={input.admission} viewStore={input.viewStore} autoFocus />);
    expect(document.activeElement).toBe(other);
  } finally { view.unmount(); input.admission.dispose(); other.remove(); }
});

test('a hidden and revealed editor does not take focus back after mount', () => {
  const input = mount();
  input.unmount();
  const other = document.createElement('input');
  document.body.appendChild(other);
  const tree = (mode: 'visible' | 'hidden') => <Activity mode={mode}>
    <PeerlessInput admission={input.admission} viewStore={input.viewStore} autoFocus />
  </Activity>;
  const view = render(tree('visible'));
  try {
    expect(document.activeElement).toBe(view.container.querySelector('textarea'));
    other.focus();
    view.rerender(tree('hidden'));
    view.rerender(tree('visible'));
    expect(document.activeElement).toBe(other);
  } finally { view.unmount(); input.admission.dispose(); other.remove(); }
});

test('input uses its content host before the parent ref attaches', () => {
  const input = mount();
  input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: 0,
    frameEpoch: 1, layoutRevision: 1, pages: [], caret: { x: 20, y: 40, width: 1, height: 12 }, selectionRects: [] });
  input.unmount();
  const caretHostRef = { current: null as HTMLDivElement | null };
  const view = render(<div ref={caretHostRef} data-docx-caret-host style={{ position: 'relative' }}>
    <PeerlessInput admission={input.admission} viewStore={input.viewStore} caretHostRef={caretHostRef} />
  </div>);
  try {
    const textarea = view.getByRole('textbox') as HTMLTextAreaElement;
    expect(textarea.parentElement).toBe(caretHostRef.current);
    expect(textarea.style.position).toBe('absolute');
    expect(textarea.style.left).toBe('20px');
    expect(textarea.style.top).toBe('40px');
  } finally { view.unmount(); input.admission.dispose(); }
});

test('a scroll before the first caret placement keeps the view where it was moved', () => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  host.style.position = 'relative';
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const bounds = (top: number) => ({ x: 0, y: top, top, bottom: top + 600, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  scroller.getBoundingClientRect = () => bounds(0);
  host.getBoundingClientRect = () => bounds(-scroller.scrollTop);
  const input = mount(false, { caretHostRef: { current: host } });
  const start = { story: 'body', paraId: 'p', offset: 0 };
  input.snapshot.workerSelection = { anchor: start, focus: start };
  input.session.state.selection = input.snapshot.workerSelection;
  try {
    act(() => { input.textarea.focus({ preventScroll: true }); });
    act(() => { scroller.scrollTop = 300; fireEvent.scroll(scroller); });
    act(() => {
      input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: 0,
        frameEpoch: 1, layoutRevision: 1, pages: [], caret: { x: 20, y: 50, width: 1, height: 12 }, selectionRects: [] });
      input.refresh();
    });
    expect(input.textarea.style.top).toBe('50px');
    expect(scroller.scrollTop).toBe(300);
  } finally { input.unmount(); input.admission.dispose(); scroller.remove(); }
});

test('a decision that moves the caret with its text leaves the page where it is until the person writes', async () => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  host.style.position = 'relative';
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const bounds = (top: number) => ({ x: 0, y: top, top, bottom: top + 600, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  scroller.getBoundingClientRect = () => bounds(0);
  host.getBoundingClientRect = () => bounds(-scroller.scrollTop);
  const input = mount(false, { caretHostRef: { current: host } });
  const geometry: PeerlessFrameGeometry = { identity: input.snapshot.identity, coversThroughSeq: 0,
    frameEpoch: 1, layoutRevision: 1, pages: [], caret: { x: 20, y: 50, width: 1, height: 12 }, selectionRects: [] };
  const start = { story: 'body', paraId: 'p', offset: 5 };
  input.snapshot.workerSelection = { anchor: start, focus: start };
  input.session.state.selection = input.snapshot.workerSelection;
  try {
    act(() => {
      input.textarea.focus({ preventScroll: true });
      input.viewStore.installFrameGeometry(geometry);
      input.refresh();
    });
    act(() => { scroller.scrollTop = 300; fireEvent.scroll(scroller); });
    const arrives = async (entry: number, offset: number) => {
      await input.waitForSubmitted(entry + 1);
      const caret = { ...start, offset };
      await act(async () => { input.entries[entry]!.settle({ status: 'applied', seq: entry + 1 }, { anchor: caret, focus: caret }); });
      act(() => {
        input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: entry + 1, frameEpoch: entry + 2, caret: { x: 20 + offset, y: 50, width: 1, height: 12 } });
        input.refresh();
      });
    };
    admitIntent(input.admission, { kind: 'rejectRevision', payload: { revisionId: '7', expectVersion: 'listed' } });
    await arrives(0, 2);
    expect(scroller.scrollTop).toBe(300);
    beforeinput(input.textarea, 'insertText', 'x');
    await arrives(1, 3);
    expect(scroller.scrollTop).toBe(26);
  } finally { input.unmount(); input.admission.dispose(); scroller.remove(); }
});

test('typing after scrolling reveals once and composition keeps content coordinates', async () => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  host.style.position = 'relative';
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const bounds = (top: number) => ({ x: 0, y: top, top, bottom: top + 600, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  scroller.getBoundingClientRect = () => bounds(0);
  host.getBoundingClientRect = () => bounds(-scroller.scrollTop);
  const input = mount(false, { caretHostRef: { current: host } });
  const geometry: PeerlessFrameGeometry = { identity: input.snapshot.identity, coversThroughSeq: 0,
    frameEpoch: 1, layoutRevision: 1, pages: [], caret: { x: 20, y: 50, width: 1, height: 12 }, selectionRects: [] };
  const start = { story: 'body', paraId: 'p', offset: 0 };
  input.snapshot.workerSelection = { anchor: start, focus: start };
  input.session.state.selection = input.snapshot.workerSelection;
  try {
    act(() => {
      input.textarea.focus({ preventScroll: true });
      input.viewStore.installFrameGeometry(geometry);
      input.refresh();
    });
    act(() => { scroller.scrollTop = 300; fireEvent.scroll(scroller); });
    expect(scroller.scrollTop).toBe(300);
    beforeinput(input.textarea, 'insertText', 'x');
    await input.waitForSubmitted(1);
    const end = { ...start, offset: 1 };
    await act(async () => { input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor: end, focus: end }); });
    act(() => {
      input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: 1, frameEpoch: 2,
        caret: { x: 30, y: 50, width: 1, height: 12 } });
      input.refresh();
    });
    expect(scroller.scrollTop).toBe(26);
    expect(input.textarea.style.top).toBe('50px');
    act(() => { scroller.scrollTop = 300; fireEvent.scroll(scroller); fireEvent(window, new Event('resize')); });
    expect(scroller.scrollTop).toBe(300);
    fireEvent.compositionStart(input.textarea);
    fireEvent.compositionUpdate(input.textarea, { data: '語' });
    expect(input.textarea.style.left).toBe('30px');
    expect(input.textarea.style.top).toBe('50px');
    fireEvent.compositionEnd(input.textarea, { data: '語' });
    await input.waitForSubmitted(2);
    expect(input.submitted).toEqual(['insertText', 'replaceSelection']);
    expect(scroller.scrollTop).toBe(300);
  } finally { input.unmount(); input.admission.dispose(); scroller.remove(); }
});

test('page_keys_use_zoomed_viewport_distance_and_wait_for_fresh_predecessor_geometry', async () => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  scroller.style.zoom = '1.25';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const input = mount(false, { caretHostRef: { current: host }, zoom: 1.5 });
  try {
    const geometry: PeerlessFrameGeometry = {
      identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
      pages: [], caret: { x: 80, y: 10, width: 1, height: 12 }, selectionRects: [],
    };
    act(() => { input.viewStore.installFrameGeometry(geometry); });
    const down = new KeyboardEvent('keydown', { key: 'PageDown', bubbles: true, cancelable: true });
    act(() => { fireEvent(input.textarea, down); });
    fireEvent.keyDown(input.textarea, { key: 'PageDown', repeat: true, shiftKey: true });
    fireEvent.keyDown(input.textarea, { key: 'PageUp' });
    await input.waitForSubmitted(1);
    expect(down.defaultPrevented).toBe(true);
    expect(input.submitted).toEqual(['navigate']);
    expect(input.entries[0]!.payload).toEqual({ unit: 'page', direction: 'down', extend: false, goalX: 80, distance: 400 });
    expect(input.entries[0]!.options.fence).toBe(true);
    expect(input.entries[0]!.options.echo).toBeUndefined();
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, {
      anchor: { story: 'body', paraId: 'p', offset: 10 }, focus: { story: 'body', paraId: 'p', offset: 10 },
    });
    for (let i = 0; i < 12; i += 1) await Promise.resolve();
    expect(input.entries).toHaveLength(1);
    act(() => { input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: 1,
      caret: { x: 30, y: 410, width: 1, height: 12 } }); });
    await input.waitForSubmitted(2);
    expect(input.entries[1]!.payload).toEqual({ unit: 'page', direction: 'down', extend: true, goalX: 80, distance: 400 });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
    input.entries[1]!.settle({ status: 'applied', seq: 2 });
    act(() => { input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: 2,
      caret: null, selectionFocus: { x: 50, y: 810, width: 1, height: 12 },
      selectionRects: [{ x: 10, y: 10, width: 40, height: 12 }] }); });
    await input.waitForSubmitted(3);
    expect(input.entries[2]!.payload).toEqual({ unit: 'page', direction: 'up', extend: false, goalX: 80, distance: 400 });
    expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
    input.entries[2]!.settle({ status: 'applied', seq: 3 });
    act(() => { input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: 3,
      caret: { x: 35, y: 410, width: 1, height: 12 } }); });
    fireEvent.keyDown(input.textarea, { key: 'ArrowDown' });
    await input.waitForSubmitted(4);
    expect(input.entries[3]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 80 });
    expect(scroller.scrollTop).toBe(0);
  } finally {
    input.unmount();
    input.admission.dispose();
    scroller.remove();
  }
});

test('page_keys_admit_behind_a_pending_input_command_before_any_caret_arrives', async () => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const input = mount(false, { caretHostRef: { current: host } });
  try {
    fireEvent.keyDown(input.textarea, { key: 'ArrowRight' });
    await input.waitForSubmitted(1);
    fireEvent.keyDown(input.textarea, { key: 'PageDown', shiftKey: true });
    const caret = { story: 'body', paraId: 'p', offset: 1 };
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor: caret, focus: caret });
    act(() => { input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: 1,
      frameEpoch: 1, layoutRevision: 1, pages: [], caret: { x: 40, y: 10, width: 1, height: 12 }, selectionRects: [] }); });
    await input.waitForSubmitted(2);
    expect(input.entries[1]!.payload).toEqual({ unit: 'page', direction: 'down', extend: true, goalX: 40, distance: 600 });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
  } finally {
    input.unmount();
    input.admission.dispose();
    scroller.remove();
  }
});

test.each([false, true])('shift_page_down_reveals_the_landing_with_cell_rects=%s_without_scrolling_on_keydown', async (cells) => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const bounds = (top: number) => ({ x: 0, y: top, top, bottom: top + 600, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  scroller.getBoundingClientRect = () => bounds(0);
  host.getBoundingClientRect = () => bounds(-scroller.scrollTop);
  const input = mount(false, { caretHostRef: { current: host } });
  try {
    const anchor = { story: 'body', paraId: 'start', offset: 0 };
    input.snapshot.workerSelection = { anchor, focus: anchor };
    act(() => {
      input.textarea.focus();
      input.viewStore.installFrameGeometry({
        identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
        pages: [], caret: { x: 80, y: 50, width: 1, height: 12 }, selectionRects: [],
      });
      input.refresh();
    });
    fireEvent.keyDown(input.textarea, { key: 'PageDown', shiftKey: true });
    await input.waitForSubmitted(1);
    expect(scroller.scrollTop).toBe(0);
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, {
      anchor, focus: cells ? anchor : { story: 'body', paraId: 'later', offset: 0 },
    });
    act(() => {
      input.viewStore.installFrameGeometry({
        identity: input.snapshot.identity, coversThroughSeq: 1, frameEpoch: 2, layoutRevision: 1,
        pages: [], caret: null, selectionFocus: cells ? undefined : { x: 20, y: 650, width: 1, height: 12 },
        selectionRects: [{ x: 80, y: 50, width: 100, height: 12 }, { x: 20, y: 650, width: 0, height: 12 }],
      });
      input.refresh();
    });
    expect(scroller.scrollTop).toBe(86);
    act(() => { fireEvent.scroll(scroller); });
    expect(scroller.scrollTop).toBe(86);
    expect(Number.parseFloat(input.textarea.style.top)).toBe(650);
    expect(document.activeElement).toBe(input.textarea);
  } finally {
    input.unmount();
    input.admission.dispose();
    scroller.remove();
  }
});

test('select all keeps the scroll position and a later selection change reveals again', async () => {
  const scroller = document.createElement('div');
  scroller.style.overflowY = 'auto';
  Object.defineProperties(scroller, { clientHeight: { value: 600 }, scrollHeight: { value: 2400 } });
  const host = document.createElement('div');
  scroller.appendChild(host);
  document.body.appendChild(scroller);
  const bounds = (top: number) => ({ x: 0, y: top, top, bottom: top + 600, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  scroller.getBoundingClientRect = () => bounds(0);
  host.getBoundingClientRect = () => bounds(-scroller.scrollTop);
  scroller.scrollTop = 300;
  const input = mount(false, { caretHostRef: { current: host } });
  const frame = (seq: number, geometry: { caret: { x: number; y: number; width: number; height: number } | null; selectionFocus?: { x: number; y: number; width: number; height: number } }) => act(() => {
    input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: seq, frameEpoch: seq + 1, layoutRevision: 1, pages: [], selectionRects: [], ...geometry });
    input.refresh();
  });
  try {
    const middle = { story: 'body', paraId: 'middle', offset: 4 };
    const start = { story: 'body', paraId: 'first', offset: 0 };
    const end = { story: 'body', paraId: 'last', offset: 9 };
    input.snapshot.workerSelection = { anchor: middle, focus: middle };
    act(() => { input.textarea.focus(); });
    frame(0, { caret: { x: 80, y: 400, width: 1, height: 12 } });
    expect(scroller.scrollTop).toBe(300);
    fireEvent.keyDown(input.textarea, { key: 'a', ctrlKey: true });
    await input.waitForSubmitted(1);
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor: start, focus: start });
    frame(1, { caret: { x: 20, y: 10, width: 1, height: 12 } });
    await input.waitForSubmitted(2);
    await act(async () => { input.entries[1]!.settle({ status: 'applied', seq: 2 }, { anchor: start, focus: end }); });
    frame(2, { caret: null, selectionFocus: { x: 90, y: 2000, width: 1, height: 12 } });
    expect(scroller.scrollTop).toBe(300);
    input.snapshot.workerSelection = { anchor: end, focus: end };
    input.snapshot.throughSeq = 3;
    frame(3, { caret: { x: 90, y: 2000, width: 1, height: 12 } });
    expect(scroller.scrollTop).toBe(1436);
  } finally {
    input.unmount();
    input.admission.dispose();
    scroller.remove();
  }
});

test('a held submission failure does not report applied composition text as recoverable', async () => {
  const recovered: string[] = [];
  const phases: string[] = [];
  const input = mount(false, {
    onRecoverableText: text => recovered.push(text),
    onCompositionChange: state => { if (state) phases.push(state.phase); },
  });
  fireEvent.compositionStart(input.textarea);
  fireEvent.compositionUpdate(input.textarea, { data: '漢字' });
  const failed = admitIntent(input.admission, { kind: 'insertText', payload: { text: 'failed' } });
  const last = admitIntent(input.admission, { kind: 'insertText', payload: { text: 'last' } });
  if (failed.status !== 'held' || last.status !== 'held') throw new Error('intents were not held');
  const failure = new Error('held submit failed');
  const send = input.session.submit.bind(input.session);
  const submit = spyOn(input.session, 'submit').mockImplementation((kind, payload, options) => {
    if ('text' in payload && payload.text === 'failed') throw failure;
    return send(kind, payload, options);
  });
  try {
    fireEvent.compositionEnd(input.textarea, { data: '漢字' });
    expect(input.submitted).toEqual(['replaceSelection']);
    expect(recovered).toEqual([]);
    expect(phases).toEqual(['active', 'active', 'committed']);
    await expect(failed.released).rejects.toBe(failure);
    await expect(last.released).rejects.toBe(failure);
    expect(input.admission.getSnapshot().originalUnackedIntents).toBe(1);
    await act(async () => {
      input.entries[0]!.settle({ status: 'applied', seq: 1 });
      await input.entries[0]!.ticket.ack;
    });
    expect(recovered).toEqual([]);
    expect(phases).not.toContain('refused');
    expect(input.admission.getSnapshot()).toMatchObject({ originalUnackedIntents: 0, tail: undefined, echoEnabled: true });
  } finally { submit.mockRestore(); input.unmount(); input.admission.dispose(); }
});

test('d2b_overlapping_browser_events_commit_once', () => {
  const { textarea, submitted } = mount();
  fireEvent.keyDown(textarea, { key: 'Backspace', code: 'Backspace' });
  beforeinput(textarea, 'deleteContentBackward');
  fireEvent.input(textarea, { inputType: 'deleteContentBackward', target: { value: '' } });
  fireEvent.keyUp(textarea, { key: 'Backspace' });
  fireEvent.keyDown(textarea, { key: 'x', code: 'KeyX' });
  beforeinput(textarea, 'insertText', 'x');
  fireEvent.input(textarea, { data: 'x', target: { value: 'x' } });
  fireEvent.keyUp(textarea, { key: 'x' });
  fireEvent.input(textarea, { inputType: 'insertText', data: 'y', target: { value: 'y' } });
  fireEvent.paste(textarea, { clipboardData: { getData: () => 'paste' } });
  beforeinput(textarea, 'insertFromPaste');
  fireEvent.input(textarea, { inputType: 'insertFromPaste', target: { value: 'paste' } });
  fireEvent.keyDown(textarea, { key: 'b', ctrlKey: true });
  beforeinput(textarea, 'formatBold');
  fireEvent.input(textarea, { inputType: 'formatBold' });
  fireEvent.keyUp(textarea, { key: 'b' });
  expect(submitted).toEqual(['deleteBackward', 'insertText', 'insertText', 'replaceSelection', 'toggleMark']);
  expect(textarea.value).toBe('');
});

test('Shift+Enter inserts one line break across overlapping browser events', () => {
  for (const inputType of ['insertLineBreak', 'insertParagraph']) {
    const input = mount();
    beforeinput(input.textarea, 'insertText', 'a');
    const enter = new KeyboardEvent('keydown', {
      key: 'Enter', code: 'Enter', shiftKey: true, bubbles: true, cancelable: true,
    });
    act(() => { input.textarea.dispatchEvent(enter); });
    expect(enter.defaultPrevented).toBe(true);
    beforeinput(input.textarea, inputType);
    fireEvent.input(input.textarea, { inputType, target: { value: '\n' } });
    fireEvent.keyUp(input.textarea, { key: 'Enter', shiftKey: true });
    beforeinput(input.textarea, 'insertText', 'b');
    fireEvent.keyDown(input.textarea, { key: 'Enter' });
    beforeinput(input.textarea, 'insertParagraph');
    fireEvent.input(input.textarea, { inputType: 'insertParagraph', target: { value: '\n' } });
    fireEvent.keyUp(input.textarea, { key: 'Enter' });
    expect(input.submitted).toEqual(['insertText', 'lineBreak', 'insertText', 'paragraphBreak']);
    expect(input.entries[1]!.payload).toEqual({});
    expect(input.entries[1]!.options.fence).toBe(true);
    for (let i = 1; i < input.entries.length; i += 1) {
      expect(input.entries[i]!.options.after).toBe(input.entries[i - 1]!.ticket);
    }
    input.unmount();
    input.admission.dispose();
  }
});

test('d2b_identical_input_after_trailing_composition_is_admitted', () => {
  for (const trailingBeforeinput of [true, false]) {
    const input = mount();
    fireEvent.compositionStart(input.textarea);
    fireEvent.compositionUpdate(input.textarea, { data: 'あ' });
    fireEvent.compositionEnd(input.textarea, { data: 'あ' });
    if (trailingBeforeinput) beforeinput(input.textarea, 'insertFromComposition', 'あ');
    fireEvent.input(input.textarea, { inputType: 'insertFromComposition', target: { value: 'あ' } });
    expect(input.submitted).toEqual(['replaceSelection']);
    beforeinput(input.textarea, 'insertText', 'あ');
    fireEvent.input(input.textarea, { inputType: 'insertText', target: { value: 'あ' } });
    fireEvent.input(input.textarea, { inputType: 'insertText', target: { value: 'あ' } });
    expect(input.submitted).toEqual(['replaceSelection', 'insertText', 'insertText']);
    expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'あ' }, { text: 'あ' }, { text: 'あ' }]);
    input.unmount();
  }
});

test('d2b_vertical_navigation_uses_geometry_after_pending_typing', async () => {
  for (const horizontal of [true, false]) {
    const input = mount();
    const geometry = (coversThroughSeq: number, x: number) => ({
      identity: input.snapshot.identity, coversThroughSeq, frameEpoch: coversThroughSeq + 1,
      layoutRevision: coversThroughSeq + 1, pages: [], caret: { x, y: 10, width: 1, height: 12 }, selectionRects: [],
    });
    act(() => { input.viewStore.installFrameGeometry(geometry(0, 4)); });
    beforeinput(input.textarea, 'insertText', 'abc');
    if (horizontal) {
      fireEvent.keyDown(input.textarea, { key: 'ArrowLeft' });
      fireEvent.keyUp(input.textarea, { key: 'ArrowLeft' });
    }
    const count = input.entries.length;
    fireEvent.keyDown(input.textarea, { key: 'ArrowDown' });
    fireEvent.keyUp(input.textarea, { key: 'ArrowDown' });
    beforeinput(input.textarea, 'insertText', 'z');
    expect(input.entries).toHaveLength(count);
    for (let i = 0; i < count; i += 1) input.entries[i]!.settle({ status: 'applied', seq: i + 1 });
    for (let i = 0; i < 8; i += 1) await Promise.resolve();
    act(() => { input.viewStore.installFrameGeometry(geometry(count - 1, 7)); });
    for (let i = 0; i < 4; i += 1) await Promise.resolve();
    expect(input.entries).toHaveLength(count);
    act(() => { input.viewStore.installFrameGeometry(geometry(count, 19)); });
    await input.waitForSubmitted(count + 2);
    expect(input.entries[count]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 19 });
    expect(input.entries[count]!.options.after).toBe(input.entries[count - 1]!.ticket);
    expect(input.entries[count + 1]!.payload).toEqual({ text: 'z' });
    expect(input.entries[count + 1]!.options.after).toBe(input.entries[count]!.ticket);
    input.unmount();
    input.admission.dispose();
  }
});

test('d2b_null_caret_frame_releases_vertical_navigation_and_typing', async () => {
  for (const story of ['body', 'header', 'cell']) {
    const input = mount();
    try {
      const key = story === 'body' ? 'ArrowDown' : 'ArrowUp';
      admitIntent(input.admission, { kind: 'selectPoint', payload: {
        page: { pageId: '1', pageIndex: 0 }, x: 12, y: 20, layoutRevision: 1,
        frameEpoch: 1, clickCount: 1, story,
        modifiers: { shift: story === 'body', alt: false, ctrl: false, meta: false },
      } });
      fireEvent.keyDown(input.textarea, { key });
      fireEvent.keyUp(input.textarea, { key });
      beforeinput(input.textarea, 'insertText', 'z');
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, {
        anchor: { story, paraId: 'worker-selection', offset: 2 },
        focus: { story, paraId: 'worker-selection', offset: story === 'body' ? 5 : 2 },
      });
      for (let i = 0; i < 8; i += 1) await Promise.resolve();
      expect(input.entries).toHaveLength(1);
      act(() => { input.viewStore.installFrameGeometry({
        identity: input.snapshot.identity, coversThroughSeq: 1, frameEpoch: 2,
        layoutRevision: 2, pages: [], caret: null, selectionRects: [],
      }); });
      for (let i = 0; i < 12; i += 1) await Promise.resolve();
      expect(input.submitted).toEqual(['selectPoint', 'navigate', 'insertText']);
      expect(input.entries[1]!.payload).toEqual({
        unit: 'line', direction: story === 'body' ? 'down' : 'up', extend: false, goalX: 0,
      });
      expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
      expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
      expect(input.entries[2]!.payload).toEqual({ text: 'z' });
    } finally {
      input.unmount();
      input.admission.dispose();
    }
  }
});

async function navigateNullCaret(options: {
  key: 'ArrowUp' | 'ArrowDown'; story: string; goalX: number; shiftKey?: boolean;
  selectionRects?: PeerlessFrameGeometry['selectionRects']; pages?: PeerlessFrameGeometry['pages'];
}) {
  const input = mount();
  try {
    admitIntent(input.admission, { kind: 'selectPoint', payload: {
      page: { pageId: '1', pageIndex: 0 }, x: 12, y: 20, layoutRevision: 1,
      frameEpoch: 1, clickCount: 1, story: options.story,
      modifiers: { shift: options.story === 'body', alt: false, ctrl: false, meta: false },
    } });
    fireEvent.keyDown(input.textarea, { key: options.key, shiftKey: options.shiftKey });
    fireEvent.keyUp(input.textarea, { key: options.key, shiftKey: options.shiftKey });
    beforeinput(input.textarea, 'insertText', 'z');
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, {
      anchor: { story: options.story, paraId: 'worker-selection', offset: 2 },
      focus: { story: options.story, paraId: 'worker-selection', offset: options.story === 'body' ? 5 : 2 },
    });
    const geometry: PeerlessFrameGeometry = {
      identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 2, layoutRevision: 2,
      pages: options.pages ?? [{ page: { pageId: '1', pageIndex: 0 },
        bounds: { x: 31, y: 0, width: 200, height: 300 }, transform: [1, 0, 0, 1, 0, 0] }],
      caret: null, selectionRects: options.selectionRects ?? [],
    };
    act(() => { input.viewStore.installFrameGeometry(geometry); });
    for (let i = 0; i < 12; i += 1) await Promise.resolve();
    expect(input.entries).toHaveLength(1);
    act(() => { input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: 1, frameEpoch: 3 }); });
    await input.waitForSubmitted(3);
    expect(input.submitted).toEqual(['selectPoint', 'navigate', 'insertText']);
    expect(input.entries[1]!.payload).toEqual({
      unit: 'line', direction: options.key === 'ArrowDown' ? 'down' : 'up',
      extend: options.shiftKey ?? false, goalX: options.goalX,
    });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
    expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
    expect(input.entries[2]!.payload).toEqual({ text: 'z' });
  } finally {
    input.unmount();
    input.admission.dispose();
  }
}

test('d2b_null_caret_range_arrow_down_uses_last_right_edge_then_types', async () => {
  for (const shiftKey of [false, true]) await navigateNullCaret({
    key: 'ArrowDown', story: 'body', shiftKey, goalX: 68,
    selectionRects: [{ x: 12, y: 10, width: 80, height: 12 }, { x: 23, y: 30, width: 45, height: 12 }],
  });
});

test('d2b_null_caret_range_arrow_up_uses_first_left_edge_then_types', async () => {
  for (const shiftKey of [false, true]) await navigateNullCaret({
    key: 'ArrowUp', story: 'body', shiftKey, goalX: 12,
    selectionRects: [{ x: 12, y: 10, width: 80, height: 12 }, { x: 23, y: 30, width: 45, height: 12 }],
  });
});

test('d2b_null_caret_header_footer_arrow_down_then_types', async () => {
  for (const story of ['header', 'footer']) await navigateNullCaret({ key: 'ArrowDown', story, goalX: 31 });
});

test('d2b_null_caret_table_cell_arrow_down_then_types', async () => {
  await navigateNullCaret({ key: 'ArrowDown', story: 'cell', goalX: 68,
    selectionRects: [{ x: 23, y: 30, width: 45, height: 12 }],
  });
});

test('d2b_null_caret_empty_rects_without_retained_goal_uses_first_page_left_bound', async () => {
  await navigateNullCaret({ key: 'ArrowDown', story: 'body', goalX: 31, pages: [
    { page: { pageId: '1', pageIndex: 0 }, bounds: { x: 31, y: 0, width: 200, height: 300 },
      transform: [1, 0, 0, 1, 0, 0] },
    { page: { pageId: '2', pageIndex: 1 }, bounds: { x: 100, y: 300, width: 200, height: 300 },
      transform: [1, 0, 0, 1, 0, 0] },
  ] });
});

test('d2b_null_caret_rect_edges_precede_retained_goal_and_empty_rects_retain_it', async () => {
  for (const selectionRects of [[], [{ x: 12, y: 10, width: 30, height: 12 }]]) {
    const input = mount();
    try {
      act(() => { input.viewStore.installFrameGeometry({
        identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
        pages: [], caret: { x: 80, y: 10, width: 1, height: 12 }, selectionRects: [],
      }); });
      for (let i = 0; i < 2; i += 1) {
        fireEvent.keyDown(input.textarea, { key: 'ArrowDown' });
        fireEvent.keyUp(input.textarea, { key: 'ArrowDown' });
      }
      beforeinput(input.textarea, 'insertText', 'z');
      await input.waitForSubmitted(1);
      expect(input.entries[0]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 80 });
      input.entries[0]!.settle({ status: 'applied', seq: 1 });
      act(() => { input.viewStore.installFrameGeometry({
        identity: input.snapshot.identity, coversThroughSeq: 1, frameEpoch: 2, layoutRevision: 2,
        pages: [{ page: { pageId: '1', pageIndex: 0 }, bounds: { x: 31, y: 0, width: 200, height: 300 },
          transform: [1, 0, 0, 1, 0, 0] }], caret: null, selectionRects,
      }); });
      await input.waitForSubmitted(3);
      expect(input.entries[1]!.payload).toEqual({
        unit: 'line', direction: 'down', extend: false, goalX: selectionRects.length ? 42 : 80,
      });
      expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
      expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
      expect(input.entries[2]!.payload).toEqual({ text: 'z' });
    } finally {
      input.unmount();
      input.admission.dispose();
    }
  }
});

test('d2b_vertical_goal_survives_short_lines_and_resets_after_typing_or_horizontal_navigation', async () => {
  for (const reset of ['typing', 'horizontal']) {
    const input = mount();
    const geometry = (coversThroughSeq: number, x: number) => ({
      identity: input.snapshot.identity, coversThroughSeq, frameEpoch: coversThroughSeq + 1,
      layoutRevision: coversThroughSeq + 1, pages: [], caret: { x, y: 10, width: 1, height: 12 }, selectionRects: [],
    });
    const down = () => {
      fireEvent.keyDown(input.textarea, { key: 'ArrowDown' });
      fireEvent.keyUp(input.textarea, { key: 'ArrowDown' });
    };
    act(() => { input.viewStore.installFrameGeometry(geometry(0, 80)); });
    down();
    down();
    await input.waitForSubmitted(1);
    expect(input.entries[0]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 80 });
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, {
      anchor: { story: 'body', paraId: 'short-line', offset: 2 },
      focus: { story: 'body', paraId: 'short-line', offset: 2 },
    });
    act(() => { input.viewStore.installFrameGeometry(geometry(1, 20)); });
    await input.waitForSubmitted(2);
    expect(input.entries[1]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 80 });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
    if (reset === 'typing') beforeinput(input.textarea, 'insertText', 'z');
    else {
      fireEvent.keyDown(input.textarea, { key: 'ArrowLeft' });
      fireEvent.keyUp(input.textarea, { key: 'ArrowLeft' });
    }
    down();
    await input.waitForSubmitted(3);
    input.entries[1]!.settle({ status: 'applied', seq: 2 }, {
      anchor: { story: 'body', paraId: 'long-line', offset: 8 },
      focus: { story: 'body', paraId: 'long-line', offset: 8 },
    });
    act(() => { input.viewStore.installFrameGeometry(geometry(2, 80)); });
    input.entries[2]!.settle({ status: 'applied', seq: 3 }, {
      anchor: { story: 'body', paraId: 'long-line', offset: 4 },
      focus: { story: 'body', paraId: 'long-line', offset: 4 },
    });
    for (let i = 0; i < 12; i += 1) await Promise.resolve();
    expect(input.entries).toHaveLength(3);
    act(() => { input.viewStore.installFrameGeometry(geometry(3, 35)); });
    await input.waitForSubmitted(4);
    expect(input.entries[3]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 35 });
    expect(input.entries[3]!.options.after).toBe(input.entries[2]!.ticket);
    input.unmount();
    input.admission.dispose();
  }
});

test('d2b_explicit_vertical_goal_wins_over_geometry_and_is_retained', async () => {
  for (const goalX of [0, 41]) {
    const input = mount();
    const geometry = (coversThroughSeq: number, x: number) => ({
      identity: input.snapshot.identity, coversThroughSeq, frameEpoch: coversThroughSeq + 1,
      layoutRevision: coversThroughSeq + 1, pages: [], caret: { x, y: 10, width: 1, height: 12 }, selectionRects: [],
    });
    act(() => { input.viewStore.installFrameGeometry(geometry(0, 80)); });
    admitIntent(input.admission, { kind: 'navigate', payload: { unit: 'line', direction: 'down', extend: false, goalX } });
    fireEvent.keyDown(input.textarea, { key: 'ArrowUp' });
    fireEvent.keyUp(input.textarea, { key: 'ArrowUp' });
    await input.waitForSubmitted(1);
    expect(input.entries[0]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX });
    input.entries[0]!.settle({ status: 'applied', seq: 1 });
    act(() => { input.viewStore.installFrameGeometry(geometry(1, 20)); });
    await input.waitForSubmitted(2);
    expect(input.entries[1]!.payload).toEqual({ unit: 'line', direction: 'up', extend: false, goalX });
    admitIntent(input.admission, { kind: 'navigate', payload: {
      unit: 'line', direction: 'down', extend: false, goalX: 13,
    } });
    input.entries[1]!.settle({ status: 'applied', seq: 2 });
    act(() => { input.viewStore.installFrameGeometry(geometry(2, 20)); });
    await input.waitForSubmitted(3);
    expect(input.entries[2]!.payload).toEqual({ unit: 'line', direction: 'down', extend: false, goalX: 13 });
    input.unmount();
    input.admission.dispose();
  }
});

test('body Tab inserts one tab behind typing and prevents focus navigation', async () => {
  const input = mount();
  beforeinput(input.textarea, 'insertText', 'a');
  const tab = new KeyboardEvent('keydown', { key: 'Tab', code: 'Tab', bubbles: true, cancelable: true });
  act(() => { input.textarea.dispatchEvent(tab); });
  expect(tab.defaultPrevented).toBe(true);
  beforeinput(input.textarea, 'insertText', '\t');
  fireEvent.input(input.textarea, { inputType: 'insertText', target: { value: '\t' } });
  fireEvent.keyUp(input.textarea, { key: 'Tab' });
  beforeinput(input.textarea, 'insertText', 'b');
  await act(async () => {
    input.entries[0]!.settle({ status: 'applied', seq: 1 });
    await input.entries[0]!.ticket.ack;
  });
  expect(input.submitted).toEqual(['insertText', 'insertText', 'insertText']);
  expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'a' }, { text: '\t' }, { text: 'b' }]);
  expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
  expect(input.entries[1]!.options.fence).toBe(true);
  expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
});

test('Tab and Shift Tab at a list text start use list indentation', async () => {
  for (const shiftKey of [false, true]) {
    const input = mount();
    const point = { story: 'body', paraId: 'p1', offset: 0 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId: 1, ilvl: 1 } } };
    const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey, bubbles: true, cancelable: true });
    await act(async () => { input.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(true);
    expect(input.submitted).toEqual(['changeIndent']);
    expect(input.entries[0]!.payload).toEqual(shiftKey ? { direction: 'decrease', preserveNumbering: true } : { direction: 'increase' });
    expect(input.entries[0]!.options.fence).toBe(true);
    input.unmount();
  }
});

test('Tab inserts text within a list or over a body selection and ignores cancelled numbering', async () => {
  for (const [anchor, focus, numId] of [[2, 2, 1], [0, 3, 0], [3, 0, 0], [0, 0, 0]] as const) {
    const input = mount();
    input.snapshot.workerSelection = input.session.state.selection = {
      anchor: { story: 'body', paraId: 'p1', offset: anchor }, focus: { story: 'body', paraId: 'p1', offset: focus },
    };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId, ilvl: 0 } } };
    await act(async () => { fireEvent.keyDown(input.textarea, { key: 'Tab' }); });
    expect(input.submitted).toEqual(['insertText']);
    expect(input.entries[0]!.payload).toEqual({ text: '\t' });
    input.unmount();
  }
});

test('Tab and Shift Tab change the level of selected list paragraphs in either selection direction', async () => {
  for (const shiftKey of [false, true]) {
    for (const [multiple, ilvl] of [[false, 1], [true, 0], [true, 1]] as const) {
      for (const backward of [false, true]) {
        const input = mount();
        const start = { story: 'body', paraId: 'p1', offset: multiple ? 1 : 0 };
        const end = { story: 'body', paraId: multiple ? 'p2' : 'p1', offset: 3 };
        input.snapshot.workerSelection = input.session.state.selection = {
          anchor: backward ? end : start, focus: backward ? start : end,
        };
        input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId: 1, ilvl } } };
        await act(async () => { fireEvent.keyDown(input.textarea, { key: 'Tab', shiftKey }); });
        expect(input.submitted).toEqual(['changeIndent']);
        expect(input.entries[0]!.payload).toEqual(shiftKey ? { direction: 'decrease', preserveNumbering: true } : { direction: 'increase' });
        input.unmount();
      }
    }
  }
});

test('Shift Tab at list level zero preserves numbering and admits following text', async () => {
  for (const ilvl of [undefined, 0]) {
    const input = mount();
    const point = { story: 'body', paraId: 'p1', offset: 0 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId: 1, ilvl } } };
    fireEvent.keyDown(input.textarea, { key: 'Tab', shiftKey: true });
    const ticket = input.admission.getSnapshot().tail!;
    expect(input.submitted).toEqual([]);
    fireEvent.keyUp(input.textarea, { key: 'Tab' });
    beforeinput(input.textarea, 'insertText', 'b');
    await act(async () => { expect(await ticket.ack).toEqual({ status: 'noop' }); });
    expect(input.submitted).toEqual(['insertText']);
    expect(input.entries[0]!.payload).toEqual({ text: 'b' });
    input.unmount();
  }
});

test('Tab after a refused or cancelled predecessor inserts a tab and admits following text', async () => {
  for (const status of ['refused', 'cancelled'] as const) {
    const input = mount();
    const point = { story: 'body', paraId: 'p1', offset: 0 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId: 1, ilvl: 0 } } };
    beforeinput(input.textarea, 'insertText', 'a');
    fireEvent.keyDown(input.textarea, { key: 'Tab' });
    fireEvent.keyUp(input.textarea, { key: 'Tab' });
    beforeinput(input.textarea, 'insertText', 'b');
    expect(input.submitted).toEqual(['insertText']);
    await act(async () => {
      input.entries[0]!.settle({ status, seq: 1, reason: 'invalid-selection' });
      await input.entries[0]!.ticket.ack;
    });
    expect(input.submitted).toEqual(['insertText', 'insertText', 'insertText']);
    expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'a' }, { text: '\t' }, { text: 'b' }]);
    expect(input.entries[1]!.options.after).toBeUndefined();
    expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
    input.unmount();
  }
});

test('Tab resolves the list caret after pending typing or navigation', async () => {
  for (const typing of [false, true]) {
    const input = mount();
    const point = { story: 'body', paraId: 'p1', offset: typing ? 0 : 2 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId: 1, ilvl: 0 } } };
    if (typing) beforeinput(input.textarea, 'insertText', 'a');
    else {
      fireEvent.keyDown(input.textarea, { key: 'Home' });
      fireEvent.keyUp(input.textarea, { key: 'Home' });
    }
    fireEvent.keyDown(input.textarea, { key: 'Tab' });
    expect(input.submitted).toEqual([typing ? 'insertText' : 'navigate']);
    await act(async () => {
      const after = { ...point, offset: typing ? 1 : 0 };
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor: after, focus: after });
      await input.entries[0]!.ticket.ack;
    });
    expect(input.submitted).toEqual([typing ? 'insertText' : 'navigate', typing ? 'insertText' : 'changeIndent']);
    expect(input.entries[1]!.payload).toEqual(typing ? { text: '\t' } : { direction: 'increase' });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
    input.unmount();
  }
});

test('Shift Tab waits for pending navigation from a body paragraph into a nested list', async () => {
  const input = mount();
  try {
    const point = { story: 'body', paraId: 'body', offset: 0 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'body' };
    act(() => { input.viewStore.installFrameGeometry({
      identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
      pages: [], caret: { x: 4, y: 10, width: 1, height: 12 }, selectionRects: [],
    }); });
    fireEvent.keyDown(input.textarea, { key: 'ArrowDown' });
    fireEvent.keyUp(input.textarea, { key: 'ArrowDown' });
    await input.waitForSubmitted(1);
    const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey: true, bubbles: true, cancelable: true });
    act(() => { input.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(true);
    expect(input.submitted).toEqual(['navigate']);
    await act(async () => {
      const nested = { story: 'body', paraId: 'nested', offset: 0 };
      input.session.state.editState = { ...input.snapshot.editState!, toolbar: {
        ...PLAIN_CONTEXT, paraId: 'nested', paragraphProperties: { numPr: { numId: 1, ilvl: 1 } },
      } };
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor: nested, focus: nested });
      await input.entries[0]!.ticket.ack;
    });
    expect(input.submitted).toEqual(['navigate', 'changeIndent']);
    expect(input.entries[1]!.payload).toEqual({ direction: 'decrease', preserveNumbering: true });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
  } finally {
    input.unmount();
    input.admission.dispose();
  }
});

test('body Tab leaves modified, composing and read-only keys alone', async () => {
  const input = mount();
  for (const modifier of ['ctrlKey', 'metaKey', 'altKey']) {
    const tab = new KeyboardEvent('keydown', { key: 'Tab', [modifier]: true, bubbles: true, cancelable: true });
    act(() => { input.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(false);
  }
  fireEvent.compositionStart(input.textarea);
  fireEvent.keyDown(input.textarea, { key: 'Tab', isComposing: true });
  expect(input.submitted).toEqual([]);
  input.unmount();
  const readonly = mount(true);
  for (const shiftKey of [false, true]) {
    const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey, bubbles: true, cancelable: true });
    await act(async () => { readonly.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(false);
  }
  expect(readonly.submitted).toEqual([]);
});

test('Escape then Tab allows focus navigation in either direction and consumes the escape', async () => {
  for (const shiftKey of [false, true]) {
    const input = mount();
    const point = { story: 'body', paraId: 'p1', offset: 0 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.toolbar = { ...PLAIN_CONTEXT, paraId: 'p1', paragraphProperties: { numPr: { numId: 1, ilvl: 1 } } };
    fireEvent.keyDown(input.textarea, { key: 'Escape' });
    fireEvent.keyUp(input.textarea, { key: 'Escape' });
    if (shiftKey) fireEvent.keyDown(input.textarea, { key: 'Shift' });
    const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey, bubbles: true, cancelable: true });
    await act(async () => { input.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(false);
    expect(input.submitted).toEqual([]);
    const next = new KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true });
    act(() => { input.textarea.dispatchEvent(next); });
    expect(next.defaultPrevented).toBe(true);
    expect(input.submitted).toEqual(['changeIndent']);
    input.unmount();
  }
});

test('keys, input and pointer interactions disarm Escape before Tab', () => {
  for (const interaction of ['key', 'beforeinput', 'input', 'pointer'] as const) {
    const input = mount();
    fireEvent.keyDown(input.textarea, { key: 'Escape' });
    if (interaction === 'key') fireEvent.keyDown(input.textarea, { key: 'ArrowLeft' });
    else if (interaction === 'beforeinput') beforeinput(input.textarea, 'insertText', 'a');
    else if (interaction === 'input') fireEvent.input(input.textarea, { inputType: 'insertText', target: { value: 'a' } });
    else fireEvent.pointerDown(document.body);
    const tab = new KeyboardEvent('keydown', { key: 'Tab', bubbles: true, cancelable: true });
    act(() => { input.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(true);
    input.unmount();
  }
});

test('Shift Tab in a body paragraph keeps the focus, changes nothing and admits following text', async () => {
  const input = mount();
  const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey: true, bubbles: true, cancelable: true });
  act(() => { input.textarea.dispatchEvent(tab); });
  expect(tab.defaultPrevented).toBe(true);
  expect(input.admission.getSnapshot().tail).toBeFalsy();
  fireEvent.keyUp(input.textarea, { key: 'Tab' });
  beforeinput(input.textarea, 'insertText', 'b');
  await input.waitForSubmitted(1);
  expect(input.submitted).toEqual(['insertText']);
  expect(input.entries[0]!.payload).toEqual({ text: 'b' });
});

test('the document input is described by how to leave it, without announcing it while typing', async () => {
  const description = ({ textarea }: { textarea: HTMLTextAreaElement }) => {
    const id = textarea.getAttribute('aria-describedby');
    return id === null ? null : document.getElementById(id);
  };
  const input = mount();
  const hint = description(input)!;
  expect(hint.textContent).toBe('To move focus out of the document, press and release Escape, then press Tab, or Shift and Tab together to go back.');
  expect(hint.hidden).toBe(true);
  expect(hint.closest('[aria-live], [role="status"], [role="alert"]')).toBeNull();
  beforeinput(input.textarea, 'insertText', 'a');
  await input.waitForSubmitted(1);
  expect(description(input)).toBe(hint);
  input.unmount();
  expect(description(mount(true))).toBeNull();
});

test('Escape then Shift Tab in a body paragraph allows backward focus navigation', () => {
  const input = mount();
  fireEvent.keyDown(input.textarea, { key: 'Escape' });
  const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey: true, bubbles: true, cancelable: true });
  act(() => { input.textarea.dispatchEvent(tab); });
  expect(tab.defaultPrevented).toBe(false);
  expect(input.submitted).toEqual([]);
});

test('table_tab_and_shift_tab_navigate_behind_pending_edits', () => {
  const input = mount();
  input.snapshot.editState!.tableContext = {
    story: 'cell', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 1, columnCount: 1,
    hasMultiCellSelection: false, canSplitCell: false,
  };
  beforeinput(input.textarea, 'insertText', 'x');
  const tab = new KeyboardEvent('keydown', { key: 'Tab', code: 'Tab', bubbles: true, cancelable: true });
  act(() => { input.textarea.dispatchEvent(tab); });
  expect(tab.defaultPrevented).toBe(true);
  beforeinput(input.textarea, 'insertText', '\t');
  fireEvent.input(input.textarea, { inputType: 'insertText', target: { value: '\t' } });
  fireEvent.keyUp(input.textarea, { key: 'Tab' });
  beforeinput(input.textarea, 'insertText', 'y');
  const shiftTab = new KeyboardEvent('keydown', {
    key: 'Tab', code: 'Tab', shiftKey: true, bubbles: true, cancelable: true,
  });
  act(() => { input.textarea.dispatchEvent(shiftTab); });
  expect(shiftTab.defaultPrevented).toBe(true);
  expect(input.submitted).toEqual(['insertText', 'navigateCell', 'insertText', 'navigateCell']);
  expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'x' },
    { direction: 'forward', extend: false, createLastRow: true }, { text: 'y' },
    { direction: 'backward', extend: false, createLastRow: false }]);
  expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
  expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
  input.unmount();
});

test('d2b_readonly_admits_navigation_only', () => {
  const { textarea, admission, submitted } = mount(true);
  fireEvent.keyDown(textarea, { key: 'ArrowRight' });
  fireEvent.keyUp(textarea, { key: 'ArrowRight' });
  fireEvent.keyDown(textarea, { key: 'Backspace' });
  beforeinput(textarea, 'deleteContentBackward');
  fireEvent.keyUp(textarea, { key: 'Backspace' });
  beforeinput(textarea, 'insertText', 'x');
  fireEvent.input(textarea, { inputType: 'insertText', target: { value: 'x' } });
  fireEvent.paste(textarea, { clipboardData: { getData: () => 'paste' } });
  fireEvent.keyDown(textarea, { key: 'b', ctrlKey: true });
  submitFormattingIntent(admission, { kind: 'toggleMark', payload: { mark: { type: 'bold' } } });
  admitIntent(admission, { kind: 'selectPoint', payload: {
    page: { pageId: '1', pageIndex: 0 }, x: 0, y: 0, layoutRevision: 1, frameEpoch: 1,
    clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  } });
  expect(submitted).toEqual(['navigate', 'selectPoint']);
});

test('readonly_transition_preserves_navigation_and_blocks_browser_mutations', () => {
  const input = mount();
  act(() => { input.admission.setReadOnly(true); });
  expect(input.textarea.readOnly).toBe(true);
  fireEvent.keyDown(input.textarea, { key: 'ArrowRight' });
  fireEvent.keyUp(input.textarea, { key: 'ArrowRight' });
  fireEvent.keyDown(input.textarea, { key: 'ArrowRight', shiftKey: true });
  fireEvent.keyUp(input.textarea, { key: 'ArrowRight', shiftKey: true });
  beforeinput(input.textarea, 'insertText', 'blocked');
  fireEvent.keyDown(input.textarea, { key: 'Backspace' });
  fireEvent.keyUp(input.textarea, { key: 'Backspace' });
  fireEvent.paste(input.textarea, { clipboardData: { getData: () => 'blocked' } });
  fireEvent.keyDown(input.textarea, { key: 'b', ctrlKey: true });
  expect(input.submitted).toEqual(['setReadOnly', 'navigate', 'navigate']);
  expect(input.entries[1]!.payload).toEqual({ unit: 'character', direction: 'forward', extend: false });
  expect(input.entries[2]!.payload).toEqual({ unit: 'character', direction: 'forward', extend: true });
  expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
  expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
  input.unmount();
  input.admission.dispose();
});

test('d2b_modifier_deletion_preserves_selected_ranges', async () => {
  const selection: DocxCommandSelection = {
    anchor: { story: 'body', paraId: 'worker-range', offset: 2 },
    focus: { story: 'body', paraId: 'worker-range', offset: 5 },
  };
  for (const modifier of ['ctrlKey', 'altKey', 'metaKey']) {
    for (const key of ['Backspace', 'Delete']) {
      const input = mount();
      input.snapshot.workerSelection = input.session.state.selection = selection;
      fireEvent.keyDown(input.textarea, { key, [modifier]: true });
      beforeinput(input.textarea, key === 'Backspace' ? 'deleteWordBackward' : 'deleteWordForward');
      fireEvent.input(input.textarea, { inputType: key === 'Backspace' ? 'deleteWordBackward' : 'deleteWordForward' });
      expect(input.submitted).toEqual([key === 'Backspace' ? 'deleteBackward' : 'deleteForward']);
      expect(input.snapshot.workerSelection).toBe(selection);
      input.unmount();
    }
  }
  for (const inputType of ['deleteWordBackward', 'deleteWordForward', 'deleteSoftLineBackward', 'deleteSoftLineForward']) {
    const input = mount();
    input.snapshot.workerSelection = input.session.state.selection = selection;
    beforeinput(input.textarea, inputType);
    expect(input.submitted).toEqual([inputType.endsWith('Backward') ? 'deleteBackward' : 'deleteForward']);
    input.unmount();
  }
  for (const selected of [false, true]) {
    const input = mount();
    input.snapshot.workerSelection = input.session.state.selection = {
      anchor: selection.anchor, focus: selection.anchor,
    };
    admitIntent(input.admission, { kind: 'insertText', payload: { text: 'x' } });
    fireEvent.keyDown(input.textarea, { key: 'Backspace', ctrlKey: true });
    fireEvent.keyUp(input.textarea, { key: 'Backspace' });
    fireEvent.keyDown(input.textarea, { key: 'ArrowRight' });
    expect(input.submitted).toEqual(['insertText']);
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, selected ? selection : {
      anchor: selection.focus, focus: selection.focus,
    });
    await input.waitForSubmitted(selected ? 3 : 4);
    expect(input.submitted).toEqual(selected ? ['insertText', 'deleteBackward', 'navigate']
      : ['insertText', 'navigate', 'deleteBackward', 'navigate']);
    for (let i = 1; i < input.entries.length; i += 1) {
      expect(input.entries[i]!.options.after).toBe(input.entries[i - 1]!.ticket);
    }
    input.unmount();
  }
});

test('d2b_multiline_paste_forms_one_ordered_chain', () => {
  for (const source of ['paste', 'beforeinput', 'input']) {
    const input = mount();
    admitIntent(input.admission, { kind: 'insertText', payload: { text: 'x' } });
    const text = 'a\r\nb\n\nc\rd\u2028e\u2029f\u000B';
    if (source === 'paste') fireEvent.paste(input.textarea, { clipboardData: { getData: () => text } });
    else if (source === 'beforeinput') beforeinput(input.textarea, 'insertFromPaste', text);
    else fireEvent.input(input.textarea, { inputType: 'insertFromPaste', target: { value: text } });
    beforeinput(input.textarea, 'insertText', 'z');
    expect(input.submitted).toEqual([
      'insertText', 'replaceSelection', 'paragraphBreak', 'insertText', 'paragraphBreak',
      'paragraphBreak', 'insertText', 'paragraphBreak', 'insertText', 'paragraphBreak',
      'insertText', 'paragraphBreak', 'insertText', 'paragraphBreak', 'insertText',
    ]);
    expect(input.entries.flatMap(({ payload }) => 'text' in payload ? [payload.text] : [])).toEqual([
      'x', 'a', 'b', 'c', 'd', 'e', 'f', 'z',
    ]);
    for (let i = 1; i < input.entries.length; i += 1) {
      expect(input.entries[i]!.options.after).toBe(input.entries[i - 1]!.ticket);
    }
    expect(input.entries.slice(1, -1).every(({ options }) => options.fence)).toBe(true);
    input.unmount();
  }
});

test('a forbidden-only IME commit at a caret sends and recovers nothing', () => {
  const recovered: string[] = [];
  const input = mount(false, { onRecoverableText: text => recovered.push(text) });
  const point = { story: 'body', paraId: 'p1', offset: 2 };
  input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
  pasteWith(input, '', '\f');
  fireEvent.compositionStart(input.textarea);
  fireEvent.compositionUpdate(input.textarea, { data: '\u0001' });
  fireEvent.compositionEnd(input.textarea, { data: '\u0001' });
  expect(input.submitted).toEqual([]);
  expect(recovered).toEqual([]);
});

test('d2b_terminal_failure_settles_admission_and_recovers_composition_text', async () => {
  const recovered: string[] = [];
  const phases: string[] = [];
  const input = mount(false, {
    onRecoverableText: (text) => recovered.push(text),
    onCompositionChange: (state) => { if (state) phases.push(state.phase); },
  });
  fireEvent.compositionStart(input.textarea);
  fireEvent.compositionUpdate(input.textarea, { data: '日本語' });
  fireEvent.compositionEnd(input.textarea, { data: '日本語' });
  expect(input.submitted).toEqual(['replaceSelection']);
  expect(input.admission.getSnapshot().originalUnackedIntents).toBe(1);
  await act(async () => { input.entries[0]!.reject(new Error('Terminal session failure')); });
  expect(input.admission.getSnapshot().originalUnackedIntents).toBe(0);
  expect(input.admission.getSnapshot().tail).toBeUndefined();
  expect(recovered).toEqual(['日本語']);
  expect(phases.at(-1)).toBe('refused');
  expect(input.submitted).toEqual(['replaceSelection']);
});

test('d2b_disposed_composition_recovers_text_and_removes_listeners', () => {
  const recovered: string[] = [];
  const input = mount(false, { onRecoverableText: (text) => recovered.push(text) });
  fireEvent.compositionStart(input.textarea);
  fireEvent.compositionUpdate(input.textarea, { data: 'draft' });
  expect(input.submitted).toEqual(['replaceSelection']);
  const remove = spyOn(input.textarea, 'removeEventListener');
  input.admission.dispose();
  expect(() => input.unmount()).not.toThrow();
  expect(recovered).toEqual(['draft']);
  expect(remove.mock.calls.map(([type]) => type)).toEqual([
    'keydown', 'keyup', 'beforeinput', 'input', 'paste', 'copy', 'cut', 'compositionstart',
    'compositionupdate', 'compositionend', 'blur',
  ]);
  remove.mockRestore();
  expect(() => {
    fireEvent.keyDown(input.textarea, { key: 'Backspace' });
    beforeinput(input.textarea, 'insertText', 'x');
    fireEvent.compositionStart(input.textarea);
    fireEvent.compositionEnd(input.textarea, { data: 'draft' });
    fireEvent.blur(input.textarea);
  }).not.toThrow();
  expect(input.submitted).toEqual(['replaceSelection']);
  expect(recovered).toEqual(['draft']);
});

test('copy and cut use the worker clipboard adapter instead of the empty input value', () => {
  const calls: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { calls.push(cut); } });
  const copy = new Event('copy', { bubbles: true, cancelable: true });
  const cut = new Event('cut', { bubbles: true, cancelable: true });
  act(() => { input.textarea.dispatchEvent(copy); input.textarea.dispatchEvent(cut); });
  expect(calls).toEqual([false, true]);
  expect(copy.defaultPrevented).toBe(true);
  expect(cut.defaultPrevented).toBe(true);
  expect(input.submitted).toEqual([]);
});

test('copy and cut hand the event clipboardData to the adapter while the event is dispatching', () => {
  const seen: Array<DataTransfer | null | undefined> = [];
  const input = mount(false, { onClipboard: async (_cut, data) => { seen.push(data); } });
  const clipboardData = { setData() {}, getData: () => '' } as unknown as DataTransfer;
  for (const type of ['copy', 'cut']) {
    const event = Object.assign(new Event(type, { bubbles: true, cancelable: true }), { clipboardData });
    act(() => { input.textarea.dispatchEvent(event); });
  }
  expect(seen).toEqual([clipboardData, clipboardData]);
});

test('Shift+Delete deletes forward when pending typing collapses the selection', async () => {
  const cuts: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { cuts.push(cut); } });
  const start = { story: 'body', paraId: 'paragraph', offset: 0 };
  const end = { ...start, offset: 2 };
  try {
    input.snapshot.workerSelection = input.session.state.selection = { anchor: start, focus: end };
    beforeinput(input.textarea, 'insertText', 'x');
    expect(fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true })).toBe(false);
    expect(input.submitted).toEqual(['insertText']);

    const caret = { ...start, offset: 1 };
    await act(async () => {
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor: caret, focus: caret });
    });
    expect(input.submitted).toEqual(['insertText', 'deleteForward']);
    expect(input.entries[1]!.payload).toEqual({});
    expect(input.entries[1]!.options.fence).toBe(false);
    expect(cuts).toEqual([]);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('Shift+Delete precedes navigation pressed while typing is pending', async () => {
  const cuts: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { cuts.push(cut); } });
  const start = { story: 'body', paraId: 'paragraph', offset: 1 };
  const afterTyping = { ...start, offset: 2 };
  const selection = { anchor: afterTyping, focus: afterTyping };
  try {
    input.snapshot.workerSelection = input.session.state.selection = { anchor: start, focus: start };
    beforeinput(input.textarea, 'insertText', 'x');
    expect(fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true })).toBe(false);
    fireEvent.keyUp(input.textarea, { key: 'Delete', shiftKey: true });
    fireEvent.keyDown(input.textarea, { key: 'ArrowLeft' });
    fireEvent.keyUp(input.textarea, { key: 'ArrowLeft' });
    expect(input.submitted).toEqual(['insertText']);

    await act(async () => {
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, selection);
    });
    expect(input.submitted.slice(0, 2)).toEqual(['insertText', 'deleteForward']);
    const deletion = input.entries[1]!;
    expect(deletion.payload).toEqual({});
    expect(deletion.options.after).toBe(input.entries[0]!.ticket);
    expect(input.session.state.selection).toEqual(selection);

    await act(async () => {
      deletion.settle({ status: 'applied', seq: 2 }, selection);
    });
    expect(input.submitted).toEqual(['insertText', 'deleteForward', 'navigate']);
    expect(input.entries[2]!.payload).toEqual({ unit: 'character', direction: 'backward', extend: false });
    expect(input.entries[2]!.options.after).toBe(deletion.ticket);
    expect(cuts).toEqual([]);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('Shift+Delete keeps later typing behind a pending range cut', async () => {
  const anchor = { story: 'body', paraId: 'paragraph', offset: 1 };
  const focus = { ...anchor, offset: 2 };
  const selection = { anchor, focus };
  const cuts: boolean[] = [];
  let finishCopy!: () => void;
  const copying = new Promise<void>((resolve) => { finishCopy = resolve; });
  const input = mount(false, { onClipboard: async (cut, _data, queuedCut) => {
    cuts.push(cut);
    await copying;
    await queuedCut!.deleteSelection(selection);
  } });
  try {
    input.snapshot.workerSelection = input.session.state.selection = { anchor, focus: anchor };
    fireEvent.keyDown(input.textarea, { key: 'ArrowRight', shiftKey: true });
    fireEvent.keyUp(input.textarea, { key: 'ArrowRight', shiftKey: true });
    fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true });
    fireEvent.keyUp(input.textarea, { key: 'Delete', shiftKey: true });
    beforeinput(input.textarea, 'insertText', 'z');
    expect(input.submitted).toEqual(['navigate']);

    await act(async () => {
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, selection);
    });
    expect(cuts).toEqual([true]);
    expect(input.submitted).toEqual(['navigate']);

    await act(async () => { finishCopy(); });
    expect(input.submitted).toEqual(['navigate', 'replaceSelection']);
    const deletion = input.entries[1]!;
    expect(deletion.payload).toEqual({ text: '', cut: true, selection });
    expect(deletion.options.after).toBe(input.entries[0]!.ticket);

    await act(async () => {
      deletion.settle({ status: 'applied', seq: 2 }, { anchor, focus: anchor });
    });
    expect(input.submitted).toEqual(['navigate', 'replaceSelection', 'insertText']);
    expect(input.entries[2]!.options.after).toBe(deletion.ticket);
  } finally { finishCopy(); input.unmount(); input.admission.dispose(); }
});

test('Ctrl+X keeps its place in the input while its words are read, and deletes nothing at a caret', async () => {
  const caret = { story: 'body', paraId: 'paragraph', offset: 1 };
  const words = { anchor: caret, focus: { ...caret, offset: 3 } };
  for (const selected of [true, false]) {
    const cuts: boolean[] = [];
    let finishCopy!: () => void;
    const copying = new Promise<void>((resolve) => { finishCopy = resolve; });
    const input = mount(false, { clipboardReady: () => false, onClipboard: async (cut, _data, queuedCut) => {
      cuts.push(cut);
      await copying;
      await queuedCut!.deleteSelection(words);
    } });
    try {
      input.snapshot.workerSelection = input.session.state.selection = selected ? words : { anchor: caret, focus: caret };
      fireEvent.keyDown(input.textarea, { key: 'b', ctrlKey: true });
      fireEvent.keyUp(input.textarea, { key: 'b', ctrlKey: true });
      fireEvent.cut(input.textarea);
      beforeinput(input.textarea, 'insertText', 'z');
      await act(async () => { input.entries[0]!.settle({ status: 'applied', seq: 1 }, input.session.state.selection!); });
      expect(cuts).toEqual(selected ? [true] : []);
      if (selected) {
        expect(input.submitted).toEqual(['toggleMark']);
        await act(async () => { finishCopy(); });
        expect(input.submitted).toEqual(['toggleMark', 'replaceSelection']);
        expect(input.entries[1]!.payload).toEqual({ text: '', cut: true, selection: words });
        await act(async () => { input.entries[1]!.settle({ status: 'applied', seq: 2 }, { anchor: caret, focus: caret }); });
      }
      expect(input.submitted).toEqual(['toggleMark', ...(selected ? ['replaceSelection'] : []), 'insertText']);
      expect(input.entries.at(-1)!.options.after).toBe(input.entries.at(-2)!.ticket);
    } finally { finishCopy(); input.unmount(); input.admission.dispose(); }
  }
});

test('words that the clipboard did not take stay, whatever was pressed behind the cut', async () => {
  const anchor = { story: 'body', paraId: 'paragraph', offset: 1 }, focus = { ...anchor, offset: 3 };
  const key = (name: string, more = {}) => (input: ReturnType<typeof mount>) => {
    fireEvent.keyDown(input.textarea, { key: name, ...more });
    fireEvent.keyUp(input.textarea, { key: name, ...more });
  };
  const z = (input: ReturnType<typeof mount>) => { key('z')(input); beforeinput(input.textarea, 'insertText', 'z'); };
  const paste = (input: ReturnType<typeof mount>) => { fireEvent.paste(input.textarea, { clipboardData: {
    getData: (type: string) => type === 'text/plain' ? 'P' : '', types: ['text/plain'], files: [], items: [] } }); };
  const end = ['navigate', { unit: 'character', direction: 'forward', extend: false }], typed = ['insertText', { text: 'z' }], bold = ['toggleMark', { mark: { type: 'bold' } }];
  const extend = ['navigate', { unit: 'character', direction: 'forward', extend: true }];
  // The keys behind the cut, what the worker is sent for them, and where the selection is after the first of it.
  const cases: Record<string, [((input: ReturnType<typeof mount>) => void)[], unknown[], DocxCommandSelection?]> = {
    nothing: [[], []],
    letter: [[z], [end, typed]],
    'Shift+Delete': [[key('Delete', { shiftKey: true })], []],
    'Shift+Delete, letter': [[key('Delete', { shiftKey: true }), z], [end, typed]],
    Backspace: [[key('Backspace')], []],
    'Backspace, letter': [[key('Backspace'), z], [end, typed]],
    'Ctrl+Backspace, letter': [[key('Backspace', { ctrlKey: true }), z], [end, typed]],
    'Ctrl+B, letter': [[key('b', { ctrlKey: true }), z], [bold, end, typed]],
    'Shift+Right, letter': [[key('ArrowRight', { shiftKey: true }), z], [extend, end, typed], { anchor: focus, focus: { ...anchor, offset: 2 } }],
    'Shift+Right to a caret, letter': [[key('ArrowRight', { shiftKey: true }), z], [extend, typed], { anchor: focus, focus }],
    'Shift+Right to a caret, paste': [[key('ArrowRight', { shiftKey: true }), paste], [extend, ['replaceSelection', { text: 'P' }]], { anchor: focus, focus }],
    'Right, letter': [[key('ArrowRight'), z], [end, typed]],
    Enter: [[key('Enter')], [end, ['paragraphBreak', {}]]],
    paste: [[paste], [end, ['replaceSelection', { text: 'P' }]]],
    'an equation': [[(input) => void admitIntent(input.admission, { kind: 'insertEquation', payload: { omml: '<m:oMath/>' } })], [end, ['insertEquation', { omml: '<m:oMath/>' }]]],
    // Undo leaves a selection of its own.
    'Ctrl+Z, letter': [[key('z', { ctrlKey: true }), z], [['undo', {}], typed]],
  };
  for (const [name, [pressed, sent, selection]] of Object.entries(cases)) {
    const input = mount(false, { clipboardReady: () => false, onClipboard: async () => {} });
    try {
      // A selection made backwards.
      input.snapshot.workerSelection = input.session.state.selection = { anchor: focus, focus: anchor };
      fireEvent.cut(input.textarea);
      for (const press of pressed) press(input);
      for (let turn = 0, settled = 0; turn < 10; turn++) await act(async () => {
        for (; settled < input.entries.length; settled++) input.entries[settled]!.settle({ status: 'applied', seq: settled + 1 }, settled === 0 ? selection : undefined);
      });
      const got: unknown[] = input.submitted.map((kind, index) => [kind, input.entries[index]!.payload]);
      expect([name, got]).toEqual([name, sent]);
    } finally { input.unmount(); input.admission.dispose(); }
  }
});

test('a paste behind a cut that the clipboard has taken is given what the clipboard holds now', async () => {
  const anchor = { story: 'body', paraId: 'paragraph', offset: 1 }, words = { anchor, focus: { ...anchor, offset: 3 } };
  const input = mount(false, { clipboardReady: () => false, onClipboard: async (_cut, _data, queuedCut) => { await queuedCut!.deleteSelection(words, { text: 'cut', fragment: null }); } });
  try {
    input.snapshot.workerSelection = input.session.state.selection = words;
    fireEvent.cut(input.textarea);
    await act(async () => {});
    expect(input.submitted).toEqual(['replaceSelection']);
    // Somebody copies elsewhere before the worker has answered the deletion.
    fireEvent.paste(input.textarea, { clipboardData: { getData: (type: string) => type === 'text/plain' ? 'newer' : '', types: ['text/plain'], files: [], items: [] } });
    await act(async () => { input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor, focus: anchor }); });
    expect(input.entries[1]!.payload).toEqual({ text: 'newer' });
  } finally { input.unmount(); input.admission.dispose(); }
});

test('a cut that waits for its words strikes them while suggesting', async () => {
  const anchor = { story: 'body', paraId: 'paragraph', offset: 1 }, words = { anchor, focus: { ...anchor, offset: 3 } };
  const input = mount(false, { clipboardReady: () => false, onClipboard: async (_cut, _data, queuedCut) => { await queuedCut!.deleteSelection(words); } });
  try {
    input.admission.setSuggesting?.('Ada');
    input.snapshot.workerSelection = input.session.state.selection = words;
    fireEvent.cut(input.textarea);
    await act(async () => {});
    expect(input.submitted).toEqual(['replaceSelection']);
    expect(input.entries[0]!.payload).toEqual({ text: '', cut: true, selection: words, suggesting: { name: 'Ada', date: expect.any(String) } });
  } finally { input.unmount(); input.admission.dispose(); }
});

test('a paste right behind a cut pastes the words of the cut, and the clipboard it was given when there was none', async () => {
  const anchor = { story: 'body', paraId: 'paragraph', offset: 1 }, words = { anchor, focus: { ...anchor, offset: 3 } };
  const clipboardData = { getData: (type: string) => type === 'text/plain' ? 'old' : '', types: ['text/plain'], files: [], items: [] } as unknown as DataTransfer;
  for (const [taken, pasted] of [[true, 'new'], [false, 'old']] as const) {
    let finishCopy!: () => void;
    const copying = new Promise<void>((resolve) => { finishCopy = resolve; });
    const input = mount(false, { clipboardReady: () => false, onClipboard: async (_cut, _data, queuedCut) => {
      await copying;
      if (taken) await queuedCut!.deleteSelection(words, { text: 'new', fragment: null });
    } });
    try {
      input.snapshot.workerSelection = input.session.state.selection = words;
      fireEvent.cut(input.textarea);
      fireEvent.paste(input.textarea, { clipboardData });
      await act(async () => { finishCopy(); });
      if (taken) await act(async () => { input.entries[0]!.settle({ status: 'applied', seq: 1 }, { anchor, focus: anchor }); });
      expect(input.submitted).toEqual([taken ? 'replaceSelection' : 'navigate', 'replaceSelection']);
      expect(input.entries[1]!.payload).toEqual({ text: pasted });
      input.entries[1]!.settle({ status: 'applied', seq: 2 }, { anchor, focus: anchor });
      fireEvent.paste(input.textarea, { clipboardData });
      await act(async () => {});
      expect(input.entries[2]!.payload).toEqual({ text: 'old' });
    } finally { finishCopy(); input.unmount(); input.admission.dispose(); }
  }
});

test('a cut over selected cells copies them, and what is typed behind it leaves the cells selected', async () => {
  const cuts: boolean[] = [];
  const input = mount(false, { clipboardReady: () => false, onClipboard: async (cut) => { cuts.push(cut); } });
  try {
    const cell = (paraId: string) => ({ story: `body:${paraId}`, paraId, offset: 0 });
    input.snapshot.workerSelection = input.session.state.selection = { anchor: cell('a'), focus: cell('b') };
    input.snapshot.editState!.tableContext = {
      story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
      hasMultiCellSelection: true, canSplitCell: false,
    };
    fireEvent.cut(input.textarea);
    beforeinput(input.textarea, 'insertText', 'z');
    await act(async () => {});
    expect(cuts).toEqual([true]);
    expect(input.submitted).toEqual(['insertText']);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('a cut whose words are ready fills the clipboard at once', () => {
  const cuts: [boolean, boolean][] = [];
  const input = mount(false, { clipboardReady: () => true, onClipboard: async (cut, _data, queuedCut) => { cuts.push([cut, queuedCut !== undefined]); } });
  try {
    fireEvent.cut(input.textarea);
    expect(cuts).toEqual([[true, false]]);
    expect(input.submitted).toEqual([]);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('Shift+Delete copies highlighted table cells without deleting them', () => {
  const cuts: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { cuts.push(cut); } });
  try {
    const point = { story: 'body', paraId: 'cell', offset: 1 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.tableContext = {
      story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
      hasMultiCellSelection: true, canSplitCell: false,
    };
    expect(fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true })).toBe(false);
    expect(cuts).toEqual([true]);
    expect(input.submitted).toEqual([]);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('Shift+Delete at a single caret in a cell deletes forward', () => {
  const cuts: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { cuts.push(cut); } });
  try {
    const point = { story: 'body', paraId: 'cell', offset: 1 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.tableContext = {
      story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
      hasMultiCellSelection: false, canSplitCell: false,
    };
    expect(fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true })).toBe(false);
    expect(cuts).toEqual([]);
    expect(input.submitted).toEqual(['deleteForward']);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('Shift+Delete over highlighted cells while typing is pending submits no delete', async () => {
  const cuts: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { cuts.push(cut); } });
  try {
    const point = { story: 'body', paraId: 'cell', offset: 1 };
    const selection = { anchor: point, focus: point };
    input.snapshot.workerSelection = input.session.state.selection = selection;
    input.snapshot.editState!.tableContext = {
      story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
      hasMultiCellSelection: true, canSplitCell: false,
    };
    beforeinput(input.textarea, 'insertText', 'x');
    expect(fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true })).toBe(false);
    expect(input.submitted).toEqual(['insertText']);
    await act(async () => {
      input.entries[0]!.settle({ status: 'applied', seq: 1 }, selection);
    });
    expect(cuts).toEqual([true]);
    expect(input.submitted).toEqual(['insertText']);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('Shift+Delete over selected cells of a header table deletes forward', () => {
  const cuts: boolean[] = [];
  const input = mount(false, { onClipboard: async (cut) => { cuts.push(cut); } });
  try {
    const point = { story: 'hf:rIdHeader:t0:r0c0', paraId: 'cell', offset: 1 };
    input.snapshot.workerSelection = input.session.state.selection = { anchor: point, focus: point };
    input.snapshot.editState!.tableContext = {
      story: 'hf:rIdHeader', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2,
      hasMultiCellSelection: true, canSplitCell: false,
    };
    expect(fireEvent.keyDown(input.textarea, { key: 'Delete', shiftKey: true })).toBe(false);
    expect(cuts).toEqual([]);
    expect(input.submitted).toEqual(['deleteForward']);
  } finally { input.unmount(); input.admission.dispose(); }
});

test('worker input enables spelling and follows acknowledged caret geometry', () => {
  const input = mount();
  expect(input.textarea.getAttribute('spellcheck')).toBe('true');
  act(() => { input.viewStore.installFrameGeometry({ identity: input.snapshot.identity, coversThroughSeq: 0,
    frameEpoch: 1, layoutRevision: 1, pages: [], selectionRects: [], caret: { x: 32, y: 72, width: 1, height: 18 } }); });
  input.refresh();
  expect(input.textarea.style.left).toBe('32px');
  expect(input.textarea.style.top).toBe('72px');
  fireEvent.compositionStart(input.textarea);
  fireEvent.input(input.textarea, { inputType: 'insertCompositionText', isComposing: true, target: { value: 'かな' } });
  act(() => { input.viewStore.installFrameGeometry({ ...input.snapshot.geometry!, frameEpoch: 2,
    caret: { x: 90, y: 120, width: 1, height: 18 } }); });
  input.refresh();
  expect(input.textarea.value).toBe('かな');
  expect(input.textarea.style.left).toBe('32px');
});

test('reads wait for active composition to settle before flushing accepted input', async () => {
  const input = mount();
  fireEvent.compositionStart(input.textarea);
  let settled = false;
  const wait = input.admission.whenCompositionSettled!().then(() => { settled = true; });
  await Promise.resolve();
  expect(settled).toBe(false);
  fireEvent.compositionEnd(input.textarea, { data: '語' });
  await wait;
  expect(settled).toBe(true);
  expect(input.submitted).toEqual(['replaceSelection']);
});

test('read-only table Tab allows focus navigation without submitting commands', () => {
  const input = mount(true);
  input.snapshot.editState!.tableContext = {
    story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0, rowCount: 1, columnCount: 2,
    hasMultiCellSelection: false, canSplitCell: false,
  };
  for (const shiftKey of [false, true]) {
    const tab = new KeyboardEvent('keydown', { key: 'Tab', shiftKey, bubbles: true, cancelable: true });
    act(() => { input.textarea.dispatchEvent(tab); });
    expect(tab.defaultPrevented).toBe(false);
  }
  expect(input.submitted).toEqual([]);
  input.unmount();
});

test('history keyboard and browser events share admission without duplicate commands', () => {
  const input = mount();
  fireEvent.keyDown(input.textarea, { key: 'z', ctrlKey: true });
  beforeinput(input.textarea, 'historyUndo');
  fireEvent.keyUp(input.textarea, { key: 'z' });
  fireEvent.keyDown(input.textarea, { key: 'z', metaKey: true, shiftKey: true });
  beforeinput(input.textarea, 'historyRedo');
  fireEvent.keyUp(input.textarea, { key: 'z' });
  fireEvent.keyDown(input.textarea, { key: 'y', ctrlKey: true });
  fireEvent.keyUp(input.textarea, { key: 'y' });
  beforeinput(input.textarea, 'historyUndo');
  expect(input.submitted).toEqual(['undo', 'redo', 'redo', 'undo']);
});

test('table Tab delegates to the shell controller and leaves modified or composing Tab alone', () => {
  const directions: string[] = [];
  const input = mount(false, { onNavigateCell: direction => { directions.push(direction); } });
  input.snapshot.editState!.tableContext = { story: 'body', tableIndex: 0, rowIndex: 0, columnIndex: 0,
    rowCount: 1, columnCount: 2, hasMultiCellSelection: false, canSplitCell: false };
  fireEvent.keyDown(input.textarea, { key: 'Tab' });
  fireEvent.keyDown(input.textarea, { key: 'Tab', shiftKey: true });
  fireEvent.keyDown(input.textarea, { key: 'Tab', ctrlKey: true });
  fireEvent.compositionStart(input.textarea);
  fireEvent.keyDown(input.textarea, { key: 'Tab', isComposing: true });
  expect(directions).toEqual(['forward', 'backward']);
  expect(input.submitted).toEqual([]);
});

function tableFragment(): DocxClipboardFragment {
  return {
    paragraphs: [{
      tables: [{
        tblPr: { width: 9360, widthType: 'dxa' },
        grid: [],
        rows: [{ trPr: {}, cells: [{ tcPr: {}, content: [{ kind: 'text', text: 'Cell' }, { kind: 'pilcrow' }] }] }],
      }],
      text: '',
    }],
  };
}

function pasteWith(input: { textarea: HTMLTextAreaElement }, html: string, text: string, files?: File[]) {
  fireEvent.paste(input.textarea, { clipboardData: { files, getData: (type: string) => type === 'text/html' ? html : text } });
}

test('paste_html_table_calls_onPasteFragment_and_suppresses_text_intents', () => {
  const seen: Array<{ fragment: DocxClipboardFragment; inputTime: number }> = [];
  const input = mount(false, { onPasteFragment: (fragment, inputTime) => { seen.push({ fragment, inputTime }); return true; } });
  try {
    const fragment = tableFragment();
    pasteWith(input, clipboardFragmentHtml(fragment), 'fallback');
    expect(seen).toHaveLength(1);
    expect(seen[0]!.fragment).toEqual(fragment);
    expect(input.submitted).toEqual([]);
  } finally {
    input.unmount();
    input.admission.dispose();
  }
});

test('paste_text_only_html_keeps_text_intents', () => {
  let calls = 0;
  const input = mount(false, { onPasteFragment: () => { calls += 1; return true; } });
  try {
    pasteWith(input, '<html><body><p>Hello</p></body></html>', 'Hello');
    expect(calls).toBe(0);
    expect(input.submitted).toEqual(['replaceSelection']);
    expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'Hello' }]);
  } finally {
    input.unmount();
    input.admission.dispose();
  }
});

test('invalid bold HTML bypasses rich paste and submits filtered plain text', () => {
  let calls = 0;
  const input = mount(false, { onPasteFragment: () => { calls += 1; return true; } });
  try {
    const html = '<p><strong>Ri\u0001ch</strong></p>';
    expect(new DOMParser().parseFromString(html, 'text/html').body.textContent).toContain('Ri\u0001ch');
    expect(parseClipboardHtml(html.replace('\u0001', ''), { formatted: true })).not.toBeNull();
    expect(parseClipboardHtml(html, { formatted: true })).toBeNull();
    pasteWith(input, html, 'A\f😀');
    expect(calls).toBe(0);
    expect(input.submitted).toEqual(['replaceSelection']);
    expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'A😀' }]);
  } finally {
    input.unmount();
    input.admission.dispose();
  }
});

test('paste_fragment_callback_false_falls_back_to_text', () => {
  let calls = 0;
  const input = mount(false, { onPasteFragment: () => { calls += 1; return false; } });
  try {
    pasteWith(input, clipboardFragmentHtml(tableFragment()), 'fallback');
    expect(calls).toBe(1);
    expect(input.submitted).toEqual(['replaceSelection']);
    expect(input.entries.map(({ payload }) => payload)).toEqual([{ text: 'fallback' }]);
  } finally {
    input.unmount();
    input.admission.dispose();
  }
});

function boldFragment(): DocxClipboardFragment {
  return { paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }] };
}

function mountPasteOptions() {
  const host = document.createElement('div');
  host.style.position = 'relative';
  document.body.appendChild(host);
  let hostTop = 100;
  const measured = { count: 0 };
  host.getBoundingClientRect = () => {
    measured.count += 1;
    return { x: 0, y: hostTop, top: hostTop, bottom: hostTop + 600, left: 0, right: 600, width: 600, height: 600, toJSON() {} };
  };
  const recorder: { current: PeerlessPasteRecorder | null } = { current: null };
  const admitted: { current: PeerlessInputAdmission | null } = { current: null };
  const record = (fragment: DocxClipboardFragment, pastedAs?: 'merge') => {
    recorder.current?.(fragment, submitPasteFragment(admitted.current!, fragment, { source: 'paste', fence: true }, () => {}), pastedAs);
  };
  const input = mount(false, {
    caretHostRef: { current: host }, pasteRecorder: recorder,
    onPasteFragment: (fragment) => { record(fragment); return true; },
  });
  admitted.current = input.admission;
  const geometry: PeerlessFrameGeometry = {
    identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
    pages: [], caret: { x: 80, y: 200, width: 1, height: 12 }, selectionRects: [],
  };
  act(() => { input.viewStore.installFrameGeometry(geometry); input.refresh(); });
  let frameEpoch = 1;
  const present = (version: number) => act(() => {
    frameEpoch += 1;
    input.snapshot.version = version;
    input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: input.snapshot.throughSeq, frameEpoch });
    input.refresh();
  });
  const settle = (index: number, status: TicketOutcome['status'], selection?: DocxCommandSelection) => act(async () => {
    input.entries[index]!.settle({ status, seq: index + 1 }, selection);
  });
  return {
    input, recorder, record, present, settle, measured,
    control: () => host.querySelector<HTMLElement>('[data-paste-options]'),
    idle: () => act(() => new Promise<void>((resolve) => { setTimeout(resolve, 50); })),
    moveHost: (top: number) => { hostTop = top; },
    dispose() {
      input.unmount();
      input.admission.dispose();
      host.remove();
    },
  };
}

test('pasting formatted external HTML submits its runs and shows Paste Options', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  try {
    pasteWith(paste.input, '<p><strong>Bold</strong></p>', 'Bold');
    expect(paste.input.submitted).toEqual(['pasteFragment']);
    expect(paste.input.entries[0]!.payload).toMatchObject({ fragment: boldFragment() });
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await waitFor(() => expect(paste.control()).not.toBeNull());
  } finally {
    paste.dispose();
  }
});

test('Paste Options after a merged paste show Merge Formatting as the current choice', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  try {
    act(() => paste.record(boldFragment(), 'merge'));
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await waitFor(() => expect(paste.control()).not.toBeNull());
    act(() => { paste.control()!.querySelector('button')!.click(); });
    await waitFor(() => expect(paste.control()!.querySelector('[role="menuitemradio"]')).not.toBeNull());
    const checked = Array.from(paste.control()!.querySelectorAll('[role="menuitemradio"][aria-checked="true"]'));
    expect(checked.map((item) => item.textContent)).toEqual([expect.stringContaining('Merge Formatting')]);
  } finally {
    paste.dispose();
  }
});

test('a paste recorded from outside the input offers paste options until the next edit', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  try {
    expect(typeof paste.recorder.current).toBe('function');
    act(() => paste.record({ paragraphs: [{ text: 'Plain' }] }));
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
    act(() => paste.record(boldFragment()));
    await paste.settle(1, 'applied', { anchor: end, focus: end });
    paste.present(2);
    await waitFor(() => expect(paste.control() !== null).toBe(true));
    expect(paste.control()!.style.left).toBe('86px');
    expect(paste.control()!.style.top).toBe('316px');
    beforeinput(paste.input.textarea, 'insertText', 'x');
    expect(paste.control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

test('a selection change while a paste is pending leaves no Paste Options control', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  const moved = { story: 'body', paraId: 'b', offset: 0 };
  try {
    act(() => paste.record(boldFragment()));
    admitIntent(paste.input.admission, { kind: 'navigate', payload: { unit: 'document-boundary', direction: 'backward', extend: false } },
      { source: 'selection' });
    expect(paste.input.submitted).toEqual(['pasteFragment', 'navigate']);
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await paste.settle(1, 'applied', { anchor: moved, focus: moved });
    paste.present(1);
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

test('a refused or cancelled paste leaves no Paste Options control, an applied one shows it', async () => {
  for (const status of ['applied', 'refused', 'cancelled'] as const) {
    const paste = mountPasteOptions();
    const end = { story: 'body', paraId: 'a', offset: 4 };
    try {
      act(() => paste.record(boldFragment()));
      await paste.settle(0, status, { anchor: end, focus: end });
      paste.present(1);
      await paste.idle();
      expect(`${status}: ${paste.control() !== null}`).toBe(`${status}: ${status === 'applied'}`);
    } finally {
      paste.dispose();
    }
  }
});

test('a later command presented in the same frame as the paste leaves no Paste Options control', async () => {
  const paste = mountPasteOptions();
  const later = { story: 'body', paraId: 'b', offset: 9 };
  try {
    act(() => paste.record(boldFragment()));
    paste.input.session.submit('navigate', { unit: 'document-boundary', direction: 'forward', extend: false });
    expect(paste.input.submitted).toEqual(['pasteFragment', 'navigate']);
    await act(async () => {
      paste.input.entries[0]!.settle({ status: 'applied', seq: 1 });
      paste.input.entries[1]!.settle({ status: 'applied', seq: 2 }, { anchor: later, focus: later });
    });
    paste.present(1);
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

test('the paste options control follows a window scroll only while it is shown', async () => {
  const paste = mountPasteOptions();
  const control = paste.control;
  try {
    pasteWith(paste.input, clipboardFragmentHtml(boldFragment()), 'Bold');
    expect(paste.input.submitted).toEqual(['pasteFragment']);
    const end = { story: 'body', paraId: 'a', offset: 4 };
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await waitFor(() => expect(control() !== null).toBe(true));
    expect(control()!.style.left).toBe('86px');
    expect(control()!.style.top).toBe('316px');
    act(() => { paste.moveHost(20); fireEvent.scroll(window); });
    expect(control()!.style.top).toBe('236px');
    act(() => { fireEvent.pointerDown(document.body); });
    expect(control() !== null).toBe(false);
    paste.measured.count = 0;
    act(() => { paste.moveHost(60); fireEvent.scroll(window); });
    expect(paste.measured.count).toBe(0);
    expect(control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

function mountPasteChoices() {
  const host = document.createElement('div');
  host.style.position = 'relative';
  document.body.appendChild(host);
  host.getBoundingClientRect = () => ({ x: 0, y: 100, top: 100, bottom: 700, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  const replaced: Array<{ fragment: DocxClipboardFragment; selection: DocxCommandSelection; variant: 'plain' | 'merge' | undefined }> = [];
  const recorder: { current: PeerlessPasteRecorder | null } = { current: null };
  const admitted: { current: PeerlessInputAdmission | null } = { current: null };
  const callbacks: Pick<PeerlessInputProps, 'caretHostRef' | 'pasteRecorder' | 'onPasteFragment' | 'onReplacePasteFragment'> = {
    caretHostRef: { current: host },
    pasteRecorder: recorder,
    onPasteFragment: (fragment) => {
      recorder.current?.(fragment, submitPasteFragment(admitted.current!, fragment, { source: 'paste', fence: true }, () => {}));
      return true;
    },
    onReplacePasteFragment: (fragment, selection, variant) => {
      replaced.push({ fragment, selection, variant });
      return false;
    },
  };
  const input = mount(false, callbacks);
  admitted.current = input.admission;
  const geometry: PeerlessFrameGeometry = {
    identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
    pages: [], caret: { x: 80, y: 200, width: 1, height: 12 }, selectionRects: [],
  };
  act(() => { input.viewStore.installFrameGeometry(geometry); input.refresh(); });
  let frameEpoch = 1;
  const present = (version: number) => act(() => {
    frameEpoch += 1;
    input.snapshot.version = version;
    input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: input.snapshot.throughSeq, frameEpoch });
    input.refresh();
  });
  const settleLast = (status: TicketOutcome['status'], selection: DocxCommandSelection) => act(async () => {
    const index = input.entries.length - 1;
    input.entries[index]!.settle({ status, seq: index + 1 }, selection);
  });
  const end = { story: 'body', paraId: 'a', offset: 4 };
  const control = () => host.querySelector<HTMLElement>('[data-paste-options]');
  return {
    input, replaced, end, control, present, settleLast,
    async offer() {
      pasteWith(input, clipboardFragmentHtml(boldFragment()), 'Bold');
      expect(input.submitted.at(-1)).toBe('pasteFragment');
      await settleLast('applied', { anchor: end, focus: end });
      present(input.snapshot.version + 1);
      await waitFor(() => expect(control() !== null).toBe(true));
    },
    dispose() {
      input.unmount();
      input.admission.dispose();
      host.remove();
    },
  };
}

test('Backspace, undo and redo after a paste each remove the Paste Options control', async () => {
  const edits: Array<[string, (textarea: HTMLTextAreaElement) => void, string]> = [
    ['Backspace', (textarea) => {
      fireEvent.keyDown(textarea, { key: 'Backspace' });
      beforeinput(textarea, 'deleteContentBackward');
      fireEvent.keyUp(textarea, { key: 'Backspace' });
    }, 'deleteBackward'],
    ['undo', (textarea) => {
      fireEvent.keyDown(textarea, { key: 'z', ctrlKey: true });
      fireEvent.keyUp(textarea, { key: 'z' });
    }, 'undo'],
    ['redo', (textarea) => {
      fireEvent.keyDown(textarea, { key: 'y', ctrlKey: true });
      fireEvent.keyUp(textarea, { key: 'y' });
    }, 'redo'],
  ];
  for (const [name, edit, kind] of edits) {
    const choices = mountPasteChoices();
    try {
      await choices.offer();
      edit(choices.input.textarea);
      expect(`${name}: ${choices.input.submitted.at(-1)} ${choices.control() !== null}`).toBe(`${name}: ${kind} false`);
    } finally {
      choices.dispose();
    }
  }
});

test('a formatting command that changes the document after the paste removes the Paste Options control', async () => {
  const choices = mountPasteChoices();
  try {
    await choices.offer();
    act(() => { submitFormattingIntent(choices.input.admission, { kind: 'toggleMark', payload: { mark: { type: 'bold' } } }); });
    expect(choices.input.submitted.at(-1)).toBe('toggleMark');
    await choices.settleLast('applied', { anchor: choices.end, focus: choices.end });
    choices.present(choices.input.snapshot.version + 1);
    expect(choices.control() !== null).toBe(false);
  } finally {
    choices.dispose();
  }
});

test('a remote change that moves the document version removes the Paste Options control', async () => {
  const choices = mountPasteChoices();
  try {
    await choices.offer();
    const submitted = choices.input.submitted.length;
    choices.present(choices.input.snapshot.version + 1);
    expect(choices.input.submitted).toHaveLength(submitted);
    expect(choices.control() !== null).toBe(false);
  } finally {
    choices.dispose();
  }
});

test('a restarted worker at the same document version and caret removes the Paste Options control', async () => {
  const choices = mountPasteChoices();
  try {
    await choices.offer();
    const submitted = choices.input.submitted.length;
    choices.input.snapshot.identity = { ...choices.input.snapshot.identity, incarnation: choices.input.snapshot.identity.incarnation + 1 };
    choices.present(choices.input.snapshot.version);
    expect(choices.input.snapshot.workerSelection?.focus).toEqual(choices.end);
    expect(choices.input.submitted).toHaveLength(submitted);
    expect(choices.control() !== null).toBe(false);
  } finally {
    choices.dispose();
  }
});

test('switching the editor to read-only, as viewing mode does, removes the Paste Options control', async () => {
  const choices = mountPasteChoices();
  try {
    await choices.offer();
    act(() => { choices.input.admission.setReadOnly(true); });
    expect(choices.control() !== null).toBe(false);
  } finally {
    choices.dispose();
  }
});

test('a choice made after the selection moved away from the paste at the same document version replaces nothing', async () => {
  const choices = mountPasteChoices();
  const moved = { story: 'body', paraId: 'b', offset: 9 };
  try {
    await choices.offer();
    fireEvent.click(choices.control()!.querySelector('button')!);
    await waitFor(() => expect(document.activeElement?.closest('[data-paste-options]') != null).toBe(true));
    choices.input.session.submit('navigate', { unit: 'document-boundary', direction: 'forward', extend: false });
    await choices.settleLast('applied', { anchor: moved, focus: moved });
    choices.present(choices.input.snapshot.version);
    expect(choices.control() !== null).toBe(true);
    const textOnly = Array.from(choices.control()!.querySelectorAll('[role="menuitemradio"]'))
      .find((item) => item.textContent?.includes('Keep Text Only'));
    expect(textOnly !== undefined).toBe(true);
    fireEvent.click(textOnly!);
    expect(choices.replaced).toEqual([]);
  } finally {
    choices.dispose();
  }
});

const PASTE_OPTION_LABELS = ['Keep Source Formatting', 'Merge Formatting', 'Keep Text Only'] as const;

function cellTableFragment(cellTexts: readonly string[]): DocxTableFragment {
  const rows: DocxTableFragment['rows'] = [];
  for (const text of cellTexts) rows.push({ trPr: {}, cells: [{ tcPr: {}, content: [{ kind: 'text', text }, { kind: 'pilcrow' }] }] });
  return { tblPr: { width: 9360, widthType: 'dxa' }, grid: [], rows };
}

function mountPasteMenu(options: { pasteOptions?: boolean; replace: 'refuse' | 'submit' }) {
  const host = document.createElement('div');
  host.style.position = 'relative';
  document.body.appendChild(host);
  host.getBoundingClientRect = () => ({ x: 0, y: 100, top: 100, bottom: 700, left: 0, right: 600, width: 600, height: 600, toJSON() {} });
  const replaced: Array<{ fragment: DocxClipboardFragment; variant: 'plain' | 'merge' | undefined }> = [];
  const recorder: { current: PeerlessPasteRecorder | null } = { current: null };
  const admitted: { current: PeerlessInputAdmission | null } = { current: null };
  const submit = (fragment: DocxClipboardFragment) =>
    submitPasteFragment(admitted.current!, fragment, { source: 'paste', fence: true }, () => {});
  const callbacks: Pick<PeerlessInputProps, 'caretHostRef' | 'pasteRecorder' | 'pasteOptions' | 'onPasteFragment' | 'onReplacePasteFragment'> = {
    caretHostRef: { current: host },
    pasteRecorder: recorder,
    ...(options.pasteOptions === undefined ? {} : { pasteOptions: options.pasteOptions }),
    onPasteFragment: (fragment) => {
      recorder.current?.(fragment, submit(fragment));
      return true;
    },
    onReplacePasteFragment: (fragment, selection, variant) => {
      replaced.push({ fragment, variant });
      if (options.replace === 'refuse') return false;
      return submitInputIntent(admitted.current!, { kind: 'replacePasteFragment', payload: {
        fragment, selection, ...(variant === 'plain' ? { plain: true as const } : variant === 'merge' ? { merge: true as const } : {}),
      } }, { source: 'paste', fence: true });
    },
  };
  const input = mount(false, callbacks);
  admitted.current = input.admission;
  const geometry: PeerlessFrameGeometry = {
    identity: input.snapshot.identity, coversThroughSeq: 0, frameEpoch: 1, layoutRevision: 1,
    pages: [], caret: { x: 80, y: 200, width: 1, height: 12 }, selectionRects: [],
  };
  act(() => { input.viewStore.installFrameGeometry(geometry); input.refresh(); });
  let frameEpoch = 1;
  const present = (version: number) => act(() => {
    frameEpoch += 1;
    input.snapshot.version = version;
    input.viewStore.installFrameGeometry({ ...geometry, coversThroughSeq: input.snapshot.throughSeq, frameEpoch });
    input.refresh();
  });
  const end = { story: 'body', paraId: 'a', offset: 4 };
  const control = () => host.querySelector<HTMLElement>('[data-paste-options]');
  const menuItems = () => Array.from(control()?.querySelectorAll('[role="menuitemradio"]') ?? []);
  const label = (item: Element) => PASTE_OPTION_LABELS.find((name) => item.textContent?.includes(name));
  return {
    input, replaced, control,
    async offer(fragment: DocxClipboardFragment, plain: string, route: 'keyboard' | 'context menu') {
      if (route === 'keyboard') pasteWith(input, clipboardFragmentHtml(fragment), plain);
      else act(() => { recorder.current?.(fragment, submit(fragment)); });
      expect(input.submitted.at(-1)).toBe('pasteFragment');
      await act(async () => {
        const index = input.entries.length - 1;
        input.entries[index]!.settle({ status: 'applied', seq: index + 1 }, { anchor: end, focus: end });
      });
      present(input.snapshot.version + 1);
      await waitFor(() => expect(control() !== null).toBe(true));
    },
    present,
    openMenu() { fireEvent.click(control()!.querySelector('button')!); },
    choose(name: typeof PASTE_OPTION_LABELS[number]) {
      const item = menuItems().find((candidate) => label(candidate) === name);
      expect(`${name}: ${item !== undefined}`).toBe(`${name}: true`);
      fireEvent.click(item!);
    },
    offered: () => menuItems().map(label),
    checked: () => menuItems().filter((item) => item.getAttribute('aria-checked') === 'true').map(label),
    menuOpen: () => document.querySelector('[role="menu"]') !== null,
    idle: () => act(() => new Promise<void>((resolve) => { setTimeout(resolve, 50); })),
    dispose() {
      input.unmount();
      input.admission.dispose();
      host.remove();
    },
  };
}

test('Ctrl tapped in a field outside the editor leaves the Paste Options menu closed and focus in that field', async () => {
  const choices = mountPasteMenu({ replace: 'refuse' });
  const outside = document.createElement('input');
  document.body.appendChild(outside);
  try {
    await choices.offer(boldFragment(), 'Bold', 'keyboard');
    act(() => { outside.focus(); });
    expect(document.activeElement === outside).toBe(true);
    fireEvent.keyDown(outside, { key: 'Control' });
    fireEvent.keyUp(outside, { key: 'Control' });
    expect(choices.menuOpen()).toBe(false);
    expect(document.activeElement === outside).toBe(true);
    expect(choices.control() !== null).toBe(true);
  } finally {
    outside.remove();
    choices.dispose();
  }
});

test('Ctrl tapped in the editor input opens the Paste Options menu', async () => {
  const choices = mountPasteMenu({ replace: 'refuse' });
  try {
    await choices.offer(boldFragment(), 'Bold', 'keyboard');
    act(() => { choices.input.textarea.focus(); });
    fireEvent.keyDown(choices.input.textarea, { key: 'Control' });
    fireEvent.keyUp(choices.input.textarea, { key: 'Control' });
    expect(choices.menuOpen()).toBe(true);
    expect(choices.offered()).toEqual([...PASTE_OPTION_LABELS]);
  } finally {
    choices.dispose();
  }
});

for (const route of ['keyboard', 'context menu'] as const) {
  test(`keep text only after a ${route} paste replaces with the text of the pasted fragment, not the clipboard plain text`, async () => {
    const choices = mountPasteMenu({ replace: 'refuse' });
    const fragment: DocxClipboardFragment = { paragraphs: [{ tables: [cellTableFragment(['new'])], text: '' }] };
    try {
      await choices.offer(fragment, 'oldnew', route);
      choices.openMenu();
      choices.choose('Keep Text Only');
      expect(choices.replaced.map(({ fragment: replacement, variant }) => ({ variant, text: replacement.paragraphs.map(({ text }) => text) })))
        .toEqual([{ variant: 'plain', text: ['new'] }]);
    } finally {
      choices.dispose();
    }
  });

  test(`keep text only after a ${route} paste of a table keeps the leading spaces of a cell`, async () => {
    const choices = mountPasteMenu({ replace: 'refuse' });
    const fragment: DocxClipboardFragment = { paragraphs: [{ tables: [cellTableFragment(['  new'])], text: '' }] };
    try {
      await choices.offer(fragment, '  new', route);
      choices.openMenu();
      choices.choose('Keep Text Only');
      expect(choices.replaced.map(({ fragment: replacement, variant }) => ({ variant, text: replacement.paragraphs.map(({ text }) => text) })))
        .toEqual([{ variant: 'plain', text: ['  new'] }]);
    } finally {
      choices.dispose();
    }
  });
}

test('a paste whose text-only form is over the worker paragraph limit offers keep source and merge but not keep text only', async () => {
  const choices = mountPasteMenu({ replace: 'refuse' });
  const fragment: DocxClipboardFragment = { paragraphs: [0, 1].map((table) => ({
    tables: [cellTableFragment(Array.from({ length: 501 }, (_, row) => `table ${table} row ${row}`))], text: '',
  })) };
  try {
    expect(fragment.paragraphs).toHaveLength(2);
    expect(plainTextClipboardFragment(clipboardFragmentPlainText(fragment)).paragraphs.length).toBeGreaterThan(1000);
    await choices.offer(fragment, clipboardFragmentPlainText(fragment), 'context menu');
    choices.openMenu();
    expect(choices.offered()).toEqual(['Keep Source Formatting', 'Merge Formatting']);
  } finally {
    choices.dispose();
  }
});

const PASTE_END = { story: 'body', paraId: 'a', offset: 4 };
const FONT_ENVIRONMENT = { faces: [], chains: {}, families: ['Arial'] };

/** The command the editor sends on its own after a paste that needs another font face. */
function sendFontEnvironment(input: { admission: PeerlessInputAdmission }) {
  return admitIntent(input.admission, { kind: 'setFontEnvironment', payload: FONT_ENVIRONMENT }, { fence: true });
}

function answer(input: ReturnType<typeof mount>, index: number, status: TicketOutcome['status'], selection?: DocxCommandSelection) {
  return act(async () => { input.entries[index]!.settle({ status, seq: index + 1 }, selection); });
}

test('a Paste Options choice made while a command of the editor\'s own is unanswered is applied once it is answered', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    expect(menu.control() !== null).toBe(true);
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment']);
    await answer(menu.input, 1, 'noop');
    await waitFor(() => expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'replacePasteFragment']));
    expect(menu.replaced.map(({ variant }) => variant)).toEqual(['plain']);
    expect(menu.control() !== null).toBe(true);
    menu.openMenu();
    expect(menu.checked()).toEqual(['Keep Text Only']);
  } finally {
    menu.dispose();
  }
});

test('a Paste Options choice made while the choice before it is being applied is applied after it', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    menu.openMenu();
    menu.choose('Merge Formatting');
    menu.openMenu();
    menu.choose('Keep Text Only');
    expect(menu.input.submitted).toEqual(['pasteFragment', 'replacePasteFragment']);
    await answer(menu.input, 1, 'applied', { anchor: PASTE_END, focus: PASTE_END });
    menu.present(menu.input.snapshot.version + 1);
    await waitFor(() => expect(menu.input.submitted).toEqual(['pasteFragment', 'replacePasteFragment', 'replacePasteFragment']));
    expect(menu.replaced.map(({ variant }) => variant)).toEqual(['merge', 'plain']);
    expect(menu.control() !== null).toBe(true);
  } finally {
    menu.dispose();
  }
});

test('of two Paste Options choices made while a command is unanswered only the later one is applied', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Merge Formatting');
    expect(menu.control() !== null).toBe(true);
    menu.openMenu();
    menu.choose('Keep Text Only');
    await answer(menu.input, 1, 'noop');
    await waitFor(() => expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'replacePasteFragment']));
    await menu.idle();
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'replacePasteFragment']);
    expect(menu.replaced.map(({ variant }) => variant)).toEqual(['plain']);
  } finally {
    menu.dispose();
  }
});

test('a waiting Paste Options choice is dropped with the control when the caret leaves the paste', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  const moved = { story: 'body', paraId: 'b', offset: 9 };
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    menu.input.session.submit('navigate', { unit: 'document-boundary', direction: 'forward', extend: false });
    await answer(menu.input, 2, 'applied', { anchor: moved, focus: moved });
    menu.present(menu.input.snapshot.version);
    await answer(menu.input, 1, 'noop');
    await menu.idle();
    expect(menu.control() !== null).toBe(false);
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'navigate']);
    expect(menu.replaced).toEqual([]);
  } finally {
    menu.dispose();
  }
});

test('a Paste Options choice waiting on a command that is never answered sends nothing and leaves the control as it was', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    await menu.idle();
    expect(menu.control() !== null).toBe(true);
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment']);
    expect(menu.replaced).toEqual([]);
    menu.openMenu();
    expect(menu.checked()).toEqual(['Keep Source Formatting']);
  } finally {
    menu.dispose();
  }
});

test('the Paste Options control stays when a command of the editor\'s own was sent while a choice was being applied', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    menu.openMenu();
    menu.choose('Merge Formatting');
    sendFontEnvironment(menu.input);
    await answer(menu.input, 1, 'applied', { anchor: PASTE_END, focus: PASTE_END });
    menu.present(menu.input.snapshot.version + 1);
    expect(menu.control() !== null).toBe(true);
    await answer(menu.input, 2, 'noop');
    await menu.idle();
    expect(menu.control() !== null).toBe(true);
    menu.openMenu();
    menu.choose('Keep Text Only');
    expect(menu.input.submitted).toEqual(['pasteFragment', 'replacePasteFragment', 'setFontEnvironment', 'replacePasteFragment']);
  } finally {
    menu.dispose();
  }
});

test('Paste Options appear when a command of the editor\'s own was sent behind the paste', async () => {
  const paste = mountPasteOptions();
  try {
    act(() => paste.record(boldFragment()));
    sendFontEnvironment(paste.input);
    expect(paste.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment']);
    await paste.settle(0, 'applied', { anchor: PASTE_END, focus: PASTE_END });
    paste.present(1);
    await paste.settle(1, 'noop');
    await waitFor(() => expect(paste.control() !== null).toBe(true));
  } finally {
    paste.dispose();
  }
});

test('a waiting Paste Options choice does not spin on a command already answered while an earlier one is open', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    await answer(menu.input, 2, 'noop');
    await menu.idle();
    expect(menu.control() !== null).toBe(true);
    expect(menu.replaced).toEqual([]);
    await answer(menu.input, 1, 'noop');
    menu.present(menu.input.snapshot.version);
    await waitFor(() => expect(menu.replaced.map(({ variant }) => variant)).toEqual(['plain']));
  } finally {
    menu.dispose();
  }
});

test('a waiting Paste Options choice is not applied to a paste made after it', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    pasteWith(menu.input, clipboardFragmentHtml(boldFragment()), 'Bold');
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'pasteFragment']);
    await answer(menu.input, 1, 'noop');
    await answer(menu.input, 2, 'applied', { anchor: PASTE_END, focus: PASTE_END });
    menu.present(menu.input.snapshot.version + 1);
    await waitFor(() => expect(menu.control() !== null).toBe(true));
    await menu.idle();
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'pasteFragment']);
    expect(menu.replaced).toEqual([]);
  } finally {
    menu.dispose();
  }
});

test('a Paste Options choice waiting behind the choice before it is applied when a command of the editor\'s own passes in between', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    menu.openMenu();
    menu.choose('Merge Formatting');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    await answer(menu.input, 1, 'applied', { anchor: PASTE_END, focus: PASTE_END });
    menu.present(menu.input.snapshot.version + 1);
    expect(menu.replaced.map(({ variant }) => variant)).toEqual(['merge']);
    await answer(menu.input, 2, 'noop');
    await waitFor(() => expect(menu.replaced.map(({ variant }) => variant)).toEqual(['merge', 'plain']));
    expect(menu.control() !== null).toBe(true);
  } finally {
    menu.dispose();
  }
});

test('a waiting Paste Options choice is dropped with the control when the document version moves', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.choose('Keep Text Only');
    menu.present(menu.input.snapshot.version + 1);
    await answer(menu.input, 1, 'noop');
    await menu.idle();
    expect(menu.control() !== null).toBe(false);
    expect(menu.replaced).toEqual([]);
  } finally {
    menu.dispose();
  }
});

test('a Paste Options choice at a document version that is no longer the paste\'s is dismissed at once, also while a command is unanswered', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    menu.openMenu();
    menu.input.snapshot.version += 1;
    menu.choose('Keep Text Only');
    await waitFor(() => expect(menu.control() !== null).toBe(false));
    await answer(menu.input, 1, 'noop');
    await menu.idle();
    expect(menu.replaced).toEqual([]);
  } finally {
    menu.dispose();
  }
});

test('a waiting Paste Options choice waits once for an answered command while a composition holds another back, and is applied when both are over', async () => {
  const menu = mountPasteMenu({ replace: 'submit' });
  try {
    await menu.offer(boldFragment(), 'Bold', 'context menu');
    sendFontEnvironment(menu.input);
    const awaited = menu.input.entries[1]!.ticket.ack;
    let subscriptions = 0;
    const then = awaited.then.bind(awaited) as unknown as (...handlers: unknown[]) => Promise<unknown>;
    (awaited as { then: unknown }).then = (...handlers: unknown[]) => {
      subscriptions += 1;
      return then(...handlers);
    };
    const composition = menu.input.admission.reserveComposition();
    expect(sendFontEnvironment(menu.input).status).toBe('held');
    menu.openMenu();
    menu.choose('Keep Text Only');
    const armed = subscriptions;
    expect(armed).toBeGreaterThanOrEqual(1);
    await answer(menu.input, 1, 'noop');
    await menu.idle();
    expect(subscriptions).toBe(armed);
    expect(menu.input.admission.getSnapshot().originalUnackedIntents).toBe(1);
    expect(menu.control() !== null).toBe(true);
    expect(menu.replaced).toEqual([]);
    await act(async () => { menu.input.admission.settleComposition(composition.slot, null); });
    expect(menu.input.submitted).toEqual(['pasteFragment', 'setFontEnvironment', 'setFontEnvironment']);
    expect(menu.replaced).toEqual([]);
    await answer(menu.input, 2, 'noop');
    await waitFor(() => expect(menu.replaced.map(({ variant }) => variant)).toEqual(['plain']));
    expect(subscriptions).toBe(armed);
    expect(menu.control() !== null).toBe(true);
  } finally {
    menu.dispose();
  }
});

test('with paste options off a keyboard paste of an accepted fragment never reads the clipboard plain text', () => {
  const choices = mountPasteMenu({ pasteOptions: false, replace: 'refuse' });
  const reads: string[] = [];
  const html = clipboardFragmentHtml(boldFragment());
  try {
    fireEvent.paste(choices.input.textarea, { clipboardData: { getData: (type: string) => {
      reads.push(type);
      return type === 'text/html' ? html : 'Bold';
    } } });
    expect(choices.input.submitted).toEqual(['pasteFragment']);
    expect(reads).toEqual(['text/html']);
  } finally {
    choices.dispose();
  }
});

for (const hide of ['an outside click', 'a window resize'] as const) {
  test(`after ${hide} hides the Paste Options control a frame at the same version and caret neither shows it nor lets a choice through`, async () => {
    const choices = mountPasteMenu({ replace: 'refuse' });
    try {
      await choices.offer(boldFragment(), 'Bold', 'keyboard');
      if (hide === 'an outside click') act(() => { fireEvent.pointerDown(document.body); });
      else act(() => { fireEvent(window, new Event('resize')); });
      expect(choices.control() !== null).toBe(false);
      choices.present(choices.input.snapshot.version);
      await choices.idle();
      expect(choices.control() !== null).toBe(false);
      act(() => { choices.input.textarea.focus(); });
      fireEvent.keyDown(choices.input.textarea, { key: 'Control' });
      fireEvent.keyUp(choices.input.textarea, { key: 'Control' });
      expect(choices.menuOpen()).toBe(false);
      expect(choices.replaced).toEqual([]);
    } finally {
      choices.dispose();
    }
  });
}

test('a second choice made while the first replacement is pending leaves the first choice checked', async () => {
  const choices = mountPasteMenu({ replace: 'submit' });
  try {
    await choices.offer(boldFragment(), 'Bold', 'keyboard');
    choices.openMenu();
    choices.choose('Keep Text Only');
    expect(choices.input.submitted.at(-1)).toBe('replacePasteFragment');
    expect(choices.control() !== null).toBe(true);
    choices.openMenu();
    choices.choose('Merge Formatting');
    expect(choices.replaced.map(({ variant }) => variant)).toEqual(['plain']);
    expect(choices.input.submitted.filter((kind) => kind === 'replacePasteFragment')).toHaveLength(1);
    choices.openMenu();
    expect(choices.checked()).toEqual(['Keep Text Only']);
  } finally {
    choices.dispose();
  }
});

function markRecovering(viewStore: PeerlessViewStore, during: () => void = () => {}) {
  act(() => {
    viewStore.setRecovering?.(true);
    during();
  });
}

test('a worker being reopened removes the Paste Options control', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  try {
    act(() => paste.record(boldFragment()));
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await waitFor(() => expect(paste.control() !== null).toBe(true));
    markRecovering(paste.input.viewStore);
    paste.present(1);
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

test('a choice clicked while the worker is being reopened submits nothing', async () => {
  const choices = mountPasteMenu({ replace: 'submit' });
  try {
    await choices.offer(boldFragment(), 'Bold', 'keyboard');
    choices.openMenu();
    markRecovering(choices.input.viewStore, () => choices.choose('Keep Text Only'));
    expect(choices.input.submitted.filter((kind) => kind === 'replacePasteFragment')).toEqual([]);
    expect(choices.replaced).toEqual([]);
  } finally {
    choices.dispose();
  }
});

test('a paste made while the worker is being reopened offers no Paste Options', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  try {
    markRecovering(paste.input.viewStore);
    pasteWith(paste.input, clipboardFragmentHtml(boldFragment()), 'Bold');
    expect(paste.input.submitted).toEqual(['pasteFragment']);
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    paste.present(1);
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

test('Ctrl tapped in one editor\'s Paste Options control opens only that editor\'s menu', async () => {
  const first = mountPasteMenu({ replace: 'refuse' });
  const second = mountPasteMenu({ replace: 'refuse' });
  try {
    await first.offer(boldFragment(), 'Bold', 'keyboard');
    await second.offer(boldFragment(), 'Bold', 'keyboard');
    const button = second.control()!.querySelector('button')!;
    act(() => { button.focus(); });
    fireEvent.keyDown(button, { key: 'Control' });
    fireEvent.keyUp(button, { key: 'Control' });
    expect(second.offered()).toEqual([...PASTE_OPTION_LABELS]);
    expect(first.offered()).toEqual([]);
  } finally {
    second.dispose();
    first.dispose();
  }
});

test('a pointer press in another editor\'s Paste Options control hides this editor\'s control', async () => {
  const first = mountPasteMenu({ replace: 'refuse' });
  const second = mountPasteMenu({ replace: 'refuse' });
  try {
    await first.offer(boldFragment(), 'Bold', 'keyboard');
    await second.offer(boldFragment(), 'Bold', 'keyboard');
    fireEvent.pointerDown(second.control()!.querySelector('button')!);
    expect(first.control() !== null).toBe(false);
    expect(second.control() !== null).toBe(true);
  } finally {
    second.dispose();
    first.dispose();
  }
});

test('a paste whose control was not yet shown shows none after viewing mode is entered and left', async () => {
  const paste = mountPasteOptions();
  const end = { story: 'body', paraId: 'a', offset: 4 };
  try {
    pasteWith(paste.input, clipboardFragmentHtml(boldFragment()), 'Bold');
    expect(paste.input.submitted).toEqual(['pasteFragment']);
    paste.input.snapshot.version = 1;
    await paste.settle(0, 'applied', { anchor: end, focus: end });
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
    act(() => { paste.input.admission.setReadOnly(true); });
    await paste.settle(1, 'applied');
    act(() => { paste.input.admission.setReadOnly(false); });
    await paste.settle(2, 'applied');
    expect(paste.input.submitted).toEqual(['pasteFragment', 'setReadOnly', 'setReadOnly']);
    paste.present(1);
    await paste.idle();
    expect(paste.control() !== null).toBe(false);
  } finally {
    paste.dispose();
  }
});

const pictureSrc = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
const pictureFile = new File([Uint8Array.from(atob(pictureSrc.split(',')[1]), c => c.charCodeAt(0))], 'picture.png', { type: 'image/png' });
const pictureHtml = `<img src="${pictureSrc}">`;

function mockPictureLoad(fail = false) {
  const original = globalThis.Image;
  globalThis.Image = class {
    naturalWidth = 1200;
    naturalHeight = 600;
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(_value: string) { queueMicrotask(() => fail ? this.onerror?.() : this.onload?.()); }
  } as never;
  return () => { globalThis.Image = original; };
}

const gif = new File([], 'a.gif', { type: 'image/gif' });
for (const { name, html, text, file = pictureFile, picture = false } of [
  { name: 'plain text wins over a PNG file', html: '', text: 'hello' },
  { name: 'plain text wins over a PNG file with a matching HTML image', html: pictureHtml, text: 'hello' },
  { name: 'plain text replaces an unsupported picture', html: '', text: 'hello', file: gif },
  { name: 'a PNG pastes with unformatted HTML and no plain text', html: '<p>Hello</p>', text: '', picture: true },
  { name: 'a PNG pastes instead of its data address', html: '', text: pictureSrc, picture: true },
  { name: 'an HTML picture pastes alongside a PDF file', html: pictureHtml, text: 'doc.pdf', picture: true,
    file: new File([], 'doc.pdf', { type: 'application/pdf' }) },
]) {
  test(name, async () => {
    const restore = mockPictureLoad();
    const onPasteRefused = mock(() => {});
    const input = mount(false, {
      onPasteRefused,
      onPasteFragment: (fragment, _, queued) => queued?.pasteFragment(fragment, () => {}).status === 'submitted',
    });
    try {
      pasteWith(input, html, text, [file]);
      await waitFor(() => expect(input.submitted).toEqual([picture ? 'pasteFragment' : 'replaceSelection']));
      if (picture) expect(input.entries[0]!.payload).toMatchObject({ fragment: { paragraphs: [{ inlines: [{ image: { src: pictureSrc } }] }] } });
      else expect(input.entries[0]!.payload).toEqual({ text });
      expect(onPasteRefused).not.toHaveBeenCalled();
    } finally {
      restore();
      input.unmount();
      input.admission.dispose();
    }
  });
}

const oversized = Object.defineProperty(new File([], 'a.png', { type: 'image/png' }), 'size', { value: 48 * 1024 * 1024 });
for (const { name, files, html = '', fail = false, plain = false, readOnly = false, notices = 1 } of [
  { name: 'broken PNG', files: [pictureFile], fail: true },
  { name: 'broken HTML picture', html: pictureHtml, fail: true },
  { name: 'refused decoded picture', html: pictureHtml },
  { name: 'SVG', files: [new File([], 'a.svg', { type: 'image/svg+xml' })] },
  { name: 'GIF', files: [gif] },
  { name: 'two PNGs', files: [pictureFile, pictureFile] },
  { name: 'oversized PNG', files: [oversized] },
  { name: 'empty clipboard', notices: 0 },
  { name: 'PDF only', files: [new File([], 'a.pdf', { type: 'application/pdf' })], notices: 0 },
  { name: 'plain paste', files: [gif], plain: true, notices: 0 },
  { name: 'read-only', files: [gif], readOnly: true, notices: 0 },
]) {
  test(`keyboard paste notices for ${name}`, async () => {
    const restore = mockPictureLoad(fail);
    const onPasteRefused = mock(() => {});
    const onPasteFragment = mock(() => false);
    const input = mount(readOnly, { onPasteFragment, onPasteRefused });
    try {
      if (plain) armClipboardGesture(input.textarea, 'plain');
      pasteWith(input, html, '', files);
      await input.admission.getSnapshot().tail?.ack;
      expect(onPasteRefused).toHaveBeenCalledTimes(notices);
      expect(onPasteFragment).toHaveBeenCalledTimes(html && !fail ? 1 : 0);
      expect(input.submitted).toEqual([]);
    } finally {
      restore();
      input.unmount();
      input.admission.dispose();
    }
  });
}

test('three letters typed before a pasted PNG is read follow it in order', async () => {
  const restore = mockPictureLoad();
  const input = mount(false, {
    onPasteFragment: (fragment, _, queued) => queued?.pasteFragment(fragment, () => {}).status === 'submitted',
  });
  try {
    pasteWith(input, '', '', [pictureFile]);
    for (const letter of 'abc') beforeinput(input.textarea, 'insertText', letter);
    expect(input.submitted).toEqual([]);
    await input.waitForSubmitted(4);
    expect(input.submitted).toEqual(['pasteFragment', 'insertText', 'insertText', 'insertText']);
    expect(input.entries[0]!.payload).toMatchObject({ fragment: { paragraphs: [{ inlines: [{ image: { src: pictureSrc } }] }] } });
    expect(input.entries.slice(1).map(entry => entry.payload)).toEqual([{ text: 'a' }, { text: 'b' }, { text: 'c' }]);
    for (let i = 1; i < 4; i++) expect(input.entries[i]!.options.after).toBe(input.entries[i - 1]!.ticket);
  } finally {
    restore();
    input.unmount();
    input.admission.dispose();
  }
});

test('an ancestor preventing paste skips file and HTML pictures but keeps text and formatting', async () => {
  const restore = mockPictureLoad();
  const seen: DocxClipboardFragment[] = [];
  const onPasteRefused = mock(() => {});
  const input = mount(false, { onPasteRefused, onPasteFragment: fragment => { seen.push(fragment); return true; } });
  const host = input.textarea.parentElement!;
  const prevent = (event: Event) => event.preventDefault();
  host.addEventListener('paste', prevent, true);
  try {
    pasteWith(input, '', '', [pictureFile]);
    pasteWith(input, pictureHtml, '');
    pasteWith(input, '', 'hello');
    pasteWith(input, '<p><strong>Bold</strong></p>', 'Bold');
    await input.waitForSubmitted(1);
    expect(seen).toEqual([boldFragment()]);
    expect(onPasteRefused).not.toHaveBeenCalled();
    expect(input.submitted).toEqual(['replaceSelection']);
    expect(input.entries[0]!.payload).toEqual({ text: 'hello' });
  } finally {
    host.removeEventListener('paste', prevent, true);
    restore();
    input.unmount();
    input.admission.dispose();
  }
});

const textAndPng = ['text/plain', 'image/png'];
const tableHtml = '<table><tr><td>Cell</td></tr></table>';
for (const { name, items = [textAndPng], text = 'hello', html = '', picture = false } of [
  { name: 'keeps tabular text', text: 'Q1\t10' },
  { name: 'falls back to text when reading it fails', text: null },
  { name: 'ignores whitespace', text: ' \t', picture: true },
  { name: 'ignores the picture URL', text: 'https://example.com/a.png', picture: true },
  { name: 'ignores the data address', text: pictureSrc, picture: true },
  { name: 'keeps text beside an HTML picture and a PNG', items: [[...textAndPng, 'text/html']], html: pictureHtml },
  { name: 'keeps text before a PNG', items: [['text/plain'], ['image/png']] },
  { name: 'keeps text after a PNG', items: [['image/png'], ['text/plain']] },
  { name: 'keeps a table after text and a PNG', items: [textAndPng, ['text/html']], html: tableHtml },
  { name: 'keeps a table when text rejects', items: [['text/html', 'text/plain']], html: tableHtml, text: null },
  { name: 'keeps a table when text rejects beside a PNG', items: [textAndPng, ['text/html']], html: tableHtml, text: null },
  { name: 'skips both pictures when text rejects', items: [textAndPng, ['text/html']], html: pictureHtml, text: null },
  { name: 'skips reading text without a picture', items: [['text/html', 'text/plain']], html: tableHtml },
]) {
  test(`readClipboardFragment ${name}`, async () => {
    const restore = mockPictureLoad();
    let readText = false;
    let readPicture = false;
    const read = spyOn(navigator.clipboard, 'read').mockResolvedValue(items.map(types => ({
      types, presentationStyle: 'unspecified' as const,
      getType: async (type: string) => {
        if (type === 'text/html') return new Blob([html]);
        if (type === 'image/png') {
          readPicture = true;
          return pictureFile;
        }
        readText = true;
        if (text === null) throw new Error();
        return new Blob([text]);
      },
    })));
    try {
      const fragment = await readClipboardFragment();
      if (picture) expect(fragment?.paragraphs[0]?.inlines).toMatchObject([{ image: { src: pictureSrc } }]);
      else if (html === tableHtml) expect(fragment?.paragraphs[0]?.tables).toHaveLength(1);
      else expect(fragment).toBeNull();
      if (!items.some(types => types.includes('image/png'))) expect(readText).toBe(false);
      expect(readPicture).toBe(picture);
    } finally {
      read.mockRestore();
      restore();
    }
  });
}

test('single picture paste preserves dimensions and falls back to text when refused', async () => {
  const restore = mockPictureLoad();
  const seen: DocxClipboardFragment[] = [];
  const input = mount(false, { onPasteFragment: fragment => { seen.push(fragment); return seen.length < 4; } });
  try {
    const src = pictureSrc;
    pasteWith(input, '<img alt="diagram" width="240" src="' + src + '">', '');
    await waitFor(() => expect(seen).toHaveLength(1));
    expect(seen[0]?.paragraphs[0]?.inlines).toEqual([{ image: { src, alt: 'diagram', width: 240, height: 120 } }]);
    pasteWith(input, '<img width="80" height="50" src="' + src + '">', '');
    await waitFor(() => expect(seen).toHaveLength(2));
    expect(seen[1]?.paragraphs[0]?.inlines).toEqual([{ image: { src, width: 80, height: 50 } }]);
    const file = pictureFile;
    const pasteFile = () => pasteWith(input, '', 'picture.png', [file]);
    const previous = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    try {
      const tall = new Blob(['<img width="1" height="9007199254740991" src="' + src + '">']);
      Object.defineProperty(navigator, 'clipboard', {
        configurable: true, value: { read: async () => [{ types: ['text/html'], getType: async () => tall }] },
      });
      expect((await readClipboardFragment())?.paragraphs[0]?.inlines).toEqual([{ image: { src, width: 1, height: 792 } }]);
      for (const type of ['text/html', 'image/png']) {
        const getType = async () => type === 'text/html' ? new Blob(['<img src="' + src + '">']) : file;
        Object.defineProperty(navigator, 'clipboard', {
          configurable: true, value: { read: async () => [{ types: [type], getType }] },
        });
        expect((await readClipboardFragment())?.paragraphs[0]?.inlines).toEqual([{ image: { src, width: 612, height: 306 } }]);
      }
    } finally {
      if (previous) Object.defineProperty(navigator, 'clipboard', previous);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
    pasteFile();
    await waitFor(() => expect(seen).toHaveLength(3));
    expect(seen[2]?.paragraphs[0]?.inlines).toEqual([{ image: { src, width: 612, height: 306 } }]);
    expect(input.submitted).toEqual([]);
    pasteFile();
    await waitFor(() => expect(input.submitted).toEqual(['replaceSelection']));
    expect(seen).toHaveLength(4);
    expect(input.entries[0]?.payload).toEqual({ text: 'picture.png' });
  } finally {
    restore();
    input.unmount();
    input.admission.dispose();
  }
});

test('typing before and during async picture decode preserves order without dropping the picture', async () => {
  const original = globalThis.Image;
  const pending: Array<{ onload: (() => void) | null; onerror: (() => void) | null; src: string }> = [];
  globalThis.Image = class {
    naturalWidth = 1200;
    naturalHeight = 600;
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(value: string) { pending.push({ onload: () => this.onload?.(), onerror: () => this.onerror?.(), src: value }); }
  } as never;
  const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
  const input = mount(false, {
    onPasteFragment: (fragment, _inputTime, queuedPaste) => {
      if (!queuedPaste) return false;
      return queuedPaste.pasteFragment(fragment, () => {}).status === 'submitted';
    },
  });
  try {
    beforeinput(input.textarea, 'insertText', 'A');
    expect(input.submitted).toEqual(['insertText']);
    pasteWith(input, `<img style="width:240px;height:120px" src="${src}">`, 'fallback');
    input.snapshot.version = 1;
    input.entries[0]!.settle({ status: 'applied', seq: 1 }, {
      anchor: { story: 'body', paraId: 'a', offset: 1 },
      focus: { story: 'body', paraId: 'a', offset: 1 },
    });
    beforeinput(input.textarea, 'insertText', 'B');
    await Promise.resolve();
    expect(input.submitted).toEqual(['insertText']);
    expect(pending).toHaveLength(1);
    pending[0]!.onload?.();
    await waitFor(() => expect(input.submitted).toEqual(['insertText', 'pasteFragment', 'insertText']));
    expect(input.entries[1]!.payload).toEqual({
      fragment: { paragraphs: [{ text: '', inlines: [{ image: { src, width: 240, height: 120 } }] }] },
    });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
    expect(input.entries[1]!.options.fence).toBe(true);
    expect(input.entries[2]!.payload).toEqual({ text: 'B' });
    expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
  } finally {
    globalThis.Image = original;
    input.unmount();
    input.admission.dispose();
  }
});

test('failed picture decode falls back to text or passes predecessor through ahead of later typing', async () => {
  const original = globalThis.Image;
  const pending: Array<{ onerror: (() => void) | null }> = [];
  globalThis.Image = class {
    naturalWidth = 100;
    naturalHeight = 100;
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(_value: string) { pending.push({ onerror: () => this.onerror?.() }); }
  } as never;
  const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
  const onPasteRefused = mock(() => {});
  const input = mount(false, { onPasteRefused, onPasteFragment: () => true });
  try {
    beforeinput(input.textarea, 'insertText', 'A');
    pasteWith(input, `<img src="${src}">`, 'line1\nline2');
    beforeinput(input.textarea, 'insertText', 'Z');
    expect(input.submitted).toEqual(['insertText']);
    pending[0]!.onerror?.();
    await waitFor(() => expect(input.submitted).toEqual(['insertText', 'replaceSelection', 'paragraphBreak', 'insertText', 'insertText']));
    expect(onPasteRefused).not.toHaveBeenCalled();
    expect(input.entries.map(({ payload }) => payload)).toEqual([
      { text: 'A' }, { text: 'line1' }, {}, { text: 'line2' }, { text: 'Z' },
    ]);
    for (let i = 1; i < input.entries.length; i++) {
      expect(input.entries[i]!.options.after).toBe(input.entries[i - 1]!.ticket);
    }

    pasteWith(input, `<img src="${src}">`, '');
    beforeinput(input.textarea, 'insertText', 'Y');
    expect(input.submitted).toHaveLength(5);
    pending[1]!.onerror?.();
    await waitFor(() => expect(input.submitted).toHaveLength(6));
    expect(onPasteRefused).toHaveBeenCalledTimes(1);
    expect(input.entries[5]!.payload).toEqual({ text: 'Y' });
    expect(input.entries[5]!.options.after).toBe(input.entries[4]!.ticket);
  } finally {
    globalThis.Image = original;
    input.unmount();
    input.admission.dispose();
  }
});

test('out-of-order picture decodes preserve paste order and composition queues behind a decoding picture', async () => {
  const original = globalThis.Image;
  const pending: Array<{ onload: (() => void) | null }> = [];
  globalThis.Image = class {
    naturalWidth = 10;
    naturalHeight = 10;
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(_value: string) { pending.push({ onload: () => this.onload?.() }); }
  } as never;
  const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
  const input = mount(false, {
    onPasteFragment: (fragment, _inputTime, queuedPaste) => queuedPaste?.pasteFragment(fragment, () => {}).status === 'submitted',
  });
  try {
    pasteWith(input, `<img alt="first" src="${src}">`, '');
    pasteWith(input, `<img alt="second" src="${src}">`, '');
    act(() => {
      input.textarea.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
      input.textarea.dispatchEvent(new CompositionEvent('compositionupdate', { bubbles: true, data: '가' }));
      input.textarea.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '가' }));
    });
    expect(input.submitted).toEqual([]);
    pending[1]!.onload?.();
    await Promise.resolve();
    expect(input.submitted).toEqual([]);
    pending[0]!.onload?.();
    await waitFor(() => expect(input.submitted).toEqual(['pasteFragment', 'pasteFragment', 'replaceSelection']));
    expect(input.entries[0]!.payload).toMatchObject({ fragment: { paragraphs: [{ inlines: [{ image: { alt: 'first' } }] }] } });
    expect(input.entries[1]!.payload).toMatchObject({ fragment: { paragraphs: [{ inlines: [{ image: { alt: 'second' } }] }] } });
    expect(input.entries[1]!.options.after).toBe(input.entries[0]!.ticket);
    expect(input.entries[2]!.payload).toEqual({ text: '가' });
    expect(input.entries[2]!.options.after).toBe(input.entries[1]!.ticket);
  } finally {
    globalThis.Image = original;
    input.unmount();
    input.admission.dispose();
  }
});

test('identity change, recovery, read-only transition, or unmount discards a decoding picture', async () => {
  const original = globalThis.Image;
  const pending: Array<{ onload: () => void; onerror: () => void }> = [];
  globalThis.Image = class {
    naturalWidth = 10;
    naturalHeight = 10;
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(_value: string) { pending.push({ onload: () => this.onload?.(), onerror: () => this.onerror?.() }); }
  } as never;
  const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
  try {
    for (const invalidate of ['identity', 'recovering', 'readOnly', 'unmount'] as const) {
      let called = 0;
      const onPasteRefused = mock(() => {});
      const input = mount(false, { onPasteRefused, onPasteFragment: () => { called += 1; return true; } });
      try {
        pasteWith(input, `<img src="${src}">`, 'fallback');
        pasteWith(input, `<img src="${src}">`, '');
        const first = pending.at(-2)!;
        const current = pending.at(-1)!;
        if (invalidate === 'identity') input.snapshot.identity.epoch += 1;
        else if (invalidate === 'recovering') markRecovering(input.viewStore);
        else if (invalidate === 'readOnly') act(() => { input.admission.setReadOnly(true); });
        else input.unmount();
        first.onload();
        current.onerror();
        await act(() => new Promise(resolve => setTimeout(resolve, 10)));
        expect(called).toBe(0);
        expect(onPasteRefused).not.toHaveBeenCalled();
        expect(input.submitted.filter(kind => kind !== 'setReadOnly')).toEqual([]);
      } finally {
        if (invalidate !== 'unmount') input.unmount();
        input.admission.dispose();
      }
    }
  } finally {
    globalThis.Image = original;
  }
});

test('a paragraph break the worker refuses at the end of a section says so, every other refusal stays silent', async () => {
  const onPasteRefused = mock(() => {});
  const input = mount(false, { onPasteRefused });
  try {
    for (const [index, [reason, notices]] of ([['read-only', 0], ['unsupported-section-end', 1]] as const).entries()) {
      beforeinput(input.textarea, 'insertParagraph');
      const { ticket, settle } = input.entries[index]!;
      await act(async () => { settle({ status: 'refused', seq: ticket.seq, reason }); await ticket.ack; });
      expect(onPasteRefused).toHaveBeenCalledTimes(notices);
    }
    expect(input.submitted).toEqual(['paragraphBreak', 'paragraphBreak']);
    expect(onPasteRefused).toHaveBeenCalledWith('This action is not supported yet.');
  } finally {
    input.unmount();
    input.admission.dispose();
  }
});
