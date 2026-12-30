import { LEGACY_SYNC_API_PROP } from '../DocxEditor/peerless/contracts';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { de } from '@betteroffice/docx-i18n';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef } from 'react';
import type { ReactNode } from 'react';
import { toast } from 'sonner';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import type { CollaborationReplica } from '@betteroffice/docx/collaboration';
import { createYrsSession, takePreloadedResidentEngineWorker } from '@betteroffice/docx/yrs';
import {
  residentWorkerFactory,
  type InProcessResidentWorker,
} from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import * as wasm from '@betteroffice/docx/yrs/wasm/index';
import type { DocxEditorBaseProps, DocxEditorRef } from '../../index';
import {
  resetEngineChoiceForTests,
  setMissingWorkerCapabilitiesForTests,
} from '../DocxEditor/internals/engineChoice';
import * as yrsToolbar from '../DocxEditor/yrsToolbar';
import { clipboardFragmentHtml } from '../DocxEditor/internals/clipboardHtml';
import { setupWorkerEngine } from '../DocxEditor/__fixtures__/workerEngine';

const { act, cleanup, fireEvent, render, waitFor, within } = await import('@testing-library/react');
// Loaded after the DOM exists: Radix picks its layout-effect hook at import time.
const {
  DocxEditor,
  EditorToolbar,
  ToolbarButton,
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarCommandSelect,
  ToolbarGroup,
  useDocxCommandState,
} = await import('../../index');

const FIXTURE = resolve(import.meta.dir, '../DocxEditor/hooks/__fixtures__/probe-linked-header.docx');
const quiet = { error: console.error, warn: console.warn };
const originalWorker = globalThis.Worker;
const workers: InProcessResidentWorker[] = [];
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
let compileModule: ReturnType<typeof spyOn<typeof wasm, 'editWasmModule'>> | null = null;
const editorEngines: Array<[string, false | undefined]> = [
  ['in-thread', false],
  ['default worker', undefined],
];
const TEST_BUDGET_MS = 60_000;
let running: Promise<unknown> | undefined;

function budgeted(name: string, body: () => Promise<void>) {
  test(name, () => (running = body()), TEST_BUDGET_MS);
}

async function previousTestSettled() {
  let timer: ReturnType<typeof setTimeout> | undefined;
  await Promise.race([
    running?.catch(() => {}),
    new Promise((resolve) => { timer = setTimeout(resolve, TEST_BUDGET_MS); }),
  ]);
  clearTimeout(timer);
  running = undefined;
}

beforeAll(async () => {
  if (!window.document.fonts) {
    Object.defineProperty(window.document, 'fonts', {
      value: { addEventListener: () => {}, removeEventListener: () => {}, ready: Promise.resolve() },
      configurable: true,
    });
  }
  await preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  );
  startWorker = await residentWorkerFactory();
  console.error = () => {};
  console.warn = () => {};
}, 30_000);
afterEach(async () => {
  await previousTestSettled();
  cleanup();
  takePreloadedResidentEngineWorker()?.destroy();
  await act(async () => {});
  compileModule?.mockRestore();
  compileModule = null;
  for (const worker of workers.splice(0)) worker.terminate();
  resetEngineChoiceForTests();
  globalThis.Worker = originalWorker;
}, TEST_BUDGET_MS * 2);
afterAll(async () => {
  console.error = quiet.error;
  console.warn = quiet.warn;
  if (ownsDom) await GlobalRegistrator.unregister();
});

function documentBytes(): ArrayBuffer {
  const bytes = readFileSync(FIXTURE);
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}

function CompactToolbar({ onShare }: { onShare(): void }) {
  return (
    <EditorToolbar>
      <EditorToolbar.Toolbar>
        <ToolbarGroup label="Formatting">
          <ToolbarCommandSelect id="paragraphStyle" />
          <ToolbarCommandButton id="bold" />
        </ToolbarGroup>
        <ToolbarCommandButton id="undo" />
        <EditorToolbar.Review />
        <ToolbarButton title="Copy link" onClick={onShare}>
          Copy link
        </ToolbarButton>
      </EditorToolbar.Toolbar>
    </EditorToolbar>
  );
}

const COMPACT: ReactNode = <CompactToolbar onShare={() => {}} />;

async function mountEditor(props: Partial<DocxEditorBaseProps>, experimentalWorkerOpen: false | undefined) {
  const ref = createRef<DocxEditorRef>();
  const opens = workers.reduce(
    (count, worker) => count + worker.requests.filter((type) => type === 'open').length, 0
  );
  const view = render(
    experimentalWorkerOpen === false
      ? <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} experimentalWorkerOpen={false} documentBuffer={documentBytes()} {...props} />
      : <DocxEditor {...{ [LEGACY_SYNC_API_PROP]: true }} ref={ref} documentBuffer={documentBytes()} {...props} />
  );
  for (let attempt = 0; attempt < 200; attempt += 1) {
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 10));
    });
    const save = ref.current?.commands.getState('save');
    if (save?.enabled) break;
  }
  expect(ref.current?.commands.getState('save').enabled).toBe(true);
  if (experimentalWorkerOpen === undefined) {
    expect(workers.length).toBeGreaterThan(0);
    expect(workers.some(
      (worker) => worker.sessions.length > 0 && worker.requests.includes('open')
    )).toBe(true);
    expect(workers.reduce(
      (count, worker) => count + worker.requests.filter((type) => type === 'open').length, 0
    )).toBeGreaterThan(opens);
    await act(async () => {
      await ref.current!.whenLayoutComplete({ timeoutMs: 3000 });
    });
  }
  return { ref, view };
}

async function selectInThreadFirstWord(ref: React.RefObject<DocxEditorRef | null>) {
  const editor = ref.current!.getEditorRef()!;
  const session = editor.getYrsSession()!;
  const paragraph = session.paragraphs('body').find((candidate) => candidate.text.length >= 3)!;
  await act(async () => {
    session.setSelection(
      { story: 'body', paraId: paragraph.paraId, offset: 0 },
      { story: 'body', paraId: paragraph.paraId, offset: 3 }
    );
    editor.syncYrsInputState(false);
  });
}

function precedes(a: Element, b: Element): boolean {
  return (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;
}

async function settle() {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 20));
  });
}

describe.each(editorEngines)('DocxEditor toolbar prop (%s engine)', (_engine, experimentalWorkerOpen) => {
  beforeEach(() => {
    if (experimentalWorkerOpen === false) return;
    compileModule = spyOn(wasm, 'editWasmModule').mockResolvedValue(new WebAssembly.Module(
      new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00])
    ));
    setMissingWorkerCapabilitiesForTests([]);
    globalThis.Worker = class {
      constructor() {
        const worker = startWorker();
        workers.push(worker);
        return worker;
      }
    } as unknown as typeof Worker;
  });

  const mount = (props: Partial<DocxEditorBaseProps> = {}) => mountEditor(props, experimentalWorkerOpen);
  const selectFirstWord = async (ref: React.RefObject<DocxEditorRef | null>) => {
    if (experimentalWorkerOpen === false) return selectInThreadFirstWord(ref);
    const read = await ref.current!.readParagraphs({ view: 'accepted' });
    if (!read.ok) throw new Error(read.failure.message);
    const paragraph = read.paragraphs.find(
      (candidate) => candidate.story === 'body' && candidate.text.length >= 3
    )!;
    await act(async () => {
      ref.current!.highlightRange(1, 4);
      await ref.current!.flushPendingInput();
    });
    expect(await ref.current!.readSelectionInfo()).toMatchObject({
      paraId: paragraph.paraId,
      selectedText: paragraph.text.slice(0, 3),
    });
  };

  budgeted('the default toolbar starts with the paste button', async () => {
    const { view } = await mount({});
    const groups = within(within(view.container).getByRole('toolbar')).getAllByRole('group');
    expect(groups[0]!.getAttribute('aria-label')).toBe('Clipboard');
    expect(within(groups[0]!).getAllByRole('button').map(button => button.getAttribute('aria-label'))).toEqual(['Paste', 'Paste options']);
  });

  budgeted('replaces the default chrome and drives the editor through its commands', async () => {
    const { ref, view } = await mount({ toolbar: COMPACT });
    const body = within(view.container);
    expect(body.queryByTestId('title-bar')).toBeNull();
    const bold = body.getByRole('button', { name: 'Bold' });
    const undo = body.getByRole('button', { name: 'Undo' });
    expect(undo.getAttribute('aria-disabled')).toBe('true');

    await selectFirstWord(ref);
    expect(bold.getAttribute('aria-pressed')).toBe('false');
    fireEvent.click(bold);
    await settle();
    expect(bold.getAttribute('aria-pressed')).toBe('true');
    expect(undo.hasAttribute('aria-disabled')).toBe(false);

    fireEvent.click(undo);
    await settle();
    expect(bold.getAttribute('aria-pressed')).toBe('false');
  });

  budgeted('the compact host toolbar keeps its order and each control acts on the editor', async () => {
    let shares = 0;
    let live: CollaborationReplica | null = null;
    const { ref, view } = await mount({
      toolbar: <CompactToolbar onShare={() => (shares += 1)} />,
      ...(experimentalWorkerOpen === undefined ? {
        collaboration: { onReplica: (replica: CollaborationReplica | null) => { live = replica; } },
      } : {}),
    });
    const toolbar = within(view.container).getByRole('toolbar');
    const style = within(toolbar).getByLabelText('Select paragraph style');
    const bold = within(toolbar).getByRole('button', { name: 'Bold' });
    const undo = within(toolbar).getByRole('button', { name: 'Undo' });
    const review = within(toolbar).getByRole('group', { name: 'Review' });
    const share = within(toolbar).getByRole('button', { name: 'Copy link' });
    const order = [style, bold, undo, review, share];
    expect(order.slice(1).every((control, index) => precedes(order[index], control))).toBe(true);

    fireEvent.click(share);
    expect(shares).toBe(1);

    await selectFirstWord(ref);
    fireEvent.click(bold);
    await settle();
    expect(bold.getAttribute('aria-pressed')).toBe('true');
    fireEvent.click(undo);
    await settle();
    expect(bold.getAttribute('aria-pressed')).toBe('false');

    await act(async () => {
      style.focus();
      fireEvent.keyDown(style, { key: 'Enter' });
    });
    fireEvent.click(within(document.body).getByRole('option', { name: 'Heading 1' }));
    await settle();
    expect(ref.current!.commands.getState('paragraphStyle').value).toBe('Heading1');
    expect(style.textContent).toContain('Heading 1');

    const session = experimentalWorkerOpen === false
      ? ref.current!.getEditorRef()!.getYrsSession()!
      : null;
    if (!session) {
      for (let attempt = 0; attempt < 200 && live === null; attempt += 1) await settle();
      expect(live).not.toBeNull();
    }
    const transport: CollaborationReplica = session ?? live!;
    const read = await ref.current!.readParagraphs({ view: 'accepted' });
    if (!read.ok) throw new Error(read.failure.message);
    const original = session
      ? session.paragraphs('body').at(-1)!
      : read.paragraphs.filter((paragraph) => paragraph.story === 'body').at(-1)!;
    const replica = await createYrsSession({ clientId: 4343 });
    try {
      replica.applyUpdate(transport.encodeStateAsUpdate());
      replica.insertText(
        { story: 'body', paraId: original.paraId, offset: original.text.length },
        ' suggested',
        { name: 'Reviewer', date: '2026-01-01T00:00:00Z' }
      );
      const update = replica.encodeStateAsUpdate(transport.encodeStateVector());
      await act(async () => {
        transport.applyUpdate(update);
      });
    } finally {
      replica.destroy();
    }
    await settle();
    const next = within(review).getByRole('button', { name: 'Next change' });
    const reject = within(review).getByRole('button', { name: 'Reject change' });
    expect(reject.getAttribute('aria-disabled')).toBe('true');
    fireEvent.click(next);
    await settle();
    expect(reject.hasAttribute('aria-disabled')).toBe(false);
    fireEvent.click(reject);
    await settle();
    const after = await ref.current!.readParagraphs({ view: 'accepted' });
    if (!after.ok) throw new Error(after.failure.message);
    expect(session
      ? session.paragraphs('body').at(-1)!.text
      : after.paragraphs.filter((paragraph) => paragraph.story === 'body').at(-1)!.text
    ).toBe(original.text);
    expect(next.getAttribute('aria-disabled')).toBe('true');
  });

  budgeted('a pointer choice returns focus to the document; a keyboard choice does not', async () => {
    const { ref, view } = await mount({ toolbar: COMPACT });
    const style = within(view.container).getByLabelText('Select paragraph style');
    const input = within(document.body).getByLabelText('Document input');
    const choose = async (name: string, pointer: boolean) => {
      await act(async () => {
        style.focus();
        fireEvent.keyDown(style, { key: 'Enter' });
      });
      const option = within(document.body).getByRole('option', { name });
      if (pointer) {
        fireEvent.mouseDown(option);
        fireEvent.click(option);
      } else {
        fireEvent.keyDown(option, { key: 'Enter' });
      }
      await settle();
      await act(() => new Promise((resolve) => requestAnimationFrame(() => resolve(null))));
    };
    await selectFirstWord(ref);

    await choose('Heading 1', false);
    expect(ref.current!.commands.getState('paragraphStyle').value).toBe('Heading1');
    expect(document.activeElement === input).toBe(false);

    await choose('Heading 2', true);
    expect(ref.current!.commands.getState('paragraphStyle').value).toBe('Heading2');
    expect(document.activeElement === input).toBe(true);
  });

  budgeted('keeps supplied chrome in read-only mode and applies the restriction', async () => {
    const { view } = await mount({ toolbar: COMPACT, readOnly: true });
    const bold = within(view.container).getByRole('button', { name: 'Bold' });
    expect(bold.getAttribute('aria-disabled')).toBe('true');
    const reason = document.getElementById(bold.getAttribute('aria-describedby')!);
    expect(reason?.textContent).toBe('This document is read-only.');
  });

  budgeted('null hides the chrome, as does showToolbar={false}', async () => {
    const hidden = await mount({ toolbar: null });
    expect(within(hidden.view.container).queryByRole('toolbar')).toBeNull();
    expect(hidden.ref.current?.commands.getState('bold').enabled).toBeDefined();
    cleanup();
    const off = await mount({ toolbar: COMPACT, showToolbar: false });
    expect(within(off.view.container).queryByRole('toolbar')).toBeNull();
  });

  budgeted('omitting the prop keeps the default chrome', async () => {
    const { view } = await mount();
    const body = within(view.container);
    expect(body.getByTestId('title-bar')).toBeDefined();
    expect(body.getByRole('toolbar', { name: 'Formatting toolbar' })).toBeDefined();
    expect(body.getByRole('button', { name: 'Undo' })).toBeDefined();
  });

  budgeted('subscribed controls follow a remote update applied to the live session', async () => {
    function ReviewNext() {
      const state = useDocxCommandState('reviewNext');
      return (
        <output data-testid="review-next">
          {state.enabled ? 'enabled' : state.disabledReason.code}
        </output>
      );
    }
    const toolbar = (
      <EditorToolbar>
        <EditorToolbar.Toolbar>
          <ToolbarCommandButton id="bold" />
          <ReviewNext />
        </EditorToolbar.Toolbar>
      </EditorToolbar>
    );
    let live: CollaborationReplica | null = null;
    const { ref, view } = await mount({
      toolbar,
      ...(experimentalWorkerOpen === undefined ? {
        collaboration: { onReplica: (replica: CollaborationReplica | null) => { live = replica; } },
      } : {}),
    });
    const body = within(view.container);
    const bold = body.getByRole('button', { name: 'Bold' });
    const reviewNext = body.getByTestId('review-next');
    await selectFirstWord(ref);
    expect(bold.getAttribute('aria-pressed')).toBe('false');
    expect(reviewNext.textContent).toBe('no-revisions');

    const session = experimentalWorkerOpen === false
      ? ref.current!.getEditorRef()!.getYrsSession()!
      : null;
    if (!session) {
      for (let attempt = 0; attempt < 200 && live === null; attempt += 1) await settle();
      expect(live).not.toBeNull();
    }
    const transport: CollaborationReplica = session ?? live!;
    const selected = await ref.current!.readSelectionInfo();
    expect(selected).not.toBeNull();
    const replica = await createYrsSession({ clientId: 4242 });
    try {
      replica.applyUpdate(transport.encodeStateAsUpdate());
      const selection = session ? session.selection()! : {
        anchor: { story: 'body', paraId: selected!.paraId!, offset: 0 },
        head: { story: 'body', paraId: selected!.paraId!, offset: 3 },
      };
      replica.toggleMark(
        {
          story: 'body',
          start: { paraId: selection.anchor.paraId, offset: selection.anchor.offset },
          end: { paraId: selection.head.paraId, offset: selection.head.offset },
        },
        { type: 'bold' }
      );
      const paragraph = replica.paragraphs('body').at(-1)!;
      replica.insertText(
        { story: 'body', paraId: paragraph.paraId, offset: paragraph.text.length },
        ' remote',
        { name: 'Remote', date: '2026-01-01T00:00:00Z' }
      );
      const update = replica.encodeStateAsUpdate(transport.encodeStateVector());
      await act(async () => {
        transport.applyUpdate(update);
      });
      await settle();
      expect(bold.getAttribute('aria-pressed')).toBe('true');
      expect(reviewNext.textContent).toBe('enabled');
    } finally {
      replica.destroy();
    }
  });

  budgeted('an engine refusal fails the command and legacy calls still answer false', async () => {
    const { ref } = await mount({ toolbar: COMPACT });
    await selectFirstWord(ref);
    const editor = ref.current!.getEditorRef()!;
    const refusal = experimentalWorkerOpen === undefined
      ? spyOn(yrsToolbar, 'applyYrsToolbarFormatting').mockImplementation(() => {
          throw new Error('refused');
        })
      : null;
    if (experimentalWorkerOpen === false) {
      const session = editor.getYrsSession()!;
      session.toggleMark = () => {
        throw new Error('refused');
      };
    }
    let failed = null as string | null;
    let legacy = true as boolean;
    try {
      await act(async () => {
        const result = await ref.current!.commands.execute('bold', null);
        failed = result.ok ? null : result.failure.code;
        legacy = editor.applyYrsFormatting('bold');
      });
      await settle();
      expect(failed).toBe('command-failed');
      expect(legacy).toBe(false);
    } finally {
      refusal?.mockRestore();
    }
  });
});

const mount = (props: Partial<DocxEditorBaseProps> = {}) => mountEditor(props, false);

describe('in-thread toolbar paste', () => {
  const pasteFailed = 'The paste could not be completed. Nothing was changed.';
  const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  afterEach(() => {
    if (original) Object.defineProperty(navigator, 'clipboard', original);
    else Reflect.deleteProperty(navigator, 'clipboard');
  });

  async function mountPaste(clipboard: object, i18n?: DocxEditorBaseProps['i18n']) {
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: clipboard });
    const { ref, view } = await mount({ toolbar: <ToolbarCommand id="paste" />, i18n });
    await selectInThreadFirstWord(ref);
    const session = ref.current!.getEditorRef()!.getYrsSession()!;
    const text = () => session.paragraphs('body').map(paragraph => paragraph.text).join('\n');
    const choosePaste = () => {
      const arrow = view.queryByRole('button', { name: 'Paste options' });
      expect(arrow).not.toBeNull();
      act(() => arrow!.focus());
      fireEvent.click(arrow!);
      const menu = view.getByRole('menu', { name: 'Paste options' });
      const item = within(menu).getAllByRole('menuitem')[0]!;
      fireEvent.mouseDown(item);
      fireEvent.click(item);
    };
    return { view, text, ref, session, choosePaste };
  }

  budgeted('Paste reads unsanitized HTML once from the main button', async () => {
    const html = clipboardFragmentHtml({ paragraphs: [{ text: 'Rich sample' }] });
    const read = mock(async () => [{
      types: ['text/html', 'text/plain'],
      getType: async (type: string) => new Blob([type === 'text/html' ? html : 'Fallback']),
    }]);
    const readText = mock(async () => 'Second read');
    const { view, text } = await mountPaste({ read, readText });
    const before = toast.getHistory().length;
    fireEvent.click(view.getByRole('button', { name: 'Paste' }));
    expect(read).toHaveBeenCalledWith({ unsanitized: ['text/html'] });
    await waitFor(() => expect(text()).toContain('Rich sample'));
    expect(read.mock.calls.length + readText.mock.calls.length).toBe(1);
    expect(toast.getHistory()).toHaveLength(before);
  });

  budgeted('Paste falls back to text without a message when the browser rejects the HTML read as unsupported', async () => {
    const read = mock(async () => { throw new DOMException('Unsupported', 'NotSupportedError'); });
    const readText = mock(async () => 'abc');
    const { choosePaste, text } = await mountPaste({ read, readText });
    const before = toast.getHistory().length;
    choosePaste();
    await waitFor(() => expect(text()).toContain('abc'));
    expect(read).toHaveBeenCalledTimes(1);
    expect(readText).toHaveBeenCalledTimes(1);
    expect(toast.getHistory()).toHaveLength(before);
  });

  budgeted('Paste follows pending composition', async () => {
    const readText = mock(async () => 'Pasted');
    const { view, text } = await mountPaste({ readText });
    const input = view.getByLabelText('Document input') as HTMLTextAreaElement;
    fireEvent.compositionStart(input);
    fireEvent.click(view.getByRole('button', { name: 'Paste' }));
    expect(readText).toHaveBeenCalledTimes(1);
    input.value = '日本';
    fireEvent.compositionEnd(input, { data: '日本' });
    await waitFor(() => expect(text()).toContain('日本Pasted'));
  });

  budgeted('Paste refuses a version change during the read even with the same selection', async () => {
    const pending = Promise.withResolvers<string>();
    const readText = mock(() => pending.promise);
    const { view, text, session, choosePaste } = await mountPaste({ readText });
    const before = text();
    const notices = toast.getHistory().length;
    const version = session.version();
    const selection = session.selection();
    choosePaste();
    expect(readText).toHaveBeenCalledTimes(1);
    const last = session.paragraphs('body').at(-1)!;
    act(() => {
      session.setParagraphAttr(last.paraId, 'alignment', last.properties.alignment === 'right' ? 'center' : 'right');
    });
    expect(session.version()).not.toBe(version);
    expect(session.selection()).toEqual(selection);
    await act(async () => pending.resolve('Stale paste'));
    await waitFor(() => expect(document.activeElement === view.getByLabelText('Document input')).toBe(true));
    expect(text()).toBe(before);
    expect(toast.getHistory().slice(notices)).toEqual([expect.objectContaining({ title: pasteFailed })]);
  });

  budgeted('Paste treats foreign bold HTML like the in-thread paste command', async () => {
    const clipboard = {
      read: async () => [{
        types: ['text/html', 'text/plain'],
        getType: async (type: string) => new Blob([type === 'text/html' ? '<p><b>x</b></p>' : 'x']),
      }],
      readText: async () => 'x',
    };
    const pasted = async (via: 'command' | 'button') => {
      const { choosePaste, ref, session, view } = await mountPaste(clipboard);
      const { paraId } = session.selection()!.anchor;
      const text = () => session.paragraphs('body').find(p => p.paraId === paraId)!.text;
      const expected = 'x' + text().slice(3);
      if (via === 'command') await act(async () => { await ref.current!.commands.execute('paste', null); });
      else choosePaste();
      await waitFor(() => expect(text()).toBe(expected));
      const { bold } = session.selectionContext({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } });
      const result = { text: text(), bold };
      view.unmount();
      return result;
    };
    const command = await pasted('command');
    expect(command.bold).toBe(false);
    expect(await pasted('button')).toEqual(command);
  });

  budgeted('Paste leaves focus outside the toolbar when it moves during the read', async () => {
    const pending = Promise.withResolvers<string>();
    const { view, text } = await mountPaste({ readText: () => pending.promise });
    const other = render(<input aria-label="Other field" />).getByLabelText('Other field');
    const arrow = view.getByRole('button', { name: 'Paste options' });
    act(() => arrow.focus());
    fireEvent.click(arrow);
    const item = view.getByRole('menuitem', { name: /^Paste text only/ });
    fireEvent.mouseDown(item);
    fireEvent.click(item);
    act(() => other.focus());
    await act(async () => pending.resolve('Delayed sample'));
    await waitFor(() => expect(text()).toContain('Delayed sample'));
    await act(async () => { await new Promise<number>(requestAnimationFrame); });
    expect(document.activeElement === other).toBe(true);
  });

  budgeted('Paste reads text once when clipboard.read is absent', async () => {
    const readText = mock(async () => 'Text fallback');
    const { view, text } = await mountPaste({ readText });
    const arrow = view.queryByRole('button', { name: 'Paste options' });
    expect(arrow).not.toBeNull();
    fireEvent.click(arrow!);
    const menu = view.getByRole('menu', { name: 'Paste options' });
    fireEvent.click(within(menu).getAllByRole('menuitem')[0]!);
    await waitFor(() => expect(text()).toContain('Text fallback'));
    expect(readText).toHaveBeenCalledTimes(1);
  });

  budgeted('Paste uses plain text from the same read when HTML is absent', async () => {
    const read = mock(async () => [{
      types: ['text/plain'],
      getType: async () => new Blob(['First read']),
    }]);
    const readText = mock(async () => 'Second read');
    const { view, text } = await mountPaste({ read, readText });
    fireEvent.click(view.getByRole('button', { name: 'Paste' }));
    await waitFor(() => expect(text()).toContain('First read'));
    expect(read).toHaveBeenCalledTimes(1);
    expect(readText).not.toHaveBeenCalled();
  });

  budgeted('Paste text only reads once and returns pointer focus to the editor', async () => {
    const read = mock(async () => []);
    const readText = mock(async () => 'Plain sample');
    const { view, text } = await mountPaste({ read, readText });
    const arrow = view.queryByRole('button', { name: 'Paste options' });
    expect(arrow).not.toBeNull();
    act(() => arrow!.focus());
    fireEvent.click(arrow!);
    const item = view.getByRole('menuitem', { name: /^Paste text only/ });
    fireEvent.mouseDown(item);
    fireEvent.click(item);
    await waitFor(() => expect(text()).toContain('Plain sample'));
    await waitFor(() => expect(document.activeElement === view.getByLabelText('Document input')).toBe(true));
    expect(readText).toHaveBeenCalledTimes(1);
    expect(read.mock.calls.length + readText.mock.calls.length).toBe(1);
  });

  budgeted('Paste reports a refused text fallback in German', async () => {
    const readText = mock(async () => { throw new DOMException('Denied', 'NotAllowedError'); });
    const { view, text } = await mountPaste({ readText }, de);
    const before = text();
    const notices = toast.getHistory().length;
    fireEvent.click(view.getByRole('button', { name: 'Einfügen' }));
    await waitFor(() => expect(view.queryByText('Der Lesezugriff auf die Zwischenablage wurde verweigert.')).not.toBeNull());
    expect(toast.getHistory()).toHaveLength(notices + 1);
    expect(readText).toHaveBeenCalledTimes(1);
    expect(text()).toBe(before);
  });
});

describe('DocxEditor toolbar prop (in-thread engine)', () => {
  budgeted('a command right after scrollToParaId acts on the paragraph it moved to', async () => {
    const { ref } = await mount({ toolbar: COMPACT });
    const editor = ref.current!.getEditorRef()!;
    const session = editor.getYrsSession()!;
    const [from, to] = session.paragraphs('body').filter((paragraph) => paragraph.text.length > 0);
    await act(async () => {
      session.setParagraphAttr(to.paraId, 'alignment', 'right');
      editor.syncYrsInputState(true);
      await ref.current!.flushPendingInput();
    });
    const fromBefore = session.paragraphs('body').find((paragraph) => paragraph.paraId === from.paraId)!;
    const caretIn = async (paraId: string) => {
      await act(async () => {
        session.setSelection({ story: 'body', paraId, offset: 0 });
        editor.syncYrsInputState(false);
      });
    };
    await caretIn(from.paraId);
    const before = ref.current!.commands.getState('alignment').value;
    expect(before).not.toBe('right');
    expect(before).not.toBe('center');
    let moved = false;
    await act(async () => {
      moved = ref.current!.scrollToParaId(to.paraId);
      expect(ref.current!.commands.getState('alignment').value).toBe('right');
      const result = await ref.current!.commands.execute('alignment', { value: 'center' });
      expect(result.ok).toBe(true);
    });
    expect(moved).toBe(true);
    expect(ref.current!.commands.getState('alignment').value).toBe('center');
    const after = session.paragraphs('body');
    expect(after.find((paragraph) => paragraph.paraId === to.paraId)!.properties.alignment).toBe('center');
    expect(after.find((paragraph) => paragraph.paraId === from.paraId)).toEqual(fromBefore);
    await caretIn(from.paraId);
    expect(ref.current!.commands.getState('alignment').value).toBe(before);
  });
});

describe('DocxEditor toolbar prop (worker engine)', () => {
  const workers = setupWorkerEngine();

  async function mountWorker(props: Partial<DocxEditorBaseProps> = {}) {
    const opens = workers.reduce(
      (count, worker) => count + worker.requests.filter((type) => type === 'open').length, 0
    );
    const editor = await mount({ ...props, experimentalWorkerOpen: true });
    expect(workers.length).toBeGreaterThan(0);
    expect(workers.some(
      (worker) => worker.sessions.length > 0 && worker.requests.includes('open')
    )).toBe(true);
    expect(workers.reduce(
      (count, worker) => count + worker.requests.filter((type) => type === 'open').length, 0
    )).toBeGreaterThan(opens);
    await act(async () => {
      await editor.ref.current!.whenLayoutComplete({ timeoutMs: 3000 });
    });
    return editor;
  }

  budgeted('a command right after scrollToParaId acts on the paragraph it moved to', async () => {
    const { ref } = await mountWorker({ toolbar: COMPACT });
    const editor = ref.current!.getEditorRef()!;
    const session = editor.getYrsSession()!;
    const read = await ref.current!.readParagraphs({ view: 'accepted' });
    if (!read.ok) throw new Error(read.failure.message);
    const paragraphs = read.paragraphs.filter((paragraph) => paragraph.story === 'body');
    const [from, to] = paragraphs.filter((paragraph) => paragraph.text.length > 0);
    await act(async () => {
      session.setParagraphAttr(to.paraId, 'alignment', 'right');
      editor.syncYrsInputState(true);
      await ref.current!.flushPendingInput();
    });
    const fromBefore = session.paragraphs('body').find((paragraph) => paragraph.paraId === from.paraId)!;
    const caretIn = async (paraId: string) => {
      await act(async () => {
        expect(ref.current!.scrollToParaId(paraId)).toBe(true);
        await ref.current!.flushPendingInput();
      });
    };
    await caretIn(from.paraId);
    const before = ref.current!.commands.getState('alignment').value;
    expect(before).not.toBe('right');
    expect(before).not.toBe('center');
    let moved = false;
    await act(async () => {
      moved = ref.current!.scrollToParaId(to.paraId);
      expect(ref.current!.commands.getState('alignment').value).toBe('right');
      const result = await ref.current!.commands.execute('alignment', { value: 'center' });
      expect(result.ok).toBe(true);
    });
    expect(moved).toBe(true);
    expect(ref.current!.commands.getState('alignment').value).toBe('center');
    const after = session.paragraphs('body');
    expect(after.find((paragraph) => paragraph.paraId === to.paraId)!.properties.alignment).toBe('center');
    expect(after.find((paragraph) => paragraph.paraId === from.paraId)).toEqual(fromBefore);
    await caretIn(from.paraId);
    expect(ref.current!.commands.getState('alignment').value).toBe(before);
  });
});
