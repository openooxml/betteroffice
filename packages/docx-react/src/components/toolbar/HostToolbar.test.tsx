import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, mock, spyOn, test } from 'bun:test';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { createDocxCommandController } from '../../commands/createDocxCommandStore';
import { isMacPlatform } from '../../commands/descriptors';
import { PLAIN_CONTEXT, testBinding } from '../../commands/testing';
import { useKeyboardShortcuts } from '../DocxEditor/hooks/useKeyboardShortcuts';
import type { DocxCommandController } from '../../commands/createDocxCommandStore';

const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
// Loaded after the DOM exists: Radix picks its layout-effect hook at import time.
const {
  DocxCommandProvider,
  EditorToolbar,
  ToolbarButton,
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarCommandSelect,
  ToolbarGroup,
  useDocxCommandState,
} = await import('../../index');

/** Queries the current document; `screen` stays bound to the first registered one. */
function screen() {
  return within(document.body);
}

const MOD = isMacPlatform() ? { metaKey: true } : { ctrlKey: true };

afterEach(cleanup);
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

function editor(overrides = {}) {
  const harness = testBinding(overrides);
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  return { harness, controller };
}

function CompactToolbar({ onHostAction }: { onHostAction(): void }) {
  return (
    <EditorToolbar>
      <EditorToolbar.Toolbar>
        <ToolbarGroup label="Formatting">
          <ToolbarCommandSelect id="paragraphStyle" />
          <ToolbarCommandButton id="bold" />
        </ToolbarGroup>
        <ToolbarCommandButton id="undo" />
        <EditorToolbar.Review />
        <ToolbarButton title="Host action" onClick={onHostAction}>
          Host action
        </ToolbarButton>
      </EditorToolbar.Toolbar>
    </EditorToolbar>
  );
}

function Shortcuts({ controller }: { controller: DocxCommandController }) {
  useKeyboardShortcuts({
    commands: controller,
    pagedEditorRef: { current: null },
    disableFindReplaceShortcuts: false,
    tableSelection: { state: { tableIndex: null } } as never,
  });
  return null;
}

function precedes(a: Element, b: Element): boolean {
  return (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) !== 0;
}

function reasonOf(element: Element): string | null {
  const id = element.getAttribute('aria-describedby');
  return id ? (document.getElementById(id)?.textContent ?? null) : null;
}

describe('Paste split button', () => {
  const restore: Array<() => void> = [];
  afterEach(() => {
    for (const reset of restore.splice(0)) reset();
  });

  function browser(key: 'clipboard' | 'permissions', value: unknown) {
    const previous = Object.getOwnPropertyDescriptor(navigator, key);
    Object.defineProperty(navigator, key, { configurable: true, value });
    restore.push(() => {
      if (previous) Object.defineProperty(navigator, key, previous);
      else Reflect.deleteProperty(navigator, key);
    });
  }

  function mount(overrides = {}) {
    const { controller, harness } = editor(overrides);
    render(
      <DocxCommandProvider commands={controller.store}>
        <ToolbarCommand id="paste" />
      </DocxCommandProvider>
    );
    const main = screen().getByRole('button', { name: 'Paste' });
    const arrow = screen().queryByRole('button', { name: 'Paste options' });
    expect(arrow).not.toBeNull();
    return { main, arrow: arrow!, controller, harness };
  }

  test('closes Paste options when editing is disabled', () => {
    browser('clipboard', { readText: async () => '' });
    browser('permissions', undefined);
    const { arrow, controller, harness } = mount();
    fireEvent.click(arrow);
    expect(arrow.getAttribute('aria-expanded')).toBe('true');
    for (const readOnly of [true, false]) {
      harness.update({ readOnly });
      act(() => controller.refresh());
      expect(arrow.getAttribute('aria-expanded')).toBe('false');
      expect(screen().queryByRole('menu')).toBeNull();
    }
  });

  test('exposes live Paste shortcuts on menu items', () => {
    browser('clipboard', { readText: async () => '' });
    browser('permissions', undefined);
    const { arrow, controller } = mount();
    fireEvent.click(arrow);
    const shortcuts = () => screen().getAllByRole('menuitem').map(item => item.getAttribute('aria-keyshortcuts'));
    const mod = isMacPlatform() ? 'Meta' : 'Control';
    expect(shortcuts()).toEqual([`${mod}+V`, `${mod}+Shift+V`]);
    act(() => { controller.setShortcuts({ paste: null, pasteAsPlainText: 'Mod+Alt+V' }); });
    expect(shortcuts()).toEqual([null, `${mod}+Alt+V`]);
  });

  test('shows exactly two choices with live shortcuts', () => {
    browser('clipboard', { readText: async () => '' });
    browser('permissions', undefined);
    const { arrow, controller } = mount();
    fireEvent.click(arrow);
    const labels = () => within(screen().getByRole('menu')).getAllByRole('menuitem').map(item => item.textContent);
    expect(labels()).toEqual([
      'Paste' + (isMacPlatform() ? '⌘V' : 'Ctrl+V'),
      'Paste text only' + (isMacPlatform() ? '⇧⌘V' : 'Ctrl+Shift+V'),
    ]);
    act(() => { controller.setShortcuts({ paste: null, pasteAsPlainText: 'Mod+Alt+V' }); });
    expect(labels()).toEqual(['Paste', 'Paste text only' + (isMacPlatform() ? '⌥⌘V' : 'Ctrl+Alt+V')]);
  });

  test.each([
    ['unsupported', 'This browser cannot read the clipboard.'],
    ['denied', 'Clipboard read permission was denied.'],
    ['read-only', 'commands.reasons.readOnly'],
    ['viewing', 'commands.reasons.viewingMode'],
  ])('explains why both buttons are disabled when %s', async (cause, reason) => {
    browser('clipboard', cause === 'unsupported' ? undefined : { readText: async () => '' });
    browser('permissions', { query: async () => ({ state: cause === 'denied' ? 'denied' : 'prompt' }) });
    const { main, arrow, harness } = mount({
      readOnly: cause === 'read-only',
      mode: cause === 'viewing' ? 'viewing' : 'editing',
    });
    await act(async () => {});
    for (const button of [main, arrow]) {
      expect(button.getAttribute('aria-disabled')).toBe('true');
      expect(reasonOf(button)).toBe(reason);
      fireEvent.click(button);
    }
    expect(screen().queryByRole('menu')).toBeNull();
    expect(harness.calls).toEqual([]);
  });
});

describe('host-composed toolbar', () => {
  test('renders built-in controls in the host order next to a host action', async () => {
    const { harness, controller } = editor();
    let hostActions = 0;
    render(
      <DocxCommandProvider commands={controller.store}>
        <CompactToolbar onHostAction={() => (hostActions += 1)} />
      </DocxCommandProvider>
    );
    const toolbar = screen().getByRole('toolbar');
    expect(toolbar.closest('.oox-root')).not.toBeNull();
    const style = within(toolbar).getByLabelText('Select paragraph style');
    const bold = within(toolbar).getByRole('button', { name: 'Bold' });
    const undo = within(toolbar).getByRole('button', { name: 'Undo' });
    const review = within(toolbar).getByRole('group', { name: 'Review' });
    const host = within(toolbar).getByRole('button', { name: 'Host action' });
    expect(precedes(style, bold)).toBe(true);
    expect(precedes(bold, undo)).toBe(true);
    expect(precedes(undo, review)).toBe(true);
    expect(precedes(review, host)).toBe(true);
    expect(style.textContent).toContain('Normal text');
    for (const name of ['Accept change', 'Reject change', 'Previous change', 'Next change']) {
      within(review).getByRole('button', { name });
    }

    fireEvent.click(bold);
    fireEvent.click(host);
    await act(async () => {});
    expect(hostActions).toBe(1);
    expect(harness.calls).toEqual([{ id: 'bold', args: null, ordered: true }]);
  });

  test('the font size button is named by the size it shows', () => {
    const { controller } = editor();
    render(
      <DocxCommandProvider commands={controller.store}>
        <EditorToolbar><EditorToolbar.Toolbar><ToolbarCommandSelect id="fontSize" /></EditorToolbar.Toolbar></EditorToolbar>
      </DocxCommandProvider>
    );
    expect(screen().getByRole('button', { name: 'Select font size: 11' }).textContent).toBe('11');
  });

  test('reflects mixed marks, history and review availability with reasons', async () => {
    const { harness, controller } = editor({ currentRevisionId: null, canUndo: false });
    render(
      <DocxCommandProvider commands={controller.store}>
        <CompactToolbar onHostAction={() => {}} />
      </DocxCommandProvider>
    );
    const bold = screen().getByRole('button', { name: 'Bold' });
    expect(bold.getAttribute('aria-pressed')).toBe('false');
    const undo = screen().getByRole('button', { name: 'Undo' });
    expect(undo.getAttribute('aria-disabled')).toBe('true');
    expect(reasonOf(undo)).toBe('commands.reasons.nothingToUndo');
    const accept = screen().getByRole('button', { name: 'Accept change' });
    expect(reasonOf(accept)).toBe('commands.reasons.revisionRequired');

    harness.update({
      canUndo: true,
      currentRevisionId: 'r1',
      selection: { context: { ...PLAIN_CONTEXT, bold: 'mixed' }, fontFamily: null, fontSize: null },
    });
    act(() => controller.refresh());
    expect(bold.getAttribute('aria-pressed')).toBe('mixed');
    expect(undo.hasAttribute('aria-disabled')).toBe(false);
    expect(accept.hasAttribute('aria-disabled')).toBe(false);

    fireEvent.click(undo);
    fireEvent.click(accept);
    await act(async () => {});
    expect(harness.calls.map((call) => call.id)).toEqual(['undo', 'reviewAccept']);
  });

  test('a press on Accept or Reject decides one change and goes on to the next', async () => {
    let time = 1000;
    const clock = spyOn(performance, 'now').mockImplementation(() => time);
    const after = (ms: number) => act(() => new Promise<void>((resolve) => {
      time += ms;
      setTimeout(resolve, 10);
    }));
    try {
      for (const [name, id] of [['Accept change', 'reviewAccept'], ['Reject change', 'reviewReject']] as const) {
        const { harness, controller } = editor();
        const goOnReview = mock(() => {});
        harness.binding.goOnReview = goOnReview;
        render(
          <DocxCommandProvider commands={controller.store}>
            <CompactToolbar onHostAction={() => {}} />
          </DocxCommandProvider>
        );
        const button = screen().getByRole('button', { name });
        const pressed = () => [harness.calls.map((call) => call.id), goOnReview.mock.calls.length];
        fireEvent.click(button, { detail: 1 });
        await after(180);
        fireEvent.click(button, { detail: 2 });
        await after(180);
        expect(pressed()).toEqual([[id], 1]);
        fireEvent.click(button, { detail: 3 });
        await after(0);
        expect(pressed()).toEqual([[id, id], 2]);
        // A click after one elsewhere, and the keyboard.
        for (const detail of [1, 0]) {
          fireEvent.click(button, { detail });
          await after(0);
        }
        expect(pressed()).toEqual([[id, id, id, id], 4]);
        harness.state.result = () => ({ ok: false, failure: { code: 'command-failed', message: 'Refused' } });
        fireEvent.click(button);
        await after(0);
        expect(pressed()).toEqual([[id, id, id, id, id], 4]);
        // The browser clicks the button again for every repeat it may handle.
        expect([false, true].map((repeat) => fireEvent.keyDown(button, { key: 'Enter', repeat }))).toEqual([true, false]);
        cleanup();
      }
    } finally {
      clock.mockRestore();
    }
  });

  test('a button that names its change decides at every press and stays', async () => {
    const { harness, controller } = editor();
    const goOnReview = mock(() => {});
    harness.binding.goOnReview = goOnReview;
    const named = (revisionId: string) => (
      <DocxCommandProvider commands={controller.store}>
        <ToolbarCommandButton id="reviewAccept" args={{ revisionId }} />
      </DocxCommandProvider>
    );
    const view = render(named('r1'));
    for (const revisionId of ['r1', 'r2']) {
      view.rerender(named(revisionId));
      fireEvent.click(screen().getByRole('button', { name: 'Accept change' }));
    }
    await act(async () => {});
    expect(harness.calls.map((call) => call.args)).toEqual([{ revisionId: 'r1' }, { revisionId: 'r2' }]);
    expect(goOnReview).not.toHaveBeenCalled();
  });

  test('keyboard shortcuts and toolbar clicks run the same command', async () => {
    const { harness, controller } = editor();
    render(
      <DocxCommandProvider commands={controller.store}>
        <Shortcuts controller={controller} />
        <CompactToolbar onHostAction={() => {}} />
      </DocxCommandProvider>
    );
    const bold = screen().getByRole('button', { name: 'Bold' });
    fireEvent.click(bold);
    fireEvent.keyDown(bold, { key: 'b', ...MOD });
    await act(async () => {});
    expect(harness.calls).toEqual([
      { id: 'bold', args: null, ordered: true },
      { id: 'bold', args: null, ordered: true },
    ]);
  });

  test('dispatches clear formatting for the platform at keydown and leaves Mac system chords alone', async () => {
    const originalPlatform = Object.getOwnPropertyDescriptor(navigator, 'platform');
    try {
      Object.defineProperty(navigator, 'platform', { configurable: true, value: 'Linux x86_64' });
      const { harness, controller } = editor();
      render(
        <DocxCommandProvider commands={controller.store}>
          <Shortcuts controller={controller} />
          <EditorToolbar>
            <EditorToolbar.Toolbar>
              <ToolbarCommandButton id="clearFormatting" />
            </EditorToolbar.Toolbar>
          </EditorToolbar>
        </DocxCommandProvider>
      );
      const clear = screen().getByRole('button', { name: 'Clear formatting' });
      expect(controller.store.getDescriptor('clearFormatting').shortcuts).toEqual([
        { chord: 'Mod+Space', args: null, platform: 'other' },
      ]);
      expect(fireEvent.keyDown(clear, { key: ' ', code: 'Space', ctrlKey: true })).toBe(false);
      expect(fireEvent.keyDown(clear, { key: '\\', code: 'Backslash', ctrlKey: true })).toBe(true);
      expect(fireEvent.keyDown(clear, { key: '\\', code: 'Backslash', metaKey: true })).toBe(true);
      await act(async () => {});
      expect(harness.calls.map((call) => call.id)).toEqual(['clearFormatting']);

      Object.defineProperty(navigator, 'platform', { configurable: true, value: 'MacIntel' });
      expect(controller.store.getDescriptor('clearFormatting').shortcuts).toEqual([
        { chord: 'Mod+\\', args: null, platform: 'mac' },
      ]);
      expect(fireEvent.keyDown(clear, { key: ' ', code: 'Space', ctrlKey: true })).toBe(true);
      expect(fireEvent.keyDown(clear, { key: ' ', code: 'Space', metaKey: true })).toBe(true);
      await act(async () => {});
      expect(harness.calls.map((call) => call.id)).toEqual(['clearFormatting']);
      expect(fireEvent.keyDown(clear, { key: '\\', code: 'Backslash', metaKey: true })).toBe(false);
      await act(async () => {});
      expect(harness.calls).toEqual([
        { id: 'clearFormatting', args: null, ordered: true },
        { id: 'clearFormatting', args: null, ordered: true },
      ]);
    } finally {
      if (originalPlatform) Object.defineProperty(navigator, 'platform', originalPlatform);
      else Reflect.deleteProperty(navigator, 'platform');
    }
  });

  test('keeps two editors isolated', async () => {
    const first = editor();
    const second = editor();
    render(
      <>
        <DocxCommandProvider commands={first.controller.store}>
          <Shortcuts controller={first.controller} />
          <div data-testid="first">
            <CompactToolbar onHostAction={() => {}} />
          </div>
        </DocxCommandProvider>
        <DocxCommandProvider commands={second.controller.store}>
          <Shortcuts controller={second.controller} />
          <div data-testid="second">
            <CompactToolbar onHostAction={() => {}} />
          </div>
        </DocxCommandProvider>
      </>
    );
    const secondBold = within(screen().getByTestId('second')).getByRole('button', { name: 'Bold' });
    fireEvent.click(within(screen().getByTestId('first')).getByRole('button', { name: 'Undo' }));
    fireEvent.keyDown(secondBold, { key: 'b', ...MOD });
    await act(async () => {});
    expect(first.harness.calls.map((call) => call.id)).toEqual(['undo']);
    expect(second.harness.calls.map((call) => call.id)).toEqual(['bold']);

    second.harness.update({ mode: 'viewing' });
    act(() => second.controller.refresh());
    expect(secondBold.getAttribute('aria-disabled')).toBe('true');
    expect(
      within(screen().getByTestId('first')).getByRole('button', { name: 'Bold' }).hasAttribute(
        'aria-disabled'
      )
    ).toBe(false);
  });

  test('a mounted control keeps its snapshot past the cache limit', () => {
    const { harness, controller } = editor();
    const seen: unknown[] = [];
    function Probe() {
      seen.push(useDocxCommandState('fontFamily', { family: 'Georgia' }));
      return null;
    }
    render(
      <DocxCommandProvider commands={controller.store}>
        <Probe />
      </DocxCommandProvider>
    );
    const rendered = seen.length;
    for (let round = 0; round < 3; round += 1) {
      for (let points = 1; points <= 1200; points += 1) {
        controller.store.getState('fontSize', { points: round * 2000 + points });
      }
      harness.update({ canUndo: !controller.store.getState('undo').enabled });
      act(() => controller.refresh());
    }
    expect(seen.length).toBe(rendered);
    expect(controller.store.getState('fontFamily', { family: 'Georgia' }) as unknown).toBe(seen[0]);
  });

  test('external chrome follows the editor locale and color mode', () => {
    const { harness, controller } = editor();
    render(
      <DocxCommandProvider commands={controller.store}>
        <CompactToolbar onHostAction={() => {}} />
      </DocxCommandProvider>
    );
    const root = screen().getByRole('toolbar').closest('.oox-root')!;
    expect(root.classList.contains('dark')).toBe(false);
    expect(screen().queryByRole('button', { name: 'Fett' })).toBeNull();

    harness.state.chrome = {
      i18n: { formattingBar: { bold: 'Fett' } } as never,
      isDark: true,
      theme: null,
    };
    act(() => controller.refresh());
    expect(root.classList.contains('dark')).toBe(true);
    expect(screen().getByRole('button', { name: 'Fett' })).toBeDefined();
  });

  test('shortcuts inside a selector popup reach only the editor that owns it', async () => {
    const first = editor();
    const second = editor();
    render(
      <>
        <DocxCommandProvider commands={first.controller.store}>
          <Shortcuts controller={first.controller} />
          <div data-testid="first">
            <CompactToolbar onHostAction={() => {}} />
          </div>
        </DocxCommandProvider>
        <DocxCommandProvider commands={second.controller.store}>
          <Shortcuts controller={second.controller} />
          <div data-testid="second">
            <CompactToolbar onHostAction={() => {}} />
          </div>
        </DocxCommandProvider>
      </>
    );
    const trigger = within(screen().getByTestId('second')).getByLabelText('Select paragraph style');
    await act(async () => {
      trigger.focus();
      fireEvent.keyDown(trigger, { key: 'Enter' });
    });
    const listbox = screen().getByRole('listbox');
    expect(screen().getByTestId('second').contains(listbox)).toBe(false);
    const saved = fireEvent.keyDown(listbox, { key: 's', ...MOD });
    await act(async () => {});
    expect(saved).toBe(false);
    expect(first.harness.calls).toEqual([]);
    expect(second.harness.calls.map((call) => call.id)).toEqual(['save']);
  });

  test('deleting a selected table ignores editing keys typed into a text field', () => {
    const { controller } = editor();
    const actions: string[] = [];
    const containerRef = { current: null as HTMLDivElement | null };
    function TableShortcuts() {
      useKeyboardShortcuts({
        commands: controller,
        pagedEditorRef: { current: null },
        containerRef,
        disableFindReplaceShortcuts: false,
        tableSelection: {
          state: { tableIndex: 0 },
          handleAction: (action: string) => actions.push(action),
        } as never,
      });
      return null;
    }
    render(
      <div ref={containerRef}>
        <TableShortcuts />
        <input aria-label="Plugin note" />
        <button type="button">Plugin action</button>
      </div>
    );
    const typed = fireEvent.keyDown(screen().getByLabelText('Plugin note'), { key: 'Backspace' });
    expect(typed).toBe(true);
    expect(actions).toEqual([]);
    const pressed = fireEvent.keyDown(screen().getByRole('button', { name: 'Plugin action' }), {
      key: 'Delete',
    });
    expect(pressed).toBe(false);
    expect(actions).toEqual(['deleteTable']);
  });

  test('offers stable unavailable state before an editor is attached', () => {
    function Probe() {
      const state = useDocxCommandState('bold');
      return <output>{state.enabled ? 'enabled' : state.disabledReason.code}</output>;
    }
    render(
      <DocxCommandProvider commands={null}>
        <Probe />
      </DocxCommandProvider>
    );
    expect(screen().getByRole('status').textContent).toBe('editor-unavailable');
  });
});
