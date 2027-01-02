import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { useState } from 'react';
import { generateThemeTintShadeMatrix } from '@betteroffice/docx/utils';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import {
  DocxCommandProvider,
  EditorToolbar,
  ToolbarButton,
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarGroup,
  ToolbarOverflow,
} from '../../index';
import { createDocxCommandController } from '../../commands/createDocxCommandStore';
import { testBinding } from '../../commands/testing';
import { loadMenuList } from '../../../../../shared/react-toolbar/menuListLoader';

await loadMenuList();

const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');

/** Queries the current document; `screen` stays bound to the first registered one. */
function screen() {
  return within(document.body);
}

let railWidth = 1000;
const originalRect = HTMLElement.prototype.getBoundingClientRect;

function rect(width: number): DOMRect {
  return {
    width,
    height: 28,
    top: 0,
    left: 0,
    right: width,
    bottom: 28,
    x: 0,
    y: 0,
    toJSON() {},
  } as DOMRect;
}

function visibleText(element: Element): string {
  let text = '';
  for (const node of Array.from(element.childNodes)) {
    if (node.nodeType === Node.TEXT_NODE) text += node.textContent ?? '';
    else if (node instanceof Element && !node.hasAttribute('hidden')) text += visibleText(node);
  }
  return text;
}

beforeAll(() => {
  HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
    if (this.getAttribute('role') === 'toolbar') return rect(railWidth);
    if (this.parentElement?.hasAttribute('data-toolbar-items')) {
      const controls = this.querySelectorAll('button').length;
      return rect(Math.max(24, controls * 28 + visibleText(this).length * 7));
    }
    if (this.querySelector(':scope > [data-testid="toolbar-more"]')) return rect(28);
    return originalRect.call(this);
  };
});

afterEach(cleanup);
afterAll(async () => {
  HTMLElement.prototype.getBoundingClientRect = originalRect;
  if (ownsDom) await GlobalRegistrator.unregister();
});

function resize(width: number) {
  railWidth = width;
  act(() => {
    window.dispatchEvent(new Event('resize'));
  });
}

function mount(hostLabel = 'Share', overrides = {}) {
  railWidth = 1000;
  const harness = testBinding({ canUndo: false, ...overrides });
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  let shared = 0;
  const view = render(
    <DocxCommandProvider commands={controller.store}>
      <EditorToolbar>
        <EditorToolbar.Toolbar>
          <ToolbarGroup label="Formatting">
            <ToolbarCommandButton id="bold" />
            <ToolbarCommandButton id="italic" />
          </ToolbarGroup>
          <ToolbarGroup label="History">
            <ToolbarCommandButton id="undo" />
            <ToolbarCommandButton id="redo" />
          </ToolbarGroup>
          <ToolbarGroup label="Styles">
            <ToolbarCommand id="alignment" />
          </ToolbarGroup>
          <ToolbarButton title={hostLabel} onClick={() => (shared += 1)}>
            {hostLabel}
          </ToolbarButton>
          <ToolbarOverflow label="Custom widget" onSelect={() => (shared += 10)}>
            <span>Custom widget</span>
          </ToolbarOverflow>
          <span data-testid="unrepresented">Plain</span>
        </EditorToolbar.Toolbar>
      </EditorToolbar>
    </DocxCommandProvider>
  );
  return { harness, view, shared: () => shared };
}

function more(): HTMLElement {
  return screen().getByTestId('toolbar-more');
}

function openWithKeyboard(key = 'ArrowDown') {
  const trigger = more();
  act(() => trigger.focus());
  fireEvent.keyDown(trigger, { key });
  return screen().getByRole('menu', { name: 'More actions' });
}

function menuItems(menu: HTMLElement): HTMLElement[] {
  return Array.from(
    menu.querySelectorAll<HTMLElement>(
      '[role="menuitem"], [role="menuitemcheckbox"], [role="menuitemradio"]'
    )
  ).filter((item) => item.closest('[role="menu"]') === menu);
}

describe('toolbar overflow', () => {
  test('keeps everything in the row when it fits', () => {
    mount();
    expect(screen().queryByTestId('toolbar-more')).toBeNull();
  });

  test('puts Accept and Reject into the menu when the row is too narrow for them', () => {
    const previousRect = HTMLElement.prototype.getBoundingClientRect;
    HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
      return this.style.display === 'contents' ? rect(0) : previousRect.call(this);
    };
    try {
      railWidth = 1000;
      const controller = createDocxCommandController();
      controller.attach(testBinding().binding);
      render(
        <DocxCommandProvider commands={controller.store}>
          <EditorToolbar>
            <EditorToolbar.Toolbar>
              <ToolbarCommandButton id="bold" />
              <ToolbarCommandButton id="reviewAccept" />
              <ToolbarCommandButton id="reviewReject" />
            </EditorToolbar.Toolbar>
          </EditorToolbar>
        </DocxCommandProvider>
      );
      expect(screen().queryByTestId('toolbar-more')).toBeNull();
      resize(40);
      const entries = menuItems(openWithKeyboard()).map((item) => item.textContent ?? '');
      expect(['Accept change', 'Reject change'].map((name) => entries.some((entry) => entry.includes(name)))).toEqual([true, true]);
    } finally {
      HTMLElement.prototype.getBoundingClientRect = previousRect;
    }
  });

  test.each([
    ['converges when hidden groups measure narrower', false],
    ['converges when groups measure narrower while More takes row space', true],
  ] as const)('%s', (_name, rowDependent) => {
    const previousRect = HTMLElement.prototype.getBoundingClientRect;
    railWidth = 100;
    HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
      if (rowDependent && this.hasAttribute('data-toolbar-items')) {
        const trigger = this.parentElement?.querySelector<HTMLElement>(
          '[data-testid="toolbar-more"]'
        )?.parentElement?.parentElement;
        const moreWidth =
          trigger && trigger.style.position !== 'absolute'
            ? trigger.getBoundingClientRect().width
            : 0;
        return rect(railWidth - moreWidth);
      }
      if (this.parentElement?.hasAttribute('data-toolbar-items')) {
        if (rowDependent) return rect(this.parentElement.getBoundingClientRect().width * 0.6);
        return rect(this.style.position === 'absolute' ? 20 : 100);
      }
      if (this.querySelector(':scope > span > [data-testid="toolbar-more"]')) return rect(28);
      return previousRect.call(this);
    };
    try {
      const controller = createDocxCommandController();
      controller.attach(testBinding().binding);
      const tree = (
        <DocxCommandProvider commands={controller.store}>
          <EditorToolbar>
            <EditorToolbar.Toolbar style={{ padding: 0 }}>
              <ToolbarGroup label="A">
                <ToolbarCommandButton id="bold" />
              </ToolbarGroup>
              <ToolbarGroup label="B">
                <ToolbarCommandButton id="italic" />
              </ToolbarGroup>
            </EditorToolbar.Toolbar>
          </EditorToolbar>
        </DocxCommandProvider>
      );
      expect(() => render(tree)).not.toThrow();
      const groups = document.querySelectorAll('[data-toolbar-items] > [role="group"]');
      const expectedHidden = [rowDependent ? null : 'true', 'true'];
      expect(Array.from(groups, (group) => group.getAttribute('aria-hidden'))).toEqual(expectedHidden);
      const trigger = screen().getByRole('button', { name: 'More actions' });
      expect(trigger).toBe(more());
      expect(trigger.parentElement?.parentElement?.style.position).toBe('');
      expect(() => resize(100)).not.toThrow();
      expect(Array.from(groups, (group) => group.getAttribute('aria-hidden'))).toEqual(expectedHidden);
      expect(screen().getByRole('button', { name: 'More actions' })).toBe(trigger);
      expect(trigger.parentElement?.parentElement?.style.position).toBe('');
      expect(menuItems(openWithKeyboard()).map((item) => item.dataset.label)).toEqual(
        rowDependent ? ['Italic'] : ['Bold', 'Italic']
      );
    } finally {
      cleanup();
      HTMLElement.prototype.getBoundingClientRect = previousRect;
    }
  });

  test('preserves scrolling on an unchanged measurement with focus outside the row', () => {
    railWidth = 10;
    const controller = createDocxCommandController();
    controller.attach(testBinding().binding);
    const tree = () => (
      <>
        <button type="button">Outside</button>
        <DocxCommandProvider commands={controller.store}>
          <EditorToolbar>
            <EditorToolbar.Toolbar style={{ padding: 0 }}>
              <span data-testid="unrepresented" style={{ flexShrink: 0 }}>
                Plain
              </span>
              <ToolbarGroup label="Formatting">
                <ToolbarCommandButton id="bold" />
              </ToolbarGroup>
            </EditorToolbar.Toolbar>
          </EditorToolbar>
        </DocxCommandProvider>
      </>
    );
    const view = render(tree());
    const row = screen().getByRole('toolbar').querySelector<HTMLElement>('[data-toolbar-items]')!;
    const units = Array.from(row.children) as HTMLElement[];
    const trigger = more();
    const wrapper = trigger.parentElement!.parentElement!;
    const moreWidth = 28 + (parseFloat(getComputedStyle(wrapper).marginLeft) || 0);
    const unitWidth = (unit: HTMLElement) => (unit.dataset.testid === 'unrepresented' ? 100 : 20);
    let scrollLeft = 0;
    Object.defineProperties(row, {
      clientWidth: {
        get: () => railWidth - (wrapper.style.position === 'absolute' ? 0 : moreWidth),
      },
      scrollWidth: {
        get: () =>
          Math.max(
            row.clientWidth,
            units.reduce(
              (sum, unit) => sum + (unit.style.position === 'absolute' ? 0 : unitWidth(unit)),
              0
            )
          ),
      },
      scrollLeft: {
        get: () => scrollLeft,
        set: (value: number) => {
          scrollLeft = Math.max(0, Math.min(value, row.scrollWidth - row.clientWidth));
        },
      },
    });
    const mockRect = (element: HTMLElement, width: () => number) => {
      element.getBoundingClientRect = () => {
        row.scrollLeft = row.scrollLeft;
        return rect(width());
      };
    };
    mockRect(row, () => row.clientWidth);
    mockRect(wrapper, () => 28);
    units.forEach((unit) => mockRect(unit, () => unitWidth(unit)));
    resize(100);
    expect(row.style.overflowX).toBe('auto');
    expect(units[0].getAttribute('aria-hidden')).toBeNull();
    expect(units[1].getAttribute('aria-hidden')).toBe('true');
    act(() => screen().getByRole('button', { name: 'Outside' }).focus());
    expect(row.contains(document.activeElement)).toBe(false);
    expect(row.scrollWidth - row.clientWidth).toBe(28);
    row.scrollLeft = 28;
    expect(row.scrollLeft).toBe(28);
    view.rerender(tree());
    expect(more()).toBe(trigger);
    expect(row.scrollLeft).toBe(28);
  });

  test('moves whole trailing groups into More and keeps every action reachable', () => {
    mount();
    resize(120);
    const toolbar = screen().getByRole('toolbar');
    const group = (label: string) =>
      toolbar.querySelector<HTMLElement>(`[role="group"][aria-label="${label}"]`)!;
    expect(within(toolbar).getByRole('group', { name: 'Formatting' })).toBe(group('Formatting'));
    const history = group('History');
    expect(history.getAttribute('aria-hidden')).toBe('true');
    expect((history as HTMLElement & { inert: boolean }).inert).toBe(true);
    expect(screen().getByTestId('unrepresented').getAttribute('aria-hidden')).toBeNull();
    const row = toolbar.querySelector<HTMLElement>('[data-toolbar-items]')!;
    expect(row.style.overflowX).not.toBe('auto');

    const menu = openWithKeyboard();
    const labels = menuItems(menu).map((item) => item.dataset.label);
    expect(labels).toEqual(['Undo', 'Redo', 'Alignment', 'Share', 'Custom widget']);
    expect(within(menu).getByRole('group', { name: 'History' })).toBeDefined();

    resize(10);
    const everything = openWithKeyboard();
    expect(menuItems(everything).map((item) => item.dataset.label)).toEqual([
      'Bold',
      'Italic',
      'Undo',
      'Redo',
      'Alignment',
      'Share',
      'Custom widget',
    ]);
  });

  test('keeps a group with a control that has no menu entry reachable in the row', () => {
    const shared: string[] = [];
    const controller = createDocxCommandController();
    controller.attach(testBinding().binding);
    render(
      <DocxCommandProvider commands={controller.store}>
        <EditorToolbar>
          <EditorToolbar.Toolbar>
            <ToolbarGroup label="Sharing">
              <ToolbarCommandButton id="bold" />
              <button type="button" onClick={() => shared.push('share')}>
                Share
              </button>
            </ToolbarGroup>
            <ToolbarGroup label="History">
              <ToolbarCommandButton id="undo" />
              <ToolbarCommandButton id="redo" />
            </ToolbarGroup>
          </EditorToolbar.Toolbar>
        </EditorToolbar>
      </DocxCommandProvider>
    );
    resize(10);
    const toolbar = screen().getByRole('toolbar');
    const group = (label: string) =>
      toolbar.querySelector<HTMLElement>(`[role="group"][aria-label="${label}"]`)!;
    expect(group('Sharing').getAttribute('aria-hidden')).toBeNull();
    expect((group('Sharing') as HTMLElement & { inert?: boolean }).inert).toBeFalsy();
    const share = within(toolbar).getByRole('button', { name: 'Share' });
    fireEvent.click(share);
    expect(shared).toEqual(['share']);
    const row = toolbar.querySelector<HTMLElement>('[data-toolbar-items]')!;
    expect(row.style.overflowX).toBe('auto');
    row.getBoundingClientRect = () => rect(10);
    share.getBoundingClientRect = () =>
      ({ ...rect(28), left: 30 - row.scrollLeft, right: 58 - row.scrollLeft }) as DOMRect;
    act(() => share.focus());
    expect(document.activeElement).toBe(share);
    expect(row.scrollLeft).toBe(30);
    row.scrollLeft = 0;
    resize(9);
    expect(row.scrollLeft).toBe(30);
    expect(group('History').getAttribute('aria-hidden')).toBe('true');
    expect(menuItems(openWithKeyboard()).map((item) => item.dataset.label)).toEqual([
      'Undo',
      'Redo',
    ]);
    resize(1000);
    expect(row.style.overflowX).not.toBe('auto');
  });

  test('long labels need more room', () => {
    mount('Share with the whole team');
    resize(340);
    const menu = openWithKeyboard();
    expect(menuItems(menu).map((item) => item.dataset.label)).toContain(
      'Share with the whole team'
    );
    cleanup();
    mount('Share');
    resize(340);
    expect(screen().queryByTestId('toolbar-more')).toBeNull();
  });

  test('supports menu keyboard navigation, typeahead and Escape', () => {
    mount();
    resize(10);
    const menu = openWithKeyboard();
    const items = menuItems(menu);
    expect(document.activeElement).toBe(items[0]);
    fireEvent.keyDown(document.activeElement!, { key: 'ArrowDown' });
    expect(document.activeElement).toBe(items[1]);
    fireEvent.keyDown(document.activeElement!, { key: 'End' });
    expect(document.activeElement).toBe(items[items.length - 1]);
    fireEvent.keyDown(document.activeElement!, { key: 'ArrowDown' });
    expect(document.activeElement).toBe(items[0]);
    fireEvent.keyDown(document.activeElement!, { key: 'Home' });
    expect(document.activeElement).toBe(items[0]);
    fireEvent.keyDown(document.activeElement!, { key: 'r' });
    expect(document.activeElement?.getAttribute('data-label')).toBe('Redo');
    fireEvent.keyDown(document.activeElement!, { key: 'Escape' });
    expect(screen().queryByRole('menu')).toBeNull();
    expect(document.activeElement).toBe(more());

    const reopened = openWithKeyboard('ArrowUp');
    const last = menuItems(reopened);
    expect(document.activeElement).toBe(last[last.length - 1]);
  });

  test('explains disabled entries and runs enabled ones', async () => {
    const { harness, shared } = mount();
    resize(10);
    const menu = openWithKeyboard();
    const undo = menuItems(menu).find((item) => item.dataset.label === 'Undo')!;
    expect(undo.getAttribute('aria-disabled')).toBe('true');
    const description = document.getElementById(undo.getAttribute('aria-describedby')!);
    expect(description?.textContent).toBe('commands.reasons.nothingToUndo');
    act(() => undo.focus());
    fireEvent.keyDown(undo, { key: 'Enter' });
    expect(screen().getByRole('menu')).toBeDefined();

    const bold = menuItems(menu).find((item) => item.dataset.label === 'Bold')!;
    expect(bold.getAttribute('role')).toBe('menuitemcheckbox');
    expect(bold.getAttribute('aria-checked')).toBe('false');
    act(() => bold.focus());
    fireEvent.keyDown(bold, { key: 'Enter' });
    await act(async () => {});
    expect(screen().queryByRole('menu')).toBeNull();
    expect(document.activeElement).toBe(more());
    expect(harness.calls.map((call) => call.id)).toEqual(['bold']);

    const again = openWithKeyboard();
    const share = menuItems(again).find((item) => item.dataset.label === 'Share')!;
    fireEvent.click(share);
    expect(shared()).toBe(1);
  });

  test('opens and closes submenus from the keyboard', async () => {
    const { harness } = mount();
    resize(10);
    const menu = openWithKeyboard();
    const alignment = menuItems(menu).find((item) => item.dataset.label === 'Alignment')!;
    expect(alignment.getAttribute('aria-haspopup')).toBe('menu');
    act(() => alignment.focus());
    fireEvent.keyDown(alignment, { key: 'ArrowRight' });
    const submenu = screen().getByRole('menu', { name: 'Alignment' });
    const options = menuItems(submenu);
    expect(options.map((item) => item.getAttribute('role'))).toEqual([
      'menuitemradio',
      'menuitemradio',
      'menuitemradio',
      'menuitemradio',
    ]);
    expect(options[0].getAttribute('aria-checked')).toBe('true');
    expect(document.activeElement).toBe(options[0]);
    fireEvent.keyDown(options[0], { key: 'ArrowLeft' });
    expect(screen().queryByRole('menu', { name: 'Alignment' })).toBeNull();
    expect(document.activeElement).toBe(alignment);

    fireEvent.keyDown(alignment, { key: 'Enter' });
    const reopened = menuItems(screen().getByRole('menu', { name: 'Alignment' }));
    fireEvent.keyDown(document.activeElement!, { key: 'ArrowDown' });
    fireEvent.keyDown(document.activeElement!, { key: 'Enter' });
    await act(async () => {});
    expect(reopened.length).toBe(4);
    expect(harness.calls).toEqual([
      { id: 'alignment', args: { value: 'center' }, ordered: true },
    ]);
  });

  test('moves focus to More when a resize hides the focused control', () => {
    mount();
    const share = screen().getByRole('button', { name: 'Share' });
    act(() => share.focus());
    resize(120);
    expect(document.activeElement).toBe(more());
  });

  test('returns focus to More when a resize closes the focused menu', () => {
    mount();
    resize(10);
    const menu = openWithKeyboard();
    expect(menu.contains(document.activeElement)).toBe(true);
    resize(10);
    expect(screen().queryByRole('menu')).toBeNull();
    expect(document.activeElement).toBe(more());
  });

  test('host entries publish their changes to an open menu and run their latest action', () => {
    const selected: string[] = [];
    let update!: (next: { label: string; disabled: boolean }) => void;
    function Host() {
      const [state, setState] = useState({ label: 'Share', disabled: false });
      update = setState;
      return (
        <ToolbarOverflow
          label={state.label}
          disabled={state.disabled}
          description="Sharing is off"
          onSelect={() => selected.push(state.label)}
        >
          <span>{state.label}</span>
        </ToolbarOverflow>
      );
    }
    const harness = testBinding();
    const controller = createDocxCommandController();
    controller.attach(harness.binding);
    render(
      <DocxCommandProvider commands={controller.store}>
        <EditorToolbar>
          <EditorToolbar.Toolbar>
            <ToolbarCommandButton id="bold" />
            <Host />
          </EditorToolbar.Toolbar>
        </EditorToolbar>
      </DocxCommandProvider>
    );
    resize(10);
    const menu = openWithKeyboard();
    const entry = () => menuItems(menu).find((item) => item.dataset.label?.startsWith('Share'))!;
    expect(entry().dataset.label).toBe('Share');

    act(() => update({ label: 'Share link', disabled: true }));
    expect(entry().dataset.label).toBe('Share link');
    expect(entry().getAttribute('aria-disabled')).toBe('true');
    expect(document.getElementById(entry().getAttribute('aria-describedby')!)?.textContent).toBe(
      'Sharing is off'
    );
    act(() => entry().focus());
    fireEvent.keyDown(entry(), { key: 'Enter' });
    expect(selected).toEqual([]);

    act(() => update({ label: 'Share link', disabled: false }));
    expect(entry().hasAttribute('aria-disabled')).toBe(false);
    fireEvent.click(entry());
    expect(selected).toEqual(['Share link']);
  });

  test('bounds the menu to the viewport and wraps long labels', () => {
    const width = window.innerWidth;
    Object.defineProperty(window, 'innerWidth', { value: 240, configurable: true });
    try {
      mount('Share this document with everyone in the organisation and their guests');
      resize(10);
      const menu = openWithKeyboard();
      expect(parseFloat(menu.style.maxWidth)).toBeLessThanOrEqual(240 - 16);
      expect(parseFloat(menu.style.minWidth)).toBeLessThanOrEqual(240 - 16);
      const long = menuItems(menu).find((item) => item.dataset.label?.startsWith('Share'))!;
      expect(long.style.whiteSpace).not.toBe('nowrap');
    } finally {
      Object.defineProperty(window, 'innerWidth', { value: width, configurable: true });
    }
  });
});

interface MenuNode {
  label: string;
  item: HTMLElement;
  children?: MenuNode[];
}

function submenuOf(menu: HTMLElement, label: string): HTMLElement {
  const item = menuItems(menu).find((candidate) => candidate.dataset.label === label);
  if (!item) throw new Error(`No menu entry "${label}"`);
  act(() => item.focus());
  fireEvent.keyDown(item, { key: 'ArrowRight' });
  const submenu = item.parentElement?.querySelector<HTMLElement>(':scope > [role="menu"]');
  if (!submenu) throw new Error(`"${label}" opened no submenu`);
  return submenu;
}

/** Every entry of a menu, opening each submenu in turn. */
function menuTree(menu: HTMLElement): MenuNode[] {
  return menuItems(menu).map((item) => {
    const label = item.dataset.label!;
    if (item.getAttribute('aria-haspopup') !== 'menu') return { label, item };
    const submenu = submenuOf(menu, label);
    const children = menuTree(submenu);
    fireEvent.keyDown(menuItems(submenu)[0], { key: 'ArrowLeft' });
    return { label, item, children };
  });
}

function find(nodes: MenuNode[], path: string[]): MenuNode {
  const [head, ...rest] = path;
  const node = nodes.find((candidate) => candidate.label === head);
  if (!node) throw new Error(`No entry "${head}" among ${nodes.map((n) => n.label).join(', ')}`);
  return rest.length === 0 ? node : find(node.children ?? [], rest);
}

function labels(node: MenuNode): string[] {
  return (node.children ?? []).map((child) => child.label);
}

/** Opens More, walks `path` through the submenus and activates the last entry. */
function choose(path: string[]) {
  let menu = openWithKeyboard();
  for (const label of path.slice(0, -1)) menu = submenuOf(menu, label);
  const item = menuItems(menu).find((candidate) => candidate.dataset.label === path.at(-1));
  if (!item) throw new Error(`No entry "${path.at(-1)}"`);
  act(() => item.focus());
  fireEvent.keyDown(item, { key: 'Enter' });
}

describe('overflow coverage', () => {
  function mountDefault(children?: React.ReactNode, context?: Parameters<typeof testBinding>[0]) {
    const harness = testBinding(context);
    const controller = createDocxCommandController();
    controller.attach(harness.binding);
    render(
      <DocxCommandProvider commands={controller.store}>
        <EditorToolbar>
          <EditorToolbar.Toolbar>{children}</EditorToolbar.Toolbar>
        </EditorToolbar>
      </DocxCommandProvider>
    );
    resize(10);
    return harness;
  }

  test('superscript, subscript and clear formatting leave the default toolbar first, in host order', () => {
    const previousRect = HTMLElement.prototype.getBoundingClientRect;
    HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
      return this.querySelector(':scope > span > [data-testid="toolbar-more"]') ? rect(28) : previousRect.call(this);
    };
    try {
      mountDefault();
      yieldInOrder();
    } finally {
      HTMLElement.prototype.getBoundingClientRect = previousRect;
    }
  });

  function yieldInOrder() {
    const row = document.querySelector<HTMLElement>('[data-toolbar-items]')!;
    const units = Array.from(row.children) as HTMLElement[];
    const unit = (label: string) => units.find((item) => item.getAttribute('aria-label') === label || item.querySelector(`[aria-label="${label}"]`))!;
    const total = units.reduce((sum, item) => sum + item.getBoundingClientRect().width, 0);
    const hidden = () => units.flatMap((item, index) => item.hasAttribute('aria-hidden') ? [index] : []);
    const script = unit('Script');
    const clear = unit('Clear formatting');
    const room = (yielded: HTMLElement[]) => total + 28 - yielded.reduce((sum, item) => sum + item.getBoundingClientRect().width, 0);
    for (const [width, expected] of [
      [total, []], [total - 1, [script]], [room([script]), [script]], [room([script]) - 1, [script, clear]],
      [room([script, clear]), [script, clear]], [room([script, clear]) - 1, [script, clear, units.at(-1)!]],
    ] as const) {
      resize(width);
      expect(hidden()).toEqual(expected.map((item) => units.indexOf(item)));
    }
    const labels = menuItems(openWithKeyboard()).map((item) => item.dataset.label);
    expect(labels).toEqual(['Superscript', 'Subscript', 'Clear formatting', 'Editing mode']);
  }

  test('a control that still fits beside More keeps the focus when the first resize hides others', () => {
    const previousRect = HTMLElement.prototype.getBoundingClientRect;
    HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
      return this.querySelector(':scope > span > [data-testid="toolbar-more"]') ? rect(28) : previousRect.call(this);
    };
    try {
      const harness = testBinding();
      const controller = createDocxCommandController();
      controller.attach(harness.binding);
      railWidth = 10_000;
      render(<DocxCommandProvider commands={controller.store}><EditorToolbar><EditorToolbar.Toolbar /></EditorToolbar></DocxCommandProvider>);
      const units = Array.from(document.querySelector('[data-toolbar-items]')!.children) as HTMLElement[];
      const widths = units.map((item) => item.getBoundingClientRect().width);
      const script = units.findIndex((item) => item.getAttribute('aria-label') === 'Script');
      const clear = screen().getByRole('button', { name: 'Clear formatting' });
      act(() => clear.focus());
      resize(widths.reduce((sum, width) => sum + width, 0) - widths[script] + 28);
      expect(units[script].getAttribute('aria-hidden')).toBe('true');
      expect(document.activeElement).toBe(clear);
    } finally {
      HTMLElement.prototype.getBoundingClientRect = previousRect;
    }
  });

  test('every control of the default toolbar is reachable with all its choices', () => {
    mountDefault();
    const tree = menuTree(openWithKeyboard());
    fireEvent.keyDown(document.activeElement!, { key: 'Escape' });

    for (const label of [
      'Undo',
      'Redo',
      'Bold',
      'Italic',
      'Underline',
      'Strikethrough',
      'Insert link',
      'Superscript',
      'Subscript',
      'Bullet List',
      'Numbered List',
      'Decrease Indent',
      'Increase Indent',
      'Image properties',
      'Clear formatting',
      'Toggle comments sidebar',
    ]) {
      expect(find(tree, [label]).children).toBeUndefined();
    }
    expect(labels(find(tree, ['Paste']))).toEqual(['Paste', 'Paste text only']);
    expect(labels(find(tree, ['Paragraph style']))).toEqual(['Normal text', 'Heading 1']);
    expect(labels(find(tree, ['Font']))).toEqual(['Arial', 'Georgia']);
    expect(labels(find(tree, ['Font size'])).at(-1)).toBe('Custom size…');
    expect(labels(find(tree, ['Zoom level']))).toEqual(['50%', '75%', '90%', '100%', '125%', '150%', '200%']);
    expect(labels(find(tree, ['Alignment']))).toHaveLength(4);
    expect(labels(find(tree, ['Line spacing'])).filter(Boolean).slice(4)).toEqual([
      'Add Space Before Paragraph', 'Add Space After Paragraph', 'Line Spacing Options...']);
    expect(labels(find(tree, ['Line spacing'])).filter(Boolean)).toHaveLength(7);
    expect(labels(find(tree, ['Text wrapping']))).toHaveLength(6);
    expect(labels(find(tree, ['Transform']))).toHaveLength(4);
    expect(labels(find(tree, ['Editing mode']))).toHaveLength(3);

    const matrix = generateThemeTintShadeMatrix(null);
    for (const path of [['Font Color'], ['Text Highlight Color'], ['Table', 'Border Color'], ['Table', 'Cell Fill Color']]) {
      const colors = find(tree, path);
      const [clear, theme, ...rest] = labels(colors);
      expect(['Automatic', 'No Color']).toContain(clear);
      expect(theme).toBe('Theme Colors');
      expect(rest).toHaveLength(11);
      expect(rest.at(-1)).toBe('Custom color…');
      const columns = find(colors.children!, ['Theme Colors']).children!;
      expect(columns).toHaveLength(10);
      expect(columns.flatMap((column) => column.children!.map((cell) => cell.label))).toEqual(
        matrix[0].flatMap((_, column) => matrix.map((row) => row[column].label))
      );
    }

    expect(labels(find(tree, ['Table']))).toEqual([
      'Insert row above',
      'Insert row below',
      'Insert column left',
      'Insert column right',
      'Merge cells',
      'Split cell',
      'Select row',
      'Select column',
      'Select entire table',
      'Delete row',
      'Delete column',
      'Delete table',
      'Borders',
      'View gridlines',
      'Border Color',
      'Border width',
      'Cell Fill Color',
      'Vertical alignment',
      'Table alignment',
      'Sort ascending',
      'Sort descending',
      'Sort...',
      'Toggle header row',
      'Distribute rows evenly',
      'Distribute columns evenly',
      'Auto-fit to contents',
      'Toggle no-wrap',
      'Table properties...',
    ]);
    expect(labels(find(tree, ['Table', 'Borders']))).toEqual([
      'All borders',
      'Outside borders',
      'Inside borders',
      'Top border',
      'Bottom border',
      'Left border',
      'Right border',
      'No borders',
    ]);
    expect(labels(find(tree, ['Table', 'Border width']))).toEqual([
      '0.5 pt',
      '1 pt',
      '1.5 pt',
      '2 pt',
      '3 pt',
    ]);
    expect(labels(find(tree, ['Table', 'Vertical alignment']))).toEqual(['Top', 'Middle', 'Bottom']);
    expect(labels(find(tree, ['Table', 'Table alignment']))).toEqual([
      'Align table left',
      'Align table center',
      'Align table right',
    ]);
  }, 30_000);

  test('overflow choices run the same commands as the controls they replace', async () => {
    const harness = mountDefault();
    const matrix = generateThemeTintShadeMatrix(null);
    const accent = matrix[1][4];
    const runs: [string[], unknown][] = [
      [['Table', 'Select row'], 'selectRow'],
      [['Table', 'Select column'], 'selectColumn'],
      [['Table', 'Borders', 'Top border'], 'borderTop'],
      [['Table', 'Border width', '1.5 pt'], { type: 'borderWidth', size: 12 }],
      [['Table', 'Cell Fill Color', 'Red'], { type: 'cellFillColor', color: 'FF0000' }],
      [['Table', 'Border Color', 'Automatic'], { type: 'borderColor', color: '000000' }],
      [
        ['Table', 'Table alignment', 'Align table center'],
        { type: 'tableProperties', props: { justification: 'center' } },
      ],
      [
        ['Font Color', 'Theme Colors', matrix[0][4].label, accent.label],
        { color: { themeColor: accent.themeSlot, themeTint: accent.tint } },
      ],
      [['Text Highlight Color', 'Yellow'], { color: 'FFFF00' }],
      [['Font size', '14'], { points: 14 }],
    ];
    for (const [path, args] of runs) {
      choose(path);
      await act(async () => {});
      expect(harness.calls.at(-1)?.args).toEqual(args);
    }
  });

  test('the table menu selects the row, the column or the whole table', async () => {
    const harness = mountDefault();
    resize(10_000);
    for (const [name, action] of [['Select row', 'selectRow'], ['Select column', 'selectColumn'], ['Select entire table', 'selectTable']]) {
      fireEvent.click(screen().getByTestId('toolbar-table-more'));
      fireEvent.click(screen().getByRole('menuitem', { name }));
      await act(async () => {});
      expect(harness.calls.at(-1)?.args).toEqual(action);
    }
  });

  test('custom values are asked for in an accessible dialog', async () => {
    const harness = mountDefault();
    choose(['Font Color', 'Custom color…']);
    const dialog = screen().getByRole('dialog', { name: 'Font Color' });
    const input = within(dialog).getByLabelText('Hex color, such as FF0000') as HTMLInputElement;
    expect(document.activeElement).toBe(input);
    const apply = within(dialog).getByRole('button', { name: 'Apply' });
    fireEvent.change(input, { target: { value: 'zz' } });
    expect(apply.hasAttribute('disabled')).toBe(true);
    fireEvent.change(input, { target: { value: 'abcdef' } });
    fireEvent.submit(dialog);
    await act(async () => {});
    expect(harness.calls.at(-1)).toEqual({
      id: 'textColor',
      args: { color: { rgb: 'ABCDEF' } },
      ordered: true,
    });
    expect(screen().queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(more());

    choose(['Font size', 'Custom size…']);
    const size = screen().getByRole('dialog', { name: 'Font size' });
    fireEvent.change(within(size).getByLabelText('Size in points'), { target: { value: '13.5' } });
    fireEvent.submit(size);
    await act(async () => {});
    expect(harness.calls.at(-1)?.args).toEqual({ points: 13.5 });

    choose(['Font size', 'Custom size…']);
    const cancelled = screen().getByRole('dialog', { name: 'Font size' });
    fireEvent.keyDown(within(cancelled).getByLabelText('Size in points'), { key: 'Escape' });
    expect(screen().queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(more());
  });

  test('custom values apply only to the document and selection the prompt opened for', async () => {
    const harness = mountDefault();
    const submit = async (title: string, label: string, value: string) => {
      const dialog = screen().getByRole('dialog', { name: title });
      fireEvent.change(within(dialog).getByLabelText(label), { target: { value } });
      fireEvent.submit(dialog);
      await act(async () => {});
    };
    const ids = () => harness.calls.map((call) => call.id);

    choose(['Font Color', 'Custom color…']);
    harness.state.document = {};
    await submit('Font Color', 'Hex color, such as FF0000', '00FF00');
    choose(['Table', 'Cell Fill Color', 'Custom color…']);
    harness.state.document = {};
    await submit('Cell Fill Color', 'Hex color, such as FF0000', '00FF00');
    expect(ids()).toEqual([]);

    choose(['Font size', 'Custom size…']);
    harness.state.targetChanged = true;
    await submit('Font size', 'Size in points', '13');
    expect(ids()).toEqual([]);

    harness.state.targetChanged = false;
    choose(['Font size', 'Custom size…']);
    await submit('Font size', 'Size in points', '13');
    expect(harness.calls).toEqual([{ id: 'fontSize', args: { points: 13 }, ordered: true }]);
  });

  test('host-composed table insertion offers every size of the grid', async () => {
    const harness = mountDefault(<ToolbarCommand id="insertTable" />);
    const tree = menuTree(openWithKeyboard());
    fireEvent.keyDown(document.activeElement!, { key: 'Escape' });
    const rows = find(tree, ['Table']).children!;
    expect(rows.map((row) => row.label)).toEqual([1, 2, 3, 4, 5, 6].map((n) => `Rows: ${n}`));
    expect(rows.flatMap((row) => row.children!.map((cell) => cell.label))).toHaveLength(36);
    choose(['Table', 'Rows: 3', '4 x 3 Table']);
    await act(async () => {});
    expect(harness.calls.at(-1)).toEqual({
      id: 'insertTable',
      args: { rows: 3, columns: 4 },
      ordered: true,
    });
  });

  test('table styles move into More with their previews and options', async () => {
    const style = (styleId: string, name: string) => ({ styleId, name, builtin: false, regions: { firstRow: { fill: '4472C4' } } });
    const harness = mountDefault(<ToolbarCommand id="tableAction" />, {
      tableActions: new Set(['applyTableStyle', 'tableProperties']),
      table: { isInTable: true, tableStyleId: 'Order', tableStyles: [style('Order', 'Order table'), style('TableGrid', 'Table Grid')],
        tableLook: { firstRow: true, lastRow: false, firstColumn: false, lastColumn: false, noHBand: false, noVBand: true } },
    });
    const tree = menuTree(openWithKeyboard());
    fireEvent.keyDown(document.activeElement!, { key: 'Escape' });
    const shown = (path: string[]) => find(tree, path).children!.filter((node) => node.label)
      .map((node) => [node.label, node.item.getAttribute('aria-checked'), node.item.querySelector('rect[fill="#4472C4"]') !== null]);
    expect(shown(['Table', 'Table Styles'])).toEqual([['Order table', 'true', true], ['Table Grid', 'false', true], ['Clear style', null, false]]);
    expect(shown(['Table', 'Table style options']).map(([label, on]) => [label, on])).toEqual([['Header row', 'true'], ['Total row', 'false'],
      ['Banded rows', 'true'], ['First column', 'false'], ['Last column', 'false'], ['Banded columns', 'false']]);
    choose(['Table', 'Table style options', 'Total row']);
    await act(async () => {});
    expect(harness.calls.at(-1)?.args).toEqual({ type: 'tableProperties', props: { look: { lastRow: true } } });
  });

  test('the Insert menu moves into More with its submenus', async () => {
    const harness = mountDefault(<EditorToolbar.InsertMenu />);
    const tree = menuTree(openWithKeyboard());
    fireEvent.keyDown(document.activeElement!, { key: 'Escape' });
    expect(labels(find(tree, ['Insert']))).toEqual(['Image', 'Table', 'Break', 'Watermark']);
    expect(labels(find(tree, ['Insert', 'Break']))).toEqual([
      'Page break',
      'Section break (next page)',
      'Section break (continuous)',
    ]);
    choose(['Insert', 'Table', 'Rows: 2', '3 x 2 Table']);
    await act(async () => {});
    expect(harness.calls.at(-1)).toEqual({
      id: 'insertTable',
      args: { rows: 2, columns: 3 },
      ordered: true,
    });
  });
});
