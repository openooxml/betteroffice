import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, spyOn, test } from 'bun:test';
import type { ReactNode } from 'react';
import type { DocxCommandId } from '../commands/types';
import type { DocxCommandEnvironment } from '../commands/evaluate';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import { createDocxCommandController } from '../commands/createDocxCommandStore';
import { testBinding } from '../commands/testing';

const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
const { DocxCommandProvider, EditorToolbar, ToolbarGroup } = await import('../index');

let restoreMenuGeometry: (() => void) | undefined;

afterEach(() => {
  cleanup();
  restoreMenuGeometry?.();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const ALL_SUPPORTED = new Set<DocxCommandId>([
  'insertImage',
  'insertTable',
  'insertPageBreak',
  'insertSectionBreakNextPage',
  'insertSectionBreakContinuous',
  'insertTOC',
  'watermark',
]);

function mount(
  placement: 'menubar' | 'rail',
  environment: Partial<DocxCommandEnvironment> = {},
  railChildren: ReactNode = <EditorToolbar.InsertMenu />
) {
  const harness = testBinding(environment);
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  const view = render(
    <DocxCommandProvider commands={controller.store}>
      <EditorToolbar>
        {placement === 'menubar' ? (
          <EditorToolbar.TitleBar>
            <EditorToolbar.MenuBar />
          </EditorToolbar.TitleBar>
        ) : (
          <EditorToolbar.Toolbar>{railChildren}</EditorToolbar.Toolbar>
        )}
      </EditorToolbar>
    </DocxCommandProvider>
  );
  const trigger =
    placement === 'menubar'
      ? view.getByRole('menuitem', { name: 'Insert' })
      : within(view.getByRole('toolbar')).getByRole('button', {
          name: 'Insert',
        });
  mockMenuGeometry(trigger, new DOMRect(80, 20, 60, 28));
  return { controller, harness, view, trigger };
}

function open(trigger: HTMLElement): HTMLElement {
  act(() => trigger.focus());
  fireEvent.keyDown(trigger, { key: 'Enter' });
  return document.getElementById(trigger.getAttribute('aria-controls')!)!;
}

function items(menu: HTMLElement) {
  return Array.from(menu.querySelectorAll<HTMLElement>('[role="menuitem"]'))
    .filter((item) => item.closest('[role="menu"]') === menu)
    .map((item) => ({
      label: Array.from(
        item.querySelectorAll('span:not([hidden])'),
        (span) => span.textContent
      ).join(''),
      disabled: item.getAttribute('aria-disabled') === 'true',
      reason: item.getAttribute('title'),
    }));
}

function submenuTrigger(menu: HTMLElement, label: string): HTMLElement {
  return within(menu).getByRole('menuitem', {
    name: new RegExp(`^${label}`),
  });
}

function openSubmenu(menu: HTMLElement, label: string): HTMLElement {
  const item = submenuTrigger(menu, label);
  act(() => item.focus());
  fireEvent.keyDown(item, { key: 'ArrowRight' });
  return document.getElementById(item.getAttribute('aria-controls')!)!;
}

function moveMouse(from: HTMLElement, to: HTMLElement, clientX = 0) {
  fireEvent.mouseOut(from, { relatedTarget: to, clientX });
  fireEvent.mouseOver(to, { relatedTarget: from, clientX });
}

function mockMenuGeometry(
  trigger: HTMLElement,
  triggerBounds: DOMRect,
  width = 800,
  height = 400,
  scrollbarWidth = 0
) {
  restoreMenuGeometry?.();
  const { innerWidth, innerHeight } = window;
  Object.defineProperty(window, 'innerWidth', { value: width, configurable: true });
  Object.defineProperty(window, 'innerHeight', { value: height, configurable: true });
  trigger.getBoundingClientRect = () => triggerBounds;
  const originalRect = HTMLElement.prototype.getBoundingClientRect;
  const bounds = spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(
    function (this: HTMLElement) {
      const { style } = this;
      const left = parseFloat(style.left) || 0;
      const top = parseFloat(style.top) || 0;
      const maxHeight = style.maxHeight.endsWith('px') ? parseFloat(style.maxHeight) : Infinity;
      if (this.matches('[role="menu"][aria-label="Insert"]')) {
        const inlineSubmenu = this.querySelector<HTMLElement>('[aria-label="Break"]');
        const expanded = inlineSubmenu?.style.position === 'static';
        const contentHeight = expanded ? 272 : 140;
        const scrollbar = maxHeight < contentHeight ? scrollbarWidth : 0;
        const menuWidth = parseFloat(style.width) || (expanded ? 238 : 200) + scrollbar;
        const menuHeight = Math.min(parseFloat(style.height) || contentHeight, maxHeight);
        Object.defineProperties(this, {
          clientLeft: { configurable: true, value: 1 },
          clientTop: { configurable: true, value: 1 },
          clientWidth: { configurable: true, value: menuWidth - scrollbar - 2 },
          clientHeight: { configurable: true, value: Math.max(0, menuHeight - 2) },
        });
        return new DOMRect(left, top, menuWidth, menuHeight);
      }
      const popup = this.firstElementChild?.getAttribute('aria-haspopup');
      if (popup === 'dialog' || popup === 'menu') {
        const menu = this.parentElement!;
        const rect = menu.getBoundingClientRect();
        const rowTop = rect.top + (popup === 'dialog' ? 32 : 66) - menu.scrollTop;
        return new DOMRect(rect.left + menu.clientLeft, rowTop, menu.clientWidth, 28);
      }
      const isTable = this.matches('[role="dialog"][aria-label="Table"]');
      if (isTable || this.matches('[role="menu"][aria-label="Break"]')) {
        const panelWidth = isTable ? 140 : 238;
        const panelHeight = Math.min(isTable ? 160 : 132, maxHeight);
        if (style.position === 'fixed') return new DOMRect(left, top, panelWidth, panelHeight);
        const anchor = this.parentElement!.getBoundingClientRect();
        if (style.position === 'static') {
          return new DOMRect(anchor.left, anchor.bottom, anchor.width, panelHeight);
        }
        const opensLeft = style.right === '100%' && style.left === 'auto';
        const x = opensLeft
          ? anchor.left - panelWidth - parseFloat(style.marginRight)
          : anchor.right + parseFloat(style.marginLeft);
        return new DOMRect(x, anchor.top + top, panelWidth, panelHeight);
      }
      return originalRect.call(this);
    }
  );
  restoreMenuGeometry = () => {
    bounds.mockRestore();
    Object.defineProperty(window, 'innerWidth', { value: innerWidth, configurable: true });
    Object.defineProperty(window, 'innerHeight', { value: innerHeight, configurable: true });
    restoreMenuGeometry = undefined;
  };
  return restoreMenuGeometry;
}

describe('InsertMenu', () => {
  test('renders the same entries in a custom rail as in the menu bar', () => {
    const menubar = mount('menubar', { supportedCommands: ALL_SUPPORTED });
    const expected = items(open(menubar.trigger));
    const breaks = items(openSubmenu(open(menubar.trigger), 'Break'));
    cleanup();

    const rail = mount('rail', { supportedCommands: ALL_SUPPORTED });
    expect(rail.trigger.getAttribute('role')).toBeNull();
    expect(items(open(rail.trigger))).toEqual(expected);
    expect(items(openSubmenu(open(rail.trigger), 'Break'))).toEqual(breaks);
    expect(expected.map((item) => item.label)).toEqual(['Image', 'Table', 'Break', 'Watermark']);
    expect(breaks.map((item) => item.label)).toEqual([
      'Page break',
      'Section break (next page)',
      'Section break (continuous)',
    ]);
  });

  test('offers to turn selected text into a table where the editor can', async () => {
    const { harness, trigger } = mount('menubar', { tableActions: new Set(['convertToText']) });
    const menu = open(trigger);
    expect(items(menu).map((item) => item.label).slice(0, 3)).toEqual(['Image', 'Table', 'Convert text to table...']);
    fireEvent.click(within(menu).getByRole('menuitem', { name: 'Convert text to table...' }));
    await act(async () => {});
    expect(harness.calls.map(({ id, args }) => [id, args])).toEqual([['convertTextToTable', null]]);
  });

  test('inserts a table from the grid in a custom rail', async () => {
    const { harness, trigger } = mount('rail');
    const grid = openSubmenu(open(trigger), 'Table');
    fireEvent.click(grid.querySelector('[data-row="2"][data-column="3"]')!);
    await act(async () => {});
    expect(harness.calls.at(-1)).toEqual({
      id: 'insertTable',
      args: { rows: 2, columns: 3 },
      ordered: true,
    });
    expect(document.getElementById(trigger.getAttribute('aria-controls')!)).toBeNull();
  });

  test.each([
    ['hovers into Table on the left at the viewport edge', 'rail', 740, 220, 400, 0],
    ['hovers into Table on the right across the scrollbar gutter', 'menubar', 80, 20, 190, 15],
  ] as const)('%s', (_name, placement, left, top, height, scrollbarWidth) => {
    const { trigger, view } = mount(placement);
    const restore = mockMenuGeometry(
      trigger, new DOMRect(left, top, 60, 28), 800, height, scrollbarWidth
    );
    try {
      fireEvent.click(trigger);
      const menu = view.getByRole('menu', { name: 'Insert' });
      const table = submenuTrigger(menu, 'Table');
      moveMouse(document.body, table);
      const submenu = within(menu).getByRole('dialog', { name: 'Table' });
      const row = table.parentElement!.getBoundingClientRect();
      const submenuRect = submenu.getBoundingClientRect();
      const menuRect = menu.getBoundingClientRect();
      const crossingY = row.top + row.height / 2;
      expect(submenuRect.top).toBeLessThanOrEqual(crossingY);
      expect(submenuRect.bottom).toBeGreaterThan(crossingY);
      if (scrollbarWidth) {
        expect(submenuRect.left).toBe(menuRect.right);
        expect(menuRect.right - row.right).toBe(scrollbarWidth + 1);
        moveMouse(table, menu, menuRect.right - scrollbarWidth / 2);
        expect(table.getAttribute('aria-expanded')).toBe('true');
        moveMouse(menu, submenu);
      } else {
        expect(submenuRect.right).toBe(row.left);
        moveMouse(table, submenu);
      }
      expect(table.getAttribute('aria-expanded')).toBe('true');
      const cell = within(submenu).getAllByRole('gridcell')[0];
      moveMouse(submenu, cell);
      expect(cell.getAttribute('aria-selected')).toBe('true');
      expect(submenu.style.right).toBe('');
      expect(menuRect.right).toBeLessThanOrEqual(window.innerWidth);
      expect(submenuRect.left).toBeGreaterThanOrEqual(0);
      expect(submenuRect.right).toBeLessThanOrEqual(window.innerWidth);
      expect(submenuRect.top).toBeGreaterThanOrEqual(0);
      expect(submenuRect.bottom).toBeLessThanOrEqual(window.innerHeight);
    } finally {
      restore();
    }
  });

  test.each([
    ['below', 20],
    ['above', 182],
  ] as const)('keeps Break inline when the Insert menu opens %s its trigger', async (side, top) => {
    const { harness, trigger, view } = mount('rail');
    const triggerBounds = new DOMRect(150, top, 60, 28);
    const restore = mockMenuGeometry(trigger, triggerBounds, 360, 230);
    try {
      const menu = open(trigger);
      const menuBounds = menu.getBoundingClientRect();
      const item = submenuTrigger(menu, 'Break');
      moveMouse(document.body, item);
      const submenu = within(menu).getByRole('menu', { name: 'Break' });
      const row = item.parentElement!.getBoundingClientRect();
      const rect = submenu.getBoundingClientRect();
      const { left, right, top: menuTop, bottom } = menu.getBoundingClientRect();
      expect([left, right, menuTop, bottom]).toEqual([
        menuBounds.left, menuBounds.right, menuBounds.top, menuBounds.bottom,
      ]);
      expect(rect.top).toBe(row.bottom);
      expect(rect.left).toBe(row.left);
      expect(rect.right).toBe(row.right);
      if (side === 'below') expect(menuBounds.top).toBeGreaterThan(triggerBounds.bottom);
      else expect(menuBounds.bottom).toBeLessThan(triggerBounds.top);
      fireEvent.click(item);
      await act(async () => {});
      expect(harness.calls).toEqual([]);

      moveMouse(item, menu);
      expect(item.getAttribute('aria-expanded')).toBe('true');
      menu.scrollTop = 110;
      fireEvent.scroll(menu);
      expect(item.getAttribute('aria-expanded')).toBe('true');
      const continuous = within(submenu).getByRole('menuitem', { name: 'Section break (continuous)' });
      moveMouse(menu, continuous);
      fireEvent.click(continuous);
      await act(async () => {});
      expect(harness.calls.map(({ id }) => id)).toEqual(['insertSectionBreakContinuous']);
      expect(view.queryByRole('menu', { name: 'Insert' })).toBeNull();
    } finally {
      restore();
    }
  });

  test('keeps the Insert menu inside the right margin when a scrollbar widens it', () => {
    const { trigger } = mount('rail');
    const restore = mockMenuGeometry(trigger, new DOMRect(740, 118, 60, 28), 800, 240, 15);
    try {
      const rect = open(trigger).getBoundingClientRect();
      expect(rect.width).toBe(215);
      expect(rect.right).toBe(792);
    } finally {
      restore();
    }
  });

  test('returns focus to Insert when an items update clips the Break opener', () => {
    const { controller, harness, trigger } = mount('rail');
    const restore = mockMenuGeometry(trigger, new DOMRect(80, 20, 60, 28));
    try {
      const menu = open(trigger);
      const submenu = openSubmenu(menu, 'Break');
      expect(submenu.contains(document.activeElement)).toBe(true);
      menu.scrollTop = 110;
      act(() => {
        harness.update({ mode: 'suggesting' });
        controller.refresh();
      });
      expect(submenu.isConnected).toBe(false);
      expect(document.activeElement).toBe(trigger);
    } finally {
      restore();
    }
  });

  test('flips and bounds the Insert menu above a bottom toolbar', () => {
    const { trigger } = mount('rail');
    const restore = mockMenuGeometry(trigger, new DOMRect(80, 118, 60, 28), 800, 240);
    try {
      const menu = open(trigger);
      const rect = menu.getBoundingClientRect();
      expect(rect.top).toBe(8);
      expect(rect.bottom).toBe(116);
      expect(menu.style.overflow).toBe('auto');
      const submenu = openSubmenu(menu, 'Break');
      const submenuTop = submenu.getBoundingClientRect().top;
      menu.scrollTop = 24;
      fireEvent.scroll(menu);
      expect(menu.isConnected).toBe(true);
      expect(submenu.isConnected).toBe(true);
      expect(submenu.getBoundingClientRect().top).toBe(submenuTop - 24);
    } finally {
      restore();
    }
  });

  test('dismisses open Insert menus on viewport resize', () => {
    const { trigger, view } = mount('menubar');
    openSubmenu(open(trigger), 'Table');
    fireEvent.resize(window);
    expect(view.queryByRole('menu', { name: 'Insert' })).toBeNull();
    expect(view.queryByRole('dialog', { name: 'Table' })).toBeNull();
    expect(document.activeElement).toBe(trigger);
  });

  test('keeps Insert open during keyboard navigation in a scrolling rail', () => {
    const { trigger, view } = mount(
      'rail',
      { supportedCommands: ALL_SUPPORTED },
      <ToolbarGroup label="Actions">
        <EditorToolbar.InsertMenu />
        <button type="button">Share</button>
      </ToolbarGroup>
    );
    const toolbar = view.getByRole('toolbar');
    const row = toolbar.querySelector<HTMLElement>('[data-toolbar-items]')!;
    toolbar.getBoundingClientRect = row.getBoundingClientRect = () => new DOMRect(0, 0, 120, 28);
    view.getByRole('group', { name: 'Actions' }).getBoundingClientRect = () =>
      new DOMRect(0, 0, 200, 28);
    mockMenuGeometry(trigger, new DOMRect(20, 20, 60, 28));
    fireEvent.resize(window);
    expect(row.style.overflowX).toBe('auto');

    const menu = open(trigger);
    const image = submenuTrigger(menu, 'Image');
    const table = submenuTrigger(menu, 'Table');
    table.getBoundingClientRect = () => new DOMRect(20, 80, 200, 28);
    expect(document.activeElement).toBe(image);
    expect(row.scrollLeft).toBe(0);
    fireEvent.keyDown(image, { key: 'ArrowDown' });
    if (row.scrollLeft !== 0) fireEvent.scroll(row);
    expect(menu.isConnected).toBe(true);
    expect(document.activeElement).toBe(table);
    expect(row.scrollLeft).toBe(0);
  });

  test('dismisses pointer-open Insert when a container resize moves it into More', () => {
    let notifyResize!: () => void;
    const originalResizeObserver = globalThis.ResizeObserver;
    globalThis.ResizeObserver = class {
      constructor(callback: ResizeObserverCallback) {
        notifyResize = () => callback([], this);
      }
      observe() {}
      unobserve() {}
      disconnect() {}
    };
    try {
      const { trigger, view } = mount('rail');
      const toolbar = view.getByRole('toolbar');
      const unit = toolbar.querySelector<HTMLElement>('[data-toolbar-items] > *')!;
      let width = 400;
      toolbar.getBoundingClientRect = () => new DOMRect(0, 0, width, 28);
      unit.getBoundingClientRect = () => new DOMRect(0, 0, 80, 28);

      fireEvent.click(trigger);
      expect(trigger.getAttribute('aria-expanded')).toBe('true');
      width = 40;
      act(notifyResize);
      expect(unit.getAttribute('aria-hidden')).toBe('true');
      expect(view.queryByRole('button', { name: 'More actions' })).not.toBeNull();
      width = 400;
      act(notifyResize);
      expect(unit.getAttribute('aria-hidden')).toBeNull();
      expect(view.queryByRole('menu', { name: 'Insert' })).toBeNull();
      expect(trigger.getAttribute('aria-expanded')).toBe('false');
    } finally {
      globalThis.ResizeObserver = originalResizeObserver;
    }
  });

  test('keeps Table closed after disabling and re-enabling its command', () => {
    const { controller, harness, trigger, view } = mount('rail');
    const menu = open(trigger);
    openSubmenu(menu, 'Table');
    act(() => {
      harness.update({ mode: 'suggesting' });
      controller.refresh();
    });
    expect(view.queryByRole('dialog', { name: 'Table' })).toBeNull();
    act(() => {
      harness.update({ mode: 'editing' });
      controller.refresh();
    });
    expect(submenuTrigger(menu, 'Table').getAttribute('aria-expanded')).toBe('false');
    expect(view.queryByRole('dialog', { name: 'Table' })).toBeNull();
    expect(openSubmenu(menu, 'Table').isConnected).toBe(true);
  });

  test('keeps Insert open while scrolling its submenu', () => {
    const { trigger } = mount('rail');
    const menu = open(trigger);
    const submenu = openSubmenu(menu, 'Break');
    fireEvent.scroll(submenu);
    expect(menu.isConnected).toBe(true);
    expect(submenu.isConnected).toBe(true);
    fireEvent.scroll(window);
    expect(menu.isConnected).toBe(false);
  });

  test.each(['menubar', 'rail'] as const)(
    'hides commands the host leaves out and explains a disabled table in the %s',
    (placement) => {
      const supported = new Set(ALL_SUPPORTED);
      supported.delete('insertImage');
      supported.delete('watermark');
      const { trigger } = mount(placement, {
        supportedCommands: supported,
        mode: 'suggesting',
      });
      const entries = items(open(trigger));
      expect(entries.map((item) => item.label)).toEqual(['Table', 'Break']);
      expect(entries[0].disabled).toBe(true);
      expect(entries[0].reason).toBe('commands.reasons.suggestingUnsupported');
    }
  );
});
