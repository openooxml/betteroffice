import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, describe, expect, spyOn, test } from 'bun:test';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

import {
  EditorToolbar,
  PptxCommandProvider,
  Toolbar,
  ToolbarButton,
  ToolbarCommand,
  ToolbarCommandButton,
  ToolbarDropdown,
  ToolbarGroup,
  ToolbarMenuItem,
  ToolbarOverflow,
  type PptxCommandId,
} from '../../index';
import { createPptxCommandController } from '../../commands/createPptxCommandStore';
import { testBinding } from '../../commands/testing';
import { LocaleProvider } from '../../i18n';
import { HiddenToolbarCommandsContext, useHiddenToolbarCommands } from '../EditorToolbarContext';
import { loadMenuList } from '../../../../../shared/react-toolbar/menuListLoader';

await loadMenuList();

const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');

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

beforeAll(() => {
  HTMLElement.prototype.getBoundingClientRect = function (this: HTMLElement) {
    if (this.getAttribute('role') === 'toolbar') return rect(railWidth);
    if (this.parentElement?.hasAttribute('data-toolbar-items')) {
      return rect(Math.max(24, this.querySelectorAll('button, input, select').length * 30));
    }
    if (this.querySelector(':scope > span > [data-testid="pptx-toolbar-more"]')) return rect(28);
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

async function settle() {
  await act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 0));
  });
}

function mount(overrides: Parameters<typeof testBinding>[0] = {}) {
  railWidth = 1000;
  const harness = testBinding(overrides);
  const controller = createPptxCommandController();
  controller.attach(harness.binding);
  let shared = 0;
  let widget = 0;
  render(
    <PptxCommandProvider commands={controller.store}>
      <EditorToolbar mode="commands">
        <EditorToolbar.Toolbar>
          <ToolbarGroup label="Text">
            <ToolbarCommandButton id="bold" />
            <ToolbarCommandButton id="italic" />
          </ToolbarGroup>
          <ToolbarGroup label="History">
            <ToolbarCommandButton id="undo" />
            <ToolbarCommandButton id="redo" />
          </ToolbarGroup>
          <ToolbarGroup label="Paragraph">
            <ToolbarCommand id="alignment" />
          </ToolbarGroup>
          <ToolbarGroup label="Size">
            <ToolbarCommand id="fontSize" />
          </ToolbarGroup>
          <ToolbarCommand id="zOrder" />
          <ToolbarButton title="Share" onClick={() => (shared += 1)}>
            Share
          </ToolbarButton>
          <ToolbarOverflow label="Custom widget" onSelect={() => (widget += 1)}>
            <span>Custom</span>
          </ToolbarOverflow>
          <ToolbarDropdown title="Host menu" trigger="Menu">
            {(close) => (
              <ToolbarMenuItem label="Host item" onClick={() => (shared += 10)} close={close} />
            )}
          </ToolbarDropdown>
          <span data-testid="unrepresented">Plain</span>
        </EditorToolbar.Toolbar>
      </EditorToolbar>
    </PptxCommandProvider>
  );
  return { harness, shared: () => shared, widget: () => widget };
}

function DefaultToolbar({ controller, hiddenToolbarCommands }: {
  controller: ReturnType<typeof createPptxCommandController>;
  hiddenToolbarCommands?: readonly PptxCommandId[];
}) {
  const hidden = useHiddenToolbarCommands(hiddenToolbarCommands);
  return (
    <PptxCommandProvider commands={controller.store}>
      <HiddenToolbarCommandsContext.Provider value={hidden}>
        <EditorToolbar mode="commands" />
      </HiddenToolbarCommandsContext.Provider>
    </PptxCommandProvider>
  );
}

function more(): HTMLElement {
  return screen().getByTestId('pptx-toolbar-more');
}

function openMenu(key = 'ArrowDown'): HTMLElement {
  const trigger = more();
  act(() => trigger.focus());
  fireEvent.keyDown(trigger, { key });
  return screen().getByRole('menu', { name: 'More' });
}

function items(menu: HTMLElement): HTMLElement[] {
  return Array.from(
    menu.querySelectorAll<HTMLElement>(
      '[role="menuitem"], [role="menuitemcheckbox"], [role="menuitemradio"]'
    )
  ).filter((item) => item.closest('[role="menu"]') === menu);
}

function key(target: Element, value: string) {
  fireEvent.keyDown(target, { key: value });
}

describe('PPTX toolbar overflow', () => {
  test('keeps every control in the row while it fits', () => {
    mount();
    expect(screen().queryByTestId('pptx-toolbar-more')).toBeNull();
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
          '[data-testid="pptx-toolbar-more"]'
        )?.parentElement?.parentElement;
        const moreWidth =
          trigger && trigger.style.position !== 'absolute'
            ? trigger.getBoundingClientRect().width +
              (parseFloat(getComputedStyle(trigger).marginLeft) || 0)
            : 0;
        return rect(railWidth - moreWidth);
      }
      if (this.parentElement?.hasAttribute('data-toolbar-items')) {
        if (rowDependent) return rect(this.parentElement.getBoundingClientRect().width * 0.6);
        return rect(this.style.position === 'absolute' ? 20 : 100);
      }
      if (this.querySelector(':scope > span > [data-testid="pptx-toolbar-more"]')) return rect(28);
      return previousRect.call(this);
    };
    try {
      const controller = createPptxCommandController();
      controller.attach(testBinding().binding);
      const tree = (
        <PptxCommandProvider commands={controller.store}>
          <EditorToolbar mode="commands">
            <EditorToolbar.Toolbar style={{ padding: 0 }}>
              <ToolbarGroup label="A">
                <ToolbarCommandButton id="bold" />
              </ToolbarGroup>
              <ToolbarGroup label="B">
                <ToolbarCommandButton id="italic" />
              </ToolbarGroup>
            </EditorToolbar.Toolbar>
          </EditorToolbar>
        </PptxCommandProvider>
      );
      expect(() => render(tree)).not.toThrow();
      const groups = document.querySelectorAll('[data-toolbar-items] > [role="group"]');
      const expectedHidden = [rowDependent ? null : 'true', 'true'];
      expect(Array.from(groups, (group) => group.getAttribute('aria-hidden'))).toEqual(expectedHidden);
      const trigger = screen().getByRole('button', { name: 'More' });
      expect(trigger).toBe(more());
      expect(trigger.parentElement?.parentElement?.style.position).toBe('');
      expect(() => resize(100)).not.toThrow();
      expect(Array.from(groups, (group) => group.getAttribute('aria-hidden'))).toEqual(expectedHidden);
      expect(screen().getByRole('button', { name: 'More' })).toBe(trigger);
      expect(trigger.parentElement?.parentElement?.style.position).toBe('');
      expect(items(openMenu()).map((item) => item.dataset.label)).toEqual(
        rowDependent ? ['Italic'] : ['Bold', 'Italic']
      );
    } finally {
      cleanup();
      HTMLElement.prototype.getBoundingClientRect = previousRect;
    }
  });

  test('preserves scrolling on an unchanged measurement with focus outside the row', () => {
    railWidth = 10;
    const controller = createPptxCommandController();
    controller.attach(testBinding().binding);
    const tree = () => (
      <>
        <button type="button">Outside</button>
        <PptxCommandProvider commands={controller.store}>
          <EditorToolbar mode="commands">
            <EditorToolbar.Toolbar style={{ padding: 0 }}>
              <span data-testid="unrepresented" style={{ flexShrink: 0 }}>
                Plain
              </span>
              <ToolbarGroup label="Formatting">
                <ToolbarCommandButton id="bold" />
              </ToolbarGroup>
            </EditorToolbar.Toolbar>
          </EditorToolbar>
        </PptxCommandProvider>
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
    expect(row.scrollWidth - row.clientWidth).toBe(32);
    row.scrollLeft = 32;
    expect(row.scrollLeft).toBe(32);
    view.rerender(tree());
    expect(more()).toBe(trigger);
    expect(row.scrollLeft).toBe(32);
  });

  test('moves trailing units into an accessible More menu, in host order', () => {
    mount();
    resize(200);
    expect(screen().getByTestId('pptx-bold').closest('[aria-hidden="true"]')).toBeNull();
    expect(screen().getByTestId('pptx-align-left').closest('[aria-hidden="true"]')).not.toBeNull();
    expect(screen().getByTestId('unrepresented').closest('[aria-hidden="true"]')).toBeNull();
    const row = screen().getByRole('toolbar').querySelector<HTMLElement>('[data-toolbar-items]')!;
    expect(row.style.overflowX).not.toBe('auto');
    const menu = openMenu();
    expect(items(menu).map((item) => item.dataset.label)).toEqual([
      'Alignment',
      'Font size',
      'Arrange',
      'Share',
      'Custom widget',
      'Host menu',
    ]);
    expect(document.activeElement).toBe(items(menu)[0]);
    expect(menu.querySelector('[role="group"]')?.getAttribute('aria-labelledby')).toBeTruthy();
  });

  test('keeps a group with a control that has no menu entry reachable in the row', () => {
    const shared: string[] = [];
    railWidth = 1000;
    const controller = createPptxCommandController();
    controller.attach(testBinding().binding);
    render(
      <PptxCommandProvider commands={controller.store}>
        <EditorToolbar mode="commands">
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
      </PptxCommandProvider>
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
    expect(items(openMenu()).map((item) => item.dataset.label)).toEqual(['Undo', 'Redo']);
    resize(1000);
    expect(row.style.overflowX).not.toBe('auto');
  });

  test('navigates with arrows, Home, End and typeahead; Enter runs and returns focus', async () => {
    const { shared } = mount();
    resize(200);
    const menu = openMenu();
    key(document.activeElement!, 'End');
    expect((document.activeElement as HTMLElement).dataset.label).toBe('Host menu');
    key(document.activeElement!, 'Home');
    expect((document.activeElement as HTMLElement).dataset.label).toBe('Alignment');
    key(document.activeElement!, 'ArrowDown');
    expect((document.activeElement as HTMLElement).dataset.label).toBe('Font size');
    key(document.activeElement!, 's');
    expect((document.activeElement as HTMLElement).dataset.label).toBe('Share');
    key(document.activeElement!, 'Enter');
    expect(screen().queryByRole('menu', { name: 'More' })).toBeNull();
    expect(document.activeElement).toBe(more());
    expect(shared()).toBe(1);
    expect(menu.isConnected).toBe(false);
  });

  test('presents selectors as radio submenus bound to the commands', async () => {
    const { harness } = mount();
    resize(200);
    openMenu();
    key(document.activeElement!, 'ArrowRight');
    const submenu = screen().getByRole('menu', { name: 'Alignment' });
    const radios = items(submenu);
    expect(
      radios.map((item) => [
        item.getAttribute('role'),
        item.dataset.label,
        item.getAttribute('aria-checked'),
      ])
    ).toEqual([
      ['menuitemradio', 'Align Left', 'true'],
      ['menuitemradio', 'Center', 'false'],
      ['menuitemradio', 'Align Right', 'false'],
      ['menuitemradio', 'Justify', 'false'],
    ]);
    expect(document.activeElement).toBe(radios[0]);
    key(document.activeElement!, 'ArrowDown');
    key(document.activeElement!, 'Enter');
    await settle();
    expect(harness.calls).toEqual([{ id: 'alignment', args: { value: 'ctr' } }]);
    expect(document.activeElement).toBe(more());
  });

  test('Escape closes a submenu, then the menu, restoring focus each time', () => {
    mount();
    resize(200);
    openMenu();
    const alignment = document.activeElement as HTMLElement;
    key(alignment, 'ArrowRight');
    key(document.activeElement!, 'Escape');
    expect(document.activeElement).toBe(alignment);
    key(alignment, 'Escape');
    expect(screen().queryByRole('menu', { name: 'More' })).toBeNull();
    expect(document.activeElement).toBe(more());
  });

  test('describes disabled entries and mixed toggles', () => {
    mount({
      canUndo: false,
      text: {
        kind: 'range',
        bold: 'mixed',
        italic: false,
        underline: false,
        fontFamily: null,
        fontSize: null,
        color: null,
        alignment: 'l',
      },
    });
    resize(40);
    const menu = openMenu();
    const bold = items(menu).find((item) => item.dataset.label === 'Bold')!;
    expect(bold.getAttribute('role')).toBe('menuitemcheckbox');
    expect(bold.getAttribute('aria-checked')).toBe('mixed');
    const undo = items(menu).find((item) => item.dataset.label === 'Undo')!;
    expect(undo.getAttribute('aria-disabled')).toBe('true');
    expect(document.getElementById(undo.getAttribute('aria-describedby')!)?.textContent).toBe(
      'There is nothing to undo.'
    );
  });

  test('moves focus to More when a resize hides the focused control', () => {
    mount();
    const bold = screen().getByTestId('pptx-bold');
    act(() => bold.focus());
    resize(40);
    expect(document.activeElement).toBe(more());
  });

  test('opens a hidden host dropdown from the menu and returns focus to More', async () => {
    const { shared } = mount();
    resize(200);
    openMenu('ArrowUp');
    expect((document.activeElement as HTMLElement).dataset.label).toBe('Host menu');
    key(document.activeElement!, 'Enter');
    await settle();
    const popup = screen().getByRole('menu', { name: 'Host menu' });
    expect(document.activeElement).toBe(within(popup).getByRole('menuitem', { name: 'Host item' }));
    key(document.activeElement!, 'Escape');
    expect(document.activeElement).toBe(more());
    expect(shared()).toBe(0);
  });

  test('asks for a custom font size in an accessible dialog', async () => {
    const { harness } = mount();
    resize(200);
    openMenu();
    key(document.activeElement!, 'ArrowDown');
    key(document.activeElement!, 'ArrowRight');
    const sizes = screen().getByRole('menu', { name: 'Font size' });
    const custom = items(sizes).find((item) => item.dataset.label === 'Custom size…')!;
    act(() => custom.focus());
    key(custom, 'Enter');
    const dialog = screen().getByRole('dialog', { name: 'Font size' });
    const input = within(dialog).getByLabelText('Size in points') as HTMLInputElement;
    expect(document.activeElement).toBe(input);
    fireEvent.change(input, { target: { value: '30' } });
    fireEvent.submit(dialog);
    await settle();
    expect(harness.calls).toEqual([{ id: 'fontSize', args: { points: 30 } }]);
    expect(document.activeElement).toBe(more());
  });

  test('keeps legacy host content reachable through a popup', () => {
    railWidth = 1000;
    render(
      <LocaleProvider>
        <Toolbar>
          <input aria-label="Host field" />
        </Toolbar>
      </LocaleProvider>
    );
    resize(40);
    const menu = openMenu('ArrowUp');
    expect((document.activeElement as HTMLElement).dataset.label).toBe('More controls');
    key(document.activeElement!, 'Enter');
    const popup = screen().getByRole('dialog', { name: 'More controls' });
    expect(document.activeElement).toBe(within(popup).getByLabelText('Host field'));
    key(document.activeElement!, 'Escape');
    expect(screen().queryByRole('dialog', { name: 'More controls' })).toBeNull();
    expect(document.activeElement).toBe(more());
    expect(menu.isConnected).toBe(false);
  });

  test('leaves hidden default controls out of the More menu', () => {
    railWidth = 1000;
    const controller = createPptxCommandController();
    controller.attach(testBinding().binding);
    const view = render(<DefaultToolbar controller={controller} />);
    resize(60);
    const menu = openMenu();
    const labels = () => items(menu).map((item) => item.dataset.label);
    expect(labels()).toContain('Bold');
    expect(labels()).toContain('Alignment');

    view.rerender(<DefaultToolbar controller={controller} hiddenToolbarCommands={['bold', 'alignment']} />);
    expect(screen().getByRole('menu', { name: 'More' })).toBe(menu);
    expect(labels()).toContain('Italic');
    expect(labels()).not.toContain('Bold');
    expect(labels()).not.toContain('Alignment');
  });

  test('keeps a restored submenu closed while focus is outside More', () => {
    railWidth = 40;
    const controller = createPptxCommandController();
    controller.attach(testBinding().binding);
    const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
      <>
        <button type="button">Outside</button>
        <DefaultToolbar controller={controller} hiddenToolbarCommands={hiddenToolbarCommands} />
      </>
    );
    const view = render(ui());
    const menu = openMenu();
    const alignment = within(menu).getByRole('menuitem', { name: 'Alignment' });
    act(() => alignment.focus());
    key(alignment, 'ArrowRight');
    expect(screen().getByRole('menu', { name: 'Alignment' }).contains(document.activeElement)).toBe(true);
    const outside = view.getByRole('button', { name: 'Outside' });
    act(() => outside.focus());
    expect(document.activeElement).toBe(outside);

    view.rerender(ui(['alignment']));
    expect(screen().getByRole('menu', { name: 'More' })).toBe(menu);
    expect(alignment.isConnected).toBe(false);
    expect(screen().queryByRole('menu', { name: 'Alignment' })).toBeNull();
    expect(document.activeElement).toBe(outside);

    view.rerender(ui());
    expect(screen().getByRole('menu', { name: 'More' })).toBe(menu);
    expect(within(menu).getByRole('menuitem', { name: 'Alignment' })).toBeDefined();
    expect(screen().queryByRole('menu', { name: 'Alignment' }) === null).toBe(true);
    expect(document.activeElement).toBe(outside);
  });

  test.each(['Bold', 'Outside'] as const)(
    'preserves keyboard focus when filtering removes visible Bold with focus on %s',
    (focus) => {
      railWidth = 2000;
      const controller = createPptxCommandController();
      controller.attach({
        ...testBinding().binding,
        focusEditor: () => screen().getByTestId('editor-input').focus(),
      });
      const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
        <>
          <button type="button">Outside</button>
          <textarea data-testid="editor-input" />
          <DefaultToolbar controller={controller} hiddenToolbarCommands={hiddenToolbarCommands} />
        </>
      );
      const view = render(ui());
      const bold = view.getByRole('button', { name: 'Bold' });
      const outside = view.getByRole('button', { name: 'Outside' });
      const target = focus === 'Outside' ? outside : bold;
      const expected = focus === 'Outside' ? outside : view.getByTestId('editor-input');
      expect(screen().queryByTestId('pptx-toolbar-more')).toBeNull();
      act(() => target.focus());
      expect(document.activeElement).toBe(target);

      view.rerender(ui(['bold']));
      expect(bold.isConnected).toBe(false);
      expect(screen().queryByRole('button', { name: 'Bold' })).toBeNull();
      expect(screen().queryByTestId('pptx-toolbar-more')).toBeNull();
      expect(document.activeElement).toBe(expected);
    }
  );

  test.each([
    ['Font family', 'fontFamily'],
    ['Arrange', 'zOrder'],
  ] as const)('restores editor focus when filtering removes the open %s dropdown', (name, command) => {
    railWidth = 2000;
    const controller = createPptxCommandController();
    controller.attach({
      ...testBinding().binding,
      focusEditor: () => screen().getByTestId('editor-input').focus(),
    });
    const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
      <>
        <textarea data-testid="editor-input" />
        <DefaultToolbar controller={controller} hiddenToolbarCommands={hiddenToolbarCommands} />
      </>
    );
    const view = render(ui());
    const rail = view.getByTestId('pptx-formatting-toolbar');
    expect(view.queryByTestId('pptx-toolbar-more')).toBeNull();
    const trigger = view.getByRole('button', { name: new RegExp(`^${name}`) });
    act(() => trigger.focus());
    key(trigger, 'ArrowDown');
    const popup = screen().getByRole('menu', { name });
    expect(rail.contains(popup)).toBe(false);
    expect(items(popup)).toContain(document.activeElement as HTMLElement);

    view.rerender(ui([command]));
    expect(trigger.isConnected).toBe(false);
    expect(popup.isConnected).toBe(false);
    expect(document.activeElement).toBe(view.getByTestId('editor-input'));
  });

  test.each([
    ['Font size', 'Custom size…', 'Size in points', '30', 'fontSize'],
    ['Text color', 'Custom color…', 'Hex color', '#aabbcc', 'textColor'],
  ] as const)('dismisses the %s dialog when its toolbar command is hidden', async (name, custom, field, value, command) => {
    railWidth = 40;
    const harness = testBinding();
    const controller = createPptxCommandController();
    controller.attach(harness.binding);
    const view = render(<DefaultToolbar controller={controller} />);
    const entry = items(openMenu()).find((item) => item.dataset.label === name)!;
    act(() => entry.focus());
    key(entry, 'ArrowRight');
    const option = within(screen().getByRole('menu', { name })).getByRole('menuitem', { name: custom });
    act(() => option.focus());
    key(option, 'Enter');
    const dialog = screen().getByRole('dialog', { name });
    const input = within(dialog).getByLabelText(field);
    expect(document.activeElement).toBe(input);
    fireEvent.change(input, { target: { value } });
    expect(within(dialog).getByRole('button', { name: 'Apply' }).hasAttribute('disabled')).toBe(false);

    view.rerender(<DefaultToolbar controller={controller} hiddenToolbarCommands={['alignment']} />);
    expect(screen().getByRole('dialog', { name })).toBe(dialog);
    expect(document.activeElement).toBe(input);
    view.rerender(<DefaultToolbar controller={controller} hiddenToolbarCommands={['alignment', command]} />);
    expect(screen().queryByRole('dialog', { name })).toBeNull();
    expect(dialog.isConnected).toBe(false);
    expect(document.activeElement).toBe(more());
    await settle();
    expect(harness.calls).toEqual([]);
  });

  test('preserves More menu focus across group removal and restores it when the item is hidden', () => {
    railWidth = 40;
    const controller = createPptxCommandController();
    controller.attach(testBinding().binding);
    const view = render(<DefaultToolbar controller={controller} />);
    const menu = openMenu();
    const italic = items(menu).find((item) => item.dataset.label === 'Italic')!;
    act(() => italic.focus());
    expect(document.activeElement).toBe(italic);

    view.rerender(<DefaultToolbar controller={controller} hiddenToolbarCommands={['undo', 'redo']} />);
    expect(items(menu).map((item) => item.dataset.label)).not.toContain('Undo');
    expect(items(menu).find((item) => item.dataset.label === 'Italic')).toBe(italic);
    expect(document.activeElement).toBe(italic);

    view.rerender(<DefaultToolbar controller={controller} hiddenToolbarCommands={['undo', 'redo', 'italic']} />);
    expect(italic.isConnected).toBe(false);
    expect(screen().queryByRole('menu', { name: 'More' })).toBeNull();
    expect(document.activeElement).toBe(more());
  });

  test.each(['trigger', 'menu', 'dialog', 'a dialog that stays open', 'outside', 'outside with a dialog'] as const)(
    'preserves keyboard focus when filtering removes More with focus on %s',
    (focus) => {
      const keepDialog = focus === 'a dialog that stays open';
      const outsideDialog = focus === 'outside with a dialog';
      railWidth = keepDialog ? 80 : 50;
      const harness = testBinding();
      const controller = createPptxCommandController();
      controller.attach({
        ...harness.binding,
        focusEditor: () => screen().getByTestId('editor-input').focus(),
      });
      const hidden: readonly PptxCommandId[] = [
        'undo', 'redo', 'save', 'exportPng', 'insertSlide', 'zoom', 'tool', 'insertImage',
        'fontFamily', 'fontSizeStep', 'bold', 'underline', 'strikethrough', 'textColor',
        'alignment', 'shapeFill', 'shapeStrokeColor', 'shapeStrokeWidth', 'shapeAdjustment', 'zOrder',
      ];
      const ui = (hiddenToolbarCommands: readonly PptxCommandId[]) => (
        <>
          <button type="button">Outside</button>
          <textarea data-testid="editor-input" />
          <DefaultToolbar controller={controller} hiddenToolbarCommands={hiddenToolbarCommands} />
        </>
      );
      const view = render(ui(hidden));
      const trigger = more();
      const outside = screen().getByRole('button', { name: 'Outside' });
      let target = trigger;
      if (focus === 'menu') {
        target = within(openMenu('ArrowUp')).getByRole('menuitemcheckbox', { name: 'Italic' });
      } else if (focus === 'dialog' || keepDialog || outsideDialog) {
        const size = within(openMenu()).getByRole('menuitem', { name: 'Font size' });
        key(size, 'ArrowRight');
        const custom = within(screen().getByRole('menu', { name: 'Font size' }))
          .getByRole('menuitem', { name: 'Custom size…' });
        act(() => custom.focus());
        key(custom, 'Enter');
        target = within(screen().getByRole('dialog', { name: 'Font size' }))
          .getByLabelText('Size in points');
      } else {
        target = focus === 'outside' ? outside : trigger;
        act(() => target.focus());
      }
      expect(document.activeElement).toBe(target);
      if (outsideDialog) {
        act(() => outside.focus());
        expect(document.activeElement).toBe(outside);
      }

      view.rerender(ui([...hidden, keepDialog ? 'italic' : 'fontSize']));
      expect(trigger.isConnected).toBe(false);
      expect(screen().queryByTestId('pptx-toolbar-more')).toBeNull();
      expect(screen().queryByRole('menu', { name: 'More' })).toBeNull();
      if (keepDialog) {
        expect(document.activeElement).toBe(target);
        key(target, 'Escape');
      }
      expect(screen().queryByRole('dialog', { name: 'Font size' })).toBeNull();
      expect(screen().getByRole('button', { name: keepDialog ? 'Font size' : 'Italic' })).toBeDefined();
      expect(document.activeElement).toBe(focus === 'outside' || outsideDialog ? outside : screen().getByTestId('editor-input'));
    }
  );

  test.each(['Italic', 'Text color'])('keeps More open after hovering %s from a focused submenu', (label) => {
    railWidth = 40;
    const harness = testBinding();
    const controller = createPptxCommandController();
    controller.attach(harness.binding);
    render(<DefaultToolbar controller={controller} />);
    const menu = openMenu();
    const size = within(menu).getByRole('menuitem', { name: 'Font size' });
    act(() => size.focus());
    key(size, 'ArrowRight');
    const submenu = screen().getByRole('menu', { name: 'Font size' });
    expect(submenu.contains(document.activeElement)).toBe(true);

    const hovered = items(menu).find((item) => item.dataset.label === label)!;
    fireEvent.mouseOver(hovered);
    expect(screen().queryByRole('menu', { name: 'Font size' })).toBeNull();

    harness.update({ canUndo: false });
    act(() => controller.refresh());
    expect(screen().getByRole('menu', { name: 'More' })).toBe(menu);
    expect(within(menu).getByRole('menuitem', { name: 'Undo' }).getAttribute('aria-disabled')).toBe('true');
    expect(document.activeElement).toBe(hovered);
    if (label === 'Text color') {
      const colors = screen().getByRole('menu', { name: 'Text color' });
      key(hovered, 'ArrowRight');
      expect(document.activeElement === items(colors)[0]).toBe(true);
    }
  });

  test('keeps More open after clicking a different submenu', () => {
    railWidth = 40;
    const harness = testBinding();
    const controller = createPptxCommandController();
    controller.attach(harness.binding);
    render(<DefaultToolbar controller={controller} />);
    const menu = openMenu();
    const size = within(menu).getByRole('menuitem', { name: 'Font size' });
    act(() => size.focus());
    key(size, 'ArrowRight');
    const submenu = screen().getByRole('menu', { name: 'Font size' });
    expect(submenu.contains(document.activeElement)).toBe(true);

    const color = within(menu).getByRole('menuitem', { name: 'Text color' });
    fireEvent.click(color);
    expect(submenu.isConnected).toBe(false);

    harness.update({ canUndo: false });
    act(() => controller.refresh());
    expect(screen().getByRole('menu', { name: 'More' })).toBe(menu);
    expect(screen().getByRole('menu', { name: 'Text color' })).toBeDefined();
    expect(document.activeElement).toBe(color);
  });

  test('stops observing each removed toolbar group before unmount', async () => {
    railWidth = 2000;
    const originalObserver = globalThis.ResizeObserver;
    const observed = new Set<Element>();
    globalThis.ResizeObserver = class {
      observe(element: Element) { observed.add(element); }
      unobserve(element: Element) { observed.delete(element); }
      disconnect() { observed.clear(); }
    } as unknown as typeof ResizeObserver;
    try {
      const controller = createPptxCommandController();
      controller.attach(testBinding().binding);
      const view = render(<DefaultToolbar controller={controller} />);
      for (let count = 0; count < 2; count++) {
        const history = view.getByRole('group', { name: 'History' });
        await settle();
        expect(observed.has(history)).toBe(true);
        view.rerender(<DefaultToolbar controller={controller} hiddenToolbarCommands={['undo', 'redo']} />);
        await settle();
        expect(history.isConnected).toBe(false);
        expect(observed.has(history)).toBe(false);
        view.rerender(<DefaultToolbar controller={controller} />);
      }
    } finally {
      cleanup();
      globalThis.ResizeObserver = originalObserver;
    }
  });

  test('keeps toolbar groups with the same translated label distinct when filtering', () => {
    railWidth = 2000;
    const controller = createPptxCommandController();
    controller.attach(testBinding().binding);
    const name = 'Presentation actions';
    const i18n = { toolbar: { groups: { file: name, slides: name } } };
    const toolbar = (hidden: readonly PptxCommandId[]) => (
      <PptxCommandProvider commands={controller.store}>
        <HiddenToolbarCommandsContext.Provider value={new Set(hidden)}>
          <EditorToolbar mode="commands" i18n={i18n} />
        </HiddenToolbarCommandsContext.Provider>
      </PptxCommandProvider>
    );
    const errors = spyOn(console, 'error').mockImplementation(() => {});
    try {
      const view = render(toolbar([]));
      const groups = view.getAllByRole('group', { name });
      expect(groups).toHaveLength(2);
      const file = within(groups[0]!);
      expect(file.getByRole('button', { name: 'Save' })).toBeDefined();
      expect(file.getByRole('button', { name: 'Export PNG' })).toBeDefined();
      const slides = groups[1]!;
      const newSlide = within(slides).getByRole('button', { name: 'New slide' });

      view.rerender(toolbar(['save', 'exportPng']));
      const duplicateKeyWarnings = errors.mock.calls.filter(([message]) =>
        /same key|duplicate key/i.test(String(message))
      );
      expect(duplicateKeyWarnings).toHaveLength(0);
      expect(view.getByRole('group', { name })).toBe(slides);
      expect(within(slides).getByRole('button', { name: 'New slide' })).toBe(newSlide);
      expect(view.queryByRole('button', { name: 'Save' })).toBeNull();
      expect(view.queryByRole('button', { name: 'Export PNG' })).toBeNull();
    } finally {
      errors.mockRestore();
    }
  });
});
