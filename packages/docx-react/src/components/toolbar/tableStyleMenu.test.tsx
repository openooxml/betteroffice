import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';

const toast = mock((_message: string) => {});
mock.module('sonner', () => ({ toast, Toaster: () => null }));
const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

const { DocxCommandProvider, ToolbarCommand } = await import('../../index');
const { createDocxCommandController } = await import('../../commands/createDocxCommandStore');
const { testBinding } = await import('../../commands/testing');
const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const style = (styleId: string, name: string) => ({ styleId, name, builtin: false, regions: { firstRow: { fill: '4472C4' } } });
const TABLE = {
  tableStyleId: 'Tabellenraster',
  tableStyles: [style('Order', 'Order table'), style('Tabellenraster', 'Table Grid'), style('GridTable1Light-Accent1', 'Grid Table 1 Light Accent 1')],
  tableLook: { firstRow: true, lastRow: false, firstColumn: true, lastColumn: false, noHBand: false, noVBand: true },
};

function open(table: object, mode: 'editing' | 'suggesting' = 'editing') {
  const harness = testBinding({ mode, tableActions: new Set(['applyTableStyle', 'tableProperties']), table: { isInTable: true, ...table } });
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  const view = render(<DocxCommandProvider commands={controller.store}><ToolbarCommand id="tableAction" /></DocxCommandProvider>);
  const menu = () => {
    fireEvent.click(view.getByRole('button', { name: 'More table options' }));
    return within(view.getByRole('menu'));
  };
  return { harness, menu, choose: async (role: string, name: string) => {
    const item = menu().getByRole(role, { name });
    await act(async () => { fireEvent.click(item); });
    return harness.calls.at(-1)?.args;
  } };
}

test('the table menu shows the styles with a preview and the options that are on', () => {
  const menu = open(TABLE).menu();
  const state = (role: string) => menu.getAllByRole(role).map((item) =>
    [item.getAttribute('aria-label') ?? item.lastChild!.textContent, item.getAttribute('aria-checked')]);
  expect(state('menuitemradio')).toEqual([['Order table', 'false'], ['Table Grid', 'true'], ['Grid Table 1 Light Accent 1', 'false']]);
  for (const item of menu.getAllByRole('menuitemradio')) expect(item.querySelector('rect[fill="#4472C4"]')).not.toBeNull();
  expect(state('menuitemcheckbox')).toEqual([['Header row', 'true'], ['Total row', 'false'], ['Banded rows', 'true'],
    ['First column', 'true'], ['Last column', 'false'], ['Banded columns', 'false']]);
});

test('the table menu applies and clears a style and switches the options', async () => {
  const { choose } = open(TABLE);
  expect(await choose('menuitemradio', 'Order table')).toEqual({ type: 'applyTableStyle', styleId: 'Order' });
  expect(await choose('menuitem', 'Clear style')).toEqual({ type: 'applyTableStyle', styleId: null });
  expect(await choose('menuitemcheckbox', 'Header row')).toEqual({ type: 'tableProperties', props: { look: { firstRow: false } } });
  expect(await choose('menuitemcheckbox', 'Banded columns')).toEqual({ type: 'tableProperties', props: { look: { noVBand: false } } });
  expect(toast).not.toHaveBeenCalled();
});

test('a built-in style under an id with a number is the chosen one', () => {
  const tableStyles = [style('Order_1', 'Order table'), { ...style('GridTable4-Accent1', 'Grid Table 4 Accent 1'), builtin: true }];
  for (const [tableStyleId, checked] of [['GridTable4-Accent1_1', ['false', 'true']], ['Order', ['false', 'false']]] as const) {
    const menu = open({ ...TABLE, tableStyles, tableStyleId }).menu();
    expect(menu.getAllByRole('menuitemradio').map((item) => item.getAttribute('aria-checked'))).toEqual([...checked]);
    cleanup();
  }
});

test('an exact document style takes precedence over a numbered built-in id', () => {
  const builtIn = { ...style('GridTable4-Accent1', 'Grid Table 4 Accent 1'), builtin: true };
  const custom = style('GridTable4-Accent1_1', 'Red Custom Table');
  for (const tableStyles of [[builtIn, custom], [custom, builtIn]]) {
    const menu = open({ ...TABLE, tableStyles, tableStyleId: custom.styleId }).menu();
    expect(menu.getAllByRole('menuitemradio', { checked: true }).map((item) => item.getAttribute('aria-label'))).toEqual([custom.name]);
    cleanup();
  }
});

test('a choice made with the keyboard gives the keyboard back to the document', async () => {
  for (const name of ['Order table', 'Clear style']) {
    const { harness, choose } = open(TABLE);
    await choose(name === 'Clear style' ? 'menuitem' : 'menuitemradio', name);
    await act(async () => { await new Promise((resolve) => requestAnimationFrame(resolve)); });
    expect(harness.state.focused).toBe(1);
    cleanup();
  }
});

test('styles are off while suggesting and in a shared document, and a refused style says why', async () => {
  for (const [menu, refused] of [
    [() => open(TABLE, 'suggesting').menu(), 'commands.reasons.suggestingUnsupported'],
    [() => open({ ...TABLE, sharedTableStyle: true }).menu(), 'commands.reasons.tableStyleShared'],
  ] as const) {
    const items = menu();
    for (const role of ['menuitemradio', 'menuitemcheckbox']) {
      for (const item of items.getAllByRole(role)) expect([item.hasAttribute('disabled'), item.title]).toEqual([true, refused]);
    }
    cleanup();
  }
  const { harness, choose } = open(TABLE);
  harness.state.result = () => ({ ok: false, failure: { code: 'command-failed', message: 'unknown-table-style' } });
  await choose('menuitemradio', 'Order table');
  expect(toast).toHaveBeenLastCalledWith('This document has no such table style.');
});
