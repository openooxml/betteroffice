import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';

const toast = mock((_message: string) => {});
mock.module('sonner', () => ({ toast, Toaster: () => null }));
const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

const { DocxCommandProvider, ToolbarCommand } = await import('../../index');
const { createDocxCommandController } = await import('../../commands/createDocxCommandStore');
const { testBinding } = await import('../../commands/testing');
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

function open(table: object) {
  const harness = testBinding({ tableActions: new Set(['sortTable', 'openTableSort']), table: { isInTable: true, ...table } });
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  const view = render(<DocxCommandProvider commands={controller.store}><ToolbarCommand id="tableAction" /></DocxCommandProvider>);
  return { harness, choose: async (name: string) => {
    fireEvent.click(view.getByRole('button', { name: 'More table options' }));
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name })); });
    return harness.calls.at(-1)?.args;
  } };
}

test('the table menu sorts by the column at the cursor and opens the dialog', async () => {
  const { choose } = open({ columnIndex: 2, columnCount: 3 });
  expect(await choose('Sort ascending')).toEqual({ type: 'sortTable', keys: [{ column: 2, direction: 'ascending' }], header: true, rows: 'all' });
  expect(await choose('Sort descending')).toMatchObject({ keys: [{ column: 2, direction: 'descending' }] });
  expect(await choose('Sort...')).toEqual({ type: 'openTableSort' });
  expect(toast).not.toHaveBeenCalled();
  cleanup();

  const plain = open({ columnIndex: 0, columnCount: 3, headerRow: false });
  expect(await plain.choose('Sort ascending')).toMatchObject({ header: false, rows: 'all' });
  cleanup();
  const selected = open({ columnIndex: 0, columnCount: 3, headerRow: true, cells: { anchor: { row: 4 }, head: { row: 2 } } });
  expect(await selected.choose('Sort ascending')).toMatchObject({ header: false, rows: 'selected' });
});

test('a sort refused by the document says why', async () => {
  const { harness, choose } = open({ columnIndex: 0, columnCount: 3 });
  harness.state.result = () => ({ ok: false, failure: { code: 'command-failed', message: 'merged-cells' } });
  await choose('Sort ascending');
  expect(toast).toHaveBeenLastCalledWith('The table has merged cells. Split them first.');
});
