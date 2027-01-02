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

test('the table menu opens the formula dialog and updates formulas, or says why it cannot', async () => {
  const harness = testBinding({ tableActions: new Set(['openTableFormula', 'updateTableFormulas']), table: { isInTable: true } });
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  const view = render(<DocxCommandProvider commands={controller.store}><ToolbarCommand id="tableAction" /></DocxCommandProvider>);
  const choose = async (name: string) => {
    fireEvent.click(view.getByRole('button', { name: 'More table options' }));
    await act(async () => { fireEvent.click(view.getByRole('menuitem', { name })); });
    return harness.calls.at(-1)?.args;
  };
  expect(await choose('Formula...')).toEqual({ type: 'openTableFormula' });
  expect(await choose('Update formulas')).toEqual({ type: 'updateTableFormulas' });
  expect(toast).not.toHaveBeenCalled();
  harness.state.result = () => ({ ok: false, failure: { code: 'command-failed', message: 'no-formulas' } });
  await choose('Update formulas');
  expect(toast).toHaveBeenLastCalledWith('The table has no formulas.');
});

test('an editor without a worker shows the formula items disabled and says why', async () => {
  const harness = testBinding({ table: { isInTable: true } });
  const controller = createDocxCommandController();
  controller.attach(harness.binding);
  const view = render(<DocxCommandProvider commands={controller.store}><ToolbarCommand id="tableAction" /></DocxCommandProvider>);
  fireEvent.click(view.getByRole('button', { name: 'More table options' }));
  for (const name of [/^Formula\.\.\./, /^Update formulas/]) {
    const item = view.getByRole('menuitem', { name });
    expect([item.getAttribute('aria-disabled'), item.title]).toEqual(['true', 'commands.reasons.unsupportedCommand']);
    await act(async () => { fireEvent.click(item); });
  }
  expect(harness.calls).toEqual([]);
});
