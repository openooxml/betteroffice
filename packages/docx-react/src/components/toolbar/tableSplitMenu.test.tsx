import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, test } from 'bun:test';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

const { DocxCommandProvider, ToolbarCommand } = await import('../../index');
const { createDocxCommandController } = await import('../../commands/createDocxCommandStore');
const { testBinding } = await import('../../commands/testing');
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('a choice made with the keyboard gives the keyboard back to the document, unless it opens a dialog', async () => {
  for (const [name, status, focused] of [['Split table', 'executed', 1], ['Table properties...', 'opened', 0]] as const) {
    const harness = testBinding(name === 'Split table' ? { tableActions: new Set(['splitTable']) } : {});
    harness.state.result = () => ({ ok: true, status });
    const controller = createDocxCommandController();
    controller.attach(harness.binding);
    const view = render(<DocxCommandProvider commands={controller.store}><ToolbarCommand id="tableAction" /></DocxCommandProvider>);
    fireEvent.click(view.getByRole('button', { name: 'More table options' }));
    const item = view.getByRole('menuitem', { name });
    fireEvent.keyDown(item, { key: 'Enter' });
    await act(async () => { fireEvent.click(item); });
    await act(async () => { await new Promise((resolve) => requestAnimationFrame(resolve)); });
    expect(harness.state.focused).toBe(focused);
    cleanup();
  }
});

test('the table menu splits a table, or shows why it cannot', async () => {
  for (const [table, calls, reason] of [
    [{}, ['splitTable'], null],
    [{ splitTableRefusal: 'shared' }, [], 'commands.reasons.splitTableShared'],
  ] as const) {
    const harness = testBinding({ tableActions: new Set(['splitTable']), table: { isInTable: true, ...table } });
    const controller = createDocxCommandController();
    controller.attach(harness.binding);
    const view = render(<DocxCommandProvider commands={controller.store}><ToolbarCommand id="tableAction" /></DocxCommandProvider>);
    fireEvent.click(view.getByRole('button', { name: 'More table options' }));
    const item = view.getByRole('menuitem', { name: 'Split table' });
    expect(item.getAttribute('title')).toBe(reason);
    await act(async () => { fireEvent.click(item); });
    expect(harness.calls.map(({ args }) => args)).toEqual([...calls]);
    cleanup();
  }
});
