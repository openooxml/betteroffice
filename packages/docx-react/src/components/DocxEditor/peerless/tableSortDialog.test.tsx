import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { useEffect } from 'react';
import type { DocxCommandResult, DocxTableValue } from '../../../commands/types';
import { useWorkerPropertyDialogs } from './useWorkerPropertyDialogs';
import type { WorkerShellController } from './workerProperties';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

/** The dialog as the editor shows it, with the commands it runs and what they answer. */
function open(value: Partial<DocxTableValue>) {
  const state = { status: 'ready', view: { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1, workerSelection: null } };
  const results: (DocxCommandResult | Promise<DocxCommandResult>)[] = [];
  const execute = mock(async (_id: string, _args: unknown) => results.shift() ?? ({ ok: true, status: 'executed' } as const));
  const focus = mock(() => {});
  let admitted: Promise<void> | undefined;
  const controller = { subscribeShell: () => () => {}, getShellSnapshot: () => state, getSnapshot: () => state, ref: { focus },
    commands: { store: { getState: () => ({ enabled: true, value }) },
      prepare: (id: string, target: string) => ({ execute: async (args: unknown, refuse?: () => DocxCommandResult | null) => {
        await admitted;
        return refuse?.() ?? execute(`${id} at ${target}`, args);
      } }) },
  } as unknown as WorkerShellController;
  let show!: () => void;
  function Host() {
    const { element, openTableSort } = useWorkerPropertyDialogs(controller, {});
    useEffect(() => { show = openTableSort; openTableSort(); }, [openTableSort]);
    return element;
  }
  const view = render(<Host />);
  const dialog = () => view.queryByRole('dialog', { name: 'Sort Table' });
  const form = within(dialog()!);
  const keys = form.getAllByRole('group').map((group) => within(group));
  return { view, form, keys, execute, focus, dialog,
    change: (key: number, label: string, next: string) => fireEvent.change(keys[key]!.getByLabelText(label), { target: { value: next } }),
    answer: (result: DocxCommandResult | Promise<DocxCommandResult>) => results.push(result),
    show: () => act(() => show()),
    now: (next: Partial<DocxTableValue>) => { value = next; },
    waitFor: (input: Promise<void>) => { admitted = input; },
    apply: async () => { await act(async () => { fireEvent.submit(dialog()!); }); return execute.mock.calls.at(-1)?.[1]; } };
}

test('sorts a table by up to three columns', async () => {
  const { form, keys, apply, execute, dialog, focus } = open({ columnIndex: 1, columnCount: 3, selectedRowCount: 1, headerRow: true });
  expect(keys).toHaveLength(3);
  const texts = (key: number, label: string) =>
    Array.from(keys[key]!.getByLabelText(label).querySelectorAll('option'), (option) => option.textContent);
  expect(document.activeElement).toBe(keys[0]!.getByLabelText('Sort by', { selector: 'select' }));
  expect(texts(0, 'Type')).toEqual(['Automatic', 'Text', 'Number', 'Date']);
  expect(Array.from(keys[1]!.getByLabelText('Then by', { selector: 'select' }).querySelectorAll('option'), (option) => option.textContent))
    .toEqual(['(none)', 'Column 1', 'Column 2', 'Column 3']);
  expect(keys[1]!.getByLabelText('Type').hasAttribute('disabled')).toBe(true);
  expect(form.queryByLabelText('Only the selected rows')).toBeNull();
  expect(await apply()).toEqual({ type: 'sortTable', keys: [{ column: 1, direction: 'ascending' }], header: true, rows: 'all' });
  expect(execute.mock.calls[0]![0]).toBe('tableAction at selection');
  expect(dialog()).toBeNull();
  expect(focus).toHaveBeenCalledTimes(1);
  cleanup();

  const several = open({ columnIndex: 0, columnCount: 3, selectedRowCount: 1, headerRow: false });
  several.change(0, 'Type', 'date');
  several.change(0, 'Order', 'descending');
  fireEvent.change(several.keys[2]!.getByLabelText('Then by', { selector: 'select' }), { target: { value: '2' } });
  several.change(2, 'Type', 'number');
  expect(await several.apply()).toEqual({ type: 'sortTable', header: false, rows: 'all',
    keys: [{ column: 0, direction: 'descending', type: 'date' }, { column: 2, direction: 'ascending', type: 'number' }] });
});

test('sorts only the selected rows unless told otherwise', async () => {
  const selected = { columnIndex: 0, columnCount: 2, selectedRowCount: 2, headerRow: true };
  expect(await open(selected).apply()).toEqual({ type: 'sortTable', keys: [{ column: 0, direction: 'ascending' }], header: false, rows: 'selected' });
  cleanup();
  const { form, apply } = open(selected);
  fireEvent.click(form.getByLabelText('Only the selected rows'));
  fireEvent.click(form.getByLabelText('The first row is a header'));
  expect(await apply()).toMatchObject({ header: true, rows: 'all' });
});

test('a refused sort keeps the dialog open and says why', async () => {
  const { form, apply, answer, dialog } = open({ columnCount: 2 });
  for (const [message, text] of [
    ['merged-cells', 'The table has merged cells. Split them first.'],
    ['ambiguous-number', 'Some numbers, such as 1,250, could be thousands or fractions. Write thousands without a separator.'],
    ['a-later-reason', 'The command could not be completed.'],
  ]) {
    answer({ ok: false, failure: { code: 'command-failed', message: message! } });
    await apply();
    expect(form.getByRole('alert').textContent).toBe(text!);
  }
  await apply();
  expect(dialog()).toBeNull();
});

test('a dialog closed while its sort runs leaves the next one open', async () => {
  const { apply, answer, show, dialog, form, focus } = open({ columnCount: 2 });
  const running = Promise.withResolvers<DocxCommandResult>();
  answer(running.promise);
  await apply();
  fireEvent.keyDown(form.getByRole('button', { name: 'Cancel' }), { key: 'Escape' });
  expect(dialog()).toBeNull();
  show();
  await act(async () => running.resolve({ ok: true, status: 'executed' }));
  expect(dialog()).not.toBeNull();
  expect(focus).toHaveBeenCalledTimes(1);
});

test('a column that somebody else adds or removes while the dialog is open stops the sort', async () => {
  const opened = { columnIndex: 1, columnCount: 3, headerRow: true };
  for (const changed of [{ ...opened, columnIndex: 2, columnCount: 4 }, { ...opened, columnCount: 4 }, { ...opened, columnCount: 2 }]) {
    const { form, apply, now, waitFor, execute, dialog } = open(opened);
    // The column arrives while the sort waits for what was typed before it.
    const typed = Promise.withResolvers<void>();
    waitFor(typed.promise);
    await apply();
    now(changed);
    await act(async () => typed.resolve());
    expect(execute).not.toHaveBeenCalled();
    expect(form.getByRole('alert').textContent).toBe('The content this action was opened for changed before it could be applied.');
    now({ ...opened, headerRow: false });
    expect(await apply()).toMatchObject({ keys: [{ column: 1 }] });
    expect(dialog()).toBeNull();
    cleanup();
  }
});

test('one column less before the sort and one more while it waits stop it too', async () => {
  const opened = { columnIndex: 0, columnCount: 3, headerRow: true };
  const { form, apply, now, waitFor, execute } = open(opened);
  const typed = Promise.withResolvers<void>();
  waitFor(typed.promise);
  now({ ...opened, columnCount: 2 });
  await apply();
  now({ ...opened, headerRow: false });
  await act(async () => typed.resolve());
  expect(execute).not.toHaveBeenCalled();
  expect(form.getByRole('alert').textContent).toBe('The content this action was opened for changed before it could be applied.');
});
