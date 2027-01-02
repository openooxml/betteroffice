import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { pl } from '@betteroffice/docx-i18n';
import { useEffect } from 'react';
import type { DocxCommandResult, DocxTableValue } from '../../../commands/types';
import { LocaleProvider } from '../../../i18n';
import { useWorkerPropertyDialogs } from './useWorkerPropertyDialogs';
import type { WorkerShellController } from './workerProperties';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

/** The dialog as the editor shows it, with the commands it runs and what they answer. */
function open(value: Partial<DocxTableValue> = {}, i18n?: typeof pl) {
  const state = { status: 'ready', view: { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1, workerSelection: null } };
  const results: (DocxCommandResult | Promise<DocxCommandResult>)[] = [];
  const execute = mock(async (_id: string, _args: unknown) => results.shift() ?? ({ ok: true, status: 'executed' } as const));
  const focus = mock(() => {});
  const controller = { subscribeShell: () => () => {}, getShellSnapshot: () => state, getSnapshot: () => state, ref: { focus },
    commands: { store: { getState: () => ({ enabled: true, value }) },
      prepare: (id: string, target: string) => ({ execute: (args: unknown) => execute(`${id} at ${target}`, args) }) },
  } as unknown as WorkerShellController;
  let show!: () => void;
  function Host() {
    const { element, openTableFormula } = useWorkerPropertyDialogs(controller, {});
    useEffect(() => { show = openTableFormula; openTableFormula(); }, [openTableFormula]);
    return element;
  }
  const view = render(<LocaleProvider i18n={i18n}><Host /></LocaleProvider>);
  const dialog = () => view.queryByRole('dialog');
  const form = within(dialog()!);
  return { form, execute, focus, dialog,
    input: (label: string) => form.getByLabelText<HTMLInputElement>(label),
    change: (label: string, next: string) => fireEvent.change(form.getByLabelText(label), { target: { value: next } }),
    answer: (result: DocxCommandResult | Promise<DocxCommandResult>) => results.push(result),
    show: () => act(() => show()),
    apply: async () => { await act(async () => { fireEvent.submit(dialog()!); }); return execute.mock.calls.at(-1)?.[1]; } };
}

test('inserts a formula, with functions and a number format', async () => {
  const { form, input, change, apply, execute, dialog, focus } = open();
  expect(dialog()!.getAttribute('aria-labelledby')).toBeTruthy();
  form.getByText('Insert Formula');
  expect(document.activeElement).toBe(input('Formula'));
  expect(input('Formula').value).toBe('=SUM(ABOVE)');
  change('Formula', '=');
  change('Function', 'ROUND');
  input('Formula').setSelectionRange(1, 1);
  fireEvent.click(form.getByRole('button', { name: 'Insert' }));
  expect([input('Formula').value, input('Formula').selectionStart]).toEqual(['=ROUND()', 7]);
  change('Formula', ' ROUND(B2,1) ');
  change('Number format', ' #,##0.0 ');
  expect(await apply()).toEqual({ type: 'tableFormula', formula: '=ROUND(B2,1)', format: '#,##0.0' });
  expect(execute.mock.calls[0]![0]).toBe('tableAction at selection');
  expect(dialog()).toBeNull();
  expect(focus).toHaveBeenCalledTimes(1);
});

test('changes the formula of the cell in the separators of the language', async () => {
  const { form, input, apply } = open({ cellFormula: { formula: '=SUM(LEFT)', format: '0,00' } }, pl);
  form.getByText('Zmiana formuły');
  expect([input('Formuła').value, input('Format liczb').value]).toEqual(['=SUM(LEFT)', '0,00']);
  form.getByText('=ROUND(D2*0,23;2)', { exact: false });
  expect(await apply()).toEqual({ type: 'tableFormula', formula: '=SUM(LEFT)', format: '0,00' });
  cleanup();
  expect(await open({ cellFormula: { formula: '=A1', format: null } }).apply()).toEqual({ type: 'tableFormula', formula: '=A1' });
});

test('a refused formula keeps the dialog open and says why', async () => {
  const { form, change, apply, answer, execute, dialog } = open();
  change('Formula', '=1 \\* Roman');
  await apply();
  expect(form.getByRole('alert').textContent).toBe("The formula can't be read. Check its brackets and separators.");
  change('Formula', '=1');
  change('Number format', '0"');
  await apply();
  expect(form.getByRole('alert').textContent).toBe("The number format can't be read.");
  change('Number format', '0\uffff');
  await apply();
  expect(form.getByRole('alert').textContent).toBe("The number format can't be read.");
  expect(execute).not.toHaveBeenCalled();
  change('Number format', '');
  for (const [message, text] of [
    ['formula-missing-cell', 'The formula refers to a cell that is not in the table.'],
    ['formula-ambiguous-number', 'Some numbers, such as 1,250, could be thousands or fractions. Write thousands without a separator.'],
    ['formula-choice-required', 'This cell has several formulas. Place the cursor at the one to change.'],
    ['formula-locked', 'The formula in this cell is locked.'],
    ['formula-too-complex', 'The formulas are too long, or too many of them depend on one another.'],
    ['formula-inexact', "The formula can't be calculated exactly enough for a certain result. Round the root or power with ROUND."],
    ['a-later-reason', 'The command could not be completed.'],
  ]) {
    answer({ ok: false, failure: { code: 'command-failed', message: message! } });
    await apply();
    expect(form.getByRole('alert').textContent).toBe(text!);
  }
  await apply();
  expect(dialog()).toBeNull();
});

test('a dialog closed while its formula is inserted leaves the next one open', async () => {
  const { apply, answer, show, dialog, form, focus } = open();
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
