import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { useEffect } from 'react';
import type { DocxCommandResult } from '../../../commands/types';
import { useWorkerPropertyDialogs } from './useWorkerPropertyDialogs';
import type { WorkerShellController } from './workerProperties';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, within } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

/** The dialog as the editor shows it, with the commands it runs and what they answer. */
function open(name = 'Convert Table to Text') {
  const state = { status: 'ready', view: { identity: { session: 's', incarnation: 1, epoch: 1 }, version: 1, throughSeq: 1, workerSelection: null } };
  const results: (DocxCommandResult | Promise<DocxCommandResult>)[] = [];
  const execute = mock(async (_id: string, _args: unknown) => results.shift() ?? ({ ok: true, status: 'executed' } as const));
  const focus = mock(() => {});
  const controller = { subscribeShell: () => () => {}, getShellSnapshot: () => state, getSnapshot: () => state, ref: { focus },
    commands: { prepare: (id: string, target: string) => ({ execute: (args: unknown) => execute(`${id} at ${target}`, args) }) },
  } as unknown as WorkerShellController;
  let show!: () => void;
  function Host() {
    const { element, openTableToText, openTextToTable } = useWorkerPropertyDialogs(controller, {});
    show = name === 'Convert Table to Text' ? openTableToText : openTextToTable;
    useEffect(() => { show(); }, []);
    return element;
  }
  const view = render(<Host />);
  const dialog = () => view.queryByRole('dialog', { name });
  const form = within(dialog()!);
  return { form, execute, focus, dialog,
    change: (label: string, value: string) => fireEvent.change(form.getByLabelText(label), { target: { value } }),
    answer: (result: DocxCommandResult | Promise<DocxCommandResult>) => results.push(result),
    show: () => act(() => show()),
    apply: async () => { await act(async () => { fireEvent.submit(dialog()!); }); return execute.mock.calls.at(-1)?.[1]; } };
}

test('converts with a tab, a semicolon, another character or paragraph marks', async () => {
  const { form, apply, execute, dialog, focus } = open();
  expect(document.activeElement).toBe(form.getByLabelText('Separator'));
  expect(Array.from(form.getByLabelText('Separator').querySelectorAll('option'), (option) => option.textContent))
    .toEqual(['Paragraph mark', 'Tab', 'Semicolon', 'Other character']);
  expect(form.queryByLabelText('Convert tables inside cells too')).toBeNull();
  expect(await apply()).toEqual({ type: 'convertToText', separator: 'tab' });
  expect(execute.mock.calls[0]![0]).toBe('tableAction at selection');
  expect(dialog()).toBeNull();
  expect(focus).toHaveBeenCalledTimes(1);
  cleanup();

  const semicolon = open();
  semicolon.change('Separator', ';');
  expect(await semicolon.apply()).toEqual({ type: 'convertToText', separator: ';' });
  cleanup();

  const marks = open();
  marks.change('Separator', 'paragraph');
  fireEvent.click(marks.form.getByLabelText('Convert tables inside cells too'));
  expect(await marks.apply()).toEqual({ type: 'convertToText', separator: 'paragraph', nestedTables: false });
});

test('waits for one character', async () => {
  const { form, change, apply, execute } = open();
  change('Separator', 'other');
  for (const wrong of ['', '--', '\uFFFF']) {
    change('Character', wrong);
    await apply();
    const input = form.getByLabelText('Character');
    expect(input.getAttribute('aria-invalid')).toBe('true');
    expect(document.getElementById(input.getAttribute('aria-describedby')!)!.textContent).toBe('Enter one character that text can contain.');
  }
  expect(execute).not.toHaveBeenCalled();
  change('Character', '|');
  expect(form.getByLabelText('Character').getAttribute('aria-describedby')).toBeNull();
  expect(form.queryByText('Enter one character that text can contain.')).toBeNull();
  expect(await apply()).toEqual({ type: 'convertToText', separator: '|' });
});

test('a refused conversion keeps the dialog open and says why', async () => {
  const { form, apply, answer, dialog } = open();
  for (const [message, text] of [
    ['list-item', 'A list item would lose its number or bullet. Choose the paragraph mark as the separator.'],
    ['unsupported-content', "The table holds something that text can't keep, such as a content control with no paragraph after it."],
    ['pending-revisions', 'The table has tracked changes. Accept or reject them first.'],
    ['locked-target', 'This part of the document is locked.'],
    ['unsupported-collaboration', "This change can't be made while others can edit the document."],
    ['a-later-reason', 'The command could not be completed.'],
  ]) {
    answer({ ok: false, failure: { code: 'command-failed', message: message! } });
    await apply();
    expect(form.getByRole('alert').textContent).toBe(text!);
  }
  await apply();
  expect(dialog()).toBeNull();
});

test('a dialog closed while its conversion runs leaves the next one open', async () => {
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

test('text to table counts the columns from the text or takes their number', async () => {
  const { form, change, apply, execute, answer } = open('Convert Text to Table');
  expect(form.getByLabelText('Number of columns').getAttribute('placeholder')).toBe('Automatic');
  for (const wrong of ['0', '64', '2.5']) {
    change('Number of columns', wrong);
    await apply();
    const input = form.getByLabelText('Number of columns');
    expect(input.getAttribute('aria-invalid')).toBe('true');
    expect(document.getElementById(input.getAttribute('aria-describedby')!)!.textContent).toBe('Enter a whole number from 1 to 63.');
  }
  expect(execute).not.toHaveBeenCalled();
  change('Separator', ';');
  change('Number of columns', '3');
  expect(form.getByLabelText('Number of columns').getAttribute('aria-describedby')).toBeNull();
  expect(form.queryByText('Enter a whole number from 1 to 63.')).toBeNull();
  for (const [message, text] of [
    ['table-in-selection', 'The selected text already contains a table.'],
    ['bookmark-in-selection', 'A bookmark starts or ends between the selected paragraphs. Convert the paragraphs before and after that place separately.'],
    ['table-too-large', 'The table would be too large. Choose another separator or fewer columns.'],
    ['unsupported-content', "The selection contains something that can't be converted, such as a section break."],
    ['pending-revisions', 'The selected text has tracked changes. Accept or reject them first.'],
    ['text-selection-required', 'Select the text to convert first.'],
    ['partial-paragraph', 'Select whole paragraphs to convert.'],
    ['locked-target', 'This part of the document is locked.'],
    ['unsupported-collaboration', "This change can't be made while others can edit the document."],
  ]) {
    answer({ ok: false, failure: { code: 'command-failed', message: message! } });
    await apply();
    expect(form.getByRole('alert').textContent).toBe(text!);
  }
  expect(await apply()).toEqual({ separator: ';', columns: 3 });
  expect(execute.mock.calls[0]![0]).toBe('convertTextToTable at selection');
  cleanup();
  expect(await open('Convert Text to Table').apply()).toEqual({ separator: 'tab' });
});
