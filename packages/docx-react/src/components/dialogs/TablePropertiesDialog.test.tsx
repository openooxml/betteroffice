import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { TablePropertiesDialog, type TableSizes } from './TablePropertiesDialog';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const table = { width: 5000, widthType: 'dxa', justification: 'center' };

function open(currentSizes?: TableSizes) {
  const onApply = mock((..._args: unknown[]) => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={table} currentSizes={currentSizes} onApply={onApply} onClose={() => {}} />);
  const button = view.getByRole('button', { name: 'Apply' }) as HTMLButtonElement;
  return { view, onApply, button,
    change: (label: string, value: string) => fireEvent.change(view.getByLabelText(label), { target: { value } }) };
}

test('without sizes the dialog shows only the table settings and applies the ones that were chosen', () => {
  const { view, onApply, button } = open();
  expect(view.queryByLabelText('Row height')).toBeNull();
  const [widthType, alignment] = view.container.querySelectorAll('select');
  fireEvent.click(button);
  fireEvent.change(alignment!, { target: { value: 'right' } });
  fireEvent.change(alignment!, { target: { value: 'center' } });
  fireEvent.click(button);
  fireEvent.change(widthType!, { target: { value: 'auto' } });
  fireEvent.click(button);
  expect(onApply.mock.calls).toEqual([[{}, undefined], [{ justification: 'center' }, undefined],
    [{ width: null, widthType: 'auto', justification: 'center' }, undefined]]);
});

test('Enter applies once, and on a button it is left to the button', () => {
  const { view, onApply, button, change } = open({ rowHeight: { atLeast: 340 }, rowCantSplit: false, columnWidth: 1701 });
  change('Height', '500');
  expect(fireEvent.keyDown(button, { key: 'Enter' })).toBe(true);
  expect(fireEvent.keyDown(view.getByRole('button', { name: 'Cancel' }), { key: 'Enter' })).toBe(true);
  expect(onApply).not.toHaveBeenCalled();
  expect(fireEvent.keyDown(view.getByLabelText('Height'), { key: 'Enter' })).toBe(false);
  expect(onApply.mock.calls).toEqual([[{}, { rows: { height: { atLeast: 500 } } }]]);
});

test('sizes that differ among the selected cells start empty, and any of them can be set for all', () => {
  const { view, onApply, button, change } = open({});
  const splits = view.getByLabelText('Allow row to break across pages') as HTMLInputElement;
  const field = (label: string) => (view.getByLabelText(label) as HTMLInputElement).value;
  expect([field('Row height'), splits.indeterminate, field('Column width')]).toEqual(['', true, '']);
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{}, undefined]);
  change('Row height', 'auto');
  fireEvent.click(splits);
  change('Column width', '2500');
  expect([splits.checked, splits.indeterminate]).toEqual([true, false]);
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{}, { rows: { height: 'auto', cantSplit: false }, columns: { width: 2500 } }]);
});

test('only changed sizes are applied, and a new column width decides the table width', () => {
  const { view, onApply, button, change } = open({ rowHeight: { atLeast: 340 }, rowCantSplit: false, columnWidth: 1701 });
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{}, undefined]);
  change('Row height', 'exact');
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{}, { rows: { height: { exact: 340 } } }]);
  change('Row height', 'atLeast');
  fireEvent.click(view.getByLabelText('Allow row to break across pages'));
  change('Column width', '2268');
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{}, { rows: { cantSplit: true }, columns: { width: 2268 } }]);
});

test('a table width set back to what it was gives way to a new column width', () => {
  const { view, onApply, button, change } = open({ rowHeight: 'auto', rowCantSplit: false, columnWidth: 1701 });
  const width = view.container.querySelector<HTMLInputElement>('input[type="number"]')!;
  const type = (value: string) => fireEvent.change(width, { target: { value } });
  type('6000');
  type('5000');
  change('Column width', '2268');
  fireEvent.click(button);
  type('6000');
  fireEvent.click(button);
  expect(onApply.mock.calls).toEqual([[{}, { columns: { width: 2268 } }], [{ width: 6000, widthType: 'dxa' }, { columns: { width: 2268 } }]]);
});

test('an automatic row starts a minimum from the height that keeps it as it is, and an exact one from the shown height', () => {
  const { view, onApply, button, change } = open({ rowHeight: 'auto', shownRowHeight: 826, keptRowHeight: 426 });
  const height = () => (view.getByLabelText('Height') as HTMLInputElement).value;
  change('Row height', 'atLeast');
  expect(height()).toBe('426');
  change('Row height', 'exact');
  expect(height()).toBe('826');
  change('Row height', 'atLeast');
  fireEvent.click(button);
  expect(onApply.mock.calls).toEqual([[{}, { rows: { height: { atLeast: 426 } } }]]);
  change('Height', '500');
  change('Row height', 'exact');
  expect(height()).toBe('500');
});

test('an automatic row starts from the height it is shown at, and sizes out of range are refused', () => {
  const { view, onApply, button, change } = open({ rowHeight: 'auto', shownRowHeight: 415, columnWidth: 1701 });
  expect(view.queryByLabelText('Height')).toBeNull();
  change('Row height', 'atLeast');
  expect((view.getByLabelText('Height') as HTMLInputElement).value).toBe('415');
  for (const [label, bad, good] of [['Height', '14', '500'], ['Height', '', '500'], ['Column width', '299', '1701']] as const) {
    change(label, bad);
    expect(button.disabled).toBe(true);
    fireEvent.keyDown(view.getByLabelText(label), { key: 'Enter' });
    change(label, good);
  }
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.click(button);
  expect(onApply.mock.calls).toEqual([[{}, { rows: { height: { atLeast: 500 } } }]]);
});

test('only the entered cell margins are applied, with the table settings and sizes changed beside them', () => {
  const { view, onApply, button, change } = open({ rowHeight: { atLeast: 340 }, rowCantSplit: false, columnWidth: 1701, cellMargins: { top: 0, left: 108 } });
  const field = (label: string) => view.getByLabelText(label) as HTMLInputElement;
  expect(['Top', 'Bottom', 'Left', 'Right'].map((label) => field(label).value)).toEqual(['0', '', '108', '']);
  change('Left', '200');
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{}, { cells: { margins: { left: 200 } } }]);
  fireEvent.change(view.getByDisplayValue('Center'), { target: { value: 'right' } });
  change('Height', '500');
  change('Column width', '2268');
  fireEvent.click(button);
  expect(onApply.mock.lastCall).toEqual([{ justification: 'right' },
    { rows: { height: { atLeast: 500 } }, columns: { width: 2268 }, cells: { margins: { left: 200 } } }]);
});

test('a margin that is negative, too large or emptied is refused and the dialog stays open', () => {
  const onApply = mock((..._args: unknown[]) => {});
  const onClose = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={table} currentSizes={{ cellMargins: { top: 0, left: 108 } }} onApply={onApply} onClose={onClose} />);
  const field = (label: string) => view.getByLabelText(label) as HTMLInputElement;
  const change = (label: string, value: string) => fireEvent.change(field(label), { target: { value } });
  change('Top', '20');
  for (const value of ['-5', '-0.4', '31681', '']) {
    change('Left', value);
    expect(view.getByRole('alert').textContent).toBe('Enter cell margins from 0 to 31680 twips.');
    expect(field('Left').getAttribute('aria-invalid')).toBe('true');
    expect(field('Top').getAttribute('aria-invalid')).toBe('false');
    fireEvent.click(view.getByText('Apply'));
    fireEvent.keyDown(field('Left'), { key: 'Enter' });
  }
  expect(onApply).not.toHaveBeenCalled();
  expect(onClose).not.toHaveBeenCalled();
  change('Left', '31680');
  change('Bottom', '5');
  change('Bottom', '');
  expect(view.queryByRole('alert')).toBeNull();
  fireEvent.click(view.getByText('Apply'));
  expect(onApply.mock.calls).toEqual([[{}, { cells: { margins: { top: 20, left: 31680 } } }]]);
  expect(onClose).toHaveBeenCalledTimes(1);
});

test('an entered margin that equals the one of the current cell is applied to the others', () => {
  const { onApply, button, change } = open({ cellMargins: { top: 0 } });
  change('Top', '5');
  change('Top', '0');
  fireEvent.click(button);
  expect(onApply.mock.calls).toEqual([[{}, { cells: { margins: { top: 0 } } }]]);
});

test('without reported cell margins the dialog shows no margin fields', () => {
  const { view } = open({ rowHeight: 'auto' });
  expect(view.queryByLabelText('Left')).toBeNull();
});
