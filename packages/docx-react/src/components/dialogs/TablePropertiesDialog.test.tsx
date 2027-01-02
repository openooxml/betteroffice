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
  expect(onApply.mock.calls).toEqual([[{ justification: 'center' }, undefined],
    [{ width: null, widthType: 'auto', justification: 'center' }, undefined]]);
});

test('applies a width typed with a decimal as a whole one', () => {
  const { view, onApply, button } = open();
  fireEvent.change(view.getByDisplayValue('5000'), { target: { value: '719.999' } });
  fireEvent.click(button);
  expect(onApply.mock.calls).toEqual([[{ width: 720, widthType: 'dxa' }, undefined]]);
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
  expect(onApply).not.toHaveBeenCalled();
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
  expect(onApply).not.toHaveBeenCalled();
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

const styled = { width: 5000, widthType: 'pct', justification: 'left' };
const details = { indent: 0, caption: 'Orders', description: '' };

test('applies only the changed indent, title and description', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...styled, ...details }} onApply={onApply} onClose={() => {}} />);
  const field = (name: string) => view.getByLabelText(name) as HTMLInputElement;
  const change = (name: string, value: string) => fireEvent.change(field(name), { target: { value } });
  expect(['Indent from left', 'Title', 'Description'].map((name) => field(name).value)).toEqual(['0', 'Orders', '']);
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).not.toHaveBeenCalled();
  change('Indent from left', '-120.4');
  change('Title', '');
  change('Description', 'By month');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ indent: -120, caption: null, description: 'By month' }, undefined);
  change('Indent from left', '-31680');
  change('Title', 'Orders');
  change('Description', '');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ indent: -31680 }, undefined);
  fireEvent.change(view.getByDisplayValue('Left'), { target: { value: 'center' } });
  expect(field('Indent from left').disabled).toBe(true);
  change('Description', 'By month');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ justification: 'center', description: 'By month' }, undefined);
});

test('refuses an indent out of range and stays open', () => {
  const onApply = mock(() => {});
  const onClose = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...styled, ...details }} onApply={onApply} onClose={onClose} />);
  const indent = view.getByLabelText('Indent from left') as HTMLInputElement;
  fireEvent.change(view.getByLabelText('Title'), { target: { value: 'Sales' } });
  for (const value of ['99999', '31681', '-31681', '31680.4']) {
    fireEvent.change(indent, { target: { value } });
    expect(view.getByRole('alert').textContent).toBe('Enter an indent from -31680 to 31680 twips.');
    expect(indent.getAttribute('aria-invalid')).toBe('true');
    expect((view.getByText('Apply') as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(view.getByText('Apply'));
    fireEvent.keyDown(indent, { key: 'Enter' });
  }
  expect(onApply).not.toHaveBeenCalled();
  expect(onClose).not.toHaveBeenCalled();
  fireEvent.change(view.getByDisplayValue('Left'), { target: { value: 'right' } });
  expect(view.queryByRole('alert')).toBeNull();
  fireEvent.change(view.getByDisplayValue('Right'), { target: { value: 'left' } });
  fireEvent.change(indent, { target: { value: '31680' } });
  expect(view.queryByRole('alert')).toBeNull();
  expect(indent.getAttribute('aria-invalid')).toBe('false');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ justification: 'left', indent: 31680, caption: 'Sales' }, undefined);
  expect(onClose).toHaveBeenCalledTimes(1);
});

test('text starts to wrap around a table where it stands', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...styled, ...details, indent: 300, floating: null }} onApply={onApply} onClose={() => {}} />);
  const field = (name: string) => view.getByLabelText(name) as HTMLInputElement;
  const change = (name: string, value: string) => fireEvent.change(field(name), { target: { value } });
  expect(view.queryByText('Horizontal')).toBeNull();
  change('Text wrapping', 'around');
  expect(view.getByText('Horizontal')).toBeTruthy();
  expect(field('Indent from left').disabled).toBe(true);
  change('Text wrapping', 'none');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).not.toHaveBeenCalled();
  const position = { horzAnchor: 'text', vertAnchor: 'text', tblpY: 0, leftFromText: 180, rightFromText: 180 };
  change('Text wrapping', 'around');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ floating: { ...position, tblpX: 300 } }, undefined);
  change('Text wrapping', 'none');
  fireEvent.change(view.getByDisplayValue('Left'), { target: { value: 'right' } });
  change('Text wrapping', 'around');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ justification: 'right', floating: { ...position, tblpXSpec: 'right' } }, undefined);
});

test('moves a floating table and keeps the rest of its position', () => {
  const onApply = mock(() => {});
  const floating = { horzAnchor: 'page', vertAnchor: 'text', tblpXSpec: 'center', tblpY: 200, tblpYSpec: 'inline', leftFromText: 141 } as const;
  const opened = () => {
    cleanup();
    const view = render(<TablePropertiesDialog isOpen currentProps={{ ...styled, ...details, floating }} onApply={onApply} onClose={() => {}} />);
    return {
      view,
      change: (name: string, value: string, index = 0) => fireEvent.change(view.getAllByLabelText(name)[index]!, { target: { value } }),
      apply: () => fireEvent.click(view.getByText('Apply')),
    };
  };
  let { view, change, apply } = opened();
  expect(view.getAllByLabelText('Position').map((select) => (select as HTMLSelectElement).value)).toEqual(['center', '']);
  for (const text of ['200', '']) {
    change('Offset', text);
    apply();
  }
  expect(view.getByRole('alert').textContent).toContain('from -31680 to 31680 twips');
  expect(onApply).not.toHaveBeenCalled();
  change('Offset', '-90.4');
  change('Bottom', '57');
  apply();
  const { tblpYSpec: _inline, ...measured } = floating;
  expect(onApply).toHaveBeenLastCalledWith({ floating: { ...measured, tblpY: -90, bottomFromText: 57 } }, undefined);

  ({ view, change, apply } = opened());
  change('Position', '');
  change('Position', 'bottom', 1);
  expect((view.getAllByLabelText('Relative to')[1] as HTMLSelectElement).value).toBe('margin');
  apply();
  expect(onApply).toHaveBeenLastCalledWith({ floating: { horzAnchor: 'page', vertAnchor: 'margin', tblpX: 0, tblpYSpec: 'bottom', leftFromText: 141 } }, undefined);

  ({ change, apply } = opened());
  change('Text wrapping', 'none');
  apply();
  expect(onApply).toHaveBeenLastCalledWith({ floating: null }, undefined);
});

test('shows no indent, title or description where the editor does not report them', () => {
  const onApply = mock(() => {});
  const currentProps = { ...styled, indent: { value: 300, type: 'dxa' } };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  expect(view.queryByLabelText('Indent from left')).toBeNull();
  expect(view.queryByLabelText('Text wrapping')).toBeNull();
  expect(view.queryByLabelText('Title')).toBeNull();
  fireEvent.change(view.getByDisplayValue('5000'), { target: { value: '2500' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ width: 2500, widthType: 'pct' }, undefined);
});

test('Apply without a change closes the dialog and sets nothing', () => {
  const onApply = mock(() => {});
  const onClose = mock(() => {});
  const currentProps = { width: null, widthType: 'auto', justification: null, ...details };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={onClose} />);
  fireEvent.change(view.getByLabelText('Indent from left'), { target: { value: '' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).not.toHaveBeenCalled();
  expect(onClose).toHaveBeenCalledTimes(1);
});

test('an indent, cell margins and row and column sizes are applied together, and any out of range holds back all', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...styled, ...details }}
    currentSizes={{ rowHeight: 'auto', rowCantSplit: false, columnWidth: 1701, cellMargins: { left: 108 } }} onApply={onApply} onClose={() => {}} />);
  const change = (label: string, value: string) => fireEvent.change(view.getByLabelText(label), { target: { value } });
  change('Indent from left', '300');
  change('Column width', '2268');
  change('Left', '200');
  for (const [label, bad, good] of [['Indent from left', '31681', '300'], ['Column width', '299', '2268'], ['Left', '-5', '200']] as const) {
    change(label, bad);
    fireEvent.click(view.getByText('Apply'));
    change(label, good);
  }
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ indent: 300 }, { columns: { width: 2268 }, cells: { margins: { left: 200 } } });
});

test('a description keeps its line breaks and Enter adds one', () => {
  const onApply = mock(() => {});
  const currentProps = { ...styled, ...details, description: 'By month\nand region' };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  const description = view.getByLabelText('Description') as HTMLTextAreaElement;
  expect(description.value).toBe('By month\nand region');
  fireEvent.keyDown(description, { key: 'Enter' });
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.change(description, { target: { value: `${description.value}s` } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ description: 'By month\nand regions' }, undefined);
});

test('Enter that confirms composed text keeps the dialog open', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...styled, ...details }} onApply={onApply} onClose={() => {}} />);
  fireEvent.change(view.getByLabelText('Title'), { target: { value: 'Sales' } });
  fireEvent.keyDown(view.getByLabelText('Title'), { key: 'Enter', isComposing: true });
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.keyDown(view.getByLabelText('Title'), { key: 'Enter' });
  expect(onApply).toHaveBeenCalledTimes(1);
});

test('a title or description typed back to what the field showed sets nothing', () => {
  const onApply = mock(() => {});
  const currentProps = { ...styled, ...details, caption: 'Orders\nand sales', description: 'By month\r\nand region' };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  for (const [name, text] of [['Title', 'Ordersand sales'], ['Description', 'By month\nand region']] as const) {
    const field = view.getByLabelText(name) as HTMLInputElement;
    expect(field.value).toBe(text);
    fireEvent.change(field, { target: { value: `${text}s` } });
    fireEvent.change(field, { target: { value: text } });
  }
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).not.toHaveBeenCalled();
});
