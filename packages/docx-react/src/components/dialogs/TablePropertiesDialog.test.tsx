import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { TablePropertiesDialog } from './TablePropertiesDialog';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const table = { width: 5000, widthType: 'pct', justification: 'center' };

test('applies only the changed cell margins and leaves the table alone', () => {
  const onApply = mock(() => {});
  const currentProps = { ...table, cellMargins: { top: 0, left: 108 } };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  const field = (name: string) => view.getByLabelText(name) as HTMLInputElement;
  expect(['Top', 'Bottom', 'Left', 'Right'].map((name) => field(name).value)).toEqual(['0', '', '108', '']);
  fireEvent.change(field('Left'), { target: { value: '200' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ cellMargins: { left: 200 } });
  fireEvent.change(view.getByDisplayValue('Center'), { target: { value: 'right' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ ...table, justification: 'right', cellMargins: { left: 200 } });
});

test('refuses a margin that is negative, too large or emptied and stays open', () => {
  const onApply = mock(() => {});
  const onClose = mock(() => {});
  const currentProps = { ...table, cellMargins: { top: 0, left: 108 } };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={onClose} />);
  const field = (name: string) => view.getByLabelText(name) as HTMLInputElement;
  const change = (name: string, value: string) => fireEvent.change(field(name), { target: { value } });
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
  expect(onApply).toHaveBeenCalledWith({ cellMargins: { top: 20, left: 31680 } });
  expect(onClose).toHaveBeenCalledTimes(1);
});

test('sends an entered margin that equals the one of the focused cell', () => {
  const onApply = mock(() => {});
  const currentProps = { ...table, cellMargins: { top: 0 } };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  const top = view.getByLabelText('Top');
  fireEvent.change(top, { target: { value: '5' } });
  fireEvent.change(top, { target: { value: '0' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ cellMargins: { top: 0 } });
});

test('shows no cell margins where the editor does not report them', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={table} onApply={onApply} onClose={() => {}} />);
  expect(view.queryByLabelText('Left')).toBeNull();
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith(table);
});
