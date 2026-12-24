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
  fireEvent.change(field('Top'), { target: { value: '' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ cellMargins: { left: 200 } });
  fireEvent.change(view.getByDisplayValue('Center'), { target: { value: 'right' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ ...table, justification: 'right', cellMargins: { left: 200 } });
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
