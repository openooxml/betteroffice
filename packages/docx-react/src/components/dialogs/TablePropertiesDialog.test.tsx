import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { TablePropertiesDialog } from './TablePropertiesDialog';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const table = { width: 5000, widthType: 'pct', justification: 'left' };
const details = { indent: 0, caption: 'Orders', description: '' };

test('applies only the changed indent, title and description', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...table, ...details }} onApply={onApply} onClose={() => {}} />);
  const field = (name: string) => view.getByLabelText(name) as HTMLInputElement;
  const change = (name: string, value: string) => fireEvent.change(field(name), { target: { value } });
  expect(['Indent from left', 'Title', 'Description'].map((name) => field(name).value)).toEqual(['0', 'Orders', '']);
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith(table);
  change('Indent from left', '-120.4');
  change('Title', '');
  change('Description', 'By month');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ indent: -120, caption: null, description: 'By month' });
  change('Indent from left', '99999');
  change('Title', 'Orders');
  change('Description', '');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ indent: 31680 });
  fireEvent.change(view.getByDisplayValue('Left'), { target: { value: 'center' } });
  expect(field('Indent from left').disabled).toBe(true);
  change('Description', 'By month');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ ...table, justification: 'center', description: 'By month' });
});

test('shows no indent, title or description where the editor does not report them', () => {
  const onApply = mock(() => {});
  const currentProps = { ...table, indent: { value: 300, type: 'dxa' } };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  expect(view.queryByLabelText('Indent from left')).toBeNull();
  expect(view.queryByLabelText('Title')).toBeNull();
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith(table);
});

test('Enter that confirms composed text keeps the dialog open', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...table, ...details }} onApply={onApply} onClose={() => {}} />);
  fireEvent.keyDown(view.getByLabelText('Title'), { key: 'Enter', isComposing: true });
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.keyDown(view.getByLabelText('Title'), { key: 'Enter' });
  expect(onApply).toHaveBeenCalledTimes(1);
});
