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
  expect(onApply).not.toHaveBeenCalled();
  change('Indent from left', '-120.4');
  change('Title', '');
  change('Description', 'By month');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ indent: -120, caption: null, description: 'By month' });
  change('Indent from left', '-31680');
  change('Title', 'Orders');
  change('Description', '');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ indent: -31680 });
  fireEvent.change(view.getByDisplayValue('Left'), { target: { value: 'center' } });
  expect(field('Indent from left').disabled).toBe(true);
  change('Description', 'By month');
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenLastCalledWith({ justification: 'center', description: 'By month' });
});

test('refuses an indent out of range and stays open', () => {
  const onApply = mock(() => {});
  const onClose = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...table, ...details }} onApply={onApply} onClose={onClose} />);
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
  expect(onApply).toHaveBeenCalledWith({ indent: 31680, caption: 'Sales' });
  expect(onClose).toHaveBeenCalledTimes(1);
});

test('shows no indent, title or description where the editor does not report them', () => {
  const onApply = mock(() => {});
  const currentProps = { ...table, indent: { value: 300, type: 'dxa' } };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  expect(view.queryByLabelText('Indent from left')).toBeNull();
  expect(view.queryByLabelText('Title')).toBeNull();
  fireEvent.change(view.getByDisplayValue('5000'), { target: { value: '2500' } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ width: 2500, widthType: 'pct' });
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

test('a description keeps its line breaks and Enter adds one', () => {
  const onApply = mock(() => {});
  const currentProps = { ...table, ...details, description: 'By month\nand region' };
  const view = render(<TablePropertiesDialog isOpen currentProps={currentProps} onApply={onApply} onClose={() => {}} />);
  const description = view.getByLabelText('Description') as HTMLTextAreaElement;
  expect(description.value).toBe('By month\nand region');
  fireEvent.keyDown(description, { key: 'Enter' });
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.change(description, { target: { value: `${description.value}s` } });
  fireEvent.click(view.getByText('Apply'));
  expect(onApply).toHaveBeenCalledWith({ description: 'By month\nand regions' });
});

test('Enter that confirms composed text keeps the dialog open', () => {
  const onApply = mock(() => {});
  const view = render(<TablePropertiesDialog isOpen currentProps={{ ...table, ...details }} onApply={onApply} onClose={() => {}} />);
  fireEvent.change(view.getByLabelText('Title'), { target: { value: 'Sales' } });
  fireEvent.keyDown(view.getByLabelText('Title'), { key: 'Enter', isComposing: true });
  expect(onApply).not.toHaveBeenCalled();
  fireEvent.keyDown(view.getByLabelText('Title'), { key: 'Enter' });
  expect(onApply).toHaveBeenCalledTimes(1);
});
