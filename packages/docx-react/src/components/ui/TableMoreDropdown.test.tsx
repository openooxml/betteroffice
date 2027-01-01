import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { TableMoreDropdown } from './TableMoreDropdown';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('shows and changes the vertical alignment and wrapping of the cell', () => {
  const onAction = mock(() => {});
  const view = render(<TableMoreDropdown onAction={onAction}
    tableContext={{ isInTable: true, cellNoWrap: true, cellVerticalAlign: 'center' }} />);
  const open = () => fireEvent.click(view.getByTestId('toolbar-table-more'));
  open();
  expect(['Top', 'Middle', 'Bottom'].map((name) => view.getByRole('button', { name }).getAttribute('aria-pressed')))
    .toEqual(['false', 'true', 'false']);
  fireEvent.click(view.getByRole('button', { name: 'Bottom' }));
  expect(onAction).toHaveBeenLastCalledWith({ type: 'cellVerticalAlign', align: 'bottom' });
  open();
  const noWrap = view.getByRole('menuitemcheckbox', { name: 'Toggle no-wrap' });
  expect(noWrap.getAttribute('aria-checked')).toBe('true');
  fireEvent.click(noWrap);
  expect(onAction).toHaveBeenLastCalledWith({ type: 'toggleNoWrap' });
});
