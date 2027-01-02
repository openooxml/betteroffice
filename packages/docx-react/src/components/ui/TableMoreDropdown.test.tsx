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

test('shows and changes the text direction of the cell', () => {
  const onAction = mock(() => {});
  const names = ['Horizontal', 'Top to bottom', 'Bottom to top'];
  const pressed = (cellTextDirection?: string) => {
    const view = render(<TableMoreDropdown onAction={onAction} tableContext={{ isInTable: true, cellTextDirection }} />);
    fireEvent.click(view.getByTestId('toolbar-table-more'));
    const result = names.filter((name) => view.getByRole('button', { name }).getAttribute('aria-pressed') === 'true');
    cleanup();
    return result;
  };
  expect(pressed()).toEqual(['Horizontal']);
  expect(pressed('lrTb')).toEqual(['Horizontal']);
  expect(pressed('tbRl')).toEqual(['Top to bottom']);
  expect(pressed('btLr')).toEqual(['Bottom to top']);
  expect(pressed('tbRlV')).toEqual([]);

  const view = render(<TableMoreDropdown onAction={onAction} tableContext={{ isInTable: true }}
    actionState={(action) => ({ enabled: typeof action !== 'object' || action.type !== 'cellTextDirection' || action.direction !== 'btLr' })} />);
  const open = () => fireEvent.click(view.getByTestId('toolbar-table-more'));
  open();
  expect((view.getByRole('button', { name: 'Bottom to top' }) as HTMLButtonElement).disabled).toBe(true);
  fireEvent.click(view.getByRole('button', { name: 'Top to bottom' }));
  expect(onAction).toHaveBeenLastCalledWith({ type: 'cellTextDirection', direction: 'tbRl' });
  open();
  fireEvent.click(view.getByRole('button', { name: 'Horizontal' }));
  expect(onAction).toHaveBeenLastCalledWith({ type: 'cellTextDirection', direction: null });
});
