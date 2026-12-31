import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { TableBorderPicker } from './TableBorderPicker';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('offers the diagonals with their state and runs them', () => {
  const onAction = mock(() => {});
  const view = render(<TableBorderPicker onAction={onAction} diagonals={{ down: true, up: false }} />);
  const open = () => fireEvent.click(view.getByRole('button', { name: 'Border style' }));
  open();
  expect(view.getByTitle('Diagonal down border').getAttribute('aria-pressed')).toBe('true');
  expect(view.getByTitle('Diagonal up border').getAttribute('aria-pressed')).toBe('false');
  expect(view.getByTitle('All borders').hasAttribute('aria-pressed')).toBe(false);
  fireEvent.click(view.getByTitle('Diagonal up border'));
  expect(onAction).toHaveBeenLastCalledWith('borderDiagonalUp');
  open();
  fireEvent.click(view.getByTitle('Diagonal down border'));
  expect(onAction).toHaveBeenLastCalledWith('borderDiagonalDown');
});

test('leaves the diagonals out where the editor cannot change them', () => {
  const view = render(<TableBorderPicker onAction={() => {}} />);
  fireEvent.click(view.getByRole('button', { name: 'Border style' }));
  expect(view.getByTitle('All borders')).toBeTruthy();
  expect(view.queryByTitle('Diagonal down border')).toBeNull();
  expect(view.queryByTitle('Diagonal up border')).toBeNull();
});
