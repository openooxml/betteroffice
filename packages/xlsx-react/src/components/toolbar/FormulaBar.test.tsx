import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import type { CellAddr } from '@betteroffice/xlsx';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

const { cleanup, fireEvent, render } = await import('@testing-library/react');
const { FormulaBar, FormulaBarContext } = await import('./FormulaBar');

afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test.each([
  ['b4', { row: 3, col: 1 }],
  [' $AA$10 ', { row: 9, col: 26 }],
  ['XFD1048576', { row: 1_048_575, col: 16_383 }],
  ['XFE1', null],
  ['A1048577', null],
  ['A0', null],
  ['AAAA1', null],
  ['Data!A1', null],
  ['A1:B2', null],
  ['Total', null],
  ['', null],
] as const)('the name box goes to a cell address and ignores everything else: %p', (typed, cell) => {
  const onNavigate = mock((_cell: CellAddr) => {});
  const ignore = () => {};
  const { getByTestId } = render(
    <FormulaBarContext.Provider value={{ a1: 'C7', value: '', disabled: false, readOnly: false, inputRef: null, onNavigate,
      onChange: ignore, onCommit: ignore, onCancel: ignore, onBlur: ignore, onCompositionStart: ignore, onCompositionEnd: ignore }}>
      <FormulaBar />
    </FormulaBarContext.Provider>,
  );
  const box = getByTestId('xlsx-name-box') as HTMLInputElement;
  fireEvent.change(box, { target: { value: typed } });
  fireEvent.keyDown(box, { key: 'Enter' });
  expect(onNavigate.mock.calls).toEqual(cell ? [[cell]] : []);
  expect(box.value).toBe('C7');
});
