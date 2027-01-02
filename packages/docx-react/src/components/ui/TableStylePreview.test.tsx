import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, test } from 'bun:test';
import type { DocxTableStyleOption } from '@betteroffice/docx/yrs';
import type { DocxTableLook } from '../../commands/types';
import { TableStylePreview } from './TableStylePreview';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const line = (color: string) => ({ style: 'single' as const, size: 4, color });
const regions: DocxTableStyleOption['regions'] = {
  wholeTable: { borders: { top: line('111111'), left: line('111111'), bottom: line('111111'), right: line('111111'), insideH: line('222222'), insideV: line('222222') } },
  band1Horz: { fill: 'DDDDDD' }, band1Vert: { fill: 'EEEEEE' }, firstCol: { fill: '00FF00' },
  firstRow: { fill: '4472C4', color: 'FFFFFF', bold: true, borders: { insideV: null } }, nwCell: { fill: 'FF0000' },
};
const plain: DocxTableLook = { firstRow: false, lastRow: false, firstColumn: false, lastColumn: false, noHBand: true, noVBand: true };

/** The fill of each cell by row, and the lines drawn at each position. */
function draw(look: DocxTableLook) {
  const { container } = render(<TableStylePreview regions={regions} look={look} />);
  const numbers = (element: Element, names: string[]) => names.map((name) => Number(element.getAttribute(name)));
  const cells = [...container.querySelectorAll('rect[x]')].map((rect) => ({ at: numbers(rect, ['x', 'y']), fill: rect.getAttribute('fill') }));
  const xs = [1, 16, 31, 46, 61], ys = [1, 10, 19, 28, 37];
  const fills = ys.map((y) => xs.map((x) => cells.find(({ at }) => at[0] === x && at[1] === y)?.fill?.slice(1) ?? '').join(' ').trim());
  const strokes = (d: string) => [...container.querySelectorAll('path')].filter((path) => path.getAttribute('d') === d).map((path) => path.getAttribute('stroke'));
  return { fills, strokes, svg: container.querySelector('svg')! };
}

test('previews only the regions that the style options of the table turn on', () => {
  expect(draw(plain).fills).toEqual(['', '', '', '', '']);
  expect(draw({ ...plain, firstRow: true }).fills).toEqual([Array(5).fill('4472C4').join(' '), '', '', '', '']);
  const all = draw({ ...plain, firstRow: true, firstColumn: true, noHBand: false });
  const band = `00FF00 ${Array(4).fill('DDDDDD').join(' ')}`;
  expect(all.fills).toEqual([`FF0000 ${Array(4).fill('4472C4').join(' ')}`, band, '00FF00', band, '00FF00']);
  expect(draw({ ...plain, noVBand: false }).fills[4]).toBe('EEEEEE  EEEEEE  EEEEEE');
  expect(draw({ ...plain, noHBand: false, noVBand: false }).fills[0]).toBe('EEEEEE DDDDDD EEEEEE DDDDDD EEEEEE');
  expect(all.svg.getAttribute('aria-hidden')).toBe('true');
});

test('a border that a region removes is not drawn', () => {
  const between = 'M16 1v9', below = 'M16 10v9', edge = 'M1 1h15';
  const off = draw(plain);
  expect([off.strokes(between), off.strokes(below), off.strokes(edge)]).toEqual([['#222222', '#222222'], ['#222222', '#222222'], ['#111111']]);
  cleanup();
  const header = draw({ ...plain, firstRow: true });
  expect([header.strokes(between), header.strokes(below)]).toEqual([[], ['#222222', '#222222']]);
});
