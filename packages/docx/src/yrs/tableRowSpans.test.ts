import { expect, test } from 'bun:test';
import type { Table } from '../types/document';
import { seededCellIndices } from './tableRowSpans';

const paragraph = (...content: object[]) => ({ type: 'paragraph', content });
const run = (content: object) => ({ type: 'run', content: [content] });

test.each([
  ['empty paragraphs', false, [paragraph(), paragraph()]],
  ['text', true, [paragraph(run({ type: 'text', text: 'x' }))]],
  ['a symbol', true, [paragraph(run({ type: 'symbol', font: 'Wingdings', char: 'F0FC' }))]],
  ['a bookmark', true, [paragraph({ type: 'bookmarkStart', id: 1, name: 'total' })]],
  ['a nested table', true, [{ type: 'table', rows: [] }, paragraph()]],
  ['an inserted paragraph mark', true, [{ ...paragraph(), pPrIns: { id: 1, author: 'Ann' } }]],
  ['a deleted paragraph mark', true, [{ ...paragraph(), pPrDel: { id: 1, author: 'Ann' } }]],
  ['a tracked paragraph format', true, [{ ...paragraph(), propertyChanges: [{ type: 'paragraphPropertyChange', info: { id: 1, author: 'Ann' } }] }]],
])('a row that merges cover whole and that holds %s keeps its own cell: %p', (_, kept, content) => {
  const row = (vMerge: string, blocks: object[]) => ({
    type: 'tableRow', cells: [{ type: 'tableCell', formatting: { vMerge }, content: blocks }],
  });
  const table = { type: 'table', rows: [row('restart', [paragraph()]), row('continue', content)] } as unknown as Table;
  expect(seededCellIndices(table)).toEqual([[0], kept ? [0] : []]);
});

test.each([
  ['a tracked insertion', { structuralChange: { type: 'tableCellInsertion', info: { id: 1, author: 'Ann' } } }],
  ['a tracked property change', { propertyChanges: [{ type: 'tableCellPropertyChange', info: { id: 1, author: 'Ann' } }] }],
])('a blank cell of a row that merges cover whole stays when it carries %s', (_, change) => {
  const row = (vMerge: string, extra = {}) => ({
    type: 'tableRow', cells: [{ type: 'tableCell', formatting: { vMerge }, content: [paragraph()], ...extra }],
  });
  const table = { type: 'table', rows: [row('restart'), row('continue', change)] } as unknown as Table;
  expect(seededCellIndices(table)).toEqual([[0], [0]]);
});

test.each([
  ['a wider cell than the merge above', [{ vMerge: 'restart' }, {}], [{ vMerge: 'continue', gridSpan: 2 }], {}],
  ['a column left out after it', [{ vMerge: 'restart' }, {}], [{ vMerge: 'continue' }], { gridAfter: 1 }],
  ['a column left out before it', [{}, { vMerge: 'restart' }], [{ vMerge: 'continue' }], { gridBefore: 1 }],
])('a blank continuation row with %s keeps its own cell', (_, first, second, formatting) => {
  const cells = (formats: object[]) => formats.map((format) => ({ type: 'tableCell', formatting: format, content: [paragraph()] }));
  const table = { type: 'table', rows: [{ type: 'tableRow', cells: cells(first) }, { type: 'tableRow', formatting, cells: cells(second) }] } as unknown as Table;
  expect(seededCellIndices(table)).toEqual([[0, 1], [0]]);
});

test('merges that cover a whole row join it only when they start and end together', () => {
  const kept = (...rows: (string | undefined)[][]) => seededCellIndices({ type: 'table', rows: rows.map((cells) => ({
    type: 'tableRow', cells: cells.map((vMerge) => ({ type: 'tableCell', formatting: { vMerge }, content: [paragraph()] })),
  })) } as unknown as Table);
  const [first, on, alone] = ['restart', 'continue', undefined];
  expect(kept([first, first], [on, on], [on, on], [alone, alone])).toEqual([[0, 1], [], [], [0, 1]]);
  expect(kept([first, first], [on, on], [on, alone], [on, alone])).toEqual([[0, 1], [], [0, 1], [0, 1]]);
  expect(kept([first, alone], [on, first], [on, on])).toEqual([[0, 1], [1], [0, 1]]);
});

test('a row that merges cover whole joins only a row with the same tracked insertion or deletion', () => {
  const kept = (...ids: (number | undefined)[]) => seededCellIndices({ type: 'table', rows: ids.map((id, index) => ({
    type: 'tableRow', cells: [{ type: 'tableCell', formatting: { vMerge: index ? 'continue' : 'restart' }, content: [paragraph()] }],
    ...(id === undefined ? {} : { structuralChange: { type: 'tableRowDeletion', info: { id, author: 'Ann' } } }),
  })) } as unknown as Table);
  expect(kept(1, 1)).toEqual([[0], []]);
  expect(kept(1, 2)).toEqual([[0], [0]]);
  expect(kept(1, undefined)).toEqual([[0], [0]]);
  expect(kept(undefined, 1)).toEqual([[0], [0]]);
});

test('a row that merges cover whole joins only a cell with the same borders and shading', () => {
  const kept = (...looks: object[]) => seededCellIndices({ type: 'table', rows: looks.map((look, index) => ({
    type: 'tableRow', cells: [{ type: 'tableCell', formatting: { ...look, vMerge: index ? 'continue' : 'restart' }, content: [paragraph()] }],
  })) } as unknown as Table);
  const [line, fill] = [{ borders: { bottom: { style: 'single', size: 8 } } }, { shading: { fill: { rgb: '00FF00' } } }];
  for (const look of [line, fill]) {
    expect(kept(look, look)).toEqual([[0], []]);
    expect(kept({}, look)).toEqual([[0], [0]]);
    expect(kept(look, {})).toEqual([[0], [0]]);
  }
  expect(kept({}, { verticalAlign: 'center' })).toEqual([[0], []]);
});
