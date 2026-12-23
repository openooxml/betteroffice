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
