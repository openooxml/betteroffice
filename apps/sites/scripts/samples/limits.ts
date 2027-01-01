import type { XlsxCellRead } from '@betteroffice/xlsx';
import { openXlsx, readCell } from './check-xlsx.ts';
import { buildWorkbook, type Cell } from './xlsx-parts.ts';

const numbers = {
  A1: 1, B1: 2, D1: 5, G1: 1, H1: 1, I1: 1, K1: 3, N1: 2,
  A2: 3, B2: 4, D2: 7, K2: 1, N2: 2,
  K3: 2, N3: 5,
};
const cells: Record<string, Cell> = {
  ...Object.fromEntries(Object.entries(numbers).map(([address, value]) => [address, { value }])),
  P1: { formula: 'DATE(2006,1,2)' },
};

const book = await openXlsx(buildWorkbook({ title: 'Limits', sheets: [{ name: 'Data', cells }] }));
const text = ({ value }: XlsxCellRead): string => (value.kind === 'empty' ? 'empty' : `${value.kind} ${value.value}`);
const typed = (formula: string): [cell: string, below: string] => {
  book.editCell(0, 9, 11, formula);
  return [text(readCell(book, 0, 'L10')), text(readCell(book, 0, 'L11'))];
};
const firstOnly = (formula: string, first: number): boolean => typed(formula).join() === `number ${first},empty`;
const wrongNumber = (formula: string, right: number): boolean => {
  const [cell] = typed(formula);
  return cell.startsWith('number ') && cell !== `number ${right}`;
};
const gives = (formula: string, expected: string): boolean => typed(formula)[0] === expected;
const january = 'DATE(2006,1,1),DATE(2006,1,31),1';

const limits = {
  'SORT typed into a cell shows only the first value': firstOnly('=SORT(K1:K3)', 1),
  'FILTER typed into a cell shows only the first value': firstOnly('=FILTER(K1:K3,K1:K3<3)', 1),
  'UNIQUE typed into a cell shows only the first value': firstOnly('=UNIQUE(N1:N3)', 2),
  'MMULT with a list alone in a cell is right': gives('=MMULT({1,2;3,4},{1;1})', 'number 3'),
  'MMULT with a list inside a larger formula shows a wrong number': wrongNumber('=ROUND(MMULT({1,2;3,4},{1;1}),0)', 3),
  'MMULT with cell ranges is right': gives('=MMULT(A1:B1,D1:D2)', 'number 19') && gives('=ROUND(MMULT(A1:B1,D1:D2),0)', 'number 19'),
  'SERIESSUM with a list alone in a cell is right': gives('=SERIESSUM(0.5,0,2,{1,1,1})', 'number 1.3125'),
  'SERIESSUM with a list inside a larger formula shows a wrong number': wrongNumber('=ROUND(SERIESSUM(0.5,0,2,{1,1,1}),2)', 1.31),
  'SERIESSUM with cell ranges is right': gives('=SERIESSUM(2,0,1,G1:I1)', 'number 7') && gives('=ROUND(SERIESSUM(2,0,1,G1:I1),0)', 'number 7'),
  'INDEX with a list alone in a cell is right': gives('=INDEX({1,2;3,4},2,2)', 'number 4'),
  'INDEX with a list inside a larger formula shows an error': gives('=INDEX({1,2;3,4},2,2)*2', 'error #VALUE!'),
  'INDEX with cell ranges is right': gives('=INDEX(A1:B2,2,2)', 'number 4') && gives('=INDEX(A1:B2,2,2)*2', 'number 8'),
  'VLOOKUP with a list shows an error': gives('=VLOOKUP(3,{1,2;3,4},2,FALSE)', 'error #VALUE!'),
  'VLOOKUP with cell ranges is right': gives('=VLOOKUP(3,A1:B2,2,FALSE)', 'number 4'),
  'TEXTJOIN with a list shows only the first value': gives('=TEXTJOIN(",",TRUE,{1,2,3})', 'text 1'),
  'TEXTJOIN with cell ranges is right': gives('=TEXTJOIN(",",TRUE,A1:B1)', 'text 1,2'),
  'NETWORKDAYS.INTL with a holiday as text shows an error': gives(`=NETWORKDAYS.INTL(${january},{"2006/1/2"})`, 'error #VALUE!'),
  'NETWORKDAYS.INTL with the holiday in a cell is right': gives(`=NETWORKDAYS.INTL(${january},P1)`, 'number 21'),
};
const outdated = Object.entries(limits).filter(([, holds]) => !holds).map(([sentence]) => sentence);
book.dispose();

const total = Object.keys(limits).length;
console.log(`checks behind the advice on /formulas: ${total - outdated.length} of ${total} still true`);
if (outdated.length) {
  console.error('No longer true, change the page:', outdated);
  process.exit(1);
}
