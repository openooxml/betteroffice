import type { WorkbookHandle } from '@betteroffice/xlsx';
import { openXlsx, readCell } from './check-xlsx.ts';
import { engineVersion } from './compare.ts';
import { examples, type ExampleSpec } from './examples.ts';
import functions from './functions.json';
import { buildWorkbook, column, type Cell, type Value } from './xlsx-parts.ts';

const DATA = [
  ['Item', 'Region', 'Sales', 'Cost', 'Date', 'Cash flow'],
  ['Apples', 'North', 12, 7, 46027, -1000],
  ['Pears', 'South', 18, 11, 46058, 300],
  ['Plums', 'North', 25, 14, 46086, 420],
  ['Figs', 'West', 9, 4, 46117, 380],
  ['Dates', 'South', 31, 19, 46147, 250],
];

const dataSheet: Record<string, Cell> = {
  ...Object.fromEntries(
    DATA.flatMap((row, r) => row.map((value, c): [string, Cell] => [`${column(c)}${r + 1}`, { value }])),
  ),
  H1: { value: 'Region' },
  H2: { value: 'North' },
  H4: { value: 'Item' },
  H5: { value: 'Figs' },
  J1: { formula: '1' },
};

function run(book: WorkbookHandle, formula: string): { calculated: boolean; result: string } {
  book.editCell(0, 9, 11, `=${formula}`);
  const { value, displayText } = readCell(book, 0, 'L10');
  const unknown = Boolean(book.calculationStatus().unevaluatedCells?.length);
  return {
    calculated: !unknown && value.kind !== 'empty' && value.kind !== 'error' && displayText !== '',
    result: displayText || 'empty cell',
  };
}

export async function checkFunctions() {
  const book = await openXlsx(buildWorkbook({ title: 'Functions', sheets: [{ name: 'Data', cells: dataSheet }] }));
  const notCalculated: { name: string; result: string }[] = [];
  const results: Record<string, string> = {};
  const keep = (name: string, formula: string): boolean => {
    const { calculated, result } = run(book, formula);
    results[name] = `=${formula} -> ${result}`;
    if (!calculated) notCalculated.push({ name, result });
    return calculated;
  };
  const categories = Object.entries(functions.calls).map(([name, calls]) => ({
    name,
    functions: Object.entries(calls)
      .filter(([fn, formula]) => keep(fn, formula))
      .map(([fn]) => fn)
      .sort(),
  }));
  const surprises = Object.entries(functions.unknown).filter(([name, formula]) => keep(name, formula));
  book.dispose();
  if (surprises.length) throw new Error(`Now calculated, move to calls: ${surprises.map(([name]) => name)}`);
  return { categories, notCalculated: notCalculated.sort((a, b) => (a.name < b.name ? -1 : 1)), results };
}

export interface Example {
  function: string;
  task: string;
  formula: string;
  cells: Record<string, Value>;
  ours: string;
  documented: string;
  source: string;
  equal: boolean;
}

const IN_FILE: Record<string, string> = {
  FILTER: '_xlfn._xlws.FILTER',
  SORT: '_xlfn._xlws.SORT',
  UNIQUE: '_xlfn.UNIQUE',
};

function input(value: Value): Cell {
  const date = typeof value === 'string' && value.match(/^(\d+)\/(\d+)\/(\d{4})$/);
  if (!date) return { value };
  return { value: Date.UTC(Number(date[3]), Number(date[1]) - 1, Number(date[2])) / 86400000 + 25569, style: 'date' };
}

async function checkExample(spec: ExampleSpec): Promise<Example> {
  const [rows, columns] = spec.spill ?? [1, 1];
  const target = (row: number, col: number): string => `${column(11 + col)}${30 + row}`;
  const cells = Object.fromEntries(Object.entries(spec.cells).map(([address, value]) => [address, input(value)]));
  const results = Array.from({ length: rows }, (_, row) => Array.from({ length: columns }, (_, col) => target(row, col)));
  for (const address of results.flat()) cells[address] = { style: 'result' };
  if (spec.spill) {
    const formula = spec.formula.slice(1).replace(/\b(FILTER|SORT|UNIQUE)\(/g, (_, name) => `${IN_FILE[name]}(`);
    cells[target(0, 0)] = { formula, spill: `${target(0, 0)}:${target(rows - 1, columns - 1)}`, style: 'result' };
  }
  const styles = { date: { format: 'm/d/yyyy' }, result: { format: spec.format ?? 'General' } };
  const book = await openXlsx(buildWorkbook({ title: spec.function, sheets: [{ name: 'Data', cells }], styles }));
  if (!spec.spill) book.editCell(0, 29, 11, spec.formula);
  const ours = results
    .map((row) => row.map((address) => readCell(book, 0, address).displayText).join(' | '))
    .join('; ');
  book.dispose();
  return {
    function: spec.function,
    task: spec.task,
    formula: spec.formula,
    cells: spec.cells,
    ours,
    documented: spec.documented,
    source: `https://support.microsoft.com/en-us/excel/${spec.page}`,
    equal: ours === spec.documented,
  };
}

export async function checkFormulas() {
  const { categories, notCalculated } = await checkFunctions();
  const worked: Example[] = [];
  for (const example of examples) worked.push(await checkExample(example));
  return { engine: engineVersion('xlsx'), categories, notCalculated, examples: worked };
}
