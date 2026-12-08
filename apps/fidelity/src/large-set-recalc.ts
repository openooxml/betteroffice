import { exactFields } from '../../../scripts/office-quality/numbered-data.mjs';

export interface WorkbookAccuracy {
  cells: number;
  betteroffice_correct: number;
  libreoffice_correct: number;
}

const WORKBOOKS = 667;
const BLOCK_KEYS = ['schema', 'commit', 'measured', 'source', 'match_rule', 'rounding', 'totals', 'workbooks'] as const;
const TOTAL_KEYS = [
  'workbooks', 'cells_compared', 'betteroffice_correct', 'libreoffice_correct',
  'betteroffice_fully_correct', 'libreoffice_fully_correct',
] as const;

const record = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined;

function fields<K extends string>(value: unknown, keys: readonly K[]): value is Record<K, unknown> {
  return exactFields(value, [...keys]);
}

const count = (value: unknown): value is number =>
  typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;

function workbook(value: unknown): value is WorkbookAccuracy {
  if (!fields(value, ['cells', 'betteroffice_correct', 'libreoffice_correct'])) return false;
  const { cells, betteroffice_correct, libreoffice_correct } = value;
  return count(cells) && cells > 0 && count(betteroffice_correct) && count(libreoffice_correct) &&
    betteroffice_correct <= cells && libreoffice_correct <= cells;
}

export function validateLargeSetRecalc(value: unknown, aggregate: unknown): WorkbookAccuracy[] {
  const invalid = (reason: string): never => { throw new Error(`Invalid large-set-recalc.json ${reason}`); };
  if (!fields(value, BLOCK_KEYS) || value.schema !== 1 ||
      ![value.measured, value.source, value.match_rule, value.rounding].every((field) => typeof field === 'string' && field.length))
    return invalid('metadata');

  const root = record(aggregate);
  const recalc = record(record(record(root?.formats)?.xlsx)?.recalc);
  if (typeof value.commit !== 'string' || !/^[a-f0-9]{40}$/.test(value.commit) ||
      !recalc || value.commit !== root?.commit || value.commit !== recalc.source_commit)
    return invalid('commit');

  const { workbooks, totals } = value;
  if (!Array.isArray(workbooks) || workbooks.length !== WORKBOOKS || workbooks.length !== recalc.cohort)
    return invalid('cohort');

  const commit = record(recalc.commit);
  const libreoffice = record(recalc.libreoffice);
  if (!fields(totals, TOTAL_KEYS) || totals.workbooks !== WORKBOOKS ||
      !count(totals.cells_compared) || !count(totals.betteroffice_correct) || !count(totals.libreoffice_correct) ||
      totals.betteroffice_correct > totals.cells_compared || totals.libreoffice_correct > totals.cells_compared ||
      totals.cells_compared !== commit?.total || totals.cells_compared !== libreoffice?.total ||
      totals.betteroffice_correct !== commit?.correct || totals.libreoffice_correct !== libreoffice?.correct ||
      totals.betteroffice_fully_correct !== commit?.fully_matching || totals.libreoffice_fully_correct !== libreoffice?.fully_matching)
    return invalid('totals');

  const rows = Array.from(workbooks);
  if (!rows.every(workbook)) return invalid('workbook rows');
  if (rows.filter((row) => row.betteroffice_correct === row.cells).length !== totals.betteroffice_fully_correct ||
      rows.filter((row) => row.libreoffice_correct === row.cells).length !== totals.libreoffice_fully_correct)
    return invalid('fully matching workbook counts');
  return rows;
}
