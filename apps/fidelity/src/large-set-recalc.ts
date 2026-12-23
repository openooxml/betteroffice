import { exactFields } from '../../../scripts/office-quality/numbered-data.mjs';
import { percentile } from './latency';

export interface WorkbookAccuracy {
  cells: number;
  betteroffice_correct: number;
  libreoffice_correct: number;
}

export interface WorkbookTiming {
  betteroffice_ms: number;
  libreoffice_ms: number;
}

const BLOCK_KEYS = ['schema', 'commit', 'measured', 'source', 'match_rule', 'rounding', 'totals', 'workbooks'] as const;
const TIMED_BLOCK_KEYS = [...BLOCK_KEYS, 'timing_method', 'timing'] as const;
const TOTAL_KEYS = [
  'workbooks', 'cells_compared', 'betteroffice_correct', 'libreoffice_correct',
  'betteroffice_fully_correct', 'libreoffice_fully_correct',
] as const;
const TIMED_TOTAL_KEYS = [...TOTAL_KEYS, 'timing_workbooks', 'betteroffice_median_ms', 'libreoffice_median_ms'] as const;

const record = (value: unknown): Record<string, unknown> | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined;

function fields<K extends string>(value: unknown, keys: readonly K[]): value is Record<K, unknown> {
  return exactFields(value, [...keys]);
}

const count = (value: unknown): value is number =>
  typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
const positiveCount = (value: unknown): value is number => count(value) && value >= 1;
const metadataText = (value: unknown): value is string =>
  typeof value === 'string' && value.length > 0 && !/[\\/]|\.(?:docx?|xlsx?|pptx?|pdf|csv|od[tsp])\b/i.test(value);

function workbook(value: unknown): value is WorkbookAccuracy {
  if (!fields(value, ['cells', 'betteroffice_correct', 'libreoffice_correct'])) return false;
  const { cells, betteroffice_correct, libreoffice_correct } = value;
  return count(cells) && cells > 0 && count(betteroffice_correct) && count(libreoffice_correct) &&
    betteroffice_correct <= cells && libreoffice_correct <= cells;
}

function workbookTiming(value: unknown): value is WorkbookTiming {
  return fields(value, ['betteroffice_ms', 'libreoffice_ms']) &&
    positiveCount(value.betteroffice_ms) && positiveCount(value.libreoffice_ms);
}

function timingMedian(rows: WorkbookTiming[], key: keyof WorkbookTiming): number {
  return percentile(rows.map((row) => row[key]).sort((left, right) => left - right), 50);
}

export function validateLargeSetRecalc(value: unknown, aggregate: unknown): { workbooks: WorkbookAccuracy[]; timing?: WorkbookTiming[] } {
  const invalid = (reason: string): never => { throw new Error(`Invalid large-set-recalc.json ${reason}`); };
  const block = record(value);
  const hasTiming = !!block && Object.hasOwn(block, 'timing');
  if (!fields(value, hasTiming ? TIMED_BLOCK_KEYS : BLOCK_KEYS) || value.schema !== 1 ||
      !metadataText(value.measured) || value.measured.length !== 10 || !/^\d{4}-\d{2}-\d{2}$/.test(value.measured) ||
      ![value.source, value.match_rule, value.rounding].every(metadataText) ||
      (hasTiming && !metadataText(value.timing_method)))
    return invalid('metadata');

  const root = record(aggregate);
  const recalc = record(record(record(root?.formats)?.xlsx)?.recalc);
  if (typeof value.commit !== 'string' || !/^[a-f0-9]{40}$/.test(value.commit) ||
      !recalc || value.commit !== root?.commit || value.commit !== recalc.source_commit)
    return invalid('commit');

  const { workbooks, totals } = value;
  if (!Array.isArray(workbooks) || workbooks.length !== recalc.cohort)
    return invalid('cohort');

  const commit = record(recalc.commit);
  const libreoffice = record(recalc.libreoffice);
  if (!fields(totals, hasTiming ? TIMED_TOTAL_KEYS : TOTAL_KEYS) || totals.workbooks !== workbooks.length ||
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
  if (!hasTiming) return { workbooks: rows };
  const timing = Array.isArray(value.timing) ? Array.from(value.timing) : null;
  if (!timing?.length || timing.length !== totals.timing_workbooks ||
      timing.length !== record(recalc.time)?.common || !timing.every(workbookTiming))
    return invalid('timing');
  if (totals.betteroffice_median_ms !== timingMedian(timing, 'betteroffice_ms') ||
      totals.libreoffice_median_ms !== timingMedian(timing, 'libreoffice_ms'))
    return invalid('timing medians');
  return { workbooks: rows, timing };
}
