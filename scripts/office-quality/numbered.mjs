import { createHmac } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { failureRecords, isFailureClass } from './failures.mjs';
import { checked, FORMATS, reportComparison, runAttemptUrl, workflowRun } from './readme.mjs';
import { validateComparison } from './results.mjs';
import { completedTiming, documentMeanMs } from './timing.mjs';

/** @type {'full' | 'coarse'} */
export const DETAIL = 'full';
const MAX_SUMMARY_BYTES = 900 * 1024;
const MAX_SUMMARY_ROWS = 5_000;
const ARTIFACT_POINTER = '\nSee the `visual-fidelity-numbered` artifact for all rows.\n';
const hmac = (key, text) => createHmac('sha256', key).update(text).digest('hex');
const rounded = (value, digits = 4) => Number(value.toFixed(digits)) + 0;
const pageCount = (value) => Number.isSafeInteger(value) && value >= 0;
const nullable = (valid, value) => value === null || valid(value);
const columns = ['n', 'similarity', 'status', 'pages', 'reference_pages', 'timing_ms'];

export function validateNumberedRow(row) {
  if (!row || typeof row !== 'object' || Object.getPrototypeOf(row) !== Object.prototype ||
      Reflect.ownKeys(row).length !== columns.length || !columns.every((key) => {
        const property = Object.getOwnPropertyDescriptor(row, key);
        return property?.enumerable && Object.hasOwn(property, 'value');
      }) ||
      !Number.isSafeInteger(row.n) || row.n < 1 ||
      !nullable((value) => Number.isFinite(value) && Math.abs(value) <= 1 && rounded(value) === value, row.similarity) ||
      !(row.status === 'scored' || row.status === 'other' || isFailureClass(row.status)) ||
      (row.status === 'scored') !== (row.similarity !== null) ||
      !nullable(pageCount, row.pages) || !nullable(pageCount, row.reference_pages) ||
      !nullable((value) => Number.isFinite(value) && value > 0, row.timing_ms))
    throw new Error('Invalid numbered row');
  return row;
}

function statusOf(sample, comparison) {
  if (comparison && comparison.status !== 'failed') return 'scored';
  const [failure] = failureRecords(comparison ? { comparisons: [comparison] } : sample);
  const status = `${failure?.area}/${failure?.stage}`;
  return isFailureClass(status) ? status : 'other';
}

export function numberReport(report, key, { runUrl, runAttempt }, detail = DETAIL) {
  const coarse = detail === 'coarse';
  const commit = checked('commit', report.commit, 'commit');
  const run_url = runAttemptUrl(runUrl, runAttempt);
  const formats = Object.fromEntries(FORMATS.map((format) => {
    const timings = new Map((report.timing_benchmark?.[format]?.samples ?? []).filter(completedTiming)
      .map((sample) => [sample.id, documentMeanMs(sample, 'commit')]));
    const documents = report.samples.filter((sample) => sample.format === format);
    const ordered = documents.map((sample) => ({ sample, rank: hmac(key, `${format}\0${sample.id}`) }))
      .sort((a, b) => a.rank.localeCompare(b.rank));
    const rows = ordered.map(({ sample, rank }, index) => {
      if (typeof sample.id !== 'string' || !sample.id || rank === ordered[index - 1]?.rank)
        throw new Error('Invalid numbered sample');
      const comparison = reportComparison(sample, 'commit', commit);
      const status = statusOf(sample, comparison);
      if (status === 'scored') validateComparison(comparison);
      return validateNumberedRow({
        n: index + 1,
        similarity: status === 'scored' ? rounded(comparison.penalized_ssim, coarse ? 2 : 4) : null,
        status,
        pages: !coarse && pageCount(comparison?.actual_pages) ? comparison.actual_pages : null,
        reference_pages: !coarse && pageCount(comparison?.reference_pages) ? comparison.reference_pages : null,
        timing_ms: timings.get(sample.id) ?? null,
      });
    });
    return [format, rows];
  }));
  return { schema: 1, commit, run_url, formats };
}

export function numberedSummary(format, rows, aggregate, maxBytes = MAX_SUMMARY_BYTES) {
  if (!FORMATS.includes(format)) throw new Error('Invalid numbered format');
  const { scored, total, ssim } = aggregate.fidelity.commit;
  checked('count', scored, 'scored');
  checked('count', total, 'total');
  checked('mean', ssim, 'ssim');
  const show = (value) => value ?? '—';
  const similarity = (value) => show(value?.toFixed(4));
  const lines = [`### ${format.toUpperCase()} per-document results\n\n` +
    `Commit SSIM ${similarity(ssim)} · ${scored}/${total} scored\n\n` +
    '| # | similarity | status | pages / reference | timing ms |\n' +
    '| ---: | ---: | --- | ---: | ---: |\n'];
  let bytes = Buffer.byteLength(lines[0]) + Buffer.byteLength(ARTIFACT_POINTER);
  for (const [index, row] of rows.entries()) {
    validateNumberedRow(row);
    const line = `| ${row.n} | ${similarity(row.similarity)} | ${row.status} | ${show(row.pages)} / ${show(row.reference_pages)} | ${show(row.timing_ms)} |\n`;
    bytes += Buffer.byteLength(line);
    if (index >= MAX_SUMMARY_ROWS || bytes >= maxBytes) {
      lines.push(ARTIFACT_POINTER);
      break;
    }
    lines.push(line);
  }
  return lines.join('');
}

export async function writeNumbered(environment, { stdout, stderr }) {
  const { BENCHMARK_NUMBERING_KEY, PRIVATE_R2_READ_SECRET, QUALITY_REPORT, QUALITY_AGGREGATE, QUALITY_OUTPUT } = environment;
  try {
    const dedicated = BENCHMARK_NUMBERING_KEY?.trim();
    if (dedicated && dedicated.length < 32) {
      stdout.write('numbered rows skipped: numbering key too short\n');
      return 0;
    }
    const key = dedicated || (PRIVATE_R2_READ_SECRET && hmac(PRIVATE_R2_READ_SECRET, 'betteroffice-benchmark-numbering-v1'));
    if (!key) {
      stdout.write('numbered rows skipped: no numbering key\n');
      return 0;
    }
    const load = async (path) => JSON.parse(await readFile(path, 'utf8'));
    const [report, aggregate] = await Promise.all([load(QUALITY_REPORT), load(QUALITY_AGGREGATE)]);
    const numbered = numberReport(report, key, workflowRun(environment));
    if (aggregate.commit !== numbered.commit) throw new Error('Mismatched numbered aggregate');
    const files = [['numbered.json', JSON.stringify(numbered, null, 2) + '\n'], ...FORMATS.map((format) =>
      [`${format}.md`, numberedSummary(format, numbered.formats[format], aggregate.formats[format])])];
    const output = resolve(QUALITY_OUTPUT);
    await mkdir(dirname(output), { recursive: true });
    const stage = await mkdtemp(join(dirname(output), '.numbered-'));
    try {
      for (const [name, content] of files) await writeFile(join(stage, name), content);
      await rename(stage, output);
    } finally {
      await rm(stage, { recursive: true, force: true });
    }
    stdout.write('numbered rows written\n');
    return 0;
  } catch {
    stderr.write('numbered rows failed\n');
    return 1;
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href)
  process.exitCode = await writeNumbered(process.env, process);
