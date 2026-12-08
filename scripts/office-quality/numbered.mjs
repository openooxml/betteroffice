import { createHmac } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { failureRecords, isFailureClass } from './failures.mjs';
import { countValue, exactFields, FORMATS, nullable, NUMBERED_COLUMNS, numberedStatus, roundSimilarity, similarityValue, validateCompactNumbered } from './numbered-data.mjs';
import { checked, reportComparison, runAttemptUrl, workflowRun } from './readme.mjs';
import { validateComparison } from './results.mjs';
import { completedTiming, documentMeanMs } from './timing.mjs';

/** @type {'full' | 'coarse'} */
export const DETAIL = 'full';
const MAX_SUMMARY_BYTES = 900 * 1024;
const MAX_SUMMARY_ROWS = 5_000;
const ARTIFACT_POINTER = '\nSee the `visual-fidelity-numbered` artifact for all rows.\n';
const hmac = (key, text) => createHmac('sha256', key).update(text).digest('hex');
const rounded = (value, digits = 4) => Number(value.toFixed(digits)) + 0;
const columns = ['n', ...NUMBERED_COLUMNS];

const sampleHmac = (key, format, id) => hmac(key, `${format}\0${id}`);

export function numberedToken(key, format, id) {
  return sampleHmac(key, format, id).slice(0, 32);
}

export function orderedNumberedSamples(samples, key, format) {
  return samples.filter((sample) => sample.format === format)
    .map((sample) => ({ sample, rank: sampleHmac(key, format, sample.id) }))
    .sort((a, b) => a.rank.localeCompare(b.rank));
}

export function numberingKey({ BENCHMARK_NUMBERING_KEY, PRIVATE_R2_READ_SECRET }) {
  const dedicated = BENCHMARK_NUMBERING_KEY?.trim();
  if (dedicated && dedicated.length < 32) return null;
  return dedicated || (PRIVATE_R2_READ_SECRET && hmac(PRIVATE_R2_READ_SECRET, 'betteroffice-benchmark-numbering-v1')) || null;
}

function validateRow(row, validSimilarity) {
  if (!exactFields(row, columns) ||
      !Number.isSafeInteger(row.n) || row.n < 1 ||
      !nullable(validSimilarity, row.similarity) ||
      !numberedStatus(row.status) ||
      (row.status === 'scored') !== (row.similarity !== null) ||
      !nullable(countValue, row.pages) || !nullable(countValue, row.reference_pages) ||
      !nullable((value) => Number.isFinite(value) && value > 0, row.timing_ms))
    throw new Error('Invalid numbered row');
  return row;
}

export function validateNumberedRow(row) {
  return validateRow(row, (value) => similarityValue(value) && rounded(value) === value);
}

export function compactNumbered(numbered) {
  if (!exactFields(numbered, ['schema', 'commit', 'run_url', 'formats']) || !exactFields(numbered.formats, FORMATS))
    throw new Error('Invalid numbered report');
  const { schema, commit, run_url } = numbered;
  const formats = Object.fromEntries(FORMATS.map((format) => {
    const rows = numbered.formats[format];
    if (!Array.isArray(rows)) throw new Error('Invalid numbered format');
    const columns = { similarity: [], pages: [], reference_pages: [], timing_ms: [], status: [] };
    for (const [index, row] of rows.entries()) {
      validateRow(row, similarityValue);
      if (row.n !== index + 1) throw new Error('Invalid numbered rank');
      columns.similarity.push(row.similarity === null ? null : roundSimilarity(row.similarity));
      columns.pages.push(row.pages);
      columns.reference_pages.push(row.reference_pages);
      columns.timing_ms.push(row.timing_ms === null ? null : Math.round(row.timing_ms));
      columns.status.push(row.status);
    }
    return [format, columns];
  }));
  return validateCompactNumbered({ schema, commit, run_url, formats });
}

function statusOf(sample, comparison) {
  if (comparison && comparison.status !== 'failed') return 'scored';
  const [failure] = failureRecords(comparison ? { comparisons: [comparison] } : sample);
  const status = `${failure?.area}/${failure?.stage}`;
  return isFailureClass(status) ? status : 'other';
}

function rankNumbered(report, key, { runUrl, runAttempt }, detail) {
  const coarse = detail === 'coarse';
  const commit = checked('commit', report.commit, 'commit');
  const run_url = runAttemptUrl(runUrl, runAttempt);
  const formats = Object.fromEntries(FORMATS.map((format) => {
    const timings = new Map((report.timing_benchmark?.[format]?.samples ?? []).filter(completedTiming)
      .map((sample) => [sample.id, documentMeanMs(sample, 'commit')]));
    const ordered = orderedNumberedSamples(report.samples, key, format);
    const rows = ordered.map(({ sample, rank }, index) => {
      if (typeof sample.id !== 'string' || !sample.id || rank === ordered[index - 1]?.rank)
        throw new Error('Invalid numbered sample');
      const comparison = reportComparison(sample, 'commit', commit);
      const status = statusOf(sample, comparison);
      if (status === 'scored') validateComparison(comparison);
      return {
        n: index + 1,
        similarity: status === 'scored' ? (coarse ? rounded(comparison.penalized_ssim, 2) : comparison.penalized_ssim) : null,
        status,
        pages: !coarse && countValue(comparison?.actual_pages) ? comparison.actual_pages : null,
        reference_pages: !coarse && countValue(comparison?.reference_pages) ? comparison.reference_pages : null,
        timing_ms: timings.get(sample.id) ?? null,
      };
    });
    return [format, rows];
  }));
  return { schema: 1, commit, run_url, formats };
}

function formatNumbered(numbered) {
  const formats = Object.fromEntries(FORMATS.map((format) => [format, numbered.formats[format].map((row) =>
    validateNumberedRow({ ...row, similarity: row.similarity === null ? null : rounded(row.similarity) }))]));
  return { ...numbered, formats };
}

export function numberReport(report, key, run, detail = DETAIL) {
  return formatNumbered(rankNumbered(report, key, run, detail));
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
    const key = numberingKey({ BENCHMARK_NUMBERING_KEY, PRIVATE_R2_READ_SECRET });
    if (!key) {
      stdout.write('numbered rows skipped: no numbering key\n');
      return 0;
    }
    const load = async (path) => JSON.parse(await readFile(path, 'utf8'));
    const [report, aggregate] = await Promise.all([load(QUALITY_REPORT), load(QUALITY_AGGREGATE)]);
    const ranked = rankNumbered(report, key, workflowRun(environment), DETAIL);
    const numbered = formatNumbered(ranked);
    if (aggregate.commit !== numbered.commit) throw new Error('Mismatched numbered aggregate');
    const files = [['numbered.json', JSON.stringify(numbered, null, 2) + '\n'],
      ['large-set-numbered.json', JSON.stringify(compactNumbered(ranked)) + '\n'], ...FORMATS.map((format) =>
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
