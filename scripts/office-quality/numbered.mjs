import { createHmac } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rename, rm, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { failureRecords, isFailureClass } from './failures.mjs';
import { assertNumberedMatchesAggregate, countValue, exactFields, FORMATS, numberedColumns, numberedStatus, roundSimilarity, similarityValue, validRecalc, validVisual, validateCompactNumbered } from './numbered-data.mjs';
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
const validMs = (value) => Number.isFinite(value) && value > 0;
const scoredValue = (value, round) => value === null ? null : round(value);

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

function validateRow(row, keys, validSimilarity) {
  if (!exactFields(row, ['n', ...keys]) ||
      !Number.isSafeInteger(row.n) || row.n < 1 ||
      !numberedStatus(row.status) ||
      !validVisual(row.status, row.similarity, row.pages, row.timing_ms, validSimilarity, validMs) ||
      (row.reference_pages !== null && !countValue(row.reference_pages)) ||
      (keys.includes('libreoffice_status') &&
        !validVisual(row.libreoffice_status, row.libreoffice_similarity, row.libreoffice_pages, row.libreoffice_timing_ms, validSimilarity, validMs)) ||
      (keys.includes('recalc_status') && (
        !validRecalc(row.recalc_status, row.recalc_correct, row.recalc_total, row.recalc_ms, validMs) ||
        !validRecalc(row.libreoffice_recalc_status, row.libreoffice_recalc_correct, row.libreoffice_recalc_total, row.libreoffice_recalc_ms, validMs)
      )))
    throw new Error('Invalid numbered row');
  return row;
}

export function validateNumberedRow(row, schema = 1, format = 'docx') {
  return validateRow(row, numberedColumns(schema, format), (value) => similarityValue(value) && rounded(value) === value);
}

export function compactNumbered(numbered) {
  if (!exactFields(numbered, ['schema', 'commit', 'run_url', 'formats']) ||
      ![1, 2].includes(numbered.schema) || !exactFields(numbered.formats, FORMATS))
    throw new Error('Invalid numbered report');
  const { schema, commit, run_url } = numbered;
  const formats = Object.fromEntries(FORMATS.map((format) => {
    const rows = numbered.formats[format];
    if (!Array.isArray(rows)) throw new Error('Invalid numbered format');
    const keys = numberedColumns(schema, format);
    const columns = Object.fromEntries(keys.map((key) => [key, []]));
    for (const [index, row] of rows.entries()) {
      validateRow(row, keys, similarityValue);
      if (row.n !== index + 1) throw new Error('Invalid numbered rank');
      for (const key of keys) {
        const value = row[key];
        columns[key].push(key.endsWith('similarity') ? scoredValue(value, roundSimilarity) :
          key.endsWith('_ms') ? scoredValue(value, Math.round) : value);
      }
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

function elapsedMs(result) {
  if (result?.status !== 'ok') return null;
  const { elapsed_ms: trials } = result;
  if (!Array.isArray(trials) || !trials.length || !trials.every(validMs)) throw new Error('Invalid numbered timing');
  return trials.reduce((sum, ms) => sum + ms, 0) / trials.length;
}

function recalcFields(result, prefix = '') {
  return {
    [`${prefix}recalc_correct`]: result?.correct ?? null,
    [`${prefix}recalc_total`]: result?.total ?? null,
    [`${prefix}recalc_ms`]: result?.elapsed_ms == null ? null : elapsedMs(result),
    [`${prefix}recalc_status`]: result?.status ?? null,
  };
}

function rankNumbered(report, key, { runUrl, runAttempt }, detail) {
  const coarse = detail === 'coarse';
  const commit = checked('commit', report.commit, 'commit');
  const run_url = runAttemptUrl(runUrl, runAttempt);
  const formats = Object.fromEntries(FORMATS.map((format) => {
    const sequential = report.timing_benchmark?.[format];
    const timings = new Map((sequential?.samples ?? []).filter(completedTiming).map((sample) => [sample.id, sample]));
    const fidelity = report[format === 'xlsx' ? 'xlsx_fidelity_benchmark' : `${format}_benchmark`];
    const officeVersion = fidelity?.libreoffice_version;
    const score = (comparison, status) => {
      if (status !== 'scored') return null;
      validateComparison(comparison);
      return coarse ? rounded(comparison.penalized_ssim, 2) : comparison.penalized_ssim;
    };
    const pages = (value) => !coarse && countValue(value) ? value : null;
    const ordered = orderedNumberedSamples(report.samples, key, format);
    const rows = ordered.map(({ sample, rank }, index) => {
      if (typeof sample.id !== 'string' || !sample.id || rank === ordered[index - 1]?.rank)
        throw new Error('Invalid numbered sample');
      const comparison = reportComparison(sample, 'commit', commit);
      const status = statusOf(sample, comparison);
      const office = officeVersion ? reportComparison(sample, 'libreoffice', officeVersion) : undefined;
      const officeStatus = office ? statusOf(sample, office) : null;
      const timing = timings.get(sample.id);
      const native = !sequential && ['published', 'commit', 'libreoffice'].every((side) =>
        sample.native_timings?.[side]?.status === 'ok') ? sample.native_timings : null;
      const mean = (channel) => timing ? documentMeanMs(timing, channel) : elapsedMs(native?.[channel]);
      return {
        n: index + 1,
        similarity: score(comparison, status),
        status,
        pages: pages(comparison?.actual_pages),
        reference_pages: pages(comparison?.reference_pages) ?? pages(office?.reference_pages),
        timing_ms: mean('commit'),
        libreoffice_similarity: score(office, officeStatus),
        libreoffice_pages: pages(office?.actual_pages),
        libreoffice_timing_ms: format === 'xlsx' ? null : mean('libreoffice'),
        libreoffice_status: officeStatus,
        ...(format === 'xlsx' ? {
          ...recalcFields(sample.calculations?.commit),
          ...recalcFields(sample.calculations?.libreoffice, 'libreoffice_'),
        } : {}),
      };
    });
    return [format, rows];
  }));
  return { schema: 2, commit, run_url, formats };
}

function formatNumbered(numbered) {
  const formats = Object.fromEntries(FORMATS.map((format) => [format, numbered.formats[format].map((row) =>
    validateNumberedRow({
      ...row,
      similarity: scoredValue(row.similarity, rounded),
      libreoffice_similarity: scoredValue(row.libreoffice_similarity, rounded),
    }, numbered.schema, format))]));
  return { ...numbered, formats };
}

export function numberReport(report, key, run, detail = DETAIL) {
  return formatNumbered(rankNumbered(report, key, run, detail));
}

export function numberedSummary(format, rows, aggregate, maxBytes = MAX_SUMMARY_BYTES, schema = 1) {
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
    validateNumberedRow(row, schema, format);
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

async function sourceRun(environment, report, aggregate) {
  const sourceId = environment.QUALITY_RENUMBER_RUN;
  if (!sourceId) return workflowRun(environment);
  if (/^[1-9][0-9]{0,19}$/.exec(sourceId)?.[0] !== sourceId || report.run_kind !== 'private' || aggregate.run_kind !== 'private')
    throw new Error('Invalid archived benchmark run');
  const { runUrl: expectedUrl } = workflowRun({ ...environment, GITHUB_RUN_ID: sourceId });
  const runUrl = aggregate.run_url === undefined ? expectedUrl : aggregate.run_url;
  if (runUrl !== expectedUrl) throw new Error('Archived benchmark run does not match');
  if (aggregate.run_attempt !== undefined) return { runUrl, runAttempt: aggregate.run_attempt };

  const section = await readFile(join(dirname(environment.QUALITY_AGGREGATE), 'section.md'), 'utf8');
  const links = [...section.matchAll(/\[run ([1-9]\d*)\]\((https:\/\/[^\s)]+\/attempts\/([1-9]\d*))\)/g)];
  const link = links.find(([, id, url, attempt]) => id === sourceId && url === runAttemptUrl(runUrl, attempt));
  if (!link || links.length !== 1) throw new Error('Missing archived benchmark run attempt');
  return { runUrl, runAttempt: link[3] };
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
    const run = await sourceRun(environment, report, aggregate);
    const ranked = rankNumbered(report, key, run, DETAIL);
    const numbered = formatNumbered(ranked);
    const compact = compactNumbered(ranked);
    assertNumberedMatchesAggregate(compact, {
      ...aggregate, run_url: aggregate.run_url ?? run.runUrl, run_attempt: aggregate.run_attempt ?? run.runAttempt,
    });
    const files = [['numbered.json', JSON.stringify(numbered, null, 2) + '\n'],
      ['large-set-numbered.json', JSON.stringify(compact) + '\n'], ...FORMATS.map((format) =>
      [`${format}.md`, numberedSummary(format, numbered.formats[format], aggregate.formats[format], MAX_SUMMARY_BYTES, numbered.schema)])];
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
