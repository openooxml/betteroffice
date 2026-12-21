import { largeSetRecalcTiming } from '../scripts/office-quality/recalc-timing.mjs';

const FORMATS = ['docx', 'pptx', 'xlsx'] as const;
type Format = (typeof FORMATS)[number];
type Engine = 'commit' | 'libreoffice';
const RUN_URL = /^https:\/\/github\.com\/(?!\.+\/)[\w.-]+\/(?!\.+\/)[\w.-]+\/actions\/runs\/(\d+)$/;
const RUN_LINK = new RegExp(`${RUN_URL.source.slice(0, -1)}(?:/attempts/\\d+)?$`);
const SHA = /^[0-9a-f]{40}$/;
const REPO = 'https://github.com/openooxml/betteroffice';
const MISSING = '—';

function record(value: unknown, fields?: string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid large set');
  if (fields && Object.keys(value).some((key) => !fields.includes(key))) throw new Error('Invalid field');
  return value as Record<string, unknown>;
}

function count(value: unknown): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) throw new Error('Invalid count');
  return value;
}

function mean(value: unknown): number | null {
  if (value === null || (typeof value === 'number' && Number.isFinite(value))) return value;
  throw new Error('Invalid mean');
}

function text(value: unknown, pattern: RegExp): string {
  if (typeof value !== 'string' || !pattern.test(value)) throw new Error('Invalid text');
  return value;
}

function runDate(value: unknown): string {
  const date = text(value, /^\d{4}-\d{2}-\d{2}$/);
  const time = Date.parse(`${date}T00:00:00Z`);
  if (!Number.isFinite(time) || new Date(time).toISOString().slice(0, 10) !== date) throw new Error('Invalid date');
  return date;
}

function runId(url: string, pattern: RegExp): string {
  const id = url.match(pattern)?.[1];
  if (!id || new URL(url).href !== url) throw new Error('Invalid run URL');
  return id;
}

function libreofficeVersion(value: unknown): string | null {
  return value === null ? null : text(value, /^\d+(?:\.\d+){2,3}$/);
}

function referenceVersions(value: unknown): string[] | undefined {
  if (value === undefined) return undefined;
  if (!Array.isArray(value)) throw new Error('Invalid reference versions');
  return value.map((version) => text(version, /^\d{1,2}\.\d{1,5}(\.\d{1,5}){0,2}$/));
}

type Score = { ssim: number | null; scored: number; total: number; exact_pages?: number; paged?: number; page_error?: number };

function fidelity(value: unknown, hasPages: boolean): Score {
  const side = record(value);
  const metrics = { ssim: mean(side.ssim), scored: count(side.scored), total: count(side.total) };
  if (!hasPages) {
    for (const field of ['exact_pages', 'paged', 'page_error']) {
      if (side[field] !== undefined) count(side[field]);
    }
    return metrics;
  }
  return { ...metrics, exact_pages: count(side.exact_pages), paged: count(side.paged), page_error: count(side.page_error) };
}

function calculation(value: unknown) {
  const side = record(value);
  return { correct: count(side.correct), total: count(side.total) };
}

function readSides<T>(value: unknown, read: (side: unknown) => T, nullable: boolean) {
  const sides = record(value);
  return { commit: read(sides.commit), libreoffice: nullable && sides.libreoffice === null ? null : read(sides.libreoffice) };
}

function recalcEngine(value: unknown) {
  const side = record(value);
  for (const field of ['workbooks', 'fully_matching']) {
    if (side[field] !== undefined) count(side[field]);
  }
  if (side.mean_ms !== undefined) mean(side.mean_ms);
  return calculation(side);
}

function timingStats(side: Record<string, unknown>, maxRounds = Infinity) {
  for (const field of ['median_ms', 'round_spread']) {
    if (side[field] !== undefined) mean(side[field]);
  }
  if (side.round_means_ms !== undefined) {
    if (!Array.isArray(side.round_means_ms) || side.round_means_ms.length > maxRounds) throw new Error('Invalid timing means');
    side.round_means_ms.forEach(mean);
  }
}

function timingEngine(value: unknown) {
  const side = record(value);
  if (side.successful !== undefined) count(side.successful);
  timingStats(side);
  mean(side.mean_ms);
}

function timingRatio(ratio: Record<string, unknown>) {
  if (ratio.geometric_mean !== undefined && mean(ratio.geometric_mean) === null) throw new Error('Invalid timing ratio');
  if (ratio.ci95 !== undefined && (!Array.isArray(ratio.ci95) || !ratio.ci95.every(Number.isFinite))) throw new Error('Invalid timing interval');
}

function recalcTime(value: unknown) {
  const time = record(value, ['channels', 'common', 'method', 'ratio_to_libreoffice', 'rounds', 'sample_size', 'seed']);
  for (const field of ['common', 'sample_size']) count(time[field]);
  if (time.method !== 'sequential-paired-sample-v1') throw new Error('Invalid timing method');
  text(time.seed, /^[a-z0-9][a-z0-9-]{0,63}$/);
  const maxRounds = time.rounds === undefined ? 10 : count(time.rounds);
  const engines = ['commit', 'libreoffice', 'published'];
  const channels = record(time.channels, engines);
  for (const channel of engines) {
    if (channel === 'published' && channels[channel] === undefined) continue;
    const side = record(channels[channel], ['failures', 'median_ms', 'round_means_ms', 'round_spread']);
    count(side.failures);
    timingStats(side, maxRounds);
  }
  if (time.ratio_to_libreoffice !== null) {
    timingRatio(record(time.ratio_to_libreoffice, ['geometric_mean', 'ci95']));
  }
}

function timingChannels(value: unknown) {
  const timing = record(value);
  for (const field of ['sample_size', 'sample', 'timed_by_every_engine', 'rounds', 'notes_not_converged', 'processors']) {
    if (timing[field] !== undefined) count(timing[field]);
  }
  if (timing.method !== undefined && timing.method !== 'sequential-paired-sample-v1') throw new Error('Invalid timing method');
  if (timing.ratio_to_libreoffice !== undefined) {
    const ratios = record(timing.ratio_to_libreoffice);
    for (const engine of ['published', 'commit']) {
      if (ratios[engine] != null) timingRatio(record(ratios[engine]));
    }
  }
  const channels = record(timing.channels);
  for (const engine of ['published', 'commit', 'libreoffice']) timingEngine(channels[engine]);
  return channels;
}

function formatSummary(format: Format, value: unknown) {
  const entry = record(value);
  const libreoffice = libreofficeVersion(entry.libreoffice_version);
  const sides = record(entry.fidelity);
  const readFidelity = (side: unknown) => fidelity(side, format !== 'xlsx');
  if (sides.published !== undefined) readFidelity(sides.published);
  const scores = readSides(sides, readFidelity, true);
  const calculations = entry.recalc === undefined ? undefined : record(entry.recalc);
  if (calculations?.published !== undefined) recalcEngine(calculations.published);
  if (calculations?.time !== undefined) recalcTime(calculations.time);
  const recalc = calculations ? readSides(calculations, recalcEngine, false) : undefined;
  const timing = entry.timing === undefined ? undefined : timingChannels(entry.timing);
  const channels = format === 'xlsx' ? largeSetRecalcTiming(entry.timing, calculations).channels : timing;
  const meanMs = channels === undefined ? undefined : readSides(channels, (side) => mean(record(side).mean_ms ?? null), false);
  const visible = <T>(metrics: { commit: T; libreoffice: T | null }) => ({
    commit: metrics.commit, libreoffice: libreoffice === null ? null : metrics.libreoffice,
  });
  return {
    format,
    samples: count(entry.samples),
    libreoffice,
    referenceVersions: referenceVersions(entry.reference_versions),
    fidelity: visible(scores),
    recalc: format === 'xlsx' && recalc ? visible(recalc) : undefined,
    meanMs: meanMs && (format !== 'xlsx' || recalc) ? visible(meanMs) : undefined,
  };
}

type FormatSummary = ReturnType<typeof formatSummary>;

export function parseLargeSet(value: unknown) {
  try {
    const root = record(value);
    const commit = text(root.commit, SHA);
    const date = runDate(root.run_date);
    if (root.schema_version !== 1 || commit.length !== 40) return null;
    const url = root.run_url === undefined ? null : text(root.run_url, RUN_URL);
    const id = url === null ? null : runId(url, RUN_URL);
    const attempt = root.run_attempt === undefined ? null : text(root.run_attempt, /^\d+$/);
    if (attempt !== null && url === null) return null;

    const entries = record(root.formats);
    if (Object.keys(entries).length !== FORMATS.length || !FORMATS.every((format) => Object.hasOwn(entries, format))) return null;
    return {
      formats: FORMATS.map((format) => formatSummary(format, entries[format])),
      commit: commit.slice(0, 8),
      commitUrl: `${REPO}/commit/${commit}`,
      runDate: date,
      runId: id,
      runUrl: attempt === null ? url : `${url}/attempts/${attempt}`,
    };
  } catch {
    return null;
  }
}

export function parseLargeSetSummary(value: unknown) {
  try {
    const root = record(value);
    const commit = text(root.commit, /^[0-9a-f]{8}$/);
    const commitUrl = text(root.commitUrl, /^https:\/\/github\.com\/openooxml\/betteroffice\/commit\/[0-9a-f]{40}$/);
    const url = root.runUrl === null ? null : text(root.runUrl, RUN_LINK);
    const id = url === null ? null : runId(url, RUN_LINK);
    if (!commitUrl.split('/').at(-1)?.startsWith(commit) || root.runId !== id) return null;
    const entries = root.formats;
    if (!Array.isArray(entries) || entries.length !== FORMATS.length) return null;
    const formats = FORMATS.map((format, index): FormatSummary => {
      const entry = record(entries[index]);
      if (entry.format !== format) throw new Error('Invalid format');
      const libreoffice = libreofficeVersion(entry.libreoffice);
      const scores = readSides(entry.fidelity, (side) => fidelity(side, format !== 'xlsx'), true);
      const recalc = entry.recalc === undefined ? undefined : readSides(entry.recalc, calculation, libreoffice === null);
      const meanMs = entry.meanMs === undefined ? undefined : readSides(entry.meanMs, mean, true);
      if (format === 'xlsx' ? meanMs && !recalc : recalc) throw new Error('Invalid format metrics');
      if (libreoffice === null && [scores, recalc, meanMs].some((sides) => sides && sides.libreoffice !== null))
        throw new Error('Invalid LibreOffice metrics');
      return { format, samples: count(entry.samples), libreoffice, referenceVersions: referenceVersions(entry.referenceVersions), fidelity: scores, recalc, meanMs };
    });
    return { formats, commit, commitUrl, runDate: runDate(root.runDate), runId: id, runUrl: url };
  } catch {
    return null;
  }
}

function fixed(value: number, digits: number): string {
  const text = value.toFixed(digits);
  return /^-0(?:\.0+)?$/.test(text) ? text.slice(1) : text;
}

const row = (label: string, value: (engine: Engine) => string) =>
  ({ label, ours: value('commit'), theirs: value('libreoffice') });

export function largeSetRows({ format, fidelity, recalc, meanMs }: FormatSummary) {
  const rows = [
    row('SSIM', (engine) => {
      const ssim = fidelity[engine]?.ssim;
      return ssim == null ? MISSING : fixed(ssim, 4);
    }),
    row('Scored/total', (engine) => {
      const side = fidelity[engine];
      return side ? `${side.scored}/${side.total}` : MISSING;
    }),
  ];
  if (format !== 'xlsx') rows.push(
    row('Exact page counts', (engine) => {
      const side = fidelity[engine];
      return side?.paged ? `${side.exact_pages}/${side.paged}` : MISSING;
    }),
    row('Absolute page error', (engine) => {
      const side = fidelity[engine];
      return side?.paged ? String(side.page_error) : MISSING;
    }),
  );
  if (recalc) rows.push(row('Recalc accuracy', (engine) => {
    const side = recalc[engine];
    return side?.total ? `${fixed(100 * side.correct / side.total, 2)}%` : MISSING;
  }));
  if (meanMs) rows.push(row(format === 'xlsx' ? 'Recalc time (avg)' : 'Render time (avg)', (engine) => {
    const time = meanMs[engine];
    return time === null ? MISSING : `${fixed(time, 0)} ms`;
  }));
  return rows;
}
