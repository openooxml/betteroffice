const FORMATS = ['docx', 'pptx', 'xlsx'] as const;
type Engine = 'commit' | 'libreoffice';
const RUN_URL = /^https:\/\/github\.com\/(?!\.+\/)[\w.-]+\/(?!\.+\/)[\w.-]+\/actions\/runs\/(\d+)$/;
const SHA = /^[0-9a-f]{40}$/;
const REPO = 'https://github.com/openooxml/betteroffice';
const MISSING = '—';

function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid large set');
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

function text(value: unknown): string {
  if (typeof value !== 'string' || value.length === 0) throw new Error('Invalid text');
  return value;
}

function fidelity(value: unknown, hasPages: boolean) {
  const side = record(value);
  const exact = hasPages ? count(side.exact_pages) : 0;
  const paged = hasPages ? count(side.paged) : 0;
  const error = hasPages ? count(side.page_error) : 0;
  return {
    similarity: mean(side.ssim)?.toFixed(4) ?? MISSING,
    coverage: `${count(side.scored)}/${count(side.total)}`,
    exactPages: paged ? `${exact}/${paged}` : MISSING,
    pageError: paged ? String(error) : MISSING,
  };
}

function accuracy(value: unknown): string {
  const calculation = record(value);
  const correct = count(calculation.correct);
  const total = count(calculation.total);
  return total ? `${(100 * correct / total).toFixed(2)}%` : MISSING;
}

const row = (label: string, value: (engine: Engine) => string) =>
  ({ label, ours: value('commit'), theirs: value('libreoffice') });

function formatSummary(format: (typeof FORMATS)[number], value: unknown) {
  const entry = record(value);
  const samples = count(entry.samples);
  const libreoffice = entry.libreoffice_version === null ? null : text(entry.libreoffice_version);
  const references = entry.reference_versions;
  if (references !== undefined && !Array.isArray(references)) throw new Error('Invalid reference versions');
  const referenceVersions = references?.map(text);
  const sides = record(entry.fidelity);
  const hasPages = format !== 'xlsx';
  const metrics = {
    commit: fidelity(sides.commit, hasPages),
    libreoffice: sides.libreoffice === null ? null : fidelity(sides.libreoffice, hasPages),
  };
  const rows = [
    row('SSIM', (engine) => metrics[engine]?.similarity ?? MISSING),
    row('Scored/total', (engine) => metrics[engine]?.coverage ?? MISSING),
  ];
  if (hasPages) rows.push(
    row('Exact page counts', (engine) => metrics[engine]?.exactPages ?? MISSING),
    row('Absolute page error', (engine) => metrics[engine]?.pageError ?? MISSING),
  );
  const recalc = format === 'xlsx' && entry.recalc !== undefined ? record(entry.recalc) : null;
  if (recalc) rows.push(row('Recalc accuracy', (engine) => accuracy(recalc[engine])));
  if (entry.timing !== undefined && (hasPages || recalc)) {
    const channels = record(record(entry.timing).channels);
    rows.push(row(hasPages ? 'Render time (avg)' : 'Recalc time (avg)', (engine) => {
      const time = mean(record(channels[engine]).mean_ms);
      return time === null ? MISSING : `${time.toFixed(0)} ms`;
    }));
  }
  return { format, samples, libreoffice, referenceVersions, rows };
}

export function parseLargeSet(value: unknown) {
  try {
    const root = record(value);
    const commit = text(root.commit);
    const runDate = text(root.run_date);
    const time = Date.parse(`${runDate}T00:00:00Z`);
    if (root.schema_version !== 1 || !SHA.test(commit) || !/^\d{4}-\d{2}-\d{2}$/.test(runDate) ||
        !Number.isFinite(time) || new Date(time).toISOString().slice(0, 10) !== runDate) return null;
    const runUrl = root.run_url === undefined ? null : text(root.run_url);
    const runId = runUrl?.match(RUN_URL)?.[1];
    if (runUrl && !runId) return null;
    const attempt = root.run_attempt === undefined ? null : text(root.run_attempt);
    if (attempt !== null && !/^\d+$/.test(attempt)) return null;

    const entries = record(root.formats);
    const formats = FORMATS.filter((format) => Object.hasOwn(entries, format))
      .map((format) => formatSummary(format, entries[format]));
    if (!formats.length || formats.length !== Object.keys(entries).length) return null;
    return {
      formats,
      commit: commit.slice(0, 8),
      commitUrl: `${REPO}/commit/${commit}`,
      runDate,
      runId: runId ?? null,
      runUrl: runUrl && attempt ? `${runUrl}/attempts/${attempt}` : runUrl,
    };
  } catch {
    return null;
  }
}
