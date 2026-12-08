import type { CompactNumbered } from '../../../scripts/office-quality/numbered-data.mjs';
import { parseLargeSet } from '../../../shared/large-set';
import { validateLargeSetRecalc } from './large-set-recalc';
import { numberedDocumentIdentity } from './numbered-document';
import type { DocumentRow, Fidelity, Format, FormatSummary, Summary } from './summary';

type AggregateFormat = NonNullable<ReturnType<typeof parseLargeSet>>['formats'][number];

const REFERENCE: Record<Format, string> = {
  docx: 'Microsoft Word',
  pptx: 'Microsoft PowerPoint',
  xlsx: 'Microsoft Excel',
};

const record = (value: unknown): Record<string, unknown> =>
  value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {};

function count(value: unknown): number {
  if (value === undefined) return 0;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0)
    throw new Error('Invalid large-set.json count');
  return value;
}

function channels<T>(published: T, empty: T, libreoffice = empty) {
  return { commit: empty, published, libreoffice };
}

function fidelity(score: AggregateFormat['fidelity']['commit']): Fidelity {
  return {
    mean: score.ssim,
    scored: score.scored,
    total: score.total,
    exact: score.exact_pages ?? 0,
    paged: score.paged ?? 0,
    pageError: score.page_error ?? 0,
  };
}

function formatSummary(entry: AggregateFormat, data: unknown, numbered: CompactNumbered, version: string): FormatSummary {
  const { format, samples, referenceVersions } = entry;
  const raw = record(data);
  const timing = record(raw.timing);
  const timingChannels = record(timing.channels);
  const roundtrip = record(raw.roundtrip);
  const recalc = record(raw.recalc);
  const renderEngine = (key: 'commit' | 'libreoffice') => ({
    successful: count(record(timingChannels[key]).successful),
    meanMs: entry.meanMs?.[key] ?? null,
  });
  const parsingEngine = (key: 'commit' | 'libreoffice') => {
    const side = record(roundtrip[key]);
    return { parsed: count(side.parsed), total: count(side.total) };
  };
  const calculationEngine = (key: 'commit' | 'libreoffice') => {
    const mean = record(recalc[key]).mean_ms;
    return {
      correct: entry.recalc?.[key]?.correct ?? 0,
      total: entry.recalc?.[key]?.total ?? 0,
      perfect: count(record(recalc[key]).fully_matching),
      meanMs: typeof mean === 'number' && Number.isFinite(mean) ? mean : null,
    };
  };

  const columns = numbered.formats[format];
  const visual = numbered.schema === 2 ? numbered.formats[format] : null;
  const rows = columns.status.map((status, index): DocumentRow => {
    const { name, id } = numberedDocumentIdentity(format, samples, index + 1);
    return {
      id: name,
      anchor: id,
      format,
      referencePages: columns.reference_pages[index] ?? null,
      ssim: channels(columns.similarity[index] ?? null, null, visual?.libreoffice_similarity[index] ?? null),
      pages: channels(columns.pages[index] ?? null, null, visual?.libreoffice_pages[index] ?? null),
      renderMs: channels(columns.timing_ms[index] ?? null, null,
        format === 'xlsx' ? null : visual?.libreoffice_timing_ms[index] ?? null),
      status: channels(status, null, visual?.libreoffice_status[index] ?? null),
      recalc: channels(null, null),
      parsed: channels(null, null),
    };
  });

  return {
    format,
    version,
    documents: samples,
    reference: referenceVersions ? { engine: REFERENCE[format], versions: referenceVersions, os: [] } : null,
    fidelity: {
      published: fidelity(entry.fidelity.commit),
      ...(entry.fidelity.libreoffice ? { libreoffice: fidelity(entry.fidelity.libreoffice) } : {}),
    },
    render: format !== 'xlsx' && raw.timing ? {
      common: count(timing.timed_by_every_engine),
      engines: channels(renderEngine('commit'), { successful: 0, meanMs: null },
        entry.libreoffice ? renderEngine('libreoffice') : undefined),
    } : null,
    calculation: entry.recalc ? {
      workbooks: count(recalc.cohort ?? recalc.workbooks ?? record(recalc.commit).workbooks),
      common: count(record(recalc.time).common),
      engines: channels(calculationEngine('commit'), { correct: 0, total: 0, perfect: 0, meanMs: null },
        entry.libreoffice ? calculationEngine('libreoffice') : undefined),
    } : null,
    parsing: raw.roundtrip ? channels(parsingEngine('commit'), { parsed: 0, total: 0 },
      entry.libreoffice ? parsingEngine('libreoffice') : undefined) : null,
    rows,
  };
}

export function largeSummary(aggregate: unknown, numbered: CompactNumbered, recalc?: unknown): Summary {
  const validated = parseLargeSet(aggregate);
  if (!validated) throw new Error('Invalid large-set.json');
  const raw = record(record(aggregate).formats);
  const version = validated.commit;
  const formats = Object.fromEntries(validated.formats.map((entry) =>
    [entry.format, formatSummary(entry, raw[entry.format], numbered, version)])) as Summary['formats'];
  if (recalc !== undefined) {
    const accuracyRows = validateLargeSetRecalc(recalc, aggregate);
    formats.xlsx.calculation!.accuracyRows = accuracyRows;
  }
  const matchRule = record(record(raw.xlsx).recalc).match_rule;
  return {
    commit: numbered.commit,
    versions: { docx: version, pptx: version, xlsx: version },
    libreoffice: validated.formats.find((entry) => entry.libreoffice)?.libreoffice ?? null,
    formats,
    largeSet: {
      runDate: validated.runDate,
      recalcMatchRule: matchRule === 'numbers-to-15-significant-digits-and-exact-text-booleans-errors'
        ? 'Numbers match to 15 significant digits. Text, booleans and errors must match exactly.'
        : null,
    },
  };
}
