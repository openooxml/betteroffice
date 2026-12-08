import { lstat, readFile, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { validateComparison } from './results.mjs';
import { timingSummary } from './docx-benchmark.mjs';
import { roundtripSummary } from './roundtrip.mjs';
import { calculationSummary } from './xlsx-benchmark.mjs';
import { failureCounts } from './failures.mjs';
import { assertNumberedMatchesAggregate, FORMATS, NUMBERED_COLUMNS, parseCompactNumbered } from './numbered-data.mjs';

export const BEGIN = '<!-- BEGIN GENERATED VISUAL FIDELITY -->';
export const END = '<!-- END GENERATED VISUAL FIDELITY -->';
export const LARGE_BEGIN = '<!-- BEGIN GENERATED LARGE SET -->';
export const LARGE_END = '<!-- END GENERATED LARGE SET -->';
const PAIRS = [[BEGIN, END], [LARGE_BEGIN, LARGE_END]];
export { FORMATS };
export const RUN_KINDS = ['public', 'private'];

const RELEASE = String.raw`\d+\.\d+\.\d+`;
const FONT_PACKAGE = new RegExp(`^@betteroffice/fonts@${RELEASE}$`);
const FONT_CJK = new RegExp(`^@betteroffice/fonts-cjk@${RELEASE}$`);
const FONT_COPIES = ['local release copy', 'workspace'];
const FONT_SOURCE = new RegExp(`^@betteroffice/fonts@${RELEASE}(?: and @betteroffice/fonts-cjk@${RELEASE})? \\((?:${FONT_COPIES.join('|')})\\)$`);

export const isOfficeReferenceVersion = (value) => typeof value === 'string' && /^\d{1,2}\.\d{1,5}(\.\d{1,5}){0,2}$/.test(value);

const CHECKS = {
  count: [(value) => Number.isSafeInteger(value) && value >= 0, 'a non-negative integer'],
  mean: [(value) => value === null || Number.isFinite(value), 'a finite number or null'],
  fontPackage: [(value) => typeof value === 'string' && FONT_PACKAGE.test(value), 'an @betteroffice/fonts release'],
  fontCjk: [(value) => typeof value === 'string' && FONT_CJK.test(value), 'an @betteroffice/fonts-cjk release'],
  fontCopy: [(value) => FONT_COPIES.includes(value), `one of: ${FONT_COPIES.join(', ')}`],
  fontSource: [(value) => typeof value === 'string' && FONT_SOURCE.test(value), 'a font source of @betteroffice/fonts releases'],
  runKind: [(value) => RUN_KINDS.includes(value), `one of: ${RUN_KINDS.join(', ')}`],
  commit: [(value) => typeof value === 'string' && value.length === 40 && /^[a-f0-9]{40}$/.test(value), 'a full commit SHA'],
  version: [(value) => typeof value === 'string' && /^\d+\.\d+\.\d+(?:[-+][\w.-]+)?$/.test(value), 'a release version'],
  officeReference: [isOfficeReferenceVersion, 'an Office version'],
  libreoffice: [(value) => value === null || (typeof value === 'string' && /^\d+(?:\.\d+){2,3}$/.test(value)), 'a LibreOffice version or null'],
};

/** Refuses a stored value the README would print, naming the field and never the value. */
export function checked(kind, value, field) {
  const [accepts, expected] = CHECKS[kind];
  if (!accepts(value)) throw new Error(`Invalid ${field}: expected ${expected}`);
  return value;
}

function checkFields(root, prefix, fields) {
  for (const [path, kind, optional = false] of fields) {
    const value = path.split('.').reduce((node, key) => node?.[key], root);
    if (!(optional && value === undefined)) checked(kind, value, `${prefix}${path}`);
  }
}

const isDate = (value) =>
  typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value) &&
  new Date(Date.parse(`${value}T00:00:00Z`) || 0).toISOString().slice(0, 10) === value;

const fixed = (value, digits) => {
  const text = value.toFixed(digits);
  return /^-0(?:\.0+)?$/.test(text) ? text.slice(1) : text;
};
const ms = (value) => (value === null ? '—' : `${fixed(value, 0)} ms`);
const percent = (part, total) => (total ? `${fixed(100 * part / total, 2)}%` : '—');
const ENGINES = ['published', 'commit', 'libreoffice'];

const LABEL_PX = 180;
const VALUE_PX = 230;

export const CHART_ROWS = ['SSIM', 'Exact page counts', 'Recalc accuracy'];
export const PERF_ROWS = ['Render time (avg)', 'Recalc time (avg)'];
export const CHART_URL = 'https://betteroffice.dev/api/charts/benchmarks.svg';

const link = (text, href) => `<a href="${href}">${text}</a>`;

export function reportComparison(sample, channel, revision) {
  const results = sample.comparisons.filter((result) => result.channel === channel &&
    (channel === 'commit' ? result.renderer_source_commit : result.version) === revision);
  if (results.length > 1) throw new Error('Duplicate sample/channel comparison');
  return results[0];
}

function score(samples, channel, revision) {
  const scores = [];
  for (const sample of samples) {
    const result = reportComparison(sample, channel, revision);
    if (!result) continue;
    if (result.status === 'failed') {
      if (
        !['capture', 'compare'].includes(result.stage) ||
        typeof result.error !== 'string' ||
        !result.error.trim() ||
        'penalized_ssim' in result
      )
        throw new Error('Invalid failed comparison');
    } else {
      if (result.status !== undefined && result.status !== 'ok')
        throw new Error('Invalid comparison status');
      validateComparison(result);
      scores.push(result);
    }
  }
  const paged = scores.filter(
    (result) =>
      Number.isInteger(result.reference_pages) && Number.isInteger(result.actual_pages)
  );
  return {
    count: scores.length,
    total: samples.length,
    mean: scores.length
      ? scores.reduce((sum, result) => sum + result.penalized_ssim, 0) / scores.length
      : null,
    value: scores.length
      ? fixed(scores.reduce((sum, result) => sum + result.penalized_ssim, 0) / scores.length, 4)
      : '—',
    exact: paged.filter((result) => result.reference_pages === result.actual_pages).length,
    paged: paged.length,
    pageError: paged.reduce(
      (sum, result) => sum + Math.abs(result.reference_pages - result.actual_pages),
      0
    ),
  };
}

const fontSourceLabel = (fonts) => {
  checkFields(fonts, 'fonts.', [['package', 'fontPackage'], ['cjk', 'fontCjk', true], ['copy', 'fontCopy']]);
  return `${fonts.package}${fonts.cjk ? ` and ${fonts.cjk}` : ''} (${fonts.copy})`;
};

const FONT_REASON = /^(?:http \d{3}|blocked|error)$/;
const fontReason = (reason) => (typeof reason === 'string' && FONT_REASON.test(reason) ? reason : 'other');

/** One arm's font source and face load counts across its captures. */
export function fontSummary(samples, channel) {
  const sources = new Set();
  const loaded = new Set();
  const failed = new Map();
  let advertised = 0;
  let baseLatin = 0;
  let captures = 0;
  let missing = 0;
  const unattributed = { loaded: 0, failed: 0 };
  const notMeasured = { timed_out: 0, errored: 0 };
  for (const sample of samples) {
    const fonts = sample.comparisons?.find((result) => result.channel === channel)?.fonts;
    if (!fonts) continue;
    if (typeof fonts.package === 'string') sources.add(fontSourceLabel(fonts));
    const capture = fonts.capture ?? 'ok';
    if (capture !== 'ok') {
      if (capture === 'timeout') notMeasured.timed_out++;
      else notMeasured.errored++;
      continue;
    }
    if (!Number.isInteger(fonts.advertised)) {
      if (fonts.measured) missing++;
      continue;
    }
    captures++;
    const count = (value, field) => {
      if (value === undefined) return 0;
      if (!Number.isSafeInteger(value) || value < 0)
        throw new Error(`the ${sample.format} measure job's ${channel} comparison has fonts.${field} that is not a non-negative integer`);
      return value;
    };
    advertised = Math.max(advertised, count(fonts.advertised, 'advertised'));
    baseLatin = Math.max(baseLatin, count(fonts.base_latin, 'base_latin'));
    unattributed.loaded += count(fonts.unattributed?.loaded, 'unattributed.loaded');
    unattributed.failed += count(fonts.unattributed?.failed, 'unattributed.failed');
    for (const face of fonts.loaded_faces ?? []) loaded.add(face);
    for (const [face, reason] of Object.entries(fonts.failed_faces ?? {}))
      if (!failed.has(face)) failed.set(face, reason);
  }
  for (const face of failed.keys()) loaded.delete(face);
  const reasons = {};
  for (const reason of [...failed.values()].map(fontReason)) reasons[reason] = (reasons[reason] ?? 0) + 1;
  return {
    sources: [...sources].sort(),
    captures,
    missing,
    advertised,
    base_latin: baseLatin,
    requested: loaded.size + failed.size,
    loaded: loaded.size,
    failed: failed.size,
    reasons,
    unattributed,
    not_measured: notMeasured,
  };
}

const notMeasuredText = ({ not_measured: { timed_out, errored } }) =>
  timed_out || errored ? `; captures not measured: ${timed_out} timed out, ${errored} errored` : '';

/** Why a DOCX arm fails its font check, by name; its completed captures are always checked. */
export function fontArmFailures(samples, channel) {
  const summary = fontSummary(samples, channel);
  const line = `DOCX ${fontArmLine(channel, summary)}`;
  const failures = [];
  if (!summary.captures && !summary.missing) failures.push(`DOCX ${channel} arm: nothing was measured${notMeasuredText(summary)}`);
  if (summary.failed) failures.push(line);
  const unrecorded = samples
    .filter((sample) => {
      const fonts = sample.comparisons.find((entry) => entry.channel === channel)?.fonts;
      return (fonts?.capture ?? 'ok') === 'ok' && !Number.isInteger(fonts?.advertised);
    })
    .map((sample) => sample.id);
  if (unrecorded.length)
    failures.push(`DOCX ${channel} arm: ${unrecorded.length} completed captures recorded no font loads: ${unrecorded.slice(0, 10).join(', ')}${unrecorded.length > 10 ? ', …' : ''}`);
  return { line, failures };
}

const reasonText = (reasons) =>
  Object.entries(reasons).sort(([a], [b]) => a.localeCompare(b)).map(([reason, total]) => `${reason} ${total}`).join(', ') || 'none';

const requestedDefinition = (summary) =>
  `M = faces the documents requested that the arm's provider offers, ${summary.base_latin ? 'base latin included' : 'base latin: none in this release'}`;

const unattributedText = ({ unattributed }) =>
  unattributed.loaded || unattributed.failed
    ? `; unattributed loads (not named in the advertised set, never a failure): ${unattributed.loaded} loaded, ${unattributed.failed} failed`
    : '';

const slicedText =
  '; sliced faces are observed only through their whole-face fallback at open; a chunk that fails or times out after open paints blank glyphs and is not observed';

export function fontArmLine(channel, summary) {
  return `${channel} arm: ${summary.failed} of ${summary.requested} faces did not load (${requestedDefinition(summary)}), by reason: ${reasonText(summary.reasons)}${summary.missing ? `; ${summary.missing} captures recorded no font loads` : ''}${slicedText}${unattributedText(summary)}${notMeasuredText(summary)}`;
}

function fontSourcesNote(sources) {
  const lines = [];
  for (const [channel, label] of [['published', 'Published'], ['commit', 'Commit']])
    if (sources[channel]?.length) lines.push(`- ${label} fonts: ${sources[channel].join('; ')}`);
  return lines.length ? `\n\n${lines.join('\n')}` : '';
}

const fontNote = (samples) =>
  fontSourcesNote(Object.fromEntries(['published', 'commit'].map((channel) => [channel, fontSummary(samples, channel).sources])));

const count = (value) => value.toLocaleString('en-US');
const NOUNS = { docx: ['DOCX documents', 'pages'], pptx: ['PPTX presentations', 'slides'], xlsx: ['XLSX workbooks', 'printed pages'] };

export function corpusSummary(plan) {
  return Object.fromEntries(FORMATS.filter((format) => plan.formats.includes(format)).map((format) => {
    const samples = plan.samples.filter((sample) => sample.format === format);
    return [format, { documents: samples.length, pages: samples.reduce((sum, sample) => sum + sample.metadata.reference.pages, 0) }];
  }));
}

function corpusNote(corpus) {
  if (!corpus) return '';
  const parts = FORMATS.filter((format) => corpus[format]).map((format) => {
    const { documents, pages } = corpus[format];
    if (!Number.isSafeInteger(documents) || !Number.isSafeInteger(pages) || documents < 1 || pages < documents)
      throw new Error('Invalid corpus summary');
    return `${count(documents)} ${NOUNS[format][0]} (${count(pages)} ${NOUNS[format][1]})`;
  });
  if (!parts.length) return '';
  const list = parts.length > 1 ? `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}` : parts[0];
  return `Corpus: ${list}, each with a Microsoft Office reference. Every page is rendered and scored against Office's PDF at 150 DPI with page-penalized SSIM, and each mean covers the documents that engine scored.${
    corpus.xlsx ? ' XLSX is compared per Excel print range, one range per page, so its page counts always match and are not reported.' : ''}`;
}

function recalcNote(calculation, libreoffice, missing, version, short) {
  const { workbooks, channels } = calculation;
  if (!workbooks) return '';
  const matching = (channel) => `${channels[channel].fully_matching}/${workbooks}`;
  return `Recalc rows: ${count(workbooks)} workbooks with formulas (${count(channels.commit.total)} formula results), each recalculated from cleared caches and compared with the values Excel saved. Workbooks fully matching: BetterOffice ${version} ${matching('published')}, BetterOffice at ${short} ${matching('commit')}, LibreOffice ${libreoffice} ${matching('libreoffice')}.${
    missing ? ` ${count(missing)} further ${missing === 1 ? 'workbook has' : 'workbooks have'} no Excel calculation reference and ${missing === 1 ? 'is' : 'are'} not counted.` : ''}`;
}

function checkTimingSampleSize(sequential, sizeField) {
  const formats = FORMATS.filter((format) => sequential[format]);
  const sampled = Math.max(1, ...formats.map((format) => sequential[format].summary.total));
  for (const format of formats)
    if (sequential[format].sample_size !== undefined && sequential[format].sample_size < sampled)
      throw new Error(`Invalid ${sizeField(format)}: below the documents a format sampled`);
}

function timingNote(sequential, versions, short) {
  const formats = FORMATS.filter((format) => sequential[format]);
  if (!formats.length) return '';
  checkTimingSampleSize(sequential, (format) => `timing_benchmark.${format}.sample_size`);
  const { sample_size: size, rounds } = sequential[formats[0]];
  const timed = formats.map((format) => {
    const { summary } = sequential[format];
    const engines = [
      `BetterOffice ${versions[format]} ${summary.channels.published.successful}`,
      `BetterOffice at ${short} ${summary.channels.commit.successful}`,
      `LibreOffice ${summary.channels.libreoffice.successful}`,
    ].join(', ');
    const unsettled = summary.notes_not_converged
      ? `, ${summary.notes_not_converged} of them with notes whose layout did not converge, timed as the product renders them`
      : '';
    return `${format.toUpperCase()} ${summary.common} of ${summary.total} sampled (timed per engine: ${engines}${unsettled})`;
  }).join('; ');
  return `Times: mean per document over a seeded sample of up to ${size} documents per format. A document counts only when every engine timed it in every round: ${timed}. They run one after another on one machine per format with the engine order rotated per document, ${rounds} rounds, each after a warm-up. Every run is a fresh process, so process start is included. DOCX and PPTX time a first-page render, XLSX a full recalculation and save.`;
}

function picture(url, alt) {
  return `<picture>
<source media="(prefers-color-scheme: dark)" srcset="${url}?theme=dark">
<img src="${url}" alt="${alt}" width="100%">
</picture>`;
}

function chart(headline, perf = []) {
  const quality = headline.length ? `Scored against Microsoft Office, BetterOffice vs LibreOffice: ${headline.join(', ')}` : '';
  const time = perf.length
    ? `${quality ? 'average' : 'Average'} time per file, lower is better${quality ? '' : ', BetterOffice vs LibreOffice'}: ${perf
        .map(([format, label, ours, theirs]) => `${format.toUpperCase()} ${label} ${ours} vs ${theirs}`)
        .join(', ')}`
    : '';
  const parts = [quality, time].filter(Boolean);
  const alt = parts.length ? `${parts.join('; ')}.` : 'BetterOffice and LibreOffice scored against Microsoft Office.';
  return picture(CHART_URL, alt);
}

const PUBLIC_SET = / \(public set\)$|, public set(?=\)$)/;
const metricLabel = (label) => label.replace(PUBLIC_SET, '').replace(/ \(at [0-9a-f]{8}\)$/, '');

function collectChartRows(format, rows, headline, perf) {
  const plainRows = rows.map(([name, ...values]) => [name.replace(/<[^>]+>/g, ''), ...values]);
  const find = (label) => plainRows.find(([name]) => metricLabel(name) === label);
  for (const label of CHART_ROWS) {
    const [name, ours, theirs] = find(label) ?? [];
    if (/^[\d.,/%]+$/.test(ours ?? '') && /^[\d.,/%]+$/.test(theirs ?? ''))
      headline.push(`${format.toUpperCase()} ${name} ${ours} vs ${theirs}`);
  }
  for (const label of PERF_ROWS) {
    const [name, ours, theirs] = find(label) ?? [];
    if (/^[\d.,]+ ms$/.test(ours ?? '') && /^[\d.,]+ ms$/.test(theirs ?? ''))
      perf.push([format, name, ours, theirs]);
  }
}

function recalcRows(engines, calculation, timing, qualifier = '') {
  const timingQualifier = timing === calculation ? qualifier : '';
  const rows = [[`Recalc accuracy${qualifier}`, ...engines.map((engine) => percent(calculation[engine].correct, calculation[engine].total))]];
  if (timing) rows.push([`Recalc time (avg)${timingQualifier}`, ...engines.map((engine) => ms(timing[engine].mean_ms ?? null))]);
  return rows;
}

export function renderSection(report, {
  privateCorpus = false, date = new Date().toISOString().slice(0, 10), runUrl, runAttempt,
} = {}) {
  if (!/^[a-f0-9]{40}$/.test(report.commit))
    throw new Error('Expected a full commit SHA');
  if (privateCorpus && !isDate(date))
    throw new Error('Invalid date');
  const short = report.commit.slice(0, 8);
  const commitLink = link(
    short,
    `https://github.com/openooxml/betteroffice/commit/${report.commit}`
  );
  const measure = (format) => {
    const version = checked('version', report.versions[format], `${format} version`);
    const samples = report.samples.filter((sample) => sample.format === format);
    return {
      version,
      versionLink: link(
        version,
        `https://www.npmjs.com/package/@betteroffice/${format}/v/${version}`
      ),
      published: score(samples, 'published', version),
      current: score(samples, 'commit', report.commit),
    };
  };
  const pages = (side) => (side.paged ? `${side.exact}/${side.paged}` : '—');
  const pageError = (side) => (side.paged ? String(side.pageError) : '—');
  for (const format of FORMATS) {
    const config = report[`${format}_benchmark`];
    if (config && !/^\d+(?:\.\d+){2,3}$/.test(config.libreoffice_version ?? ''))
      throw new Error('Invalid LibreOffice version');
    if (config && (config.published_version !== report.versions[format] ||
        config.builds?.commit?.source_sha !== report.source_sha))
      throw new Error('Benchmark results do not match the report revision');
  }
  const xlsxFidelity = report.xlsx_fidelity_benchmark;
  if (xlsxFidelity && (!/^\d+(?:\.\d+){2,3}$/.test(xlsxFidelity.libreoffice_version ?? '') ||
      xlsxFidelity.source_sha !== report.source_sha ||
      (report.xlsx_benchmark && report.xlsx_benchmark.libreoffice_version !== xlsxFidelity.libreoffice_version)))
    throw new Error('XLSX fidelity does not match the report revision or LibreOffice version');
  const sequential = report.timing_benchmark ?? {};
  for (const format of FORMATS.filter((name) => sequential[name]))
    checkFields(sequential[format], `timing_benchmark.${format}.`, [
      ['rounds', 'count'], ['sample_size', 'count'], ['summary.total', 'count'], ['summary.common', 'count'],
      ['summary.notes_not_converged', 'count', true],
      ...ENGINES.flatMap((channel) => [[`summary.channels.${channel}.successful`, 'count'], [`summary.channels.${channel}.mean_ms`, 'mean']]),
    ]);
  const timings = Object.fromEntries(['docx', 'pptx'].map(format =>
    [format, privateCorpus ? sequential[format]?.summary ?? null
      : report[`${format}_benchmark`] ? timingSummary(report.samples, format) : null]));
  const calculation = report.xlsx_benchmark ? calculationSummary(report.samples) : null;
  const recalcTiming = privateCorpus ? sequential.xlsx?.summary ?? null : calculation;
  const headline = [];
  const perf = [];
  const table = (format, extraRows = []) => {
    const { versionLink, published, current } = measure(format);
    const sides = [published, current];
    const headings = [`BetterOffice (${versionLink})`, `BetterOffice (${commitLink})`];
    const preservation = report.roundtrip_benchmark?.[format];
    const fidelity = (format === 'xlsx' && xlsxFidelity) || (format !== 'xlsx' && report[`${format}_benchmark`]);
    const office = fidelity || report[`${format}_benchmark`] || preservation;
    if (preservation && (!/^\d+(?:\.\d+){2,3}$/.test(preservation.libreoffice_version ?? '') ||
        office.libreoffice_version !== preservation.libreoffice_version))
      throw new Error('Roundtrip LibreOffice version does not match the report');
    if (office) {
      sides.push(!fidelity ? { value: '—', not_measured: true } :
        score(report.samples.filter(sample => sample.format === format), 'libreoffice', office.libreoffice_version));
      headings.push(`LibreOffice (${office.libreoffice_version})`);
    }
    const rows = [
      ...extraRows.map(([label, cell]) => [label, ...sides.map(cell)]),
      ['SSIM', ...sides.map((side) => side.value)],
      ['Scored/total', ...sides.map((side) => side.not_measured ? '—' : `${side.count}/${side.total}`)],
    ];
    if (timings[format]) {
      const channels = ['published', 'commit', 'libreoffice'].map((channel) => timings[format].channels[channel]);
      rows.push(['Render time (avg)', ...channels.map((channel) => ms(channel.mean_ms))]);
    }
    if (format === 'xlsx' && calculation)
      rows.push(...recalcRows(ENGINES, calculation.channels, recalcTiming?.channels));
    if (preservation) {
      if (preservation.published_version !== report.versions[format] ||
          preservation.builds?.commit?.source_sha !== report.source_sha)
        throw new Error('Roundtrip results do not match the report revision');
      const summary = roundtripSummary(report.samples, format);
      const values = ['published', 'commit', 'libreoffice'].map(channel => percent(summary[channel].parsed, summary[channel].total));
      rows.push(['Parse success', ...values]);
    }
    collectChartRows(format, rows.map(([label, , ours, theirs]) => [label, ours, theirs]), headline, perf);
    return tableHtml(headings, rows);
  };
  const docxTable = table('docx', [
    ['Exact page counts', pages],
    ['Absolute page error', pageError],
  ]);
  const pptxTable = table('pptx', [
    ['Exact page counts', pages],
    ['Absolute page error', pageError],
  ]);
  const xlsxTable = table('xlsx');
  const versionOf = (format) => report.versions[format];
  const formatSamples = (format) => report.samples.filter((sample) => sample.format === format);
  const notes = {
    corpus: corpusNote(report.corpus),
    recalc: calculation ? recalcNote(calculation, report.xlsx_benchmark.libreoffice_version,
      report.xlsx_benchmark.reference_coverage?.missing_reference?.length ?? 0, versionOf('xlsx'), short) : '',
    timing: privateCorpus ? timingNote(sequential, report.versions, short) : '',
  };
  const generated = privateCorpus
    ? largeGenerated(Object.fromEntries(FORMATS.map((format) => [format, formatSamples(format).length])), commitLink, date, runUrl, runAttempt)
    : '';
  const lead = [notes.corpus, privateCorpus ? '' : chart(headline, perf)].filter(Boolean).join('\n\n');
  const reference = (format) => privateCorpus ? referenceNote(format, report.reference_versions?.[format]) : '';
  return layout({
    large: privateCorpus,
    generated,
    lead,
    docx: `${docxTable}${fontNote(formatSamples('docx'))}${reference('docx')}`,
    pptx: `${pptxTable}${fontNote(formatSamples('pptx'))}${reference('pptx')}`,
    xlsx: `${xlsxTable}${fontNote(formatSamples('xlsx'))}${reference('xlsx')}${note(notes.recalc)}${note(notes.timing)}`,
  });
}

function tableHtml(headings, rows, preservedRows) {
  const value = (text) => `<td align="right">${text}</td>`;
  const head = (text) => `<th width="${VALUE_PX}" align="right">${text}</th>`;
  return [
    '<table>',
    `<tr><th width="${LABEL_PX}"></th>${headings.map(head).join('')}</tr>`,
    ...rows.map(([label, ...cells]) => preservedRows?.get(label) ?? `<tr><td>${label}</td>${cells.map(value).join('')}</tr>`),
    '</table>',
  ].join('\n');
}

const note = (text) => (text ? `\n\n${text}` : '');

const OFFICE_APPS = { docx: 'Word', pptx: 'PowerPoint', xlsx: 'Excel' };

function referenceNote(format, versions) {
  if (versions === undefined) return '';
  const field = `${format} reference_versions`;
  if (!Array.isArray(versions)) throw new Error(`Invalid ${field}: expected a list`);
  for (const version of versions) checked('officeReference', version, field);
  return versions.length ? note(`Reference: ${OFFICE_APPS[format]} ${versions.join(', ')}`) : '';
}

function largeDocumentCounts(documents) {
  const counts = FORMATS.map((format) => `${count(documents[format])} ${format.toUpperCase()}`);
  return `${counts.slice(0, -1).join(', ')} and ${counts.at(-1)} documents`;
}

function largeGenerated(documents, commitLink, date, runUrl, runAttempt) {
  const from = ` from ${largeDocumentCounts(documents)}`;
  if (runAttempt !== undefined) {
    const url = runAttemptUrl(runUrl, runAttempt);
    return `${from} measured at commit ${commitLink} by [run ${runUrl.split('/').at(-1)}](${url}) on ${date}; documents are not public`;
  }
  return `${from} at ${commitLink} on ${date}; aggregates only; documents are not public`;
}

function layout({ large = false, generated, corpus = '', lead, docx, pptx, xlsx }) {
  const site = 'Better visualizations and per-document results are on the [benchmarks site](https://benchmarks.betteroffice.dev).';
  const intro = corpus
    ? `${generated}, on a corpus of ${corpus} files. ${site}*`
    : `${generated}.*\n\n${site}`;
  return `${large ? LARGE_BEGIN : BEGIN}
## Benchmarks${large ? ': large set' : ''}

*Generated by the [Benchmarks action](.github/workflows/visual-fidelity.yml)${intro}

${lead ? `${lead}\n\n` : ''}<details>
<summary>Data</summary>

### DOCX

Page agreement is reported separately from SSIM.

${docx}


### PPTX

${pptx}

### XLSX

${xlsx}

</details>

For how scores, timings and coverage are measured, see the [benchmark methodology](scripts/office-quality/README.md).

${large ? LARGE_END : END}`;
}

function checkAggregate(aggregate) {
  checkFields(aggregate, '', [['run_kind', 'runKind', true], ['commit', 'commit']]);
  if (Object.keys(aggregate.formats).sort().join() !== FORMATS.join())
    throw new Error(`Invalid formats: expected exactly ${FORMATS.join(', ')}`);
  for (const format of FORMATS) {
    const entry = aggregate.formats[format];
    const fields = [['samples', 'count'], ['recalc_missing_reference', 'count', true], ['recalc.source_commit', 'commit', true],
      ['published_version', 'version'], ['libreoffice_version', 'libreoffice']];
    if (entry.corpus !== undefined) fields.push(['corpus.documents', 'count'], ['corpus.pages', 'count']);
    for (const side of ENGINES)
      if (side !== 'libreoffice' || entry.fidelity?.libreoffice !== null)
        fields.push([`fidelity.${side}.ssim`, 'mean'],
          ...['scored', 'total', 'exact_pages', 'paged', 'page_error'].map((key) => [`fidelity.${side}.${key}`, 'count']));
    if (entry.timing !== undefined)
      fields.push(...['rounds', 'sample', 'timed_by_every_engine'].map((key) => [`timing.${key}`, 'count']),
        ['timing.sample_size', 'count', true], ['timing.notes_not_converged', 'count', true],
        ...ENGINES.flatMap((channel) => [[`timing.channels.${channel}.successful`, 'count'], [`timing.channels.${channel}.mean_ms`, 'mean']]));
    if (entry.render_ms !== undefined)
      fields.push(...ENGINES.map((channel) => [`render_ms.${channel}`, 'mean']));
    if (entry.recalc !== undefined)
      fields.push(...ENGINES.filter((channel) => channel !== 'published' || entry.recalc?.published !== undefined).flatMap((channel) => [
        ...['workbooks', 'correct', 'total', 'fully_matching'].map((key) => [`recalc.${channel}.${key}`, 'count']),
        [`recalc.${channel}.mean_ms`, 'mean', true],
      ]));
    if (entry.roundtrip !== undefined)
      fields.push(...ENGINES.flatMap((channel) => ['parsed', 'preserved', 'total'].map((key) => [`roundtrip.${channel}.${key}`, 'count'])));
    checkFields(entry, `${format} `, fields);
    for (const channel of ['published', 'commit']) {
      const fonts = entry.fonts?.[channel];
      if (fonts === undefined) continue;
      const field = `${format} fonts.${channel}.sources`;
      if (!Array.isArray(fonts?.sources)) throw new Error(`Invalid ${field}: expected a list`);
      for (const source of fonts.sources) checked('fontSource', source, field);
    }
  }
}

const isRecord = (value) => value !== null && typeof value === 'object' && !Array.isArray(value);
const isCount = CHECKS.count[0];
const isMean = CHECKS.mean[0];
const isNonEmptyString = (value) => typeof value === 'string' && value.length > 0;
const enumValue = (...values) => (value) => values.includes(value);
const engineFields = (shape) => Object.fromEntries(ENGINES.map((channel) => [channel, shape]));
const nullable = (shape) => (value, field) => {
  if (value !== null) checkSummaryValue(value, shape, field);
  return true;
};

const FIDELITY = { ssim: isMean, scored: isCount, total: isCount, exact_pages: isCount, paged: isCount, page_error: isCount };
const FONT_ARM = {
  sources: [CHECKS.fontSource[0]], captures: isCount, missing: isCount, advertised: isCount,
  base_latin: isCount, requested: isCount, loaded: isCount, failed: isCount,
  reasons: (value) => isRecord(value) && Object.entries(value).every(([reason, count]) =>
    (FONT_REASON.test(reason) || reason === 'other') && isCount(count)),
  unattributed: { loaded: isCount, failed: isCount },
  not_measured: { timed_out: isCount, errored: isCount },
};
const TIMING_STATS = { median_ms: isMean, round_means_ms: [isMean], round_spread: isMean };
const TIMING_RATIO = { geometric_mean: Number.isFinite, ci95: [Number.isFinite] };
const RECALC_TIME = {
  channels: engineFields({ ...TIMING_STATS, failures: isCount }),
  common: isCount, method: enumValue('sequential-paired-sample-v1'), ratio_to_libreoffice: nullable(TIMING_RATIO),
  rounds: isCount, sample_size: isCount, seed: (value) => typeof value === 'string' && /^[a-z0-9][a-z0-9-]{0,63}$/.test(value),
};

function checkRecalcTime(value, field) {
  checkSummaryValue(value, RECALC_TIME, field);
  for (const key of ['channels', 'common', 'method', 'ratio_to_libreoffice', 'sample_size', 'seed']) {
    if (!Object.hasOwn(value, key)) throw new Error(`Invalid ${field}.${key}: missing field`);
  }
  for (const channel of ENGINES) {
    const side = value.channels[channel];
    if (channel === 'published' && side === undefined) continue;
    if (!isCount(side?.failures)) throw new Error(`Invalid ${field}.channels.${channel}.failures: missing count`);
    if (side.round_means_ms?.length > (value.rounds ?? 10))
      throw new Error(`Invalid ${field}.channels.${channel}.round_means_ms: too many rounds`);
  }
  return true;
}

const RECALC_SUMMARY = {
  ...engineFields({
    correct: isCount, total: isCount, workbooks: isCount, fully_matching: isCount, mean_ms: isMean,
    failures: isCount, package_size_limit_failures: isCount,
  }),
  source_commit: CHECKS.commit[0],
  measured: isDate,
  method: isNonEmptyString,
  match_rule: isNonEmptyString,
  libreoffice_version: CHECKS.libreoffice[0],
  workbooks: isCount,
  eligible: isCount,
  cohort: isCount,
  excluded: {
    external_links: isCount, manual_calculation: isCount, no_cached_values: isCount,
    no_formulas: isCount, non_excel_producer: isCount, unreadable: isCount,
  },
  set_apart: { nondeterministic: isCount, volatile: isCount },
  time: checkRecalcTime,
};
const FORMAT_SUMMARY = {
  samples: isCount,
  published_version: CHECKS.version[0],
  reference_versions: [CHECKS.officeReference[0]],
  libreoffice_version: CHECKS.libreoffice[0],
  fidelity: { published: FIDELITY, commit: FIDELITY, libreoffice: nullable(FIDELITY) },
  corpus: { documents: isCount, pages: isCount },
  fonts: { published: FONT_ARM, commit: FONT_ARM },
  render_ms: engineFields(isMean),
  recalc: RECALC_SUMMARY,
  recalc_missing_reference: isCount,
  roundtrip: engineFields({ parsed: isCount, preserved: isCount, total: isCount }),
  timing: {
    method: enumValue('sequential-paired-sample-v1'), sample_size: isCount, sample: isCount,
    timed_by_every_engine: isCount, rounds: isCount, notes_not_converged: isCount, processors: isCount,
    channels: engineFields({ ...TIMING_STATS, successful: isCount, mean_ms: isMean }),
    ratio_to_libreoffice: { published: nullable(TIMING_RATIO), commit: nullable(TIMING_RATIO) },
  },
  failures: [{
    area: enumValue('render', 'timing', 'recalc', 'parse', 'roundtrip', 'probe'),
    channel: enumValue(...ENGINES, null, 'other'),
    stage: enumValue('calculation', 'capture', 'compare', 'complete', 'edit', 'parse', 'preserve', 'probe',
      'recalc', 'render', 'reopen', 'roundtrip', 'save', 'timing', 'other'),
    count: isCount,
  }],
};
const LARGE_SET = {
  schema_version: enumValue(1),
  commit: CHECKS.commit[0],
  source_sha: nullable(CHECKS.commit[0]),
  run_kind: CHECKS.runKind[0],
  run_date: isDate,
  run_url: (value) => typeof value === 'string' && isRunUrl(value),
  run_attempt: isRunAttempt,
  formats: Object.fromEntries(FORMATS.map((format) => [format, FORMAT_SUMMARY])),
};

function checkSummaryValue(value, shape, field) {
  if (typeof shape === 'function') {
    if (shape(value, field)) return;
  } else if (Array.isArray(shape)) {
    if (Array.isArray(value)) {
      for (const entry of value) checkSummaryValue(entry, shape[0], `${field}[]`);
      return;
    }
  } else if (isRecord(value)) {
    for (const [key, entry] of Object.entries(value)) {
      if (!Object.hasOwn(shape, key)) throw new Error(`Invalid ${field}: unexpected field`);
      checkSummaryValue(entry, shape[key], `${field}.${key}`);
    }
    return;
  }
  throw new Error(`Invalid ${field}: unexpected value`);
}

function publicRecalc(readme) {
  const visual = blockRange(readme, BEGIN, END);
  const xlsx = visual && readme.slice(...visual).split(/^### /m).find((section) => /^XLSX\r?\n/.test(section));
  const [table = '', afterTable = ''] = xlsx?.split('</table>', 2) ?? [];
  const lines = table.split(/\r?\n/).map((line) => [line, /^\s*<tr><td>(.*?)<\/td>/.exec(line)?.[1]]);
  const rows = [];
  const preservedRows = new Map();
  for (const metric of ['Recalc accuracy', 'Recalc time (avg)']) {
    const [line, label] = lines.find(([, label]) => {
      const plain = label?.replace(/<[^>]+>/g, '');
      return plain && plain !== metric && metricLabel(plain) === metric;
    }) ?? [];
    const cells = line?.match(/<td[^>]*>(.*?)<\/td>/g);
    if (cells?.length !== 3) continue;
    rows.push([label, ...cells.slice(1).map((cell) => cell.replace(/<[^>]+>/g, '').trim())]);
    preservedRows.set(label, line);
  }
  const recalcNote = rows.length && afterTable.split(/\r?\n/).find((line) => line.trimStart().startsWith('Recalc accuracy and time are from the public set'));
  return { rows, preservedRows, recalcNote };
}

/** @typedef {{date?: string, runUrl?: string, runAttempt?: string, timingSampleSize?: number, missingReference?: number, readme?: string}} LargeSetOptions */

/** @param {LargeSetOptions} options */
export function largeSetTables(aggregate, {
  date = aggregate?.run_date, runUrl = aggregate?.run_url, runAttempt = aggregate?.run_attempt, timingSampleSize, missingReference,
  readme = '',
} = {}) {
  if (aggregate?.schema_version !== 1 || !FORMATS.every((format) => aggregate.formats?.[format]))
    throw new Error('The README section is written only from an aggregate.json of schema version 1');
  if (!isDate(date))
    throw new Error('Invalid date: provide run_date in aggregate.json or pass --date YYYY-MM-DD');
  if (aggregate.run_date !== undefined) checkSummaryValue(aggregate, LARGE_SET, 'large-set.json');
  else if (aggregate.formats.xlsx.recalc?.time !== undefined)
    checkRecalcTime(aggregate.formats.xlsx.recalc.time, 'large-set.json.formats.xlsx.recalc.time');
  for (const [name, value] of [['--timing-sample-size', timingSampleSize], ['--missing-reference', missingReference]])
    if (value !== undefined && !(Number.isSafeInteger(value) && value >= 0))
      throw new Error(`${name} must be a non-negative integer`);
  checkAggregate(aggregate);
  const { formats } = aggregate;
  const given = (value, argument, name, field) => {
    if (value !== undefined && argument !== undefined && argument !== value)
      throw new Error(`${name} ${argument} disagrees with ${field} ${value} in aggregate.json`);
    return value ?? argument;
  };
  const sequential = Object.fromEntries(FORMATS.filter((format) => formats[format].timing).map((format) => {
    const timing = formats[format].timing;
    return [format, {
      sample_size: given(timing.sample_size, timingSampleSize, '--timing-sample-size', `${format} timing.sample_size`),
      summary: { total: timing.sample },
    }];
  }));
  checkTimingSampleSize(sequential,
    (format) => formats[format].timing.sample_size === undefined ? '--timing-sample-size' : `${format} timing.sample_size`);
  const { recalc, recalc_missing_reference: missing } = formats.xlsx;
  given(missing, missingReference, '--missing-reference', 'xlsx recalc_missing_reference');
  if (runAttempt !== undefined) runAttemptUrl(runUrl, runAttempt);
  else if (runUrl !== undefined && (typeof runUrl !== 'string' || !isRunUrl(runUrl)))
    throw new Error('--run-url must be https://github.com/<owner>/<repository>/actions/runs/<run id>');
  const recalcCommit = recalc?.source_commit;
  const recalcQualifier = recalcCommit && recalcCommit !== aggregate.commit
    ? ` (at ${link(recalcCommit.slice(0, 8), `https://github.com/openooxml/betteroffice/commit/${recalcCommit}`)})`
    : '';
  const engines = ['commit', 'libreoffice'];
  const carried = recalc ? null : publicRecalc(readme);
  const tables = FORMATS.map((format) => {
    const entry = formats[format];
    const sides = engines.map((engine) => entry.fidelity[engine]);
    const headings = [
      `BetterOffice (${aggregate.commit.slice(0, 8)})`,
      `LibreOffice (${entry.libreoffice_version ?? '—'})`,
    ];
    const rows = format === 'docx' ? [
      ['Exact page counts', ...sides.map((side) => (side?.paged ? `${side.exact_pages}/${side.paged}` : '—'))],
      ['Absolute page error', ...sides.map((side) => (side?.paged ? String(side.page_error) : '—'))],
    ] : [];
    rows.push(
      ['SSIM', ...sides.map((side) => (side && side.ssim !== null ? fixed(side.ssim, 4) : '—'))],
      ['Scored/total', ...sides.map((side) => (side ? `${side.scored}/${side.total}` : '—'))],
    );
    if (format === 'xlsx') {
      const timing = entry.timing?.channels ?? (engines.some((engine) => recalc?.[engine].mean_ms != null) ? recalc : undefined);
      rows.push(...(recalc ? recalcRows(engines, recalc, timing, recalcQualifier) : carried.rows));
    } else {
      const renderMs = (engine) => entry.timing ? entry.timing.channels[engine].mean_ms : entry.render_ms?.[engine] ?? null;
      rows.push(['Render time (avg)', ...engines.map((engine) => ms(renderMs(engine)))]);
    }
    rows.push(['Parse success', ...engines.map((engine) => percent(entry.roundtrip?.[engine].parsed, entry.roundtrip?.[engine].total))]);
    return { format, headings, rows };
  });
  return { tables, carried };
}

/** @param {LargeSetOptions} options */
export function renderLargeSection(aggregate, options = {}) {
  const { tables, carried } = largeSetTables(aggregate, options);
  const { runUrl = aggregate.run_url } = options;
  const [docxTotal, xlsxTotal, pptxTotal] = ['docx', 'xlsx', 'pptx'].map((format) => aggregate.formats[format].fidelity.commit.total);
  const short = aggregate.commit.slice(0, 8);
  const commitLink = link(short, `https://github.com/openooxml/betteroffice/commit/${aggregate.commit}`);
  const headline = [];
  const perf = [];
  const [docx, pptx, xlsx] = tables.map(({ format, headings: [ours, theirs], rows }) => {
    collectChartRows(format, rows, headline, perf);
    return tableHtml([ours.replace(short, commitLink), theirs], rows, format === 'xlsx' ? carried?.preservedRows : undefined);
  });
  return layout({
    generated: runUrl === undefined ? '' : `, run [${runUrl.split('/').at(-1)}](${runUrl})`,
    corpus: `${docxTotal} DOCX, ${xlsxTotal} XLSX and ${pptxTotal} PPTX`,
    lead: chart(headline, perf),
    docx,
    pptx,
    xlsx: `${xlsx}${note(carried?.recalcNote)}`,
  });
}

export function aggregateReport(report) {
  renderSection(report);
  const side = (result) => ({
    ssim: result.mean === null ? null : Number(fixed(result.mean, 4)),
    scored: result.count,
    total: result.total,
    exact_pages: result.exact,
    paged: result.paged,
    page_error: result.pageError,
  });
  const meanMs = (value) => (value === null ? null : Math.round(value));
  const formats = {};
  for (const format of FORMATS) {
    const samples = report.samples.filter((sample) => sample.format === format);
    const fidelity = format === 'xlsx' ? report.xlsx_fidelity_benchmark : report[`${format}_benchmark`];
    const office = fidelity ?? report[`${format}_benchmark`] ?? report.roundtrip_benchmark?.[format];
    const entry = {
      samples: samples.length,
      published_version: report.versions[format],
      libreoffice_version: office?.libreoffice_version ?? null,
      fidelity: {
        published: side(score(samples, 'published', report.versions[format])),
        commit: side(score(samples, 'commit', report.commit)),
        libreoffice: fidelity ? side(score(samples, 'libreoffice', fidelity.libreoffice_version)) : null,
      },
    };
    if (report.reference_versions?.[format]?.length)
      entry.reference_versions = report.reference_versions[format];
    if (report.corpus?.[format]) entry.corpus = { ...report.corpus[format] };
    const fonts = Object.fromEntries(['published', 'commit']
      .map((channel) => [channel, fontSummary(samples, channel)])
      .filter(([, summary]) => summary.sources.length || summary.captures || summary.not_measured.timed_out || summary.not_measured.errored));
    if (Object.keys(fonts).length) entry.fonts = fonts;
    if (format !== 'xlsx' && report[`${format}_benchmark`]) {
      const timing = timingSummary(report.samples, format);
      entry.render_ms = Object.fromEntries(['published', 'commit', 'libreoffice'].map((channel) =>
        [channel, meanMs(timing.channels[channel].mean_ms)]));
    }
    if (format === 'xlsx' && report.xlsx_benchmark) {
      const calculation = calculationSummary(report.samples);
      entry.recalc = Object.fromEntries(['published', 'commit', 'libreoffice'].map((channel) => {
        const { correct, total, fully_matching, mean_ms } = calculation.channels[channel];
        return [channel, { correct, total, workbooks: calculation.workbooks, fully_matching, mean_ms: meanMs(mean_ms) }];
      }));
      entry.recalc_missing_reference = report.xlsx_benchmark.reference_coverage?.missing_reference?.length ?? 0;
    }
    if (report.roundtrip_benchmark?.[format]) {
      const summary = roundtripSummary(report.samples, format);
      entry.roundtrip = Object.fromEntries(['published', 'commit', 'libreoffice'].map((channel) => {
        const { parsed, preserved, total } = summary[channel];
        return [channel, { parsed, preserved, total }];
      }));
    }
    const sequential = report.timing_benchmark?.[format];
    if (sequential) {
      const { summary } = sequential;
      entry.timing = {
        method: sequential.method, sample_size: sequential.sample_size, sample: summary.total, timed_by_every_engine: summary.common, rounds: sequential.rounds,
        notes_not_converged: summary.notes_not_converged ?? 0,
        processors: sequential.runner.processors,
        channels: Object.fromEntries(Object.entries(summary.channels).map(([channel, value]) => [channel, {
          successful: value.successful, mean_ms: meanMs(value.mean_ms), median_ms: meanMs(value.median_ms),
          round_means_ms: value.round_means_ms.map(meanMs),
          round_spread: value.round_spread === null ? null : Number(value.round_spread.toFixed(4)),
        }])),
        ratio_to_libreoffice: summary.ratio_to_libreoffice,
      };
    }
    entry.failures = failureCounts(report, format);
    formats[format] = entry;
  }
  return { schema_version: 1, commit: report.commit, source_sha: report.source_sha ?? null, formats };
}

function blockRange(readme, begin, end) {
  const [start, stop] = [begin, end].map((marker) => {
    const at = readme.indexOf(marker);
    if (at >= 0 && (readme.includes(marker, at + 1) || (at > 0 && readme[at - 1] !== '\n') ||
        !/^(?:\r?\n|$)/.test(readme.slice(at + marker.length, at + marker.length + 2))))
      throw new Error('Broken generated markers');
    return at;
  });
  if ((start < 0) !== (stop < 0) || stop < start) throw new Error('Broken generated markers');
  return start < 0 ? null : [start, stop + end.length];
}

const occurrences = (text, marker) => text.split(marker).length - 1;

export function updateReadme(readme, section) {
  if (!section.startsWith(BEGIN) || !section.endsWith(END) ||
      !PAIRS.every((pair, index) => pair.every((marker) => occurrences(section, marker) === (index === 0 ? 1 : 0))))
    throw new Error('Invalid generated section');
  const [visual, large] = PAIRS.map(([begin, end]) => blockRange(readme, begin, end));
  if (!visual) throw new Error('README has no generated block');
  if (large && visual[1] > large[0] && large[1] > visual[0])
    throw new Error('Broken generated markers');
  const eol = readme.includes('\r\n') ? '\r\n' : '\n';
  const block = section.replace(/\r?\n/g, eol);
  const updated = readme.slice(0, visual[0]) + block + readme.slice(visual[1]);
  if (!large) return updated;
  const offset = large[0] > visual[0] ? block.length - (visual[1] - visual[0]) : 0;
  const before = updated.slice(0, large[0] + offset);
  const after = updated.slice(large[1] + offset);
  const preceding = before.replace(/(?:\r?\n[ \t]*)+$/, '');
  const following = after.replace(/^(?:[ \t]*\r?\n)+/, '');
  if (!preceding) return following;
  if (!following.trim()) return preceding + after;
  return `${preceding}${eol}${eol}${following}`;
}

const RUN_PATH = /^\/(?!\.+\/)[\w.-]+\/(?!\.+\/)[\w.-]+\/actions\/runs\/\d+$/;

function isRunUrl(runUrl) {
  let url;
  try {
    url = new URL(runUrl);
  } catch {
    return false;
  }
  return url.href === runUrl && url.protocol === 'https:' && url.host === 'github.com' &&
    !url.username && !url.password && !url.search && !url.hash && RUN_PATH.test(url.pathname);
}

function isRunAttempt(value) {
  return typeof value === 'string' && value.length > 0 && !/\D/.test(value);
}

export function runAttemptUrl(runUrl, runAttempt) {
  if (typeof runUrl !== 'string' || !isRunUrl(runUrl)) throw new Error('Invalid run URL');
  if (!isRunAttempt(runAttempt)) throw new Error('Invalid run attempt');
  return `${runUrl}/attempts/${runAttempt}`;
}

export function workflowRun(environment) {
  const { GITHUB_SERVER_URL, GITHUB_REPOSITORY, GITHUB_RUN_ID, GITHUB_RUN_ATTEMPT } = environment;
  return { runUrl: `${GITHUB_SERVER_URL}/${GITHUB_REPOSITORY}/actions/runs/${GITHUB_RUN_ID}`, runAttempt: GITHUB_RUN_ATTEMPT };
}

const USAGE = 'usage: readme.mjs --as large aggregate.json [--timing-sample-size N] [--missing-reference N] [--run-attempt N] [--date YYYY-MM-DD] [--run-url https://github.com/<owner>/<repository>/actions/runs/<run id>] [README.md]\n' +
  '       readme.mjs --as numbered large-set.json large-set-numbered.json';

async function readText(path) {
  if (!(await lstat(path)).isFile()) throw new Error(`${path} must be a regular file`);
  const bytes = await readFile(path);
  const text = bytes.toString('utf8');
  if (!Buffer.from(text, 'utf8').equals(bytes)) throw new Error(`${path} is not valid UTF-8`);
  return text;
}

/** @param {ReturnType<typeof parseCompactNumbered>} numbered */
async function assertNumberingPreserved(numbered) {
  if (numbered.schema !== 2) return;
  const text = await readText('scripts/office-quality/large-set-numbered.json').catch((error) => {
    if (error.code !== 'ENOENT') throw error;
  });
  if (text === undefined) return;
  const stored = parseCompactNumbered(text);
  if (numbered.commit !== stored.commit || numbered.run_url !== stored.run_url) return;
  for (const format of FORMATS) {
    for (const column of NUMBERED_COLUMNS) {
      const previous = stored.formats[format][column];
      const next = numbered.formats[format][column];
      if (previous.length !== next.length || previous.some((value, index) => value !== next[index]))
        throw new Error(`large-set-numbered.json would change ${format}.${column} for the same run`);
    }
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const { values, positionals } = parseArgs({
    allowPositionals: true,
    options: {
      as: { type: 'string' }, date: { type: 'string' },
      'timing-sample-size': { type: 'string' }, 'missing-reference': { type: 'string' }, 'run-url': { type: 'string' },
      'run-attempt': { type: 'string' },
    },
  });
  if (values.as === undefined) throw new Error('the positional command requires --as large');
  if (values.as === 'numbered' && positionals.length === 2 && Object.keys(values).length === 1) {
    const [aggregate, numbered] = await Promise.all(positionals.map(readText));
    const compact = parseCompactNumbered(numbered);
    assertNumberedMatchesAggregate(compact, JSON.parse(aggregate));
    await assertNumberingPreserved(compact);
  } else {
    if (values.as !== 'large' || !positionals.length || positionals.length > 2) throw new Error(USAGE);
    await writeLargeReadme(values, positionals);
  }
}

async function writeLargeReadme(values, positionals) {
  const counts = ['timing-sample-size', 'missing-reference'].filter((name) => values[name] !== undefined);
  const { QUALITY_LARGE_SET_SUMMARY, QUALITY_LARGE_SET_NUMBERED } = process.env;
  if (Boolean(QUALITY_LARGE_SET_SUMMARY) !== Boolean(QUALITY_LARGE_SET_NUMBERED))
    throw new Error('QUALITY_LARGE_SET_SUMMARY and QUALITY_LARGE_SET_NUMBERED must be set together');
  if (QUALITY_LARGE_SET_SUMMARY && counts.length)
    throw new Error(`--${counts.join(' and --')} cannot be used with QUALITY_LARGE_SET_SUMMARY. The summary must render without these flags.`);
  const argument = (name) => {
    if (values[name] === undefined) return undefined;
    if (!/^\d+$/.test(values[name]) || !Number.isSafeInteger(Number(values[name])))
      throw new Error(`--${name} must be a non-negative integer`);
    return Number(values[name]);
  };
  const timingSampleSize = argument('timing-sample-size');
  const missingReference = argument('missing-reference');
  const readmePath = positionals[1] ?? 'README.md';
  const readme = await readText(readmePath);
  const aggregate = JSON.parse(await readText(positionals[0]));
  const xlsx = aggregate?.formats?.xlsx;
  if (isRecord(xlsx) && xlsx.recalc === undefined) {
    const storedPath = resolve(dirname(readmePath), 'scripts/office-quality/large-set.json');
    const stored = await readText(storedPath).catch((error) => {
      if (error.code !== 'ENOENT') throw error;
    });
    const recalc = stored === undefined ? undefined : JSON.parse(stored)?.formats?.xlsx?.recalc;
    if (recalc !== undefined) {
      checkSummaryValue(recalc, RECALC_SUMMARY, 'large-set.json.formats.xlsx.recalc');
      xlsx.recalc = recalc;
    }
  }
  const date = values.date ?? aggregate?.run_date;
  const runUrl = values['run-url'] ?? aggregate?.run_url;
  const runAttempt = values['run-attempt'] ?? aggregate?.run_attempt;
  let summary;
  if (QUALITY_LARGE_SET_SUMMARY) {
    summary = { ...aggregate, run_date: date };
    if (runUrl !== undefined) summary.run_url = runUrl;
    if (runAttempt !== undefined) summary.run_attempt = runAttempt;
    assertNumberedMatchesAggregate(parseCompactNumbered(await readText(QUALITY_LARGE_SET_NUMBERED)), summary);
  }
  const section = renderLargeSection(summary ?? aggregate, { date, runUrl, runAttempt, timingSampleSize, missingReference, readme });
  const updated = updateReadme(readme, section);
  await writeFile(readmePath, updated);
  if (summary) {
    const pretty = JSON.stringify(summary, (_, value) => isRecord(value)
      ? Object.fromEntries(Object.keys(value).sort().map((key) => [key, value[key]])) : value, 2);
    await writeFile(QUALITY_LARGE_SET_SUMMARY, `${pretty}\n`);
  }
}
