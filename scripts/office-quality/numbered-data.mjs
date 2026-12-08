import { isFailureClass } from './failures.mjs';

/** @typedef {'docx' | 'pptx' | 'xlsx'} NumberedFormat */
/** @typedef {{similarity: (number | null)[], pages: (number | null)[], reference_pages: (number | null)[], timing_ms: (number | null)[], status: string[]}} NumberedColumns */
/** @typedef {NumberedColumns & {libreoffice_similarity: (number | null)[], libreoffice_pages: (number | null)[], libreoffice_timing_ms: (number | null)[], libreoffice_status: (string | null)[]}} VisualColumns */
/** @typedef {VisualColumns & {recalc_correct: (number | null)[], recalc_total: (number | null)[], recalc_ms: (number | null)[], recalc_status: (string | null)[], libreoffice_recalc_correct: (number | null)[], libreoffice_recalc_total: (number | null)[], libreoffice_recalc_ms: (number | null)[], libreoffice_recalc_status: (string | null)[]}} WorkbookColumns */
/** @typedef {{token: string, pages: number}} NumberedImages */
/** @typedef {Partial<Record<NumberedFormat, Record<string, NumberedImages>>>} ImageManifest */
/** @typedef {{commit: string, run_url: string, images?: ImageManifest} & ({schema: 1, formats: Record<NumberedFormat, NumberedColumns>} | {schema: 2, formats: {docx: VisualColumns, pptx: VisualColumns, xlsx: WorkbookColumns}})} CompactNumbered */

export const FORMATS = /** @type {const} */ (['docx', 'pptx', 'xlsx']);
export const NUMBERED_COLUMNS = ['similarity', 'pages', 'reference_pages', 'timing_ms', 'status'];
const VISUAL_COLUMNS = [...NUMBERED_COLUMNS, 'libreoffice_similarity', 'libreoffice_pages', 'libreoffice_timing_ms', 'libreoffice_status'];
const RECALC_COLUMNS = ['recalc_correct', 'recalc_total', 'recalc_ms', 'recalc_status'];
const WORKBOOK_COLUMNS = [...VISUAL_COLUMNS, ...RECALC_COLUMNS, ...RECALC_COLUMNS.map((key) => `libreoffice_${key}`)];
export const numberedColumns = (schema, format) => schema === 1 ? NUMBERED_COLUMNS : format === 'xlsx' ? WORKBOOK_COLUMNS : VISUAL_COLUMNS;
const RUN_URL = /^(https:\/\/github\.com\/(?!\.+\/)[\w.-]+\/(?!\.+\/)[\w.-]+\/actions\/runs\/([1-9]\d*))(?:\/attempts\/([1-9]\d*))?$/;
const validAttempt = (value) => typeof value === 'string' && value[0] !== '0' && value.length > 0 && !/\D/.test(value);

export const roundSimilarity = (value) => Math.round(value * 1e4) / 1e4 + 0;
export const similarityValue = (value) => Number.isFinite(value) && Math.abs(value) <= 1;
export const countValue = (value) => Number.isSafeInteger(value) && value >= 0;
export const numberedStatus = (value) => value === 'scored' || value === 'other' || isFailureClass(value);
export const nullable = (valid, value) => value === null || valid(value);
export const validRecalc = (status, correct, total, ms, validMs) =>
  status === null ? correct === null && total === null && ms === null :
    countValue(correct) && countValue(total) && correct <= total &&
    (status === 'ok' ? total >= 1 && nullable(validMs, ms) : status === 'failed' && correct === 0 && ms === null);
export const isImageToken = (value) => typeof value === 'string' && value.length === 32 && /^[a-f0-9]{32}$/.test(value);

export function exactFields(value, fields) {
  return value !== null && typeof value === 'object' && Object.getPrototypeOf(value) === Object.prototype &&
    Reflect.ownKeys(value).length === fields.length && fields.every((key) => {
      const property = Object.getOwnPropertyDescriptor(value, key);
      return property?.enumerable && Object.hasOwn(property, 'value');
    });
}

function matchRun(value) {
  const match = typeof value === 'string' && RUN_URL.exec(value);
  return match && match[0] === value ? match : null;
}

/** @param {unknown} value */
export function numberedRunKey(value) {
  const match = matchRun(value);
  return match?.[3] ? `${match[2]}-${match[3]}` : null;
}

function normalizedRun(value, attempt) {
  const match = matchRun(value);
  if (!match) return null;
  const [, run, , suffix] = match;
  if (attempt !== undefined && (!validAttempt(attempt) || (suffix !== undefined && suffix !== attempt))) return null;
  const resolved = suffix ?? attempt;
  return resolved === undefined ? null : `${run}/attempts/${resolved}`;
}

function invalid() {
  throw new Error('Invalid large-set-numbered.json');
}

/** @param {string} text */
export function parseCompactNumbered(text) {
  if (typeof text !== 'string') invalid();
  let value;
  try {
    value = JSON.parse(text);
  } catch {
    invalid();
  }
  return validateCompactNumbered(value);
}

/** @returns {CompactNumbered} */
export function validateCompactNumbered(value) {
  const fields = ['schema', 'commit', 'run_url', 'formats'];
  if (value && Object.hasOwn(value, 'images')) fields.push('images');
  if (!exactFields(value, fields) || ![1, 2].includes(value.schema) ||
      typeof value.commit !== 'string' || value.commit.length !== 40 || !/^[a-f0-9]{40}$/.test(value.commit) ||
      normalizedRun(value.run_url) === null || !exactFields(value.formats, FORMATS)) invalid();
  for (const format of FORMATS) {
    const columns = value.formats[format];
    const keys = numberedColumns(value.schema, format);
    if (!exactFields(columns, keys) || !Array.isArray(columns.status) ||
        !keys.every((key) => Array.isArray(columns[key]) && columns[key].length === columns.status.length)) invalid();
    const validSimilarity = (number) => similarityValue(number) && roundSimilarity(number) === number;
    for (let index = 0; index < columns.status.length; index += 1) {
      if (!numberedStatus(columns.status[index]) ||
          !validVisual(columns.status[index], columns.similarity[index], columns.pages[index], columns.timing_ms[index], validSimilarity, countValue) ||
          !nullable(countValue, columns.reference_pages[index])) invalid();
      if (value.schema === 1) continue;
      if (!validVisual(columns.libreoffice_status[index], columns.libreoffice_similarity[index], columns.libreoffice_pages[index],
        columns.libreoffice_timing_ms[index], validSimilarity, countValue)) invalid();
      if (format === 'xlsx' && (
        !validRecalc(columns.recalc_status[index], columns.recalc_correct[index], columns.recalc_total[index], columns.recalc_ms[index], countValue) ||
        !validRecalc(columns.libreoffice_recalc_status[index], columns.libreoffice_recalc_correct[index],
          columns.libreoffice_recalc_total[index], columns.libreoffice_recalc_ms[index], countValue)
      )) invalid();
    }
  }
  if (fields.includes('images')) validateImages(value.images, value.formats);
  return value;
}

export function validVisual(status, score, pages, ms, validSimilarity, validMs) {
  return nullable(numberedStatus, status) && (status === 'scored') === (score !== null) &&
    nullable(validSimilarity, score) && nullable(countValue, pages) && nullable(validMs, ms);
}

function validateImages(images, formats) {
  if (!images || !exactFields(images, Object.keys(images)) ||
      !Object.keys(images).every((format) => FORMATS.includes(format))) invalid();
  const tokens = new Set();
  for (const [format, entries] of Object.entries(images)) {
    if (!entries || !exactFields(entries, Object.keys(entries))) invalid();
    const { pages, reference_pages, status } = formats[format];
    for (const [rank, image] of Object.entries(entries)) {
      const n = Number(rank);
      if (!Number.isSafeInteger(n) || n < 1 || String(n) !== rank || status[n - 1] !== 'scored' ||
          !exactFields(image, ['token', 'pages']) || !isImageToken(image.token) || tokens.has(image.token) ||
          !Number.isSafeInteger(image.pages) || image.pages < 1 ||
          image.pages > Math.min(pages[n - 1] ?? Infinity, reference_pages[n - 1] ?? Infinity)) invalid();
      tokens.add(image.token);
    }
  }
}

/** @param {CompactNumbered} numbered */
export function assertNumberedMatchesAggregate(numbered, aggregate) {
  if (numbered.commit !== aggregate.commit)
    throw new Error('large-set-numbered.json commit does not match large-set.json');
  if (numbered.run_url !== normalizedRun(aggregate.run_url, aggregate.run_attempt))
    throw new Error('large-set-numbered.json run or attempt does not match large-set.json');
  for (const format of FORMATS) {
    const { status } = numbered.formats[format];
    const entry = aggregate.formats?.[format];
    if (status.length !== entry?.samples)
      throw new Error(`large-set-numbered.json ${format} sample count does not match large-set.json`);
    if (status.filter((value) => value === 'scored').length !== entry.fidelity?.commit?.scored)
      throw new Error(`large-set-numbered.json ${format} scored count does not match large-set.json`);
    if (numbered.schema === 1) continue;
    const office = entry.fidelity?.libreoffice;
    if (numbered.formats[format].libreoffice_status.filter((value) => value === 'scored').length !== (office == null ? 0 : office.scored))
      throw new Error(`large-set-numbered.json ${format} LibreOffice scored count does not match large-set.json`);
  }
  if (numbered.schema === 1) return;
  const recalc = aggregate.formats.xlsx.recalc;
  if (!recalc) return;
  const carried = recalc.source_commit !== undefined && recalc.source_commit !== aggregate.commit;
  const engines = /** @type {const} */ ([['commit', 'recalc'], ['libreoffice', 'libreoffice_recalc']]);
  for (const [engine, prefix] of engines) {
    const expected = recalc[engine];
    if (!expected) continue;
    const { [`${prefix}_status`]: status, [`${prefix}_correct`]: correct, [`${prefix}_total`]: total } = numbered.formats.xlsx;
    const workbooks = status.filter((value) => value !== null).length;
    if (carried && workbooks === 0) continue;
    const counts = {
      workbooks,
      correct: correct.reduce((sum, value) => sum + (value ?? 0), 0),
      total: total.reduce((sum, value) => sum + (value ?? 0), 0),
    };
    for (const [metric, count] of Object.entries(counts)) {
      if (count !== expected[metric])
        throw new Error(`large-set-numbered.json xlsx ${engine} recalculation ${metric} does not match large-set.json`);
    }
  }
}
