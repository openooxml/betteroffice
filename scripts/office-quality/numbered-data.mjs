import { isFailureClass } from './failures.mjs';

/** @typedef {'docx' | 'pptx' | 'xlsx'} NumberedFormat */
/** @typedef {{similarity: (number | null)[], pages: (number | null)[], reference_pages: (number | null)[], timing_ms: (number | null)[], status: string[]}} NumberedColumns */
/** @typedef {{token: string, pages: number}} NumberedImages */
/** @typedef {Partial<Record<NumberedFormat, Record<string, NumberedImages>>>} ImageManifest */
/** @typedef {{schema: 1, commit: string, run_url: string, formats: Record<NumberedFormat, NumberedColumns>, images?: ImageManifest}} CompactNumbered */

export const FORMATS = /** @type {const} */ (['docx', 'pptx', 'xlsx']);
export const NUMBERED_COLUMNS = ['similarity', 'pages', 'reference_pages', 'timing_ms', 'status'];
const RUN_URL = /^(https:\/\/github\.com\/(?!\.+\/)[\w.-]+\/(?!\.+\/)[\w.-]+\/actions\/runs\/([1-9]\d*))(?:\/attempts\/([1-9]\d*))?$/;
const validAttempt = (value) => typeof value === 'string' && value[0] !== '0' && value.length > 0 && !/\D/.test(value);

export const roundSimilarity = (value) => Math.round(value * 1e4) / 1e4 + 0;
export const similarityValue = (value) => Number.isFinite(value) && Math.abs(value) <= 1;
export const countValue = (value) => Number.isSafeInteger(value) && value >= 0;
export const numberedStatus = (value) => value === 'scored' || value === 'other' || isFailureClass(value);
export const nullable = (valid, value) => value === null || valid(value);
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
  if (!exactFields(value, fields) || value.schema !== 1 ||
      typeof value.commit !== 'string' || value.commit.length !== 40 || !/^[a-f0-9]{40}$/.test(value.commit) ||
      normalizedRun(value.run_url) === null || !exactFields(value.formats, FORMATS)) invalid();
  for (const format of FORMATS) {
    const columns = value.formats[format];
    if (!exactFields(columns, NUMBERED_COLUMNS) || !Array.isArray(columns.status) ||
        !NUMBERED_COLUMNS.every((key) => Array.isArray(columns[key]) && columns[key].length === columns.status.length)) invalid();
    const { similarity, pages, reference_pages, timing_ms, status } = columns;
    for (let index = 0; index < status.length; index += 1) {
      const score = similarity[index];
      if (!numberedStatus(status[index]) || (status[index] === 'scored') !== (score !== null) ||
          !nullable((number) => similarityValue(number) && roundSimilarity(number) === number, score) ||
          !nullable(countValue, pages[index]) || !nullable(countValue, reference_pages[index]) ||
          !nullable(countValue, timing_ms[index])) invalid();
    }
  }
  if (fields.includes('images')) validateImages(value.images, value.formats);
  return value;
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
  }
}
