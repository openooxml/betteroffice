import { exactFields, numberedRunKey } from './numbered-data.mjs';

const RANGES = {
  status: [0, 5],
  page: [0, Number.MAX_SAFE_INTEGER],
  side: [1, 2],
  category: [0, 10],
  script: [0, 4],
  offset_bucket: [0, 4],
  step_category: [0, 10],
  step_bucket: [0, 4],
};
const FIELDS = Object.keys(RANGES);
const DETAILS = FIELDS.slice(1);
const STATUSES = ['None', 'Confirmed', 'Unconfirmed', 'Native page count differed', 'Not comparable', 'Failed'];
const CATEGORIES = ['Unknown', 'Plain text', 'Table row', 'Explicit break', 'Section break',
  'Field', 'Floating object', 'List item', 'Heading or keep chain', 'Footnote', 'Header or footer'];
const SCRIPTS = ['None', 'Latin', 'CJK', 'Right-to-left', 'Mixed'];
const BUCKETS = ['<2 pt', '2–<6 pt', '6–<14 pt', '14–30 pt', '>30 pt', 'No matched line'];

function invalid() {
  throw new Error('Invalid first divergence data');
}

export function validateFirstDivergenceRow(row) {
  if (!exactFields(row, FIELDS) || row.status === null || !FIELDS.every((field) => {
    const value = row[field];
    const [min, max] = RANGES[field];
    return value === null || (Number.isSafeInteger(value) && value >= min && value <= max);
  })) invalid();
  const empty = DETAILS.every((field) => row[field] === null);
  const divergence = ['page', 'side', 'category', 'script'].every((field) => row[field] !== null);
  const offset = ['offset_bucket', 'step_category', 'step_bucket'].map((field) => row[field] !== null);
  if ([0, 4, 5].includes(row.status) ? !empty :
    (row.status !== 3 || !empty) && (!divergence || !offset.every((present) => present === offset[0])))
    invalid();
  return row;
}

export function validateFirstDivergence(value) {
  if (!exactFields(value, ['schema', 'commit', 'run_url', 'docx']) || value.schema !== 1 ||
      typeof value.commit !== 'string' || value.commit.length !== 40 || !/^[a-f0-9]{40}$/.test(value.commit) ||
      numberedRunKey(value.run_url) === null || !exactFields(value.docx, FIELDS) ||
      !Array.isArray(value.docx.status)) invalid();
  const length = value.docx.status.length;
  for (const field of FIELDS) {
    const column = value.docx[field];
    if (!Array.isArray(column) || column.length !== length || Reflect.ownKeys(column).length !== length + 1)
      invalid();
  }
  for (let index = 0; index < length; index += 1) {
    const row = Object.fromEntries(FIELDS.map((field) => {
      const entry = Object.getOwnPropertyDescriptor(value.docx[field], index);
      if (!entry?.enumerable || !Object.hasOwn(entry, 'value')) invalid();
      return [field, entry.value];
    }));
    if (row.status === null) {
      if (!DETAILS.every((field) => row[field] === null)) invalid();
    } else {
      validateFirstDivergenceRow(row);
    }
  }
  return value;
}

function categoryTable(rows, field, title) {
  const counts = CATEGORIES.map(() => BUCKETS.map(() => 0));
  for (const row of rows)
    if (row[field] !== null) counts[row[field]][row.step_bucket ?? BUCKETS.length - 1] += 1;
  return [
    `| ${title} | ${BUCKETS.join(' | ')} |`,
    `| --- | ${BUCKETS.map(() => '---:').join(' | ')} |`,
    ...CATEGORIES.map((label, index) => `| ${label} | ${counts[index].join(' | ')} |`),
  ].join('\n');
}

function countsTable(rows, field, title, labels) {
  const counts = labels.map(() => 0);
  for (const row of rows)
    if (row[field] !== null) counts[row[field]] += 1;
  return [`| ${title} | Documents |`, '| --- | ---: |',
    ...labels.map((label, index) => `| ${label} | ${counts[index]} |`)].join('\n');
}

export function firstDivergenceFiles(ranked, samples) {
  const rows = samples.map((sample) => Object.hasOwn(sample, 'first_divergence')
    ? validateFirstDivergenceRow(sample.first_divergence) : null);
  if (!rows.some((row) => row !== null)) return [];
  const docx = Object.fromEntries(FIELDS.map((field) => [field, rows.map((row) => row?.[field] ?? null)]));
  const { commit, run_url } = ranked;
  const data = validateFirstDivergence({ schema: 1, commit, run_url, docx });
  const forGroup = (include) => rows.filter((row, index) => row && include(ranked.formats.docx[index]));
  const groups = [
    ['Page count differs from Word', forGroup((row) =>
      row.pages !== null && row.reference_pages !== null && row.pages !== row.reference_pages)],
    ['More than 0.15 below LibreOffice', forGroup((row) =>
      row.similarity !== null && row.libreoffice_similarity !== null &&
      row.libreoffice_similarity - row.similarity > 0.15 + Number.EPSILON)],
  ];
  const markdown = ['### DOCX first pagination divergence',
    countsTable(rows.filter(Boolean), 'status', 'Status', STATUSES),
    ...groups.flatMap(([label, group]) => {
      const located = group.filter((row) => row.status === 1 || row.status === 2);
      return [`#### ${label}`,
        countsTable(group, 'status', 'Status', STATUSES),
        categoryTable(located, 'category', 'Break category'),
        categoryTable(located, 'step_category', 'Step category'),
        countsTable(located, 'script', 'Script', SCRIPTS)];
    }),
  ].join('\n\n');
  return [['first-divergence.json', JSON.stringify(data) + '\n'],
    ['first-divergence.md', markdown + '\n']];
}
