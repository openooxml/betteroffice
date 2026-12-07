import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { assertNumberedMatchesAggregate, parseCompactNumbered } from '../../../scripts/office-quality/numbered-data.mjs';
import { largeSetTables } from '../../../scripts/office-quality/readme.mjs';
import { parseLargeSet } from '../../../shared/large-set';

const readmePath = new URL('../../../README.md', import.meta.url);
const numberedFile = 'large-set-numbered.json';
const aggregateFields = ['schema_version', 'commit', 'source_sha', 'run_kind', 'run_date', 'run_url', 'run_attempt', 'formats'];
const missing = (error: unknown) => error instanceof Error && 'code' in error && error.code === 'ENOENT';

export function buildLargeSetHeadline(aggregate: unknown, readme: string) {
  const summary = parseLargeSet(aggregate);
  if (!summary) throw new Error('Invalid large-set.json');
  const fields = Object.entries(aggregate as Record<string, unknown>).filter(([key]) => aggregateFields.includes(key));
  const { tables } = largeSetTables(Object.fromEntries(fields), { readme });
  return { ...summary, tables };
}

export async function writeLargeSet(source: string, target: string): Promise<void> {
  const output = dirname(target);
  const numberedTarget = join(output, numberedFile);
  const clear = () => Promise.all([rm(target, { force: true }), rm(numberedTarget, { force: true })]);
  const sourceText = await readFile(source, 'utf8').catch((error: unknown) => {
    if (missing(error)) return null;
    throw error;
  });
  if (sourceText === null) {
    await clear();
    return;
  }

  let aggregate;
  let headline;
  try {
    aggregate = JSON.parse(sourceText);
    headline = buildLargeSetHeadline(aggregate, await readFile(readmePath, 'utf8'));
  } catch (error) {
    await clear();
    if (error instanceof SyntaxError) throw new Error('Invalid large-set.json', { cause: error });
    throw error;
  }
  const numberedText = await readFile(join(dirname(source), numberedFile), 'utf8').catch((error: unknown) => {
    if (missing(error)) throw new Error('Missing large-set-numbered.json for large-set.json');
    throw error;
  });
  const numbered = parseCompactNumbered(numberedText);
  assertNumberedMatchesAggregate(numbered, aggregate);
  await mkdir(output, { recursive: true });
  await Promise.all([
    writeFile(target, JSON.stringify(headline)),
    writeFile(numberedTarget, JSON.stringify(numbered) + '\n'),
  ]);
}

if (import.meta.main) {
  await writeLargeSet(
    join(import.meta.dir, '../../../scripts/office-quality/large-set.json'),
    join(import.meta.dir, '../dist/large-set.json'),
  ).catch((error: Error) => {
    console.error(`Large-set build failed: ${error.message}`);
    process.exitCode = 1;
  });
}
