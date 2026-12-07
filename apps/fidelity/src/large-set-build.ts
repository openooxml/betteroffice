import { mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { assertNumberedMatchesAggregate, parseCompactNumbered } from '../../../scripts/office-quality/numbered-data.mjs';
import { largeSetTables } from '../../../scripts/office-quality/readme.mjs';
import { parseLargeSet } from '../../../shared/large-set';

const readmePath = new URL('../../../README.md', import.meta.url);
const numberedFile = 'large-set-numbered.json';
const missing = (error: unknown) => error instanceof Error && 'code' in error && error.code === 'ENOENT';

export function buildLargeSetHeadline(aggregate: unknown, readme: string) {
  const summary = parseLargeSet(aggregate);
  if (!summary) throw new Error('Invalid large-set.json');
  const { tables } = largeSetTables(aggregate, { readme });
  return { ...summary, tables };
}

export async function writeLargeSet(source: string, target: string): Promise<void> {
  const output = dirname(target);
  const numberedTarget = join(output, numberedFile);
  const sourceText = await readFile(source, 'utf8').catch((error: unknown) => {
    if (missing(error)) return null;
    throw error;
  });
  if (sourceText === null) {
    await Promise.all([rm(target, { force: true }), rm(numberedTarget, { force: true })]);
    return;
  }

  const numberedText = await readFile(join(dirname(source), numberedFile), 'utf8').catch((error: unknown) => {
    if (missing(error)) throw new Error('Missing large-set-numbered.json for large-set.json');
    throw error;
  });
  const aggregate = JSON.parse(sourceText);
  const numbered = parseCompactNumbered(numberedText);
  assertNumberedMatchesAggregate(numbered, aggregate);
  const headline = buildLargeSetHeadline(aggregate, await readFile(readmePath, 'utf8'));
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
