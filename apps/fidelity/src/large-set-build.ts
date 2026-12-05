import { mkdir, rm, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { readLargeSetFile } from '../../../shared/large-set-file';

export async function writeLargeSet(source: string, target: string): Promise<void> {
  const summary = readLargeSetFile(source);
  if (!summary) {
    await rm(target, { force: true });
    return;
  }
  await mkdir(dirname(target), { recursive: true });
  await writeFile(target, summary);
}

if (import.meta.main) {
  await writeLargeSet(
    join(import.meta.dir, '../../../scripts/office-quality/large-set.json'),
    join(import.meta.dir, '../dist/large-set.json'),
  );
}
