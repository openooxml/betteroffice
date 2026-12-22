// Runs bun test --coverage over the xlsx, pptx and vsdx packages and prints one
// line-coverage row per package. Report-only: no floor is enforced. packages/docx is
// left out: bun's coverage run over its tests ended without an exit code or a report.
import { spawnSync } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

export const PACKAGES = ['xlsx', 'pptx', 'vsdx'] as const;

export interface FileCoverage {
  path: string;
  lines: number;
  hitLines: number;
  functions: number;
  hitFunctions: number;
}

export interface CoverageSummary {
  files: number;
  lines: number;
  hitLines: number;
  functions: number;
  hitFunctions: number;
}

export function parseLcov(text: string): FileCoverage[] {
  const files: FileCoverage[] = [];
  let current: FileCoverage | undefined;
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.trim();
    if (line.startsWith('SF:')) {
      current = { path: line.slice(3), lines: 0, hitLines: 0, functions: 0, hitFunctions: 0 };
    } else if (current === undefined) {
      continue;
    } else if (line.startsWith('LF:')) {
      current.lines = Number(line.slice(3));
    } else if (line.startsWith('LH:')) {
      current.hitLines = Number(line.slice(3));
    } else if (line.startsWith('FNF:')) {
      current.functions = Number(line.slice(4));
    } else if (line.startsWith('FNH:')) {
      current.hitFunctions = Number(line.slice(4));
    } else if (line === 'end_of_record') {
      files.push(current);
      current = undefined;
    }
  }
  return files;
}

export function summarize(files: FileCoverage[]): CoverageSummary {
  const summary: CoverageSummary = { files: files.length, lines: 0, hitLines: 0, functions: 0, hitFunctions: 0 };
  for (const file of files) {
    summary.lines += file.lines;
    summary.hitLines += file.hitLines;
    summary.functions += file.functions;
    summary.hitFunctions += file.hitFunctions;
  }
  return summary;
}

export function combine(summaries: CoverageSummary[]): CoverageSummary {
  const combined: CoverageSummary = { files: 0, lines: 0, hitLines: 0, functions: 0, hitFunctions: 0 };
  for (const summary of summaries) {
    combined.files += summary.files;
    combined.lines += summary.lines;
    combined.hitLines += summary.hitLines;
    combined.functions += summary.functions;
    combined.hitFunctions += summary.hitFunctions;
  }
  return combined;
}

export function percent(hit: number, total: number): string {
  return total === 0 ? '-' : `${((hit / total) * 100).toFixed(1)}%`;
}

export function formatTable(rows: { name: string; summary: CoverageSummary }[]): string {
  const nameWidth = Math.max(7, ...rows.map((row) => row.name.length));
  const cell = (value: string, width: number) => value.padStart(width);
  const header = `${'package'.padEnd(nameWidth)} ${cell('files', 5)} ${cell('lines', 13)} ${cell('functions', 13)}`;
  const body = rows.map(({ name, summary: s }) =>
    [
      name.padEnd(nameWidth),
      cell(String(s.files), 5),
      cell(`${percent(s.hitLines, s.lines)} (${s.hitLines}/${s.lines})`, 13),
      cell(`${percent(s.hitFunctions, s.functions)} (${s.hitFunctions}/${s.functions})`, 13),
    ].join(' ')
  );
  return [header, ...body].join('\n');
}

if (import.meta.main) {
  const rows: { name: string; summary: CoverageSummary }[] = [];
  const failures: string[] = [];
  for (const pkg of PACKAGES) {
    const dir = await mkdtemp(join(tmpdir(), `bo-coverage-${pkg}-`));
    const prefix = `packages/${pkg}/src/`;
    const run = spawnSync(
      'bun',
      ['test', '--isolate', '--coverage', '--coverage-reporter=lcov', '--coverage-dir', dir, prefix],
      { encoding: 'utf8', maxBuffer: 256 * 1024 * 1024 }
    );
    let files: FileCoverage[] = [];
    try {
      files = parseLcov(await readFile(join(dir, 'lcov.info'), 'utf8')).filter(
        (file) => file.path.startsWith(prefix) && !file.path.includes('/generated/')
      );
      if (files.length === 0) failures.push(`${pkg}: no lcov.info records under ${prefix}`);
    } catch {
      failures.push(`${pkg}: no lcov.info written`);
    }
    await rm(dir, { recursive: true, force: true });
    if (run.status !== 0) {
      const reason = run.status ?? run.error?.message ?? run.signal;
      failures.push(`${pkg}: bun test exited ${reason}\n${run.stdout}\n${run.stderr}`);
    }
    rows.push({ name: `packages/${pkg}/src`, summary: summarize(files) });
  }
  console.log(formatTable([...rows, { name: 'total', summary: combine(rows.map((row) => row.summary)) }]));
  console.log('\nreport-only: no coverage floor is enforced.');
  console.log('Files that no test loads are not counted. packages/docx is not measured.');
  if (failures.length > 0) {
    for (const failure of failures) console.error(failure);
    process.exit(1);
  }
}
