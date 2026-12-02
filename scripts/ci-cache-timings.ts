#!/usr/bin/env bun
// Times Rust cache benchmark phases and compares CI job and step durations before and after a change.
import { existsSync, readFileSync, writeFileSync } from 'node:fs';

export type MbxCounts = { hits: number; misses: number; unconsulted: number; bypasses: number; avoidedSeconds: number };
export type Phase = { phase: string; tool: string; seconds: number; ok: boolean; mbx?: MbxCounts };
export type RunTiming = { id: number; sha: string; created: string; wall: number; jobs: Record<string, number>; steps: Record<string, number> };

const RUST_STEP = /\b(cargo|clippy|rust|wasm|test|build|lint|native|bindings|extensions|mbx|Swatinem\/rust-cache|mr-boxington)\b/i;

export function median(values: number[]): number {
  if (values.length === 0) return NaN;
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

/** Nearest-rank percentile. */
export function percentile(values: number[], p: number): number {
  if (values.length === 0) return NaN;
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.min(sorted.length, Math.max(1, Math.ceil((p / 100) * sorted.length))) - 1];
}

export function formatSeconds(seconds: number): string {
  if (!Number.isFinite(seconds)) return '-';
  const whole = Math.round(seconds);
  return whole < 60 ? `${whole}s` : `${Math.floor(whole / 60)}m ${String(whole % 60).padStart(2, '0')}s`;
}

export function percentChange(before: number, after: number): string {
  if (!Number.isFinite(before) || !Number.isFinite(after) || before === 0) return '-';
  const change = ((after - before) / before) * 100;
  return `${change > 0 ? '+' : ''}${change.toFixed(1)}%`;
}

export function markdownTable(headers: string[], rows: string[][]): string {
  const line = (cells: string[]) => `| ${cells.map((cell) => cell.replace(/\|/g, '\\|')).join(' | ')} |`;
  return [line(headers), line(headers.map(() => '---')), ...rows.map(line)].join('\n');
}

export function mbxDelta(before: any, after: any): MbxCounts | undefined {
  const a = after?.savings?.compilations;
  if (!a) return undefined;
  const b = before?.savings?.compilations ?? {};
  const diff = (key: string) => (a[key] ?? 0) - (b[key] ?? 0);
  const avoided = (after.savings.estimated_compiler_ns_avoided ?? 0) - (before?.savings?.estimated_compiler_ns_avoided ?? 0);
  return { hits: diff('hits'), misses: diff('misses'), unconsulted: diff('unconsulted'), bypasses: diff('bypasses'), avoidedSeconds: avoided / 1e9 };
}

const status = (phase: Phase | undefined) => (phase === undefined ? '-' : phase.ok ? formatSeconds(phase.seconds) : `failed after ${formatSeconds(phase.seconds)}`);
const counts = (phase: Phase | undefined) => (phase?.mbx ? [String(phase.mbx.hits), String(phase.mbx.misses), formatSeconds(phase.mbx.avoidedSeconds)] : ['-', '-', '-']);

export function phaseTable(phases: Phase[]): string {
  return markdownTable(
    ['Phase', 'Tool', 'Wall', 'mbx hits', 'mbx misses', 'Compiler time avoided'],
    phases.map((phase) => [phase.phase, phase.tool, status(phase), ...counts(phase)])
  );
}

export function joinPhases(cargo: Phase[], mbx: Phase[]): { phase: string; cargo?: Phase; mbx?: Phase }[] {
  const names = [...new Set([...cargo, ...mbx].map(({ phase }) => phase))];
  return names.map((phase) => ({ phase, cargo: cargo.find((p) => p.phase === phase), mbx: mbx.find((p) => p.phase === phase) }));
}

export function compareTable(cargo: Phase[], mbx: Phase[]): string {
  return markdownTable(
    ['Phase', 'cargo', 'mbx', 'Change', 'mbx hits', 'mbx misses', 'Compiler time avoided'],
    joinPhases(cargo, mbx).map((row) => [
      row.phase,
      status(row.cargo),
      status(row.mbx),
      row.cargo?.ok && row.mbx?.ok ? percentChange(row.cargo.seconds, row.mbx.seconds) : '-',
      ...counts(row.mbx),
    ])
  );
}

const seconds = (start?: string | null, end?: string | null) => (start && end ? (Date.parse(end) - Date.parse(start)) / 1000 : NaN);

export function stepKey(job: string, step: string): string {
  const name = step.replace(/^(Run|Post Run) (Swatinem\/rust-cache|jdx\/mr-boxington-action)@\S+.*$/, (_, phase) => `${phase === 'Run' ? 'Restore' : 'Save'} Rust cache`);
  return `${job} / ${name}`;
}

export function runTiming(run: any, jobs: any[], steps = RUST_STEP): RunTiming {
  const timing: RunTiming = { id: run.id, sha: run.head_sha, created: run.created_at, wall: seconds(run.run_started_at ?? run.created_at, run.updated_at), jobs: {}, steps: {} };
  for (const job of jobs) {
    if (job.conclusion !== 'success') continue;
    timing.jobs[job.name] = seconds(job.started_at, job.completed_at);
    for (const step of job.steps ?? []) {
      if (step.conclusion !== 'success' || !steps.test(step.name)) continue;
      const key = stepKey(job.name, step.name);
      timing.steps[key] = (timing.steps[key] ?? 0) + seconds(step.started_at, step.completed_at);
    }
  }
  return timing;
}

function collect(runs: RunTiming[], pick: (run: RunTiming) => Record<string, number>): Map<string, number[]> {
  const samples = new Map<string, number[]>();
  for (const run of runs) {
    for (const [key, value] of Object.entries(pick(run))) {
      if (Number.isFinite(value)) samples.set(key, [...(samples.get(key) ?? []), value]);
    }
  }
  return samples;
}

export function durationTable(label: string, before: Map<string, number[]>, after: Map<string, number[]>): string {
  const keys = [...new Set([...before.keys(), ...after.keys()])].sort();
  return markdownTable(
    [label, 'Before n', 'Before median', 'Before p90', 'After n', 'After median', 'After p90', 'Median change', 'p90 change'],
    keys.map((key) => {
      const b = before.get(key) ?? [];
      const a = after.get(key) ?? [];
      return [
        key,
        String(b.length), formatSeconds(median(b)), formatSeconds(percentile(b, 90)),
        String(a.length), formatSeconds(median(a)), formatSeconds(percentile(a, 90)),
        percentChange(median(b), median(a)), percentChange(percentile(b, 90), percentile(a, 90)),
      ];
    })
  );
}

export function runsReport(before: RunTiming[], after: RunTiming[]): string {
  const wall = (run: RunTiming) => ({ 'Workflow run': run.wall });
  return [
    `Before: ${before.length} runs; after: ${after.length} runs.`,
    durationTable('Run', collect(before, wall), collect(after, wall)),
    durationTable('Job', collect(before, (run) => run.jobs), collect(after, (run) => run.jobs)),
    durationTable('Rust step', collect(before, (run) => run.steps), collect(after, (run) => run.steps)),
  ].join('\n\n');
}

function gh(path: string): any {
  for (let attempt = 0; ; attempt++) {
    const result = Bun.spawnSync(['gh', 'api', '-H', 'Accept: application/vnd.github+json', path], { stdout: 'pipe', stderr: 'pipe' });
    if (result.exitCode === 0) return JSON.parse(result.stdout.toString());
    const error = result.stderr.toString();
    if (attempt < 3 && /rate limit|HTTP 429|HTTP 5\d\d/i.test(error)) {
      const wait = 30 * 2 ** attempt;
      console.error(`gh api ${path.split('?')[0]}: ${error.trim().split('\n')[0]}; retrying in ${wait}s`);
      Bun.sleepSync(wait * 1000);
      continue;
    }
    throw new Error(`gh api ${path.split('?')[0]} failed: ${error.trim()}`);
  }
}

function resolveDate(repo: string, value: string): string {
  if (/^[0-9a-f]{7,40}$/i.test(value)) return gh(`repos/${repo}/commits/${value}`).commit.committer.date;
  if (Number.isNaN(Date.parse(value))) throw new Error(`not a commit SHA or date: ${value}`);
  return new Date(value).toISOString().replace(/\.000Z$/, 'Z');
}

function listRuns(repo: string, workflow: string, branch: string, created: string, limit: number): any[] {
  const runs: any[] = [];
  for (let page = 1; runs.length < limit; page++) {
    const query = new URLSearchParams({ branch, status: 'success', event: 'push', created, per_page: String(Math.min(100, limit)), page: String(page) });
    const batch = gh(`repos/${repo}/actions/workflows/${workflow}/runs?${query}`).workflow_runs ?? [];
    runs.push(...batch);
    if (batch.length < Math.min(100, limit)) break;
  }
  return runs.slice(0, limit);
}

function listJobs(repo: string, run: number): any[] {
  const jobs: any[] = [];
  for (let page = 1; ; page++) {
    const body = gh(`repos/${repo}/actions/runs/${run}/jobs?filter=latest&per_page=100&page=${page}`);
    jobs.push(...(body.jobs ?? []));
    if (jobs.length >= (body.total_count ?? 0) || (body.jobs ?? []).length === 0) return jobs;
  }
}

function flags(args: string[]): Record<string, string> {
  const out: Record<string, string> = {};
  for (let i = 0; i < args.length; i++) {
    if (!args[i].startsWith('--')) throw new Error(`unexpected argument: ${args[i]}`);
    out[args[i].slice(2)] = args[++i] ?? '';
  }
  return out;
}

const readPhases = (file: string): Phase[] => (existsSync(file) ? JSON.parse(readFileSync(file, 'utf8')) : []);

function mbxStats(): any {
  if (!Bun.which('mbx')) return undefined;
  const result = Bun.spawnSync(['mbx', 'stats', '--json'], { stdout: 'pipe', stderr: 'inherit' });
  return result.exitCode === 0 ? JSON.parse(result.stdout.toString()) : undefined;
}

async function time(args: string[]): Promise<number> {
  const split = args.indexOf('--');
  const options = flags(args.slice(0, split));
  const command = args.slice(split + 1);
  if (split < 0 || command.length === 0 || !options.phase || !options.tool || !options.out) {
    throw new Error('usage: time --phase <name> --tool <name> --out <file.json> -- <command...>');
  }
  const before = mbxStats();
  const start = performance.now();
  const exitCode = await Bun.spawn(command, { stdio: ['inherit', 'inherit', 'inherit'] }).exited;
  const phase: Phase = { phase: options.phase, tool: options.tool, seconds: (performance.now() - start) / 1000, ok: exitCode === 0 };
  const mbx = before && mbxDelta(before, mbxStats());
  if (mbx) phase.mbx = mbx;
  writeFileSync(options.out, `${JSON.stringify([...readPhases(options.out), phase], null, 2)}\n`);
  console.error(`${phase.phase} (${phase.tool}): ${formatSeconds(phase.seconds)}${mbx ? `, ${mbx.hits} hits, ${mbx.misses} misses` : ''}`);
  return exitCode;
}

function runs(args: string[]): string {
  const options = flags(args);
  if (!options.workflow || !options.before || !options.after) {
    throw new Error('usage: runs --workflow <file.yml> --before <sha|date> --after <sha|date> [--branch main] [--limit 20] [--repo openooxml/betteroffice] [--steps <regex>]');
  }
  const repo = options.repo ?? 'openooxml/betteroffice';
  const branch = options.branch ?? 'main';
  const limit = Number(options.limit ?? 20);
  const steps = options.steps ? new RegExp(options.steps, 'i') : RUST_STEP;
  const sides = [`<${resolveDate(repo, options.before)}`, `>=${resolveDate(repo, options.after)}`].map((created) =>
    listRuns(repo, options.workflow, branch, created, limit).map((run) => runTiming(run, listJobs(repo, run.id), steps))
  );
  return runsReport(sides[0], sides[1]);
}

if (import.meta.main) {
  const [mode, ...args] = process.argv.slice(2);
  try {
    if (mode === 'time') process.exit(await time(args));
    else if (mode === 'report' && args.length === 1) console.log(phaseTable(readPhases(args[0])));
    else if (mode === 'compare' && args.length === 2) console.log(compareTable(readPhases(args[0]), readPhases(args[1])));
    else if (mode === 'runs') console.log(runs(args));
    else throw new Error('usage: ci-cache-timings.ts time|report <file>|compare <cargo.json> <mbx.json>|runs ...');
  } catch (error) {
    console.error((error as Error).message);
    process.exit(2);
  }
}
