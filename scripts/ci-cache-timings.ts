#!/usr/bin/env bun
// Times Rust cache benchmark phases and compares CI job and step durations before and after a change.
import { closeSync, constants, fstatSync, openSync, readSync, writeFileSync } from 'node:fs';

export type MbxCounts = { hits: number; misses: number; unconsulted: number; bypasses: number; avoidedSeconds: number };
export type Phase = { phase: string; tool: string; seconds: number; ok: boolean; mbx?: MbxCounts };
export type RunTiming = { id: number; sha: string; created: string; wall: number; jobs: Record<string, number>; steps: Record<string, number> };

const RUST_STEP = /\b(cargo|clippy|rust|wasm|test|build|lint|native|bindings|extensions|mbx|Swatinem\/rust-cache|mr-boxington)\b/i;
const COMMIT_SHA = /^[0-9a-f]{7,40}$/i;
const FILE_LIMIT = 64 * 1024 * 1024;
const TIME_USAGE = 'usage: time --phase <name> --tool <cargo|mbx> --out <file.json> -- <command...>';
const RUNS_USAGE = 'usage: runs --workflow <file.yml|id> --before <sha|date> --after <sha|date> [--branch main] [--limit 20] [--repo openooxml/betteroffice] [--steps <pattern,pattern,...>] (* matches any characters)';
const USAGE = 'usage: ci-cache-timings.ts time|report <file>|compare <cargo.json> <mbx.json>|runs ...';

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
  const delta = { hits: diff('hits'), misses: diff('misses'), unconsulted: diff('unconsulted'), bypasses: diff('bypasses'), avoidedSeconds: avoided / 1e9 };
  return Object.values(delta).every(Number.isFinite) ? delta : undefined;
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
  const rows = new Map<string, { phase: string; cargo?: Phase; mbx?: Phase }>();
  for (const [tool, phases] of [['cargo', cargo], ['mbx', mbx]] as const) {
    for (const entry of phases) {
      const { phase } = entry;
      const row = rows.get(phase) ?? { phase, cargo: undefined, mbx: undefined };
      row[tool] ??= entry;
      rows.set(phase, row);
    }
  }
  return [...rows.values()];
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

const seconds = (start?: string | null, end?: string | null) =>
  typeof start === 'string' && typeof end === 'string' ? (Date.parse(end) - Date.parse(start)) / 1000 : NaN;

export function stepKey(job: string, step: string): string {
  const name = step.replace(/^(Run|Post Run) (Swatinem\/rust-cache|jdx\/mr-boxington-action)@\S+.*$/, (_, phase) => `${phase === 'Run' ? 'Restore' : 'Save'} Rust cache`);
  return `${job} / ${name}`;
}

export function runTiming(run: any, jobs: any[], steps = RUST_STEP): RunTiming {
  return measureRun(run, jobs, steps);
}

function measureRun(run: any, jobs: any[], steps: { test(name: string): boolean }): RunTiming {
  const jobDurations = new Map<string, number>();
  const stepDurations: Record<string, number> = {};
  for (const job of jobs) {
    if (job.conclusion !== 'success') continue;
    const duration = seconds(job.started_at, job.completed_at);
    if (!Number.isFinite(duration)) continue;
    jobDurations.set(job.name, (jobDurations.get(job.name) ?? 0) + duration);
    for (const step of job.steps ?? []) {
      if (step.conclusion !== 'success') continue;
      const duration = seconds(step.started_at, step.completed_at);
      if (!Number.isFinite(duration) || !steps.test(step.name)) continue;
      const key = stepKey(job.name, step.name);
      stepDurations[key] = (stepDurations[key] ?? 0) + duration;
    }
  }
  return { id: run.id, sha: run.head_sha, created: run.created_at, wall: seconds(run.run_started_at ?? run.created_at, run.updated_at), jobs: Object.fromEntries(jobDurations), steps: stepDurations };
}

function collect(runs: RunTiming[], pick: (run: RunTiming) => Record<string, number>): Map<string, number[]> {
  const samples = new Map<string, number[]>();
  for (const run of runs) {
    for (const [key, value] of Object.entries(pick(run))) {
      if (!Number.isFinite(value)) continue;
      const values = samples.get(key);
      if (values) values.push(value);
      else samples.set(key, [value]);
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

function resolveDate(repo: string, branch: string, value: string): number {
  let sha = value.toLowerCase();
  if (sha.length < 40) {
    try {
      sha = gh(`repos/${repo}/commits/${sha}`).sha;
    } catch (error) {
      throw new Error(`could not resolve ${value}; provide an ISO date\n${(error as Error).message}`);
    }
  }
  let earliest = Infinity;
  for (let page = 1; ; page++) {
    const query = new URLSearchParams({ branch, event: 'push', head_sha: sha, per_page: '100', page: String(page) });
    const body = gh(`repos/${repo}/actions/runs?${query}`);
    const batch = body.workflow_runs ?? [];
    for (const run of batch) {
      if (run.head_sha !== sha || run.head_branch !== branch || run.event !== 'push') continue;
      const created = Date.parse(run.created_at);
      if (created < earliest) earliest = created;
    }
    if (batch.length < 100 || page * 100 >= body.total_count) break;
  }
  if (!Number.isFinite(earliest)) throw new Error(`no workflow runs found for ${value}; provide an ISO date`);
  return earliest;
}

function parseDate(value: string): number {
  const date = Date.parse(value);
  if (Number.isNaN(date)) throw new Error(`not a commit SHA or date: ${value}`);
  return date;
}

function checkCutoffs(before: number, after: number): void {
  if (before > after) throw new Error('--before must be at or before --after');
}

function listRuns(repo: string, workflow: string, branch: string, created: string, limit: number, includeDispatch: boolean): any[] {
  const runs: any[] = [];
  const seen = new Set<number>();
  const perPage = Math.min(100, limit);
  for (let page = 1; runs.length < limit; page++) {
    const query = new URLSearchParams({ branch, status: 'success', created, per_page: String(perPage), page: String(page) });
    if (!includeDispatch) query.set('event', 'push');
    const batch = gh(`repos/${repo}/actions/workflows/${workflow}/runs?${query}`).workflow_runs ?? [];
    for (const run of batch) {
      if (includeDispatch && run.event !== 'push' && run.event !== 'workflow_dispatch') continue;
      if (seen.has(run.id)) continue;
      seen.add(run.id);
      runs.push(run);
    }
    if (batch.length < perPage) break;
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

function flagError(arg: string, usage: string): never {
  const reason = arg.startsWith('-') ? 'unknown flag' : 'unexpected argument:';
  throw new Error(`${reason} ${arg}\n${usage}`);
}

function flags(args: string[], allowed: string[], usage: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (let i = 0; i < args.length; i++) {
    const arg = args[i];
    if (!arg.startsWith('--') || !allowed.includes(arg.slice(2))) flagError(arg, usage);
    const value = args[++i];
    if (!value || value.startsWith('--')) throw new Error(`missing value for ${arg}\n${usage}`);
    out[arg.slice(2)] = value;
  }
  return out;
}

function readPhases(file: string, next?: Pick<Phase, 'phase' | 'tool'>): Phase[] {
  let fd: number;
  try {
    fd = openSync(file, constants.O_RDONLY | constants.O_NONBLOCK);
  } catch (error) {
    if (next && (error as NodeJS.ErrnoException).code === 'ENOENT') return [];
    throw error;
  }
  let parsed: unknown;
  try {
    const stat = fstatSync(fd);
    if (!stat.isFile()) throw new Error(`${file}: expected a regular file`);
    const tooLarge = `${file}: too large (limit 64 MiB)`;
    if (stat.size > FILE_LIMIT) throw new Error(tooLarge);
    const chunks: Buffer[] = [];
    const chunk = Buffer.allocUnsafe(64 * 1024);
    let remaining = FILE_LIMIT + 1;
    while (remaining > 0) {
      const length = readSync(fd, chunk, 0, Math.min(remaining, chunk.length), null);
      if (length === 0) break;
      chunks.push(Buffer.from(chunk.subarray(0, length)));
      remaining -= length;
    }
    if (remaining === 0) throw new Error(tooLarge);
    parsed = JSON.parse(Buffer.concat(chunks).toString('utf8'));
  } finally {
    closeSync(fd);
  }
  const invalidRows = `${file}: expected a JSON array of phase rows`;
  if (!Array.isArray(parsed) || parsed.some((row) => row === null || typeof row !== 'object' || Array.isArray(row))) {
    throw new Error(invalidRows);
  }
  for (const { phase, tool, seconds, ok, mbx } of parsed) {
    if (typeof phase !== 'string' || phase.length === 0 || (tool !== 'cargo' && tool !== 'mbx') ||
        !Number.isFinite(seconds) || seconds < 0 || typeof ok !== 'boolean') {
      throw new Error(invalidRows);
    }
    if (mbx !== undefined && (mbx === null || typeof mbx !== 'object' || Object.getPrototypeOf(mbx) !== Object.prototype ||
        ![mbx.hits, mbx.misses, mbx.unconsulted, mbx.bypasses, mbx.avoidedSeconds].every(Number.isFinite))) {
      throw new Error(invalidRows);
    }
  }
  const phases: Phase[] = parsed;
  const pairs = new Set<string>();
  if (next) pairs.add(JSON.stringify([next.phase, next.tool]));
  for (const { phase, tool } of phases) {
    const pair = JSON.stringify([phase, tool]);
    if (pairs.has(pair)) throw new Error(`${file}: duplicate phase and tool: ${phase} (${tool})`);
    pairs.add(pair);
  }
  return phases;
}

function readToolPhases(file: string, expected: string): Phase[] {
  const phases = readPhases(file);
  const stray = phases.find(({ tool }) => tool !== expected);
  if (stray) throw new Error(`${file}: expected tool ${expected}, found ${stray.tool}`);
  return phases;
}

function mbxStats(): any {
  if (!Bun.which('mbx')) return undefined;
  try {
    const result = Bun.spawnSync(['mbx', 'stats', '--json'], { stdout: 'pipe', stderr: 'inherit' });
    if (result.exitCode !== 0) return undefined;
    const stats = JSON.parse(result.stdout.toString());
    const compilations = stats?.savings?.compilations;
    return compilations && typeof compilations === 'object' ? stats : undefined;
  } catch {
    return undefined;
  }
}

async function time(args: string[]): Promise<number> {
  const split = args.indexOf('--');
  const options = flags(split < 0 ? args : args.slice(0, split), ['phase', 'tool', 'out'], TIME_USAGE);
  const command = args.slice(split + 1);
  const validTool = options.tool === 'cargo' || options.tool === 'mbx';
  if (split < 0 || command.length === 0 || !options.phase || !validTool || !options.out) {
    throw new Error(TIME_USAGE);
  }
  readPhases(options.out, { phase: options.phase, tool: options.tool });
  const useMbxStats = options.tool === 'mbx';
  const before = useMbxStats ? mbxStats() : undefined;
  const start = performance.now();
  let exitCode: number;
  let elapsed: number;
  let after: any;
  try {
    exitCode = await Bun.spawn(command, { stdio: ['inherit', 'inherit', 'inherit'] }).exited;
  } finally {
    elapsed = (performance.now() - start) / 1000;
    after = useMbxStats ? mbxStats() : undefined;
  }
  const phase: Phase = { phase: options.phase, tool: options.tool, seconds: elapsed, ok: exitCode === 0 };
  const mbx = before && after ? mbxDelta(before, after) : undefined;
  if (mbx) phase.mbx = mbx;
  const phases = readPhases(options.out, phase);
  phases.push(phase);
  writeFileSync(options.out, `${JSON.stringify(phases, null, 2)}\n`);
  console.error(`${phase.phase} (${phase.tool}): ${formatSeconds(phase.seconds)}${mbx ? `, ${mbx.hits} hits, ${mbx.misses} misses` : ''}`);
  return exitCode;
}

function literalSearch(literal: string): (name: string, start: number, end: number) => number {
  const prefixLengths = [0];
  for (let i = 1, matched = 0; i < literal.length; i++) {
    while (matched > 0 && literal[i] !== literal[matched]) matched = prefixLengths[matched - 1];
    if (literal[i] === literal[matched]) matched++;
    prefixLengths.push(matched);
  }
  return (name, start, end) => {
    for (let i = start, matched = 0; i < end; i++) {
      while (matched > 0 && name[i] !== literal[matched]) matched = prefixLengths[matched - 1];
      if (name[i] === literal[matched]) matched++;
      if (matched === literal.length) return i + 1;
    }
    return -1;
  };
}

function stepPatterns(patterns: string): { test(name: string): boolean } {
  const matches = patterns.toLowerCase().split(',').map((pattern) => {
    const parts = pattern.split('*');
    if (parts.length === 1) return (name: string) => name === pattern;
    const first = parts[0];
    const last = parts[parts.length - 1];
    const searches = parts.slice(1, -1).filter(Boolean).map(literalSearch);
    return (name: string) => {
      let start = first.length;
      const end = name.length - last.length;
      if (start > end || !name.startsWith(first) || !name.endsWith(last)) return false;
      for (const search of searches) {
        start = search(name, start, end);
        if (start < 0) return false;
      }
      return true;
    };
  });
  return {
    test(name) {
      const lower = name.toLowerCase();
      return matches.some((match) => match(lower));
    },
  };
}

function runs(args: string[]): string {
  const options = flags(args, ['workflow', 'before', 'after', 'branch', 'limit', 'repo', 'steps'], RUNS_USAGE);
  const { workflow, before, after } = options;
  if (!workflow || !before || !after) throw new Error(RUNS_USAGE);
  const repo = options.repo ?? 'openooxml/betteroffice';
  const branch = options.branch ?? 'main';
  const limitArg = options.limit ?? '20';
  const limit = Number(limitArg);
  if (!/^\d+$/.test(limitArg) || !Number.isInteger(limit) || limit < 1 || limit > 1000) {
    throw new Error(`--limit must be an integer between 1 and 1000\n${RUNS_USAGE}`);
  }
  const segments = repo.split('/');
  if (segments.length !== 2 || segments.some((segment) => !/^[A-Za-z0-9_.-]+$/.test(segment) || segment === '.' || segment === '..')) {
    throw new Error(`invalid --repo: ${repo}\n${RUNS_USAGE}`);
  }
  const numericWorkflow = /^\d+$/.test(workflow);
  if (!numericWorkflow && !/^[A-Za-z0-9_.-]+\.ya?ml$/.test(workflow)) throw new Error(`invalid --workflow: ${workflow}\n${RUNS_USAGE}`);
  const beforeLocal = COMMIT_SHA.test(before) ? undefined : parseDate(before);
  const afterLocal = COMMIT_SHA.test(after) ? undefined : parseDate(after);
  if (beforeLocal !== undefined && afterLocal !== undefined) checkCutoffs(beforeLocal, afterLocal);
  const workflowFile = numericWorkflow ? gh(`repos/${repo}/actions/workflows/${workflow}`).path?.split('/').pop() : workflow;
  const includeDispatch = workflowFile === 'visual-fidelity.yml';
  const beforeDate = beforeLocal ?? resolveDate(repo, branch, before);
  const afterDate = afterLocal ?? (before === after ? beforeDate : resolveDate(repo, branch, after));
  checkCutoffs(beforeDate, afterDate);
  const isoDate = (date: number) => new Date(date).toISOString().replace(/\.000Z$/, 'Z');
  const steps = options.steps ? stepPatterns(options.steps) : RUST_STEP;
  const sides = [`<${isoDate(beforeDate)}`, `>=${isoDate(afterDate)}`].map((created) =>
    listRuns(repo, workflow, branch, created, limit, includeDispatch).map((run) => measureRun(run, listJobs(repo, run.id), steps))
  );
  return runsReport(sides[0], sides[1]);
}

if (import.meta.main) {
  const [mode, ...args] = process.argv.slice(2);
  try {
    if (mode === 'time') process.exit(await time(args));
    else if (mode === 'runs') console.log(runs(args));
    else {
      const flag = args.find((arg) => arg.startsWith('-'));
      if (flag) flagError(flag, USAGE);
      if (mode === 'report' && args.length === 1) console.log(phaseTable(readPhases(args[0])));
      else if (mode === 'compare' && args.length === 2) console.log(compareTable(readToolPhases(args[0], 'cargo'), readToolPhases(args[1], 'mbx')));
      else throw new Error(USAGE);
    }
  } catch (error) {
    console.error((error as Error).message);
    process.exit(2);
  }
}
