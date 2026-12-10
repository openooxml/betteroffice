import { describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, truncateSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  compareTable,
  durationTable,
  formatSeconds,
  joinPhases,
  markdownTable,
  mbxDelta,
  median,
  percentChange,
  percentile,
  phaseTable,
  runTiming,
  runsReport,
  stepKey,
  type Phase,
} from './ci-cache-timings';

const cargo: Phase[] = [
  { phase: 'cold', tool: 'cargo', seconds: 300, ok: true },
  { phase: 'clean-rebuild', tool: 'cargo', seconds: 290, ok: true },
  { phase: 'leaf-edit', tool: 'cargo', seconds: 40, ok: true },
];
const mbx: Phase[] = [
  { phase: 'cold', tool: 'mbx', seconds: 330, ok: true, mbx: { hits: 0, misses: 400, unconsulted: 2, bypasses: 1, avoidedSeconds: 0 } },
  { phase: 'clean-rebuild', tool: 'mbx', seconds: 29, ok: true, mbx: { hits: 400, misses: 0, unconsulted: 2, bypasses: 1, avoidedSeconds: 1500 } },
  { phase: 'base-edit', tool: 'mbx', seconds: 61, ok: false },
];

describe('statistics', () => {
  test('median averages the middle pair and ignores input order', () => {
    expect(median([3, 1, 2])).toBe(2);
    expect(median([4, 1, 3, 2])).toBe(2.5);
    expect(median([])).toBeNaN();
  });

  test('p90 is the nearest-rank value', () => {
    const values = [10, 1, 9, 2, 8, 3, 7, 4, 6, 5];
    expect(percentile(values, 90)).toBe(9);
    expect(percentile(values, 100)).toBe(10);
    expect(percentile([42], 90)).toBe(42);
    expect(percentile([], 90)).toBeNaN();
  });

  test('change is relative to the baseline and undefined against zero', () => {
    expect(percentChange(200, 50)).toBe('-75.0%');
    expect(percentChange(100, 110)).toBe('+10.0%');
    expect(percentChange(0, 5)).toBe('-');
    expect(percentChange(NaN, 5)).toBe('-');
  });

  test('seconds format as minutes past one minute', () => {
    expect(formatSeconds(59.4)).toBe('59s');
    expect(formatSeconds(61)).toBe('1m 01s');
    expect(formatSeconds(3725)).toBe('62m 05s');
    expect(formatSeconds(NaN)).toBe('-');
  });
});

describe('tables', () => {
  test('markdown cells escape pipes', () => {
    expect(markdownTable(['a', 'b'], [['x|y', 'z']])).toBe('| a | b |\n| --- | --- |\n| x\\|y | z |');
  });

  test('phases join by name, keeping phases only one tool ran', () => {
    expect(joinPhases(cargo, mbx).map(({ phase, cargo, mbx }) => [phase, cargo?.seconds, mbx?.seconds])).toEqual([
      ['cold', 300, 330],
      ['clean-rebuild', 290, 29],
      ['leaf-edit', 40, undefined],
      ['base-edit', undefined, 61],
    ]);
  });

  test('phases join without repeated array searches', () => {
    const indexedOnly = (rows: Phase[]) => Object.assign([...rows], {
      find: () => { throw new Error('unexpected phase array search'); },
    });
    expect(joinPhases(indexedOnly(cargo), indexedOnly(mbx))[1]).toEqual({
      phase: 'clean-rebuild', cargo: cargo[1], mbx: mbx[1],
    });
  });

  test('the comparison shows change and mbx counts, and no change for a failed or missing side', () => {
    expect(compareTable(cargo, mbx).split('\n').slice(2)).toEqual([
      '| cold | 5m 00s | 5m 30s | +10.0% | 0 | 400 | 0s |',
      '| clean-rebuild | 4m 50s | 29s | -90.0% | 400 | 0 | 25m 00s |',
      '| leaf-edit | 40s | - | - | - | - | - |',
      '| base-edit | - | failed after 1m 01s | - | - | - | - |',
    ]);
  });

  test('a single tool table lists every phase', () => {
    expect(phaseTable(cargo).split('\n')).toHaveLength(5);
  });

  test('duration tables report both sides per key', () => {
    const before = new Map([['Rust tests', [100, 200, 300]]]);
    const after = new Map([['Rust tests', [50, 100]], ['New job', [10]]]);
    expect(durationTable('Job', before, after).split('\n').slice(2)).toEqual([
      '| New job | 0 | - | - | 1 | 10s | 10s | - | - |',
      '| Rust tests | 3 | 3m 20s | 5m 00s | 2 | 1m 15s | 1m 40s | -62.5% | -66.7% |',
    ]);
  });
});

describe('mbx stats', () => {
  test('counts are the difference between two stats reports', () => {
    const report = (hits: number, misses: number, ns: number) => ({
      savings: { estimated_compiler_ns_avoided: ns, compilations: { hits, misses, unconsulted: 3, bypasses: 1 } },
    });
    expect(mbxDelta(report(10, 5, 1e9), report(110, 7, 31e9))).toEqual({
      hits: 100, misses: 2, unconsulted: 0, bypasses: 0, avoidedSeconds: 30,
    });
    expect(mbxDelta({ savings: {} }, report(4, 1, 0))).toEqual({ hits: 4, misses: 1, unconsulted: 3, bypasses: 1, avoidedSeconds: 0 });
    expect(mbxDelta(undefined, { savings: {} })).toBeUndefined();
  });
});

describe('workflow runs', () => {
  test('cache steps share a key across both cache actions', () => {
    expect(stepKey('Rust tests', 'Run Swatinem/rust-cache@v2')).toBe('Rust tests / Restore Rust cache');
    expect(stepKey('Rust tests', 'Post Run jdx/mr-boxington-action@b3ef673bd77c5426927fe8836c6185cdae04c2dd')).toBe('Rust tests / Save Rust cache');
    expect(stepKey('Rust tests', 'Clippy')).toBe('Rust tests / Clippy');
  });

  test('a run keeps successful jobs and their Rust steps', () => {
    const at = (minute: number) => `2026-12-01T10:${String(minute).padStart(2, '0')}:00Z`;
    const step = (name: string, from: number, to: number, conclusion = 'success') => ({ name, conclusion, started_at: at(from), completed_at: at(to) });
    const timing = runTiming(
      { id: 1, head_sha: 'abc', created_at: at(0), run_started_at: at(0), updated_at: at(40) },
      [
        {
          name: 'Rust tests', conclusion: 'success', started_at: at(1), completed_at: at(31),
          steps: [step('Run Swatinem/rust-cache@v2', 2, 3), step('Clippy', 3, 5), step('Test', 5, 30), step('Free disk space', 1, 2), step('Detect Rust workspace', 30, 30, 'skipped')],
        },
        { name: 'Package gate', conclusion: 'skipped', started_at: at(1), completed_at: at(1), steps: [] },
      ]
    );
    expect(timing.wall).toBe(2400);
    expect(timing.jobs).toEqual({ 'Rust tests': 1800 });
    expect(timing.steps).toEqual({ 'Rust tests / Restore Rust cache': 60, 'Rust tests / Clippy': 120, 'Rust tests / Test': 1500 });
  });
});

const cutoff = '2026-11-26T12:00:00Z';
const tuesday = '2026-11-24T12:00:00Z';
const timingsScript = fileURLToPath(new URL('./ci-cache-timings.ts', import.meta.url));

function later(start: string, seconds: number): string {
  return new Date(Date.parse(start) + seconds * 1000).toISOString();
}

function successful(name: string, duration: number, start = cutoff) {
  return { name, conclusion: 'success', started_at: start, completed_at: later(start, duration) };
}

function workflowRun(id: number, created: string, wall: number, event = 'push', sha = 'a'.repeat(40), branch = 'main', workflow = 'ci.yml') {
  return { id, head_sha: sha, head_branch: branch, workflow, created_at: created, run_started_at: created, updated_at: later(created, wall), event };
}

test('M3: same-name successful jobs and steps add their durations', () => {
  const timing = runTiming(workflowRun(1, cutoff, 70), [
    { ...successful('Build', 10), steps: [successful('Test', 2)] },
    { ...successful('Build', 60), steps: [successful('Test', 5)] },
  ]);
  expect(timing.steps).toEqual({ 'Build / Test': 7 });
  expect(timing.jobs).toEqual({ Build: 70 });
});

test('M3: an undated successful step leaves the measured total intact', () => {
  const timing = runTiming(workflowRun(1, cutoff, 20), [
    {
      ...successful('Build', 20),
      steps: [successful('Test', 10), { ...successful('Test', 2), completed_at: null }],
    },
  ]);
  expect(timing.steps).toEqual({ 'Build / Test': 10 });
});

test('M10: runsReport summarizes workflow, job and step samples', () => {
  const timing = (id: number, wall: number, job: number, step: number) =>
    runTiming(workflowRun(id, cutoff, wall), [{ ...successful('Build', job), steps: [successful('Test', step)] }]);
  const report = runsReport([timing(1, 20, 15, 5), timing(2, 40, 35, 15)], [timing(3, 15, 10, 5)]);
  expect(report).toMatch(/Before: 2 runs; after: 1 runs?\./);
  expect(report).toContain('| Workflow run | 2 | 30s | 40s | 1 | 15s | 15s | -50.0% | -62.5% |');
  expect(report).toContain('| Build | 2 | 25s | 35s | 1 | 10s | 10s | -60.0% | -71.4% |');
  expect(report).toContain('| Build / Test | 2 | 10s | 15s | 1 | 5s | 5s | -50.0% | -66.7% |');
});

const ghStub = String.raw`
import { appendFileSync, existsSync, readFileSync, writeFileSync } from 'node:fs';

const fixture = JSON.parse(readFileSync('gh-fixture.json', 'utf8'));
const path = process.argv.slice(2).find((arg) => /^\/?repos\//.test(arg)) ?? '';
appendFileSync('gh.calls', path + '\n');
if (fixture.retry && !existsSync('gh.retried')) {
  writeFileSync('gh.retried', '');
  console.error('HTTP 503: service unavailable');
  process.exit(1);
}

const [route, search] = path.split('?');
const query = new URLSearchParams(search);
const jobsRun = /\/actions\/runs\/(\d+)\/jobs$/.exec(route)?.[1];
const commit = /\/commits\/([0-9a-f]+)$/.exec(route)?.[1];
if (jobsRun) {
  const jobs = fixture.jobs?.[jobsRun] ?? [];
  console.log(JSON.stringify({ jobs, total_count: jobs.length }));
} else if (commit && fixture.commit?.sha.startsWith(commit)) {
  console.log(JSON.stringify({ sha: fixture.commit.sha, commit: { committer: { date: fixture.commit.committed } } }));
} else if (/\/events$/.test(route) && fixture.commit) {
  const { sha, pushed } = fixture.commit;
  console.log(JSON.stringify([{
    type: 'PushEvent', created_at: pushed, payload: { ref: 'refs/heads/main', head: sha },
  }]));
} else if (/\/actions\/(?:workflows\/[^/]+\/)?runs$/.test(route)) {
  const workflow = /\/workflows\/([^/]+)\/runs$/.exec(route)?.[1];
  const branch = query.get('branch');
  const event = query.get('event');
  const head = query.get('head_sha');
  const created = query.get('created');
  const limit = Number(query.get('per_page') ?? 100);
  const offset = (Number(query.get('page') ?? 1) - 1) * limit;
  const runs = (fixture.runs ?? []).filter((run) => {
    if (head && fixture.unfilteredCutoff) return true;
    if (workflow && run.workflow !== workflow) return false;
    if (branch && run.head_branch !== branch) return false;
    if (event && run.event !== event) return false;
    if (head && !run.head_sha.startsWith(head)) return false;
    if (created?.startsWith('<')) return Date.parse(run.created_at) < Date.parse(created.slice(1));
    if (created?.startsWith('>=')) return Date.parse(run.created_at) >= Date.parse(created.slice(2));
    return true;
  });
  console.log(JSON.stringify({ workflow_runs: runs.slice(offset, offset + limit), total_count: runs.length }));
} else {
  console.error('Unexpected gh request: ' + path);
  process.exit(1);
}
`;

type CliFixture = {
  runs?: ReturnType<typeof workflowRun>[];
  jobs?: Record<number, (ReturnType<typeof successful> & { steps?: ReturnType<typeof successful>[] })[]>;
  commit?: { sha: string; committed: string; pushed: string };
  unfilteredCutoff?: boolean;
  retry?: boolean;
  stats?: [string | null, string | null];
  preload?: string;
};

function withCli(fixture: CliFixture, check: (cli: {
  path: (file: string) => string;
  run: (...args: string[]) => { status: number | null; stdout: string; stderr: string };
  calls: (tool: string) => string[];
  phases: (file?: string) => Phase[];
}) => void): void {
  const cwd = mkdtempSync(join(tmpdir(), 'ci-cache-timings-'));
  const path = (file: string) => join(cwd, file);
  const tool = (name: string, script: string) => writeFileSync(path(name), `#!/bin/sh\n${script}\n`, { mode: 0o755 });
  const calls = (name: string) => {
    const file = path(`${name}.calls`);
    return existsSync(file) ? readFileSync(file, 'utf8').trimEnd().split('\n') : [];
  };
  try {
    writeFileSync(path('gh-stub.ts'), ghStub);
    writeFileSync(path('gh-fixture.json'), JSON.stringify(fixture));
    tool('gh', 'exec "$CACHE_TIMINGS_BUN" ./gh-stub.ts "$@"');
    tool('cargo', 'printf "%s\\n" "$*" >> cargo.calls');
    if (fixture.stats) {
      const reply = (value: string | null) => value === null
        ? 'exit 1'
        : `printf '%s' '${value.replaceAll("'", "'\\''")}'`;
      tool('mbx', [
        'printf "%s\\n" "$*" >> mbx.calls',
        'if [ -e mbx.started ]; then',
        reply(fixture.stats[1]),
        'else',
        ': > mbx.started',
        reply(fixture.stats[0]),
        'fi',
      ].join('\n'));
    }
    const preload = fixture.preload ? ['--preload', path('preload.ts')] : [];
    if (fixture.preload) writeFileSync(path('preload.ts'), fixture.preload);
    check({
      path,
      run: (...args) => {
        const result = spawnSync(process.execPath, [...preload, timingsScript, ...args], {
          cwd,
          env: { PATH: cwd, CACHE_TIMINGS_BUN: process.execPath, TZ: 'UTC' },
          encoding: 'utf8',
          timeout: 20000,
          killSignal: 'SIGKILL',
        });
        if (result.error) throw result.error;
        return result;
      },
      calls,
      phases: (file = 'timings.json') => JSON.parse(readFileSync(path(file), 'utf8')) as Phase[],
    });
  } finally {
    rmSync(cwd, { force: true, recursive: true });
  }
}

function runsArgs({ workflow = 'ci.yml', before = cutoff, after = cutoff } = {}): string[] {
  return ['runs', '--workflow', workflow, '--before', before, '--after', after];
}

function timeArgs(tool = 'cargo', out = 'timings.json'): string[] {
  return ['time', '--phase', 'cold', '--tool', tool, '--out', out, '--', 'cargo', 'test'];
}

const stats = JSON.stringify({ savings: { compilations: { hits: 8 } } });

test('M2: a backdated commit does not put pre-push runs in the after cohort', () => {
  const sha = 'b'.repeat(40);
  withCli({
    commit: { sha, committed: '2026-11-23T12:00:00Z', pushed: cutoff },
    unfilteredCutoff: true,
    runs: [
      workflowRun(8, later(cutoff, -120), 20, 'pull_request', sha, 'feature/test'),
      workflowRun(7, later(cutoff, -120), 20, 'pull_request', sha),
      workflowRun(6, later(cutoff, -120), 20, 'push', sha, 'feature/test'),
      workflowRun(5, later(cutoff, -30), 20),
      workflowRun(4, later(cutoff, -60), 20, 'push', sha, 'main', 'release.yml'),
      workflowRun(3, later(cutoff, 60), 20, 'push', sha),
      workflowRun(2, cutoff, 10, 'push', sha),
      workflowRun(1, later(cutoff, -90), 20),
    ],
    jobs: { 1: [successful('Old workflow', 10)], 2: [successful('New workflow', 5)] },
  }, (cli) => {
    const result = cli.run(...runsArgs({ before: sha, after: sha }));
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout).toContain('Before: 1 runs; after: 3 runs.');
    expect(result.stdout).toContain('| Old workflow | 1 | 10s | 10s | 0 |');
    expect(result.stdout).toContain('| New workflow | 0 | - | - | 1 | 5s | 5s |');
    const [request] = cli.calls('gh');
    expect(request).toStartWith('repos/openooxml/betteroffice/actions/runs?');
    const query = new URLSearchParams(request.split('?')[1]);
    expect([query.get('branch'), query.get('head_sha'), query.get('event')]).toEqual(['main', sha, 'push']);
  });
});

test('M2: visual-fidelity uses another workflow’s push cutoff and includes manual dispatches', () => {
  const sha = 'b'.repeat(40);
  const workflow = 'visual-fidelity.yml';
  withCli({ runs: [
    workflowRun(1, tuesday, 20, 'workflow_dispatch', 'a'.repeat(40), 'main', workflow),
    workflowRun(2, cutoff, 10, 'workflow_dispatch', 'a'.repeat(40), 'main', workflow),
    workflowRun(3, cutoff, 30, 'push', sha),
    workflowRun(4, later(tuesday, -60), 30, 'pull_request', sha, 'feature/test'),
  ] }, (cli) => {
    const result = cli.run(...runsArgs({ workflow, before: sha, after: sha }));
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout).toContain('| Workflow run | 1 | 20s | 20s | 1 | 10s | 10s |');
  });
});

test('runs rejects overlapping dates before looking up a numeric workflow', () => {
  withCli({}, (cli) => {
    const result = cli.run(...runsArgs({ workflow: '12345', before: cutoff, after: tuesday }));
    expect(result.status).not.toBe(0);
    expect(result.stderr).toMatch(/--before.*--after/);
    expect(cli.calls('gh')).toEqual([]);
  });
});

test('runs rejects overlapping cutoffs after resolving a SHA', () => {
  const sha = 'b'.repeat(40);
  withCli({ runs: [workflowRun(1, cutoff, 10, 'push', sha)] }, (cli) => {
    const result = cli.run(...runsArgs({ before: sha, after: tuesday }));
    expect(result.status).not.toBe(0);
    expect(result.stderr).toMatch(/--before.*--after/);
    expect(cli.calls('gh')).toHaveLength(1);
  });
});

test('runs counts a run repeated across pages once before applying the limit', () => {
  const workflow = 'visual-fidelity.yml';
  const run = (id: number, event = 'push') => workflowRun(id, cutoff, 10, event, undefined, 'main', workflow);
  withCli({
    runs: [run(99, 'pull_request'), run(1), run(1), run(98, 'pull_request'), run(2)],
    jobs: { 1: [successful('Repeated run', 5)], 2: [successful('Next unique run', 10)] },
  }, (cli) => {
    const result = cli.run(...runsArgs({ workflow }), '--limit', '2');
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout).toContain('Before: 0 runs; after: 2 runs.');
    expect(result.stdout).toContain('| Repeated run | 0 | - | - | 1 | 5s | 5s |');
    expect(result.stdout).toContain('| Next unique run | 0 | - | - | 1 | 10s | 10s |');
  });
});

test.each([
  ['report', ['missing.json']],
  ['compare', ['cargo.json', 'missing.json']],
] as const)('M5: %s rejects a missing input file', (mode, files) => {
  withCli({}, (cli) => {
    writeFileSync(cli.path('cargo.json'), JSON.stringify(cargo));
    const result = cli.run(mode, ...files);
    expect(result.status, result.stdout).not.toBe(0);
    expect(result.stderr).toContain('missing.json');
    expect(result.stderr).toMatch(/ENOENT|\bmissing\b(?!\.json)|not found|no such file/i);
  });
});

test('M5: report refuses oversized input with a size diagnostic', () => {
  withCli({}, (cli) => {
    const file = cli.path('oversized.json');
    writeFileSync(file, '[]');
    truncateSync(file, 64 * 1024 * 1024 + 1);
    const result = cli.run('report', 'oversized.json');
    expect(result.status).not.toBe(0);
    expect(result.stderr).toMatch(/too (?:large|big)|(?:file )?size limit|(?:exceeds|max(?:imum)?).*\b(?:bytes|[MG]i?B)\b/i);
  });
});

test.skipIf(!existsSync('/dev/null'))('M5: report refuses a non-regular input', () => {
  withCli({}, (cli) => {
    const result = cli.run('report', '/dev/null');
    expect(result.status).not.toBe(0);
    expect(result.stderr).toContain('/dev/null: expected a regular file');
  });
});

test('report reads phase rows across buffer boundaries', () => {
  withCli({}, (cli) => {
    const data = JSON.stringify(cargo);
    writeFileSync(cli.path('cargo.json'), `[${' '.repeat(64 * 1024)}${data.slice(1)}`);
    const result = cli.run('report', 'cargo.json');
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout.trimEnd()).toBe(phaseTable(cargo));
  });
});

test('M6: a failed baseline stats query still allows the post-build query', () => {
  withCli({ stats: [null, stats] }, (cli) => {
    const result = cli.run(...timeArgs('mbx'));
    expect(result.status, result.stderr).toBe(0);
    expect(cli.calls('mbx')).toEqual(['stats --json', 'stats --json']);
    expect(cli.phases()[0].mbx).toBeUndefined();
  });
});

test('M6: an empty post-build stats response preserves the timing without stats', () => {
  withCli({ stats: [stats, ''] }, (cli) => {
    const result = cli.run(...timeArgs('mbx'));
    expect(cli.calls('mbx')).toEqual(['stats --json', 'stats --json']);
    expect(result.status, result.stderr).toBe(0);
    expect(cli.phases()).toEqual([{ phase: 'cold', tool: 'mbx', seconds: expect.any(Number), ok: true }]);
  });
});

test('time omits non-finite mbx stats from the timing report', () => {
  withCli({ stats: [stats, '{"savings":{"compilations":{"hits":"unknown"}}}'] }, (cli) => {
    const result = cli.run(...timeArgs('mbx'));
    expect(result.status, result.stderr).toBe(0);
    expect(cli.phases()).toEqual([{ phase: 'cold', tool: 'mbx', seconds: expect.any(Number), ok: true }]);
    const report = cli.run('report', 'timings.json');
    expect(report.status, report.stderr).toBe(0);
  });
});

test('M7: time refuses cargo test without the required separator', () => {
  withCli({}, (cli) => {
    const args = timeArgs();
    const result = cli.run(...args.slice(0, -3), ...args.slice(-2));
    expect(result.status).not.toBe(0);
    expect(result.stderr).toMatch(/\busage\b[\s\S]*--\s+\S/i);
    expect(cli.calls('cargo')).toEqual([]);
  });
});

test('time refuses an unsupported tool before running the command', () => {
  withCli({}, (cli) => {
    const result = cli.run(...timeArgs('rustc'));
    expect(result.status).not.toBe(0);
    expect(result.stderr).toMatch(/usage: time.*--tool <cargo\|mbx>/);
    expect(cli.calls('cargo')).toEqual([]);
  });
});

test.each([
  ['--limit abc', ['--limit', 'abc'], /limit/],
  ['--limit 0', ['--limit', '0'], /limit/],
  ['bare --limit', ['--limit'], /limit/],
  ['bare --branch', ['--branch'], /branch/],
  ['--limt 50', ['--limt', '50'], /limt/],
] as const)('M7: runs rejects %s with a usage diagnostic', (_label, args, flag) => {
  withCli({}, (cli) => {
    const result = cli.run(...runsArgs(), ...args);
    expect(result.status, result.stdout).not.toBe(0);
    if (!/\busage\b/i.test(result.stderr)) {
      expect(result.stderr).toMatch(flag);
      expect(result.stderr).toMatch(/invalid|missing|required|unknown|unexpected|must|expects|positive/i);
    }
    expect(cli.calls('gh')).toEqual([]);
  });
});

test.each([
  ['repository', [...runsArgs(), '--repo', 'a/b/extra'], /repo/i],
  ['repository ../..', [...runsArgs(), '--repo', '../..'], /repo/i],
  ['repository owner/..', [...runsArgs(), '--repo', 'owner/..'], /repo/i],
  ['repository ./x', [...runsArgs(), '--repo', './x'], /repo/i],
  ['workflow', runsArgs({ workflow: 'nested/file.yml' }), /workflow/i],
] as const)('M8: runs rejects an invalid %s before invoking gh', (_label, args, diagnostic) => {
  withCli({}, (cli) => {
    const result = cli.run(...args);
    expect(cli.calls('gh')).toEqual([]);
    expect(result.status, result.stdout).not.toBe(0);
    expect(result.stderr).toMatch(diagnostic);
  });
});

test('runs accepts a repository with an underscore in the owner', () => {
  withCli({}, (cli) => {
    const result = cli.run(...runsArgs(), '--repo', 'alice_corp/betteroffice');
    expect(result.status, result.stderr).toBe(0);
    const requests = cli.calls('gh');
    expect(requests).toHaveLength(2);
    for (const request of requests) expect(request).toStartWith('repos/alice_corp/betteroffice/');
  });
});

test.each([
  ['Infinity', /\b(?:finite|integer|between|max(?:imum)?|range)\b/i],
  ['1000000', /\b(?:at most|between|max(?:imum)?|range)\b|\d+\s*(?:to|\.\.)\s*\d+/i],
] as const)('M9: runs rejects --limit %s above the supported range', (limit, diagnostic) => {
  withCli({}, (cli) => {
    const result = cli.run(...runsArgs(), '--limit', limit);
    expect(result.status, result.stdout).not.toBe(0);
    expect(result.stderr).toMatch(/limit/i);
    expect(result.stderr).toMatch(diagnostic);
    expect(cli.calls('gh')).toEqual([]);
  });
});

test('M9: --steps matches comma-separated wildcard patterns and literal punctuation', () => {
  withCli({
    runs: [workflowRun(1, cutoff, 10)],
    jobs: { 1: [{
      ...successful('Build', 5),
      steps: [successful('a'.repeat(4096), 1), successful('(a+)+$', 2), successful('Unit lint and tests', 3)],
    }] },
    preload: `
      import { appendFileSync } from 'node:fs';
      const exec = RegExp.prototype.exec;
      RegExp.prototype.exec = function (value) {
        if (this.source.includes('(a+)+$') && value.length >= 4096) {
          appendFileSync('unsafe-regex.calls', 'native matcher\\n');
          return null;
        }
        return exec.call(this, value);
      };
    `,
  }, (cli) => {
    const result = cli.run(...runsArgs(), '--steps', '(a+)+$,Unit*lint*tests');
    expect(cli.calls('unsafe-regex')).toEqual([]);
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout).toMatch(/Before: 0 runs; after: 1 runs?\./);
    expect(result.stdout).toContain('| Build / (a+)+$ | 0 | - | - | 1 | 2s | 2s |');
    expect(result.stdout).toContain('| Build / Unit lint and tests | 0 | - | - | 1 | 3s | 3s |');
    expect(result.stdout).not.toContain('a'.repeat(4096));
  });
});

test('M10: time writes rows for report and compare', () => {
  const after = JSON.stringify({ savings: { compilations: { hits: 9 } } });
  withCli({ stats: [stats, after] }, (cli) => {
    const cargoTiming = cli.run(...timeArgs('cargo', 'cargo.json'));
    expect(cargoTiming.status, cargoTiming.stderr).toBe(0);
    expect(cli.phases('cargo.json')).toEqual([{ phase: 'cold', tool: 'cargo', seconds: expect.any(Number), ok: true }]);
    expect(cli.calls('mbx')).toEqual([]);
    const mbxTiming = cli.run(...timeArgs('mbx', 'mbx.json'));
    expect(mbxTiming.status, mbxTiming.stderr).toBe(0);
    expect(cli.phases('mbx.json')[0]).toMatchObject({ phase: 'cold', tool: 'mbx', ok: true, mbx: { hits: 1 } });
    expect(cli.calls('mbx')).toEqual(['stats --json', 'stats --json']);
    expect(cli.calls('cargo')).toEqual(['test', 'test']);
    const report = cli.run('report', 'mbx.json');
    expect(report.status, report.stderr).toBe(0);
    expect(report.stdout).toContain('| cold | mbx |');
    const compare = cli.run('compare', 'cargo.json', 'mbx.json');
    expect(compare.status, compare.stderr).toBe(0);
    expect(compare.stdout).toMatch(/\| cold \| \d+s \| \d+s \|/);
  });
});

test('M10: runs normalizes dates and forwards branch, limit and step filters', () => {
  withCli({
    runs: [workflowRun(1, cutoff, 10, 'push', 'a'.repeat(40), 'feature/test')],
    jobs: { 1: [{ ...successful('Build', 5), steps: [successful('Test', 1), successful('Clippy', 2)] }] },
  }, (cli) => {
    const date = '2026-11-26T14:00:00+02:00';
    const result = cli.run(...runsArgs({ before: date, after: date }),
      '--repo', 'example/project', '--branch', 'feature/test', '--limit', '2', '--steps', 'Test');
    expect(result.status, result.stderr).toBe(0);
    expect(result.stdout).toContain('| Build / Test | 0 | - | - | 1 | 1s | 1s |');
    expect(result.stdout).not.toContain('Build / Clippy');
    const requests = cli.calls('gh').filter((call) => call.startsWith('repos/example/project/actions/workflows/ci.yml/runs?'));
    expect(requests.map((call) => {
      const query = new URLSearchParams(call.split('?')[1]);
      return [query.get('branch'), query.get('per_page'), query.get('created')];
    })).toEqual([
      ['feature/test', '2', `<${cutoff}`],
      ['feature/test', '2', `>=${cutoff}`],
    ]);
  });
});

test.each([
  ['before looking up a numeric workflow', { workflow: '12345', before: 'invalid-date' }],
  ['before resolving an earlier SHA argument', { before: 'b'.repeat(40), after: 'invalid-date' }],
] as const)('M10: runs diagnoses an invalid date %s', (_label, options) => {
  withCli({}, (cli) => {
    const result = cli.run(...runsArgs(options));
    expect(result.status).not.toBe(0);
    expect(result.stderr).toContain('not a commit SHA or date: invalid-date');
    expect(cli.calls('gh')).toEqual([]);
  });
});

test('M10: gh retries a transient HTTP error', () => {
  withCli({ retry: true, preload: 'Bun.sleepSync = () => {};' }, (cli) => {
    const result = cli.run(...runsArgs());
    expect(result.status, result.stderr).toBe(0);
    expect(result.stderr).toMatch(/HTTP 503.*retrying/i);
    const requests = cli.calls('gh');
    expect(requests).toHaveLength(3);
    expect(requests[0]).toBe(requests[1]);
  });
});

test('M10: report shows missing stats when the baseline fails', () => {
  withCli({ stats: [null, stats] }, (cli) => {
    const timing = cli.run(...timeArgs('mbx'));
    expect(timing.status, timing.stderr).toBe(0);
    const report = cli.run('report', 'timings.json');
    expect(report.status, report.stderr).toBe(0);
    expect(report.stdout).toMatch(/\| cold \| mbx \| \d+s \| - \| - \| - \|/);
  });
});

test('M12: time refuses to append a duplicate phase and tool', () => {
  withCli({}, (cli) => {
    const first = cli.run(...timeArgs());
    expect(first.status, first.stderr).toBe(0);
    const rows = cli.phases();
    const second = cli.run(...timeArgs());
    expect(second.status, second.stdout).not.toBe(0);
    expect(second.stderr).toMatch(/duplicate|already (?:exists|recorded)/i);
    expect(cli.phases()).toEqual(rows);
    expect(cli.calls('cargo')).toEqual(['test']);
  });
});

test.each(['"x"', '[null]', '["x"]', '[[]]', '[{}]'])('time refuses invalid phase rows (%s) before running the command', (data) => {
  withCli({}, (cli) => {
    const file = cli.path('timings.json');
    writeFileSync(file, data);
    const result = cli.run(...timeArgs());
    expect(result.status).not.toBe(0);
    expect(result.stderr).toContain('timings.json: expected a JSON array of phase rows');
    expect(cli.calls('cargo')).toEqual([]);
    expect(readFileSync(file, 'utf8')).toBe(data);
  });
});

test.each([
  ['an empty row', {}],
  ['a string ok value', { ...cargo[0], ok: 'false' }],
  ['a string seconds value', { ...cargo[0], seconds: 'bad' }],
  ['a string mbx value', { ...mbx[0], mbx: 'bad' }],
] as const)('report refuses %s', (_label, row) => {
  withCli({}, (cli) => {
    writeFileSync(cli.path('phases.json'), JSON.stringify([row]));
    const result = cli.run('report', 'phases.json');
    expect(result.status).not.toBe(0);
    expect(result.stderr).toContain('phases.json: expected a JSON array of phase rows');
  });
});

test('compare refuses a cargo row containing only the tool', () => {
  withCli({}, (cli) => {
    writeFileSync(cli.path('cargo.json'), '[{"tool":"cargo"}]');
    writeFileSync(cli.path('mbx.json'), JSON.stringify(mbx));
    const result = cli.run('compare', 'cargo.json', 'mbx.json');
    expect(result.status).not.toBe(0);
    expect(result.stderr).toContain('cargo.json: expected a JSON array of phase rows');
  });
});

test('compare names the input whose JSON is not an array of phase rows', () => {
  withCli({}, (cli) => {
    writeFileSync(cli.path('cargo.json'), JSON.stringify(cargo));
    writeFileSync(cli.path('mbx.json'), '"x"');
    const result = cli.run('compare', 'cargo.json', 'mbx.json');
    expect(result.status).not.toBe(0);
    expect(result.stderr).toContain('mbx.json: expected a JSON array of phase rows');
  });
});

test.each([
  ['reversed files', 'mbx.json', 'cargo.json', 'mbx.json', 'mbx'],
  ['a mixed Cargo file', 'mixed.json', 'mbx.json', 'mixed.json', 'mbx'],
  ['a mixed mbx file', 'cargo.json', 'mixed.json', 'mixed.json', 'cargo'],
] as const)('compare refuses %s and names the file and stray tool', (_label, first, second, file, tool) => {
  withCli({}, (cli) => {
    writeFileSync(cli.path('cargo.json'), JSON.stringify(cargo));
    writeFileSync(cli.path('mbx.json'), JSON.stringify(mbx));
    writeFileSync(cli.path('mixed.json'), JSON.stringify([...cargo, ...mbx]));
    const result = cli.run('compare', first, second);
    expect(result.status, result.stdout).not.toBe(0);
    expect(result.stderr).toContain(`${file}: expected tool`);
    expect(result.stderr).toContain(`found ${tool}`);
  });
});

test('M12: compare refuses an input with duplicate phase and tool rows', () => {
  withCli({}, (cli) => {
    writeFileSync(cli.path('cargo.json'), JSON.stringify([...cargo, { ...cargo[0], seconds: 400 }]));
    writeFileSync(cli.path('mbx.json'), JSON.stringify(mbx));
    const result = cli.run('compare', 'cargo.json', 'mbx.json');
    expect(result.status, result.stdout).not.toBe(0);
    expect(result.stderr).toMatch(/duplicate|already (?:exists|recorded)/i);
  });
});
