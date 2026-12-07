import { describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { BATCH_RUNS, LABEL, ROUTER, allocate, parseGroups, route, share } from './ci-route.mjs';

const script = fileURLToPath(new URL('./ci-route.mjs', import.meta.url));
const REPOSITORY = 'openooxml/betteroffice';
const CI_GROUPS = 'packages python native_viewer package_tests:2:self rust:self';
const E2E_GROUPS = 'browser:4:self corpus:self';
const NOW = Date.parse('2026-11-30T12:00:00Z');

const job = (status: string, label: string) => ({ status, labels: [label] });
const queuedFor = (seconds: number, label = 'kyora-8x8') => ({
  ...job('queued', label),
  created_at: new Date(NOW - seconds * 1000).toISOString(),
});

// A fake Actions API: runs maps a run id to its jobs; ids listed in queued come back as queued runs.
function actions(
  runs: Record<number, object[]>,
  { queued = [] as number[], failWith = 0, queuedTotal = 0, jobsTotal = {} as Record<number, number> } = {}
) {
  const calls: string[] = [];
  const fetchImpl = async (url: string) => {
    calls.push(url);
    if (failWith) return new Response('', { status: failWith });
    const path = new URL(url).pathname + new URL(url).search;
    const listed = path.match(/\/actions\/runs\?status=(\w+)/);
    if (listed) {
      const ids = Object.keys(runs).map(Number);
      const page = listed[1] === 'queued' ? queued : ids.filter((id) => !queued.includes(id));
      return Response.json({
        ...(listed[1] === 'queued' && queuedTotal ? { total_count: queuedTotal } : {}),
        workflow_runs: page.map((id) => ({ id })),
      });
    }
    const run = Number(path.match(/\/runs\/(\d+)\/jobs/)?.[1]);
    const jobs = runs[run] ?? [];
    return Response.json({ total_count: jobsTotal[run] ?? jobs.length, jobs });
  };
  return { calls, fetchImpl: fetchImpl as unknown as typeof fetch };
}

const env = (extra: Record<string, string> = {}) => ({
  ROUTE_GROUPS: 'packages python package_tests:2 rust',
  GITHUB_REPOSITORY: REPOSITORY,
  GH_TOKEN: 'token',
  BO_CI_RUNNER: '',
  BO_CI_SPILL: '',
  ...extra,
});

describe('runner routing', () => {
  test('groups parse in order with their slot counts and reject malformed entries', () => {
    expect(parseGroups(' packages  package_tests:2\nbrowser:4:self corpus:self ')).toEqual([
      { name: 'packages', slots: 1, selfHostedFirst: false },
      { name: 'package_tests', slots: 2, selfHostedFirst: false },
      { name: 'browser', slots: 4, selfHostedFirst: true },
      { name: 'corpus', slots: 1, selfHostedFirst: true },
    ]);
    for (const bad of ['rust:0', 'rust:x', 'rust:1.5:self', 'rust:-1', 'rust::self', 'Rust', 'package-tests', 'a:1:2', 'a:1:self:extra']) {
      expect(() => parseGroups(bad), bad).toThrow('invalid route group');
    }
  });

  test('allocation fills free GitHub-hosted slots first fit, in order', () => {
    const groups = parseGroups('packages python package_tests:2 rust');
    expect(allocate(groups, 5)).toEqual({ packages: LABEL, python: LABEL, package_tests: LABEL, rust: LABEL });
    expect(allocate(groups, 3)).toEqual({ packages: LABEL, python: LABEL, package_tests: '', rust: LABEL });
    expect(allocate(groups, 0)).toEqual({ packages: '', python: '', package_tests: '', rust: '' });
  });

  test('self-hosted-first groups can claim slots after hosted-first groups when saturated', () => {
    const groups = parseGroups('browser:4:self packages corpus:self python');
    expect(allocate(groups, 6)).toEqual({ browser: '', packages: LABEL, corpus: '', python: LABEL });
    expect(allocate(groups, 5, true)).toEqual({ browser: '', packages: LABEL, corpus: LABEL, python: LABEL });
    expect(allocate(groups, 6, true)).toEqual({ browser: LABEL, packages: LABEL, corpus: '', python: LABEL });
  });

  test('decision table', async () => {
    const selfHosted = { packages: '', python: '', native_viewer: '', package_tests: '', rust: '' };
    const hostedFirst = { ...selfHosted, packages: LABEL, python: LABEL, native_viewer: LABEL };
    const cases = [
      [0, false, hostedFirst],
      [0, true, { ...hostedFirst, package_tests: LABEL, rust: LABEL }],
      [14, false, hostedFirst],
      [14, true, { ...hostedFirst, rust: LABEL }],
      [18, false, selfHosted],
      [18, true, selfHosted],
    ] as const;
    for (const [busy, saturated, routes] of cases) {
      const jobs = Array.from({ length: busy }, () => job('in_progress', LABEL));
      const { fetchImpl } = actions({ 1: saturated ? [...jobs, queuedFor(180)] : jobs });
      const result = await route(env({ ROUTE_GROUPS: CI_GROUPS, ROUTE_PEER_GROUPS: '' }), fetchImpl, undefined, NOW);
      expect(result.busy).toBe(busy);
      expect(result.selfHostedSaturated).toBe(saturated);
      expect(result.routes, `busy=${busy}, saturated=${saturated}`).toEqual(routes);
    }
  });

  test('only queued and running jobs on a single GitHub-hosted label count, routers excepted', async () => {
    const { fetchImpl } = actions({
      1: [
        job('queued', 'ubuntu-latest'),
        job('in_progress', 'ubuntu-24.04'),
        job('in_progress', 'macos-15'),
        job('completed', 'ubuntu-latest'),
        job('in_progress', 'kyora-8x8'),
        { status: 'queued', labels: ['self-hosted', 'linux'] },
        { status: 'queued' },
        { name: ROUTER, status: 'in_progress', labels: ['ubuntu-latest'] },
        { name: ROUTER, status: 'queued', labels: ['ubuntu-latest'] },
      ],
    });
    expect((await route(env(), fetchImpl)).busy).toBe(3);
  });

  test('the count takes every GitHub-hosted job, routed or not', async () => {
    const runs = {
      1: [job('in_progress', 'ubuntu-latest'), job('queued', 'ubuntu-latest')],
      2: [job('in_progress', 'ubuntu-latest'), job('in_progress', 'kyora-8x16')],
      3: [job('in_progress', 'ubuntu-latest')],
    };
    const { fetchImpl } = actions(runs, { queued: [3] });
    expect((await route(env(), fetchImpl)).busy).toBe(4);
  });

  test('runs past the first batches still count when earlier runs hold only kyora jobs', async () => {
    const runs: Record<number, object[]> = Object.fromEntries(
      Array.from({ length: 22 }, (_, i) => [i + 1, [job('in_progress', 'kyora-8x8')]])
    );
    runs[23] = Array(7).fill(job('in_progress', 'ubuntu-latest'));
    runs[24] = Array(7).fill(job('in_progress', 'ubuntu-latest'));
    runs[25] = Array(6).fill(job('in_progress', 'ubuntu-latest'));
    const { fetchImpl } = actions(runs);
    const result = await route(env(), fetchImpl);
    expect(result.busy).toBeGreaterThanOrEqual(18);
    expect(result.routes).toEqual({ packages: '', python: '', package_tests: '', rust: '' });
  });

  test('the count stops early after the batch that reaches the cap', async () => {
    const runs: Record<number, object[]> = Object.fromEntries(Array.from({ length: 40 }, (_, i) => [i + 1, []]));
    runs[1] = Array(18).fill(job('in_progress', 'ubuntu-latest'));
    const { calls, fetchImpl } = actions(runs);
    expect(await route(env(), fetchImpl)).toMatchObject({
      busy: 18,
      routes: { packages: '', python: '', package_tests: '', rust: '' },
    });
    expect(calls.filter((url) => url.includes('/jobs'))).toHaveLength(BATCH_RUNS);
  });

  test('the count stops after the second batch when the cap is reached there with more runs remaining', async () => {
    const runs: Record<number, object[]> = Object.fromEntries(
      Array.from({ length: 35 }, (_, i) => [
        i + 1,
        i + 1 >= 11 && i + 1 <= 20 ? Array(2).fill(job('in_progress', 'ubuntu-latest')) : [],
      ])
    );
    const { calls, fetchImpl } = actions(runs);
    expect(await route(env(), fetchImpl)).toMatchObject({
      busy: 20,
      routes: { packages: '', python: '', package_tests: '', rust: '' },
    });
    expect(calls.filter((url) => url.includes('/jobs'))).toHaveLength(2 * BATCH_RUNS);
  });

  test('every listed run is counted when the cap is not reached', async () => {
    const runs: Record<number, object[]> = Object.fromEntries(Array.from({ length: 25 }, (_, i) => [i + 1, []]));
    runs[25] = [job('in_progress', 'ubuntu-latest')];
    const { calls, fetchImpl } = actions(runs);
    expect((await route(env(), fetchImpl)).busy).toBe(1);
    expect(calls.filter((url) => url.includes('/jobs'))).toHaveLength(25);
  });

  test('with self-hosted-first groups, counting continues in one pass after the hosted cap', async () => {
    const runs: Record<number, object[]> = Object.fromEntries(Array.from({ length: 11 }, (_, i) => [i + 1, []]));
    runs[1] = Array(18).fill(job('in_progress', LABEL));
    runs[11] = [queuedFor(180)];
    const { calls, fetchImpl } = actions(runs);
    const result = await route(env({ ROUTE_GROUPS: 'packages rust:self' }), fetchImpl, undefined, NOW);
    expect(result).toMatchObject({ busy: 18, selfHostedSaturated: true, routes: { packages: '', rust: '' } });
    expect(calls.filter((url) => url.includes('/jobs'))).toHaveLength(11);
  });

  test('a queued self-hosted job reaches the default stall threshold at 180 seconds', async () => {
    for (const [seconds, saturated] of [[179, false], [180, true]] as const) {
      const { fetchImpl } = actions({ 1: [queuedFor(seconds)] }, { queued: [1] });
      const result = await route(env({ ROUTE_GROUPS: 'rust:self' }), fetchImpl, undefined, NOW);
      expect(result.selfHostedSaturated).toBe(saturated);
      expect(result.routes).toEqual({ rust: saturated ? LABEL : '' });
    }
    const { fetchImpl } = actions({ 1: [queuedFor(60)] });
    const result = await route(env({ ROUTE_GROUPS: 'rust:self', BO_CI_SH_STALL_S: '60' }), fetchImpl, undefined, NOW);
    expect(result.selfHostedReason).toContain('at least 60s');
    expect(result.routes).toEqual({ rust: LABEL });
  });

  test('BO_CI_SH_LIMIT counts queued and running self-hosted jobs on one label, routers excepted', async () => {
    const { fetchImpl } = actions({
      1: [
        queuedFor(1),
        { ...queuedFor(200), status: 'in_progress' },
        { ...queuedFor(200), status: 'completed' },
        { ...queuedFor(200), name: ROUTER },
        { ...job('in_progress', 'kyora-4x8'), name: ROUTER },
        { ...queuedFor(200), labels: ['self-hosted', 'linux'] },
        { status: 'queued', created_at: queuedFor(200).created_at },
        queuedFor(200, LABEL),
      ],
    });
    for (const [limit, saturated] of [['', false], ['3', false], ['2', true]] as const) {
      const result = await route(env({ ROUTE_GROUPS: 'rust:self', BO_CI_SH_LIMIT: limit }), fetchImpl, undefined, NOW);
      expect(result.busy).toBe(1);
      expect(result.selfHostedSaturated, `limit=${limit}`).toBe(saturated);
      expect(result.routes).toEqual({ rust: saturated ? LABEL : '' });
      if (saturated) expect(result.selfHostedReason).toContain('2 active jobs reached the limit of 2');
    }
  });

  test('self-hosted Mac jobs leave GitHub-hosted and self-hosted Linux load unchanged', async () => {
    const config = env({ ROUTE_GROUPS: 'packages rust:self', BO_CI_SH_LIMIT: '1' });
    const hosted = job('in_progress', LABEL);
    const baseline = await route(config, actions({ 1: [hosted] }).fetchImpl, undefined, NOW);
    const jobs = [
      hosted,
      queuedFor(600, 'kyora-macos'),
      job('in_progress', 'kyora-macos'),
      queuedFor(600, 'kyora-macos-8x16'),
    ];
    const result = await route(config, actions({ 1: jobs }).fetchImpl, undefined, NOW);
    expect(result.selfHostedSaturated).toBe(false);
    expect(result.routes).toEqual(baseline.routes);
    expect(result.busy).toBe(baseline.busy);

    const withLinux = actions({ 1: [...jobs, queuedFor(600, 'kyora-8x16')] });
    const saturated = await route(config, withLinux.fetchImpl, undefined, NOW);
    expect(saturated.selfHostedSaturated).toBe(true);
    expect(saturated.selfHostedReason).toContain('queued for at least 180s');
  });

  test('truncated runs or jobs listings treat the GitHub-hosted pool as full and self-hosted as unsaturated', async () => {
    const runs = { 1: [queuedFor(180)], 2: [job('queued', LABEL)] };
    for (const { fetchImpl } of [
      actions(runs, { queued: [1, 2], queuedTotal: 150 }),
      actions(runs, { jobsTotal: { 2: 120 } }),
    ]) {
      const result = await route(env({ ROUTE_GROUPS: 'packages rust:self', BO_CI_SH_LIMIT: '1' }), fetchImpl, undefined, NOW);
      expect(result).toEqual({
        busy: 18,
        selfHostedSaturated: false,
        selfHostedReason: 'Actions listing was truncated',
        routes: { packages: '', rust: '' },
      });
    }
  });

  test('free slots split between peer routers in proportion to their demand', () => {
    expect(share(3, 5, 3)).toBe(1);
    expect(share(3, 3, 5)).toBe(1);
    expect(share(18, 5, 3)).toBe(11);
    expect(share(7, 5, 0)).toBe(7);
    expect(share(0, 5, 3)).toBe(0);
    expect(share(4, 0, 0)).toBe(0);
    for (let free = 0; free <= 20; free++) {
      expect(share(free, 5, 3) + share(free, 3, 5)).toBeLessThanOrEqual(free);
    }
  });

  test('ROUTE_PEER_GROUPS scales free slots down to this workflow share', async () => {
    const runs = { 1: Array(15).fill(job('in_progress', 'ubuntu-latest')) };
    const { fetchImpl } = actions(runs);
    expect(await route(env({ ROUTE_PEER_GROUPS: 'browser:2 corpus' }), fetchImpl)).toMatchObject({
      busy: 15,
      routes: { packages: LABEL, python: '', package_tests: '', rust: '' },
    });
  });

  test('the workflow share includes self-hosted-first demand only when saturated', async () => {
    const jobs = Array.from({ length: 13 }, () => job('in_progress', LABEL));
    const settings = env({ ROUTE_GROUPS: CI_GROUPS, ROUTE_PEER_GROUPS: E2E_GROUPS });
    const available = actions({ 1: jobs });
    const saturated = actions({ 1: [...jobs, queuedFor(180)] });
    expect((await route(settings, available.fetchImpl, undefined, NOW)).routes).toEqual({
      packages: LABEL, python: LABEL, native_viewer: LABEL, package_tests: '', rust: '',
    });
    expect((await route(settings, saturated.fetchImpl, undefined, NOW)).routes).toEqual({
      packages: LABEL, python: LABEL, native_viewer: '', package_tests: '', rust: '',
    });
  });

  test('CI and E2E together stay within the free hosted slots on the same snapshot', async () => {
    const groupSpecs = [[CI_GROUPS, E2E_GROUPS], [E2E_GROUPS, CI_GROUPS]] as const;
    for (let busy = 0; busy <= 18; busy++) {
      for (const saturated of [false, true]) {
        const jobs = Array.from({ length: busy }, () => job('in_progress', LABEL));
        const { fetchImpl } = actions({ 1: saturated ? [...jobs, queuedFor(180)] : jobs });
        let claimed = 0;
        for (const [spec, peerSpec] of groupSpecs) {
          const settings = env({ ROUTE_GROUPS: spec, ROUTE_PEER_GROUPS: peerSpec });
          const { routes, selfHostedSaturated } = await route(settings, fetchImpl, undefined, NOW);
          expect(selfHostedSaturated).toBe(saturated);
          for (const { name, slots } of parseGroups(spec)) {
            if (routes[name] === LABEL) claimed += slots;
          }
        }
        expect(claimed, `busy=${busy}, saturated=${saturated}`).toBeLessThanOrEqual(18 - busy);
      }
    }
  });

  test('free slots are the limit less the reserve less the busy jobs', async () => {
    const runs = { 1: Array(15).fill(job('in_progress', 'ubuntu-latest')) };
    const { fetchImpl } = actions(runs);
    expect(await route(env(), fetchImpl)).toMatchObject({
      busy: 15,
      routes: { packages: LABEL, python: LABEL, package_tests: '', rust: LABEL },
    });
    expect((await route(env({ BO_CI_GH_LIMIT: '22', BO_CI_GH_RESERVE: '0' }), fetchImpl)).routes).toEqual({
      packages: LABEL,
      python: LABEL,
      package_tests: LABEL,
      rust: LABEL,
    });
    expect((await route(env({ BO_CI_GH_LIMIT: 'lots' }), fetchImpl)).busy).toBe(15);
  });

  test('the kill switch and a runner override skip the API and route nothing', async () => {
    for (const extra of [{ BO_CI_SPILL: 'off' }, { BO_CI_RUNNER: 'kyora-8x8' }]) {
      const { calls, fetchImpl } = actions({ 1: [job('in_progress', 'ubuntu-latest')] });
      expect((await route(env(extra), fetchImpl)).routes).toEqual(allocate(parseGroups(env().ROUTE_GROUPS), 0));
      expect(calls).toEqual([]);
    }
  });

  test('an API error rejects so the caller falls back to kyora', async () => {
    const { fetchImpl } = actions({}, { failWith: 403 });
    await expect(route(env({ ROUTE_GROUPS: 'packages rust:self' }), fetchImpl)).rejects.toThrow('GitHub answered 403');
  });

  test('the deadline aborts requests that never answer and the command still exits cleanly with empty outputs', async () => {
    const server = Bun.serve({ port: 0, fetch: () => new Promise<Response>(() => {}) });
    const directory = mkdtempSync(join(tmpdir(), 'ci-route-'));
    try {
      const output = join(directory, 'output');
      const command = Bun.spawn(['node', script], {
        env: {
          ...process.env,
          ...env({
            ROUTE_GROUPS: 'packages rust:self',
            GITHUB_API_URL: `http://127.0.0.1:${server.port}`,
            BO_CI_ROUTE_DEADLINE_MS: '300',
          }),
          GITHUB_OUTPUT: output,
        },
        stdout: 'pipe',
      });
      expect(await command.exited).toBe(0);
      const stdout = await new Response(command.stdout).text();
      expect(stdout).toContain('fell back to kyora');
      expect(stdout).toContain('routing deadline');
      expect(readFileSync(output, 'utf8')).toBe('packages=\nrust=\n');
    } finally {
      server.stop(true);
      rmSync(directory, { recursive: true, force: true });
    }
  }, 30_000);

  test('the command writes every group empty and exits cleanly when the API returns an error', async () => {
    const server = Bun.serve({ port: 0, fetch: () => new Response('', { status: 403 }) });
    const directory = mkdtempSync(join(tmpdir(), 'ci-route-'));
    try {
      const output = join(directory, 'output');
      const command = Bun.spawn(['node', script], {
        env: {
          ...process.env,
          ...env({ ROUTE_GROUPS: 'packages rust:self', GITHUB_API_URL: `http://127.0.0.1:${server.port}` }),
          GITHUB_OUTPUT: output,
        },
        stdout: 'pipe',
      });
      expect(await command.exited).toBe(0);
      const stdout = await new Response(command.stdout).text();
      expect(stdout).toContain('fell back to kyora: GitHub answered 403');
      expect(stdout).toContain('GitHub-hosted jobs busy: not counted');
      expect(stdout).toContain('Self-hosted runners saturated: no (runner counting failed)');
      expect(readFileSync(output, 'utf8')).toBe('packages=\nrust=\n');
    } finally {
      server.stop(true);
      rmSync(directory, { recursive: true, force: true });
    }
  }, 30_000);
});
