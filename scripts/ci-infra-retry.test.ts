import { describe, expect, spyOn, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { classifyJob, decide, GATE_NAMES, main, SETUP_STEPS } from './ci-infra-retry.mjs';
import first from './fixtures/ci-infra-retry/48125788288.json';
import second from './fixtures/ci-infra-retry/48140685811.json';

const lost = first.annotationsById[147688273705];
const timeout = first.annotationsById[147688274146];
const superseded = [{ message: 'Canceling since a higher priority waiting request for ci-123 exists' }];
const readWorkflow = (file: string) => Bun.YAML.parse(
  readFileSync(new URL(`../.github/workflows/${file}.yml`, import.meta.url), 'utf8')
) as any;

describe('CI infrastructure retry', () => {
  test('re-runs all five infrastructure failures in run 48125788288', () => {
    const result = decide({ ...first, newerRunExists: false });
    expect(result.rerun).toBe(true);
    expect(result.infraJobs.map(({ id }) => id)).toEqual([
      147688273705, 147688274074, 147688274146, 147688274167, 147688274249
    ]);
  });

  test('re-runs the failures in run 48140685811', () => {
    const result = decide({ ...second, newerRunExists: false });
    expect(result.rerun).toBe(true);
    expect(result.infraJobs.map(({ id }) => id)).toEqual([
      147741155348, 147741155607, 147741155872, 147741156257, 147741156546
    ]);
  });

  test('a failed step blocks the retry even if another runner was lost', () => {
    const fixture = structuredClone(first);
    fixture.jobs[0].steps[0] = {
      ...fixture.jobs[0].steps[0], name: 'Run tests', conclusion: 'failure', status: 'completed'
    };
    fixture.annotationsById[147688273705] = [{ message: 'Process completed with exit code 1.' }];
    expect(decide({ ...fixture, newerRunExists: false })).toMatchObject({
      rerun: false, reason: 'Job 147688273705: A job step failed.'
    });
    expect(classifyJob(fixture.jobs[0], lost).kind).toBe('real');
  });

  test.each([[2, true], [3, false]] as const)('handles attempt %i', (run_attempt, rerun) => {
    const run = { ...first.run, run_attempt };
    expect(decide({ ...first, run, newerRunExists: false }).rerun).toBe(rerun);
  });

  test.each([true, false])('does not re-run a superseded pull request (newer run found: %s)', (newerRunExists) => {
    const run = { ...first.run, event: 'pull_request', head_branch: 'feature', conclusion: 'cancelled' };
    const job = structuredClone(first.jobs.find(({ name }) => name === 'Route runners')!);
    job.steps[1].name = 'Run cargo test --workspace';
    const result = decide({
      run, jobs: [job], annotationsById: { [job.id]: superseded }, newerRunExists
    });
    expect(result.rerun).toBe(false);
    expect(result.reason).toContain(newerRunExists ? 'A newer run' : 'deliberate cancellation');
  });

  test.each([
    'The run was canceled by @octocat.',
    'The run was canceled by @dependabot[bot].',
    superseded[0].message
  ])('a deliberate stop on a gate blocks infrastructure retries: %s', (message) => {
    const annotationsById = { ...first.annotationsById, 147698394606: [{ message }] };
    expect(decide({ ...first, annotationsById, newerRunExists: false })).toMatchObject({
      rerun: false, reason: 'Job 147698394606: GitHub recorded a deliberate cancellation.'
    });
  });

  test('a cancellation during a real step is ineligible even with a timeout annotation', () => {
    const job = structuredClone(first.jobs.find(({ name }) => name === 'Route runners')!);
    job.steps[1].name = 'Run cargo test --workspace';
    expect(classifyJob(job, timeout).kind).toBe('real');
    expect(decide({
      ...first, jobs: [job], annotationsById: { [job.id]: timeout }, newerRunExists: false
    }).rerun).toBe(false);
  });

  test('only self-hosted setup timeouts qualify', () => {
    const job = first.jobs.find(({ name }) => name === 'Route runners')!;
    expect(classifyJob({ ...job, conclusion: 'timed_out' }, timeout).kind).toBe('infra');
    expect(classifyJob({ ...job, runner_name: 'GitHub Actions 1', labels: ['ubuntu-latest'] }, timeout).kind).toBe('real');
  });

  test('a setup timeout qualifies with skipped and cleanup steps after it', () => {
    const job = first.jobs.find(({ name }) => name === 'Route runners')!;
    const [setup, checkout, , route, post] = job.steps;
    const steps = [
      { ...route, conclusion: 'skipped', status: 'completed', started_at: job.completed_at },
      setup,
      { ...checkout, conclusion: 'cancelled', status: 'completed' },
      { ...post, conclusion: 'success', status: 'completed', started_at: job.completed_at },
      { ...post, name: 'Complete job', number: post.number + 1, conclusion: 'success', status: 'completed', started_at: job.completed_at }
    ];
    expect(classifyJob({ ...job, conclusion: 'timed_out', steps }, timeout).kind).toBe('infra');
  });

  test('a timeout in setup after running tests is a real failure', () => {
    const job = first.jobs.find(({ name }) => name === 'Route runners')!;
    const [setup, checkout, node] = job.steps;
    const steps = [
      setup,
      { ...checkout, name: 'Run tests', conclusion: 'success', status: 'completed' },
      { ...node, conclusion: 'cancelled', status: 'completed', started_at: job.completed_at }
    ];
    expect(classifyJob({ ...job, conclusion: 'timed_out', steps }, timeout).kind).toBe('real');
  });

  test('a setup timeout without a stopping step is a real failure', () => {
    const job = first.jobs.find(({ name }) => name === 'Route runners')!;
    const [setup, checkout] = job.steps;
    const steps = [setup, { ...checkout, conclusion: 'success', status: 'completed' }];
    expect(classifyJob({ ...job, conclusion: 'timed_out', steps }, timeout).kind).toBe('real');
  });

  test('a failure without a failed step still requires a runner-loss annotation', () => {
    const annotationsById = { ...first.annotationsById, 147688273705: [] };
    expect(decide({ ...first, annotationsById, newerRunExists: false }).rerun).toBe(false);
  });

  test('gate failures alone do not trigger a retry', () => {
    const jobs = first.jobs.filter(({ name }) => name === 'Native gate');
    expect(classifyJob(jobs[0], first.annotationsById[147698394606]).kind).toBe('gate');
    expect(decide({ ...first, jobs, newerRunExists: false })).toMatchObject({ rerun: false, infraJobs: [] });
  });

  test('a gate that lost its runner can trigger a retry on its own', () => {
    const gate = first.jobs.find(({ name }) => name === 'Native gate')!;
    const job = { ...gate, steps: gate.steps.slice(0, 1) };
    expect(decide({
      ...first, jobs: [job], annotationsById: { [job.id]: lost }, newerRunExists: false
    })).toMatchObject({ rerun: true, infraJobs: [job] });
  });

  test('an in-progress job blocks an infrastructure retry', () => {
    const job = { ...first.jobs.find(({ name }) => name === 'Rust tests')!, status: 'in_progress', conclusion: null };
    expect(decide({ ...first, jobs: [first.jobs[0], job], newerRunExists: false })).toMatchObject({
      rerun: false, reason: `Job ${job.id}: The job had not finished.`
    });
  });

  test('ignores null and missing annotation messages', () => {
    expect(classifyJob(first.jobs[0], [{ message: null }, {}, ...lost]).kind).toBe('infra');
  });

  test('a newer run vetoes retries of qualifying infrastructure failures', () => {
    expect(decide({ ...first, newerRunExists: true })).toMatchObject({ rerun: false, infraJobs: [] });
  });

  test('accepts a same-repository pull request and strips a workflow path ref', () => {
    const run = {
      ...first.run, path: '.github/workflows/e2e.yml@refs/heads/main',
      event: 'pull_request', head_branch: 'feature', head_repository: first.run.repository
    };
    expect(decide({ ...first, run, newerRunExists: false }).rerun).toBe(true);
  });

  test('rejects a pull request from a fork', () => {
    const run = {
      ...first.run, event: 'pull_request', head_branch: 'feature', head_repository: { full_name: 'fork/betteroffice' }
    };
    expect(decide({ ...first, run, newerRunExists: false }).rerun).toBe(false);
  });

  test.each([
    { status: 'in_progress' },
    { conclusion: 'success' },
    { path: '.github/workflows/native-packages.yml' },
    { path: '.github/workflows/ci-infra-retry.yml' },
    { path: '.github/workflows/native-packages-retry.yml' },
    { event: 'workflow_dispatch' },
    { head_branch: 'release' },
    { head_repository: { full_name: 'fork/betteroffice' } }
  ])('rejects an out-of-scope run: %j', (fields) => {
    const run = { ...first.run, ...fields };
    expect(decide({ ...first, run, newerRunExists: false }).rerun).toBe(false);
  });
});

describe('CI infrastructure retry API', () => {
  const repo = first.run.repository.full_name;
  const root = `/repos/${repo}`;
  const run = `${root}/actions/runs/${first.run.id}`;
  const jobs = `${run}/attempts/1/jobs?per_page=100&page=`;
  const annotations = `${root}/check-runs/147688273705/annotations?per_page=100&page=`;
  const gate = `${root}/check-runs/147698394606/annotations?per_page=100&page=1`;
  const recent = `${root}/actions/workflows/ci.yml/runs?branch=main&per_page=10`;
  const post = `${run}/rerun-failed-jobs`;

  test.each([
    'qualifies', 'annotation error', 'newer run', 'newer workflow_dispatch run',
    'newer run at the second lookup', 'attempt changed'
  ] as const)('handles %s', async (scenario) => {
    const dir = mkdtempSync(join(tmpdir(), 'ci-infra-retry-'));
    const summary = join(dir, 'summary.md');
    const env = { GITHUB_TOKEN: 'test-token', REPO: repo, RUN_ID: String(first.run.id), GITHUB_STEP_SUMMARY: summary };
    const oldEnv = Object.entries(env).map(([key]) => [key, process.env[key]] as const);
    const oldExitCode = process.exitCode;
    const next = (path: string) => ({ headers: { Link: `<https://api.github.com${path}>; rel="next"` } });
    const calls: string[] = [];
    const fetch = spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
      const url = new URL(String(input));
      expect(url.origin).toBe('https://api.github.com');
      const path = `${url.pathname}${url.search}`;
      calls.push(path);
      switch (path) {
        case run:
          return Response.json(scenario === 'attempt changed' && calls.length > 1
            ? { ...first.run, run_attempt: 2 } : first.run);
        case `${jobs}1`:
          return Response.json({ jobs: [first.jobs[0]] }, next(`${jobs}2`));
        case `${jobs}2`:
          return Response.json({ jobs: first.jobs.filter(({ name }) => name === 'Native gate') });
        case `${annotations}1`:
          return Response.json([], next(`${annotations}2`));
        case `${annotations}2`:
          return scenario === 'annotation error' ? new Response(null, { status: 503 }) : Response.json(lost);
        case gate:
          return Response.json(first.annotationsById[147698394606]);
        case recent: {
          const newer = scenario === 'newer run' || scenario === 'newer workflow_dispatch run' ||
            (scenario === 'newer run at the second lookup' && calls.filter((path) => path === recent).length === 2);
          const candidate = {
            ...first.run,
            id: first.run.id + 1,
            run_number: first.run.run_number + 1,
            event: scenario === 'newer workflow_dispatch run' ? 'workflow_dispatch' : first.run.event,
            head_sha: newer ? second.run.head_sha : first.run.head_sha
          };
          return Response.json({ workflow_runs: [candidate, {
            ...candidate, id: candidate.id + 1, head_sha: second.run.head_sha,
            head_repository: { full_name: 'fork/betteroffice' }
          }] });
        }
        case post:
          expect(init?.method).toBe('POST');
          return new Response(null, { status: 201 });
        default:
          throw new Error(`Unexpected API request to ${path}`);
      }
    });
    try {
      Object.assign(process.env, env);
      process.exitCode = 0;
      await main();
      expect(process.exitCode).toBe(scenario === 'annotation error' ? 1 : 0);
      expect(calls.filter((path) => path === post)).toHaveLength(scenario === 'qualifies' ? 1 : 0);
      expect(calls).toContain(`${jobs}2`);
      expect(calls).toContain(`${annotations}2`);
      if (scenario === 'qualifies') expect(calls.slice(-3)).toEqual([run, recent, post]);
      if (scenario === 'newer run at the second lookup') expect(calls.slice(-3)).toEqual([recent, run, recent]);
      const lines = readFileSync(summary, 'utf8').trimEnd().split('\n');
      expect(lines).toHaveLength(1);
      expect(lines[0]).toContain({
        qualifies: 'Requested a re-run',
        'annotation error': 'No re-run confirmed: GitHub returned HTTP 503',
        'newer run': 'A newer run',
        'newer workflow_dispatch run': 'A newer run',
        'newer run at the second lookup': 'A newer run',
        'attempt changed': 'The workflow run changed'
      }[scenario]);
    } finally {
      fetch.mockRestore();
      for (const [key, value] of oldEnv) {
        if (value === undefined) delete process.env[key];
        else process.env[key] = value;
      }
      process.exitCode = oldExitCode;
      rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('CI infrastructure retry workflow', () => {
  const retry = readWorkflow('ci-infra-retry');
  const ci = readWorkflow('ci');
  const e2e = readWorkflow('e2e');
  const jobs = [ci, e2e].flatMap((workflow) => Object.values<any>(workflow.jobs));

  test('follows completed CI and end-to-end runs on all branches', () => {
    expect(retry.name).toBe('Retry CI infrastructure failures');
    expect(retry.on).toEqual({ workflow_run: { workflows: [ci.name, e2e.name], types: ['completed'] } });
    expect(retry.on.workflow_run.workflows).not.toContain(retry.name);
    expect(retry.on.workflow_run.workflows).not.toContain(readWorkflow('native-packages-retry').name);
    expect(retry.concurrency).toEqual({
      group: '${{ github.workflow }}-${{ github.event.workflow_run.id }}',
      'cancel-in-progress': false
    });
  });

  test('runs the trusted sparse checkout with only the permissions the retry needs', () => {
    expect(retry.permissions).toEqual({});
    expect(Object.keys(retry.jobs)).toEqual(['rerun']);
    const job = retry.jobs.rerun;
    expect(job['runs-on']).toBe('ubuntu-latest');
    expect(job['timeout-minutes']).toBe(5);
    expect(job.permissions).toEqual({ actions: 'write', checks: 'read', contents: 'read' });
    expect(job.steps).toHaveLength(2);
    expect(job.steps[0]).toEqual({
      uses: 'actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1',
      with: {
        ref: '${{ github.sha }}',
        'persist-credentials': false,
        'sparse-checkout': 'scripts/ci-infra-retry.mjs',
        'sparse-checkout-cone-mode': false
      }
    });
    expect(job.steps[1]).toEqual({
      shell: 'bash', run: 'node scripts/ci-infra-retry.mjs',
      env: {
        GITHUB_TOKEN: '${{ github.token }}', REPO: '${{ github.repository }}',
        RUN_ID: '${{ github.event.workflow_run.id }}'
      }
    });
    for (const step of job.steps) expect(step.run ?? '').not.toContain('${{ github.event.workflow_run.head');
  });

  test('the gate names match the jobs that only check dependency results', () => {
    const names = jobs.filter(({ steps }) => steps?.length === 1 && steps[0].run &&
      Object.values(steps[0].env ?? {}).some((value) => /\$\{\{\s*needs\.[\w-]+\.result\s*\}\}/.test(String(value)))
    ).map(({ name }) => name);
    expect([...GATE_NAMES].sort()).toEqual(names.sort());
  });

  test('every setup prefix matches a leading action on a Kyora job', () => {
    const kyora = jobs.filter((job) => !/^(?:ubuntu|macos|windows)-/.test(job['runs-on']));
    const actions = kyora.flatMap(({ steps = [] }) => {
      const firstRun = steps.findIndex((step: any) => step.run !== undefined);
      const setup = firstRun === -1 ? steps : steps.slice(0, firstRun);
      return setup.flatMap((step: any) => step.uses ? [step.name ?? `Run ${step.uses}`] : []);
    });
    expect(first.jobs[0].steps[0].name).toBe('Set up job');
    expect(SETUP_STEPS).toContain('Set up job');
    for (const prefix of SETUP_STEPS.filter((step) => step !== 'Set up job')) {
      expect(actions.some((action) => action.startsWith(prefix)), prefix).toBe(true);
    }
  });
});
