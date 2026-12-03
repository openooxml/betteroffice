import { describe, expect, test } from 'bun:test';
import { readFileSync, readdirSync } from 'node:fs';
import { LABEL, ROUTER, parseGroups } from './ci-route.mjs';

const REPOSITORY = 'openooxml/betteroffice';
const KYORA_CLASSES = ['kyora-4x8', 'kyora-8x8', 'kyora-8x16', 'kyora-16x32'];
const GITHUB_HOSTED = /^(ubuntu|macos|windows)-[\w.-]+$/;
const REUSABLE = '(reusable workflow)';

const pullRequest = (headRepository: string | null) => ({
  event_name: 'pull_request',
  repository: REPOSITORY,
  event: { pull_request: { head: { repo: headRepository && { full_name: headRepository } } } },
});

const EVENTS: Record<string, object> = {
  'push to main': { event_name: 'push', repository: REPOSITORY, event: {} },
  dispatch: { event_name: 'workflow_dispatch', repository: REPOSITORY, event: { inputs: {} } },
  'same-repository pull request': pullRequest(REPOSITORY),
  'fork pull request': pullRequest('contributor/betteroffice'),
  'pull request from a deleted fork': pullRequest(null),
};
const FORK_EVENTS = ['fork pull request', 'pull request from a deleted fork'];

const VARIABLES: Record<string, Record<string, string>> = {
  unset: {},
  'BO_CI_RUNNER=ubuntu-latest': { BO_CI_RUNNER: 'ubuntu-latest' },
  'BO_CI_RUNNER=kyora-8x8': { BO_CI_RUNNER: 'kyora-8x8' },
  'BO_CI_ROUTER_RUNNER=ubuntu-latest': { BO_CI_ROUTER_RUNNER: 'ubuntu-latest' },
  'BO_CI_SPILL=off': { BO_CI_SPILL: 'off' },
};

// GitHub's expression language as far as runs-on uses it: context paths, string and keyword
// literals, !, ==, !=, && and ||, and parentheses. Anything else throws.
function evaluate(source: string, context: Record<string, unknown>): unknown {
  const tokens = source.match(/'(?:[^']|'')*'|[A-Za-z_][\w.-]*|==|!=|&&|\|\||[!()]|\S/g) ?? [];
  let at = 0;
  const unsupported = () => new Error(`unsupported expression: ${source}`);
  const take = () => {
    if (at >= tokens.length) throw unsupported();
    return tokens[at++];
  };
  const primary = (): unknown => {
    const token = take();
    if (token === '(') {
      const value = or();
      if (take() !== ')') throw unsupported();
      return value;
    }
    if (token.startsWith("'")) return token.slice(1, -1).replaceAll("''", "'");
    if (token === 'true' || token === 'false') return token === 'true';
    if (token === 'null') return null;
    if (!/^[A-Za-z_]/.test(token) || tokens[at] === '(') throw unsupported();
    return token
      .split('.')
      .reduce<unknown>((value, key) => (value == null ? null : ((value as any)[key] ?? null)), context);
  };
  const unary = (): unknown => {
    if (tokens[at] !== '!') return primary();
    take();
    return !unary();
  };
  const comparison = (): unknown => {
    const left = unary();
    const operator = tokens[at];
    if (operator !== '==' && operator !== '!=') return left;
    take();
    const equal = equals(left, unary());
    return operator === '==' ? equal : !equal;
  };
  const and = (): unknown => {
    let value = comparison();
    while (tokens[at] === '&&') {
      take();
      const right = comparison();
      value = value ? right : value;
    }
    return value;
  };
  const or = (): unknown => {
    let value = and();
    while (tokens[at] === '||') {
      take();
      const right = and();
      value = value ? value : right;
    }
    return value;
  };
  const value = or();
  if (at !== tokens.length) throw unsupported();
  return value;
}

function equals(left: unknown, right: unknown): boolean {
  if (typeof left === 'string' && typeof right === 'string') {
    return left.toLowerCase() === right.toLowerCase();
  }
  if (typeof left === typeof right) return left === right;
  const number = (value: unknown) =>
    value === null || (typeof value === 'string' && value.trim() === '')
      ? 0
      : typeof value === 'object'
        ? NaN
        : Number(value);
  return number(left) === number(right);
}

function resolve(runsOn: unknown, context: Record<string, unknown>): string[] {
  if (Array.isArray(runsOn)) return runsOn.flatMap((label) => resolve(label, context));
  if (typeof runsOn !== 'string') throw new Error(`unsupported runs-on: ${JSON.stringify(runsOn)}`);
  const expression = runsOn.match(/^\$\{\{(.*)\}\}$/s);
  if (expression) return [String(evaluate(expression[1], context))];
  if (runsOn.includes('${{')) throw new Error(`unsupported runs-on: ${runsOn}`);
  return [runsOn];
}

// GitHub's matrix expansion: axes multiply, exclude removes, include extends the original rows it
// does not contradict or adds a row of its own.
function combinations(matrix: any): Record<string, unknown>[] {
  if (matrix === undefined) return [{}];
  if (typeof matrix !== 'object' || JSON.stringify(matrix).includes('${{')) {
    throw new Error(`runs-on reads a matrix that is an expression: ${JSON.stringify(matrix)}`);
  }
  const { include = [], exclude = [], ...axes } = matrix;
  const matches = (row: Record<string, unknown>, entry: Record<string, unknown>) =>
    Object.entries(entry).every(([key, value]) => JSON.stringify(row[key]) === JSON.stringify(value));
  let rows: Record<string, unknown>[] = Object.keys(axes).length === 0 ? [] : [{}];
  for (const [key, values] of Object.entries<unknown[]>(axes)) {
    rows = rows.flatMap((row) => values.map((value) => ({ ...row, [key]: value })));
  }
  rows = rows.filter((row) => !exclude.some((entry: any) => matches(row, entry)));
  const added: Record<string, unknown>[] = [];
  for (const entry of include) {
    const original = Object.fromEntries(Object.entries(entry).filter(([key]) => key in axes));
    const extended = rows.filter((row) => matches(row, original));
    if (extended.length === 0) added.push({ ...entry });
    for (const row of extended) Object.assign(row, entry);
  }
  return [...rows, ...added];
}

const directory = new URL('../.github/workflows/', import.meta.url);
const jobs = readdirSync(directory)
  .filter((file) => /\.ya?ml$/.test(file))
  .flatMap((file) => {
    const workflow = Bun.YAML.parse(readFileSync(new URL(file, directory), 'utf8')) as any;
    const triggers: string[] =
      typeof workflow.on === 'string' ? [workflow.on] : Array.isArray(workflow.on) ? workflow.on : Object.keys(workflow.on);
    return Object.entries<any>(workflow.jobs).flatMap(([id, job]) => {
      const readsMatrix = JSON.stringify(job['runs-on'] ?? '').includes('matrix.');
      const legs = () => (readsMatrix || !job.strategy?.matrix ? 1 : combinations(job.strategy.matrix).length);
      return (readsMatrix ? combinations(job.strategy?.matrix) : [{}]).map((matrix) => {
        // A router output names the GitHub-hosted label for its group; an empty one leaves the job on kyora.
        const runsOn = (github: object, vars: object, outputs: Record<string, string> = {}) =>
          job.uses ? [REUSABLE] : resolve(job['runs-on'], { github, vars, matrix, needs: { route: { outputs } } });
        const runners: Record<string, Record<string, string[]>> = {};
        for (const [event, github] of Object.entries(EVENTS)) {
          runners[event] = {};
          for (const [variables, vars] of Object.entries(VARIABLES)) runners[event][variables] = runsOn(github, vars);
        }
        const suffix =
          typeof matrix.name === 'string' ? ` (${matrix.name})` : Object.keys(matrix).length > 0 ? ` ${JSON.stringify(matrix)}` : '';
        return { name: `${file} ${id}${suffix}`, file, id, workflow, triggers, job, legs, runsOn, runners };
      });
    });
  });

function timeouts(job: any): unknown[] {
  const timeout = job['timeout-minutes'];
  const key = typeof timeout === 'string' ? timeout.match(/^\$\{\{\s*matrix\.(\w+)\s*\}\}$/)?.[1] : undefined;
  return key ? combinations(job.strategy?.matrix).map((row) => row[key]) : [timeout];
}

const githubHosted = (labels: string[]) => labels.length === 1 && GITHUB_HOSTED.test(labels[0]);
const resolved = (runners: Record<string, Record<string, string[]>>) =>
  Object.values(runners).flatMap((byVariables) => Object.values(byVariables));
const kyoraJobs = jobs.filter(({ runners }) =>
  resolved(runners).some((labels) => labels[0] !== REUSABLE && !githubHosted(labels))
);
const nativeGateJobs = ['ci.yml native-build', 'ci.yml native-packages', 'ci.yml native-parity', 'ci.yml native'];
const fixedClassJobs = { 'ci.yml audit': 'kyora-4x8', 'ci.yml native-hooks': 'kyora-8x16' };
const routedJobs = kyoraJobs.filter(({ id, name }) =>
  id !== 'route' && !nativeGateJobs.includes(name) && name !== 'ci.yml rust-gate' && !(name in fixedClassJobs)
);
const routers = jobs.filter(({ id }) => id === 'route');
const routingEnv = (router: (typeof jobs)[number]) => router.job.steps.find((step: any) => step.id === 'route').env;
const groupsOf = (router: (typeof jobs)[number]) => parseGroups(routingEnv(router).ROUTE_GROUPS);
const everyGroup = Object.fromEntries(routers.flatMap((router) => groupsOf(router).map(({ name }) => [name, LABEL])));
const runSteps = (job: any): string[] => (job.steps ?? []).map((step: any) => String(step.run ?? '')).filter(Boolean);

describe('CI runner routing', () => {
  test('CI and End-to-end default to their kyora classes except for the timings upload', () => {
    expect(Object.fromEntries(kyoraJobs.map(({ name, runners }) => [name, runners['push to main'].unset]))).toEqual({
      'ci.yml packages': ['kyora-4x8'],
      'ci.yml package-tests': ['kyora-8x8'],
      'ci.yml rust': ['kyora-8x16'],
      'ci.yml rust-features': ['kyora-8x16'],
      'ci.yml rust-gate': ['kyora-4x8'],
      'ci.yml native-viewer': ['kyora-8x16'],
      'ci.yml python': ['kyora-4x8'],
      'ci.yml native-build': ['kyora-8x16'],
      'ci.yml native-packages': ['kyora-8x16'],
      'ci.yml native-parity': ['kyora-8x16'],
      'ci.yml native': ['kyora-8x16'],
      'ci.yml audit': ['kyora-4x8'],
      'ci.yml native-hooks': ['kyora-8x16'],
      'ci.yml route': ['kyora-4x8'],
      'e2e.yml route': ['kyora-4x8'],
      'e2e.yml corpus': ['kyora-8x8'],
      'e2e.yml browser-build': ['kyora-8x8'],
      'e2e.yml browser': ['kyora-8x8'],
    });
    const hosted = jobs.filter((entry) => /^(ci|e2e)\.yml /.test(entry.name) && !kyoraJobs.includes(entry));
    expect(hosted.map(({ name }) => name).sort()).toEqual(['e2e.yml publish']);
    for (const { name, runners } of kyoraJobs) {
      for (const event of Object.keys(EVENTS)) {
        expect(runners[event].unset, `${name}: ${event}`).toEqual(runners['push to main'].unset);
        expect(runners[event]['BO_CI_RUNNER=kyora-8x8'], `${name}: ${event}`).toEqual(['kyora-8x8']);
      }
      for (const labels of resolved(runners)) {
        expect(githubHosted(labels) || (labels.length === 1 && KYORA_CLASSES.includes(labels[0])), name).toBe(true);
      }
    }
  });

  test('Native gate jobs select their runners without routing or spill', () => {
    for (const name of nativeGateJobs) {
      const { job } = jobs.find((entry) => entry.name === name)!;
      expect(job['runs-on'], name).toBe("${{ vars.BO_CI_RUNNER || 'kyora-8x16' }}");
    }
  });

  test('the audit and native panic hooks select a fixed class without routing or spill', () => {
    for (const [name, label] of Object.entries(fixedClassJobs)) {
      const { job } = jobs.find((entry) => entry.name === name)!;
      expect(job['runs-on'], name).toBe(`\${{ vars.BO_CI_RUNNER || '${label}' }}`);
    }
  });

  test('CI and End-to-end share runner selection across pull requests and honor BO_CI_RUNNER=ubuntu-latest', () => {
    for (const { name, file, runners } of jobs) {
      if (runners['push to main'].unset[0] === REUSABLE) continue;
      for (const event of FORK_EVENTS) {
        for (const variables of Object.keys(VARIABLES)) {
          const labels = runners[event][variables];
          const context = `${name}: ${event}, ${variables}`;
          if (file === 'ci.yml' || file === 'e2e.yml') {
            expect(labels, context).toEqual(runners['same-repository pull request'][variables]);
          } else {
            expect(githubHosted(labels), context).toBe(true);
          }
        }
      }
      for (const event of Object.keys(EVENTS)) {
        expect(githubHosted(runners[event]['BO_CI_RUNNER=ubuntu-latest']), `${name}: ${event}`).toBe(true);
      }
    }
  });

  test('each router runs for fork pull requests and defaults to kyora-4x8 with router and global overrides', () => {
    expect(routers.map(({ name }) => name).sort()).toEqual(['ci.yml route', 'e2e.yml route']);
    for (const router of routers) {
      const { name, job } = router;
      expect(job.if, name).toBeUndefined();
      for (const event of Object.keys(EVENTS)) {
        expect(router.runners[event].unset, name).toEqual(['kyora-4x8']);
        expect(router.runners[event]['BO_CI_ROUTER_RUNNER=ubuntu-latest'], name).toEqual([LABEL]);
        const overrides = { BO_CI_RUNNER: 'kyora-8x8', BO_CI_ROUTER_RUNNER: LABEL };
        expect(router.runsOn(EVENTS[event], overrides), name).toEqual(['kyora-8x8']);
      }
    }
  });

  test('router groups are exactly the jobs that read them', () => {
    for (const router of routers) {
      const { name, file, job } = router;
      expect(job.name, name).toBe(ROUTER);
      expect(job.permissions, name).toEqual({ actions: 'read', contents: 'read' });
      for (const step of job.steps) expect(step['continue-on-error'], `${name}: ${step.name ?? step.uses}`).toBe(true);
      const env = routingEnv(router);
      expect(env.ROUTE_GROUPS, name).toBe(file === 'ci.yml'
        ? 'packages python native_viewer package_tests:4:self rust:2:self'
        : 'browser:6:self corpus:self');
      expect(env.BO_CI_SH_LIMIT, name).toBe('${{ vars.BO_CI_SH_LIMIT }}');
      expect(env.BO_CI_SH_STALL_S, name).toBe('${{ vars.BO_CI_SH_STALL_S }}');
      const groups = groupsOf(router);
      expect(job.outputs, name).toEqual(
        Object.fromEntries(groups.map((group) => [group.name, `\${{ steps.route.outputs.${group.name} }}`]))
      );
      const routed = routedJobs.filter((entry) => entry.file === file);
      const readers = new Map<string, string[]>();
      for (const group of groups) {
        const moved = routed.filter((entry) => githubHosted(entry.runsOn(EVENTS['push to main'], {}, { [group.name]: LABEL })));
        expect(moved.reduce((slots, entry) => slots + entry.legs(), 0), `${name}: ${group.name}`).toBe(group.slots);
        for (const entry of moved) readers.set(entry.name, [...(readers.get(entry.name) ?? []), group.name]);
      }
      for (const entry of routed) {
        expect(readers.get(entry.name), entry.name).toHaveLength(1);
        expect([entry.job.needs].flat(), entry.name).toContain('route');
      }
    }
  });

  test('every route consumer falls back when router outputs are missing or empty', () => {
    const consumers = jobs.filter(({ job }) => [job.needs].flat().includes('route'));
    expect(consumers.map(({ name }) => name).sort()).toEqual([
      'ci.yml native-viewer', 'ci.yml package-tests', 'ci.yml packages', 'ci.yml python',
      'ci.yml rust', 'ci.yml rust-features',
      'e2e.yml browser', 'e2e.yml browser-build', 'e2e.yml corpus',
    ]);
    const emptyOutputs = Object.fromEntries(Object.keys(everyGroup).map((group) => [group, '']));
    for (const entry of consumers) {
      expect(entry.job.if, entry.name).toBe('${{ !cancelled() }}');
      const fallback = entry.runners['push to main'].unset;
      for (const [event, github] of Object.entries(EVENTS)) {
        for (const [variables, vars] of Object.entries(VARIABLES)) {
          const expected = vars.BO_CI_RUNNER ? [vars.BO_CI_RUNNER] : fallback;
          const context = `${entry.name}: ${event}, ${variables}`;
          expect(entry.runners[event][variables], context).toEqual(expected);
          expect(entry.runsOn(github, vars, emptyOutputs), context).toEqual(expected);
        }
      }
    }
  });

  test('ROUTE_PEER_GROUPS matches the other router groups and is empty on E2E dispatch', () => {
    for (const router of routers) {
      const peer = routers.find((other) => other.file !== router.file)!;
      for (const event of Object.keys(EVENTS)) {
        const expected = router.file === 'e2e.yml' && event === 'dispatch' ? '' : routingEnv(peer).ROUTE_GROUPS;
        const groups = resolve(routingEnv(router).ROUTE_PEER_GROUPS, { github: EVENTS[event] });
        expect(groups, `${router.name}: ${event}`).toEqual([expected]);
      }
    }
  });

  test('package tests run on four shards with lint and Wasm depth coverage on separate legs', () => {
    const { job } = jobs.find(({ name }) => name === 'ci.yml package-tests')!;
    expect(job.name).toBe('Package tests (${{ matrix.shard }}/4)');
    expect(job.strategy.matrix).toEqual({ shard: [1, 2, 3, 4] });
    const suite = job.steps.find((step: any) => step.name === 'Test');
    expect(suite.run).toBe('bun run test --shard=${{ matrix.shard }}/4');
    expect(suite.if).toBeUndefined();
    expect(job.steps.find((step: any) => step.name === 'Lint the workflows').if).toBe('matrix.shard == 1');
    expect(job.steps.find((step: any) => step.name === 'Test DOCX at depth 128 on Wasm').if).toBe('matrix.shard == 2');
  });

  test('the browser matrix keeps three production shards and two plugin-host shards, the second with the DOCX harness', () => {
    const { job } = jobs.find(({ name }) => name === 'e2e.yml browser')!;
    expect(job.name).toBe('${{ matrix.name }}');
    expect(combinations(job.strategy.matrix)).toEqual([
      { shard: 1, name: 'Browser editors (1/3)' },
      { shard: 2, name: 'Browser editors (2/3)' },
      { shard: 3, name: 'Browser editors (3/3)' },
      { shard: 4, plugins: '1/2', name: 'Browser plugin hosts (1/2)' },
      { shard: 5, plugins: '2/2', name: 'Browser plugin hosts and DOCX harness (2/2)' },
    ]);
    expect(job.env?.BETTEROFFICE_BROWSER_SHARD).toBeUndefined();
    const editors = job.steps.find((step: any) => step.name === 'Run the production editors in Chromium');
    expect(editors.if).toBe('matrix.shard <= 3');
    expect(editors.env.BETTEROFFICE_BROWSER_SHARD).toBe('${{ matrix.shard }}/3');
    const plugins = job.steps.find((step: any) => step.name === 'Run the editor plugin hosts in Chromium');
    expect(plugins.if).toBe('matrix.shard >= 4');
    expect(plugins.env.BETTEROFFICE_BROWSER_SHARD).toBe('${{ matrix.plugins }}');
    const harness = job.steps.find((step: any) => step.name === 'Run the harness-gated docx editor in Chromium');
    expect(harness.if).toBe('matrix.shard == 5');
    expect(harness.env.DOCX_PEERLESS_HARNESS).toBe('1');
    expect(harness.env.BETTEROFFICE_BROWSER_SHARD).toBeUndefined();
    const report = job.steps.find((step: any) => step.name === 'Upload browser report and failure traces');
    expect(report.with.name).toBe('e2e-browser-${{ matrix.shard }}');
  });

  test('route outputs select GitHub-hosted runners for all events and overrides take priority', () => {
    for (const entry of routedJobs) {
      for (const event of Object.keys(EVENTS)) {
        expect(entry.runsOn(EVENTS[event], {}, everyGroup), `${entry.name}: ${event}`).toEqual([LABEL]);
        expect(entry.runners[event]['BO_CI_ROUTER_RUNNER=ubuntu-latest'], entry.name).toEqual(entry.runners[event].unset);
        expect(entry.runsOn(EVENTS[event], VARIABLES['BO_CI_ROUTER_RUNNER=ubuntu-latest'], everyGroup), entry.name).toEqual([LABEL]);
        expect(entry.runsOn(EVENTS[event], VARIABLES['BO_CI_RUNNER=kyora-8x8'], everyGroup), entry.name).toEqual(['kyora-8x8']);
        expect(entry.runsOn(EVENTS[event], VARIABLES['BO_CI_SPILL=off'], everyGroup), entry.name).toEqual(
          entry.runners['push to main'].unset
        );
      }
    }
  });

  test('Playwright installs browsers without system packages, which only a separate retried install-deps step adds', () => {
    const installers = jobs.filter(({ job }) => runSteps(job).some((run) => /\bplaywright install-deps\b/.test(run)));
    expect(installers.map(({ name }) => name).sort()).toEqual(['e2e.yml browser', 'visual-fidelity.yml measure']);
    for (const { name, job } of jobs) {
      for (const run of runSteps(job)) {
        expect(run, name).not.toMatch(/--with-deps\b/);
        if (/\bplaywright install-deps\b/.test(run)) {
          expect(run, name).not.toMatch(/\bplaywright install(?!-deps)\b/);
          expect(run, name).toMatch(/for attempt in 1 2 3\b/);
          expect(run, name).toMatch(/\bif bunx playwright install-deps chromium; then exit 0; fi\b/);
          expect(run, name).not.toMatch(/\btimeout \d+ bunx playwright install-deps\b/);
          expect(run, name).toMatch(/Acquire::Retries "1"; Acquire::http::Timeout "20"; Acquire::https::Timeout "20"; DPkg::Lock::Timeout "60"; Acquire::AllowReleaseInfoChange::Label "true";' \| sudo tee \/etc\/apt\/apt\.conf\.d\/80-ci-retries\b/);
          expect(run, name).not.toMatch(/AllowReleaseInfoChange(?!::Label "true";)|allow-releaseinfo-change/);
        }
      }
    }
  });

  test('kyora jobs read no secrets, write nothing, use no Docker and end before the class timeout', () => {
    for (const { name, id, workflow, triggers, job } of kyoraJobs) {
      expect(triggers, name).not.toContain('pull_request_target');
      expect(triggers, name).not.toContain('workflow_run');
      expect(JSON.stringify([workflow.env ?? null, workflow.defaults ?? null, job]), name).not.toMatch(/\bsecrets\b/);
      expect(workflow.permissions, name).toEqual({ contents: 'read' });
      // The router reads the Actions API; every other kyora job keeps the workflow's read-only contents token.
      expect(job.permissions, name).toEqual(id === 'route' ? { actions: 'read', contents: 'read' } : undefined);
      expect(job.services, name).toBeUndefined();
      expect(job.container, name).toBeUndefined();
      for (const step of job.steps) {
        expect(String(step.uses ?? ''), name).not.toMatch(/^docker:\/\/|^docker\/|^EmbarkStudios\/cargo-deny-action@/);
      }
      for (const timeout of timeouts(job)) expect(timeout, name).toBeLessThan(120);
    }
  });

  test('the Rust jobs have separate timeouts and the named gate always checks both', () => {
    const { job: rust } = jobs.find(({ name }) => name === 'ci.yml rust')!;
    const { job: features } = jobs.find(({ name }) => name === 'ci.yml rust-features')!;
    const { job: gate } = jobs.find(({ name }) => name === 'ci.yml rust-gate')!;
    expect(rust.name).toBe('Rust tests');
    expect(rust['timeout-minutes']).toBe(90);
    expect(features.name).toBe('Rust optional features');
    expect(features['timeout-minutes']).toBe(60);
    expect(gate.name).toBe('Rust gate');
    expect(gate['timeout-minutes']).toBe(5);
    expect(gate.needs).toEqual(['rust', 'rust-features']);
    expect(gate.if).toBe('${{ always() }}');
    expect(gate['runs-on']).toBe("${{ vars.BO_CI_RUNNER || 'kyora-4x8' }}");
  });

  test('the Rust gate succeeds only when both jobs report success', () => {
    const { job } = jobs.find(({ name }) => name === 'ci.yml rust-gate')!;
    expect(job.steps).toHaveLength(1);
    const [step] = job.steps;
    expect(step.env).toEqual({
      RUST_RESULT: '${{ needs.rust.result }}',
      RUST_FEATURES_RESULT: '${{ needs.rust-features.result }}',
    });
    expect(step.run).toBe('[[ "$RUST_RESULT" == "success" && "$RUST_FEATURES_RESULT" == "success" ]]');
    const results = ['success', 'failure', 'cancelled', 'skipped'];
    for (const rust of results) {
      for (const features of results) {
        const condition = step.run.slice(3, -3)
          .replace('"$RUST_RESULT"', `'${rust}'`)
          .replace('"$RUST_FEATURES_RESULT"', `'${features}'`)
          .replaceAll('"success"', "'success'");
        const exitCode = evaluate(condition, {}) ? 0 : 1;
        expect(exitCode, `${rust}, ${features}`).toBe(rust === 'success' && features === 'success' ? 0 : 1);
      }
    }
  });

  test('Rust optional features use the same runner selection as Rust tests', () => {
    const rust = jobs.find(({ name }) => name === 'ci.yml rust')!;
    const features = jobs.find(({ name }) => name === 'ci.yml rust-features')!;
    expect(features.job['runs-on']).toBe(rust.job['runs-on']);
    for (const event of FORK_EVENTS) {
      for (const vars of Object.values(VARIABLES)) {
        const rustRunner = rust.runsOn(EVENTS[event], vars);
        expect(rustRunner, event).toEqual(rust.runsOn(EVENTS['same-repository pull request'], vars));
        expect(features.runsOn(EVENTS[event], vars), event).toEqual(rustRunner);
      }
    }
  });

  test('only the optional feature checks move to the Rust optional features job', () => {
    const { job: rust } = jobs.find(({ name }) => name === 'ci.yml rust')!;
    const { job: features } = jobs.find(({ name }) => name === 'ci.yml rust-features')!;
    const stepLabel = (step: { name?: string; uses?: string }) => step.name ?? step.uses;
    const setup = [
      'actions/checkout@v7.0.1',
      'Free disk space',
      'Detect Rust workspace',
      './.github/actions/rust-toolchain',
      'Swatinem/rust-cache@v2',
    ];
    expect(rust.steps.map(stepLabel)).toEqual([
      ...setup,
      'Format check',
      'Clippy',
      'Lint standalone Rust bindings',
      'Test the native heap counters and panic lines, then free their build for the workspace tests',
      'Lint the standalone fuzz package',
      'Test',
      'Test DOCX at depth 128 in Rust',
      'Package publishable crates',
      'taiki-e/install-action@v2',
      'License and advisory gate',
      'License and advisory gate for the fuzz package',
      'Disk usage',
    ]);
    expect(features.steps.map(stepLabel)).toEqual([
      ...setup,
      'Clippy optional features',
      'Test optional features',
    ]);
    for (const step of features.steps.slice(-2)) {
      expect(step.if, step.name).toBe("steps.ws.outputs.present == 'true'");
    }
  });

  test('the Package gate leaves room for a cold Wasm build on its self-hosted class', () => {
    expect(jobs.find(({ name }) => name === 'ci.yml packages')!.job['timeout-minutes']).toBe(75);
  });

  test('the Native gate jobs have separate timeouts and the named gate always checks all three', () => {
    const { job: build, workflow } = jobs.find(({ name }) => name === 'ci.yml native-build')!;
    const { job: packages } = jobs.find(({ name }) => name === 'ci.yml native-packages')!;
    const { job: parity } = jobs.find(({ name }) => name === 'ci.yml native-parity')!;
    const { job: gate } = jobs.find(({ name }) => name === 'ci.yml native')!;
    expect(workflow.on.pull_request).toBeNull();
    expect(build['timeout-minutes']).toBe(60);
    expect(packages.name).toBe('Native package tests (${{ matrix.format }})');
    expect(packages.strategy['fail-fast']).toBe(false);
    expect(packages['timeout-minutes']).toBe('${{ matrix.timeout }}');
    expect(combinations(packages.strategy.matrix)).toEqual([
      { format: 'docx', timeout: 40 },
      { format: 'xlsx', timeout: 35 },
      { format: 'pptx', timeout: 35 },
    ]);
    expect(parity['timeout-minutes']).toBe(45);
    expect(build.needs).toBeUndefined();
    expect(parity.needs).toBeUndefined();
    expect(packages.needs).toEqual(['native-build', 'native-parity']);
    for (const job of [build, packages, parity]) expect(job.if, job.name).toBeUndefined();
    expect(gate.name).toBe('Native gate');
    expect(gate['timeout-minutes']).toBe(5);
    expect(gate.needs).toEqual(['native-build', 'native-packages', 'native-parity']);
    expect(gate.if).toBe('${{ always() }}');
  });

  test('the Native gate succeeds only when all three jobs report success', () => {
    const { job } = jobs.find(({ name }) => name === 'ci.yml native')!;
    expect(job.steps).toHaveLength(1);
    const [step] = job.steps;
    expect(step.env).toEqual({
      NATIVE_BUILD_RESULT: '${{ needs.native-build.result }}',
      NATIVE_PACKAGES_RESULT: '${{ needs.native-packages.result }}',
      NATIVE_PARITY_RESULT: '${{ needs.native-parity.result }}',
    });
    expect(step.run).toBe('[[ "$NATIVE_BUILD_RESULT" == "success" && "$NATIVE_PACKAGES_RESULT" == "success" && "$NATIVE_PARITY_RESULT" == "success" ]]');
    const results = ['success', 'failure', 'cancelled', 'skipped'];
    for (const build of results) {
      for (const packages of results) {
        for (const parity of results) {
          const condition = step.run.slice(3, -3)
            .replace('"$NATIVE_BUILD_RESULT"', `'${build}'`)
            .replace('"$NATIVE_PACKAGES_RESULT"', `'${packages}'`)
            .replace('"$NATIVE_PARITY_RESULT"', `'${parity}'`)
            .replaceAll('"success"', "'success'");
          const exitCode = evaluate(condition, {}) ? 0 : 1;
          expect(exitCode, `${build}, ${packages}, ${parity}`).toBe(build === 'success' && packages === 'success' && parity === 'success' ? 0 : 1);
        }
      }
    }
  });

  test('the expression subset follows GitHub where routing depends on it', () => {
    const context = { github: pullRequest(null), vars: {}, matrix: { suite: 'corpus' } };
    expect(evaluate('github.event.pull_request.head.repo.full_name != github.repository', context)).toBe(true);
    expect(evaluate("vars.BO_CI_RUNNER || 'kyora-4x8'", context)).toBe('kyora-4x8');
    expect(evaluate("!(matrix.suite == 'CORPUS') && 'a' || 'b'", context)).toBe('b');
    expect(evaluate("null == ''", context)).toBe(true);
    expect(evaluate('matrix.guard == false', { matrix: { guard: [] } })).toBe(false);
    expect(() => evaluate("fromJSON('[]')", context)).toThrow('unsupported expression');
    expect(combinations({ os: ['a', 'b'], include: [{ os: 'a', x: 1 }, { os: 'c' }, { y: 2 }] })).toEqual([
      { os: 'a', x: 1, y: 2 },
      { os: 'b', y: 2 },
      { os: 'c' },
    ]);
  });
});
