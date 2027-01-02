import { describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { LABEL, ROUTER, parseGroups } from './ci-route.mjs';

const REPOSITORY = 'openooxml/betteroffice';
const KYORA_CLASSES = ['kyora-4x8', 'kyora-8x8', 'kyora-8x16', 'kyora-16x32'];
const GITHUB_HOSTED = /^(ubuntu|macos|windows)-[\w.-]+$/;
const REUSABLE = '(reusable workflow)';
const NOT_SUPERSEDED = "needs.route.outputs.superseded != 'true'";
const FORK_PR = "github.event_name == 'pull_request' && github.event.pull_request.head.repo.full_name != github.repository";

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
const TRUSTED = ['push to main', 'dispatch', 'same-repository pull request'];
const FORK_EVENTS = ['fork pull request', 'pull request from a deleted fork'];

const VARIABLES: Record<string, Record<string, string>> = {
  unset: {},
  'BO_CI_RUNNER=ubuntu-latest': { BO_CI_RUNNER: 'ubuntu-latest' },
  'BO_CI_RUNNER=kyora-8x8': { BO_CI_RUNNER: 'kyora-8x8' },
  'BO_CI_ROUTER_RUNNER=ubuntu-latest': { BO_CI_ROUTER_RUNNER: 'ubuntu-latest' },
  'BO_CI_ROUTER_RUNNER=kyora-4x8': { BO_CI_ROUTER_RUNNER: 'kyora-4x8' },
  'BO_CI_SPILL=off': { BO_CI_SPILL: 'off' },
};

const FUNCTIONS: Record<string, (...values: any[]) => unknown> = {
  always: () => true,
  cancelled: () => false,
  startsWith: (text, start) => String(text ?? '').toLowerCase().startsWith(String(start).toLowerCase()),
};

// GitHub's expression language as far as these workflows use it: context paths, string, digit and keyword
// literals, the functions above, !, ==, !=, && and ||, and parentheses. Anything else throws.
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
    if (/^\d$/.test(token)) return Number(token);
    if (!/^[A-Za-z_]/.test(token)) throw unsupported();
    if (tokens[at] === '(') {
      if (!Object.hasOwn(FUNCTIONS, token)) throw unsupported();
      const values: unknown[] = [];
      for (take(); tokens[at] !== ')'; ) {
        values.push(or());
        if (tokens[at] === ',') take();
        else if (tokens[at] !== ')') throw unsupported();
      }
      take();
      return FUNCTIONS[token](...values);
    }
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
const macJobs = ['macos-app.yml build'];
const routedJobs = kyoraJobs.filter(({ id, name }) =>
  id !== 'route' &&
  !nativeGateJobs.includes(name) &&
  name !== 'ci.yml rust-gate' &&
  !(name in fixedClassJobs) &&
  !macJobs.includes(name)
);
const routers = jobs.filter(({ id }) => id === 'route');
const routingEnv = (router: (typeof jobs)[number]) => router.job.steps.find((step: any) => step.id === 'route').env;
const groupsOf = (router: (typeof jobs)[number]) => parseGroups(routingEnv(router).ROUTE_GROUPS);
const everyGroup = Object.fromEntries(routers.flatMap((router) => groupsOf(router).map(({ name }) => [name, LABEL])));
const runSteps = (job: any): string[] => (job.steps ?? []).map((step: any) => String(step.run ?? '')).filter(Boolean);

describe('CI runner routing', () => {
  test('CI and End-to-end use their expected default runners', () => {
    expect(Object.fromEntries(kyoraJobs.map(({ name, runners }) => [name, runners['push to main'].unset]))).toEqual({
      'ci.yml packages': ['kyora-4x8'],
      'ci.yml package-tests': ['kyora-8x8'],
      'ci.yml rust': ['kyora-8x16'],
      'ci.yml rust-integration': ['kyora-8x16'],
      'ci.yml rust-features': ['kyora-8x16'],
      'ci.yml rust-features-xlsx-wasm': ['kyora-8x16'],
      'ci.yml rust-gate': ['kyora-4x8'],
      'ci.yml native-viewer': ['kyora-8x16'],
      'ci.yml python': ['kyora-4x8'],
      'ci.yml native-build': ['kyora-8x16'],
      'ci.yml native-packages': ['kyora-8x16'],
      'ci.yml native-parity': ['kyora-8x16'],
      'ci.yml render-parity': ['kyora-8x16'],
      'ci.yml native': ['kyora-8x16'],
      'ci.yml audit': ['kyora-4x8'],
      'ci.yml native-hooks': ['kyora-8x16'],
      'ci.yml route': [LABEL],
      'e2e.yml route': ['kyora-4x8'],
      'e2e.yml corpus': ['kyora-8x8'],
      'e2e.yml browser-build': ['kyora-8x8'],
      'e2e.yml browser': ['kyora-8x8'],
      'macos-app.yml build': ['kyora-macos'],
    });
    const hosted = jobs.filter((entry) => /^(ci|e2e)\.yml /.test(entry.name) && !kyoraJobs.includes(entry));
    expect(hosted.map(({ name }) => name).sort()).toEqual(['e2e.yml publish']);
    for (const { name, runners } of kyoraJobs.filter((entry) => !macJobs.includes(entry.name))) {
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

  test('the macOS app build uses kyora runners only for trusted events while BO_CI_RUNNER is unset', () => {
    const { job, runners } = jobs.find((entry) => entry.name === 'macos-app.yml build')!;
    expect(job['runs-on']).toBe(`\${{ (${FORK_PR} || vars.BO_CI_RUNNER) && 'macos-15' || 'kyora-macos' }}`);
    for (const [event, byVariables] of Object.entries(runners)) {
      for (const [variables, labels] of Object.entries(byVariables)) {
        const useKyora = TRUSTED.includes(event) && !('BO_CI_RUNNER' in VARIABLES[variables]);
        expect(labels, `${event}, ${variables}`).toEqual([useKyora ? 'kyora-macos' : 'macos-15']);
      }
    }
    for (const id of ['sign', 'release']) {
      expect(jobs.find((entry) => entry.name === `macos-app.yml ${id}`)!.job['runs-on'], id).toBe('macos-15');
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

  test('each router uses its workflow default and honors runner overrides on fork pull requests', () => {
    expect(routers.map(({ name }) => name).sort()).toEqual(['ci.yml route', 'e2e.yml route']);
    for (const router of routers) {
      const { name, file, job } = router;
      expect(job.if, name).toBeUndefined();
      for (const event of Object.keys(EVENTS)) {
        expect(router.runners[event].unset, name).toEqual([file === 'ci.yml' ? LABEL : 'kyora-4x8']);
        expect(router.runners[event]['BO_CI_ROUTER_RUNNER=ubuntu-latest'], name).toEqual([LABEL]);
        expect(router.runners[event]['BO_CI_ROUTER_RUNNER=kyora-4x8'], name).toEqual(['kyora-4x8']);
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
        ? 'packages python native_viewer package_tests:2:self rust:4:self render_parity:self'
        : 'browser:4:self corpus:self');
      expect(env.BO_CI_SH_LIMIT, name).toBe('${{ vars.BO_CI_SH_LIMIT }}');
      expect(env.BO_CI_SH_STALL_S, name).toBe('${{ vars.BO_CI_SH_STALL_S }}');
      const groups = groupsOf(router);
      expect(job.outputs, name).toEqual({
        superseded: '${{ steps.newest.outputs.superseded }}',
        ...Object.fromEntries(groups.map((group) => [group.name, `\${{ steps.route.outputs.${group.name} }}`])),
      });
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

  test('jobs that wait for the router use their fallback runners when outputs are missing or empty', () => {
    const consumers = jobs.filter(({ job }) => [job.needs].flat().includes('route'));
    expect(consumers.map(({ name }) => name).sort()).toEqual([
      'ci.yml audit', 'ci.yml native', 'ci.yml native-build', 'ci.yml native-hooks', 'ci.yml native-parity',
      'ci.yml native-viewer', 'ci.yml package-tests', 'ci.yml packages', 'ci.yml python',
      'ci.yml render-parity', 'ci.yml rust', 'ci.yml rust-features', 'ci.yml rust-features-xlsx-wasm',
      'ci.yml rust-gate', 'ci.yml rust-integration',
      'e2e.yml browser', 'e2e.yml browser-build', 'e2e.yml corpus',
    ]);
    const emptyOutputs = Object.fromEntries(Object.keys(everyGroup).map((group) => [group, '']));
    for (const entry of consumers) {
      const condition = entry.name === 'ci.yml render-parity'
        ? "${{ !cancelled() && needs.native-build.result == 'success' && needs.native-parity.result == 'success' }}"
        : `\${{ ${/^ci\.yml (native|rust-gate)$/.test(entry.name) ? 'always()' : '!cancelled()'} && ${NOT_SUPERSEDED} }}`;
      expect(entry.job.if, entry.name).toBe(condition);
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

  const repairWarning = "::warning::dpkg's repair did not finish within 3 minutes; its lock may still be held";

  test('Playwright installs browsers without system packages, which only a separate retried install-deps step adds', () => {
    const installers = jobs.filter(({ job }) => runSteps(job).some((run) => /\bplaywright install-deps\b/.test(run)));
    expect(installers.map(({ name }) => name).sort()).toEqual(['ci.yml render-parity', 'e2e.yml browser', 'visual-fidelity.yml measure']);
    for (const { name, job } of jobs) {
      for (const run of runSteps(job)) {
        expect(run, name).not.toMatch(/--with-deps\b/);
        if (/\bplaywright install-deps\b/.test(run)) {
          expect(run, name).not.toMatch(/\bplaywright install(?!-deps)\b/);
          expect(run.match(/\bplaywright\s+install-deps\b/g), name).toHaveLength(1);
          expect(run, name).toMatch(/^for attempt in 1 2 3; do\n  if timeout --kill-after=[1-9]\d*s [1-9]\d*m bunx playwright install-deps chromium; then exit 0; else status=\$\?; fi$/m);
          expect(run, name).not.toMatch(/\btimeout \d+ bunx playwright install-deps\b/);
          expect(run, name).toContain(`  if [ "$status" = 124 ] || [ "$status" = 137 ]; then
    echo "$warning (timed out)"
    sudo pkill -KILL -x apt-get || true
    sudo pkill -KILL -x dpkg || true
    sudo DEBIAN_FRONTEND=noninteractive timeout --kill-after=10s 3m sh -c 'until dpkg --configure -a || [ $? -ne 2 ]; do sleep 5; done' ||
      echo "${repairWarning}"
  else`);
          expect(run, name).not.toMatch(/dpkg --configure -a.*\|\|\s*true/);
          expect(run.trimEnd(), name).toMatch(/\ndone\necho "::group::Resolver diagnosis"\ncat \/etc\/resolv\.conf \|\| true\nresolvectl status 2>\/dev\/null \| head -20 \|\| true\ngetent hosts archive\.ubuntu\.com \|\| echo "lookup failed"\necho "::endgroup::"\nexit 1$/);
          expect(run, name).toMatch(/Acquire::Retries "1"; Acquire::http::Timeout "20"; Acquire::https::Timeout "20"; DPkg::Lock::Timeout "60"; Acquire::AllowReleaseInfoChange::Label "true";' \| sudo tee \/etc\/apt\/apt\.conf\.d\/80-ci-retries\b/);
          expect(run, name).not.toMatch(/AllowReleaseInfoChange(?!::Label "true";)|allow-releaseinfo-change/);
        }
      }
    }
  });

  test('Chromium installation waits for the dpkg lock but retries with unconfigured packages', () => {
    const stubs = {
      sudo: 'if [[ $1 == DEBIAN_FRONTEND=* ]]; then shift; fi; exec "$@"',
      timeout: 'shift 2; [[ $1 == sh ]] || exec "$@"; shift; : > repairs; /bin/sh -e "$@" || exit 124',
      bunx: 'echo install; [[ -f unlocked ]] || exit 124',
      dpkg: `printf x >> repairs
if [[ $SCENARIO == unconfigured ]]; then : > unlocked; exit 1; fi
if [[ $(<repairs) == xxx && $SCENARIO == released ]]; then : > unlocked; exit 0; fi
echo "dpkg: database locked" >&2
exit 2`,
      sleep: '[[ $1 != 5 || $(<repairs) != xxx ]]',
      tee: 'read -r line', pkill: ':', cat: ':', resolvectl: ':', head: ':', getent: ':',
    };
    for (const file of ['ci.yml', 'e2e.yml', 'visual-fidelity.yml']) {
      const { run } = jobs.filter((entry) => entry.file === file)
        .flatMap(({ job }) => job.steps ?? [])
        .find((step: any) => step.name === 'Install the Chromium system packages');
      for (const scenario of ['released', 'held', 'unconfigured']) {
        const cwd = mkdtempSync(join(tmpdir(), 'chromium-deps-'));
        try {
          for (const [command, body] of Object.entries(stubs)) {
            writeFileSync(join(cwd, command), `#!/bin/bash\n${body}\n`, { mode: 0o755 });
          }
          const result = spawnSync('/bin/bash', ['-e', '-c', run], {
            cwd, env: { PATH: cwd, SCENARIO: scenario }, encoding: 'utf8', timeout: 30_000,
          });
          const context = `${file} ${scenario}: ${result.stderr}`;
          const held = scenario === 'held';
          expect(result.status, context).toBe(held ? 1 : 0);
          expect(readFileSync(join(cwd, 'repairs'), 'utf8'), context).toBe(scenario === 'unconfigured' ? 'x' : 'xxx');
          const events = result.stdout.match(/^(?:install|::warning::dpkg.*|::group::Resolver diagnosis)$/gm);
          expect(events, context).toEqual(held
            ? ['install', repairWarning, 'install', repairWarning, 'install', repairWarning, '::group::Resolver diagnosis']
            : ['install', 'install']);
        } finally {
          rmSync(cwd, { recursive: true, force: true });
        }
      }
    }
  }, 30_000);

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

  test('the Rust jobs have separate timeouts and the named gate always checks all four', () => {
    const { job: rust } = jobs.find(({ name }) => name === 'ci.yml rust')!;
    const { job: integration } = jobs.find(({ name }) => name === 'ci.yml rust-integration')!;
    const { job: features } = jobs.find(({ name }) => name === 'ci.yml rust-features')!;
    const { job: xlsxWasm } = jobs.find(({ name }) => name === 'ci.yml rust-features-xlsx-wasm')!;
    const { job: gate } = jobs.find(({ name }) => name === 'ci.yml rust-gate')!;
    expect(rust.name).toBe('Rust tests');
    expect(rust['timeout-minutes']).toBe(75);
    expect(integration.name).toBe('Rust integration tests');
    expect(integration['timeout-minutes']).toBe(75);
    expect(features.name).toBe('Rust optional features');
    expect(features['timeout-minutes']).toBe(60);
    expect(xlsxWasm.name).toBe('Rust optional features (XLSX, WebAssembly, PDFium)');
    expect(xlsxWasm['timeout-minutes']).toBe(75);
    expect(gate.name).toBe('Rust gate');
    expect(gate['timeout-minutes']).toBe(5);
    expect(gate.needs).toEqual(['route', 'rust', 'rust-integration', 'rust-features', 'rust-features-xlsx-wasm']);
    expect(gate.if).toBe(`\${{ always() && ${NOT_SUPERSEDED} }}`);
    expect(gate['runs-on']).toBe("${{ vars.BO_CI_RUNNER || 'kyora-4x8' }}");
  });

  test('the Rust gate checks all four job results', () => {
    const { job } = jobs.find(({ name }) => name === 'ci.yml rust-gate')!;
    expect(job.steps).toHaveLength(1);
    const [step] = job.steps;
    expect(step.env).toEqual({
      RUST_RESULT: '${{ needs.rust.result }}',
      RUST_INTEGRATION_RESULT: '${{ needs.rust-integration.result }}',
      RUST_FEATURES_RESULT: '${{ needs.rust-features.result }}',
      RUST_FEATURES_XLSX_WASM_RESULT: '${{ needs.rust-features-xlsx-wasm.result }}',
    });
    expect(step.run).toBe('[[ "$RUST_RESULT" == "success" && "$RUST_INTEGRATION_RESULT" == "success" && "$RUST_FEATURES_RESULT" == "success" && "$RUST_FEATURES_XLSX_WASM_RESULT" == "success" ]]');
  });

  test.each(['rust-integration', 'rust-features', 'rust-features-xlsx-wasm'])('%s uses the same runner selection as Rust tests', (id) => {
    const rust = jobs.find(({ name }) => name === 'ci.yml rust')!;
    const other = jobs.find(({ name }) => name === `ci.yml ${id}`)!;
    expect(other.job['runs-on']).toBe(rust.job['runs-on']);
    for (const event of FORK_EVENTS) {
      for (const vars of Object.values(VARIABLES)) {
        const rustRunner = rust.runsOn(EVENTS[event], vars);
        expect(rustRunner, event).toEqual(rust.runsOn(EVENTS['same-repository pull request'], vars));
        expect(other.runsOn(EVENTS[event], vars), event).toEqual(rustRunner);
      }
    }
  });

  test('the Rust jobs split unit and doc tests, integration tests and optional features', () => {
    const { job: rust } = jobs.find(({ name }) => name === 'ci.yml rust')!;
    const { job: integration } = jobs.find(({ name }) => name === 'ci.yml rust-integration')!;
    const { job: features } = jobs.find(({ name }) => name === 'ci.yml rust-features')!;
    const { job: xlsxWasm } = jobs.find(({ name }) => name === 'ci.yml rust-features-xlsx-wasm')!;
    const stepLabel = (step: { name?: string; uses?: string }) => step.name ?? step.uses;
    const setup = [
      'actions/checkout@v7.0.1',
      'Free disk space',
      'Detect Rust workspace',
      './.github/actions/rust-toolchain',
      'jdx/mr-boxington-action@b3ef673bd77c5426927fe8836c6185cdae04c2dd',
      'Route Cargo through mbx',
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
    expect(rust.steps.find((step: any) => step.name === 'Test').run.trim().split('\n')).toEqual([
      'cargo test --lib --bins',
      'cargo test --doc',
    ]);
    expect(integration.steps.map(stepLabel)).toEqual([
      ...setup,
      'actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce',
      'Test',
      'Disk usage',
      'Remove the build folder before the cache export',
    ]);
    expect(integration.env).toEqual(rust.env);
    expect(integration.steps.find((step: any) => step.name === 'Test').run).toBe('node scripts/rust-integration-tests.mjs');
    expect(integration.steps.at(-2)).toEqual(rust.steps.at(-1));
    expect(integration.steps.at(-1)).toEqual({
      name: 'Remove the build folder before the cache export',
      if: "always() && steps.ws.outputs.present == 'true'",
      run: 'rm -rf target',
    });
    expect(features.steps.map(stepLabel)).toEqual([
      ...setup,
      'Clippy optional features',
      'Test optional features',
      'Test the DOCX PDF adapter',
      'Test the XLSX PDF adapter',
    ]);
    expect(xlsxWasm.steps.map(stepLabel)).toEqual([
      ...setup,
      'Test XLSX optional features',
      'Test XLSX stored formats with serde_json arbitrary_precision',
      'Read the locked wasm-bindgen version',
      'taiki-e/install-action@dfae9bf3d6f6c6f20ef4ebb3486c01a51341ff12',
      'actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce',
      'Test JavaScript-free WebAssembly',
      'Check DOCX PDF text with PDFium',
      'Remove the build folder before the cache export',
    ]);
    expect(xlsxWasm.steps.at(-1)).toEqual(integration.steps.at(-1));
    expect(xlsxWasm.env).toEqual(features.env);
    const nodeSetup = (job: any) => job.steps.find((step: any) => step.uses?.startsWith('actions/setup-node@'));
    expect(nodeSetup(integration)).toEqual(nodeSetup(xlsxWasm));
    for (const [id, job, toolchain] of [
      ['rust-integration', integration, undefined],
      ['rust-features', features, { components: 'clippy, rustfmt' }],
      ['rust-features-xlsx-wasm', xlsxWasm, { targets: 'wasm32-unknown-unknown' }],
    ]) {
      expect(job.steps.find((step: any) => step.uses === './.github/actions/rust-toolchain').with).toEqual(toolchain);
      const cache = job.steps.find((step: any) => step.id === 'mbx').with;
      if (id === 'rust-features') {
        expect(cache.backend).toBe('local');
        expect(cache['cache-generation']).toBeUndefined();
      } else {
        expect(cache['cache-generation']).toBe(`${id}-v1`);
      }
      for (const step of job.steps.slice(setup.length)) {
        if (step.name === 'Disk usage' || step.name === 'Remove the build folder before the cache export') continue;
        expect(step.if, step.name).toBe("steps.ws.outputs.present == 'true'");
      }
    }
  });

  test('XLSX PDF compiles for Wasm without the default features', () => {
    const { job } = jobs.find(({ name }) => name === 'ci.yml packages')!;
    expect(runSteps(job).join('\n')).toContain(
      'cargo check -p betteroffice-xlsx --target wasm32-unknown-unknown --no-default-features --features pdf',
    );
  });

  test('the Rust optional features jobs run each Cargo command exactly once', () => {
    const { job: features } = jobs.find(({ name }) => name === 'ci.yml rust-features')!;
    const { job: xlsxWasm } = jobs.find(({ name }) => name === 'ci.yml rust-features-xlsx-wasm')!;
    const commands = [features, xlsxWasm].flatMap(runSteps)
      .flatMap((run) => run.split(/(?<!\\)\n/))
      .filter((line) => /\bcargo\s/.test(line));
    expect(commands).toEqual([
      'cargo clippy -p betteroffice-drawingml --all-targets --all-features -- -D warnings',
      'cargo clippy -p betteroffice-metafile --all-targets --all-features -- -D warnings',
      'cargo clippy -p betteroffice-docx-parse --all-targets --features tiff,metafile -- -D warnings',
      'cargo clippy -p betteroffice-docx-edit --all-targets --features wasm -- -D warnings',
      'cargo clippy -p betteroffice-docx --all-targets --all-features -- -D warnings',
      'cargo clippy -p betteroffice-docx-layout --all-targets --features pdf,base-latin,test-support -- -D warnings',
      'cargo clippy -p betteroffice-xlsx-raster -p betteroffice-xlsx --all-targets --features pdf -- -D warnings',
      'cargo clippy -p betteroffice-pptx --all-targets --all-features -- -D warnings',
      'cargo clippy -p betteroffice-pptx-render --all-targets --features pdf -- -D warnings',
      'cargo clippy -p betteroffice-agents --all-targets --no-default-features -- -D warnings',
      'cargo clippy -p betteroffice-xlsx-ops -p betteroffice-xlsx --all-targets --features unstable-track-moves,unstable-track-visibility -- -D warnings',
      'cargo clippy -p betteroffice-vsdx-edit --all-targets --all-features -- -D warnings',
      'cargo clippy -p betteroffice-fonts --all-targets --features build -- -D warnings',
      'cargo clippy -p betteroffice-fonts --all-targets --features woff2 -- -D warnings',
      'cargo clippy -p betteroffice-fonts --all-targets --features manager -- -D warnings',
      'cargo clippy -p betteroffice-fonts --all-targets --features manager,fonts-latin,fonts-intl,fonts-cjk -- -D warnings',
      'cargo test -p betteroffice-drawingml --all-features',
      'cargo test -p betteroffice-metafile --all-features',
      'cargo test -p betteroffice-docx-parse --features tiff,metafile',
      'cargo test -p betteroffice-docx --all-features',
      'cargo test -p betteroffice-pptx --all-features',
      'cargo test --locked -p betteroffice-pptx-render --features pdf --lib pdf::',
      'cargo test --locked -p betteroffice-pptx --no-default-features --features pdf --test pdf',
      'cargo test -p betteroffice-pptx-edit --features test-counters --test attach_scaling',
      'cargo test -p betteroffice-pptx-edit -p betteroffice-pptx-engine --features betteroffice-pptx-edit/messages,betteroffice-pptx-engine/messages --lib messages::',
      'cargo test -p betteroffice-pptx-parse --features test-counters --test splice_scaling',
      'cargo test -p betteroffice-vsdx-edit --features wasm',
      'cargo test -p betteroffice-docx-edit --features wasm --lib -- wasm:: wasm_memory::',
      'cargo test -p betteroffice-docx-layout --no-default-features --test without_base_latin',
      'cargo test -p betteroffice-docx-layout --features base-latin --test base_latin',
      'cargo test -p betteroffice-docx-layout --features wasm-query,test-support',
      'cargo test -p betteroffice-docx-edit --features base-latin --test base_latin',
      'cargo test -p betteroffice-fonts --features build',
      'cargo test -p betteroffice-fonts --features woff2',
      'cargo test -p betteroffice-fonts --features manager',
      'cargo test -p betteroffice-fonts --features manager,fonts-latin,fonts-intl,fonts-cjk',
      'cargo test --locked -p betteroffice-docx-layout --features pdf,base-latin,test-support --lib pdf::',
      'cargo test --locked -p betteroffice-xlsx-raster --features pdf --lib pdf::',
      'cargo test --locked -p betteroffice-xlsx --features pdf --lib --test pdf --test read_header_footer',
      'cargo test -p betteroffice-xlsx-ops -p betteroffice-xlsx --features unstable-track-moves,unstable-track-visibility',
      'cargo test --locked -p betteroffice-xlsx-ops --features serde_json/arbitrary_precision --lib preserved_format',
      'package_id=$(cargo pkgid --locked wasm-bindgen)',
      'cargo test -p betteroffice-wasm-no-js-tests --target wasm32-unknown-unknown',
      'cargo run --locked -p betteroffice-docx --features pdf --example pdf_agreement -- "$out" \\\n' +
        '  crates/docx-edit/tests/fixtures crates/betteroffice-docx/tests/fixtures crates/betteroffice-docx/tests/corpus/fixtures',
    ]);
  });

  test('the Package gate leaves room for a cold Wasm build on kyora runners', () => {
    expect(jobs.find(({ name }) => name === 'ci.yml packages')!.job['timeout-minutes']).toBe(75);
  });

  test('the Package tests leave room for a busy runner fleet', () => {
    expect(jobs.find(({ name }) => name === 'ci.yml package-tests')!.job['timeout-minutes']).toBe(90);
  });

  test('the Native gate jobs have separate timeouts and the named gate always checks all three', () => {
    const { job: build, workflow } = jobs.find(({ name }) => name === 'ci.yml native-build')!;
    const { job: packages } = jobs.find(({ name }) => name === 'ci.yml native-packages')!;
    const { job: parity } = jobs.find(({ name }) => name === 'ci.yml native-parity')!;
    const { job: gate } = jobs.find(({ name }) => name === 'ci.yml native')!;
    expect(workflow.on.pull_request).toBeNull();
    expect(build['timeout-minutes']).toBe(65);
    expect(packages.name).toBe('Native package tests (${{ matrix.shard }})');
    expect(packages['timeout-minutes']).toBe('${{ matrix.limit }}');
    expect(timeouts(packages)).toEqual([45, 45, 30, 30]);
    expect(parity['timeout-minutes']).toBe(50);
    expect(build.needs).toBe('route');
    expect(parity.needs).toBe('route');
    expect(packages.needs).toEqual(['native-build', 'native-parity']);
    expect(build.if).toBe(`\${{ !cancelled() && ${NOT_SUPERSEDED} }}`);
    expect(parity.if).toBe(`\${{ !cancelled() && ${NOT_SUPERSEDED} }}`);
    expect(packages.if).toBe("${{ !cancelled() && needs.native-build.result == 'success' && needs.native-parity.result == 'success' }}");
    expect(gate.name).toBe('Native gate');
    expect(gate['timeout-minutes']).toBe(5);
    expect(gate.needs).toEqual(['route', 'native-build', 'native-packages', 'native-parity']);
    expect(gate.if).toBe(`\${{ always() && ${NOT_SUPERSEDED} }}`);
  });

  test('the Native gate checks all three job results', () => {
    const { job } = jobs.find(({ name }) => name === 'ci.yml native')!;
    expect(job.steps).toHaveLength(1);
    const [step] = job.steps;
    expect(step.env).toEqual({
      NATIVE_BUILD_RESULT: '${{ needs.native-build.result }}',
      NATIVE_PACKAGES_RESULT: '${{ needs.native-packages.result }}',
      NATIVE_PARITY_RESULT: '${{ needs.native-parity.result }}',
    });
    expect(step.run).toBe('[[ "$NATIVE_BUILD_RESULT" == "success" && "$NATIVE_PACKAGES_RESULT" == "success" && "$NATIVE_PARITY_RESULT" == "success" ]]');
  });

  test.each(['rust-gate', 'native'])('%s needs every job in its family', (gate) => {
    const { job, workflow } = jobs.find(({ name }) => name === `ci.yml ${gate}`)!;
    const prefix = gate === 'rust-gate' ? 'rust' : 'native-';
    const family = Object.keys(workflow.jobs).filter((id) =>
      id.startsWith(prefix) && id !== gate && id !== 'native-viewer' && id !== 'native-hooks'
    );
    expect([...job.needs].sort()).toEqual(['route', ...family].sort());
  });

  test.each(['rust-gate', 'native'])('%s succeeds only when every result is success', (gate) => {
    const { job } = jobs.find(({ name }) => name === `ci.yml ${gate}`)!;
    const [step] = job.steps;
    const results = ['success', 'failure', 'cancelled', 'skipped', ''];
    const axes = Object.fromEntries(job.needs.filter((id: string) => id !== 'route').map((id: string) => [id, results]));
    for (const row of combinations(axes)) {
      const needs = Object.fromEntries(Object.entries(row).map(([id, result]) => [id, { result }]));
      let condition = step.run.slice(3, -3).replaceAll('"success"', "'success'");
      for (const [key, expression] of Object.entries(step.env)) {
        const [result] = resolve(expression, { needs });
        condition = condition.replace(`"$${key}"`, `'${result}'`);
      }
      expect(evaluate(condition, {}), JSON.stringify(row)).toBe(Object.values(row).every((result) => result === 'success'));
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

const TESTED_ON_MAIN: Record<string, string> = { 'ci.yml': 'route', 'e2e.yml': 'route', 'native-packages.yml': 'newest' };
const workflowOf = (file: string) => Bun.YAML.parse(readFileSync(new URL(file, directory), 'utf8')) as any;
const fill = (text: string, context: Record<string, unknown>) =>
  text.replace(/\$\{\{(.*?)\}\}/gs, (_, expression) => String(evaluate(expression, context)));
const bare = (condition: string) => condition.trim().replace(/^\$\{\{(.*)\}\}$/s, '$1');

// Which jobs run and which are skipped when every job that runs succeeds.
function outcome(file: string, github: object, superseded: boolean) {
  const { jobs: all } = workflowOf(file);
  const results: Record<string, string> = {};
  const settle = (id: string): string => {
    if (results[id]) return results[id];
    const { needs = [], if: condition } = all[id];
    const upstream = Object.fromEntries([needs].flat().map((need: string) =>
      [need, { result: settle(need), outputs: need === TESTED_ON_MAIN[file] && superseded ? { superseded: 'true' } : {} }]));
    const wanted = condition === undefined || Boolean(evaluate(bare(condition), { github, needs: upstream }));
    const waits = !/\b(always|cancelled)\(/.test(condition ?? '');
    return (results[id] = wanted && (!waits || Object.values(upstream).every(({ result }) => result === 'success')) ? 'success' : 'skipped');
  };
  for (const id of Object.keys(all)) settle(id);
  return results;
}

// A day on main: GitHub starts the waiting runs of a group one at a time, in the order in which they joined it.
function merges(file: string, commits: { at: number; message: string; joined?: number }[], minutes = 60) {
  const { concurrency, jobs: all } = workflowOf(file);
  const looks = all[TESTED_ON_MAIN[file]].steps.find((step: any) => step.id === 'newest');
  const free = new Map<string, number>();
  const shown: { at: number; start: number; shown: string }[] = [];
  const joined = (index: number) => commits[index].joined ?? commits[index].at;
  for (const index of [...commits.keys()].sort((a, b) => joined(a) - joined(b))) {
    const { at, message } = commits[index];
    const github = {
      event_name: 'push', ref: 'refs/heads/main', repository: REPOSITORY, run_id: 100 + index, run_attempt: '1',
      event: { head_commit: { message } },
    };
    const group = fill(concurrency.group, { github });
    const start = Math.max(joined(index), free.get(group) ?? 0);
    const newer = commits.some((other, later) => later > index && other.at <= start);
    const results = outcome(file, github, newer && Boolean(evaluate(looks.if, { github })));
    delete results[TESTED_ON_MAIN[file]];
    const kinds = [...new Set(Object.values(results))];
    free.set(group, start + (kinds.includes('success') ? minutes : 1));
    shown[index] = { at, start, shown: kinds.length === 1 ? (kinds[0] === 'success' ? 'tested' : 'skipped') : 'mixed' };
  }
  return shown;
}

describe('main tests only its newest commit', () => {
  const files = Object.keys(TESTED_ON_MAIN);

  test('three quick merges: the first is tested, the second is skipped, the newest is tested', () => {
    for (const file of files) {
      expect(merges(file, [{ at: 0, message: 'a' }, { at: 2, message: 'b' }, { at: 4, message: 'c' }]), file).toEqual([
        { at: 0, start: 0, shown: 'tested' },
        { at: 2, start: 60, shown: 'skipped' },
        { at: 4, start: 61, shown: 'tested' },
      ]);
    }
  });

  test('the newest commit is tested when its run joins the line before an older one', () => {
    for (const file of files) {
      expect(merges(file, [{ at: 0, message: 'a' }, { at: 2, message: 'b', joined: 5 }, { at: 4, message: 'c' }]), file).toEqual([
        { at: 0, start: 0, shown: 'tested' },
        { at: 2, start: 120, shown: 'skipped' },
        { at: 4, start: 60, shown: 'tested' },
      ]);
    }
  });

  test('a release commit starts at once and is tested whole, also when a later merge follows', () => {
    for (const file of files) {
      expect(merges(file, [{ at: 0, message: 'a' }, { at: 2, message: 'chore: release (#1)\n\nbody' }, { at: 4, message: 'c' }]), file).toEqual([
        { at: 0, start: 0, shown: 'tested' },
        { at: 2, start: 2, shown: 'tested' },
        { at: 4, start: 60, shown: 'tested' },
      ]);
    }
  });

  test('a commit is skipped as a whole or tested as a whole', () => {
    for (const file of files) {
      const github = { ...EVENTS['push to main'], ref: 'refs/heads/main' };
      const { [TESTED_ON_MAIN[file]]: look, ...tests } = outcome(file, github, true);
      expect(look, file).toBe('success');
      expect(new Set(Object.values(tests)), file).toEqual(new Set(['skipped']));
      expect(new Set(Object.values(outcome(file, github, false))), file).toEqual(new Set(['success']));
    }
  });

  test('waiting runs are never cancelled, and a person who runs a commit again gets it tested', () => {
    for (const file of files) {
      const { concurrency, jobs: all } = workflowOf(file);
      const looks = all[TESTED_ON_MAIN[file]].steps.find((step: any) => step.id === 'newest');
      const push = { ...EVENTS['push to main'], run_id: 7, run_attempt: '2' };
      expect([fill(concurrency['cancel-in-progress'], { github: push }), fill(concurrency.queue, { github: push })], file).toEqual(['false', 'max']);
      expect(evaluate(looks.if, { github: push }), file).toBe(false);
      expect(looks['continue-on-error'], file).toBe(true);
    }
  });

  test('a dispatched run never shares the group of the pushes to main', () => {
    const dispatched = (file: string, ref: string) =>
      fill(workflowOf(file).concurrency.group, { github: { ...EVENTS.dispatch, ref, run_id: 7 } });
    expect(dispatched('e2e.yml', 'refs/heads/main')).toBe('e2e-7');
    expect(dispatched('native-packages.yml', 'refs/heads/main')).toBe('native-packages-refs/heads/main');
    expect(dispatched('native-packages.yml', 'refs/heads/feature')).toBe('native-packages-refs/heads/feature');
    for (const file of files) expect(fill(workflowOf(file).concurrency.queue, { github: EVENTS.dispatch }), file).toBe('single');
  });

  test('pull requests keep one group each and cancel their own older run', () => {
    for (const file of files) {
      const { concurrency, jobs: all } = workflowOf(file);
      const looks = all[TESTED_ON_MAIN[file]].steps.find((step: any) => step.id === 'newest');
      const github = { event_name: 'pull_request', repository: REPOSITORY, run_id: 7, run_attempt: '1', event: { pull_request: { number: 12 } } };
      expect(fill(concurrency.group, { github }), file).toEndWith('-12');
      expect([fill(concurrency['cancel-in-progress'], { github }), fill(concurrency.queue, { github })], file).toEqual(['true', 'single']);
      expect(evaluate(looks.if, { github }), file).toBe(false);
    }
  });
});
