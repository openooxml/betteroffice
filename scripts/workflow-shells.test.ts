import { describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const workflows = new URL('../.github/workflows/', import.meta.url);
const actions = new URL('../.github/actions/', import.meta.url);
const toolchainFile = new URL('../rust-toolchain.toml', import.meta.url);
const nativeJob = 'native-dist.yml bindings';
const upstream = /^dtolnay\/rust-toolchain@/i;
const workflowToolActions = './.workflow-tools/.github/actions';

// These steps also run on windows-latest, where a bash default would replace pwsh.
const WINDOWS_STEPS = [
  'native-dist.yml bindings: Install dependencies',
  'native-dist.yml bindings: Build binding',
  'native-dist.yml bindings: Build the JS entries',
  'native-dist.yml bindings: Test binding',
];

// GitHub runs `shell: bash` as `bash --noprofile --norc -eo pipefail {0}`; with no shell at all it runs `bash -e {0}`.
const pipefail = (shell: unknown) => shell === 'bash' || (typeof shell === 'string' && /\bpipefail\b/.test(shell));
const label = (step: any) => step.name ?? String(step.run).split('\n')[0];

const jobs = readdirSync(workflows)
  .filter((file) => /\.ya?ml$/.test(file))
  .flatMap((file) => {
    const workflow = Bun.YAML.parse(readFileSync(new URL(file, workflows), 'utf8')) as any;
    return Object.entries<any>(workflow.jobs).map(([id, job]) => ({
      name: `${file} ${id}`,
      job,
      shell: workflow.defaults?.run?.shell,
      env: workflow.env,
    }));
  });

const workflowSteps = jobs.flatMap(({ name, job }) =>
  (job.steps ?? []).map((step: any) => ({ name, step }))
);

const compositeActions = readdirSync(actions, { withFileTypes: true })
  .filter((entry) => entry.isDirectory())
  .map((entry) => {
    const action = Bun.YAML.parse(readFileSync(new URL(`${entry.name}/action.yml`, actions), 'utf8')) as any;
    return { name: entry.name, inputs: action.inputs, steps: action.runs?.steps ?? [] };
  });

const runSteps = jobs.flatMap(({ name, job, shell }) =>
  (job.steps ?? [])
    .filter((step: any) => step.run !== undefined)
    .map((step: any) => ({
      name: `${name}: ${label(step)}`,
      job,
      shell: step.shell ?? job.defaults?.run?.shell ?? shell,
    }))
);

const rustCommand = /(?:^|[\s(;&|=])(?:cargo|rustc|rustup|wasm-pack|napi[ \t]+build)(?=\s|[);&|]|$)/;
const bunScript = /\bbun[ \t]+run[ \t]+(?:(?:--(?:cwd|filter)(?:=|[ \t]+)(?:"[^"\n]+"|'[^'\n]+'|\S+)|--[\w-]+)[ \t]+)*["']?([\w:./-]+)/g;

function needsRust(job: string, step: { uses?: string; run?: string }): boolean {
  if (step.uses === './.github/actions/wasm-toolchain' || step.uses === `${workflowToolActions}/wasm-toolchain`) return true;
  const run = (step.run ?? '').replace(/^[ \t]*#.*$/gm, '').replace(/\\\r?\n/g, ' ');
  if (rustCommand.test(run)) return true;
  if (job === 'ci.yml python' && /\bpython -m pip install\b[^\n]* -e\b/.test(run)) return true;
  if (/\bnode[ \t]+scripts\/office-quality\/build-(?:native|format|roundtrip)\.mjs(?=\s|$)/.test(run)) return true;
  const scripts = run.replace(/\$\{\{.*?\}\}/g, 'expression').matchAll(bunScript);
  return [...scripts].some(([, script]) => /wasm|native/.test(script));
}

const isMbx = (step: any) => /^jdx\/mr-boxington-action@/i.test(step.uses ?? '');
const isMbxShim = (step: any) => step?.name === 'Route Cargo through mbx';
const mainOnly = "${{ github.ref == 'refs/heads/main' }}";

function migratedCacheProblems({ name, job, env }: (typeof jobs)[number]): string[] {
  const problems: string[] = [];
  const options = job.steps.find(isMbx)?.with;
  if ((job.env?.MBX_TARGET_VIEWS ?? env?.MBX_TARGET_VIEWS) !== '0') problems.push('MBX_TARGET_VIEWS');
  if (options?.['isolate-objects-cache'] !== "${{ runner.environment == 'github-hosted' }}") problems.push('isolate-objects-cache');
  const shim = job.steps.findIndex(isMbxShim);
  const firstRust = job.steps.findIndex((step: any) => needsRust(name, step));
  if (shim < 0 || (firstRust >= 0 && shim >= firstRust)) problems.push('Cargo shim before first Rust step');
  const save = options?.['save-on-workflow-dispatch'];
  const requiresDispatchSave = /^(e2e|visual-fidelity)\.yml /.test(name);
  if (requiresDispatchSave ? save !== mainOnly : save !== undefined && save !== mainOnly) problems.push('save-on-workflow-dispatch');
  return problems;
}

describe('workflow shells', () => {
  test('every run step runs under bash with pipefail, except the native binding steps that also run on Windows', () => {
    expect(runSteps.length).toBeGreaterThan(0);
    const without = runSteps.filter(({ shell }) => !pipefail(shell));
    expect(without.map(({ name }) => name).sort()).toEqual([...WINDOWS_STEPS].sort());
    for (const { name, job } of without) {
      const systems = (job.strategy?.matrix?.platform ?? []).map((platform: any) => platform.os);
      expect(systems, name).toContain('windows-latest');
      expect(systems.some((os: string) => !os.startsWith('windows-')), name).toBe(true);
    }
  });

  test('every composite action run step declares shell: bash', () => {
    const steps = compositeActions.flatMap(({ name, steps }) =>
      steps
        .filter((step: any) => step.run !== undefined)
        .map((step: any) => ({ name: `${name}: ${label(step)}`, shell: step.shell }))
    );
    expect(steps.length).toBeGreaterThan(0);
    for (const { name, shell } of steps) expect(shell, name).toBe('bash');
  });
});

describe('workflow caches', () => {
  test('every Rust cache step saves only on main', () => {
    const steps = workflowSteps.filter(({ step }) => /^Swatinem\/rust-cache@/i.test(step.uses ?? ''));
    expect(steps.length).toBeGreaterThan(0);
    for (const { name, step } of steps) {
      expect(step.with?.['save-if'], `${name}: ${step.uses}`).toBe("${{ github.ref == 'refs/heads/main' }}");
    }
  });

  test('M11: migrated jobs cache through mbx and route Cargo through its shim', () => {
    const migrated = /^(ci|e2e|visual-fidelity)\.yml |^release\.yml test$/;
    const benchmark = 'rust-cache-benchmark.yml measure';
    expect(workflowSteps.filter(({ name, step }) => migrated.test(name) && /^Swatinem\/rust-cache@/i.test(step.uses ?? ''))).toEqual([]);
    const mbxJobs = jobs.filter(({ job }) => (job.steps ?? []).some(isMbx));
    expect(mbxJobs.map(({ name }) => name)).toContain(benchmark);
    expect(new Set(mbxJobs.map(({ job }) => {
      const step = job.steps.find(isMbx);
      return `${step.uses} ${step.with?.version}`;
    })).size).toBe(1);
    for (const entry of mbxJobs) {
      const { name, job } = entry;
      const index = job.steps.findIndex(isMbx);
      expect(job.steps.filter(isMbx), name).toHaveLength(1);
      const step = job.steps[index];
      expect(step.uses, name).toMatch(/^jdx\/mr-boxington-action@[0-9a-f]{40}$/);
      expect(step.with?.version, name).toMatch(/^\d+\.\d+\.\d+$/);
      if (name === benchmark) {
        expect(step.with, name).toEqual({ version: step.with.version, backend: 'local' });
      } else {
        expect(name).toMatch(migrated);
        expect(step.with?.backend, name).toBeUndefined();
        expect(step.with?.['github-cache-mode'], name).toBe('objects');
        expect(step.with?.['cache-links'], name).toBe(false);
        expect(step.with?.['cache-generation'], name).toMatch(/-v1$/);
        expect(step.with?.['save-on-pull-request'], name).toBeUndefined();
        expect(step.with?.['save-on-protected-branch'], name).toBeUndefined();
        expect(migratedCacheProblems(entry), name).toEqual([]);
      }
      const route = job.steps[index + 1];
      expect(isMbxShim(route), name).toBe(true);
      expect(route.if, name).toBe(step.if);
      expect(route.run, name).toContain('mbx setup --yes');
      expect(route.run, name).toContain('>> "$GITHUB_PATH"');
      expect(
        job.steps.slice(0, index).some((s: any) => /rust-toolchain$/.test(s.uses ?? '')),
        `${name}: toolchain before mbx`
      ).toBe(true);
    }
  });

  test.each(['MBX_TARGET_VIEWS', 'isolate-objects-cache', 'Cargo shim before first Rust step', 'save-on-workflow-dispatch'])(
    'M11: the migrated cache guard detects a missing or misplaced %s', (setting) => {
      const entry = jobs.find(({ name }) => name === 'visual-fidelity.yml measure')!;
      expect(migratedCacheProblems(entry)).toEqual([]);
      const changed = structuredClone(entry);
      if (setting === 'MBX_TARGET_VIEWS') {
        delete changed.env?.MBX_TARGET_VIEWS;
        delete changed.job.env?.MBX_TARGET_VIEWS;
      } else if (setting === 'Cargo shim before first Rust step') {
        const steps = changed.job.steps;
        const [shim] = steps.splice(steps.findIndex(isMbxShim), 1);
        const rust = steps.findIndex((step: any) => needsRust(changed.name, step));
        expect(rust).toBeGreaterThanOrEqual(0);
        steps.splice(rust + 1, 0, shim);
      } else {
        delete changed.job.steps.find(isMbx).with[setting];
      }
      expect(migratedCacheProblems(changed)).toEqual([setting]);
    },
  );

  test('M1: wasm-pack and wasm-bindgen provisioning precede both timed wasm phases', () => {
    const steps: any[] = jobs.find(({ name }) => name === 'rust-cache-benchmark.yml measure')!.job.steps;
    const cold = steps.findIndex((step) => /--phase\s+wasm-cold\b/.test(step.run ?? ''));
    const rebuild = steps.findIndex((step) => /--phase\s+wasm-clean-rebuild\b/.test(step.run ?? ''));
    expect(cold).toBeGreaterThanOrEqual(0);
    expect(rebuild).toBeGreaterThanOrEqual(0);
    const beforeTiming = steps.slice(0, Math.min(cold, rebuild)).flatMap((step) =>
      step.uses === './.github/actions/wasm-toolchain'
        ? [step, ...compositeActions.find(({ name }) => name === 'wasm-toolchain')!.steps]
        : [step]
    );
    const command = (step: any) => (step.run ?? '').replace(/^[ \t]*#.*$/gm, '').replace(/\\\r?\n/g, ' ');
    expect(beforeTiming.some((step) =>
      /\bwasm-pack@/.test(step.with?.tool ?? '') || /\b(?:install|binstall)\b[^\n]*\bwasm-pack\b/.test(command(step))
    ), 'wasm-pack installer').toBe(true);
    expect(beforeTiming.some((step) =>
      /\bwasm-bindgen(?:-cli)?\b/.test(step.with?.tool ?? '') ||
      /\b(?:install|binstall)\b[^\n]*\bwasm-bindgen-cli\b|\bwasm-pack\s+build\b|\bbun\s+(?:run\s+build:docx-wasm|scripts\/build-docx-wasm\.ts)\b/.test(command(step))
    ), 'wasm-bindgen installation or warm-up').toBe(true);
  });

  test('M4: every Cargo shim step outside the benchmark falls back and publishes the path last', () => {
    const shims = workflowSteps.filter(({ step }) => isMbxShim(step));
    expect(shims.length).toBeGreaterThan(0);
    for (const { name, step } of shims) {
      const benchmark = name.startsWith('rust-cache-benchmark.yml ');
      expect(step['continue-on-error'], name).toBe(benchmark ? undefined : true);
      const commands = step.run.trim().split('\n');
      expect(commands.slice(0, -1), name).toContain('mbx setup --yes');
      expect(commands.slice(0, -1), name).toContain('test -x "$shims/cargo"');
      expect(commands.filter((command: string) => /GITHUB_PATH|GITHUB_ENV/.test(command)), name).toEqual([commands.at(-1)]);
      expect(commands.at(-1), name).toBe('echo "$shims" >> "$GITHUB_PATH"');
    }
  });

  test('M13: benchmark workflow actions are pinned to full commit SHAs', () => {
    const refs = jobs.filter(({ name }) => name.startsWith('rust-cache-benchmark.yml '))
      .flatMap(({ job }) => [job, ...(job.steps ?? [])])
      .map((step) => step.uses)
      .filter((uses) => uses && !uses.startsWith('./'));
    expect(refs.length).toBeGreaterThan(0);
    expect(refs.filter((uses) => !/@[0-9a-f]{40}$/i.test(uses))).toEqual([]);
  });

  test('both WOPI image builds restore the GitHub Actions cache and save only on main', () => {
    const steps = workflowSteps.filter(({ name, step }) =>
      name.startsWith('wopi-image.yml ') && /^docker\/build-push-action@/i.test(step.uses ?? '')
    );
    expect(steps).toHaveLength(2);
    for (const { name, step } of steps) {
      expect(step.with?.['cache-from'], name).toBe('type=gha');
      expect(step.with?.['cache-to'], name).toBe("${{ github.ref == 'refs/heads/main' && 'type=gha,mode=max' || '' }}");
    }
  });
});

test('the Rust pin readers validate channels and only the composite can export an override', () => {
  const source = readFileSync(toolchainFile, 'utf8');
  const pin = Bun.TOML.parse(source) as { toolchain: { channel: string } };
  expect(pin.toolchain.channel).toMatch(/^\d+\.\d+\.\d+$/);
  const composite = compositeActions.find(({ name }) => name === 'rust-toolchain');
  const compositeReader = composite?.steps.find((step: any) => step.id === 'pin');
  const defaultOverride = composite?.inputs?.override?.default;
  expect(defaultOverride).toBe('false');
  expect(compositeReader?.env?.RUST_TOOLCHAIN_OVERRIDE).toBe('${{ inputs.override }}');
  const native = jobs.find(({ name }) => name === nativeJob);
  const readers = [
    {
      name: 'composite pin',
      run: compositeReader?.run,
      missingChannel: null,
      exportsOverride: true,
    },
    {
      name: 'native-dist rust-pin',
      run: native?.job.steps.find((step: any) => step.id === 'rust-pin')?.run,
      missingChannel: 'stable',
      exportsOverride: false,
    },
  ];
  const valid = '[toolchain]\nprofile = "minimal"\nchannel = "1.2.3"\ncomponents = ["clippy"]\n';
  const cases = [
    { name: 'LF', contents: valid, channel: '1.2.3' },
    { name: 'override', contents: valid, channel: '1.2.3', override: 'true' },
    { name: 'CRLF', contents: valid.replace(/\n/g, '\r\n'), channel: '1.2.3' },
    { name: 'stable', contents: valid.replace('1.2.3', 'stable'), channel: null },
    { name: 'minor only', contents: valid.replace('1.2.3', '1.2'), channel: null },
    { name: 'header comment', contents: valid.replace('[toolchain]', '[toolchain] # pin'), channel: '1.2.3' },
    { name: 'header comment CRLF', contents: valid.replace('[toolchain]', '[toolchain] # pin').replace(/\n/g, '\r\n'), channel: '1.2.3' },
    { name: 'other table',contents: valid.replace('[toolchain]', '[other]'), channel: null },
    { name: 'after the table', contents: valid.replace('channel', '[other]\nchannel'), channel: null },
    { name: 'outside a table', contents: `channel = "1.2.3"\n${valid.replace(/channel.*\n/, '')}`, channel: null },
    { name: 'missing file', contents: undefined, channel: null },
    { name: 'repository pin', contents: source, channel: pin.toolchain.channel },
  ];
  for (const { name, contents, channel, override = defaultOverride } of cases) {
    const cwd = mkdtempSync(join(tmpdir(), 'workflow-rust-pin-'));
    try {
      const file = join(cwd, 'rust-toolchain.toml');
      const output = join(cwd, 'output');
      const githubEnv = join(cwd, 'env');
      if (contents !== undefined) writeFileSync(file, contents);
      for (const reader of readers) {
        const context = `${reader.name}: ${name}`;
        expect(typeof reader.run, context).toBe('string');
        writeFileSync(output, '');
        writeFileSync(githubEnv, '');
        const result = Bun.spawnSync(['bash', '--noprofile', '--norc', '-eo', 'pipefail', '-c', reader.run], {
          cwd,
          env: {
            ...process.env,
            RUST_TOOLCHAIN_FILE: file,
            RUST_TOOLCHAIN_OVERRIDE: override,
            GITHUB_OUTPUT: output,
            GITHUB_ENV: githubEnv,
          },
          stdout: 'pipe',
          stderr: 'pipe',
        });
        const expected = contents === undefined ? reader.missingChannel : channel;
        const statusContext = `${context}\n${result.stdout.toString()}${result.stderr.toString()}`;
        if (expected === null) {
          expect(result.exitCode, statusContext).toBeGreaterThan(0);
        } else {
          expect(result.exitCode, statusContext).toBe(0);
        }
        expect(readFileSync(output, 'utf8'), context).toBe(expected === null ? '' : `toolchain=${expected}\n`);
        const exported = reader.exportsOverride && override === 'true' && expected !== null;
        expect(readFileSync(githubEnv, 'utf8'), context).toBe(exported ? `RUSTUP_TOOLCHAIN=${expected}\n` : '');
      }
    } finally {
      rmSync(cwd, { recursive: true, force: true });
    }
  }
});

test('CI installs Rust from the repository toolchain pin', () => {
  const installers: { name: string; toolchain: unknown }[] = [];
  for (const { name, steps } of [
    ...jobs.map(({ name, job }) => ({ name, steps: [job, ...(job.steps ?? [])] })),
    ...compositeActions,
  ]) {
    for (const step of steps) {
      expect(step.uses ?? '', name).not.toMatch(/^dtolnay\/rust-toolchain@stable$/i);
      expect(step.with?.toolchain, name).not.toBe('stable');
      if (upstream.test(step.uses ?? '')) {
        expect(step.uses, name).toMatch(/@[0-9a-f]{40}$/i);
        installers.push({ name, toolchain: step.with?.toolchain });
      }
    }
  }
  expect(installers).toEqual([
    { name: nativeJob, toolchain: '${{ steps.rust-pin.outputs.toolchain }}' },
    { name: 'rust-toolchain', toolchain: '${{ steps.pin.outputs.toolchain }}' },
  ]);

  const rustJobs = jobs.flatMap(({ name, job }) => {
    const steps = job.steps ?? [];
    const firstUse = steps.findIndex((step: any) => needsRust(name, step));
    return firstUse < 0 ? [] : [{ name, steps, firstUse }];
  });
  expect(rustJobs.map(({ name }) => name)).toEqual(expect.arrayContaining([
    'ci.yml native-hooks',
    'ci.yml python',
    nativeJob,
    'visual-fidelity.yml measure',
    'visual-fidelity.yml native-build',
    'visual-fidelity.yml docx-large-synthetic',
    'visual-fidelity.yml docx-benchmark',
    'visual-fidelity.yml xlsx-native-build',
    'visual-fidelity.yml pptx-native-build',
    'visual-fidelity.yml roundtrip-build',
  ]));

  for (const { name, steps, firstUse } of rustJobs) {
    const actionsPath = name.startsWith('visual-fidelity.yml ') ? workflowToolActions : './.github/actions';
    const install = steps.findIndex((step: any) => name === nativeJob
      ? upstream.test(step.uses ?? '')
      : step.uses === `${actionsPath}/rust-toolchain`);
    expect(install, name).toBeGreaterThanOrEqual(0);
    expect(install, `${name}: ${label(steps[firstUse])}`).toBeLessThan(firstUse);
    if (name === nativeJob) {
      const readPin = steps.findIndex((step: any) => step.id === 'rust-pin' && step.run);
      expect(readPin, name).toBeGreaterThanOrEqual(0);
      expect(install, name).toBeGreaterThan(readPin);
    }
  }
});

test('visual fidelity installs toolchains from the workflow revision', () => {
  for (const { name, job } of jobs.filter(({ name }) => name.startsWith('visual-fidelity.yml '))) {
    const steps: { uses?: string; if?: string; with?: Record<string, unknown> }[] = job.steps ?? [];
    const toolchains = steps.flatMap((step, index) => {
      const action = /^\.\/(?:.*\/)?(rust-toolchain|wasm-toolchain)\/?$/.exec(step.uses ?? '')?.[1];
      return action ? [{ step, index, action }] : [];
    });
    if (toolchains.length === 0) continue;

    const requiredActions = [...new Set(toolchains.map(({ action }) => action))];
    expect(requiredActions, name).toContain('rust-toolchain');
    const root = steps.findLastIndex((step) => {
      const path = step.with?.path;
      return step.uses?.startsWith('actions/checkout@') && (!path || path === '.' || path === './');
    });
    expect(root, name).toBeGreaterThanOrEqual(0);
    const tools = steps[root + 1];
    expect(tools?.uses, name).toMatch(/^actions\/checkout@/);
    expect(tools?.if, name).toBeUndefined();
    expect(tools?.with, name).toMatchObject({
      ref: '${{ github.workflow_sha }}',
      path: '.workflow-tools',
      'persist-credentials': false,
      'sparse-checkout-cone-mode': false,
    });
    const paths = String(tools?.with?.['sparse-checkout']).trimEnd().split('\n');
    const expectedPaths = ['rust-toolchain.toml', ...requiredActions.map((action) => `.github/actions/${action}/`)];
    expect(paths.sort(), name).toEqual(expectedPaths.sort());

    for (const { step, index, action } of toolchains) {
      expect(index, name).toBeGreaterThan(root + 1);
      expect(step.uses, name).toBe(`${workflowToolActions}/${action}`);
      if (action === 'rust-toolchain') expect(step.with?.override, name).toBe('true');
    }
  }
});
