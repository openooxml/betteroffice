#!/usr/bin/env bun
// Canonical CI gate for kyora VMs. Reads .github/workflows/ci.yml and e2e.yml from the
// uploaded tree and runs their jobs' `run:` steps in CI's order, so the gate cannot drift
// from CI. Launched by J/briefs/ci-gate.sh; see that file for usage.
// Env: CIGATE_MODE=QUICK|FULL, CIGATE_JOBS=a,b (job ids, overrides mode), CIGATE_OUT=dir.
import { appendFileSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { join } from 'node:path';

type Step = { id?: string; name?: string; 'continue-on-error'?: boolean | string; run?: string; uses?: string; with?: Record<string, unknown>; env?: Record<string, unknown>; if?: string | boolean; 'working-directory'?: string };
type Job = { name?: string; needs?: string | string[]; if?: string | boolean; env?: Record<string, unknown>; strategy?: { matrix?: Record<string, unknown> }; steps?: Step[]; 'timeout-minutes'?: number };

const ROOT = process.cwd();
const MODE = (process.env.CIGATE_MODE ?? 'QUICK').toUpperCase();
const OUT = process.env.CIGATE_OUT ?? join(ROOT, '.cigate/out');
const TEMP = '/tmp/cigate-runner';
const QUICK = ['ci:packages', 'ci:package-tests', 'ci:native', 'e2e:corpus'];
// QUICK runs only these steps of a job (in CI's order); the rest of the job is reported as skipped.
const QUICK_STEPS: Record<string, string[]> = {
  'e2e:corpus': ['Configure test paths', 'Fingerprint the wasm inputs', 'Install dependencies', 'Check the harness contracts'],
};
const SKIP_JOBS = new Set(['ci:route', 'e2e:route']);
const strip = (s: string) => s.replace(/\x1b\[[0-9;]*[A-Za-z]/g, '');

rmSync(OUT, { recursive: true, force: true });
mkdirSync(OUT, { recursive: true });
mkdirSync(TEMP, { recursive: true });
const HOME = '/tmp/cigate-home';
mkdirSync(HOME, { recursive: true });
const realHome = process.env.HOME ?? '/root';
const baseEnv: Record<string, string> = {
  ...(process.env as Record<string, string>),
  CARGO_HOME: process.env.CARGO_HOME ?? `${realHome}/.cargo`,
  RUSTUP_HOME: process.env.RUSTUP_HOME ?? `${realHome}/.rustup`,
  BUN_INSTALL_CACHE_DIR: `${realHome}/.bun/install/cache`,
  HOME, CI: 'true', GITHUB_ACTIONS: 'true', GITHUB_EVENT_NAME: 'pull_request', GITHUB_WORKSPACE: ROOT,
  RUNNER_TEMP: TEMP, RUNNER_OS: 'Linux', RUNNER_ARCH: 'X64',
  PATH: [`${realHome}/.cargo/bin`, `${realHome}/binaryen/bin`, `${realHome}/.cache/binaryen/version_132/bin`, process.env.PATH].join(':'),
};
delete baseEnv.NODE_OPTIONS;

function sh(cmd: string, env = baseEnv, cwd = ROOT, timeoutMs = 0) {
  return spawnSync('bash', ['-c', cmd], { cwd, env, encoding: 'utf8', timeout: timeoutMs || undefined, maxBuffer: 1 << 30 });
}
function line(s: string) { console.log(s); appendFileSync(join(OUT, 'summary.txt'), s + '\n'); }
process.on('uncaughtException', (e) => {
  const msg = `CIGATE-ERROR gate script died: ${String((e as Error)?.message ?? e).slice(0, 300)}\n${String(spawnSync('df', ['-h', ROOT], { encoding: 'utf8' }).stdout ?? '').trim()}`;
  try { appendFileSync(join(OUT, 'summary.txt'), msg + '\n'); } catch {}
  console.log(msg);
  process.exit(3);
});
const SKIP_STEPS = process.env.CIGATE_SKIP_STEPS ? new RegExp(process.env.CIGATE_SKIP_STEPS) : null;

// ---- tiny GitHub expression evaluator; unknown identifiers throw, so the step is reported UNSUPPORTED
type Ctx = { matrix: Record<string, unknown>; outputs: Record<string, Record<string, string>>; jobFailed: boolean; env?: Record<string, string> };
class Unsupported extends Error {}
function evalExpr(src: string, ctx: Ctx): unknown {
  const toks = src.match(/'(?:[^']|'')*'|\d+(?:\.\d+)?|&&|\|\||==|!=|[!()]|[A-Za-z_][\w.\-]*(?:\(\))?/g) ?? [];
  if (toks.join('').replace(/\s/g, '') !== src.replace(/\s/g, '')) throw new Unsupported(`cannot parse: ${src}`);
  let i = 0;
  const peek = () => toks[i];
  const next = () => toks[i++];
  const atom = (t: string): unknown => {
    if (t.startsWith("'")) return t.slice(1, -1).replace(/''/g, "'");
    if (/^\d/.test(t)) return Number(t);
    if (t === 'true' || t === 'false') return t === 'true';
    if (t === 'always()' || t === 'success()' || t === '!cancelled()') return t === 'success()' ? !ctx.jobFailed : true;
    if (t === 'cancelled()') return false;
    if (t === 'failure()') return ctx.jobFailed;
    const parts = t.split('.');
    if (parts[0] === 'matrix') { if (!(parts[1] in ctx.matrix)) throw new Unsupported(t); return ctx.matrix[parts[1]]; }
    if (parts[0] === 'env') return ctx.env?.[parts.slice(1).join('.')] ?? '';
    if (t === 'runner.tool_cache') return `${TEMP}/tool-cache`;
    if (t === 'runner.temp') return TEMP;
    if (t === 'runner.os') return 'Linux';
    if (t === 'runner.arch') return 'X64';
    if (t === 'runner.environment') return 'self-hosted';
    if (t === 'github.workspace') return ROOT;
    if (t === 'github.event_name') return 'pull_request';
    if (t === 'github.ref') return 'refs/pull/0/merge';
    const repository = 'openooxml/betteroffice';
    if (t === 'github.repository' || t === 'github.event.pull_request.head.repo.full_name') return repository;
    if (t === 'github.event.pull_request.head.repo.fork') return false;
    if (parts[0] === 'secrets' || parts[0] === 'vars') return '';
    if (parts[0] === 'steps' && parts[2] === 'outputs') return ctx.outputs[parts[1]]?.[parts[3]] ?? '';
    throw new Unsupported(t);
  };
  const unary = (): unknown => {
    const t = next();
    if (t === '!') return !unary();
    if (t === '(') { const v = or(); if (next() !== ')') throw new Unsupported(src); return v; }
    if (t === undefined) throw new Unsupported(src);
    if (t === '!cancelled()') return true;
    return atom(t);
  };
  const cmp = (): unknown => {
    let v = unary();
    while (peek() === '==' || peek() === '!=') {
      const op = next(); const r = unary();
      const eq = String(v).toLowerCase() === String(r).toLowerCase();
      v = op === '==' ? eq : !eq;
    }
    return v;
  };
  const and = (): unknown => { let v = cmp(); while (peek() === '&&') { next(); const r = cmp(); v = v ? r : v; } return v; };
  const or = (): unknown => { let v = and(); while (peek() === '||') { next(); const r = and(); v = v ? v : r; } return v; };
  const v = or();
  if (i !== toks.length) throw new Unsupported(src);
  return v;
}
function interp(text: string, ctx: Ctx): string {
  return text.replace(/\$\{\{\s*([\s\S]*?)\s*\}\}/g, (_, e) => String(evalExpr(e, ctx) ?? ''));
}
const STOP = process.env.CIGATE_STOP_ON_FAIL === '1';
function cond(c: Step['if'], ctx: Ctx): boolean {
  const live = !STOP || !ctx.jobFailed;
  if (c === undefined) return live;
  if (typeof c === 'boolean') return c;
  const e = c.trim().replace(/^\$\{\{\s*([\s\S]*?)\s*\}\}$/, '$1');
  const v = Boolean(evalExpr(e, { ...ctx, jobFailed: STOP && ctx.jobFailed }));
  return /always\(\)|failure\(\)|cancelled\(\)/.test(e) ? v : v && live;
}

// Hosts a job downloads from outside the package registries; ci-gate.sh allows them, and a job whose
// host is still unreachable is reported UNSUPPORTED (network) rather than failed.
const JOB_HOSTS: Record<string, string[]> = { 'e2e:corpus': ['corpus.betteroffice.dev'] };
// VM differences from a GitHub runner, applied visibly. Everything else runs as written.
const OVERRIDES: { why: string; apply: (script: string) => string }[] = [
  { why: 'no apt on the VM; the image ships Chromium and its deps', apply: (s) => s.replace(/playwright install --with-deps/g, 'playwright install') },
];
const KEEP_IMAGE_ENV = ['PLAYWRIGHT_BROWSERS_PATH'];

// ---- toolchain pins taken from the workflow's `uses:` steps
function usesStep(step: Step, ctx: Ctx): string {
  const u = step.uses ?? '';
  if (/actions\/(checkout|cache|upload-artifact|download-artifact)|Swatinem\/rust-cache/.test(u)) return 'skip';
  const w = Object.fromEntries(Object.entries(step.with ?? {}).map(([k, v]) => [k, interp(String(v), ctx)]));
  if (u.startsWith('./.github/actions/wasm-toolchain')) return sh('wasm-opt --version | grep -q "version 132"').status === 0 ? 'ok' : 'MISSING wasm-opt 132';
  if (u.startsWith('oven-sh/setup-bun')) return pin('bun', w['bun-version'], 'bun --version', (v) => `npm install --silent --prefix ${TEMP}/tools bun@${v}`);
  if (u.startsWith('denoland/setup-deno')) return pin('deno', w['deno-version']?.replace(/^v/, ''), 'deno --version | head -1 | cut -d" " -f2', (v) => `npm install --silent --prefix ${TEMP}/tools deno@${v}`);
  if (u.startsWith('actions/setup-node')) return sh(`node --version | grep -q "^v${w['node-version']}\\."`).status === 0 ? 'ok' : `MISMATCH node want ${w['node-version']} have ${sh('node --version').stdout.trim()}`;
  if (u.startsWith('actions/setup-python')) return setupPython(String(w['python-version']));
  if (u.startsWith('astral-sh/setup-uv')) return sh('command -v uv').status === 0 ? 'ok' : (sh(`python3 -m pip install --quiet --user uv==${w.version}`).status === 0 ? 'installed' : 'MISSING uv');
  const localRust = u === './.github/actions/rust-toolchain';
  if (u.startsWith('dtolnay/rust-toolchain') || localRust) {
    const parts: string[] = [];
    let tc = process.env.CIGATE_RUST_TOOLCHAIN;
    if (localRust && !tc) {
      const file = join(ROOT, 'rust-toolchain.toml');
      if (!existsSync(file)) return 'MISSING rust-toolchain.toml';
      tc = String((Bun.TOML.parse(readFileSync(file, 'utf8')) as { toolchain?: { channel?: string } }).toolchain?.channel ?? '');
      if (!/^\d+\.\d+\.\d+$/.test(tc)) return `MISSING exact channel in rust-toolchain.toml (have "${tc}")`;
    }
    if (tc) parts.push(`rustup toolchain install ${tc} --profile minimal --component clippy,rustfmt`, `rustup default ${tc}`, `rustc --version | grep -q "^rustc ${tc} "`);
    if (w.targets) parts.push(...w.targets.split(',').map((t) => `rustup target add ${t.trim()}`));
    if (w.components) parts.push(`rustup component add ${w.components.split(',').map((c) => c.trim()).join(' ')}`);
    if (parts.length !== 0 && sh(parts.join(' && '), baseEnv, ROOT, 20 * 60_000).status !== 0) return tc ? `MISSING rust ${tc}` : 'MISSING rust components';
    return tc ? `rustc ${tc}` : 'ok';
  }
  if (u.startsWith('taiki-e/install-action')) {
    const missing: string[] = [];
    for (const spec of String(w.tool ?? '').split(',').map((t) => t.trim()).filter(Boolean)) {
      const [tool, version] = spec.split('@');
      const have = sh(`${tool} --version 2>/dev/null`).stdout;
      if (version && have.includes(version)) continue;
      const r = sh(`cargo install --locked --quiet ${tool}${version ? ` --version ${version}` : ''}`, baseEnv, ROOT, 30 * 60_000);
      if (r.status !== 0) missing.push(`${spec} [${r.status === null ? `no exit status (${r.signal ?? 'timeout'} after 30 min)` : `rc=${r.status}: ${String(r.stderr ?? '').trim().split('\n').pop()?.slice(0, 160) ?? ''}`}]`);
    }
    return missing.length ? `MISSING ${missing.join(' ')}` : 'ok';
  }
  return `UNSUPPORTED uses ${u}`;
}
const addedPath: string[] = [];
function setupPython(want: string): string {
  const venv = `${TEMP}/python-${want}`;
  const has = () => sh(`python3 --version 2>&1 | grep -q " ${want}" && python3 -m pip --version >/dev/null 2>&1`, { ...baseEnv, PATH: [...addedPath, baseEnv.PATH].join(':') }).status === 0;
  if (has()) return 'ok';
  const uv = sh(`command -v uv >/dev/null || curl -LsSf https://astral.sh/uv/install.sh | env UV_INSTALL_DIR=${TEMP}/uv-bin INSTALLER_NO_MODIFY_PATH=1 sh >/dev/null 2>&1; PATH=${TEMP}/uv-bin:$PATH uv venv --quiet --seed --python ${want} ${venv}`);
  if (uv.status === 0) { addedPath.unshift(`${venv}/bin`); if (has()) return `installed python ${want} with pip (uv venv)`; }
  const pip = sh(`curl -fsSL https://bootstrap.pypa.io/get-pip.py -o ${TEMP}/get-pip.py && python3 ${TEMP}/get-pip.py --user --break-system-packages --quiet`);
  addedPath.unshift(`${HOME}/.local/bin`);
  const have = sh('python3 --version 2>&1').stdout.trim();
  return pip.status === 0 ? `MISMATCH python want ${want} have ${have} (pip added)` : `MISSING python ${want} and pip (have ${have})`;
}
const pinned = new Map<string, string>();
function pin(tool: string, want: string | undefined, versionCmd: string, install: (v: string) => string): string {
  if (!want) return 'ok';
  if (pinned.get(tool) === want) return 'ok';
  const have = sh(versionCmd).stdout.trim();
  if (have === want) { pinned.set(tool, want); return 'ok'; }
  const r = sh(install(want));
  baseEnv.PATH = `${TEMP}/tools/node_modules/.bin:${baseEnv.PATH}`;
  const after = sh(versionCmd).stdout.trim();
  if (r.status === 0 && after === want) { pinned.set(tool, want); return `installed ${want} (image had ${have})`; }
  return `MISMATCH ${tool} want ${want} have ${after || have}`;
}

// ---- result parsing
function counts(log: string) {
  const s = strip(log);
  const sum = (re: RegExp) => [...s.matchAll(re)].reduce((a, m) => a + Number(m[1]), 0);
  const last = (re: RegExp) => { const m = [...s.matchAll(re)].pop(); return m ? Number(m[1]) : 0; };
  return {
    pass: sum(/^\s*(\d+) pass$/gm), fail: sum(/^\s*(\d+) fail$/gm),
    pwPassed: last(/^\s+(\d+) passed\b/gm), pwFailed: last(/^\s+(\d+) failed\b/gm),
    pwFlaky: last(/^\s+(\d+) flaky\b/gm), pwSkipped: last(/^\s+(\d+) skipped\b/gm), pwNotRun: last(/^\s+(\d+) did not run\b/gm),
  };
}

// ---- job list in CI order
const workflows = ['ci', 'e2e'].map((w) => [w, Bun.YAML.parse(readFileSync(join(ROOT, `.github/workflows/${w}.yml`), 'utf8')) as { env?: Record<string, unknown>; jobs: Record<string, Job> }] as const);
const allJobs = workflows.flatMap(([w, d]) => Object.entries(d.jobs).map(([id, job]) => ({ key: `${w}:${id}`, id, job: { ...job, env: { ...(d.env ?? {}), ...(job.env ?? {}) } } as Job })));
const wanted = process.env.CIGATE_JOBS ? process.env.CIGATE_JOBS.split(',').map((j) => (j.includes(':') ? j : `ci:${j}`)) : MODE === 'FULL' ? allJobs.map((j) => j.key) : QUICK;
const unknown = wanted.filter((k) => !allJobs.some((j) => j.key === k));
if (unknown.length) { line(`CIGATE-ERROR unknown jobs ${unknown.join(' ')}; known: ${allJobs.map((j) => j.key).join(' ')}`); process.exit(2); }

const dirty = sh('git status --porcelain --untracked-files=no').stdout.trim();
if (sh('git rev-parse HEAD').status !== 0) { line('CIGATE-ERROR no git on the VM; launch through ci-gate.sh (VM_GIT=1)'); process.exit(2); }
if (dirty) { line(`CIGATE-ERROR tracked files differ from HEAD; gate a commit:\n${dirty}`); process.exit(2); }
const expectHead = process.env.CIGATE_EXPECT_HEAD ?? '';
const gotHead = sh('git rev-parse HEAD').stdout.trim();
if (expectHead && expectHead !== gotHead) { line(`CIGATE-ERROR the machine's HEAD ${gotHead} is not the launch head ${expectHead}; the clone changed during upload`); process.exit(2); }
line(`CIGATE start head=${sh('git rev-parse HEAD').stdout.trim()} mode=${MODE} jobs=${wanted.join(',')}`);

for (const { key, job } of allJobs) {
  if (!wanted.includes(key) || process.env.CIGATE_DRY === '1') continue;
  for (const step of job.steps ?? []) {
    if (!/^(oven-sh\/setup-bun|denoland\/setup-deno|taiki-e\/install-action)/.test(step.uses ?? '')) continue;
    let r: string;
    try { r = usesStep(step, { matrix: {}, outputs: {}, jobFailed: false, env: Object.fromEntries(Object.entries(job.env ?? {}).map(([k, v]) => [k, String(v)])) }); }
    catch (e) { r = `UNSUPPORTED ${(e as Error).message}`; }
    if (r !== 'ok') line(`PIN ${step.uses!.split('@')[0]} ${r}`);
  }
}
if (process.env.CIGATE_DRY === '1') {
  for (const { key, job } of allJobs) {
    if (!wanted.includes(key) || SKIP_JOBS.has(key)) continue;
    line(`PLAN ${key} matrix=${JSON.stringify(job.strategy?.matrix ?? {})} steps=${(job.steps ?? []).filter((s) => s.run).length}`);
    const m = (job.strategy?.matrix?.include as Record<string, unknown>[] | undefined)?.[0] ?? Object.fromEntries(Object.entries(job.strategy?.matrix ?? {}).filter(([k]) => k !== 'include').map(([k, v]) => [k, (v as unknown[])[0]]));
    const ctx: Ctx = { matrix: m, outputs: {}, jobFailed: false };
    for (const st of [{ if: job.if, env: job.env } as Step, ...(job.steps ?? [])]) {
      try { cond(st.if, ctx); if (st.run) interp(st.run, ctx); for (const v of Object.values(st.env ?? {})) interp(String(v), ctx); if (st.uses && !/actions\/(checkout|cache|upload-artifact|download-artifact)|Swatinem\/rust-cache/.test(st.uses)) for (const v of Object.values(st.with ?? {})) interp(String(v), ctx); }
      catch (e) { line(`  DRY-UNSUPPORTED ${key} :: ${st.name ?? st.uses ?? 'job'}: ${(e as Error).message}`); }
    }
  }
  process.exit(0);
}
const failures: string[] = [];
const allowedFailures: string[] = [];
const unsupported: string[] = [];
const totals = { steps: 0, pass: 0, fail: 0, pwPassed: 0, pwFailed: 0, pwFlaky: 0 };
// Standalone cargo workspaces that CI builds with --locked, checked up front in every mode, so a stale
// standalone lock fails in seconds even when the job that builds it (e.g. Native viewer lint) is not selected.
{
  const manifests = new Set<string>();
  for (const { job } of allJobs) for (const step of job.steps ?? []) {
    for (const command of (step.run ?? '').split('\n')) {
      const path = command.match(/--manifest-path[ =](\S+)/)?.[1];
      if (path && /\bcargo\b/.test(command) && /--locked\b/.test(command) && !path.includes('$')) manifests.add(path);
    }
  }
  for (const manifest of [...manifests].sort()) {
    const r = sh(`cargo metadata --locked --format-version 1 --manifest-path ${manifest} > /dev/null`, baseEnv, ROOT, 10 * 60_000);
    totals.steps++;
    line(`STEP preflight :: lockfile current for ${manifest} rc=${r.status ?? 1}`);
    if (r.status !== 0) {
      failures.push(`preflight :: lockfile current for ${manifest}`);
      for (const l of strip(`${r.stdout}${r.stderr}`).split('\n').filter((x) => /error|lock/i.test(x)).slice(-6)) line(`    | ${l.slice(0, 240)}`);
    }
  }
}
let seq = 0;
for (const { key, job } of allJobs) {
  if (!wanted.includes(key) || SKIP_JOBS.has(key)) continue;
  const matrix = job.strategy?.matrix ?? {};
  const include = (matrix.include as Record<string, unknown>[] | undefined) ?? [];
  const axes = Object.entries(matrix).filter(([k]) => k !== 'include' && k !== 'exclude') as [string, unknown[]][];
  let combos: Record<string, unknown>[] = [{}];
  for (const [k, vs] of axes) combos = combos.flatMap((c) => vs.map((v) => ({ ...c, [k]: v })));
  if (include.length) combos = axes.length ? combos.map((c) => ({ ...c, ...(include.find((inc) => Object.entries(inc).every(([k, v]) => !(k in c) || c[k] === v)) ?? {}) })) : include;
  for (const m of combos) {
    const label = `${key}${Object.keys(m).length ? `[${Object.entries(m).filter(([k]) => k !== 'name').map(([k, v]) => `${k}=${v}`).join(',')}]` : ''}`;
    const ctx: Ctx = { matrix: m, outputs: {}, jobFailed: false };
    try { if (job.if !== undefined && !cond(job.if, ctx)) { line(`JOB ${label} skipped (if: ${job.if})`); continue; } } catch (e) { unsupported.push(`${label} job-if`); line(`JOB ${label} UNSUPPORTED if: ${job.if}`); continue; }
    const usesArtifact = (job.steps ?? []).some((s) => s.uses?.includes('download-artifact'));
    if (!usesArtifact) sh('git reset -q --hard HEAD && git clean -xfdq -e node_modules -e /target -e /bindings/target -e /.cigate -e /.cargo/bin -e /.cargo/.crates.toml -e /.cargo/.crates2.json');
    line(`JOB ${label} (${job.name ?? ''})${usesArtifact ? ' keeps the previous job\'s build (download-artifact)' : ' fresh tree'}`);
    const jobEnv: Record<string, string> = { ...baseEnv };
    const ghEnvFile = join(TEMP, 'github_env');
    for (const [k, v] of Object.entries(job.env ?? {})) jobEnv[k] = interp(String(v), ctx);
    ctx.env = jobEnv;
    const jobTimeout = Math.max(30, (job['timeout-minutes'] ?? 60) * 2) * 60_000;
    const quickSubset = MODE === 'QUICK' && !process.env.CIGATE_JOBS && !!QUICK_STEPS[key];
    const unreachable = (quickSubset ? [] : JOB_HOSTS[key] ?? []).filter((host) => sh(`curl -sS -o /dev/null --max-time 15 https://${host}/`).status !== 0);
    if (unreachable.length) {
      line(`JOB ${label} UNSUPPORTED network: ${unreachable.join(' ')} unreachable from the VM`);
      unsupported.push(`${label} network: ${unreachable.join(' ')} unreachable`);
      continue;
    }
    for (const step of job.steps ?? []) {
      const name = step.name ?? step.uses ?? step.run?.split('\n')[0] ?? '?';
      if (MODE === 'QUICK' && !process.env.CIGATE_JOBS && QUICK_STEPS[key] && !QUICK_STEPS[key].includes(name)) {
        if (step.run) line(`STEP ${label} :: ${name} skipped (QUICK runs only ${key}'s ${QUICK_STEPS[key].join(', ')})`);
        continue;
      }
      let run: boolean;
      try { run = cond(step.if, ctx); } catch { unsupported.push(`${label} :: ${name}`); line(`STEP ${label} :: ${name} UNSUPPORTED if: ${step.if}`); continue; }
      if (!run) { line(`STEP ${label} :: ${name} skipped (if)`); continue; }
      if (SKIP_STEPS && step.run && SKIP_STEPS.test(name)) { line(`STEP ${label} :: ${name} skipped (CIGATE_SKIP_STEPS)`); continue; }
      if (step.uses) {
        const r = usesStep(step, ctx);
        if (r !== 'skip') line(`USES ${label} :: ${step.uses.split('@')[0]} ${r}`);
        if (/^(MISSING|MISMATCH|UNSUPPORTED)/.test(r)) unsupported.push(`${label} :: ${step.uses.split('@')[0]} ${r}`);
        continue;
      }
      if (!step.run) continue;
      let script: string; const env: Record<string, string> = { ...jobEnv };
      try {
        script = interp(step.run, ctx);
        for (const [k, v] of Object.entries(step.env ?? {})) env[k] = interp(String(v), ctx);
      } catch (e) { unsupported.push(`${label} :: ${name}`); line(`STEP ${label} :: ${name} UNSUPPORTED ${(e as Error).message}`); continue; }
      for (const o of OVERRIDES) { const next = o.apply(script); if (next !== script) { line(`OVERRIDE ${label} :: ${name}: ${o.why}`); script = next; } }
      const outFile = join(TEMP, `out-${++seq}`); writeFileSync(outFile, ''); writeFileSync(ghEnvFile, '');
      env.PATH = [...addedPath, env.PATH].join(':');
      Object.assign(env, { GITHUB_OUTPUT: outFile, GITHUB_ENV: ghEnvFile, GITHUB_PATH: join(TEMP, 'github_path'), GITHUB_STEP_SUMMARY: join(TEMP, 'step_summary') });
      const cwd = step['working-directory'] ? join(ROOT, interp(step['working-directory'], ctx)) : ROOT;
      const t0 = Date.now();
      const r = spawnSync('timeout', ['--kill-after=60', String(Math.round(jobTimeout / 1000)), 'bash', '--noprofile', '--norc', '-e', '-c', script], { cwd, env, encoding: 'utf8', maxBuffer: 1 << 30 });
      const dur = Math.round((Date.now() - t0) / 1000);
      const log = `${r.stdout ?? ''}${r.stderr ?? ''}`;
      const rc = r.status ?? 1;
      ctx.outputs[step.id ?? `_${seq}`] = Object.fromEntries(readFileSync(outFile, 'utf8').split('\n').filter((l) => l.includes('=')).map((l) => [l.slice(0, l.indexOf('=')), l.slice(l.indexOf('=') + 1)]));
      for (const l of readFileSync(ghEnvFile, 'utf8').split('\n').filter((x) => x.includes('='))) {
        const k = l.slice(0, l.indexOf('='));
        if (KEEP_IMAGE_ENV.includes(k) && process.env[k]) { line(`OVERRIDE ${label} :: ${name}: keeps the image's ${k}`); continue; }
        jobEnv[k] = l.slice(l.indexOf('=') + 1);
      }
      if (existsSync(env.GITHUB_PATH)) for (const p of readFileSync(env.GITHUB_PATH, 'utf8').split('\n').filter(Boolean)) if (!jobEnv.PATH.startsWith(p)) jobEnv.PATH = `${p}:${jobEnv.PATH}`;
      const c = counts(log);
      totals.steps++; totals.pass += c.pass; totals.fail += c.fail; totals.pwPassed += c.pwPassed; totals.pwFailed += c.pwFailed; totals.pwFlaky += c.pwFlaky;
      const file = `${String(seq).padStart(3, '0')}-${label.replace(/[^\w.-]+/g, '_')}-${name.replace(/[^\w.-]+/g, '_').slice(0, 60)}.log`;
      const kept = strip(log);
      writeFileSync(join(OUT, file), rc !== 0 || c.fail > 0 || c.pwFailed > 0 || c.pwFlaky > 0 ? kept.slice(-64 * 1024 * 1024) : kept.split('\n').slice(-400).join('\n'));
      const extra = [c.pass || c.fail ? ` pass=${c.pass} fail=${c.fail}` : '', c.pwPassed || c.pwFailed || c.pwFlaky ? ` pw-passed=${c.pwPassed} pw-failed=${c.pwFailed} pw-flaky=${c.pwFlaky} pw-skipped=${c.pwSkipped}${c.pwNotRun ? ` pw-not-run=${c.pwNotRun}` : ''}` : ''].join('');
      line(`STEP ${label} :: ${name} rc=${rc}${rc === 124 || rc === 137 ? ' TIMEOUT' : ''}${ctx.jobFailed ? ' after-fail' : ''} ${dur}s${extra}`);
      if (rc !== 0 && (step['continue-on-error'] === true || step['continue-on-error'] === 'true')) {
        allowedFailures.push(`${label} :: ${name}`);
        line(`    | continue-on-error in the workflow: not a failure`);
      } else if (rc !== 0) {
        ctx.jobFailed = true;
        failures.push(`${label} :: ${name}`);
        const tail = strip(log).split('\n').filter((l) => /\(fail\)|error|Error|✘|FAIL|panicked|failed|not ok|Expected|Received/.test(l)).slice(-20);
        for (const l of tail) line(`    | ${l.slice(0, 240)}`);
        line(`    | full tail: ${file}`);
      }
    }
  }
}
line(`CIGATE-SUMMARY steps=${totals.steps} failed=${failures.length} unsupported=${unsupported.length} allowed-failures=${allowedFailures.length} bun-pass=${totals.pass} bun-fail=${totals.fail} pw-passed=${totals.pwPassed} pw-failed=${totals.pwFailed} pw-flaky=${totals.pwFlaky}`);
for (const f of failures) line(`CIGATE-FAILED ${f}`);
for (const u of unsupported) line(`CIGATE-UNSUPPORTED ${u}`);
for (const a of allowedFailures) line(`CIGATE-ALLOWED-FAILURE ${a}`);
process.exit(failures.length ? 1 : 0);
