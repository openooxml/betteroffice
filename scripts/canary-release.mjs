import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { tarballFolders } from './check-packed-license.mjs';
import { NATIVE_FORMATS, NATIVE_PACKAGES } from './native-bindings.mjs';
import { workspaceEntries } from './published-packages.mjs';

export const CANARY_TAG = 'canary';
export const ACCEPTED_PACKAGE_PROCESSING_WAIT_MS = 30 * 60_000;
const COMMIT_SHA = /^[0-9a-f]{40}$/i;
const ROOT = fileURLToPath(new URL('..', import.meta.url));
const FIELDS = ['dependencies', 'devDependencies', 'peerDependencies', 'optionalDependencies'];
const RUNTIME_FIELDS = ['dependencies', 'peerDependencies', 'optionalDependencies'];
const PLAN = 'plan.json';
const AGENTS = '@betteroffice/agents';
const NATIVE_ROOTS = new Map(NATIVE_FORMATS.map((binding, index) => [
  binding, { name: `@betteroffice/${binding}-native`, directory: NATIVE_PACKAGES[index] }
]));
const NATIVE_NAMES = new Set([...NATIVE_ROOTS.values()].map(({ name }) => name));
const SNAPSHOT_VERSION = /^(?<base>(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*))(?<suffix>-canary\.(?<stamp>\d{14}))$/;
const GATE_READ_TIMEOUT = 10_000;
const NATIVE_CANARY_TITLE = /^Publish native canary @betteroffice\/(\w+)-native @ ([0-9a-f]{40}) \(release (\d+\/\d+), (\S+)\)$/;
const NATIVE_PARENT_GONE = 'The canary release that requested these tarballs is no longer waiting for them';

export function isCanaryVersion(version) {
  return typeof version === 'string' && new RegExp(`^\\d+\\.\\d+\\.\\d+-${CANARY_TAG}\\.\\d+$`).test(version);
}

export function internalDependencies(manifest, names) {
  return RUNTIME_FIELDS.flatMap((field) => Object.keys(manifest[field] ?? {}).filter((name) => names.has(name)));
}

/** Packages that need a native package to resolve, directly or through another workspace package. */
function nativeDependents(workspaces, nativeNames) {
  const byName = new Map(workspaces.map(({ manifest }) => [manifest.name, manifest]));
  const names = new Set(byName.keys());
  const needs = new Set([...names].filter((name) => nativeNames.has(name)));
  for (let grew = true; grew;) {
    grew = false;
    for (const name of names) {
      if (!needs.has(name) && internalDependencies(byName.get(name), names).some((dependency) => needs.has(dependency))) {
        needs.add(name);
        grew = true;
      }
    }
  }
  return new Set([...needs].filter((name) => !nativeNames.has(name)));
}

function eligibleWorkspaces(workspaces, nativeNames) {
  return workspaces.filter(({ manifest }) =>
    manifest.name && (!manifest.private || nativeNames.has(manifest.name)));
}

export function canarySet(workspaces, nativeNames) {
  const chosen = eligibleWorkspaces(workspaces, nativeNames).filter(({ manifest }) => isCanaryVersion(manifest.version));
  const names = new Set(chosen.map(({ manifest }) => manifest.name));
  const byName = new Map(chosen.map((entry) => [entry.manifest.name, entry]));
  const ordered = [];
  const done = new Set();
  const place = (name) => {
    if (done.has(name)) return;
    done.add(name);
    for (const dependency of internalDependencies(byName.get(name).manifest, names)) place(dependency);
    ordered.push(byName.get(name));
  };
  for (const name of [...names].sort()) place(name);
  return ordered.map(({ directory, manifest }) => ({ name: manifest.name, version: manifest.version, directory }));
}

export function snapshotCanarySet(workspaces, nativeNames) {
  const eligible = eligibleWorkspaces(workspaces, nativeNames);
  const suffix = eligible.map(({ manifest }) => SNAPSHOT_VERSION.exec(manifest.version)?.groups.suffix).find(Boolean);
  if (!suffix) return [];
  return canarySet(eligible.map(({ directory, manifest }) => ({
    directory,
    manifest: { ...manifest, version: isCanaryVersion(manifest.version) ? manifest.version : manifest.version + suffix }
  })), nativeNames);
}

export function nativePublishOrder(root, platforms) {
  return [...platforms, root];
}

export function checkNativePins(root, platforms, version) {
  if (!SNAPSHOT_VERSION.test(version) || root.version !== version) {
    throw new Error(`${root.name} must use the native canary version ${version}`);
  }
  if (platforms.length !== 8 || new Set(platforms.map(({ name }) => name)).size !== 8) {
    throw new Error(`${root.name} must have eight distinct platform packages`);
  }
  const problems = [];
  for (const platform of platforms) {
    if (platform.version !== version) problems.push(`${platform.name} must have version ${version}`);
    if (root.optionalDependencies?.[platform.name] !== version) {
      problems.push(`${root.name} must pin ${platform.name} to ${version}`);
    }
  }
  for (const name of Object.keys(root.optionalDependencies ?? {})) {
    if (!platforms.some((platform) => platform.name === name)) problems.push(`${root.name} has an unexpected optional dependency ${name}`);
  }
  if (problems.length) throw new Error(problems.join('\n'));
}

export function checkAgentPins(manifest, set) {
  for (const name of NATIVE_NAMES) {
    const version = set.find((entry) => entry.name === name)?.version;
    if (!SNAPSHOT_VERSION.test(version) || manifest.dependencies?.[name] !== version ||
        FIELDS.some((field) => Object.hasOwn(manifest[field] ?? {}, name) && manifest[field][name] !== version)) {
      throw new Error(`${manifest.name} must pin ${name} to its planned native canary version (${version ?? 'missing from the plan'})`);
    }
  }
}

/** Every dependency on a canary set member points at that member's exact canary version. */
export function pinToCanaries(manifest, set) {
  const versions = new Map(set.map(({ name, version }) => [name, version]));
  const pinned = structuredClone(manifest);
  for (const field of FIELDS) {
    for (const name of Object.keys(pinned[field] ?? {})) {
      if (versions.has(name)) pinned[field][name] = versions.get(name);
    }
  }
  return pinned;
}

/** Puts back every dependency range Changesets rewrote, so the snapshot changes versions only. */
export function keepDependencyRanges(before, after) {
  const kept = { ...after };
  for (const field of FIELDS) {
    if (before[field]) kept[field] = { ...before[field] };
    else delete kept[field];
  }
  return kept;
}

function readJson(path) {
  return JSON.parse(readFileSync(path, 'utf8'));
}

function writeJson(path, value) {
  writeFileSync(path, JSON.stringify(value, null, 2) + '\n');
}

function npm(args, options = {}) {
  return execFileSync('npm', args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'], ...options });
}

function npmNotFound(error) {
  return error?.code === 'E404' || /\bE404\b/.test(`${error?.stdout ?? ''}\n${error?.stderr ?? ''}`);
}

function npmView(spec, fields, timeout = 60_000, allowMissing = true) {
  try {
    const args = ['view', spec].concat(fields, '--json', '--prefer-online');
    const out = npm(args, { stdio: ['ignore', 'pipe', 'pipe'], timeout }).trim();
    return out ? JSON.parse(out) : undefined;
  } catch (error) {
    if (allowMissing && npmNotFound(error)) return undefined;
    throw error;
  }
}

function writeOutput(values) {
  const lines = Object.entries(values).map(([key, value]) => `${key}=${value}`);
  for (const line of lines) console.log(line);
  if (process.env.GITHUB_OUTPUT) writeFileSync(process.env.GITHUB_OUTPUT, lines.join('\n') + '\n', { flag: 'a' });
}

function prepare(destination) {
  const before = new Map(workspaceEntries().map(({ directory, manifest }) => [directory, manifest]));
  execFileSync('bunx', ['changeset', 'version', '--snapshot', CANARY_TAG], { cwd: ROOT, stdio: 'inherit' });
  for (const [directory, manifest] of before) {
    const path = join(directory, 'package.json');
    writeJson(path, keepDependencyRanges(manifest, readJson(path)));
  }
  const set = snapshotCanarySet(workspaceEntries(), NATIVE_NAMES);
  for (const { directory, version } of set) {
    const path = join(directory, 'package.json');
    writeJson(path, { ...readJson(path), version });
  }
  mkdirSync(destination, { recursive: true });
  writeJson(join(destination, PLAN), set.map(({ name, version, directory }) => ({ name, version, directory })));
  if (set.length) {
    console.log(`Canary ${[...new Set(set.map(({ version }) => version))].join(', ')}:`);
    for (const { name, version } of set) console.log(`  ${name}@${version}`);
  } else {
    console.log('No package has a canary version: nothing is pending for npm.');
  }
  writeOutput({ count: set.length });
}

function plan(destination) {
  return readJson(join(destination, PLAN));
}

function nativeVersions(destination) {
  const set = plan(destination);
  const versions = {};
  for (const [binding, { name }] of NATIVE_ROOTS) {
    const matches = set.filter((entry) => entry.name === name);
    if (matches.length !== 1 || !SNAPSHOT_VERSION.test(matches[0].version)) {
      throw new Error(`The plan must name one snapshot version for ${name}`);
    }
    versions[binding] = matches[0].version;
  }
  console.log(JSON.stringify(versions));
}

function git(args) {
  return execFileSync('git', args, {
    cwd: ROOT, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], timeout: 60_000,
    env: { ...process.env, GIT_NO_LAZY_FETCH: '1' }
  });
}

function gh(args, exec = execFileSync, timeout = 60_000) {
  return exec('gh', args, {
    cwd: ROOT, encoding: 'utf8', stdio: ['ignore', 'pipe', 'inherit'], timeout, maxBuffer: 256 * 1024 * 1024
  });
}

/**
 * @param {{ repo?: string, jq?: string, timeout?: number, exec?: (command: string, args: string[],
 *   options: import('node:child_process').ExecFileSyncOptionsWithStringEncoding) => string }} [options]
 */
export function githubApi(path, paginated = false, { repo = process.env.GITHUB_REPOSITORY, jq, exec, timeout } = {}) {
  if (!repo) throw new Error('GITHUB_REPOSITORY is required');
  const args = ['api', ...(paginated ? ['--paginate', '--slurp'] : []), ...(jq ? ['--jq', jq] : []), `repos/${repo}/${path}`];
  return JSON.parse(gh(args, exec, timeout));
}

function mainHeadBlocker(sha, api) {
  const head = api('git/ref/heads/main').object.sha;
  if (head !== sha) return `main has moved on from ${sha} to ${head}`;
}

export function commitBlocker(sha, api = githubApi, mainBlocker = mainHeadBlocker) {
  if (!COMMIT_SHA.test(sha)) throw new Error('A full commit SHA is required');
  const blocker = mainBlocker(sha, api);
  if (blocker) return blocker;
  const { workflow_runs: [ci] } = api(`actions/workflows/ci.yml/runs?head_sha=${sha}&branch=main&event=push&per_page=1`);
  if (ci?.conclusion !== 'success') return `CI on ${sha} is ${ci?.conclusion ?? 'not finished'}`;
  // A run whose jobs were skipped for a later commit succeeds as well.
  const jobs = api(`actions/runs/${ci.id}/jobs?filter=all&per_page=100`, true).flatMap((page) => page.jobs);
  if (!jobs.some(({ name, conclusion }) => name === 'Rust gate' && conclusion === 'success')) return `CI on ${sha} was skipped`;
}

export function busyReleaseRuns(api = githubApi) {
  const statuses = ['queued', 'in_progress', 'waiting', 'pending', 'requested'];
  const runs = new Map();
  for (const workflow of ['release.yml', 'publish-native.yml']) {
    for (const status of statuses) {
      const pages = api(`actions/workflows/${workflow}/runs?status=${status}&per_page=100`, true);
      for (const run of pages.flatMap(({ workflow_runs }) => workflow_runs)) {
        runs.set(run.id, { ...run, workflow });
      }
    }
  }
  return [...runs.values()];
}

function checkCommit(sha) {
  const blocker = commitBlocker(sha);
  if (blocker) console.log(`::notice::${blocker}; no canary is built.`);
  writeOutput({ green: !blocker });
}

function checkIdle(runId) {
  const idle = busyReleaseRuns().every(({ id }) => String(id) === runId);
  if (!idle) console.log('::notice::A release run is in progress, so no canary is built now.');
  writeOutput({ idle });
}

function retryGateRead(read, sleep) {
  for (let attempt = 1; ; attempt++) {
    try {
      return read();
    } catch (error) {
      if (attempt === 3) throw error;
      sleep(2_000);
    }
  }
}

function mainAncestryBlocker(sha, api, sleep) {
  let status;
  try {
    status = retryGateRead(() => api(`compare/main...${sha}`, false, { timeout: GATE_READ_TIMEOUT }), sleep)?.status;
  } catch (error) {
    return `Could not read GitHub compare for ${sha}: ${error?.message ?? error}`;
  }
  if (status === 'behind' || status === 'identical') return;
  if (status === 'ahead' || status === 'diverged') return `${sha} is not on main (${status})`;
  return `Unexpected GitHub compare status for ${sha}: ${status ?? 'missing'}`;
}

function checkoutVersionReader() {
  let versions;
  return (name) => {
    if (!versions) {
      const manifests = workspaceEntries().map(({ manifest }) => manifest);
      for (const binding of NATIVE_ROOTS.keys()) {
        for (const { directory } of nativeEntries(binding).platforms) {
          manifests.push(readJson(join(directory, 'package.json')));
        }
      }
      versions = new Map(manifests.map(({ name, version }) => [name, version]));
    }
    return versions.get(name);
  };
}

function compareReleaseVersions(left, right) {
  const parse = (version) => {
    const match = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?$/.exec(version);
    const prerelease = match?.[4]?.split('.') ?? [];
    if (!match || prerelease.some((identifier) => /^0\d+$/.test(identifier))) {
      throw new Error(`${version} is not a release version`);
    }
    return { core: match.slice(1, 4).map(BigInt), prerelease };
  };
  const a = parse(left);
  const b = parse(right);
  for (let index = 0; index < a.core.length; index++) {
    if (a.core[index] !== b.core[index]) return a.core[index] < b.core[index] ? -1 : 1;
  }
  if (!a.prerelease.length || !b.prerelease.length) return Number(!a.prerelease.length) - Number(!b.prerelease.length);
  for (let index = 0; index < Math.min(a.prerelease.length, b.prerelease.length); index++) {
    const x = a.prerelease[index];
    const y = b.prerelease[index];
    if (x === y) continue;
    const numericX = /^\d+$/.test(x);
    const numericY = /^\d+$/.test(y);
    if (numericX !== numericY) return numericX ? -1 : 1;
    return (numericX ? BigInt(x) < BigInt(y) : x < y) ? -1 : 1;
  }
  return a.prerelease.length - b.prerelease.length;
}

function stableReleaseBlocker(sha, name, latest, versionOf) {
  let built;
  try {
    built = versionOf(name);
    if (typeof latest !== 'string' || typeof built !== 'string') throw new Error('expected version strings');
    if (compareReleaseVersions(latest, built) > 0) {
      return `a stable release was published after this canary was built: ${name} latest ${latest} > ${built} at ${sha}`;
    }
  } catch (error) {
    return `Could not compare ${name} latest ${latest} to ${built} at ${sha}: ${error?.message ?? error}`;
  }
}

function registryBlocker(set, view, sleep, checkLatest) {
  const packages = [...set];
  for (const [binding, { name }] of NATIVE_ROOTS) {
    const entry = set.find((entry) => entry.name === name);
    if (entry) packages.push(...nativeEntries(binding, entry.version).platforms);
  }
  const newer = [];
  for (const { name, version, directory } of packages) {
    const planned = SNAPSHOT_VERSION.exec(version)?.groups;
    if (!planned) return `Cannot parse planned canary stamp for ${name}@${version}`;
    let tags;
    let notFound = 0;
    try {
      tags = retryGateRead(() => {
        let tags;
        try {
          tags = view(name, 'dist-tags', GATE_READ_TIMEOUT, false);
        } catch (error) {
          if (npmNotFound(error)) notFound++;
          throw error;
        }
        if (!tags || typeof tags !== 'object' || Array.isArray(tags)) {
          throw new Error('invalid dist-tags response');
        }
        return tags;
      }, sleep);
    } catch (error) {
      if (notFound === 3) continue;
      return `Could not read the registry for ${name}: ${error?.message ?? error}`;
    }
    if (tags.latest !== undefined) {
      const blocker = checkLatest(name, tags.latest, directory);
      if (blocker) return blocker;
    }
    const published = tags[CANARY_TAG];
    if (published === undefined) continue;
    const current = typeof published === 'string' && SNAPSHOT_VERSION.exec(published)?.groups;
    if (!current) return `Cannot parse published canary stamp for ${name}@${published}`;
    if (current.stamp > planned.stamp) {
      newer.push(`${name}@${published} (planned ${name}@${version})`);
      continue;
    }
    if (current.stamp === planned.stamp && published !== version) {
      return `Canary stamp ${current.stamp} already refers to ${name}@${published} (planned ${name}@${version})`;
    }
    if (compareReleaseVersions(current.base, planned.base) > 0) {
      return `Refusing to downgrade the canary tag for ${name}: ${published} > ${version}`;
    }
  }
  if (newer.length) return `a newer canary is already published: ${newer.join(', ')}`;
}

function publishBlocker(sha, runId, api, sleep) {
  const blocker = commitBlocker(sha, api, () => mainAncestryBlocker(sha, api, sleep));
  if (blocker) return blocker;
  for (const event of ['schedule', 'workflow_dispatch']) {
    const ids = api(`actions/workflows/release.yml/runs?event=${event}&per_page=100`, false, { jq: '.workflow_runs | map(.id)' });
    if (ids.some((id) => id > Number(runId))) return 'A later release run exists';
  }
  if (busyReleaseRuns(api).some(({ id }) => String(id) !== runId)) return 'A release run is in progress';
}

export function checkPublish(sha, runId, set, api = githubApi, {
  view = npmView, sleep = pause, nativesPublished = true, builtVersion = checkoutVersionReader(), skipRegistry = false
} = {}) {
  const reason = publishBlocker(sha, runId, api, sleep) ??
    (set && !skipRegistry ? registryBlocker(set, view, sleep, (name, latest) => stableReleaseBlocker(sha, name, latest, builtVersion)) : undefined);
  if (reason && set && nativesPublished) {
    const natives = set.filter(isNative).map(({ name, version }) => `${name}@${version}`);
    throw new Error(`${reason}. Native canaries already published: ${natives.join(', ')} and their platform packages.`);
  }
  return reason;
}

function isNativeCanarySibling(run, sha, env) {
  if (env.GITHUB_ACTOR !== 'github-actions[bot]' || run.actor?.login !== env.GITHUB_ACTOR ||
      run.event !== 'workflow_dispatch' || run.head_branch !== 'main') return false;
  const [, binding, commit, parent, version] = NATIVE_CANARY_TITLE.exec(run.display_title) ?? [];
  return NATIVE_ROOTS.has(binding) && binding !== env.BINDING && commit === sha &&
    parent === env.CANARY_PARENT && SNAPSHOT_VERSION.test(version);
}

function checkNativeParent(sha, reference, api, sleep) {
  const [, id, attempt] = /^([1-9]\d*)\/([1-9]\d*)$/.exec(reference) ?? [];
  if (!id) throw new Error('CANARY_PARENT must be a release run ID and attempt (id/attempt)');
  let run;
  try {
    run = retryGateRead(() => api(`actions/runs/${id}`, false, { timeout: GATE_READ_TIMEOUT }), sleep);
  } catch (error) {
    throw new Error(`Could not read the canary parent run ${reference}: ${error?.message ?? error}`, { cause: error });
  }
  if (String(run?.id) !== id || String(run?.run_attempt) !== attempt ||
      run.path !== '.github/workflows/release.yml' || run.head_branch !== 'main' || run.head_sha !== sha) {
    throw new Error(`Canary parent run ${reference} must be a release.yml run on main for ${sha}`);
  }
}

export function checkNativeContext(sha, env = process.env, runGit = git, api = githubApi, sleep = pause) {
  if (env.GITHUB_REF !== 'refs/heads/main' || runGit(['rev-parse', 'HEAD']).trim() !== sha) {
    throw new Error('The native canary must run on main and check out the requested commit');
  }
  const blocker = commitBlocker(sha, api, () => mainAncestryBlocker(sha, api, sleep));
  if (blocker) throw new Error(blocker);
  checkNativeParent(sha, env.CANARY_PARENT, api, sleep);
  const running = busyReleaseRuns(api).filter(({ id }) => String(id) !== env.GITHUB_RUN_ID);
  const releases = running.filter(({ workflow }) => workflow === 'release.yml');
  const [parent] = releases;
  const sameParent = releases.length === 1 && env.CANARY_PARENT === `${parent.id}/${parent.run_attempt}`;
  if (running.some((run) => run.workflow === 'publish-native.yml' &&
      !(sameParent && isNativeCanarySibling(run, sha, env)))) {
    throw new Error('A native publish run is in progress, so the native canary cannot publish');
  }
  if (sameParent) {
    const { id, head_sha: head, head_branch: branch, event } = parent;
    if (head === sha && branch === 'main' && ['schedule', 'workflow_dispatch'].includes(event)) {
      const { jobs } = api(`actions/runs/${id}/jobs?per_page=100`);
      if (jobs.some((job) => job.name === 'Publish the canary' && job.status === 'in_progress' &&
          job.steps?.some((step) => step.name === 'Dispatch native canaries' && step.status === 'in_progress'))) return id;
    }
  }
  if (releases.length <= 1) throw new Error(NATIVE_PARENT_GONE);
  throw new Error('A release run is in progress, so the native canary cannot publish');
}

export function checkNativeVersion(root, version, parent, set = []) {
  const match = SNAPSHOT_VERSION.exec(version)?.groups;
  if (!match) throw new Error(`${root.name}: invalid native canary version ${version}`);
  if (!parent) {
    if (match.base !== root.version) {
      throw new Error(`${root.name}: ${version} must use the checked-out base version ${root.version}`);
    }
    return;
  }
  const matches = set.filter(({ name }) => name === root.name);
  if (matches.length !== 1 || matches[0].version !== version) {
    throw new Error(`${root.name}: ${version} does not match the snapshot from release run ${parent}`);
  }
}

export function canaryDecision({ heads, sha, dryRun }) {
  if (heads.length === 0) {
    return { fresh: false, build: false, message: 'The canary plan is empty.' };
  }
  if (heads.every(([, head]) => head === sha)) {
    return { fresh: false, build: dryRun, message: `Every canary was already built from ${sha}.` };
  }
  return { fresh: true, build: true, message: `Building canaries from ${sha}.` };
}

function published(destination, sha) {
  const heads = plan(destination).map(({ name }) => {
    const metadata = npmView(`${name}@${CANARY_TAG}`, ['version', 'gitHead']);
    return [name, metadata ? (metadata.gitHead ?? 'unknown') : undefined];
  });
  for (const [name, head] of heads) console.log(`${name}@${CANARY_TAG} was built from ${head ?? 'nothing yet'}`);
  const { fresh, build, message } = canaryDecision({
    heads, sha, dryRun: process.env.DRY_RUN === 'true'
  });
  console.log(message);
  writeOutput({ fresh, build });
}

export function tarball(destination, { name, version }) {
  return join(destination, 'tarballs', `${name.replace(/^@/, '').replace('/', '-')}-${version}.tgz`);
}

function packTarballs(destination, set, flags = []) {
  const directory = join(destination, 'tarballs');
  mkdirSync(directory, { recursive: true });
  for (const entry of set) {
    const [packed] = JSON.parse(npm(['pack', '--json', '--pack-destination', directory, ...flags], { cwd: entry.directory }));
    if (packed?.name !== entry.name || packed.version !== entry.version) {
      throw new Error(`npm pack did not produce ${entry.name}@${entry.version}`);
    }
    if (entry.binary && !packed.files.some(({ path }) => path === entry.binary)) {
      throw new Error(`The ${entry.name} tarball is missing ${entry.binary}`);
    }
    renameSync(join(directory, packed.filename), tarball(destination, entry));
    console.log(`Packed ${entry.name}@${entry.version} (${packed.entryCount} files, ${packed.size} bytes)`);
  }
}

function isNative({ name }) {
  return NATIVE_NAMES.has(name);
}

function pack(destination, sha) {
  const set = plan(destination);
  const members = new Set(set.map(({ name }) => name));
  execFileSync('bun', ['scripts/rewrite-workspace-deps.ts'], { cwd: ROOT, stdio: 'inherit' });
  for (const { directory } of workspaceEntries()) {
    const path = join(directory, 'package.json');
    const pinned = pinToCanaries(readJson(path), set);
    if (sha && members.has(pinned.name)) pinned.gitHead = sha;
    if (pinned.name === AGENTS && members.has(AGENTS)) checkAgentPins(pinned, set);
    writeJson(path, pinned);
  }
  packTarballs(destination, set.filter((entry) => !isNative(entry)));
}

export function installTarballs(project, specs, manifest = {}) {
  writeJson(join(project, 'package.json'), { name: 'canary-install-check', private: true, version: '0.0.0', ...manifest });
  npm(['install', '--no-audit', '--no-fund', '--ignore-scripts', ...specs], {
    cwd: project, stdio: ['ignore', 'inherit', 'inherit']
  });
}

export function tarballIntegrity(bytes) {
  return `sha512-${createHash('sha512').update(bytes).digest('base64')}`;
}

function installedVersions(directory) {
  const scope = join(directory, 'node_modules', '@betteroffice');
  const found = [];
  const walk = (root) => {
    const at = join(root, 'node_modules', '@betteroffice');
    if (!existsSync(at)) return;
    for (const entry of readdirSync(at)) {
      const path = join(at, entry);
      const manifest = readJson(join(path, 'package.json'));
      found.push({ name: manifest.name, version: manifest.version, nested: at !== scope, gitHead: manifest.gitHead });
      walk(path);
    }
  };
  walk(directory);
  return found;
}

function verify(destination, sha) {
  const full = plan(destination);
  const local = full.filter((entry) => !isNative(entry));
  checkPublishable(local, sha, (entry) => packedManifest(tarball(destination, entry)), full);
  const needsNative = nativeDependents(workspaceEntries(), NATIVE_NAMES);
  const set = local.filter(({ name }) => !needsNative.has(name));
  if (!set.length) return;
  const project = mkdtempSync(join(tmpdir(), 'canary-install-'));
  try {
    installTarballs(project, set.map((entry) => tarball(destination, entry)));
    npm(['ls', '--all'], { cwd: project, stdio: ['ignore', 'ignore', 'inherit'] });
    const versions = new Map(set.map(({ name, version }) => [name, version]));
    const installedPackages = installedVersions(project);
    const problems = [];
    for (const installed of installedPackages) {
      const expected = versions.get(installed.name);
      if (installed.nested && expected) problems.push(`${installed.name}@${installed.version} is installed twice`);
      if (expected && installed.version !== expected) problems.push(`${installed.name} resolved to ${installed.version}, not ${expected}`);
      if (!expected && installed.version.includes('-')) problems.push(`${installed.name} resolved to the prerelease ${installed.version}`);
      if (expected && sha && installed.gitHead !== sha) problems.push(`${installed.name} records gitHead ${installed.gitHead}, not ${sha}`);
      console.log(`  ${installed.name}@${installed.version}${expected ? ' (canary)' : ' (published)'}${installed.nested ? ' nested' : ''}`);
    }
    for (const name of versions.keys()) {
      if (!installedPackages.some((installed) => installed.name === name && !installed.nested)) problems.push(`${name} is not installed`);
    }
    if (problems.length) throw new Error(`The canary set does not install cleanly:\n${problems.join('\n')}`);
  } finally {
    rmSync(project, { recursive: true, force: true });
  }
  console.log(`The ${set.length} canary packages install cleanly.`);
}

function isStableVersion(version) {
  return typeof version === 'string' && /^\d+\.\d+\.\d+(?:\+[0-9A-Za-z.-]+)?$/.test(version);
}

function packedManifest(path) {
  return JSON.parse(execFileSync('tar', ['-xzOf', path, 'package/package.json'], { encoding: 'utf8' }));
}

/** Checks that each tarball matches the plan and commit. */
export function checkPublishable(set, sha, manifestOf, full = set) {
  if (!sha) throw new Error('A commit SHA is required to publish a canary');
  const problems = [];
  for (const entry of set) {
    if (!isCanaryVersion(entry.version)) {
      problems.push(`${entry.name}@${entry.version} is not a canary version`);
      continue;
    }
    const manifest = manifestOf(entry);
    if (manifest.name !== entry.name || manifest.version !== entry.version) {
      problems.push(`the ${entry.name} tarball holds ${manifest.name}@${manifest.version}, not ${entry.name}@${entry.version}`);
    }
    if (manifest.gitHead !== sha) problems.push(`${entry.name} records gitHead ${manifest.gitHead}, not ${sha}`);
    if (entry.name === AGENTS) checkAgentPins(manifest, full);
  }
  if (problems.length) throw new Error(problems.join('\n'));
}

function pause(ms) {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
}

export function publishTarballs(destination, set, { view, upload, sleep, now, beforeSetUpload, beforeUpload, readTarball = readFileSync }, strictLatest = false) {
  const latest = new Map();
  for (const { name } of set) {
    const version = view(name, 'dist-tags')?.latest;
    if (!isStableVersion(version)) throw new Error(`${name} latest is ${version}; a stable latest is required to publish`);
    latest.set(name, version);
  }
  const present = new Set();
  for (const entry of set) {
    const spec = `${entry.name}@${entry.version}`;
    if (view(spec, 'version') !== entry.version) continue;
    const dist = view(spec, 'dist');
    const bytes = readTarball(tarball(destination, entry));
    const matches = dist?.integrity === undefined
      ? createHash('sha1').update(bytes).digest('hex') === dist?.shasum
      : tarballIntegrity(bytes) === dist.integrity;
    if (!matches) throw new Error(`${spec} does not match the local tarball (npm dist integrity or shasum)`);
    present.add(entry);
  }
  if (set.length) beforeSetUpload?.();
  let uploadProblem;
  for (const entry of set) {
    if (present.has(entry)) {
      console.log(`${entry.name}@${entry.version} is already published.`);
      continue;
    }
    try {
      beforeUpload?.();
      upload(['publish', tarball(destination, entry), '--tag', CANARY_TAG, '--access', 'public', '--provenance']);
      present.add(entry);
    } catch (error) {
      uploadProblem = `Failed to publish ${entry.name}@${entry.version}: ${error?.message ?? error}`;
      break;
    }
  }
  let problems = [];
  const moved = new Map();
  const deadline = now() + ACCEPTED_PACKAGE_PROCESSING_WAIT_MS;
  for (let attempt = 0; attempt === 0 || now() < deadline; attempt += 1) {
    problems = [];
    for (const entry of set) {
      const { name, version } = entry;
      const left = Math.min(60_000, deadline - now());
      if (left <= 0) {
        problems.push(`${name}: not checked before the deadline`);
        continue;
      }
      let tags;
      try {
        tags = view(name, 'dist-tags', left) ?? {};
      } catch (error) {
        problems.push(`${name}: ${error.message}`);
        continue;
      }
      const before = latest.get(name);
      if (strictLatest && tags.latest !== before) {
        moved.set(name, `${name} latest is ${tags.latest}, was ${before}`);
      } else if (!isStableVersion(tags.latest)) {
        problems.push(`${name} latest is ${tags.latest}, was ${before}`);
      } else if (tags.latest !== before && attempt === 0) {
        console.log(`${name} latest moved from ${before} to ${tags.latest}, a stable release published meanwhile.`);
      }
      if (present.has(entry) && tags[CANARY_TAG] !== version) problems.push(`${name}@${CANARY_TAG} is ${tags[CANARY_TAG]}, not ${version}`);
    }
    if (!problems.length) break;
    const left = deadline - now();
    if (left <= 0) break;
    sleep(Math.min(10_000, left));
  }
  problems.push(...moved.values());
  if (uploadProblem) problems.unshift(uploadProblem);
  if (problems.length) throw new Error(problems.join('\n'));
  console.log(`Published ${set.length} canaries; latest points at no canary.`);
}

export function publishCanaries(destination, set, sha, options) {
  const allowed = new Set(eligibleWorkspaces(workspaceEntries(), NATIVE_NAMES).map(({ manifest }) => manifest.name));
  for (const { name } of set) {
    if (!allowed.has(name)) throw new Error(`${name} is not in the allowed canary set`);
  }
  const local = set.filter((entry) => !isNative(entry));
  checkPublishable(local, sha, (entry) => options.readManifest(tarball(destination, entry)), set);
  if (local.some(({ name }) => name === AGENTS)) {
    for (const { name, version } of set.filter(isNative)) {
      if (options.view(`${name}@${version}`, 'version') !== version) {
        throw new Error(`${AGENTS} requires ${name}@${version} to be published first`);
      }
    }
  }
  publishTarballs(destination, local, options);
}

const registry = {
  view: npmView,
  upload: (args) => npm(args, { cwd: ROOT, stdio: ['ignore', 'inherit', 'inherit'] }),
  readManifest: packedManifest,
  sleep: pause,
  now: Date.now
};

function publish(destination, sha) {
  const set = plan(destination);
  const runId = process.env.GITHUB_RUN_ID;
  publishCanaries(destination, set, sha, {
    ...registry,
    beforeSetUpload: () => checkPublish(sha, runId, set),
    beforeUpload: () => checkPublish(sha, runId, set, githubApi, { skipRegistry: true })
  });
}

function nativeEntries(binding, version) {
  const root = NATIVE_ROOTS.get(binding);
  if (!root) throw new Error(`Unknown native binding: ${binding}`);
  const directory = join(ROOT, root.directory);
  const platforms = tarballFolders(directory).slice(1).map((folder) => {
    const identity = basename(folder);
    return {
      name: `${root.name}-${identity}`,
      directory: folder,
      version,
      binary: `betteroffice-${binding}-native.${identity}.node`
    };
  });
  return { root: { ...root, directory, version }, platforms };
}

function checkPackedNative(destination, root, platforms, sha) {
  const set = nativePublishOrder(root, platforms);
  const manifests = new Map(set.map((entry) => [entry.name, packedManifest(tarball(destination, entry))]));
  checkPublishable(set, sha, ({ name }) => manifests.get(name));
  checkNativePins(manifests.get(root.name), platforms.map(({ name }) => manifests.get(name)), root.version);
}

function packNative(destination, sha, binding, version) {
  const { root, platforms } = nativeEntries(binding, version);
  const parent = checkNativeContext(sha) ?? null;
  const manifestPath = join(root.directory, 'package.json');
  const manifest = readJson(manifestPath);
  const project = mkdtempSync(join(tmpdir(), 'native-canary-install-'));
  try {
    const artifact = join(project, 'snapshot');
    if (parent) {
      gh(['run', 'download', String(parent), '--repo', process.env.GITHUB_REPOSITORY, '--name', 'npm-canary', '--dir', artifact]);
    }
    const set = parent ? plan(artifact) : [];
    checkNativeVersion(manifest, version, parent, set);
    const optionalDependencies = Object.fromEntries(platforms.map(({ name }) => [name, version]));
    for (const platform of platforms) {
      const path = join(platform.directory, 'package.json');
      writeJson(path, { ...readJson(path), version, gitHead: sha });
    }
    writeJson(manifestPath, { ...manifest, version, optionalDependencies, gitHead: sha });
    const loader = join(root.directory, 'index.js');
    const source = readFileSync(loader, 'utf8');
    writeFileSync(loader, source.replaceAll(`'${manifest.version}'`, `'${version}'`)
      .replaceAll(`"${manifest.version}"`, `"${version}"`));
    packTarballs(destination, nativePublishOrder(root, platforms), ['--ignore-scripts']);
    checkPackedNative(destination, root, platforms, sha);
    const host = platforms.find(({ name }) => name === `${root.name}-linux-x64-gnu`);
    if (!host) throw new Error(`${root.name} is missing the Linux x64 GNU package`);
    installTarballs(project, [tarball(destination, root), tarball(destination, host)]);
    execFileSync(process.execPath, ['-e', 'require(process.argv[1]); require(process.argv[2])', root.name, host.name], {
      cwd: project,
      env: { ...process.env, NAPI_RS_ENFORCE_VERSION_CHECK: '1' },
      stdio: 'inherit'
    });
  } finally {
    rmSync(project, { recursive: true, force: true });
  }
  writeJson(join(destination, PLAN), { parent });
}

export function checkNativeUpload(sha, parent, checkContext = checkNativeContext, { root, view = npmView, sleep = pause, runGit = git } = {}) {
  const liveParent = checkContext(sha);
  if (liveParent == null || liveParent !== parent) {
    throw new Error(NATIVE_PARENT_GONE);
  }
  const blocker = root && registryBlocker([root], view, sleep, (name, latest, directory) =>
    stableReleaseBlocker(sha, name, latest, () => {
      const path = relative(ROOT, join(directory, 'package.json'));
      return JSON.parse(runGit(['show', `${sha}:${path}`])).version;
    }));
  if (blocker) throw new Error(blocker);
}

function publishNative(destination, sha, binding, version) {
  const { root, platforms } = nativeEntries(binding, version);
  checkPackedNative(destination, root, platforms, sha);
  const { parent } = plan(destination);
  publishTarballs(destination, nativePublishOrder(root, platforms), {
    ...registry,
    beforeSetUpload: () => checkNativeUpload(sha, parent, checkNativeContext, { root }),
    beforeUpload: () => checkNativeUpload(sha, parent)
  }, true);
}

const COMMANDS = {
  prepare, published, pack, verify, publish, 'native-versions': nativeVersions,
  'pack-native': packNative, 'publish-native': publishNative
};
const GATES = {
  'check-commit': checkCommit,
  'check-idle': checkIdle,
  'check-publish': (sha, runId, destination) => {
    const set = plan(resolve(destination ?? join(process.env.RUNNER_TEMP, 'canary')));
    const reason = checkPublish(sha, runId, set, githubApi, { nativesPublished: destination !== undefined });
    if (reason) console.log(`::notice::${reason}; this canary is not published.`);
    writeOutput({ go: !reason });
  }
};

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const [command, first, ...args] = process.argv.slice(2);
  if (first && Object.hasOwn(GATES, command)) {
    GATES[command](first, ...args);
  } else if (first && Object.hasOwn(COMMANDS, command)) {
    COMMANDS[command](resolve(first), ...args);
  } else {
    console.error(`usage: node scripts/canary-release.mjs <${[...Object.keys(COMMANDS), ...Object.keys(GATES)].join('|')}> <arguments>`);
    process.exit(2);
  }
}
