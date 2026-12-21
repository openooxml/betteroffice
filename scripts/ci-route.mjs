import { appendFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const GITHUB_HOSTED = /^(ubuntu|macos|windows)-[\w.-]+$/;
const SELF_HOSTED_MAC = /^kyora-macos(?:-[\w.-]+)?$/;
export const LABEL = 'ubuntu-latest';
export const ROUTER = 'Route runners';
export const BATCH_RUNS = 10;

export function parseGroups(spec) {
  return spec
    .split(/\s+/)
    .filter(Boolean)
    .map((entry) => {
      const match = /^([a-z][a-z0-9_]*)(?::(\d+))?(?::(self))?$/.exec(entry);
      const slots = Number(match?.[2] ?? '1');
      if (!match || !Number.isSafeInteger(slots) || slots < 1) {
        throw new Error(`invalid route group ${entry}`);
      }
      return { name: match[1], slots, selfHostedFirst: match[3] === 'self' };
    });
}

/** First fit: a group that does not fit stays self-hosted, and a later, smaller one may still fit. */
export function allocate(groups, available, selfHostedSaturated = false, peer = 0) {
  const candidates = groups.filter((group) => !group.selfHostedFirst);
  if (selfHostedSaturated) candidates.push(...groups.filter((group) => group.selfHostedFirst));
  const own = candidates.reduce((sum, { slots }) => sum + slots, 0);
  let free = share(available, own, peer);
  const routes = Object.fromEntries(groups.map(({ name }) => [name, '']));
  for (const { name, slots } of candidates) {
    if (slots <= free) {
      routes[name] = LABEL;
      free -= slots;
    }
  }
  return routes;
}

export function share(free, own, peer) {
  return own + peer > 0 ? Math.floor((free * own) / (own + peer)) : 0;
}

async function runnerLoad(api, repository, { capacity, checkSelfHosted, selfHostedLimit, stallSeconds, now }) {
  const truncated = { busy: capacity, selfHostedSaturated: false, selfHostedReason: 'Actions listing was truncated' };
  const runs = [];
  for (const status of ['in_progress', 'queued']) {
    const page = await api(`/repos/${repository}/actions/runs?status=${status}&per_page=100`);
    const listed = page.workflow_runs ?? [];
    if (page.total_count > listed.length) return truncated;
    for (const { id } of listed) if (!runs.includes(id)) runs.push(id);
  }
  let busy = 0;
  let selfHostedBusy = 0;
  let stalled = false;
  for (let i = 0; i < runs.length; i += BATCH_RUNS) {
    const pages = await Promise.all(
      runs.slice(i, i + BATCH_RUNS).map((run) => api(`/repos/${repository}/actions/runs/${run}/jobs?filter=latest&per_page=100`))
    );
    for (const page of pages) {
      const jobs = page.jobs ?? [];
      if (page.total_count > jobs.length) return truncated;
      for (const job of jobs) {
        if (job.name === ROUTER || job.labels?.length !== 1) continue;
        if (job.status !== 'queued' && job.status !== 'in_progress') continue;
        if (SELF_HOSTED_MAC.test(job.labels[0])) continue;
        if (GITHUB_HOSTED.test(job.labels[0])) {
          busy++;
        } else {
          selfHostedBusy++;
          stalled ||= job.status === 'queued' && now - Date.parse(job.created_at) >= stallSeconds * 1000;
        }
      }
    }
    if (!checkSelfHosted && busy >= capacity && i + BATCH_RUNS < runs.length) {
      return { busy, selfHostedSaturated: false, selfHostedReason: 'counting stopped at GitHub-hosted capacity' };
    }
  }
  if (stalled) {
    return { busy, selfHostedSaturated: true, selfHostedReason: `a job has been queued for at least ${stallSeconds}s` };
  }
  if (selfHostedBusy >= selfHostedLimit) {
    return { busy, selfHostedSaturated: true, selfHostedReason: `${selfHostedBusy} active jobs reached the limit of ${selfHostedLimit}` };
  }
  return { busy, selfHostedSaturated: false, selfHostedReason: 'no queue stall or job limit reached' };
}

function count(value, fallback) {
  if (!/^\d+$/.test(value ?? '')) return fallback;
  const number = Number(value);
  return Number.isSafeInteger(number) ? number : fallback;
}

export async function route(env, fetchImpl = fetch, signal = AbortSignal.timeout(45_000), now = Date.now()) {
  const groups = parseGroups(env.ROUTE_GROUPS ?? '');
  if (env.BO_CI_SPILL === 'off' || env.BO_CI_RUNNER) {
    return {
      routes: allocate(groups, 0),
      busy: null,
      selfHostedSaturated: false,
      selfHostedReason: env.BO_CI_RUNNER ? 'runner override is set' : 'routing is disabled'
    };
  }
  const peerGroups = parseGroups(env.ROUTE_PEER_GROUPS ?? '');
  const capacity = Math.max(0, count(env.BO_CI_GH_LIMIT, 20) - count(env.BO_CI_GH_RESERVE, 2));
  const api = async (path) => {
    const response = await fetchImpl(`${env.GITHUB_API_URL ?? 'https://api.github.com'}${path}`, {
      headers: {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${env.GH_TOKEN}`,
        'X-GitHub-Api-Version': '2022-11-28'
      },
      signal: AbortSignal.any([signal, AbortSignal.timeout(10_000)])
    });
    if (!response.ok) throw new Error(`GitHub answered ${response.status} for ${path}`);
    return response.json();
  };
  const load = await runnerLoad(api, env.GITHUB_REPOSITORY, {
    capacity,
    checkSelfHosted: groups.some((group) => group.selfHostedFirst),
    selfHostedLimit: count(env.BO_CI_SH_LIMIT, Infinity),
    stallSeconds: count(env.BO_CI_SH_STALL_S, 180),
    now
  });
  signal.throwIfAborted();
  const available = Math.max(0, capacity - load.busy);
  const peerSlots = peerGroups
    .filter((group) => !group.selfHostedFirst || load.selfHostedSaturated)
    .reduce((sum, { slots }) => sum + slots, 0);
  return { ...load, routes: allocate(groups, available, load.selfHostedSaturated, peerSlots) };
}

// Never fails the job: any error or the deadline leaves every output empty, which keeps the jobs on their self-hosted class.
if (process.argv[1] === fileURLToPath(import.meta.url)) {
  let groups = [];
  let result;
  const ms = count(process.env.BO_CI_ROUTE_DEADLINE_MS, 45_000);
  const deadline = new AbortController();
  const timer = setTimeout(() => deadline.abort(new Error(`routing deadline of ${ms} ms passed`)), ms);
  try {
    groups = parseGroups(process.env.ROUTE_GROUPS ?? '');
    result = await route(process.env, fetch, deadline.signal);
  } catch (error) {
    console.log(`::warning::runner routing fell back to kyora: ${error.message}`);
    result = { routes: allocate(groups, 0), busy: null, selfHostedSaturated: false, selfHostedReason: 'runner counting failed' };
  } finally {
    clearTimeout(timer);
  }
  const lines = Object.entries(result.routes).map(([name, label]) => `${name}=${label}`);
  try {
    if (process.env.GITHUB_OUTPUT) appendFileSync(process.env.GITHUB_OUTPUT, `${lines.join('\n')}\n`);
  } catch (error) {
    console.log(`::warning::could not write runner routes: ${error.message}`);
  }
  console.log(`GitHub-hosted jobs busy: ${result.busy ?? 'not counted'}`);
  console.log(`Self-hosted runners saturated: ${result.selfHostedSaturated ? 'yes' : 'no'} (${result.selfHostedReason})`);
  for (const [name, label] of Object.entries(result.routes)) console.log(`${name}: ${label || 'kyora'}`);
  process.exit(0);
}
