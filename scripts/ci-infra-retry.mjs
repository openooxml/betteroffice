import { appendFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';

export const GATE_NAMES = ['Rust gate', 'Native gate'];
export const SETUP_STEPS = [
  'Set up job',
  'Run actions/checkout@',
  'Run actions/setup-node@',
  'Run actions/setup-python@',
  'Run oven-sh/setup-bun@'
];

const WORKFLOWS = ['.github/workflows/ci.yml', '.github/workflows/e2e.yml'];
const FAILED = ['failure', 'cancelled', 'timed_out'];
const STOPPED = /^(?:The run was canceled by @[A-Za-z0-9-]+(?:\[bot\])?\.|Canceling since a higher priority waiting request for [^"\\\r\n]+ exists)$/;
const LOST = 'lost communication with the server';
const TIMEOUT = 'exceeded the maximum execution time';

const workflowPath = (run) => run.path?.split('@', 1)[0];

function ineligible(run, repo = run.repository?.full_name) {
  if (run.status !== 'completed') return 'The workflow run is not completed.';
  if (run.conclusion !== 'failure' && run.conclusion !== 'cancelled') {
    return 'The workflow run did not fail or get cancelled.';
  }
  if (!Number.isInteger(run.run_attempt) || run.run_attempt < 1 || run.run_attempt >= 3) {
    return 'The workflow attempt is outside the retry limit.';
  }
  if (!WORKFLOWS.includes(workflowPath(run))) return 'The workflow is outside the retry scope.';
  if (run.event !== 'push' && run.event !== 'pull_request') return 'The event is outside the retry scope.';
  if (!repo || run.head_repository?.full_name !== repo) return 'The head was outside this repository.';
  if (run.event === 'push' && run.head_branch !== 'main') {
    return 'The push was outside the main branch of this repository.';
  }
  return null;
}

export function classifyJob(job, annotations = []) {
  if (job.status !== 'completed') return { kind: 'real', reason: 'The job had not finished.' };
  const messages = annotations.map(({ message }) => message ?? '');
  if (messages.some((message) => STOPPED.test(message))) {
    return { kind: 'real', reason: 'GitHub recorded a deliberate cancellation.' };
  }
  if (!FAILED.includes(job.conclusion)) return { kind: 'ok', reason: 'The job did not fail.' };
  const result = classifyFailure(job, messages);
  if (result.kind !== 'infra' && GATE_NAMES.includes(job.name)) {
    return { kind: 'gate', reason: 'The job aggregates dependency results.' };
  }
  return result;
}

function classifyFailure(job, messages) {
  if (!Array.isArray(job.steps)) return { kind: 'real', reason: 'Job steps are unavailable.' };

  const lost = messages.some((message) => message.includes(LOST));
  if (job.conclusion === 'failure') {
    if (job.steps.some((step) => step.conclusion === 'failure')) {
      return { kind: 'real', reason: 'A job step failed.' };
    }
    return lost
      ? { kind: 'infra', reason: 'The runner lost communication.' }
      : { kind: 'real', reason: 'GitHub did not report runner loss.' };
  }

  const steps = [...job.steps].sort((a, b) => a.number - b.number);
  const stop = steps.findIndex((step) => step.status !== 'completed' ||
    (step.conclusion !== 'success' && step.conclusion !== 'skipped'));
  if (stop === -1) return { kind: 'real', reason: 'No stopping step was found.' };
  const stoppingStep = steps[stop];
  if (stoppingStep.conclusion === 'failure' ||
    (stoppingStep.status === 'completed' && stoppingStep.conclusion !== 'cancelled')) {
    return { kind: 'real', reason: 'The stopping step failed or ended without cancellation.' };
  }
  if (!steps.slice(0, stop + 1).every((step) => SETUP_STEPS.some((name) =>
    name.endsWith('@') ? step.name.startsWith(name) : step.name === name
  ))) {
    return { kind: 'real', reason: 'The job reached a step outside setup.' };
  }
  const laterStepRan = steps.slice(stop + 1).some((step) => {
    const finishedCleanup = (step.name === 'Complete job' || step.name.startsWith('Post ')) &&
      step.status === 'completed' && (step.conclusion === 'success' || step.conclusion === 'skipped');
    return !finishedCleanup && (step.started_at != null ||
      (step.conclusion !== null && step.conclusion !== 'skipped'));
  });
  if (laterStepRan) return { kind: 'real', reason: 'A later step started or recorded a conclusion.' };
  if (lost) return { kind: 'infra', reason: 'The runner lost communication during setup.' };

  const selfHosted = job.labels?.some((label) => label === 'self-hosted' || label.startsWith('kyora-')) ||
    job.runner_name?.startsWith('kyora-');
  if (selfHosted && messages.some((message) => message.includes(TIMEOUT))) {
    return { kind: 'infra', reason: 'The self-hosted runner timed out during setup.' };
  }
  return { kind: 'real', reason: 'GitHub did not report a self-hosted setup timeout or runner loss.' };
}

export function decide({ run, jobs, annotationsById, newerRunExists }) {
  const infraJobs = [];
  const skip = (reason) => ({ rerun: false, reason, infraJobs });
  const reason = ineligible(run);
  if (reason) return skip(reason);
  if (newerRunExists) return skip('A newer run for this branch exists.');

  let blocked;
  for (const job of jobs) {
    const result = classifyJob(job, annotationsById[job.id]);
    if (result.kind === 'real') blocked ??= `Job ${job.id}: ${result.reason}`;
    if (result.kind === 'infra') infraJobs.push(job);
  }
  if (blocked) return skip(blocked);
  if (!infraJobs.length) return skip('No job had a qualifying infrastructure failure.');
  return { rerun: true, reason: `${infraJobs.length} jobs had qualifying infrastructure failures.`, infraJobs };
}

function isNewer(run, candidate) {
  return candidate.id !== run.id && candidate.head_branch === run.head_branch &&
    candidate.head_repository?.full_name === run.head_repository?.full_name &&
    (candidate.run_number > run.run_number || candidate.created_at > run.created_at);
}

function gitHub(token) {
  return async (path, method = 'GET') => {
    const response = await fetch(`https://api.github.com${path}`, {
      method,
      headers: {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${token}`,
        'X-GitHub-Api-Version': '2022-11-28'
      },
      redirect: 'error',
      signal: AbortSignal.timeout(10_000)
    });
    if (!response.ok) throw new Error(`GitHub returned HTTP ${response.status} for ${method} ${path.split('?')[0]}.`);
    return response;
  };
}

async function pages(api, path, key) {
  const items = [];
  let page = 1;
  while (true) {
    const response = await api(`${path}?per_page=100&page=${page}`);
    const body = await response.json();
    const list = key ? body[key] : body;
    if (!Array.isArray(list)) throw new Error(`GitHub returned an invalid list for ${path}.`);
    items.push(...list);
    if (!response.headers.get('link')?.includes('rel="next"')) return items;
    page += 1;
  }
}

async function retry(api, repo, id) {
  const root = `/repos/${repo}`;
  const path = `${root}/actions/runs/${id}`;
  const run = await (await api(path)).json();
  const reason = ineligible(run, repo);
  if (reason) return `Not re-run: ${reason}`;

  const jobs = await pages(api, `${path}/attempts/${run.run_attempt}/jobs`, 'jobs');
  const annotationsById = Object.fromEntries(await Promise.all(
    jobs.filter((job) => FAILED.includes(job.conclusion)).map(async ({ id }) => {
      if (!Number.isSafeInteger(id) || id < 1) throw new Error('GitHub returned an invalid job ID.');
      return [id, await pages(api, `${root}/check-runs/${id}/annotations`)];
    })
  ));
  if (!run.head_branch || !run.head_sha) throw new Error('GitHub returned an incomplete workflow run.');
  const query = new URLSearchParams({ branch: run.head_branch, per_page: '100' });
  const file = workflowPath(run).split('/').at(-1);
  const hasNewerRun = async () => {
    const { workflow_runs: recent } = await (await api(`${root}/actions/workflows/${file}/runs?${query}`)).json();
    return recent.some((other) => isNewer(run, other));
  };
  const result = decide({ run, jobs, annotationsById, newerRunExists: await hasNewerRun() });
  if (!result.rerun) return `Not re-run: ${result.reason}`;

  const live = await (await api(path)).json();
  if (live.run_attempt !== run.run_attempt || live.conclusion !== run.conclusion ||
    live.head_sha !== run.head_sha || live.head_branch !== run.head_branch ||
    live.event !== run.event || workflowPath(live) !== workflowPath(run) || ineligible(live, repo)) {
    return 'Not re-run: The workflow run changed while checking the failed jobs.';
  }
  if (await hasNewerRun()) return 'Not re-run: A newer run for this branch exists.';
  await api(`${path}/rerun-failed-jobs`, 'POST');
  return `Requested a re-run of ${repo} run ${id} after attempt ${run.run_attempt}. ${result.reason}`;
}

export async function main() {
  const { GITHUB_TOKEN, REPO, RUN_ID, GITHUB_STEP_SUMMARY } = process.env;
  let summary;
  try {
    if (!GITHUB_TOKEN || !/^[\w.-]+\/[\w.-]+$/.test(REPO ?? '') || !/^[1-9]\d*$/.test(RUN_ID ?? '') || !GITHUB_STEP_SUMMARY) {
      throw new Error('Required GitHub Actions environment variables are missing or invalid.');
    }
    summary = await retry(gitHub(GITHUB_TOKEN), REPO, RUN_ID);
  } catch (error) {
    process.exitCode = 1;
    summary = `No re-run confirmed: ${error.message}`;
  }
  const line = summary.replace(/[\r\n]+/g, ' ');
  if (GITHUB_STEP_SUMMARY) appendFileSync(GITHUB_STEP_SUMMARY, `${line}\n`);
  else console.error(line);
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
