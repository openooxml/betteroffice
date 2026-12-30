import { appendFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

/**
 * A later push run of the same workflow on main. Its commit contains this one, so testing it covers both.
 * A run that was cancelled or never started tests nothing and does not count.
 */
export async function supersedingRun(env, fetchImpl = fetch) {
  const workflow = /\/\.github\/workflows\/([\w.-]+)@/.exec(env.GITHUB_WORKFLOW_REF ?? '')?.[1];
  const number = Number(env.GITHUB_RUN_NUMBER);
  if (!workflow || !Number.isSafeInteger(number) || number < 1) throw new Error('this is not a workflow run');
  const path = `/repos/${env.GITHUB_REPOSITORY}/actions/workflows/${workflow}/runs?branch=main&event=push&per_page=30`;
  const response = await fetchImpl(`${env.GITHUB_API_URL ?? 'https://api.github.com'}${path}`, {
    headers: {
      Accept: 'application/vnd.github+json',
      Authorization: `Bearer ${env.GH_TOKEN}`,
      'X-GitHub-Api-Version': '2022-11-28'
    },
    signal: AbortSignal.timeout(20_000)
  });
  if (!response.ok) throw new Error(`GitHub answered ${response.status} for ${path}`);
  const { workflow_runs: runs } = await response.json();
  return runs.find(
    (run) => run.run_number > number && (run.status !== 'completed' || ['success', 'failure'].includes(run.conclusion))
  );
}

// Never fails the job: without a clear answer the output stays empty and every job runs.
if (process.argv[1] === fileURLToPath(import.meta.url)) {
  try {
    const newer = await supersedingRun(process.env);
    if (newer) {
      appendFileSync(process.env.GITHUB_OUTPUT, 'superseded=true\n');
      console.log(`::notice::Not tested: ${newer.head_sha} is newer on main and is tested instead (${newer.html_url}).`);
    } else {
      console.log('This is the newest commit on main, so every job runs.');
    }
  } catch (error) {
    console.log(`::warning::could not look for a newer commit, so every job runs: ${error.message}`);
  }
}
