import { appendFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

/**
 * A push run of the same workflow for a later commit on main, which contains this one. Only the history says which commit
 * is later: GitHub may number the runs of two quick merges the other way round. A cancelled run does not count.
 */
export async function supersedingRun(env, fetchImpl = fetch) {
  const workflow = /\/\.github\/workflows\/([\w.-]+)@/.exec(env.GITHUB_WORKFLOW_REF ?? '')?.[1];
  if (!workflow || !env.GITHUB_SHA) throw new Error('this is not a workflow run');
  const api = async (path) => {
    const response = await fetchImpl(`${env.GITHUB_API_URL ?? 'https://api.github.com'}/repos/${env.GITHUB_REPOSITORY}/${path}`, {
      headers: {
        Accept: 'application/vnd.github+json',
        Authorization: `Bearer ${env.GH_TOKEN}`,
        'X-GitHub-Api-Version': '2022-11-28'
      },
      signal: AbortSignal.timeout(20_000)
    });
    if (!response.ok) throw new Error(`GitHub answered ${response.status} for ${path}`);
    return response.json();
  };
  const { status, commits } = await api(`compare/${env.GITHUB_SHA}...main?per_page=100`);
  if (status !== 'ahead') return;
  const later = new Set(commits.map(({ sha }) => sha));
  const { workflow_runs: runs } = await api(`actions/workflows/${workflow}/runs?branch=main&event=push&per_page=30`);
  return runs.find(
    (run) => later.has(run.head_sha) && (run.status !== 'completed' || ['success', 'failure'].includes(run.conclusion))
  );
}

// Never fails the job: without a clear answer the output stays empty and every job runs.
if (process.argv[1] === fileURLToPath(import.meta.url)) {
  try {
    const newer = await supersedingRun(process.env);
    if (newer) {
      appendFileSync(process.env.GITHUB_OUTPUT, 'superseded=true\n');
      console.log(`::notice::Skipped: ${newer.head_sha} is newer on main and contains this commit (${newer.html_url}).`);
    } else {
      console.log('No later commit on main has a run, so every job runs.');
    }
  } catch (error) {
    console.log(`::warning::could not look for a newer commit, so every job runs: ${error.message}`);
  }
}
