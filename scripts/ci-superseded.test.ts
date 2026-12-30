import { afterAll, beforeEach, describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { supersedingRun } from './ci-superseded.mjs';

const env = {
  GH_TOKEN: 'token',
  GITHUB_REPOSITORY: 'openooxml/betteroffice',
  GITHUB_SHA: 'sha10',
  GITHUB_WORKFLOW_REF: 'openooxml/betteroffice/.github/workflows/ci.yml@refs/heads/main',
};
const run = (run_number: number, status: string, conclusion: string | null = null) =>
  ({ run_number, status, conclusion, head_sha: `sha${run_number}`, html_url: `https://github.com/runs/${run_number}` });
// What GitHub answers when main has these commits after sha10 and these runs, newest first.
const compared = (later: string[], status = later.length ? 'ahead' : 'identical') => ({ status, commits: later.map((sha) => ({ sha })) });
const github = (comparison: object, ...workflow_runs: object[]) =>
  (async (url: string) => Response.json(url.includes('/compare/') ? comparison : { workflow_runs })) as unknown as typeof fetch;

describe('looking for a newer commit on main', () => {
  test('a later run that is waiting, running or finished supersedes this one', async () => {
    for (const later of [run(12, 'pending'), run(12, 'queued'), run(12, 'in_progress'), run(12, 'completed', 'success'), run(12, 'completed', 'failure')]) {
      expect((await supersedingRun(env, github(compared(['sha12']), later, run(10, 'in_progress'))))?.head_sha, `${later.status} ${later.conclusion}`).toBe('sha12');
    }
  });

  test('the newest run is not superseded, whatever earlier runs do', async () => {
    expect(await supersedingRun(env, github(compared([]), run(10, 'in_progress'), run(9, 'in_progress'), run(8, 'pending')))).toBeUndefined();
  });

  test('the history decides, not the order in which GitHub created or numbered the runs', async () => {
    const older = { ...run(11, 'pending'), head_sha: 'sha9' };
    expect(await supersedingRun(env, github(compared([]), older, run(10, 'in_progress')))).toBeUndefined();
    const later = { ...run(9, 'pending'), head_sha: 'sha11' };
    expect((await supersedingRun(env, github(compared(['sha11']), run(10, 'in_progress'), later)))?.head_sha).toBe('sha11');
  });

  test('a commit that is no longer on main, and a later commit without a run of this workflow, supersede nothing', async () => {
    expect(await supersedingRun(env, github(compared(['sha12'], 'diverged'), run(12, 'pending')))).toBeUndefined();
    expect(await supersedingRun(env, github(compared(['sha11', 'sha12']), run(10, 'in_progress')))).toBeUndefined();
  });

  test('a later run that tested nothing does not count', async () => {
    for (const conclusion of ['cancelled', 'skipped', 'startup_failure', 'action_required', 'stale', 'timed_out']) {
      expect(await supersedingRun(env, github(compared(['sha11']), run(11, 'completed', conclusion), run(10, 'in_progress'))), conclusion).toBeUndefined();
    }
  });

  test('it asks for push runs of its own workflow on main', async () => {
    const asked: string[] = [];
    const record = (async (url: string) => (asked.push(url), Response.json({ ...compared(['sha11']), workflow_runs: [] }))) as unknown as typeof fetch;
    await supersedingRun({ ...env, GITHUB_WORKFLOW_REF: 'o/r/.github/workflows/native-packages.yml@refs/heads/main' }, record);
    expect(asked).toEqual([
      'https://api.github.com/repos/openooxml/betteroffice/compare/sha10...main?per_page=100',
      'https://api.github.com/repos/openooxml/betteroffice/actions/workflows/native-packages.yml/runs?branch=main&event=push&per_page=30',
    ]);
  });
});

describe('the command', () => {
  const directory = mkdtempSync(join(tmpdir(), 'ci-superseded-'));
  const output = join(directory, 'output');
  let status = 200;
  let later: string[] = [];
  const server = Bun.serve({
    port: 0,
    fetch: ({ url }) =>
      Response.json(url.includes('/compare/') ? compared(later) : { workflow_runs: [run(11, 'pending'), run(10, 'in_progress')] }, { status }),
  });
  afterAll(() => {
    server.stop(true);
    rmSync(directory, { recursive: true, force: true });
  });
  beforeEach(() => {
    status = 200;
    writeFileSync(output, '');
  });
  const command = async (extra: Record<string, string> = {}) => {
    const child = Bun.spawn(['node', new URL('ci-superseded.mjs', import.meta.url).pathname], {
      env: { PATH: process.env.PATH!, ...env, GITHUB_API_URL: server.url.origin, GITHUB_OUTPUT: output, ...extra },
      stdout: 'pipe',
    });
    const text = await new Response(child.stdout).text();
    return { code: await child.exited, text, output: readFileSync(output, 'utf8') };
  };

  test('says so when a newer commit is tested instead', async () => {
    later = ['sha11'];
    const { code, text, output: written } = await command();
    expect({ code, written }).toEqual({ code: 0, written: 'superseded=true\n' });
    expect(text).toContain('Skipped: sha11 is newer on main');
  });

  test('leaves the output empty for the newest commit and whenever it cannot tell', async () => {
    later = [];
    expect(await command()).toMatchObject({ code: 0, output: '' });
    later = ['sha11'];
    status = 503;
    expect(await command()).toMatchObject({ code: 0, output: '', text: expect.stringContaining('every job runs: GitHub answered 503') });
    status = 200;
    expect(await command({ GITHUB_SHA: '' })).toMatchObject({ code: 0, output: '' });
    expect(await command({ GITHUB_API_URL: 'http://127.0.0.1:1' })).toMatchObject({ code: 0, output: '' });
  });
});
