import { afterAll, beforeEach, describe, expect, test } from 'bun:test';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { supersedingRun } from './ci-superseded.mjs';

const env = {
  GH_TOKEN: 'token',
  GITHUB_REPOSITORY: 'openooxml/betteroffice',
  GITHUB_RUN_NUMBER: '10',
  GITHUB_WORKFLOW_REF: 'openooxml/betteroffice/.github/workflows/ci.yml@refs/heads/main',
};
const run = (run_number: number, status: string, conclusion: string | null = null) =>
  ({ run_number, status, conclusion, head_sha: `sha${run_number}`, html_url: `https://github.com/runs/${run_number}` });
const answer = (...workflow_runs: object[]) => (async () => Response.json({ workflow_runs })) as unknown as typeof fetch;

describe('looking for a newer commit on main', () => {
  test('a later run that is waiting, running or finished supersedes this one', async () => {
    for (const later of [run(12, 'pending'), run(12, 'queued'), run(12, 'in_progress'), run(12, 'completed', 'success'), run(12, 'completed', 'failure')]) {
      expect((await supersedingRun(env, answer(later, run(10, 'in_progress'))))?.head_sha, `${later.status} ${later.conclusion}`).toBe('sha12');
    }
  });

  test('the newest run is not superseded, whatever earlier runs do', async () => {
    expect(await supersedingRun(env, answer(run(10, 'in_progress'), run(9, 'in_progress'), run(8, 'pending')))).toBeUndefined();
  });

  test('a later run that tested nothing does not count', async () => {
    for (const conclusion of ['cancelled', 'skipped', 'startup_failure', 'action_required', 'stale', 'timed_out']) {
      expect(await supersedingRun(env, answer(run(11, 'completed', conclusion), run(10, 'in_progress'))), conclusion).toBeUndefined();
    }
  });

  test('it asks for push runs of its own workflow on main', async () => {
    const asked: string[] = [];
    const record = (async (url: string) => (asked.push(url), Response.json({ workflow_runs: [] }))) as unknown as typeof fetch;
    await supersedingRun({ ...env, GITHUB_WORKFLOW_REF: 'o/r/.github/workflows/native-packages.yml@refs/heads/main' }, record);
    expect(asked).toEqual([
      'https://api.github.com/repos/openooxml/betteroffice/actions/workflows/native-packages.yml/runs?branch=main&event=push&per_page=30',
    ]);
  });
});

describe('the command', () => {
  const directory = mkdtempSync(join(tmpdir(), 'ci-superseded-'));
  const output = join(directory, 'output');
  let status = 200;
  let runs: object[] = [];
  const server = Bun.serve({ port: 0, fetch: () => Response.json({ workflow_runs: runs }, { status }) });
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
    runs = [run(11, 'pending'), run(10, 'in_progress')];
    const { code, text, output: written } = await command();
    expect({ code, written }).toEqual({ code: 0, written: 'superseded=true\n' });
    expect(text).toContain('Not tested: sha11 is newer on main');
  });

  test('leaves the output empty for the newest commit and whenever it cannot tell', async () => {
    runs = [run(10, 'in_progress')];
    expect(await command()).toMatchObject({ code: 0, output: '' });
    runs = [run(11, 'pending'), run(10, 'in_progress')];
    status = 503;
    expect(await command()).toMatchObject({ code: 0, output: '', text: expect.stringContaining('every job runs: GitHub answered 503') });
    status = 200;
    expect(await command({ GITHUB_RUN_NUMBER: '' })).toMatchObject({ code: 0, output: '' });
    expect(await command({ GITHUB_API_URL: 'http://127.0.0.1:1' })).toMatchObject({ code: 0, output: '' });
  });
});
