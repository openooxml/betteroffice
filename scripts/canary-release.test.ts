import { describe, expect, test } from 'bun:test';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { busyReleaseRuns, canaryChangesetCounter, canaryDecision, canarySet, checkAgentPins, checkNativeContext, checkNativePins, checkNativeUpload, checkNativeVersion, checkPublish, checkPublishable, commitBlocker, keepDependencyRanges, nativePublishOrder, pinToCanaries, publishCanaries, publishTarballs, snapshotCanarySet } from './canary-release.mjs';
import { NATIVE_PACKAGES } from './native-bindings.mjs';
import { workspaceEntries } from './published-packages.mjs';

const release = Bun.YAML.parse(
  readFileSync(fileURLToPath(new URL('../.github/workflows/release.yml', import.meta.url)), 'utf8')
) as any;
const canary = release.jobs.canary;
const publisher = release.jobs['canary-publish'];
const nativePublisher = Bun.YAML.parse(
  readFileSync(new URL('../.github/workflows/publish-native.yml', import.meta.url), 'utf8')
) as any;
const step = (name: string) => canary.steps.find((candidate: any) => candidate.name === name);
const runs = () => canary.steps.map((candidate: any) => candidate.run ?? '').join('\n');

function entry(name: string, version: string, extra: Record<string, unknown> = {}) {
  return { directory: `/repo/${name}`, manifest: { name, version, ...extra } };
}

describe('canary workflow', () => {
  test('runs daily only when CANARY_RELEASE opts in, or on a dispatch that asks for it, from main', () => {
    expect(release.on.schedule).toEqual([{ cron: '17 3 * * *' }]);
    expect(release.on.workflow_dispatch.inputs.canary).toEqual({
      description: 'Build an npm canary from this main commit once its CI passed, instead of releasing.',
      type: 'boolean',
      default: false
    });
    expect(release.on.workflow_dispatch.inputs.dry_run.default).toBe(true);
    expect(canary.if).toBe([
      "github.repository == 'openooxml/betteroffice' && github.ref == 'refs/heads/main' &&",
      "((github.event_name == 'schedule' && vars.CANARY_RELEASE == 'true') ||",
      "(github.event_name == 'workflow_dispatch' && inputs.canary == true))"
    ].join(' '));
    expect(canary.env.DRY_RUN).toBe(
      "${{ github.event_name == 'workflow_dispatch' && (inputs.dry_run != false || inputs.rehearse == true) }}"
    );
  });

  test('never shares a concurrency slot with, or starts, the stable release', () => {
    expect(release.concurrency.group).toStartWith(
      "${{ (github.event_name == 'schedule' || inputs.canary == true) && format('release-canary-{0}', github.run_id) || "
    );
    for (const id of ['plan', 'release']) {
      expect(release.jobs[id].if, id).toContain("github.event_name != 'schedule' && inputs.canary != true");
    }
    expect(canary.needs).toBeUndefined();
    for (const [id, job] of Object.entries<any>(release.jobs)) {
      if (id !== 'canary-publish') expect([job.needs ?? []].flat(), id).not.toContain('canary');
      if (!id.startsWith('canary')) expect([job.needs ?? []].flat(), id).not.toContain('canary-publish');
    }
  });

  test('uses the shared main, CI and release gates before starting or publishing a canary', () => {
    expect(step("Check that this commit is main's head and its CI passed").run).toContain('canary-release.mjs check-commit');
    expect(step('Check that no release is running').run).toContain('canary-release.mjs check-idle');
    expect(step('Check again that no release is running').run).toContain('canary-release.mjs check-idle');
    const gates = publisher.steps.filter((candidate: any) => candidate.run?.includes('canary-release.mjs check-publish'));
    expect(gates.map((candidate: any) => candidate.id)).toEqual(['gate', 'final-gate']);
    expect(gates[1].if).toContain("steps.native.outcome == 'success'");
  });

  test('builds with the repository Rust toolchain and saves the cache on main', () => {
    expect(canary.steps.find((candidate: any) => candidate.uses === './.github/actions/rust-toolchain')).toEqual({
      uses: './.github/actions/rust-toolchain',
      if: "steps.published.outputs.build == 'true'",
      with: { targets: 'wasm32-unknown-unknown' }
    });
    expect(canary.steps.find((candidate: any) => candidate.uses === 'Swatinem/rust-cache@v2')).toEqual({
      uses: 'Swatinem/rust-cache@v2',
      if: "steps.published.outputs.build == 'true'",
      with: { 'save-if': "${{ github.ref == 'refs/heads/main' }}" }
    });
  });

  test('builds with read access only and publishes from a job that holds the OIDC token and no secret', () => {
    expect(canary.permissions).toEqual({ contents: 'read', actions: 'read' });
    expect(publisher.permissions).toEqual({ contents: 'read', actions: 'write', 'id-token': 'write' });
    expect(publisher.needs).toBe('canary');
    expect(publisher.if).toBe("needs.canary.outputs.publish == 'true' && (github.event_name != 'schedule' || vars.CANARY_RELEASE == 'true')");
    for (const job of [canary, publisher]) {
      const source = JSON.stringify(job);
      expect(source).not.toContain('secrets.');
      expect(source).not.toContain('NODE_AUTH_TOKEN');
      expect(source).not.toContain('registry-url');
      const checkout = job.steps.find((candidate: any) => candidate.uses?.startsWith('actions/checkout@'));
      expect(checkout.with).toEqual({ 'persist-credentials': false });
    }
  });

  test('dispatches and waits for all three native publishers before publishing the other tarballs', () => {
    expect(publisher.steps[0].uses).toBe('actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1');
    expect(publisher.steps[1].uses).toBe('actions/setup-node@949feb2413d6458794dcd2491c4babbbce0c15c1');
    expect(publisher.steps[2].with.name).toBe('npm-canary');
    const dispatch = publisher.steps.find((candidate: any) => candidate.id === 'native');
    expect(publisher['timeout-minutes']).toBe(140);
    expect(dispatch.run.trim()).toBe([
      'CANARY_VERSIONS=$(node scripts/canary-release.mjs native-versions "$RUNNER_TEMP/canary")',
      'export CANARY_VERSIONS',
      "bash scripts/dispatch-publishers.sh publish-native.yml 110 '@betteroffice/%s-native' docx xlsx pptx"
    ].join('\n'));
    expect(dispatch.env.SHA).toBe('${{ github.sha }}');
    expect(dispatch.env.DRY_RUN).toBe('${{ needs.canary.outputs.dry_run }}');
    const dispatcher = readFileSync(new URL('./dispatch-publishers.sh', import.meta.url), 'utf8');
    expect(dispatcher).toContain('inputs[canary_version]');
    const post = dispatcher.indexOf('gh api --method POST');
    const collect = dispatcher.indexOf('runs+=("$run:$label")');
    const watch = dispatcher.indexOf('timeout "${minutes}m" gh run watch "$run" --exit-status');
    expect(post).toBeGreaterThan(-1);
    expect(collect).toBeGreaterThan(post);
    expect(watch).toBeGreaterThan(collect);
    expect(dispatcher.slice(collect, watch)).toMatch(/\ndone\n[\s\S]*for entry in "\$\{runs\[@\]\}"; do/);
    expect(dispatcher).toContain('if [ "$result" -ne 0 ] && [ "$status" -eq 0 ]; then\n      status=1\n      cancel_canaries');
    expect(dispatcher).toContain('gh run cancel "$run"');
    expect(dispatcher).toContain('$label timed out after $minutes minutes');
    const upload = publisher.steps.find((candidate: any) => candidate.name === 'Publish the canary');
    expect(publisher.steps.indexOf(dispatch)).toBeLessThan(publisher.steps.indexOf(upload));
    expect(upload.if).toContain("steps.native.outcome == 'success'");
    expect(upload.if).toContain("steps.final-gate.outputs.go == 'true'");
    expect(upload.if).toContain("needs.canary.outputs.dry_run != 'true'");
    expect(upload.env.SHA).toBe('${{ github.sha }}');
    expect(upload.run).toContain('node scripts/canary-release.mjs publish "$RUNNER_TEMP/canary" "$SHA"');
    expect(canary.outputs.publish).toBe('${{ steps.still-idle.outputs.idle }}');
  });

  test('validates canary dispatch inputs and forwards the dry run without an npm upload', () => {
    const dispatcher = readFileSync(new URL('./dispatch-publishers.sh', import.meta.url), 'utf8');
    expect(dispatcher).toContain('if [ -n "${CANARY_VERSIONS:-}" ]; then');
    expect(dispatcher).toContain('jq -er --arg binding "$binding"');
    expect(dispatcher).toContain('-canary\\\\.[0-9]{14}$');
    expect(dispatcher).toContain('<<< "$CANARY_VERSIONS"); then\n      echo "::error::Missing or invalid canary version for $label."\n      status=1\n      break');
    expect(dispatcher).toContain('if [ "${DRY_RUN:-}" != true ] && [ "${DRY_RUN:-}" != false ]; then\n      echo "::error::DRY_RUN must be true or false for a canary."\n      status=1\n      break');
    expect(dispatcher).toContain('inputs=(-F "inputs[dry_run]=$DRY_RUN" -f "inputs[canary_version]=$version"');
    expect(dispatcher).toContain('inputs[canary_parent]=$GITHUB_RUN_ID/$GITHUB_RUN_ATTEMPT');
    expect(dispatcher).toContain('"${inputs[@]}" --jq');
    expect(canary.outputs.dry_run).toBe('${{ steps.still-idle.outputs.dry_run }}');
    expect(step('Check again that no release is running').run).toContain('echo "dry_run=$DRY_RUN" >> "$GITHUB_OUTPUT"');
    expect(publisher.steps.find((candidate: any) => candidate.id === 'native').env.DRY_RUN).toBe('${{ needs.canary.outputs.dry_run }}');
    for (const candidate of publisher.steps.filter((candidate: any) => candidate.run?.includes('canary-release.mjs publish '))) {
      expect(candidate.if).toContain("needs.canary.outputs.dry_run != 'true'");
    }
  });

  test('passes the native plan to the final gate so a refusal fails the job', () => {
    const gate = publisher.steps.find((candidate: any) => candidate.id === 'final-gate');
    expect(gate.if).toBe("steps.native.outcome == 'success' && needs.canary.outputs.dry_run != 'true'");
    expect(gate.run).toBe('node scripts/canary-release.mjs check-publish "$SHA" "$RUN_ID" "$RUNNER_TEMP/canary"');
    expect(gate['continue-on-error']).toBeUndefined();
    expect(publisher.steps.find((candidate: any) => candidate.name === 'Publish the canary').env.GH_TOKEN).toBe('${{ github.token }}');
  });

  test('writes nothing to the repository and never runs Changesets publishing', () => {
    for (const job of [canary, publisher]) {
      for (const candidate of job.steps) {
        expect(candidate.uses ?? '').not.toMatch(/^changesets\/action@/);
      }
    }
    expect(runs()).not.toMatch(/\bgit\s+(?:push|commit|tag)\b|\bgh\s+(?:pr|release|workflow)\b|\bchangeset\s+publish\b|\bnpm\s+(?:publish|dist-tag)\b|canary-release\.mjs publish\b/);
  });

  test('builds this run\'s commit only once its CI passed, and publishes only outside a dry run', () => {
    const check = step("Check that this commit is main's head and its CI passed");
    expect(check.env.SHA).toBe('${{ github.sha }}');
    expect(step('Check that no release is running').if).toBe("steps.commit.outputs.green == 'true'");
    expect(step('Check again that no release is running').if).toBe(
      "steps.published.outputs.build == 'true'"
    );
    expect(step('Install the canary tarballs in an empty project').if).toBe("steps.published.outputs.build == 'true'");
    expect(step('Upload the canary tarballs').if).toBe("steps.published.outputs.build == 'true'");
  });
});

describe('native canary workflow', () => {
  const steps = nativePublisher.jobs.publish.steps;
  const stableOnly = "inputs.canary_version == '' && ";
  const canaryOnly = "inputs.canary_version != ''";

  test('preserves the stable steps, commands and effective conditions with an empty version', () => {
    expect(nativePublisher.on.workflow_dispatch.inputs.canary_version).toMatchObject({ type: 'string', default: '' });
    expect(nativePublisher['run-name']).toBe(
      "${{ inputs.canary_version != '' && format('Publish native canary @betteroffice/{0}-native @ {1} (release {2}, {3})', inputs.binding, inputs.sha, inputs.canary_parent, inputs.canary_version) || format('Publish native package @betteroffice/{0}-native @ {1}', inputs.binding, inputs.sha) }}"
    );
    expect(steps.filter((candidate: any) => !candidate.if?.startsWith(canaryOnly)).map((candidate: any) => [
      candidate.name ?? candidate.uses.split('@')[0],
      candidate.run,
      candidate.if?.replace(stableOnly, '')
    ])).toEqual([
      ['actions/checkout', undefined, undefined],
      ['oven-sh/setup-bun', undefined, undefined],
      ['actions/setup-node', undefined, undefined],
      ['Install dependencies', 'bun install --frozen-lockfile', undefined],
      ['actions/download-artifact', undefined, undefined],
      ['actions/download-artifact', undefined, undefined],
      ['Assemble packages', 'bunx napi artifacts --cwd bindings/${{ inputs.binding }}-native', undefined],
      ['Build the font packages', "bun run --filter '@betteroffice/fonts-latin' --filter '@betteroffice/fonts-intl' --filter '@betteroffice/fonts-cjk' build\n(cd packages/fonts && bunx tsup)\n", undefined],
      ['Build the JS entries', 'bun run --cwd bindings/${{ inputs.binding }}-native --if-present build:js', undefined],
      ['Refuse an npm token', 'if [ -n "$TOKEN" ]; then\n  echo "::error::NPM_TOKEN is set. This workflow publishes through Trusted Publishing only."\n  exit 1\nfi\n', undefined],
      ['Pin workspace dependencies', 'bun scripts/rewrite-workspace-deps.ts', undefined],
      ['Make the root publishable', 'npm pkg delete private', undefined],
      ['Check root contents', 'npm pack --dry-run --json | jq -e --slurpfile manifest package.json \'(["index.js", "index.d.ts"] + [$manifest[0].exports // {} | .. | strings | ltrimstr("./")]) - [.[0].files[].path] == []\'', undefined],
      ['Check the license in every tarball', 'node scripts/check-packed-license.mjs bindings/${{ inputs.binding }}-native', undefined],
      ['Validate packages', 'bunx napi pre-publish --cwd bindings/${{ inputs.binding }}-native --tag-style npm --dry-run --no-gh-release', 'inputs.dry_run'],
      ['Note the npm fallback token', 'if [ "$FALLBACK" = true ]; then echo "npm fallback token present: publishing may use it"; fi\n', '${{ !inputs.dry_run }}'],
      ['Publish packages', 'npm publish --access public', '${{ !inputs.dry_run }}']
    ]);
  });

  test('guards every added step and uploads only outside a dry run', () => {
    const added = steps.filter((candidate: any) => candidate.if?.startsWith(canaryOnly));
    expect(added.map((candidate: any) => candidate.name)).toEqual([
      'Pack and install-check the native canary', 'Publish the native canary'
    ]);
    expect(added[0].run).toContain('canary-release.mjs pack-native');
    expect(added[1].if).toBe(`${canaryOnly} && !inputs.dry_run`);
    expect(added[1].run).toContain('canary-release.mjs publish-native');
    for (const candidate of added) {
      expect(candidate.env.NODE_AUTH_TOKEN).toBe('');
      expect(candidate.env.CANARY_PARENT).toBe('${{ inputs.canary_parent }}');
      expect(JSON.stringify(candidate.env)).not.toContain('secrets.');
    }
  });
});

describe('canary release gates', () => {
  const sha = 'a'.repeat(40);
  const moved = 'b'.repeat(40);
  const env = { GITHUB_REF: 'refs/heads/main', GITHUB_SHA: sha, GITHUB_RUN_ID: '99' };
  const canaryEnv = { ...env, GITHUB_ACTOR: 'github-actions[bot]', BINDING: 'docx', CANARY_PARENT: '98/1' };
  const parent = { id: 98, run_attempt: 1, head_sha: sha, head_branch: 'main', event: 'schedule' };
  const ownRun = { id: 99 };
  const nativeRun = { id: 100 };
  const nativeDispatch = { ...nativeRun, head_sha: sha, head_branch: 'main', event: 'workflow_dispatch', actor: { login: 'github-actions[bot]' } };
  const sibling = {
    ...nativeDispatch,
    display_title: `Publish native canary @betteroffice/xlsx-native @ ${sha} (release 98/1, 0.7.0-canary.20261205031700)`
  };
  const dispatchJob = { name: 'Publish the canary', status: 'in_progress', steps: [{ name: 'Dispatch native canaries', status: 'in_progress' }] };

  function github({ head = sha, ci = 'success', releaseRuns = [parent], nativeRuns = [ownRun], jobs = [dispatchJob], newer = [] }: {
    head?: string;
    ci?: string | null;
    releaseRuns?: typeof parent[];
    nativeRuns?: ({ id: number } & Partial<typeof sibling>)[];
    jobs?: typeof dispatchJob[];
    newer?: { id: number }[];
  } = {}) {
    return (path: string, paginated = false) => {
      if (path === 'commits/main') return { sha: head };
      if (path === `actions/workflows/ci.yml/runs?head_sha=${sha}&branch=main&event=push&per_page=1`) {
        return { workflow_runs: [{ conclusion: ci }] };
      }
      if (path === 'actions/runs/98/jobs?per_page=100') return { jobs };
      if (path === 'actions/workflows/release.yml/runs?per_page=100') return { workflow_runs: newer };
      expect(paginated).toBe(true);
      if (path === 'actions/workflows/release.yml/runs?status=in_progress&per_page=100') return [{ workflow_runs: releaseRuns }];
      if (path === 'actions/workflows/publish-native.yml/runs?status=queued&per_page=100') return [{ workflow_runs: nativeRuns }];
      expect(path).toMatch(/^actions\/workflows\/(release|publish-native)\.yml\/runs\?status=(queued|in_progress|waiting|pending|requested)&per_page=100$/);
      return [{ workflow_runs: [] }];
    };
  }

  const runGit = (args: string[]) => {
    expect(args).toEqual(['rev-parse', 'HEAD']);
    return `${sha}\n`;
  };

  test('checks the full SHA, main head and the latest push CI on that commit', () => {
    expect(() => commitBlocker('abc', github())).toThrow('A full commit SHA is required');
    expect(commitBlocker(sha, github({ head: moved }))).toContain('main has moved on');
    expect(commitBlocker(sha, github({ ci: 'failure' }))).toContain('failure');
    expect(commitBlocker(sha, github({ ci: null }))).toContain('not finished');
    expect(commitBlocker(sha, github())).toBeUndefined();
  });

  test('counts both workflows across statuses and pages, deduplicating by run ID', () => {
    const calls: string[] = [];
    const api = github({ nativeRuns: [ownRun, nativeRun] });
    expect(busyReleaseRuns((path: string, paginated: boolean) => {
      calls.push(path);
      if (path.includes('publish-native.yml') && path.includes('status=waiting')) {
        expect(paginated).toBe(true);
        return [{ workflow_runs: [nativeRun] }, { workflow_runs: [{ id: 101 }] }];
      }
      return api(path, paginated);
    }).map(({ id }) => id).sort()).toEqual([98, 99, 100, 101].sort());
    expect(calls).toHaveLength(10);
  });

  test('permits only this native run and a parent dispatch waiting on the same main commit', () => {
    expect(checkNativeContext(sha, env, runGit, github())).toBe(parent.id);
    expect(checkNativeContext(sha, env, runGit, github({ releaseRuns: [] }))).toBeUndefined();
    expect(() => checkNativeContext(sha, env, runGit, github({ nativeRuns: [ownRun, nativeRun] }))).toThrow('native publish');
    expect(() => checkNativeContext(sha, env, runGit, github({ jobs: [] }))).toThrow('A release run is in progress');
    expect(() => checkNativeContext(sha, env, runGit, github({ releaseRuns: [{ ...parent, event: 'push' }] }))).toThrow('A release run is in progress');
    expect(() => checkNativeContext(sha, env, runGit, github({ releaseRuns: [parent, { ...parent, id: 97 }] }))).toThrow('A release run is in progress');
    expect(() => checkNativeContext(sha, { ...env, GITHUB_REF: 'refs/heads/other' }, runGit, github())).toThrow('on main');
    expect(() => checkNativeContext(sha, { ...env, GITHUB_SHA: moved }, runGit, github())).toThrow('on main');
    expect(() => checkNativeContext(sha, env, () => moved, github())).toThrow('on main');
    expect(() => checkNativeContext(sha, env, runGit, github({ ci: 'failure' }))).toThrow('failure');
  });

  test('allows sibling native canaries while their shared parent is waiting', () => {
    const pptx = { ...sibling, id: 101, display_title: sibling.display_title.replace('xlsx', 'pptx').replace('0.7.0', '0.6.1') };
    expect(checkNativeContext(sha, canaryEnv, runGit, github({ nativeRuns: [ownRun, sibling, pptx] }))).toBe(parent.id);
  });

  test.each(['github-actions[bot]', 'maintainer'])('an active stable publish from %s blocks a native canary', (login) => {
    const stable = { ...nativeDispatch, actor: { login }, display_title: `Publish native package @betteroffice/xlsx-native @ ${sha}` };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ nativeRuns: [ownRun, sibling, { ...stable, id: 101 }] }))).toThrow('native publish');
  });

  test.each(['97/1', '98/2'])('a native canary dispatched by parent %s blocks this canary', (parentRef) => {
    const other = { ...sibling, display_title: sibling.display_title.replace('98/1', parentRef) };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ nativeRuns: [ownRun, other] }))).toThrow('native publish');
  });

  test('a manual dispatch claiming the same parent still blocks a native canary', () => {
    const manual = { ...sibling, actor: { login: 'maintainer' } };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ nativeRuns: [ownRun, manual] }))).toThrow('native publish');
  });

  test('refuses a dispatched native canary when its parent is missing or has stopped waiting', () => {
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ releaseRuns: [] }))).toThrow('no longer waiting');
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ jobs: [], nativeRuns: [ownRun, sibling] }))).toThrow('no longer waiting');
  });

  test('requires either the checked-out base version or an exact unique parent plan entry', () => {
    const root = { name: '@betteroffice/docx-native', version: '0.6.1' };
    const version = '0.7.0-canary.20261205031700';
    const snapshot = { ...root, version };
    expect(() => checkNativeVersion(root, '0.6.1-canary.20261205031700', null)).not.toThrow();
    expect(() => checkNativeVersion(root, '0.6.1-canary.1', null)).toThrow('invalid native canary version');
    expect(() => checkNativeVersion(root, version, null)).toThrow('checked-out base version');
    expect(() => checkNativeVersion(root, version, parent.id, [snapshot])).not.toThrow();
    for (const set of [[], [snapshot, snapshot], [root]]) {
      expect(() => checkNativeVersion(root, version, parent.id, set)).toThrow('does not match the snapshot');
    }
  });

  test('requires a live native upload parent that matches the plan', () => {
    const waiting = (commit: string) => checkNativeContext(commit, env, runGit, github());
    const gone = (commit: string) => checkNativeContext(commit, env, runGit, github({ releaseRuns: [] }));
    const reason = 'The canary release that requested these tarballs is no longer waiting for them';
    expect(() => checkNativeUpload(sha, null, gone)).toThrow(reason);
    expect(() => checkNativeUpload(sha, undefined, waiting)).toThrow(reason);
    expect(() => checkNativeUpload(sha, parent.id, gone)).toThrow(reason);
    expect(() => checkNativeUpload(sha, parent.id + 1, waiting)).toThrow(reason);
    expect(() => checkNativeUpload(sha, parent.id, waiting)).not.toThrow();
  });

  test('fails a blocked final gate and identifies the published native versions', () => {
    const version = '0.7.0-canary.20261205031700';
    const nativePlan = ['docx', 'pptx', 'xlsx'].map((binding) => ({ name: `@betteroffice/${binding}-native`, version }));
    const run = () => checkPublish(sha, '98', nativePlan, github({ newer: [{ id: 101 }] }));
    expect(run).toThrow('A later release run exists');
    expect(run).toThrow(nativePlan.map(({ name }) => `${name}@${version}`).join(', '));
    expect(() => checkPublish(sha, '98', nativePlan, github({ nativeRuns: [nativeRun] }))).toThrow('A release run is in progress');
    expect(checkPublish(sha, '98', undefined, github({ nativeRuns: [nativeRun] }))).toBe('A release run is in progress');
    expect(checkPublish(sha, '98', nativePlan, github({ nativeRuns: [] }))).toBeUndefined();
  });

  const uploadBlockers: [string, NonNullable<Parameters<typeof github>[0]>, string][] = [
    ['main moved', { head: moved }, 'main has moved on'],
    ['CI failed', { ci: 'failure' }, 'CI on'],
    ['a native publish started', { nativeRuns: [ownRun, nativeRun] }, 'A native publish run is in progress']
  ];
  test.each(uploadBlockers)('rechecks before the root upload when %s', (_label, blocked, reason) => {
    const version = '0.7.0-canary.20261205031700';
    const root = { name: '@betteroffice/docx-native', version };
    const platform = { name: `${root.name}-linux-x64-gnu`, version };
    const uploads: string[] = [];
    const checks: number[] = [];
    let time = 0;
    expect(() => publishTarballs('/artifact', nativePublishOrder(root, [platform]), {
      view: (spec: string, field: string) => field === 'dist-tags'
        ? { latest: '0.6.1', canary: spec === platform.name && uploads.length ? version : undefined }
        : undefined,
      beforeUpload: () => {
        checks.push(uploads.length);
        checkNativeContext(sha, env, runGit, github(uploads.length ? blocked : {}));
      },
      upload: (args: string[]) => uploads.push(args[1]),
      sleep: (ms: number) => { time += ms; },
      now: () => time
    }, true)).toThrow(`Failed to publish ${root.name}@${version}: ${reason}`);
    expect(checks).toEqual([0, 1]);
    expect(uploads).toEqual([`/artifact/tarballs/betteroffice-docx-native-linux-x64-gnu-${version}.tgz`]);
  });
});

describe('canary set', () => {
  const natives = new Set(['@x/a-native']);
  const workspaces = [
    entry('@x/a-native', '1.1.0-canary.1', { private: true }),
    entry('@x/agents', '1.1.0-canary.1', { dependencies: { '@x/a': 'workspace:^', '@x/a-native': 'workspace:^' } }),
    entry('@x/a', '1.1.0-canary.1', { dependencies: { '@x/fonts': 'workspace:^' } }),
    entry('@x/a-react', '1.1.0-canary.1', { dependencies: { '@x/a': 'workspace:*', '@x/a-i18n': 'workspace:*' } }),
    entry('@x/a-i18n', '1.1.0-canary.1'),
    entry('@x/fonts', '1.0.0'),
    entry('@x/hidden', '1.1.0-canary.1', { private: true }),
    entry('@x/tool', '1.1.0-canary.1', { optionalDependencies: { '@x/agents': 'workspace:^' } })
  ];

  test('includes native roots and dependents while excluding other private workspaces', () => {
    expect(canarySet(workspaces, natives).map(({ name }) => name)).toEqual([
      '@x/a', '@x/a-i18n', '@x/a-native', '@x/a-react', '@x/agents', '@x/tool'
    ]);
  });

  test('uses the same snapshot timestamp for packages that Changesets did not bump', () => {
    const snapshot = [
      entry('@x/a-native', '1.1.0-canary.20261205031700', { private: true }),
      entry('@x/agents', '0.4.0'),
      entry('@x/hidden', '0.1.0', { private: true })
    ];
    expect(snapshotCanarySet(snapshot, natives).map(({ name, version }) => [name, version])).toEqual([
      ['@x/a-native', '1.1.0-canary.20261205031700'], ['@x/agents', '0.4.0-canary.20261205031700']
    ]);
    expect(snapshotCanarySet(workspaces.filter(({ manifest }) => manifest.version === '1.0.0'), natives)).toEqual([]);
  });

  test('orders dependencies before their dependents', () => {
    const names = canarySet(workspaces, natives).map(({ name }) => name);
    expect(names.indexOf('@x/a')).toBeLessThan(names.indexOf('@x/a-react'));
    expect(names.indexOf('@x/a-i18n')).toBeLessThan(names.indexOf('@x/a-react'));
  });

  test('pins members exactly, including explicit ranges a prerelease would not satisfy', () => {
    const set = [{ name: '@x/fonts-cjk', version: '0.5.1-canary.20261127031700', directory: '' }];
    const manifest = {
      name: '@x/fonts',
      dependencies: { '@x/fonts-latin': '0.5.0' },
      peerDependencies: { '@x/fonts-cjk': '^0', react: '^19' }
    };
    expect(pinToCanaries(manifest, set)).toEqual({
      name: '@x/fonts',
      dependencies: { '@x/fonts-latin': '0.5.0' },
      peerDependencies: { '@x/fonts-cjk': '0.5.1-canary.20261127031700', react: '^19' }
    });
    expect(manifest.peerDependencies['@x/fonts-cjk']).toBe('^0');
  });

  test('pins agents to the planned core, fonts and native versions', () => {
    const workspaces = workspaceEntries();
    const agents = workspaces.find(({ manifest }) => manifest.name === '@betteroffice/agents')!.manifest;
    const dependencies = Object.keys(agents.dependencies).filter((name) => name.startsWith('@betteroffice/'));
    const set = workspaces.filter(({ manifest }) => dependencies.includes(manifest.name)).map(({ manifest }) => ({
      name: manifest.name, version: `${manifest.version}-canary.20261205031700`
    }));
    const pinned = pinToCanaries(agents, set);
    expect(set.map(({ name }) => name).sort()).toEqual(dependencies.sort());
    for (const { name, version } of set) expect(pinned.dependencies[name]).toBe(version);
    expect(() => checkAgentPins(pinned, set)).not.toThrow();
  });

  test('publishes only tarballs that hold the canary the plan names', () => {
    const set = [{ name: '@x/a', version: '1.1.0-canary.1', directory: '' }];
    const gitHead = 'abc123';
    expect(() => checkPublishable(set, gitHead, () => ({ ...set[0], gitHead }))).not.toThrow();
    expect(() => checkPublishable(set, gitHead, () => ({ ...set[0], name: '@x/b', gitHead }))).toThrow('holds @x/b@1.1.0-canary.1');
    expect(() => checkPublishable(set, gitHead, () => ({ ...set[0], version: '1.1.0', gitHead }))).toThrow('holds @x/a@1.1.0');
    const stable = [{ name: '@x/a', version: '1.1.0', directory: '' }];
    expect(() => checkPublishable(stable, gitHead, () => ({ ...stable[0], gitHead }))).toThrow('not a canary version');
    const other = [{ name: '@x/a', version: '1.1.0-alpha-canary.1', directory: '' }];
    expect(() => checkPublishable(other, gitHead, () => ({ ...other[0], gitHead }))).toThrow('not a canary version');
  });

  test('ordinary semver ranges exclude canary versions', () => {
    for (const range of ['^0.7.0', '~0.7.0', '>=0.6.0', '*', '^0.6.0', '0.x']) {
      expect(Bun.semver.satisfies('0.7.0-canary.20261205031700', range), range).toBe(false);
    }
  });

  test('keeps the dependency ranges Changesets rewrote, so only versions change', () => {
    const before = { name: '@x/a', version: '1.0.0', dependencies: { '@x/b': 'workspace:^0' } };
    const after = { name: '@x/a', version: '1.1.0-canary.1', dependencies: { '@x/b': 'workspace:^1.1.0-canary.1' } };
    expect(keepDependencyRanges(before, after)).toEqual({ ...after, dependencies: { '@x/b': 'workspace:^0' } });
  });

  test('in this repository: the format, React, i18n, font and native packages and agents', () => {
    const roots = new Set(NATIVE_PACKAGES.map((path) =>
      JSON.parse(readFileSync(fileURLToPath(new URL(`../${path}/package.json`, import.meta.url)), 'utf8')).name));
    const everyVersionACanary = workspaceEntries().map(({ directory, manifest }) => ({
      directory,
      manifest: { ...manifest, version: `${manifest.version}-canary.1` }
    }));
    const names = canarySet(everyVersionACanary, roots).map(({ name }) => name);
    for (const root of roots) expect(names.indexOf(root)).toBeLessThan(names.indexOf('@betteroffice/agents'));
    expect(names.sort()).toEqual([
      '@betteroffice/agents', '@betteroffice/docx', '@betteroffice/docx-i18n', '@betteroffice/docx-native', '@betteroffice/docx-react',
      '@betteroffice/fonts', '@betteroffice/fonts-cjk', '@betteroffice/fonts-intl', '@betteroffice/fonts-latin',
      '@betteroffice/pptx', '@betteroffice/pptx-i18n', '@betteroffice/pptx-native', '@betteroffice/pptx-react',
      '@betteroffice/xlsx', '@betteroffice/xlsx-i18n', '@betteroffice/xlsx-native', '@betteroffice/xlsx-react'
    ]);
  });
});

describe('native canary packages', () => {
  const version = '0.7.0-canary.20261205031700';
  const latest = '0.6.1';
  const root = { name: '@betteroffice/docx-native', version };
  const platforms = ['darwin-arm64', 'darwin-x64', 'linux-arm64-gnu', 'linux-arm64-musl',
    'linux-x64-gnu', 'linux-x64-musl', 'win32-arm64-msvc', 'win32-x64-msvc']
    .map((platform) => ({ name: `${root.name}-${platform}`, version }));
  const pins = Object.fromEntries(platforms.map(({ name }) => [name, version]));
  const roots = [root, { name: '@betteroffice/xlsx-native', version }, {
    name: '@betteroffice/pptx-native', version: '0.7.1-canary.20261205031700'
  }];

  test('orders all platform packages before their root', () => {
    expect(nativePublishOrder(root, platforms)).toEqual([...platforms, root]);
  });

  test('requires every optional dependency and platform package to carry the exact native version', () => {
    expect(() => checkNativePins({ ...root, optionalDependencies: pins }, platforms, version)).not.toThrow();
    expect(() => checkNativePins({ ...root, optionalDependencies: { ...pins, [platforms[0].name]: latest } }, platforms, version))
      .toThrow(platforms[0].name);
    expect(() => checkNativePins(root, platforms, version)).toThrow(platforms[0].name);
    expect(() => checkNativePins({ ...root, optionalDependencies: pins }, [{ ...platforms[0], version: latest }, ...platforms.slice(1)], version))
      .toThrow(platforms[0].name);
  });

  test('refuses incomplete or duplicate platform packages, unexpected optional dependencies and a mismatched root version', () => {
    const manifest = { ...root, optionalDependencies: pins };
    expect(() => checkNativePins(manifest, platforms.slice(1), version)).toThrow('eight distinct platform packages');
    expect(() => checkNativePins(manifest, [...platforms.slice(1), platforms[1]], version)).toThrow('eight distinct platform packages');
    expect(() => checkNativePins({ ...manifest, optionalDependencies: { ...pins, '@betteroffice/extra': version } }, platforms, version))
      .toThrow('unexpected optional dependency @betteroffice/extra');
    expect(() => checkNativePins({ ...manifest, version: latest }, platforms, version)).toThrow('must use the native canary version');
    expect(() => checkNativePins({ ...manifest, version: latest }, platforms, latest)).toThrow('must use the native canary version');
  });

  test('requires agents to pin all three native roots to their individual snapshot versions', () => {
    const deps = Object.fromEntries(roots.map(({ name, version }) => [name, version]));
    const manifest = { name: '@betteroffice/agents', dependencies: deps };
    expect(() => checkAgentPins(manifest, roots)).not.toThrow();
    expect(() => checkAgentPins({ ...manifest, dependencies: { ...deps, [roots[2].name]: version } }, roots))
      .toThrow(roots[2].name);
    expect(() => checkAgentPins({ ...manifest, dependencies: {} }, roots)).toThrow(root.name);
    expect(() => checkAgentPins(manifest, roots.slice(1))).toThrow(root.name);
    expect(() => checkAgentPins({ ...manifest, dependencies: { ...deps, [root.name]: latest } }, [
      { ...root, version: latest }, ...roots.slice(1)
    ])).toThrow(root.name);
    for (const field of ['devDependencies', 'peerDependencies', 'optionalDependencies']) {
      expect(() => checkAgentPins({ ...manifest, [field]: { [root.name]: latest } }, roots)).toThrow(root.name);
      expect(() => checkAgentPins({ ...manifest, [field]: { [root.name]: version } }, roots)).not.toThrow();
    }
  });

  test('requires stable latest on every package before upload', () => {
    const uploads: string[][] = [];
    expect(() => publishTarballs('/artifact', nativePublishOrder(root, platforms), {
      view: (name: string) => name === platforms[7].name ? undefined : { latest },
      upload: (args: string[]) => uploads.push(args),
      sleep: () => {},
      now: () => 0
    }, true)).toThrow(`${platforms[7].name} latest is undefined`);
    expect(uploads).toEqual([]);
  });

  test('fails if a platform latest moves to another stable version', () => {
    const reads = new Map<string, number>();
    let time = 0;
    expect(() => publishTarballs('/artifact', nativePublishOrder(root, platforms), {
      view: (name: string, field: string) => {
        if (field === 'version') return undefined;
        const read = reads.get(name) ?? 0;
        reads.set(name, read + 1);
        return { latest: read && name === platforms[0].name ? '0.6.2' : latest, canary: version };
      },
      upload: () => {},
      sleep: (ms: number) => { time += ms; },
      now: () => time
    }, true)).toThrow(`${platforms[0].name} latest is 0.6.2, was ${latest}`);
    expect(reads.get(root.name)).toBeGreaterThanOrEqual(2);
  });

  test('leaves the native root canary tag untouched if a platform upload fails', () => {
    const uploads: string[] = [];
    const failed = platforms[2];
    const oldCanary = '0.6.1-canary.20261204031700';
    const order = nativePublishOrder(root, platforms);
    const paths = new Map(order.map(({ name }) => [`/artifact/tarballs/${name.slice(1).replace('/', '-')}-${version}.tgz`, name]));
    const tags = new Map([[root.name, oldCanary]]);
    let time = 0;
    expect(() => publishTarballs('/artifact', order, {
      view: (name: string, field: string) => field === 'dist-tags' ? { latest, canary: tags.get(name) } : undefined,
      upload: (args: string[]) => {
        uploads.push(args[1]);
        const name = paths.get(args[1])!;
        if (name === failed.name) throw new Error('npm rejected the upload');
        tags.set(name, version);
      },
      sleep: (ms: number) => { time += ms; },
      now: () => time
    }, true)).toThrow(failed.name);
    expect(uploads).toEqual(platforms.slice(0, 3).map(({ name }) =>
      `/artifact/tarballs/${name.slice(1).replace('/', '-')}-${version}.tgz`));
    expect([...tags]).toEqual([[root.name, oldCanary], ...platforms.slice(0, 2).map(({ name }) => [name, version])]);
  });
});

describe('canary build decision', () => {
  const sha = 'a'.repeat(40);
  const base = 'b'.repeat(40);
  const older = 'c'.repeat(40);

  function decide({ heads = [['@x/a', base]], event = 'schedule', dryRun = false, countAdded = () => 9 }: {
    heads?: [string, string | undefined][];
    event?: string;
    dryRun?: boolean;
    countAdded?: (base: string) => number | undefined;
  } = {}) {
    return canaryDecision({ heads, sha, event, dryRun, countAdded });
  }

  test('a scheduled canary needs at least ten new changesets', () => {
    expect(decide()).toEqual({
      fresh: false, build: false,
      message: '::notice::9 changeset(s) added since the published canary (bbbbbbb); the scheduled canary needs 10, so none is built.'
    });
    expect(decide({ countAdded: () => 10 })).toEqual({
      fresh: true, build: true, message: '10 changeset(s) added since the published canary (bbbbbbb).'
    });
  });

  test('uses the largest count across the published gitHeads', () => {
    const bases: string[] = [];
    expect(decide({
      heads: [['@x/a', older], ['@x/b', base], ['@x/c', base], ['@x/d', sha]],
      countAdded: (head) => {
        bases.push(head);
        return head === older ? 10 : 9;
      }
    })).toEqual({ fresh: true, build: true, message: '10 changeset(s) added since the published canary (ccccccc).' });
    expect(bases).toEqual([older, base]);
  });

  test.each([false, true])('manual dispatch builds with nine changesets when dry run is %s', (dryRun) => {
    expect(decide({ event: 'workflow_dispatch', dryRun })).toEqual({
      fresh: true, build: true, message: '9 changeset(s) added since the published canary (bbbbbbb).'
    });
  });

  test('publishes when a package has an unknown gitHead', () => {
    expect(decide({ heads: [['@x/a', base], ['@x/b', 'unknown']] })).toEqual({
      fresh: true, build: true, message: '::notice::The changeset threshold was not applied because @x/b@canary has an unknown gitHead.'
    });
  });

  test('uses the existing canaries as the scheduled baseline when a package has no tag yet', () => {
    const heads: [string, string | undefined][] = [['@x/a', base], ['@betteroffice/agents', undefined]];
    expect(decide({ heads })).toEqual(decide());
    expect(decide({ heads, countAdded: () => 10 })).toMatchObject({ fresh: true, build: true });
    expect(decide({ heads, event: 'workflow_dispatch' })).toMatchObject({ fresh: true, build: true });
    expect(decide({ heads: [['@x/a', sha], ['@betteroffice/agents', undefined]] })).toEqual({
      fresh: false, build: false,
      message: '::notice::0 changeset(s) added since the published canary (aaaaaaa); the scheduled canary needs 10, so none is built.'
    });
    expect(decide({ heads: [['@betteroffice/agents', undefined]] })).toMatchObject({ fresh: true, build: true });
  });

  test('publishes when a gitHead is not an ancestor', () => {
    expect(decide({ heads: [['@x/a', base], ['@x/b', older]], countAdded: (head) => head === base ? 9 : undefined })).toEqual({
      fresh: true, build: true,
      message: '::notice::The changeset threshold was not applied because @x/b@canary gitHead (ccccccc) could not be verified as an ancestor of aaaaaaa.'
    });
  });

  test.each(['schedule', 'workflow_dispatch'])('reports a Git failure and builds on %s', (event) => {
    expect(decide({ event, countAdded: () => { throw new Error('fetch failed'); } })).toEqual({
      fresh: true, build: true,
      message: '::notice::The changeset threshold was not applied because Git could not compare @x/a@canary gitHead (bbbbbbb) with aaaaaaa (fetch failed).'
    });
  });

  test('an already published commit still builds only in a dry run', () => {
    const heads: [string, string][] = [['@x/a', sha], ['@x/b', sha]];
    const message = `Every canary was already built from ${sha}. 0 changeset(s) added since then.`;
    expect(decide({ heads })).toEqual({ fresh: false, build: false, message });
    expect(decide({ heads, event: 'workflow_dispatch' })).toEqual({ fresh: false, build: false, message });
    expect(decide({ heads, event: 'workflow_dispatch', dryRun: true })).toEqual({ fresh: false, build: true, message });
  });
});

test('counts new top-level changeset files from the commit trees in a shallow checkout', () => {
  const directory = mkdtempSync(join(tmpdir(), 'canary-changesets-'));
  try {
    const origin = join(directory, 'origin');
    const checkout = join(directory, 'checkout');
    const env = { ...process.env, GIT_CONFIG_GLOBAL: '/dev/null', GIT_CONFIG_NOSYSTEM: '1', GIT_ALLOW_PROTOCOL: 'file' };
    const git = (cwd: string, ...args: string[]) => execFileSync('git', args, { cwd, env, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] });
    const commit = (message: string) => {
      git(origin, 'add', '-A');
      git(origin, '-c', 'user.name=t', '-c', 'user.email=t@example.com', 'commit', '-m', message);
      return git(origin, 'rev-parse', 'HEAD').trim();
    };
    const write = (path: string, contents = 'synthetic changeset\n') => {
      const file = join(origin, '.changeset', path);
      mkdirSync(dirname(file), { recursive: true });
      writeFileSync(file, contents);
    };

    git(directory, 'init', '--initial-branch=main', origin);
    git(origin, 'config', 'uploadpack.allowFilter', 'true');
    write('reused.md');
    write('consumed-at-base.md');
    const base = commit('Publish a canary');
    rmSync(join(origin, '.changeset', 'reused.md'));
    write('consumed-after-base.md');
    commit('Add a changeset');
    rmSync(join(origin, '.changeset', 'consumed-at-base.md'));
    rmSync(join(origin, '.changeset', 'consumed-after-base.md'));
    commit('Consume changesets in a stable release');
    write('reused.md', 'a replacement changeset\n');
    write('new.md');
    write('README.md');
    write('nested.md/ignored.md');
    const sha = commit('Add pending changesets');

    git(origin, 'switch', '-c', 'sibling', base);
    write('sibling.md');
    const siblingSha = commit('Add a changeset on a sibling branch');
    git(origin, 'switch', 'main');

    git(directory, 'clone', '--no-tags', '--depth=1', pathToFileURL(origin).href, checkout);
    expect(git(checkout, 'rev-parse', '--is-shallow-repository').trim()).toBe('true');
    rmSync(join(checkout, '.changeset', 'new.md'));
    const countAdded = canaryChangesetCounter(sha, (args: string[]) => git(checkout, ...args));
    expect(countAdded(base)).toBe(1);

    const decide = (head: string) => canaryDecision({ heads: [['@x/a', head]], sha, event: 'schedule', dryRun: false, countAdded });
    git(checkout, 'fetch', '--no-tags', 'origin', 'sibling');
    expect(countAdded(siblingSha)).toBeUndefined();
    expect(decide(siblingSha)).toEqual({
      fresh: true, build: true,
      message: `::notice::The changeset threshold was not applied because @x/a@canary gitHead (${siblingSha.slice(0, 7)}) could not be verified as an ancestor of ${sha.slice(0, 7)}.`
    });

    const missingSha = 'f'.repeat(40);
    expect(() => countAdded(missingSha)).toThrow();
    const decision = decide(missingSha);
    expect(decision).toMatchObject({ fresh: true, build: true });
    expect(decision.message).toStartWith('::notice::The changeset threshold was not applied because Git could not compare');
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
});

describe('canary publishing', () => {
  const version = '0.7.0-canary.20261205031700';
  const latest = '0.6.0';
  const sha = 'abc123';
  const docx = { name: '@betteroffice/docx', version };
  const xlsx = { name: '@betteroffice/xlsx', version };
  const fonts = { name: '@betteroffice/fonts', version };
  const packPath = (name: string) => `/artifact/tarballs/${name.slice(1).replace('/', '-')}-${version}.tgz`;
  const contents = Buffer.from('local tarball bytes');
  const integrity = `sha512-${createHash('sha512').update(contents).digest('base64')}`;
  const shasum = createHash('sha1').update(contents).digest('hex');

  function publishing(set = [docx, xlsx], {
    tags = (_name, read) => read === 1 ? { latest } : { latest, canary: version },
    gitHead = () => sha,
    failUpload,
    existing = [],
    dist = { integrity },
    dependencies
  }: {
    tags?: (name: string, read: number) => { latest?: string; canary?: string } | undefined;
    gitHead?: (name: string) => string;
    failUpload?: string;
    existing?: string[];
    dist?: { integrity?: string; shasum?: string };
    dependencies?: Record<string, string>;
  } = {}) {
    const uploads: string[][] = [];
    const reads = new Map<string, number>();
    const sleeps: number[] = [];
    const manifests = new Map(set.map((entry) => [packPath(entry.name), { ...entry, gitHead: gitHead(entry.name), dependencies }]));
    let time = 0;
    const run = (commit = sha) => publishCanaries('/artifact', set, commit, {
      view: (spec: string, field: string) => {
        if (field === 'version') return existing.includes(spec) ? version : undefined;
        if (field === 'dist') return dist;
        const read = (reads.get(spec) ?? 0) + 1;
        reads.set(spec, read);
        return tags(spec, read);
      },
      upload: (args: string[]) => {
        uploads.push(args);
        if (args[1] === failUpload) throw new Error('npm rejected the upload');
      },
      readManifest: (path: string) => manifests.get(path),
      readTarball: (path: string) => {
        expect(path).toBe(packPath(docx.name));
        return contents;
      },
      sleep: (ms: number) => {
        sleeps.push(ms);
        time += ms;
      },
      now: () => time
    });
    return { run, uploads, reads, sleeps };
  }

  test('uploads in plan order with the canary tag and provenance', () => {
    const { run, uploads } = publishing([xlsx, docx]);
    run();
    expect(uploads).toEqual([xlsx, docx].map(({ name }) => [
      'publish', packPath(name), '--tag', 'canary', '--access', 'public', '--provenance'
    ]));
  });

  test('skips an existing version and still verifies its canary tag', () => {
    const { run, uploads } = publishing([docx, xlsx], {
      existing: [`${docx.name}@${version}`],
      tags: (name, read) => read === 1 || name === docx.name ? { latest } : { latest, canary: version }
    });
    expect(run).toThrow(`${docx.name}@canary is undefined, not ${version}`);
    expect(uploads.map((args) => args[1])).toEqual([packPath(xlsx.name)]);
  });

  test('only skips an existing version when its registry digest matches the local tarball', () => {
    const existing = [`${docx.name}@${version}`];
    for (const dist of [{ integrity }, { shasum }]) {
      const { run, uploads } = publishing([docx], { existing, dist });
      expect(run).not.toThrow();
      expect(uploads).toEqual([]);
    }
    for (const dist of [{ integrity: 'sha512-wrong', shasum }, { shasum: 'wrong' }, {}]) {
      const { run, uploads } = publishing([xlsx, docx], { existing, dist });
      expect(run).toThrow(`${docx.name}@${version} does not match the local tarball`);
      expect(uploads).toEqual([]);
    }
  });

  test('refuses the whole plan when a package has no latest tag', () => {
    const { run, uploads } = publishing([docx, xlsx], {
      tags: (name) => name === xlsx.name ? undefined : { latest }
    });
    expect(run).toThrow(`${xlsx.name} latest is undefined`);
    expect(uploads).toEqual([]);
  });

  test('refuses the whole plan when latest already points at a prerelease', () => {
    const { run, uploads } = publishing([docx, xlsx], {
      tags: (name) => ({ latest: name === xlsx.name ? '0.6.0-rc.1' : latest })
    });
    expect(run).toThrow(`${xlsx.name} latest is 0.6.0-rc.1`);
    expect(uploads).toEqual([]);
  });

  test('refuses agents when its required native roots are missing from the plan', () => {
    const name = '@betteroffice/agents';
    const { run, uploads } = publishing([docx, { name, version }]);
    expect(run).toThrow('@betteroffice/docx-native');
    expect(uploads).toEqual([]);
  });

  test('refuses agents when a native version from a complete, correctly pinned plan is absent on npm', () => {
    const name = '@betteroffice/agents';
    const roots = ['docx', 'pptx', 'xlsx'].map((binding) => ({ name: `@betteroffice/${binding}-native`, version }));
    const dependencies = Object.fromEntries(roots.map(({ name }) => [name, version]));
    const existing = roots.slice(0, 2).map(({ name }) => `${name}@${version}`);
    const { run, uploads } = publishing([docx, ...roots, { name, version }], { dependencies, existing });
    expect(run).toThrow(`${name} requires ${roots[2].name}@${version} to be published first`);
    expect(uploads).toEqual([]);
  });

  test('requires a commit to publish', () => {
    const { run, uploads } = publishing();
    expect(() => run('')).toThrow('A commit SHA is required');
    expect(uploads).toEqual([]);
  });

  test('refuses the whole plan when a tarball gitHead differs from the commit', () => {
    const { run, uploads } = publishing([docx, xlsx], {
      gitHead: (name) => name === xlsx.name ? 'other' : sha
    });
    expect(run).toThrow(`${xlsx.name} records gitHead other, not ${sha}`);
    expect(uploads).toEqual([]);
  });

  test('stops uploads on failure, re-reads all tags, and reports both problems', () => {
    const { run, uploads, reads } = publishing([docx, xlsx, fonts], {
      failUpload: packPath(xlsx.name),
      tags: (name, read) => {
        if (read === 1 || name === xlsx.name) return { latest };
        if (name === fonts.name) return {};
        return { latest, canary: version };
      }
    });
    expect(run).toThrow(
      `Failed to publish ${xlsx.name}@${version}: npm rejected the upload\n${fonts.name} latest is undefined, was ${latest}`
    );
    expect(uploads.map((args) => args[1])).toEqual([packPath(docx.name), packPath(xlsx.name)]);
    expect([...reads.values()]).toEqual([31, 31, 31]);
  });

  test('fails if latest points at a prerelease after publishing', () => {
    const { run, uploads, sleeps } = publishing([docx], {
      tags: (_name, read) => read === 1 ? { latest } : { latest: version, canary: version }
    });
    expect(run).toThrow(`${docx.name} latest is ${version}, was ${latest}`);
    expect(uploads).toHaveLength(1);
    expect(sleeps).toEqual(Array(30).fill(10_000));
  });

  test('waits for the canary tag beyond the sixth attempt within the deadline', () => {
    const { run, reads, sleeps } = publishing([docx], {
      tags: (_name, read) => read < 9 ? { latest } : { latest, canary: version }
    });
    expect(run).not.toThrow();
    expect(reads.get(docx.name)).toBe(9);
    expect(sleeps).toEqual(Array(7).fill(10_000));
  });
});
