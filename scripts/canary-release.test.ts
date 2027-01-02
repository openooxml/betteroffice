import { describe, expect, mock, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { ACCEPTED_PACKAGE_PROCESSING_WAIT_MS, busyReleaseRuns, canaryDecision, canarySet, checkAgentPins, checkNativeContext, checkNativePins, checkNativeUpload, checkNativeVersion, checkPublish, checkPublishable, commitBlocker, githubApi, keepDependencyRanges, nativePublishOrder, pinToCanaries, publishCanaries, publishTarballs, snapshotCanarySet } from './canary-release.mjs';
import { tarballFolders } from './check-packed-license.mjs';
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
    expect(gates[0].name).toBe('Check that this commit is on main, no newer canary is published and no release is running');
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
    expect(publisher.steps[1].uses).toBe('actions/setup-node@8fccf151e3ba8038c300f83b40c8fd1e94f9c5ce');
    expect(publisher.steps[2].with.name).toBe('npm-canary');
    const dispatch = publisher.steps.find((candidate: any) => candidate.id === 'native');
    expect(publisher['timeout-minutes']).toBe(290);
    expect(dispatch.run.trim()).toBe([
      'CANARY_VERSIONS=$(node scripts/canary-release.mjs native-versions "$RUNNER_TEMP/canary")',
      'export CANARY_VERSIONS',
      "bash scripts/dispatch-publishers.sh publish-native.yml 225 '@betteroffice/%s-native' docx xlsx pptx"
    ].join('\n'));
    expect(dispatch.env.SHA).toBe('${{ github.sha }}');
    expect(dispatch.env.DRY_RUN).toBe('${{ needs.canary.outputs.dry_run }}');
    const upload = publisher.steps.find((candidate: any) => candidate.name === 'Publish the canary');
    expect(publisher.steps.indexOf(dispatch)).toBeLessThan(publisher.steps.indexOf(upload));
    expect(upload.if).toContain("steps.native.outcome == 'success'");
    expect(upload.if).toContain("steps.final-gate.outputs.go == 'true'");
    expect(upload.if).toContain("needs.canary.outputs.dry_run != 'true'");
    expect(upload.env.SHA).toBe('${{ github.sha }}');
    expect(upload.run).toContain('node scripts/canary-release.mjs publish "$RUNNER_TEMP/canary" "$SHA"');
    expect(canary.outputs.publish).toBe('${{ steps.still-idle.outputs.idle }}');
  });

  test('allows time for npm processing in both canary publish jobs', () => {
    const dist = Bun.YAML.parse(
      readFileSync(new URL('../.github/workflows/native-dist.yml', import.meta.url), 'utf8')
    ) as any;
    const build = Math.max(...dist.jobs.bindings.strategy.matrix.platform.map((platform: any) => platform.timeout ?? 45));
    const smoke = Math.max(dist.jobs['musl-smoke']['timeout-minutes'], dist.jobs['windows-arm64-smoke']['timeout-minutes']);
    const timeout = nativePublisher.jobs.publish['timeout-minutes'];
    const publish = Number(timeout.match(/^\$\{\{ inputs\.canary_version != '' && (\d+) \|\| \d+ \}\}$/)?.[1]);
    const dispatch = publisher.steps.find((candidate: any) => candidate.id === 'native');
    const watch = Number(dispatch.run.match(/dispatch-publishers\.sh publish-native\.yml (\d+)/)?.[1]);
    const wait = ACCEPTED_PACKAGE_PROCESSING_WAIT_MS / 60_000;
    expect(publish).toBe(40);
    expect(publish).toBeGreaterThanOrEqual(wait + 10);
    expect(watch).toBeGreaterThanOrEqual(2 * (build + smoke) + publish);
    expect(publisher['timeout-minutes']).toBeGreaterThanOrEqual(watch + wait + 30);
  });

  test('forwards the dry run without an npm upload', () => {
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

describe('canary native dispatcher', () => {
  const bindings = ['docx', 'xlsx', 'pptx'];
  const sha = 'a'.repeat(40);
  const version = '0.7.0-canary.20261205031700';
  const versions = Object.fromEntries(bindings.map((binding) => [binding, version]));
  const repo = 'openooxml/betteroffice';
  const parent = '98/2';
  const workflow = 'publish-native.yml';
  const dispatcher = fileURLToPath(new URL('./dispatch-publishers.sh', import.meta.url));
  const runTitle = (binding: string, parentRef = parent) =>
    `Publish native canary @betteroffice/${binding}-native @ ${sha} (release ${parentRef}, ${version})`;
  const run = (id: number, display_title: string, login = 'github-actions[bot]') => ({ id, display_title, actor: { login } });
  const visibility = (id: number) => `api repos/${repo}/actions/runs/${id} --jq .id // empty`;
  const watchRun = (id: number) => `api repos/${repo}/actions/runs/${id} --jq [.status, .conclusion, .run_attempt] | @tsv --include`;
  const rerun = (id: number) => `api --method POST repos/${repo}/actions/runs/${id}/rerun-failed-jobs --silent`;
  const readsState = (id: number) => (call: string) => call === watchRun(id);
  const post = (binding: string) => [
    'api --method POST -H X-GitHub-Api-Version: 2026-03-10',
    `repos/${repo}/actions/workflows/${workflow}/dispatches`,
    `-f ref=main -f inputs[binding]=${binding} -f inputs[sha]=${sha}`,
    `-F inputs[dry_run]=true -f inputs[canary_version]=${version} -f inputs[canary_parent]=${parent} --jq .workflow_run_id`
  ].join(' ');

  function expectSiblingCancellation(result: ReturnType<typeof dispatch>) {
    expect(result.mainPauses).toEqual([]);
    expect(result.cancels).toEqual(['run cancel 4200', 'run cancel 4202']);
  }

  function expectInterrupted(calls: string[], child: string) {
    const events = [`${child} started`, rerun(4201), '4201 failed again', `${child} terminated`, 'run cancel 4200'];
    expect(calls.filter((call) => events.includes(call))).toEqual(events);
    expect(calls).not.toContain(`${child} finished`);
  }

  function dispatch(env: Record<string, string> = {}, minutes = '225') {
    const timeoutSeconds = 8;
    const directory = mkdtempSync(join(tmpdir(), 'canary-dispatch-'));
    try {
      const log = join(directory, 'gh.log');
      const check = join(directory, 'check-publisher-files.sh');
      const clock = join(directory, 'clock.sh');
      const listed = {
        workflow_runs: [
          run(4200, runTitle('docx')),
          ...(env.POST_RESULT === 'failed' ? [run(4201, runTitle('xlsx'))] : []),
          run(4300, runTitle('xlsx', '98/1')),
          run(4301, runTitle('xlsx'), 'maintainer')
        ]
      };
      const ids = [4200, 4201, 4202];
      writeFileSync(log, '');
      for (const key of ['pauses', ...ids]) writeFileSync(`${log}.${key}`, '');
      writeFileSync(check, 'exit 0\n');
      writeFileSync(clock, [
        'unset BASH_ENV SECONDS',
        'SECONDS=0',
        'export CLOCK_SECONDS=0',
        'advance_clock() {',
        '  SECONDS=$((SECONDS + $1))',
        '  CLOCK_SECONDS=$SECONDS',
        '}',
        'sleep() {',
        '  if (( BASH_SUBSHELL == 0 )); then',
        '    echo "$1" >> "$GH_LOG.pauses"',
        '    advance_clock "$1"',
        '    return',
        '  fi',
        '  case "${run:-}:$READ_BLOCK:$WATCH_SCENARIO" in',
        '    4200:sleep:*|4202:*:abort-*) exec "$GH_LOG.block" "sleep $run for ${1}s" ;;',
        '  esac',
        '  if (( $1 >= 30 )); then echo "sleep $1" >> "$GH_LOG"; fi',
        // exec preserves the PID passed to wait, even on Bash without BASHPID.
        '  exec sh -c \'echo "$1" > "$GH_LOG.sleep.$$"\' sleep "$1"',
        '}',
        'wait() {',
        '  local result_code=0 pause="$GH_LOG.sleep.$1"',
        '  builtin wait "$1" || result_code=$?',
        '  if [ -f "$pause" ]; then',
        '    advance_clock "$(<"$pause")"',
        '    rm -f "$pause"',
        '  fi',
        // Stop the watcher before it blocks again on the frozen clock.
        '  if (( WATCH_RESULT == 1 && BASH_SUBSHELL > 0 && result_code == 124 )); then exit 124; fi',
        '  return "$result_code"',
        '}',
        'if [ "$WATCH_RESULT" = 1 ]; then',
        '  mkfifo "$GH_LOG.ready"',
        '  exec 5<> "$GH_LOG.ready"',
        '  kill() {',
        '    builtin kill "$@" || return',
        // Reap the watcher's child so its TERM log cannot race cancellation.
        '    if (( BASH_SUBSHELL > 0 )); then builtin wait "$1" || true; fi',
        '  }',
        'fi'
      ].join('\n'));
      writeFileSync(`${log}.block`, [
        '#!/usr/bin/env bash',
        `command -p sleep ${timeoutSeconds} &`,
        'sleeper=$!',
        'trap \'kill "$sleeper"; wait "$sleeper"; echo "$1 terminated" >> "$GH_LOG"; exit 143\' TERM',
        'echo "$1 started" >> "$GH_LOG"',
        'echo ready >&5',
        'wait "$sleeper"',
        'echo "$1 finished" >> "$GH_LOG"',
        'exit 124'
      ].join('\n'), { mode: 0o755 });
      writeFileSync(join(directory, 'date'), [
        '#!/bin/sh',
        '[ "$#" -eq 1 ] && [ "$1" = +%s ] || exit 2',
        'echo "$((1000 + CLOCK_SECONDS))"'
      ].join('\n'), { mode: 0o755 });
      writeFileSync(join(directory, 'gh'), [
        '#!/bin/sh',
        'read_run() {',
        '  if [ "$1" = 4200 ]; then',
        '    if [ "$READ_BLOCK" = request ]; then exec "$GH_LOG.block" "request $1"; fi',
        '    attempt=$(grep -c "^api repos/.*/actions/runs/$1 " "$GH_LOG")',
        '    if [ "$READ_DELAY" = always ] || [ "$attempt" -le "$READ_DELAY" ]; then',
        '      if [ -n "$READ_OUTPUT" ]; then echo "$READ_OUTPUT"; fi',
        '      if [ -n "$READ_ERROR" ]; then echo "$READ_ERROR" >&2; fi',
        '      exit "$READ_STATUS"',
        '    fi',
        '  fi',
        '}',
        'echo "$@" >> "$GH_LOG"',
        'case "$1 $2" in',
        '  "api --method") case "$*" in',
        '    */rerun-failed-jobs*) case "$WATCH_SCENARIO" in',
        '      refused) echo "gh: Forbidden (HTTP 403)" >&2; exit 1 ;;',
        '      rerun-502) echo "gh: Bad Gateway (HTTP 502)" >&2; exit 1 ;;',
        '    esac ;;',
        '    *"inputs[binding]=docx"*) [ "$POST_RESULT" != missing ] || exit 0; echo 4200 ;;',
        '    *"inputs[binding]=xlsx"*) [ "$POST_RESULT" != failed ] || exit 1; echo 4201 ;;',
        '    *"inputs[binding]=pptx"*) echo 4202 ;;',
        '  esac ;;',
        '  "api --paginate")',
        '    attempt=$(grep -c "^api --paginate " "$GH_LOG")',
        '    if [ "$attempt" -eq 1 ] && [ "$FIRST_LIST_STATUS" -ne 0 ]; then',
        '      if [ -n "$FIRST_LIST_ERROR" ]; then echo "$FIRST_LIST_ERROR" >&2; fi',
        '      exit "$FIRST_LIST_STATUS"',
        '    fi',
        '    if [ "$attempt" -le "$LIST_DELAY" ]; then',
        '      echo \'{"workflow_runs":[]}\'; exit 0',
        '    fi',
        '    cat <<\'JSON\'',
        JSON.stringify(listed),
        'JSON',
        '  ;;',
        '  "api repos/"*/actions/runs/*)',
        '    id=${2##*/}',
        '    if [ "$4" = ".id // empty" ]; then read_run "$id"; echo "$id"; exit 0; fi',
        '    echo "$CLOCK_SECONDS" >> "$GH_LOG.$id"',
        '    attempt=$(grep -Fxc "$*" "$GH_LOG")',
        '    run_attempt=1',
        '    if grep -q "/actions/runs/$id/rerun-failed-jobs" "$GH_LOG"; then run_attempt=2; fi',
        '    case "$id:$WATCH_SCENARIO" in',
        '      4202:404-then-success) if [ "$attempt" -eq 1 ]; then echo "gh: Not Found (HTTP 404)" >&2; exit 1; fi ;;',
        '      4202:502-then-success)',
        '        if [ "$CLOCK_SECONDS" -lt 12 ]; then echo "gh: Bad Gateway (HTTP 502)" >&2; exit 1; fi ;;',
        '      4202:unreadable|4202:abort-retry) echo "gh: Not Found (HTTP 404)" >&2; exit 1 ;;',
        '      4202:unknown-status) printf "unknown\\t\\t1\\n"; exit 0 ;;',
        '      4202:secondary-limit)',
        '        if [ "$attempt" -eq 1 ]; then',
        '          printf "HTTP/2 %s\\r\\nX-RateLimit-Remaining: 50\\r\\n\\r\\n" "$LIMIT_STATUS"',
        '          message="You have exceeded a secondary rate limit"',
        '          if [ "$LIMIT_STATUS" = 403 ]; then echo "gh: $message (HTTP 403)" >&2; else echo "$message"; fi',
        '          exit 1',
        '        fi ;;',
        '      4202:unavailable)',
        '        if [ "$attempt" -le 3 ]; then printf "HTTP/2 503\\r\\nRetry-After: 30\\r\\n\\r\\n"; exit 1; fi ;;',
        '      4202:both-headers)',
        '        if [ "$attempt" -eq 1 ]; then',
        '          reset=$(($(date +%s) + 90))',
        '          printf "HTTP/2 429\\r\\nX-RateLimit-Remaining: 0\\r\\nX-RateLimit-Reset: %s\\r\\nRetry-After: %s\\r\\n\\r\\n" "$reset" "$RETRY_AFTER"',
        '          exit 1',
        '        fi ;;',
        '      4202:rate-limit)',
        '        if [ "$attempt" -eq 1 ]; then',
        '          reset=$(($(date +%s) + 2))',
        '          printf "HTTP/2 403 Forbidden\\r\\nX-RateLimit-Remaining: 0\\r\\nx-ratelimit-reset: %s\\r\\n\\r\\n" "$reset"',
        '          echo "gh: Forbidden (HTTP 403)" >&2; exit 1',
        '        fi ;;',
        '      4202:retry-after)',
        '        if [ "$attempt" -eq 1 ]; then echo "gh: Not Found (HTTP 404)" >&2; exit 1; fi',
        '        if [ "$attempt" -eq 2 ]; then printf "HTTP/2 429\\r\\nRetry-After: 1\\r\\n\\r\\n"; exit 1; fi ;;',
        '      *:long-running)',
        '        if [ "$attempt" -le 5 ]; then printf "in_progress\\t\\t1\\n"; exit 0; fi ;;',
        '      4202:poll-then-fail)',
        '        if [ "$attempt" -eq 1 ]; then printf "in_progress\\t\\t1\\n"; else printf "completed\\tfailure\\t%s\\n" "$run_attempt"; fi',
        '        exit 0 ;;',
        '      4202:cancelled) printf "completed\\tcancelled\\t1\\n"; exit 0 ;;',
        '      4202:failed-second) printf "completed\\tfailure\\t2\\n"; exit 0 ;;',
        '      4202:rerun-502|4202:rerun-limit)',
        '        if [ "$run_attempt" = 1 ]; then printf "completed\\tfailure\\t1\\n"; exit 0; fi',
        '        if [ "$WATCH_SCENARIO" = rerun-limit ] && [ "$attempt" -eq 2 ]; then',
        '          echo "gh: API rate limit exceeded (HTTP 403)" >&2; exit 1',
        '        fi ;;',
        '      4202:stalled) printf "completed\\tfailure\\t1\\n"; exit 0 ;;',
        '      4202:delayed)',
        '        if [ "$attempt" -le 4 ]; then printf "completed\\tfailure\\t1\\n"; exit 0; fi',
        '        if [ "$attempt" -eq 5 ]; then printf "in_progress\\t\\t2\\n"; exit 0; fi ;;',
        '      4202:abort-rerun|4202:abort-stale)',
        '        if [ "$run_attempt" = 1 ]; then printf "completed\\tfailure\\t1\\n"; exit 0; fi',
        '        if [ "$WATCH_SCENARIO" = abort-stale ]; then printf "completed\\tfailure\\t1\\n"; exit 0; fi',
        '        printf "in_progress\\t\\t2\\n"',
        '        exit 0 ;;',
        '    esac',
        '    if [ "$WATCH_RESULT" = 0 ]; then printf "HTTP/2 200 OK\\r\\nX-RateLimit-Remaining: 50\\r\\n\\r\\ncompleted\\tsuccess\\t%s\\n" "$run_attempt"; exit 0; fi',
        '    if [ "$id" = 4201 ]; then',
        '      if [ "$run_attempt" = 1 ]; then',
        '        read -r ready <&5',
        '        read -r ready <&5',
        '      else',
        '        echo "4201 failed again" >> "$GH_LOG"',
        '      fi',
        '      printf "completed\\tfailure\\t%s\\n" "$run_attempt"; exit 0',
        '    fi',
        '    exec "$GH_LOG.block" "watch $id"',
        '  ;;',
        '  "run view")',
        '    if [ "$3" = 4200 ] && [ -n "$VIEW_ERROR" ]; then echo "$VIEW_ERROR" >&2; exit 1; fi',
        '    if [ "$3" = 4201 ] && [ "$WATCH_RESULT" = 1 ]; then echo failure; fi',
        '    if [ "$3" = 4202 ] && [ "$WATCH_SCENARIO" = abort-stale ]; then echo failure; fi',
        '  ;;',
        '  "run cancel")',
        '    if [ "$3" = 4200 ] && [ "$RETRY_CANCEL" = true ]; then',
        '      if [ "$(grep -c "^run cancel 4200$" "$GH_LOG")" -lt 3 ]; then echo "gh: Not Found (HTTP 404)" >&2; exit 1; fi',
        '    fi',
        '  ;;',
        '  *) exit 2 ;;',
        'esac'
      ].join('\n'), { mode: 0o755 });
      writeFileSync(join(directory, 'timeout'), [
        '#!/bin/sh',
        '[ "$1:$2" = -k:5s ] || exit 2',
        'shift 3',
        'exec "$@"'
      ].join('\n'), { mode: 0o755 });
      const result = spawnSync('bash', [
        dispatcher,
        workflow, minutes, '@betteroffice/%s-native', ...bindings
      ], {
        cwd: fileURLToPath(new URL('..', import.meta.url)),
        encoding: 'utf8',
        timeout: timeoutSeconds * 1_000,
        env: {
          ...process.env,
          BASH_ENV: clock,
          PATH: `${directory}:${process.env.PATH}`,
          GH_LOG: log,
          GH_REPO: repo,
          SHA: sha,
          GITHUB_SERVER_URL: 'https://github.com',
          GITHUB_RUN_ID: '98',
          GITHUB_RUN_ATTEMPT: '2',
          CHECK_PUBLISHER_FILES: check,
          CANARY_VERSIONS: JSON.stringify(versions),
          DRY_RUN: 'true',
          POST_RESULT: '',
          WATCH_RESULT: '0',
          WATCH_SCENARIO: '',
          RETRY_CANCEL: 'false',
          LIST_DELAY: '0',
          FIRST_LIST_STATUS: '0',
          FIRST_LIST_ERROR: '',
          READ_BLOCK: '',
          READ_DELAY: '0',
          READ_STATUS: '0',
          READ_OUTPUT: '',
          READ_ERROR: '',
          VIEW_ERROR: '',
          DISPATCH_VISIBLE_SECONDS: '4',
          DISPATCH_VISIBLE_INTERVAL_SECONDS: '0',
          DISPATCH_WATCH_RETRY_SECONDS: '3',
          DISPATCH_WATCH_INTERVAL_SECONDS: '1',
          ...env
        }
      });
      expect(result.error).toBeUndefined();
      const calls = readFileSync(log, 'utf8').trim().split('\n').filter(Boolean);
      const readSeconds = (key: string | number) =>
        readFileSync(`${log}.${key}`, 'utf8').split('\n').filter(Boolean).map(Number);
      return {
        status: result.status,
        stdout: result.stdout,
        calls,
        mainPauses: readSeconds('pauses'),
        readTimes: Object.fromEntries(ids.map((id) => [id, readSeconds(id)])),
        posts: calls.filter((call) => call.startsWith('api --method POST')),
        reruns: calls.filter((call) => call.includes('/rerun-failed-jobs')),
        watches: calls.filter((call) => call.endsWith(' --include')),
        cancels: calls.filter((call) => call.startsWith('run cancel '))
      };
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  }

  test('dispatches all three canaries before watching them and succeeds when all succeed', () => {
    const result = dispatch();
    expect(result.status).toBe(0);
    expect(result.calls.slice(0, 3)).toEqual(bindings.map(post));
    expect(result.watches.sort()).toEqual([4200, 4201, 4202].map(watchRun));
    expect(result.cancels).toEqual([]);
    for (const binding of bindings) expect(result.stdout).toContain(`@betteroffice/${binding}-native succeeded`);
  });

  test.each([
    ['HTTP 404', { READ_STATUS: '1', READ_ERROR: 'gh: Not Found (HTTP 404)', READ_OUTPUT: '4200' }],
    ['empty stdout with a warning', { READ_ERROR: 'warning: run ID unavailable' }],
    ['the expected ID on stderr only', { READ_ERROR: '4200' }],
    ['a different numeric ID', { READ_OUTPUT: '9999' }]
  ] as const)('retries %s before watching a run', (_, env) => {
    const result = dispatch({ READ_DELAY: '2', ...env });
    expect(result.status).toBe(0);
    expect(result.calls.filter((call) => call === visibility(4200) || call === watchRun(4200))).toEqual([
      visibility(4200), visibility(4200), visibility(4200), watchRun(4200)
    ]);
    expect(result.stdout).toContain('@betteroffice/docx-native succeeded');
  });

  test('fails a run that stays invisible through the deadline', () => {
    const result = dispatch({
      READ_DELAY: 'always', READ_STATUS: '1', READ_ERROR: 'gh: Not Found (HTTP 404)',
      DISPATCH_VISIBLE_INTERVAL_SECONDS: '1'
    });
    expect(result.status).toBe(1);
    expect(result.calls.filter((call) => call === visibility(4200))).toHaveLength(4);
    expect(result.watches).not.toContain(watchRun(4200));
    expect(result.cancels).toContain('run cancel 4200');
    expect(result.mainPauses).toEqual([]);
    expect(result.stdout).toContain('@betteroffice/docx-native (run 4200) did not become visible');
  }, 10_000);

  test.each([
    'gh: Forbidden (HTTP 403)',
    'gh: Upstream returned HTTP 404 in its response body (HTTP 503)'
  ])('fails a read reporting %s without retrying and still attempts cancellation', (error) => {
    const result = dispatch({ READ_DELAY: '1', READ_STATUS: '1', READ_ERROR: error, VIEW_ERROR: error });
    expect(result.status).toBe(1);
    expect(result.calls.filter((call) => call === visibility(4200))).toEqual([visibility(4200)]);
    expect(result.watches).not.toContain(watchRun(4200));
    expect(result.cancels).toContain('run cancel 4200');
    expect(result.mainPauses).toEqual([]);
    expect(result.stdout).toContain(`@betteroffice/docx-native (run 4200): ${error}`);
  });

  test('stops after a failed POST and cancels both known and recovered runs', () => {
    const result = dispatch({ POST_RESULT: 'failed' });
    expect(result.status).toBe(1);
    expect(result.posts).toEqual(['docx', 'xlsx'].map(post));
    expect(result.watches).toEqual([]);
    expect(result.calls).not.toContain(visibility(4200));
    expect(result.calls).not.toContain(visibility(4201));
    expect(result.cancels).toEqual(['run cancel 4200', 'run cancel 4201']);
    expect(result.mainPauses).toEqual([]);
    expect(result.stdout).toContain('Cancellation requested for @betteroffice/docx-native');
    expect(result.stdout).toContain('Dispatching the publish of @betteroffice/xlsx-native failed');
    expect(result.stdout).toContain('@betteroffice/pptx-native was not dispatched');
  });

  test('recovers the first run when its POST returned no ID', () => {
    const result = dispatch({ POST_RESULT: 'missing', LIST_DELAY: '3' });
    expect(result.status).toBe(1);
    expect(result.posts).toEqual([post('docx')]);
    expect(result.watches).toEqual([]);
    expect(result.calls.filter((call) => call.startsWith('api --paginate '))).toHaveLength(4);
    expect(result.calls).not.toContain(visibility(4200));
    expect(result.cancels).toEqual(['run cancel 4200']);
  });

  test.each([
    ['HTTP 503', '1', 'gh: Service Unavailable (HTTP 503)'],
    ['timeout', '124', '']
  ])('retries recovery after the first listing returns %s', (_, status, error) => {
    const result = dispatch({ POST_RESULT: 'missing', FIRST_LIST_STATUS: status, FIRST_LIST_ERROR: error });
    expect(result.status).toBe(1);
    expect(result.calls.filter((call) => call.startsWith('api --paginate '))).toHaveLength(2);
    expect(result.calls).not.toContain(visibility(4200));
    expect(result.cancels).toEqual(['run cancel 4200']);
  });

  test('fails recovery immediately when the listing returns HTTP 404', () => {
    const error = 'gh: Not Found (HTTP 404)';
    const result = dispatch({ POST_RESULT: 'missing', FIRST_LIST_STATUS: '1', FIRST_LIST_ERROR: error });
    expect(result.status).toBe(1);
    expect(result.calls.filter((call) => call.startsWith('api --paginate '))).toHaveLength(1);
    expect(result.cancels).toEqual([]);
    expect(result.stdout).toContain(error);
  });

  test('recovers from a canary state read returning HTTP 404', () => {
    const result = dispatch({ WATCH_SCENARIO: '404-then-success', DISPATCH_WATCH_INTERVAL_SECONDS: '0' });
    expect(result.status).toBe(0);
    expect(result.posts).toHaveLength(3);
    expect(result.calls.filter(readsState(4202))).toHaveLength(2);
    expect(result.stdout).toContain('@betteroffice/pptx-native succeeded');
    expect(result.cancels).toEqual([]);
  });

  test('retries HTTP 502 within the unreadable window even when the poll interval is longer', () => {
    const result = dispatch({
      WATCH_SCENARIO: '502-then-success',
      DISPATCH_WATCH_INTERVAL_SECONDS: '30',
      DISPATCH_WATCH_RETRY_SECONDS: '25'
    });
    expect(result.status).toBe(0);
    expect(result.readTimes[4202]).toEqual([0, 10, 20]);
  }, 30_000);

  test('waits past stale results for a successful canary retry', () => {
    const result = dispatch({ WATCH_SCENARIO: 'delayed', DISPATCH_WATCH_INTERVAL_SECONDS: '0' });
    expect(result.status).toBe(0);
    expect(result.reruns).toEqual([rerun(4202)]);
    expect(result.calls.filter(readsState(4202))).toHaveLength(6);
    expect(result.stdout).toContain('@betteroffice/pptx-native (run 4202) attempt 1 failed');
    expect(result.stdout).toContain('@betteroffice/pptx-native succeeded');
    expect(result.cancels).toEqual([]);
  });

  test('watches a successful retry after the POST returns HTTP 502', () => {
    const result = dispatch({ WATCH_SCENARIO: 'rerun-502' });
    expect(result.status).toBe(0);
    expect(result.reruns).toEqual([rerun(4202)]);
    expect(result.calls.filter(readsState(4202))).toHaveLength(2);
    expect(result.stdout).toContain('@betteroffice/pptx-native succeeded');
    expect(result.cancels).toEqual([]);
  });

  test('excludes rate limit delays from the retry wait', () => {
    const result = dispatch({
      WATCH_SCENARIO: 'rerun-limit', DISPATCH_WATCH_RETRY_SECONDS: '2', DISPATCH_WATCH_INTERVAL_SECONDS: '2'
    });
    expect(result.status).toBe(0);
    expect(result.reruns).toEqual([rerun(4202)]);
    expect(result.readTimes[4202]).toEqual([0, 0, 2]);
    expect(result.cancels).toEqual([]);
  });

  test('reports the original failure when a retry never starts', () => {
    const result = dispatch({ WATCH_SCENARIO: 'stalled', DISPATCH_WATCH_RETRY_SECONDS: '2' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([rerun(4202)]);
    expect(result.readTimes[4202]).toEqual([0, 0, 1]);
    expect(result.stdout).toContain('@betteroffice/pptx-native watch failed (failure, run 4202)');
  });

  test('fails immediately on a refused retry', () => {
    const result = dispatch({ WATCH_RESULT: '1', WATCH_SCENARIO: 'refused' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([rerun(4201)]);
    expect(result.calls.filter(readsState(4201))).toHaveLength(1);
    expect(result.stdout).toContain('@betteroffice/xlsx-native watch failed (failure, run 4201)');
    expectSiblingCancellation(result);
  });

  test('never retries a run first seen at failed attempt 2', () => {
    const result = dispatch({ WATCH_SCENARIO: 'failed-second' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([]);
    expect(result.calls.filter(readsState(4202))).toHaveLength(1);
    expect(result.stdout).toContain('@betteroffice/pptx-native watch failed (failure, run 4202)');
  });

  test('never retries a cancelled canary', () => {
    const result = dispatch({ WATCH_SCENARIO: 'cancelled' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([]);
    expect(result.stdout).toContain('@betteroffice/pptx-native watch failed (cancelled, run 4202)');
  });

  test('cancels a sibling during attempt 2', () => {
    const result = dispatch({ WATCH_RESULT: '1', WATCH_SCENARIO: 'abort-rerun', DISPATCH_WATCH_INTERVAL_SECONDS: '60' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([rerun(4202), rerun(4201)]);
    expectSiblingCancellation(result);
    expectInterrupted(result.calls, 'sleep 4202 for 60s');
  });

  test('cancels a sibling while its retry still shows completed attempt 1', () => {
    const result = dispatch({ WATCH_RESULT: '1', WATCH_SCENARIO: 'abort-stale', DISPATCH_WATCH_INTERVAL_SECONDS: '60' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([rerun(4202), rerun(4201)]);
    expectSiblingCancellation(result);
    expectInterrupted(result.calls, 'sleep 4202 for 3s');
  });

  test('cancels siblings after the state read confirms a failed run', () => {
    const result = dispatch({ WATCH_RESULT: '1' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([rerun(4201)]);
    expect(result.watches).toHaveLength(4);
    expect(result.calls.filter(readsState(4201))).toHaveLength(2);
    expectSiblingCancellation(result);
    expect(result.stdout).toContain('@betteroffice/xlsx-native watch failed (failure, run 4201)');
    expectInterrupted(result.calls, 'watch 4200');
    expectInterrupted(result.calls, 'watch 4202');
  });

  test('cancels siblings when the run outcome stays unreadable', () => {
    const result = dispatch({ WATCH_SCENARIO: 'unreadable' });
    expect(result.status).toBe(1);
    expect(result.readTimes[4202]).toEqual([0, 1, 2]);
    expect(result.stdout).toContain(
      `::error::@betteroffice/pptx-native (run 4202) could not be read for 3 seconds; its outcome is unknown: https://github.com/${repo}/actions/runs/4202`
    );
    expect(result.stdout).not.toContain('watch failed');
    expect(result.stdout).not.toContain('did not publish');
    expect(result.cancels).toEqual(['run cancel 4200', 'run cancel 4201', 'run cancel 4202']);
    expect(result.mainPauses).toEqual([]);
  });

  test.each([
    ['403', '1', '60'],
    ['429', '90', '90']
  ] as const)('waits at least a minute for a secondary rate limit on HTTP %s', (status, interval, delay) => {
    const result = dispatch({
      WATCH_SCENARIO: 'secondary-limit', LIMIT_STATUS: status,
      DISPATCH_WATCH_INTERVAL_SECONDS: interval, DISPATCH_WATCH_RETRY_SECONDS: '1'
    });
    expect(result.status).toBe(0);
    expect(result.calls).toContain(`sleep ${delay}`);
    expect(result.calls.filter(readsState(4202))).toHaveLength(2);
  });

  test('counts a 503 with Retry-After toward the unreadable window', () => {
    const result = dispatch({ WATCH_SCENARIO: 'unavailable' });
    expect(result.status).toBe(1);
    expect(result.readTimes[4202]).toEqual([0, 1, 2]);
    expect(result.stdout).toContain('could not be read for 3 seconds; its outcome is unknown');
  });

  test.each([
    ['30', '93'],
    ['120', '123']
  ] as const)('waits for the later of quota reset and Retry-After %s plus three seconds', (retry, delay) => {
    const result = dispatch({ WATCH_SCENARIO: 'both-headers', RETRY_AFTER: retry });
    expect(result.status).toBe(0);
    expect(result.calls.filter((call) => call.startsWith('sleep '))).toEqual([`sleep ${delay}`]);
  });

  test('waits past the rate limit reset without consuming the unreadable window', () => {
    const result = dispatch({ WATCH_SCENARIO: 'rate-limit', DISPATCH_WATCH_RETRY_SECONDS: '1' });
    expect(result.status).toBe(0);
    expect(result.readTimes[4202]).toEqual([0, 5]);
    expect(result.stdout).not.toContain('outcome is unknown');
    expect(result.stdout).toContain('@betteroffice/pptx-native succeeded');
    expect(result.cancels).toEqual([]);
  }, 10_000);

  test('pauses an active recovery window for Retry-After', () => {
    const result = dispatch({ WATCH_SCENARIO: 'retry-after', DISPATCH_WATCH_RETRY_SECONDS: '3' });
    expect(result.status).toBe(0);
    expect(result.readTimes[4202]).toEqual([0, 1, 5]);
    expect(result.stdout).not.toContain('outcome is unknown');
  }, 10_000);

  test('fails a stable publish that completes with failure after polling', () => {
    const result = dispatch({ CANARY_VERSIONS: '', WATCH_SCENARIO: 'poll-then-fail' });
    expect(result.status).toBe(1);
    expect(result.reruns).toEqual([rerun(4202)]);
    expect(result.calls.filter(readsState(4202))).toHaveLength(3);
    expect(result.stdout).toContain('@betteroffice/pptx-native did not publish (failure, run 4202)');
    expect(result.cancels).toEqual([]);
  });

  test('treats an unknown run status as unreadable', () => {
    const result = dispatch({ WATCH_SCENARIO: 'unknown-status', DISPATCH_WATCH_RETRY_SECONDS: '2' });
    expect(result.status).toBe(1);
    expect(result.readTimes[4202]).toEqual([0, 1]);
    expect(result.stdout).toContain('@betteroffice/pptx-native (run 4202) could not be read for 2 seconds');
  });

  test('stops a retrying sibling before cancelling canaries', () => {
    const result = dispatch({ WATCH_RESULT: '1', WATCH_SCENARIO: 'abort-retry', DISPATCH_WATCH_RETRY_SECONDS: '6' });
    expect(result.status).toBe(1);
    expectInterrupted(result.calls, 'sleep 4202 for 1s');
    expect(result.stdout).toContain('@betteroffice/xlsx-native watch failed (failure, run 4201)');
    expectSiblingCancellation(result);
    const firstCancel = result.calls.indexOf('run cancel 4200');
    expect(result.calls.slice(0, firstCancel).some(readsState(4202))).toBe(true);
    expect(result.calls.slice(firstCancel).some(readsState(4202))).toBe(false);
  });

  test('recovers from a stable state read returning HTTP 404', () => {
    const result = dispatch({ CANARY_VERSIONS: '', WATCH_SCENARIO: '404-then-success', DISPATCH_WATCH_INTERVAL_SECONDS: '0' });
    expect(result.status).toBe(0);
    expect(result.posts).toHaveLength(3);
    expect(result.calls.filter(readsState(4202))).toHaveLength(2);
    expect(result.cancels).toEqual([]);
  });

  test('defaults to a 60-second watch interval', () => {
    expect(readFileSync(dispatcher, 'utf8')).toContain('watch_interval=${DISPATCH_WATCH_INTERVAL_SECONDS:-60}');
  });

  test('reads each long-running publish at most once per poll interval', () => {
    const result = dispatch({ WATCH_SCENARIO: 'long-running', DISPATCH_WATCH_INTERVAL_SECONDS: '1' });
    expect(result.status).toBe(0);
    for (const times of Object.values(result.readTimes)) expect(times).toEqual([0, 1, 2, 3, 4, 5]);
    expect(result.calls).toHaveLength(bindings.length * (1 + 1 + 6));
    expect(result.cancels).toEqual([]);
  }, 10_000);

  test('cancels siblings when the watch deadline expires', () => {
    const result = dispatch({}, '0');
    expect(result.status).toBe(1);
    expect(result.watches).toEqual([]);
    expect(result.cancels).toEqual(['run cancel 4200', 'run cancel 4201', 'run cancel 4202']);
    expect(result.mainPauses).toEqual([]);
    expect(result.stdout).toContain('timed out after 0 minutes');
  });

  test.each(['request', 'sleep'])('stops a blocked visibility %s promptly after a sibling watch fails', (block) => {
    const result = dispatch({
      WATCH_RESULT: '1', READ_BLOCK: block, READ_DELAY: 'always', READ_STATUS: '1',
      READ_ERROR: 'gh: Not Found (HTTP 404)', DISPATCH_VISIBLE_SECONDS: '6', DISPATCH_VISIBLE_INTERVAL_SECONDS: '6'
    });
    expect(result.status).toBe(1);
    expectInterrupted(result.calls, block === 'sleep' ? 'sleep 4200 for 6s' : 'request 4200');
    expect(result.calls.filter((call) => call === visibility(4200))).toEqual([visibility(4200)]);
    expect(result.watches).not.toContain(watchRun(4200));
    expectSiblingCancellation(result);
    expect(result.stdout).toContain('@betteroffice/xlsx-native watch failed');
  });

  test('retries cancellation when the run is not yet visible', () => {
    const result = dispatch({ POST_RESULT: 'failed', VIEW_ERROR: 'gh: Not Found (HTTP 404)', RETRY_CANCEL: 'true' });
    expect(result.status).toBe(1);
    expect(result.cancels).toEqual(['run cancel 4200', 'run cancel 4200', 'run cancel 4200', 'run cancel 4201']);
    expect(result.mainPauses).toEqual([1, 1]);
    expect(result.stdout).toContain('Cancellation requested for @betteroffice/docx-native');
  });

  test.each([
    [{ CANARY_VERSIONS: '{"docx":"0.7.0"}' }, 'Missing or invalid canary version'],
    [{ DRY_RUN: 'yes' }, 'DRY_RUN must be true or false']
  ] as const)('rejects invalid canary inputs before dispatching', (env, message) => {
    const result = dispatch(env);
    expect(result.status).toBe(1);
    expect(result.calls).toEqual([]);
    expect(result.stdout).toContain(message);
  });
});

describe('native canary workflow', () => {
  const steps = nativePublisher.jobs.publish.steps;
  const stableOnly = "inputs.canary_version == '' && ";
  const canaryOnly = "inputs.canary_version != ''";

  test('pins the native checkout to the requested SHA as before', () => {
    expect(steps[0].with.ref).toBe('${{ inputs.sha }}');
  });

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
      ['Build the font packages', "bun run --filter '@betteroffice/fonts-latin' --filter '@betteroffice/fonts-intl' --filter '@betteroffice/fonts-cjk' build\n(cd packages/fonts && bunx tsdown)\n", undefined],
      ['Build the JS entries', 'bun run --cwd bindings/${{ inputs.binding }}-native --if-present build:js', undefined],
      ['Refuse an npm token', 'if [ -n "$TOKEN" ]; then\n  echo "::error::NPM_TOKEN is set. This workflow publishes through Trusted Publishing only."\n  exit 1\nfi\n', undefined],
      ['Pin workspace dependencies', 'bun scripts/rewrite-workspace-deps.ts', undefined],
      ['Make the root publishable', 'npm pkg delete private', undefined],
      ['Check root contents', 'npm pack --dry-run --json | jq -e --slurpfile manifest package.json \'(["index.js", "index.d.ts"] + [$manifest[0].exports // {} | .. | strings | ltrimstr("./")]) - [.[0].files[].path] == []\'', undefined],
      ['Check the license in every tarball', 'node scripts/check-packed-license.mjs bindings/${{ inputs.binding }}-native', undefined],
      ['Validate packages', 'bunx napi pre-publish --cwd bindings/${{ inputs.binding }}-native --tag-style npm --dry-run --no-gh-release', 'inputs.dry_run'],
      ['Look for the version on npm', 'online=$(node scripts/native-bindings.mjs --online "$BINDING")\necho "online=$online" >> "$GITHUB_OUTPUT"\nif [ "$online" = true ]; then\n  echo "::notice::npm has this version of @betteroffice/$BINDING-native and its platform packages: nothing is uploaded."\nfi\n', '${{ !inputs.dry_run }}'],
      ['Note the npm fallback token', 'if [ "$FALLBACK" = true ]; then echo "npm fallback token present: publishing may use it"; fi\n', '${{ !inputs.dry_run }}'],
      ['Publish packages', 'npm publish --access public', "${{ !inputs.dry_run && steps.npm.outputs.online == 'false' }}"],
      ['Check npm after a failed upload', 'for pause in 0 20 40 60; do\n  sleep "$pause"\n  if [ "$(node scripts/native-bindings.mjs --online "$BINDING")" = true ]; then\n    echo "::notice::npm has this version of @betteroffice/$BINDING-native and its platform packages."\n    exit 0\n  fi\ndone\necho "::error::npm lacks this version of @betteroffice/$BINDING-native or one of its platform packages."\nexit 1\n', "steps.upload.outcome == 'failure'"]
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

describe('canary GitHub API', () => {
  test('allows at least 64 MiB of CLI output and passes through the jq filter', () => {
    const path = 'actions/workflows/release.yml/runs?per_page=100';
    const jq = '.workflow_runs | map(.id)';
    expect(githubApi(path, false, {
      repo: 'owner/repo',
      jq,
      exec: (command, args, options) => {
        expect(command).toBe('gh');
        expect(args).toEqual(['api', '--jq', jq, `repos/owner/repo/${path}`]);
        expect(options.maxBuffer).toBeGreaterThanOrEqual(64 * 1024 * 1024);
        return '[101]';
      }
    })).toEqual([101]);
  });

  test('parses a paginated CLI response larger than 1 MiB', () => {
    const path = 'actions/workflows/release.yml/runs?status=in_progress&per_page=100';
    const pages = [{ workflow_runs: [{ id: 101, name: 'x'.repeat(1024 * 1024) }] }];
    const stdout = JSON.stringify(pages);
    expect(Buffer.byteLength(stdout)).toBeGreaterThan(1024 * 1024);
    expect(githubApi(path, true, {
      repo: 'owner/repo',
      exec: (_command, args) => {
        expect(args).toEqual(['api', '--paginate', '--slurp', `repos/owner/repo/${path}`]);
        return stdout;
      }
    })).toEqual(pages);
  });
});

const recentReleaseRunsPath = /^actions\/workflows\/release\.yml\/runs\?(?:event=(\w+)&)?per_page=100$/;

describe('canary release gates', () => {
  const sha = 'a'.repeat(40);
  const moved = 'b'.repeat(40);
  const env = { GITHUB_REF: 'refs/heads/main', GITHUB_SHA: sha, GITHUB_RUN_ID: '99', CANARY_PARENT: '98/1' };
  const canaryEnv = { ...env, GITHUB_ACTOR: 'github-actions[bot]', BINDING: 'docx' };
  const parent = { id: 98, run_attempt: 1, head_sha: sha, head_branch: 'main', event: 'schedule', path: '.github/workflows/release.yml' };
  const parentPath = `actions/runs/${parent.id}`;
  const ownRun = { id: 99 };
  const nativeRun = { id: 100 };
  const nativeDispatch = { ...nativeRun, head_sha: sha, head_branch: 'main', event: 'workflow_dispatch', actor: { login: 'github-actions[bot]' } };
  const sibling = {
    ...nativeDispatch,
    display_title: `Publish native canary @betteroffice/xlsx-native @ ${sha} (release 98/1, 0.7.0-canary.20261205031700)`
  };
  const dispatchJob = { name: 'Publish the canary', status: 'in_progress', steps: [{ name: 'Dispatch native canaries', status: 'in_progress' }] };
  const comparePath = `compare/main...${sha}`;
  const version = '0.7.0-canary.20261205031700';
  const docx = { name: '@betteroffice/docx', version };
  const fonts = { name: '@betteroffice/fonts', version };
  const planned = [docx, fonts];
  const beforeNative = { nativesPublished: false, view: () => ({}), sleep: () => {} };

  function github({ head = sha, compare = { status: 'identical' }, ci = 'success', gates = ['success'], parentRun = parent, releaseRuns = [parent], nativeRuns = [ownRun], jobs = [dispatchJob], recentRuns = [] }: {
    head?: string;
    compare?: { status?: string; behind_by?: number };
    ci?: string | null;
    gates?: string[];
    parentRun?: typeof parent;
    releaseRuns?: typeof parent[];
    nativeRuns?: ({ id: number } & Partial<typeof sibling>)[];
    jobs?: typeof dispatchJob[];
    recentRuns?: { id: number; event: string }[];
  } = {}) {
    return mock((path: string, paginated = false, options?: { jq?: string }) => {
      if (path === 'git/ref/heads/main') return { object: { sha: head } };
      if (path === comparePath) return compare;
      if (path === `actions/workflows/ci.yml/runs?head_sha=${sha}&branch=main&event=push&per_page=1`) {
        return { workflow_runs: [{ id: 5, conclusion: ci }] };
      }
      if (path === 'actions/runs/5/jobs?filter=all&per_page=100') {
        expect(paginated).toBe(true);
        return [{ jobs: [{ name: 'Route runners', conclusion: 'success' }] }, { jobs: gates.map((conclusion) => ({ name: 'Rust gate', conclusion })) }];
      }
      if (path === parentPath) return parentRun;
      if (path === `${parentPath}/jobs?per_page=100`) return { jobs };
      const recent = recentReleaseRunsPath.exec(path);
      if (recent) {
        const event = recent[1];
        const runs = recentRuns.filter((run) => !event || run.event === event).sort((a, b) => b.id - a.id).slice(0, 100);
        expect(paginated).toBe(false);
        expect(options?.jq).toBe(event ? '.workflow_runs | map(.id)' : '.workflow_runs | map({id, event})');
        return event ? runs.map(({ id }) => id) : runs;
      }
      expect(paginated).toBe(true);
      if (path === 'actions/workflows/release.yml/runs?status=in_progress&per_page=100') return [{ workflow_runs: releaseRuns }];
      if (path === 'actions/workflows/publish-native.yml/runs?status=queued&per_page=100') return [{ workflow_runs: nativeRuns }];
      expect(path).toMatch(/^actions\/workflows\/(release|publish-native)\.yml\/runs\?status=(queued|in_progress|waiting|pending|requested)&per_page=100$/);
      return [{ workflow_runs: [] }];
    });
  }

  const runGit = (args: string[]) => {
    expect(args).toEqual(['rev-parse', 'HEAD']);
    return `${sha}\n`;
  };

  test('checks the full SHA and the latest push CI on that commit', () => {
    expect(() => commitBlocker('abc', github())).toThrow('A full commit SHA is required');
    expect(commitBlocker(sha, github({ ci: 'failure' }))).toContain('failure');
    expect(commitBlocker(sha, github({ ci: null }))).toContain('not finished');
    expect(commitBlocker(sha, github())).toBeUndefined();
  });

  test('keeps the pre-build commit gate pinned to main’s head', () => {
    const api = github({ head: moved, compare: { status: 'behind', behind_by: 2 } });
    expect(commitBlocker(sha, (path) => {
      expect(path).toBe('git/ref/heads/main');
      return api(path);
    })).toContain('main has moved on');
  });

  test('a commit whose CI jobs were skipped for a later one gets no canary, before the build and before publishing', () => {
    expect(commitBlocker(sha, github({ gates: ['skipped'] }))).toBe(`CI on ${sha} was skipped`);
    expect(commitBlocker(sha, github({ gates: [] }))).toBe(`CI on ${sha} was skipped`);
    const api = github({ gates: ['skipped'], head: moved, compare: { status: 'behind', behind_by: 2 }, nativeRuns: [] });
    expect(checkPublish(sha, '98', planned, api, beforeNative)).toBe(`CI on ${sha} was skipped`);
  });

  test('a commit whose gate passed in one attempt of its CI run keeps its canary', () => {
    expect(commitBlocker(sha, github({ gates: ['failure', 'success'] }))).toBeUndefined();
  });

  test('allows publishing when main is two commits ahead', () => {
    const api = github({ head: moved, compare: { status: 'behind', behind_by: 2 }, nativeRuns: [] });
    expect(checkPublish(sha, '98', planned, api, beforeNative)).toBeUndefined();
    expect(api.mock.calls.map(([path]) => path)).toContain(comparePath);
  });

  test('allows publishing when the SHA is identical to main', () => {
    expect(checkPublish(sha, '98', planned, github({ nativeRuns: [] }), beforeNative)).toBeUndefined();
  });

  test.each(['diverged', 'ahead'])('refuses a %s SHA that is not on main', (status) => {
    const api = github({ compare: { status }, nativeRuns: [] });
    expect(checkPublish(sha, '98', planned, api, beforeNative)).toContain('not on main');
    expect(api.mock.calls.map(([path]) => path)).toContain(comparePath);
  });

  test('refuses missing or unexpected compare statuses', () => {
    for (const compare of [{}, { status: 'unknown' }]) {
      const api = github({ compare, nativeRuns: [] });
      expect(checkPublish(sha, '98', planned, api, beforeNative)).toContain('compare');
      expect(api.mock.calls.map(([path]) => path)).toContain(comparePath);
    }
  });

  test('still requires CI success on the SHA being published', () => {
    const api = github({ compare: { status: 'behind' }, ci: 'failure', nativeRuns: [] });
    expect(checkPublish(sha, '98', planned, api, beforeNative)).toBe(`CI on ${sha} is failure`);
  });

  test('refuses after three failed compare reads', () => {
    const delays: number[] = [];
    let attempts = 0;
    const api = (path: string) => {
      expect(path).toBe(comparePath);
      attempts++;
      throw new Error('GitHub unavailable');
    };
    expect(checkPublish(sha, '98', planned, api, { ...beforeNative, sleep: (ms) => { delays.push(ms); } }))
      .toContain('GitHub compare');
    expect(attempts).toBe(3);
    expect(delays).toEqual([2000, 2000]);
  });

  test('refuses the whole set when one package has a newer canary stamp', () => {
    const newer = '0.1.0-canary.20261205031701';
    const reads: string[] = [];
    const view = (name: string, field: string) => {
      expect(field).toBe('dist-tags');
      reads.push(name);
      return name === docx.name ? { canary: newer } : {};
    };
    const api = github({ nativeRuns: [] });
    const reason = checkPublish(sha, '98', planned, api, { ...beforeNative, view });
    expect(reason).toContain(`a newer canary is already published: ${docx.name}@${newer}`);
    expect(reason).toContain(`${docx.name}@${version}`);
    expect(reads).toEqual([docx.name, fonts.name]);
    expect(() => checkPublish(sha, '98', planned, api, { view })).toThrow('a newer canary is already published');
  });

  test('checks platform packages for each planned native root', () => {
    const root = { name: '@betteroffice/docx-native', version };
    const name = `${root.name}-linux-x64-gnu`;
    const newer = '0.7.0-canary.20261205031701';
    const view = mock((pkg: string) => pkg === name ? { canary: newer } : {});
    const reason = checkPublish(sha, '98', [root], github({ nativeRuns: [] }), { ...beforeNative, view });
    expect(reason).toContain(`${name}@${newer}`);
    expect(view.mock.calls.map(([pkg]) => pkg)).toContain(name);
  });

  test('refuses a higher canary base even when its stamp is older', () => {
    const canary = '0.10.0-canary.20261205031659';
    const view = mock((_name: string) => ({ canary }));
    const reason = checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view });
    expect(reason).toContain(`downgrade the canary tag for ${docx.name}`);
    expect(view.mock.calls.map(([name]) => name)).toEqual([docx.name]);
  });

  test('refuses a different canary version with the same stamp', () => {
    const canary = '0.6.0-canary.20261205031700';
    const view = mock((_name: string) => ({ canary }));
    const reason = checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view });
    expect(reason).toContain(`already refers to ${docx.name}@${canary}`);
    expect(view.mock.calls.map(([name]) => name)).toEqual([docx.name]);
  });

  test.each([version, '0.6.0-canary.20261205031659'])('allows the canary tag at %s', (canary) => {
    const view = mock((_name: string) => ({ canary }));
    expect(checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view })).toBeUndefined();
    expect(view.mock.calls.map(([name]) => name)).toEqual([docx.name, fonts.name]);
  });

  test('retries an npm E404 and refuses a newer canary on the next read', () => {
    const canary = '0.7.0-canary.20261205031701';
    let reads = 0;
    const view = (name: string, _field: string, _timeout?: number, allowMissing = true) => {
      if (name !== docx.name) return {};
      if (++reads > 1) return { canary };
      if (!allowMissing) throw Object.assign(new Error('not found'), { stderr: 'npm error code E404' });
    };
    expect(checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view }))
      .toContain(`a newer canary is already published: ${docx.name}@${canary}`);
    expect(reads).toBe(2);
  });

  test.each([true, false])('allows registry absence only after three E404s (all E404: %s)', (allMissing) => {
    let reads = 0;
    const view = (name: string) => {
      if (name === docx.name) return { latest: '0.7.0' };
      if (++reads === 2 && !allMissing) throw new Error('npm unavailable');
      throw Object.assign(new Error('not found'), { code: 'E404' });
    };
    const reason = checkPublish(sha, '98', planned, github({ nativeRuns: [] }), {
      ...beforeNative, view, builtVersion: () => '0.7.0'
    });
    if (allMissing) expect(reason).toBeUndefined();
    else expect(reason).toContain(`Could not read the registry for ${fonts.name}`);
    expect(reads).toBe(3);
  });

  test.each(['', undefined])('refuses after three empty npm dist-tags reads (%s)', (empty) => {
    const view = mock((_name: string, _field: string) => empty);
    const sleep = mock((_ms: number) => {});
    expect(checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view, sleep }))
      .toContain(`Could not read the registry for ${docx.name}`);
    expect(view.mock.calls.map(([name, field]) => [name, field]))
      .toEqual(Array.from({ length: 3 }, () => [docx.name, 'dist-tags']));
    expect(sleep.mock.calls).toEqual([[2000], [2000]]);
  });

  test('compares latest versions numerically and refuses a malformed latest tag', () => {
    const api = github({ nativeRuns: [] });
    const view = mock((_name: string, latest: string) => ({ latest }));
    const reason = (latest: string) => checkPublish(sha, '98', planned, api, {
      ...beforeNative, view: (name) => view(name, latest), builtVersion: () => '1.2.9'
    });
    expect(reason('1.2.10')).toContain(`${docx.name} latest 1.2.10 > 1.2.9 at ${sha}`);
    expect(reason('1.2.9-rc.1')).toBeUndefined();
    expect(reason('1.2.10.0')).toContain(`Could not compare ${docx.name} latest 1.2.10.0 to 1.2.9 at ${sha}`);
    expect(view.mock.calls).toEqual([[docx.name, '1.2.10'], [docx.name, '1.2.9-rc.1'], [fonts.name, '1.2.9-rc.1'], [docx.name, '1.2.10.0']]);
  });

  test.each([['invalid', '0.7.0'], ['0.7.0', 'invalid']])('refuses unparseable versions when latest is %s and the built version is %s', (latest, built) => {
    const api = github({ nativeRuns: [] });
    const view = mock((_name: string) => ({ latest }));
    expect(checkPublish(sha, '98', planned, api, { ...beforeNative, view, builtVersion: () => built }))
      .toContain(`Could not compare ${docx.name} latest ${latest} to ${built} at ${sha}`);
    expect(view.mock.calls.map(([name]) => name)).toEqual([docx.name]);
  });

  test('refuses an unparseable published canary stamp', () => {
    const view = mock((_name: string) => ({ canary: '0.7.0-canary.123' }));
    const reason = checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view });
    expect(reason).toContain(`${docx.name}@0.7.0-canary.123`);
    expect(view.mock.calls.map(([name]) => name)).toEqual([docx.name]);
  });

  test('refuses after three failed registry reads for a package', () => {
    const reads: string[] = [];
    const delays: number[] = [];
    const view = (name: string) => {
      reads.push(name);
      throw new Error('npm unavailable');
    };
    const reason = checkPublish(sha, '98', planned, github({ nativeRuns: [] }), { ...beforeNative, view, sleep: (ms) => { delays.push(ms); } });
    expect(reason).toContain(`registry for ${docx.name}`);
    expect(reads).toEqual([docx.name, docx.name, docx.name]);
    expect(delays).toEqual([2000, 2000]);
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
    expect(() => checkNativeContext(sha, env, runGit, github({ releaseRuns: [] }))).toThrow('no longer waiting');
    expect(() => checkNativeContext(sha, env, runGit, github({ nativeRuns: [ownRun, nativeRun] }))).toThrow('native publish');
    expect(() => checkNativeContext(sha, env, runGit, github({ jobs: [] }))).toThrow('no longer waiting');
    expect(() => checkNativeContext(sha, env, runGit, github({ releaseRuns: [{ ...parent, event: 'push' }] }))).toThrow('no longer waiting');
    expect(() => checkNativeContext(sha, env, runGit, github({ releaseRuns: [parent, { ...parent, id: 97 }] }))).toThrow('A release run is in progress');
    expect(() => checkNativeContext(sha, { ...env, GITHUB_REF: 'refs/heads/other' }, runGit, github())).toThrow('on main');
    expect(() => checkNativeContext(sha, env, () => moved, github())).toThrow('on main');
    expect(() => checkNativeContext(sha, env, runGit, github({ ci: 'failure' }))).toThrow('failure');
  });

  test('allows a native canary two commits behind main with a matching parent', () => {
    const api = github({ head: moved, compare: { status: 'behind', behind_by: 2 } });
    expect(checkNativeContext(sha, { ...canaryEnv, GITHUB_SHA: moved }, runGit, api)).toBe(parent.id);
  });

  test.each([
    ['SHA', { head_sha: moved }],
    ['attempt', { run_attempt: 2 }],
    ['workflow', { path: '.github/workflows/ci.yml' }],
    ['branch', { head_branch: 'feature' }]
  ] as const)('refuses a native canary with a mismatched parent %s', (_field, patch) => {
    const api = github({ parentRun: { ...parent, ...patch } });
    expect(() => checkNativeContext(sha, canaryEnv, runGit, api)).toThrow('Canary parent run 98/1');
  });

  test('refuses a native canary after three failed parent reads', () => {
    const fallback = github();
    const delays: number[] = [];
    let attempts = 0;
    const api = (path: string, paginated?: boolean, options?: { jq?: string; timeout?: number }) => {
      if (path !== parentPath) return fallback(path, paginated, options);
      expect(options?.timeout).toBe(10_000);
      attempts++;
      throw new Error('GitHub unavailable');
    };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, api, (ms) => { delays.push(ms); }))
      .toThrow('Could not read the canary parent run 98/1');
    expect(attempts).toBe(3);
    expect(delays).toEqual([2000, 2000]);
  });

  test('refuses a missing or malformed CANARY_PARENT', () => {
    for (const CANARY_PARENT of [undefined, '', '98', '98/0', '98/1/2']) {
      expect(() => checkNativeContext(sha, { ...canaryEnv, CANARY_PARENT }, runGit, github())).toThrow('CANARY_PARENT');
    }
  });

  test('refuses a native canary whose SHA is not on main', () => {
    const api = github({ compare: { status: 'diverged' } });
    expect(() => checkNativeContext(sha, canaryEnv, runGit, api)).toThrow('not on main');
    expect(api.mock.calls.map(([path]) => path)).toContain(comparePath);
  });

  test('refuses a native canary after three failed compare reads', () => {
    const reads: string[] = [];
    const api = (path: string) => {
      reads.push(path);
      throw new Error('GitHub unavailable');
    };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, api, beforeNative.sleep)).toThrow('GitHub compare');
    expect(reads).toEqual([comparePath, comparePath, comparePath]);
  });

  test('allows sibling native canaries dispatched at different later main commits', () => {
    const xlsx = { ...sibling, head_sha: moved };
    const pptx = { ...sibling, id: 101, head_sha: 'c'.repeat(40), display_title: sibling.display_title.replace('xlsx', 'pptx').replace('0.7.0', '0.6.1') };
    const api = github({ head: pptx.head_sha, compare: { status: 'behind', behind_by: 2 }, nativeRuns: [xlsx, pptx] });
    for (const [binding, run] of [['xlsx', xlsx], ['pptx', pptx]] as const) {
      const siblingEnv = { ...canaryEnv, BINDING: binding, GITHUB_RUN_ID: String(run.id), GITHUB_SHA: run.head_sha };
      expect(checkNativeContext(sha, siblingEnv, runGit, api)).toBe(parent.id);
    }
  });

  test.each(['github-actions[bot]', 'maintainer'])('an active stable publish from %s blocks a native canary', (login) => {
    const stable = { ...nativeDispatch, actor: { login }, display_title: `Publish native package @betteroffice/xlsx-native @ ${sha}` };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ nativeRuns: [ownRun, sibling, { ...stable, id: 101 }] }))).toThrow('native publish');
  });

  test('a native canary with a different title commit blocks this canary', () => {
    const other = { ...sibling, display_title: sibling.display_title.replace(sha, moved) };
    expect(() => checkNativeContext(sha, canaryEnv, runGit, github({ nativeRuns: [ownRun, other] }))).toThrow('native publish');
  });

  test.each(['97/1', '98/2'])('a native canary dispatched by parent %s blocks this canary', (parentRef) => {
    const other = { ...sibling, head_sha: moved, display_title: sibling.display_title.replace('98/1', parentRef) };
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

  const root = { name: '@betteroffice/docx-native', version, directory: fileURLToPath(new URL('../bindings/docx-native', import.meta.url)) };
  const platformName = `${root.name}-linux-x64-gnu`;
  const readNativeVersion = () => '{"version":"0.7.0"}';

  test.each([root.name, platformName])('refuses native uploads when %s has a newer canary stamp', (name) => {
    const newer = '0.1.0-canary.20261205031701';
    const view = mock((pkg: string) => pkg === name ? { canary: newer } : {});
    expect(() => checkNativeUpload(sha, parent.id, () => parent.id, { root, view }))
      .toThrow(`a newer canary is already published: ${name}@${newer}`);
    expect(view.mock.calls.map(([pkg]) => pkg)).toContain(name);
  });

  test('allows native uploads with equal or absent canary stamps', () => {
    const reads: string[] = [];
    const view = (name: string) => {
      reads.push(name);
      if (name === root.name) return { canary: version };
      if (name === platformName) return { latest: '0.7.0' };
      return {};
    };
    expect(() => checkNativeUpload(sha, parent.id, () => parent.id, { root, view, runGit: readNativeVersion })).not.toThrow();
    expect(reads).toHaveLength(9);
    expect(reads).toContain(root.name);
    expect(reads).toContain(platformName);
  });

  test('refuses native uploads after three failed registry reads', () => {
    let attempts = 0;
    const view = (name: string) => {
      if (name !== platformName) return {};
      attempts++;
      throw new Error('npm unavailable');
    };
    expect(() => checkNativeUpload(sha, parent.id, () => parent.id, { root, view, sleep: beforeNative.sleep }))
      .toThrow(`Could not read the registry for ${platformName}`);
    expect(attempts).toBe(3);
  });

  test('fails a blocked final gate and identifies the published native versions', () => {
    const version = '0.7.0-canary.20261205031700';
    const nativePlan = ['docx', 'pptx', 'xlsx'].map((binding) => ({ name: `@betteroffice/${binding}-native`, version }));
    const run = () => checkPublish(sha, '98', nativePlan, github({ recentRuns: [{ id: 101, event: 'schedule' }] }));
    expect(run).toThrow('A later release run exists');
    expect(run).toThrow(nativePlan.map(({ name }) => `${name}@${version}`).join(', '));
    expect(() => checkPublish(sha, '98', nativePlan, github({ nativeRuns: [nativeRun] }))).toThrow('A release run is in progress');
    expect(checkPublish(sha, '98', undefined, github({ nativeRuns: [nativeRun] }))).toBe('A release run is in progress');
    expect(checkPublish(sha, '98', nativePlan, github({ nativeRuns: [nativeRun] }), beforeNative)).toBe('A release run is in progress');
    expect(checkPublish(sha, '98', nativePlan, github({ nativeRuns: [] }), { view: beforeNative.view })).toBeUndefined();
  });

  const laterPushRuns = Array.from({ length: 100 }, (_, index) => ({ id: index + 100, event: 'push', status: 'completed' }));

  test.each(['schedule', 'workflow_dispatch'])('allows later pushes and refuses a later %s release run', (event) => {
    const pushes = github({ nativeRuns: [], recentRuns: laterPushRuns });
    const withCanary = github({ nativeRuns: [], recentRuns: [...laterPushRuns.slice(0, 1), { id: 99, event }] });
    expect(checkPublish(sha, '98', planned, pushes, beforeNative)).toBeUndefined();
    expect(checkPublish(sha, '98', planned, withCanary, beforeNative)).toBe('A later release run exists');
    expect(pushes.mock.calls.map(([path]) => path).filter((path) => recentReleaseRunsPath.test(path))).toEqual([
      'actions/workflows/release.yml/runs?event=schedule&per_page=100',
      'actions/workflows/release.yml/runs?event=workflow_dispatch&per_page=100'
    ]);
    expect(withCanary.mock.calls.map(([path]) => path)).toContain(`actions/workflows/release.yml/runs?event=${event}&per_page=100`);
  });

  test('refuses a later schedule run behind 100 later completed push runs', () => {
    const api = github({ nativeRuns: [], recentRuns: [...laterPushRuns, { id: 99, event: 'schedule' }] });
    expect(checkPublish(sha, '98', planned, api, beforeNative)).toBe('A later release run exists');
    expect(api.mock.calls.map(([path]) => path)).toContain('actions/workflows/release.yml/runs?event=schedule&per_page=100');
  });

  test.each(['schedule', 'workflow_dispatch'])('throws on the first failed later %s read', (event) => {
    const fallback = github({ nativeRuns: [] });
    const error = new Error('GitHub unavailable');
    let reads = 0;
    expect(() => checkPublish(sha, '98', planned, (path, paginated, options) => {
      if (path !== `actions/workflows/release.yml/runs?event=${event}&per_page=100`) return fallback(path, paginated, options);
      reads++;
      throw error;
    }, beforeNative)).toThrow(error);
    expect(reads).toBe(1);
  });

  test('passes the publish gate with more than 1 MiB of release run IDs', () => {
    const repo = 'owner/repo';
    const runsPath = 'actions/workflows/release.yml/runs?event=schedule&per_page=100';
    const runs = Array.from({ length: 100_000 }, (_, index) => 10_000_000_000 + index);
    const stdout = JSON.stringify(runs);
    const bytes = Buffer.byteLength(stdout);
    expect(bytes).toBeGreaterThan(1024 * 1024);

    const responses = github({ releaseRuns: [], nativeRuns: [] });
    let runsQueries = 0;
    const api: typeof githubApi = (path, paginated, options) => githubApi(path, paginated, {
      ...options,
      repo,
      exec: (command, args, execOptions) => {
        if (path !== runsPath) return JSON.stringify(responses(path, paginated, options));
        runsQueries++;
        expect(command).toBe('gh');
        expect(args).toEqual(['api', '--jq', '.workflow_runs | map(.id)', `repos/${repo}/${runsPath}`]);
        expect(execOptions.maxBuffer ?? 1024 * 1024).toBeGreaterThanOrEqual(bytes);
        return stdout;
      }
    });

    expect(checkPublish(sha, String(runs.at(-1)), undefined, api)).toBeUndefined();
    expect(runsQueries).toBe(1);
  });

  test.each(['JS', 'native'])('checks the %s registry once before uploading the set', (kind) => {
    const native = kind === 'native';
    const set = native ? nativePublishOrder(root, [{ name: platformName, version }]) : planned;
    const pkg = native ? root.name : docx.name;
    const api = github({ nativeRuns: [] });
    const checkContext = () => parent.id;

    for (const failAt of [1, 2]) {
      const uploads: string[] = [];
      const registryReads: number[] = [];
      const contextChecks: number[] = [];
      let time = 0;
      const view = (name: string, field: string, timeout?: number) => {
        if (field !== 'dist-tags') return;
        if (name === pkg && timeout === 10_000) {
          registryReads.push(uploads.length);
          if (registryReads.length >= failAt) throw new Error('npm unavailable');
        }
        return { latest: '0.6.1', canary: uploads.length ? version : undefined };
      };
      const options = {
        view, sleep: (ms: number) => { time += ms; }, now: () => time,
        upload: (args: string[]) => uploads.push(args[1]),
        readManifest: (path: string) => ({
          ...planned.find(({ name }) => path.endsWith(`${name.slice(1).replace('/', '-')}-${version}.tgz`)), gitHead: sha
        }),
        beforeSetUpload: () => native
          ? checkNativeUpload(sha, parent.id, checkContext, { root, view, sleep: beforeNative.sleep, runGit: readNativeVersion })
          : checkPublish(sha, '98', planned, api, { view, sleep: beforeNative.sleep, builtVersion: () => '0.6.1' }),
        beforeUpload: () => {
          contextChecks.push(uploads.length);
          if (native) checkNativeUpload(sha, parent.id, checkContext);
          else checkPublish(sha, '98', planned, api, { skipRegistry: true });
        }
      };
      const publish = () => native
        ? publishTarballs('/artifact', set, options, true)
        : publishCanaries('/artifact', set, sha, options);

      if (failAt === 1) {
        expect(publish).toThrow(`Could not read the registry for ${pkg}`);
        expect(registryReads).toEqual([0, 0, 0]);
        expect(contextChecks).toEqual([]);
        expect(uploads).toEqual([]);
      } else {
        expect(publish).not.toThrow();
        expect(registryReads).toEqual([0]);
        expect(contextChecks).toEqual([0, 1]);
        expect(uploads).toHaveLength(2);
      }
    }
  });

  const uploadBlockers: [string, NonNullable<Parameters<typeof github>[0]>, string][] = [
    ['the SHA is no longer on main', { compare: { status: 'diverged' } }, `${sha} is not on main (diverged)`],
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

describe('canary path with main moving', () => {
  function canaryFixture() {
    const sha = 'a'.repeat(40);
    const stamp = '20261209003000';
    const newer = '0.9.0-canary.20261209003001';
    const destination = '/artifact';
    const bindings = ['docx', 'xlsx', 'pptx'];
    const names = bindings.map((binding) => `@betteroffice/${binding}-native`);
    const workspaces = workspaceEntries();
    const manifests = new Map(workspaces.map(({ manifest }) => [manifest.name as string, manifest] as const));
    const builtVersions = new Map(workspaces.map(({ manifest }) => [manifest.name as string, manifest.version as string] as const));
    const docx = '@betteroffice/docx';
    const docxAtBuild = builtVersions.get(docx)!;
    const docxMajor = Number(docxAtBuild.split('.')[0]);
    const newerLatest = `${docxMajor + 1}.0.0`;
    const plan = canarySet(workspaces.map(({ directory, manifest }) => ({
      directory, manifest: { ...manifest, version: `${manifest.name === docx ? `${docxMajor + 2}.0.0` : manifest.version}-canary.${stamp}` }
    })), new Set(names));
    const natives = bindings.map((binding, index) => {
      const root = plan.find(({ name }) => name === names[index])!;
      const platforms = tarballFolders(root.directory).slice(1).map((directory) => {
        const { name, version } = JSON.parse(readFileSync(join(directory, 'package.json'), 'utf8'));
        builtVersions.set(name, version);
        return { directory, version: root.version, name: name as string };
      });
      return { binding, root, platforms, packages: nativePublishOrder(root, platforms) };
    });
    const all = [...plan.filter(({ name }) => !names.includes(name)), ...natives.flatMap(({ packages }) => packages)];
    const tarballs = new Map(all.map((pkg) => [
      join(destination, 'tarballs', `${pkg.name.slice(1).replace('/', '-')}-${pkg.version}.tgz`), pkg
    ] as const));
    const xlsxPlatforms = natives.find(({ binding }) => binding === 'xlsx')!.platforms;
    const repo = fileURLToPath(new URL('..', import.meta.url));
    const nativeManifestVersions = new Map(natives.flatMap(({ packages }) => packages.map(({ directory, name }) => [
      `${sha}:${relative(repo, join(directory, 'package.json'))}`, builtVersions.get(name)
    ] as const)));

    function createWalk({ diverged = false, laterRelease = false, newerJs, newerNative, newerNativeLatest, stablePublished = false, failXlsxUpload = false }: {
      diverged?: boolean; laterRelease?: boolean; newerJs?: string; newerNative?: string;
      newerNativeLatest?: { name: string; version: string }; stablePublished?: boolean; failXlsxUpload?: boolean;
    } = {}) {
      const parent = {
        id: 98, run_attempt: 0, head_sha: sha, head_branch: 'main', event: 'schedule', path: '.github/workflows/release.yml'
      };
      const parentPath = `actions/runs/${parent.id}`;
      const actor = 'github-actions[bot]';
      const main = [diverged ? 'b'.repeat(40) : sha];
      let nextRunId = parent.id + 1;
      const pushRuns: { id: number; event: string; status: string; head_sha: string }[] = [];
      const advanceMain = () => {
        const head = main.length.toString(16).padStart(40, '0');
        main.push(head);
        pushRuns.push({ id: nextRunId++, event: 'push', status: 'completed', head_sha: head });
        return head;
      };
      let dispatchStatus = 'queued';
      let dispatchConclusion: 'success' | 'failure' | undefined;
      type NativeRun = {
        id: number; head_sha: string; head_branch: string; actor: { login: string };
        event: string; display_title: string; status: 'in_progress' | 'completed';
        conclusion?: 'success' | 'failure' | 'cancelled';
      };
      const dispatched: NativeRun[] = [];
      const api = (path: string, paginated = false) => {
        if (path === `compare/main...${sha}`) {
          const index = main.indexOf(sha);
          if (index < 0) return { status: 'diverged' };
          const behind = main.length - index - 1;
          return { status: behind ? 'behind' : 'identical', behind_by: behind };
        }
        if (path === 'git/ref/heads/main') return { object: { sha: main.at(-1) } };
        if (path === `actions/workflows/ci.yml/runs?head_sha=${sha}&branch=main&event=push&per_page=1`) {
          return { workflow_runs: [{ id: 5, conclusion: 'success' }] };
        }
        if (path === 'actions/runs/5/jobs?filter=all&per_page=100') {
          return [{ jobs: [{ name: 'Rust gate', conclusion: 'success' }] }];
        }
        if (path === parentPath) return parent;
        if (path === `${parentPath}/jobs?per_page=100`) return { jobs: [{
          name: 'Publish the canary', status: 'in_progress',
          steps: [{ name: 'Dispatch native canaries', status: dispatchStatus, conclusion: dispatchConclusion }]
        }] };
        const recent = recentReleaseRunsPath.exec(path);
        if (recent) {
          const runs = [parent, ...pushRuns];
          if (laterRelease) runs.push({ ...parent, id: nextRunId });
          return runs.filter(({ event }) => event === recent[1]).map(({ id }) => id);
        }
        expect(paginated).toBe(true);
        expect(path).toMatch(/^actions\/workflows\/(release|publish-native)\.yml\/runs\?status=(queued|in_progress|waiting|pending|requested)&per_page=100$/);
        if (path.includes('status=in_progress')) {
          if (path.includes('/release.yml/')) return [{ workflow_runs: [parent] }];
          return [{ workflow_runs: dispatched.filter(({ status }) => status === 'in_progress') }];
        }
        return [{ workflow_runs: [] }];
      };
      const readNativeManifest = mock((args: string[]) => {
        const [command, manifest = ''] = args;
        expect(command).toBe('show');
        expect(nativeManifestVersions.has(manifest)).toBe(true);
        return JSON.stringify({ version: nativeManifestVersions.get(manifest) });
      });
      const runGit = (args: string[]) => {
        expect(args).toEqual(['rev-parse', 'HEAD']);
        return `${sha}\n`;
      };
      const tags = new Map<string, string>();
      const latestTags = new Map(builtVersions);
      if (newerJs) tags.set(newerJs, newer);
      if (stablePublished) latestTags.set(docx, newerLatest);
      const uploads: string[] = [];
      const uploadAttempts: string[] = [];
      const digestReads: string[] = [];
      const tarballReads: string[] = [];
      const published = new Map<string, { version: string; integrity: string }>();
      const packedBytes = (path: string) => Buffer.from(path);
      let time = 0;
      const options = {
        view: mock((spec: string, field: string, _timeout?: number) => {
          if (field === 'dist-tags') return {
            latest: latestTags.get(spec), canary: tags.get(spec)
          };
          if (field === 'dist') {
            digestReads.push(spec);
            return { integrity: published.get(spec)?.integrity };
          }
          expect(field).toBe('version');
          return published.get(spec)?.version;
        }),
        upload: (args: string[]) => {
          expect(args[0]).toBe('publish');
          expect(args.slice(2)).toEqual(['--tag', 'canary', '--access', 'public', '--provenance']);
          const { name, version } = tarballs.get(args[1])!;
          const spec = `${name}@${version}`;
          uploadAttempts.push(spec);
          if (failXlsxUpload && parent.run_attempt === 1 && name === xlsxPlatforms[3]!.name) {
            throw new Error('ENEEDAUTH');
          }
          const integrity = `sha512-${createHash('sha512').update(packedBytes(args[1])).digest('base64')}`;
          uploads.push(spec);
          published.set(spec, { version, integrity });
          tags.set(name, version);
        },
        readTarball: (path: string) => {
          const { name, version } = tarballs.get(path)!;
          tarballReads.push(`${name}@${version}`);
          return packedBytes(path);
        },
        readManifest: (path: string) => {
          const { name, version } = tarballs.get(path)!;
          return pinToCanaries({ ...manifests.get(name), name, version, gitHead: sha }, plan);
        },
        sleep: (ms: number) => { time += ms; },
        now: () => time
      };
      const runId = String(parent.id);
      const gate = (nativesPublished: boolean, skipRegistry = false) =>
        checkPublish(sha, runId, plan, api, { ...options, nativesPublished, skipRegistry });
      const finishDispatch = (failedRun?: number) => {
        dispatchStatus = 'completed';
        dispatchConclusion = failedRun === undefined ? 'success' : 'failure';
        for (const run of dispatched.filter(({ status }) => status === 'in_progress')) {
          run.status = 'completed';
          run.conclusion = failedRun === undefined ? 'success' : run.id === failedRun ? 'failure' : 'cancelled';
        }
      };

      return function runAttempt() {
        const parentRef = `${runId}/${++parent.run_attempt}`;
        dispatchStatus = 'queued';
        dispatchConclusion = undefined;
        let stage = 'first gate';
        const result = (reason?: string) => ({
          stage, reason, dispatchConclusion, dispatched: dispatched.map((run) => ({ ...run })), tags: new Map(tags),
          uploads: [...uploads], uploadAttempts: [...uploadAttempts], digestReads: [...digestReads], tarballReads: [...tarballReads],
          registryReads: [...options.view.mock.calls], nativeManifestReads: [...readNativeManifest.mock.calls]
        });
        advanceMain();
        const firstBlocker = gate(false);
        if (firstBlocker) return result(firstBlocker);

        dispatchStatus = 'in_progress';
        const runs = natives.map((native) => {
          const head = advanceMain();
          const { binding, root } = native;
          const run: NativeRun = {
            id: nextRunId++, head_sha: head, head_branch: 'main', actor: { login: actor }, status: 'in_progress',
            event: 'workflow_dispatch', display_title: `Publish native canary ${root.name} @ ${sha} (release ${parentRef}, ${root.version})`
          };
          dispatched.push(run);
          const env = { GITHUB_REF: 'refs/heads/main', GITHUB_SHA: run.head_sha, GITHUB_RUN_ID: String(run.id),
            GITHUB_ACTOR: actor, BINDING: binding, CANARY_PARENT: parentRef };
          return { native, run, env };
        });
        const publishOrder = failXlsxUpload && parent.run_attempt === 1 ? [runs[1]!, runs[0]!, runs[2]!] : runs;
        for (const { native: { binding, root, platforms, packages }, run, env } of publishOrder) {
          const checkContext = (commit: string) => checkNativeContext(commit, env, runGit, api, options.sleep);
          stage = `pack ${binding}`;
          advanceMain();
          const packedParent = checkContext(sha);
          checkNativeVersion(manifests.get(root.name), root.version, packedParent, plan);
          checkNativePins({ ...root, optionalDependencies: Object.fromEntries(platforms.map(({ name, version }) => [name, version])) }, platforms, root.version);
          checkPublishable(packages, sha, (entry) => ({ ...entry, gitHead: sha }));

          stage = `publish ${binding}`;
          advanceMain();
          if (newerNative === root.name) tags.set(root.name, newer);
          if (newerNativeLatest && packages.some(({ name }) => name === newerNativeLatest.name)) {
            latestTags.set(newerNativeLatest.name, newerNativeLatest.version);
          }
          try {
            publishTarballs(destination, packages, {
              ...options,
              beforeSetUpload: () => checkNativeUpload(sha, packedParent, checkContext, { ...options, root, runGit: readNativeManifest }),
              beforeUpload: () => { advanceMain(); checkNativeUpload(sha, packedParent, checkContext); }
            }, true);
          } catch (error) {
            finishDispatch(run.id);
            return result((error as Error).message);
          }
        }

        finishDispatch();
        advanceMain();
        expect(gate(true)).toBeUndefined();
        advanceMain();
        publishCanaries(destination, plan, sha, {
          ...options, beforeSetUpload: () => gate(true), beforeUpload: () => { advanceMain(); gate(true, true); }
        });
        stage = 'complete';
        return result();
      };
    }

    return { all, builtVersions, createWalk, docx, docxAtBuild, names, newer, newerLatest, sha, stamp, xlsxPlatforms };
  }

  test('walks both publish gates, the three native publishers and the refusal paths', () => {
    const { all, builtVersions, createWalk, docx, docxAtBuild, names, newer, newerLatest, sha, stamp } = canaryFixture();
    const walk = (settings?: Parameters<typeof createWalk>[0]) => createWalk(settings)();
    const success = walk();
    expect(success.stage).toBe('complete');
    expect(new Set(success.dispatched.map(({ head_sha }) => head_sha)).size).toBe(3);
    expect(success.uploads.sort()).toEqual(all.map(({ name, version }) => `${name}@${version}`).sort());
    expect([...success.tags].sort()).toEqual(all.map(({ name, version }) => [name, version]).sort());
    const fonts = '@betteroffice/fonts';
    expect(success.tags.get(fonts)).toBe(`${builtVersions.get(fonts)}-canary.${stamp}`);

    for (const [settings, reason, stage] of [
      [{ diverged: true }, 'not on main', 'first gate'],
      [{ newerJs: docx }, `a newer canary is already published: ${docx}@${newer}`, 'first gate'],
      [{ stablePublished: true }, `a stable release was published after this canary was built: ${docx} latest ${newerLatest} > ${docxAtBuild} at ${sha}`, 'first gate'],
      [{ laterRelease: true }, 'A later release run exists', 'first gate']
    ] as const) {
      const refusal = walk(settings);
      expect(refusal.stage).toBe(stage);
      expect(refusal.reason).toContain(reason);
      expect(refusal.dispatched).toEqual([]);
      expect(refusal.uploads).toEqual([]);
    }

    const native = walk({ newerNative: names[0] });
    expect(native.stage).toBe('publish docx');
    expect(native.dispatched).toHaveLength(3);
    expect(native.reason).toContain(`a newer canary is already published: ${names[0]}@${newer}`);
    expect(native.uploads).toEqual([]);
  });

  test.each([
    ['@betteroffice/docx-native', 'bindings/docx-native/package.json'],
    ['@betteroffice/docx-native-linux-x64-gnu', 'bindings/docx-native/npm/linux-x64-gnu/package.json']
  ])('uploads nothing when a stable release for %s lands during the native build', (name, manifest) => {
    const { builtVersions, createWalk, sha } = canaryFixture();
    const built = builtVersions.get(name)!;
    const latest = `${Number(built.split('.')[0]) + 1}.0.0`;
    const refusal = createWalk({ newerNativeLatest: { name, version: latest } })();
    expect(refusal.stage).toBe('publish docx');
    expect(refusal.reason).toContain(`${name} latest ${latest} > ${built} at ${sha}`);
    expect(refusal.registryReads.filter(([pkg, field, timeout]) => pkg === name && field === 'dist-tags' && timeout === 10_000))
      .toHaveLength(2);
    expect(refusal.nativeManifestReads).toContainEqual([['show', `${sha}:${manifest}`]]);
    expect(refusal.uploadAttempts).toEqual([]);
    expect(refusal.uploads).toEqual([]);
  });

  test('retries the same canary plan after ENEEDAUTH on the fourth xlsx platform', () => {
    const { all, createWalk, xlsxPlatforms } = canaryFixture();
    const runAttempt = createWalk({ failXlsxUpload: true });
    const platforms = xlsxPlatforms.map(({ name, version }) => `${name}@${version}`);
    const alreadyPublished = platforms.slice(0, 3);

    const failed = runAttempt();
    expect(failed.stage).toBe('publish xlsx');
    expect(failed.reason).toContain(`Failed to publish ${platforms[3]}: ENEEDAUTH`);
    expect(failed.uploadAttempts).toEqual(platforms.slice(0, 4));
    expect(failed.uploads).toEqual(alreadyPublished);
    expect(failed.dispatchConclusion).toBe('failure');
    expect(failed.dispatched.map(({ conclusion }) => conclusion)).toEqual(['cancelled', 'failure', 'cancelled']);
    for (const run of failed.dispatched) expect(run.display_title).toContain('(release 98/1,');

    const retry = runAttempt();
    expect(retry.stage).toBe('complete');
    expect(retry.dispatchConclusion).toBe('success');
    expect(retry.dispatched).toHaveLength(6);
    expect(new Set(retry.dispatched.map(({ id }) => id)).size).toBe(6);
    expect(new Set(retry.dispatched.map(({ head_sha }) => head_sha)).size).toBe(6);
    for (const run of retry.dispatched.slice(3)) expect(run.display_title).toContain('(release 98/2,');
    expect(retry.digestReads).toEqual(alreadyPublished);
    expect(retry.tarballReads).toEqual(alreadyPublished);
    const planned = all.map(({ name, version }) => `${name}@${version}`);
    expect(retry.uploadAttempts.sort()).toEqual([...planned, platforms[3]!].sort());
    expect(retry.uploads.sort()).toEqual(planned.sort());
    expect([...retry.tags].sort()).toEqual(all.map(({ name, version }) => [name, version]).sort());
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

  test('in this repository: the format, React, i18n, font and native packages, agents and the CLI', () => {
    const roots = new Set(NATIVE_PACKAGES.map((path) =>
      JSON.parse(readFileSync(fileURLToPath(new URL(`../${path}/package.json`, import.meta.url)), 'utf8')).name));
    const everyVersionACanary = workspaceEntries().map(({ directory, manifest }) => ({
      directory,
      manifest: { ...manifest, version: `${manifest.version}-canary.1` }
    }));
    const names = canarySet(everyVersionACanary, roots).map(({ name }) => name);
    for (const root of roots) expect(names.indexOf(root)).toBeLessThan(names.indexOf('@betteroffice/agents'));
    expect(names.indexOf('@betteroffice/agents')).toBeLessThan(names.indexOf('@betteroffice/cli'));
    expect(names.sort()).toEqual([
      '@betteroffice/agents', '@betteroffice/cli', '@betteroffice/docx', '@betteroffice/docx-i18n', '@betteroffice/docx-native', '@betteroffice/docx-react',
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
  const currentHeads = [['@x/a', sha], ['@x/b', sha]];
  const scheduledRun = { sha, event: 'schedule', dryRun: false, countAdded: () => 1 };

  test('a scheduled run builds with one new changeset', () => {
    const previousHead = 'b'.repeat(40);
    expect(canaryDecision({ ...scheduledRun, heads: [['@x/a', previousHead]] })).toMatchObject({
      fresh: true, build: true
    });
  });

  test('a scheduled run skips a build when every canary was built from main head', () => {
    expect(canaryDecision({ ...scheduledRun, heads: currentHeads })).toEqual({
      fresh: false, build: false, message: `Every canary was already built from ${sha}.`
    });
  });

  test('a dry run still builds when main is unchanged', () => {
    expect(canaryDecision({ heads: currentHeads, sha, dryRun: true })).toEqual({
      fresh: false, build: true, message: `Every canary was already built from ${sha}.`
    });
  });

  test('a scheduled run builds when a package has no published canary', () => {
    const heads = [['@x/a', sha], ['@betteroffice/agents', undefined]];
    expect(canaryDecision({ ...scheduledRun, heads })).toMatchObject({
      fresh: true, build: true
    });
  });

  test.each([false, true])('an empty plan skips the build with dryRun=%s', (dryRun) => {
    expect(canaryDecision({ heads: [], sha, dryRun })).toEqual({
      fresh: false, build: false, message: 'The canary plan is empty.'
    });
  });
});

describe('canary publishing', () => {
  const polls = ACCEPTED_PACKAGE_PROCESSING_WAIT_MS / 10_000;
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
    tags?: (name: string, read: number, time: number) => { latest?: string; canary?: string } | undefined;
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
    const now = () => time;
    const run = (commit = sha) => publishCanaries('/artifact', set, commit, {
      view: (spec: string, field: string) => {
        if (field === 'version') return existing.includes(spec) ? version : undefined;
        if (field === 'dist') return dist;
        const read = (reads.get(spec) ?? 0) + 1;
        reads.set(spec, read);
        return tags(spec, read, time);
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
      now
    });
    return { run, uploads, reads, sleeps, now };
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
    expect([...reads.values()]).toEqual(Array(3).fill(1 + polls));
  });

  test('fails if latest points at a prerelease after publishing', () => {
    const { run, uploads, sleeps } = publishing([docx], {
      tags: (_name, read) => read === 1 ? { latest } : { latest: version, canary: version }
    });
    expect(run).toThrow(`${docx.name} latest is ${version}, was ${latest}`);
    expect(uploads).toHaveLength(1);
    expect(sleeps).toEqual(Array(polls).fill(10_000));
  });

  test('accepts a canary tag visible 11 minutes after upload', () => {
    const { run, uploads, now } = publishing([docx], {
      tags: (_name, _read, time) => time < 11 * 60_000 ? { latest } : { latest, canary: version }
    });
    expect(run).not.toThrow();
    expect(uploads).toHaveLength(1);
    expect(now()).toBe(11 * 60_000);
  });

  test('reports a stale canary tag after 30 minutes', () => {
    const old = '0.6.0-canary.20261204031700';
    const { run, uploads, now } = publishing([docx], {
      tags: () => ({ latest, canary: old })
    });
    expect(run).toThrow(new Error(`${docx.name}@canary is ${old}, not ${version}`));
    expect(uploads).toHaveLength(1);
    expect(now()).toBe(30 * 60_000);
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
