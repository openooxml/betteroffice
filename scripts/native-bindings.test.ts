import { describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

import { GLIBC_FLOOR } from './glibc-floor.mjs';
import {
  NATIVE_PACKAGES,
  NATIVE_FORMATS,
  bindingVersion,
  pendingPublishNames,
  versionIsOnline,
  platformPackageVersions,
  validateNativeVersions
} from './native-bindings.mjs';

const releaseWorkflow = fileURLToPath(new URL('../.github/workflows/release.yml', import.meta.url));
const publishWorkflow = fileURLToPath(
  new URL('../.github/workflows/publish-native.yml', import.meta.url)
);
const distWorkflow = fileURLToPath(new URL('../.github/workflows/native-dist.yml', import.meta.url));
const isolateObjectsCache = "${{ runner.environment == 'github-hosted' || (github.event_name == 'pull_request' && github.event.pull_request.head.repo.full_name != github.repository) }}";

describe('native package registry', () => {
  const roots = NATIVE_PACKAGES.map((path) =>
    JSON.parse(readFileSync(new URL(`../${path}/package.json`, import.meta.url), 'utf8'))
  );
  const packages = [...roots, ...platformPackageVersions()];
  const versions = new Map<string, string>(packages.map(({ name, version }) => [name, version]));
  const packageName = (url: string) => decodeURIComponent(new URL(url).pathname.slice(1));
  const published = (name: string) => Response.json({ versions: { [versions.get(name)!]: {} } });

  test('registers every native format and platform package', () => {
    expect(NATIVE_FORMATS).toEqual(['docx', 'pptx', 'xlsx']);
    expect(NATIVE_PACKAGES).toEqual(NATIVE_FORMATS.map((format) => `bindings/${format}-native`));
    const platforms = [
      'darwin-arm64',
      'darwin-x64',
      'linux-arm64-gnu',
      'linux-arm64-musl',
      'linux-x64-gnu',
      'linux-x64-musl',
      'win32-arm64-msvc',
      'win32-x64-msvc'
    ];
    expect(
      platformPackageVersions()
        .map(({ name }) => name)
        .sort()
    ).toEqual(
      NATIVE_FORMATS.flatMap((format) =>
        platforms.map((platform) => `@betteroffice/${format}-native-${platform}`)
      ).sort()
    );
    expect(platformPackageVersions()).toHaveLength(NATIVE_PACKAGES.length * 8);
    expect(() => validateNativeVersions()).not.toThrow();
  });

  test('keeps roots private and platform packages public', () => {
    for (const path of NATIVE_PACKAGES) {
      const root = JSON.parse(
        readFileSync(new URL(`../${path}/package.json`, import.meta.url), 'utf8')
      );
      expect(root.private).toBe(true);
      for (const identity of readdirSync(new URL(`../${path}/npm`, import.meta.url))) {
        const platform = JSON.parse(
          readFileSync(new URL(`../${path}/npm/${identity}/package.json`, import.meta.url), 'utf8')
        );
        expect(platform.private).not.toBe(true);
        expect(platform.publishConfig.access).toBe('public');
      }
    }
  });

  test('selects the Node worker variant through a private conditional import', async () => {
    for (const format of ['xlsx', 'pptx', 'docx']) {
      const extension = format === 'docx' ? 'mjs' : 'js';
      const directory = format === 'docx' ? 'yrs' : 'session';
      const core = JSON.parse(readFileSync(new URL(`../packages/${format}/package.json`, import.meta.url), 'utf8'));
      const native = JSON.parse(readFileSync(new URL(`../bindings/${format}-native/package.json`, import.meta.url), 'utf8'));
      const imports = {
        '#session-worker': {
          node: `./dist/sessionWorker.node.${extension}`,
          default: `./dist/sessionWorker.missing.${extension}`,
        },
      };
      expect(core.imports).toEqual(imports);
      expect(native.imports).toEqual(imports);
      const config = JSON.parse(readFileSync(new URL(`../packages/${format}/tsconfig.json`, import.meta.url), 'utf8'));
      expect(config.compilerOptions.paths['#session-worker']).toEqual([`./src/${directory}/sessionWorker.node.ts`]);
      expect(config.compilerOptions.paths['#session-scope']).toBeUndefined();
      const worker = format === 'docx' ? "'yrs/docxWorker" : `${format}SessionWorker`;
      for (const path of [`packages/${format}/tsdown.config.ts`, `bindings/${format}-native/js/tsdown.config.ts`]) {
        const url = new URL(`../${path}`, import.meta.url);
        const build = readFileSync(url, 'utf8');
        const { default: exported } = await import(fileURLToPath(url));
        const configs = [typeof exported === 'function' ? await exported({}) : exported].flat();
        expect(configs.length).toBeGreaterThan(0);
        for (const config of configs) expect(config.external).toContain('#session-worker');
        expect(build).not.toContain('#session-scope');
        expect(build).toContain(`${worker}.node':`);
        expect(build).toContain("'sessionWorker.node':");
        expect(build).toContain("'sessionWorker.missing':");
      }
    }
  });

  test('pins workspace dependencies in native package manifests before packing', () => {
    const root = mkdtempSync(join(tmpdir(), 'native-workspace-deps-'));
    const nativeManifest = join(root, 'bindings/pptx-native/package.json');
    const fontsManifest = join(root, 'packages/fonts/package.json');
    try {
      mkdirSync(join(root, 'bindings/pptx-native'), { recursive: true });
      mkdirSync(join(root, 'packages/fonts'), { recursive: true });
      writeFileSync(fontsManifest, JSON.stringify({ name: '@betteroffice/fonts', version: '0.4.2' }));
      writeFileSync(nativeManifest, JSON.stringify({
        name: '@betteroffice/pptx-native', version: '0.5.1', private: true,
        dependencies: { '@betteroffice/fonts': 'workspace:^' },
      }));
      const result = spawnSync(process.execPath, [fileURLToPath(new URL('./rewrite-workspace-deps.ts', import.meta.url))], {
        cwd: root, encoding: 'utf8',
      });
      expect(result.status).toBe(0);
      const manifest = JSON.parse(readFileSync(nativeManifest, 'utf8'));
      expect(manifest.dependencies).toEqual({ '@betteroffice/fonts': '^0.4.2' });
      expect(manifest.private).toBe(true);
    } finally {
      rmSync(root, { recursive: true, force: true });
    }
  });

  test('a version is online when npm lists its root and every platform package, and no other format is asked for', async () => {
    const own = packages.filter(({ name }) => name.startsWith('@betteroffice/docx-native'));
    expect(own.length).toBeGreaterThan(2);
    const online = async (absent?: string) => {
      const asked: string[] = [];
      const answer = await versionIsOnline('docx', {
        fetchImpl: async (url: string) => {
          const name = packageName(url);
          asked.push(name);
          return name === absent ? Response.json({ versions: {} }) : Response.json({ versions: { [own.find((entry) => entry.name === name)!.version]: {} } });
        }
      });
      if (answer) expect(asked.sort()).toEqual(own.map(({ name }) => name).sort());
      return answer;
    };
    expect(await online()).toBe(true);
    for (const { name } of own) expect(await online(name), name).toBe(false);
    await expect(versionIsOnline('odt')).rejects.toThrow('unknown native format odt');
  });

  test('detects only unpublished root versions', async () => {
    const requested: string[] = [];
    const pending = await pendingPublishNames({
      fetchImpl: async (url: string, options: RequestInit) => {
        const name = packageName(url);
        requested.push(name);
        expect(options.headers).toMatchObject({ Accept: 'application/vnd.npm.install-v1+json' });
        expect(options.signal).toBeInstanceOf(AbortSignal);
        return name === '@betteroffice/pptx-native' || !roots.some((root) => root.name === name)
          ? Response.json({ versions: {} })
          : published(name);
      }
    });
    expect(pending).toEqual(['pptx']);
    expect(requested.sort()).toEqual(packages.map(({ name }) => name).sort());
  });

  test('returns no formats when every root version is published', async () => {
    expect(
      await pendingPublishNames({
        fetchImpl: async (url: string) => published(packageName(url))
      })
    ).toEqual([]);
  });

  const missingSets: [string, string[]][] = [
    ['root name', ['@betteroffice/docx-native']],
    ['platform name', ['@betteroffice/pptx-native-linux-arm64-gnu']],
    ['root names', roots.map(({ name }) => name)],
    ['platform names', platformPackageVersions().map(({ name }) => name)],
    ['root and platform names', packages.map(({ name }) => name)]
  ];

  test.each(missingSets)('reports every missing %s', async (_label, missing) => {
    const requested: string[] = [];
    const failure = await pendingPublishNames({
      fetchImpl: async (url: string) => {
        const name = packageName(url);
        requested.push(name);
        return missing.includes(name)
          ? new Response('{"error":"missing"}', { status: 404 })
          : published(name);
      }
    }).catch((error: Error) => error);
    expect(failure).toBeInstanceOf(Error);
    expect((failure as Error).message).toBe(
      `Missing npm packages: ${requested.filter((name) => missing.includes(name)).join(', ')}. ` +
        'They must be published by hand first (RELEASING.md, "Native packages"), ' +
        'because Trusted Publishing cannot create a package.'
    );
    expect(requested.sort()).toEqual(packages.map(({ name }) => name).sort());
  });

  test.each(['HTTP 503', 'timeout'])('retries a transient registry %s', async (failure) => {
    const target = '@betteroffice/docx-native';
    let attempts = 0;
    const pending = await pendingPublishNames({
      fetchImpl: async (url: string) => {
        const name = packageName(url);
        if (name !== target) return published(name);
        if (++attempts === 1) {
          if (failure === 'timeout') throw new DOMException('registry timed out', 'TimeoutError');
          return new Response('unavailable', { status: 503, headers: { 'Retry-After': '0' } });
        }
        return Response.json({ versions: {} });
      }
    });
    expect(pending).toEqual(['docx']);
    expect(attempts).toBe(2);
  });

  test('persistent registry errors stop release detection after five attempts', async () => {
    for (const failed of ['@betteroffice/docx-native', '@betteroffice/docx-native-linux-x64-gnu']) {
      let attempts = 0;
      await expect(
        pendingPublishNames({
          fetchImpl: async (url: string) => {
            const name = packageName(url);
            if (name !== failed) return published(name);
            attempts += 1;
            return new Response('unavailable', { status: 503, headers: { 'Retry-After': '0' } });
          }
        })
      ).rejects.toThrow(
        `cannot read npm for ${failed}: https://registry.npmjs.org/${encodeURIComponent(failed)} returned 503`
      );
      expect(attempts).toBe(5);
    }
  });
});

describe('native version synchronization', () => {
  test('each native package joins its core fixed release group', () => {
    const config = JSON.parse(
      readFileSync(new URL('../.changeset/config.json', import.meta.url), 'utf8')
    );
    expect(config.privatePackages.version).toBe(true);
    for (const format of NATIVE_FORMATS) {
      const group = config.fixed.find((names: string[]) => names.includes(`@betteroffice/${format}`));
      expect(group).toContain(`@betteroffice/${format}-native`);
      expect(bindingVersion(`bindings/${format}-native`)).toBe(bindingVersion(`packages/${format}`));
    }
  });
});

describe('native package release wiring', () => {
  const release = Bun.YAML.parse(readFileSync(releaseWorkflow, 'utf8')) as any;
  const dispatchStep = release.jobs['native-npm'].steps.find(
    (step: any) => step.name === 'Dispatch a publish per format, then wait for each'
  );
  const publish = Bun.YAML.parse(readFileSync(publishWorkflow, 'utf8')) as any;
  const dist = Bun.YAML.parse(readFileSync(distWorkflow, 'utf8')) as any;
  const ci = Bun.YAML.parse(
    readFileSync(new URL('../.github/workflows/ci.yml', import.meta.url), 'utf8')
  ) as any;
  const packages = Bun.YAML.parse(
    readFileSync(new URL('../.github/workflows/native-packages.yml', import.meta.url), 'utf8')
  ) as any;
  const sha = '9b3f0c1d2e4a5b6c7d8e9f0a1b2c3d4e5f607182';
  const runIds = NATIVE_FORMATS.map((_, index) => 4200 + index);
  const pendingCall = 'pending ["--pending"]';
  const post = (name: string) =>
    `api --method POST -H X-GitHub-Api-Version: 2026-03-10 repos/openooxml/betteroffice/actions/workflows/publish-native.yml/dispatches -f ref=main -f inputs[binding]=${name} -f inputs[sha]=${sha} -F inputs[dry_run]=false --jq .workflow_run_id`;
  const watchRun = (id: number) => `api repos/openooxml/betteroffice/actions/runs/${id} --jq [.status, .conclusion, .run_attempt] | @tsv --include`;
  const rerun = `api --method POST repos/openooxml/betteroffice/actions/runs/${runIds[0]}/rerun-failed-jobs --silent`;
  const watchFinished = 'watch finished';
  const visibility = (id: number) => `api repos/openooxml/betteroffice/actions/runs/${id} --jq .id // empty`;
  const runCalls = (ids: number[]) => ids.flatMap((id) => [visibility(id), watchRun(id)]).sort();

  function dispatch({
    publish = JSON.stringify(NATIVE_FORMATS), pending = publish, pendingStatus = 0, failCheckAt = 0,
    dispatchStatus, visibilityDelay = 0, visibilityError = 'gh: Not Found (HTTP 404)', watchCountBeforeCompletion = 0,
    retry
  }: {
    publish?: string;
    pending?: string;
    pendingStatus?: number;
    failCheckAt?: number;
    dispatchStatus?: number;
    visibilityDelay?: number;
    visibilityError?: string;
    watchCountBeforeCompletion?: number;
    retry?: 'success' | 'stalled';
  } = {}) {
    const directory = mkdtempSync(join(tmpdir(), 'native-dispatch-'));
    try {
      const log = join(directory, 'gh.log');
      writeFileSync(log, '');
      writeFileSync(
        join(directory, 'gh'),
        [
          '#!/bin/sh',
          `echo "$@" >> "${log}"`,
          'case "$*" in',
          '  "api repos/"*/actions/runs/*)',
          '    id=${2##*/}',
          `    if [ "$id" = ${runIds[0]} ] && [ "$(grep -c "^api repos/.*/actions/runs/$id " "${log}")" -le ${visibilityDelay} ]; then`,
          `      echo "${visibilityError}" >&2; exit 1`,
          '    fi',
          '    if [ "$4" = ".id // empty" ]; then echo "$id"; exit 0; fi',
          ...(retry ? [
            `    if [ "$id" = ${runIds[0]} ]; then`,
            `      if [ "${retry}" = success ] && grep -Fqx "${rerun}" "${log}"; then`,
            '        printf "completed\\tsuccess\\t2\\n"',
            '      else',
            '        printf "completed\\tfailure\\t1\\n"',
            '      fi',
            '      exit 0',
            '    fi'
          ] : []),
          ...(watchCountBeforeCompletion ? [
            '    attempts=0',
            `    until [ "$(grep -c " --include$" "${log}")" -eq ${watchCountBeforeCompletion} ]; do`,
            '      attempts=$((attempts + 1))',
            '      [ "$attempts" -le 40 ] || { printf "completed\\tfailure\\t1\\n"; exit 0; }',
            '      sleep 0.05',
            '    done',
            `    echo "${watchFinished} $id" >> "${log}"`
          ] : []),
          '    printf "HTTP/2 200 OK\\r\\n\\r\\ncompleted\\tsuccess\\t1\\n"',
          '    ;;',
          ...NATIVE_FORMATS.map((name, index) => {
            const response = index === 1 && dispatchStatus !== undefined ? `exit ${dispatchStatus}` : `echo ${runIds[index]}`;
            return `  *"inputs[binding]=${name}"*) ${response} ;;`;
          }),
          'esac'
        ].join('\n'),
        { mode: 0o755 }
      );
      writeFileSync(join(directory, 'timeout'), [
        '#!/bin/sh',
        '[ "$1:$2" = -k:5s ] || exit 2',
        'shift 2',
        'case "$1:$3" in',
        '  *s:api) case "${1%s}" in ""|*[!0-9]*) exit 2 ;; esac ;;',
        '  *) exit 2 ;;',
        'esac',
        'shift',
        'exec "$@"'
      ].join('\n'), { mode: 0o755 });
      const check = join(directory, 'check-publisher-files.sh');
      writeFileSync(check, [
        `echo check-publisher-files >> "${log}"`,
        `[ "$(grep -c '^check-publisher-files$' "${log}")" -ne ${failCheckAt} ]`
      ].join('\n'));
      const bindings = join(directory, 'native-bindings.mjs');
      writeFileSync(bindings, [
        "import { appendFileSync } from 'node:fs';",
        `appendFileSync(${JSON.stringify(log)}, 'pending ' + JSON.stringify(process.argv.slice(2)) + '\\n');`,
        `console.log(${JSON.stringify(pending)});`,
        `process.exitCode = ${pendingStatus};`
      ].join('\n'));
      const result = spawnSync('bash', ['-eo', 'pipefail', '-c', dispatchStep.run], {
        cwd: fileURLToPath(new URL('..', import.meta.url)),
        encoding: 'utf8',
        env: {
          ...process.env,
          PATH: `${directory}:${process.env.PATH}`,
          GH_REPO: 'openooxml/betteroffice',
          PUBLISH: publish,
          SHA: sha,
          GITHUB_SERVER_URL: 'https://github.com',
          CHECK_PUBLISHER_FILES: check,
          NATIVE_BINDINGS: bindings,
          CANARY_VERSIONS: '',
          DISPATCH_VISIBLE_SECONDS: '4',
          DISPATCH_VISIBLE_INTERVAL_SECONDS: '0',
          DISPATCH_WATCH_RETRY_SECONDS: '2',
          DISPATCH_WATCH_INTERVAL_SECONDS: retry === 'stalled' ? '1' : '0'
        }
      });
      return { ...result, log: readFileSync(log, 'utf8').trim().split('\n').filter(Boolean) };
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  }

  test('keeps native publishing outside the main release job', () => {
    const job = structuredClone(release.jobs.release);
    const npmCheck = job.steps.find((step: any) => step.name === 'Check npm publish targets');
    expect(npmCheck.env).toEqual({ RELEASE_SKIP_NATIVE: '${{ needs.plan.outputs.skip_native }}' });
    delete npmCheck.env;
    expect(job['timeout-minutes']).toBe(180);
    expect(job.steps.some((step: any) => step.run?.includes('publish-native.yml'))).toBe(false);
    expect(JSON.stringify(job)).not.toContain('withhold');
    expect(JSON.stringify(job)).not.toContain('RELEASE_SKIP_NATIVE');
    const steps = job.steps.map((step: any) => step.name);
    expect(steps.indexOf('Authenticate to crates.io')).toBeGreaterThan(
      steps.indexOf('Detect crates.io bootstrap token')
    );
    expect(steps.indexOf('Authenticate to crates.io')).toBeLessThan(
      steps.indexOf('Check crates.io publish targets')
    );
  });

  test('release gates publishing on the native build matrix for this commit', () => {
    const job = release.jobs['native-build'];
    expect(job.needs).toBe('plan');
    expect(job.if).toBe(
      "needs.plan.outputs.publishing == 'true' && needs.plan.outputs.native != '[]' && needs.plan.outputs.skip_native != 'true'"
    );
    expect(job.strategy).toEqual({
      'fail-fast': false,
      matrix: { binding: '${{ fromJSON(needs.plan.outputs.native) }}' }
    });
    expect(job.uses).toBe('./.github/workflows/native-dist.yml');
    expect(job.with).toEqual({ binding: '${{ matrix.binding }}', sha: '${{ github.sha }}' });
    expect(job.permissions).toEqual({ contents: 'read' });
    expect(job['continue-on-error']).toBeUndefined();
  });

  test('release retries the whole native build matrix once when it did not succeed', () => {
    const job = release.jobs['native-build'];
    const retry = release.jobs['native-build-retry'];
    expect(retry.needs).toEqual(['plan', 'native-build']);
    expect(retry.if).toBe("${{ !cancelled() && needs.native-build.result != 'success' && needs.native-build.result != 'skipped' }}");
    for (const key of ['strategy', 'uses', 'with', 'permissions', 'secrets']) {
      expect(retry[key]).toEqual(job[key]);
    }
    expect(retry['continue-on-error']).toBeUndefined();
  });

  test('publishes held packages after the release and native publishing', () => {
    const job = release.jobs['held-npm'];
    expect(job.needs).toEqual(['plan', 'release', 'native-npm']);
    expect(job.permissions['id-token']).toBe('write');
    expect(job.if).toContain("(needs.native-npm.result == 'skipped' && needs.plan.outputs.skip_native == 'true')");
  });

  test('release dispatches and waits for the dedicated publisher after the native gate passes', () => {
    const job = release.jobs['native-npm'];
    expect(job.needs).toEqual(['plan', 'release', 'native-build', 'native-build-retry']);
    expect(job.if).toBe([
      "${{ !cancelled() && needs.release.result == 'success' && needs.release.outputs.publishing == 'true' &&",
      "needs.plan.outputs.skip_native != 'true' &&",
      "(needs.native-build.result == 'success' ||",
      "needs.native-build-retry.result == 'success' ||",
      "(needs.native-build.result == 'skipped' && needs.plan.outputs.native == '[]')) }}"
    ].join(' '));
    expect(job['runs-on']).toBe('ubuntu-latest');
    expect(job['timeout-minutes']).toBe(225);
    expect(job.permissions).toEqual({ contents: 'read', actions: 'write' });
    const step = dispatchStep;
    expect(step.env.SHA).toBe('${{ github.sha }}');
    expect(step.env.PUBLISH).toBe('${{ needs.release.outputs.native }}');
    expect(release.jobs.release.outputs.native).toBe('${{ needs.plan.outputs.native }}');
    const watch = Number(step.run.match(/dispatch-publishers\.sh publish-native\.yml (\d+)/)?.[1]);
    const build = Math.max(
      ...dist.jobs.bindings.strategy.matrix.platform.map((platform: any) => platform.timeout ?? 45)
    );
    expect(dist.jobs.bindings['timeout-minutes']).toBe('${{ matrix.platform.timeout || 45 }}');
    expect(watch).toBe(215);
    const smoke = Math.max(
      dist.jobs['musl-smoke']['timeout-minutes'],
      dist.jobs['windows-arm64-smoke']['timeout-minutes']
    );
    const stablePublish = Number(publish.jobs.publish['timeout-minutes'].match(/\|\| (\d+) \}\}$/)?.[1]);
    expect(stablePublish).toBe(15);
    expect(watch).toBeGreaterThanOrEqual(2 * (build + smoke) + stablePublish + 20);
    expect(job['timeout-minutes']).toBeGreaterThanOrEqual(watch + 10);
  });

  test('checks publisher files before each native dispatch and watches every run', () => {
    const result = dispatch();
    expect(result.status, result.stderr).toBe(0);
    const calls = [pendingCall, ...NATIVE_FORMATS.flatMap((name) => ['check-publisher-files', post(name)])];
    expect(result.log.slice(0, calls.length)).toEqual(calls);
    expect(result.log.slice(calls.length).sort()).toEqual(runCalls(runIds));
  });

  test('retries a failed stable native publish once', () => {
    const result = dispatch({ retry: 'success' });
    expect(result.status, result.stderr).toBe(0);
    expect(result.log.filter((call) => call.includes('/rerun-failed-jobs'))).toEqual([rerun]);
    expect(result.log.filter((call) => call === watchRun(runIds[0]!))).toHaveLength(2);
    expect(result.log.some((call) => call.startsWith('run cancel '))).toBe(false);
  });

  test('cancels a stable retry that never appears', () => {
    const result = dispatch({ retry: 'stalled' });
    const id = runIds[0]!;
    expect(result.status).toBe(1);
    expect(result.log.filter((call) => call.includes('/rerun-failed-jobs'))).toEqual([rerun]);
    expect(result.log.filter((call) => call === watchRun(id)).length).toBeGreaterThan(1);
    expect(result.stdout).toContain(`@betteroffice/${NATIVE_FORMATS[0]}-native did not publish (failure, run ${id})`);
    expect(result.log.filter((call) => call.startsWith('run cancel '))).toEqual([`run cancel ${id}`]);
  });

  test('waits for the stable native run to appear before watching it', () => {
    const result = dispatch({ pending: JSON.stringify(NATIVE_FORMATS.slice(0, 1)), visibilityDelay: 2 });
    const id = runIds[0]!;
    expect(result.status, result.stderr).toBe(0);
    expect(result.log.slice(3)).toEqual([visibility(id), visibility(id), visibility(id), watchRun(id)]);
  });

  test('dispatches every stable native binding in order before watching any run', () => {
    const result = dispatch({ watchCountBeforeCompletion: runIds.length });
    expect(result.status, result.stderr).toBe(0);
    const dispatchCalls = [
      pendingCall,
      ...NATIVE_FORMATS.flatMap((name) => ['check-publisher-files', post(name)])
    ];
    expect(result.log.slice(0, dispatchCalls.length)).toEqual(dispatchCalls);
    expect(result.log.slice(dispatchCalls.length).sort()).toEqual(
      [...runCalls(runIds), ...runIds.map((id) => `${watchFinished} ${id}`)].sort()
    );
  });

  test('fails a stable native run on its first non-404 read and lets sibling watches finish', () => {
    const error = 'gh: Forbidden (HTTP 403)';
    const result = dispatch({ visibilityDelay: 1, visibilityError: error, watchCountBeforeCompletion: runIds.length - 1 });
    const binding = NATIVE_FORMATS[0]!;
    const [id, ...siblings] = runIds;
    expect(result.status).toBe(1);
    expect(result.stdout).toContain(`::error::Could not read @betteroffice/${binding}-native (run ${id}): ${error}`);
    const dispatchCalls = [pendingCall, ...NATIVE_FORMATS.flatMap((name) => ['check-publisher-files', post(name)])];
    expect(result.log.slice(0, dispatchCalls.length)).toEqual(dispatchCalls);
    expect(result.log.slice(dispatchCalls.length).sort()).toEqual(
      [visibility(id!), ...runCalls(siblings), ...siblings.map((run) => `${watchFinished} ${run}`)].sort()
    );
  });

  test('a native version published since the plan is not dispatched again', () => {
    const result = dispatch({ pending: JSON.stringify(NATIVE_FORMATS.slice(1)) });
    expect(result.status, result.stderr).toBe(0);
    const calls = [pendingCall, ...NATIVE_FORMATS.slice(1).flatMap((name) => ['check-publisher-files', post(name)])];
    expect(result.log.slice(0, calls.length)).toEqual(calls);
    expect(result.log).not.toContain(post(NATIVE_FORMATS[0]!));
  });

  test('a binding the gate did not build is never dispatched', () => {
    const result = dispatch({ publish: JSON.stringify(NATIVE_FORMATS.slice(0, 1)), pending: JSON.stringify(NATIVE_FORMATS) });
    expect(result.status, result.stderr).toBe(0);
    expect(result.log.filter((line) => line.startsWith('api --method POST'))).toEqual([post(NATIVE_FORMATS[0]!)]);
  });

  test('an empty publish list runs no check and dispatches nothing', () => {
    const result = dispatch({ publish: '[]' });
    expect(result.status, result.stderr).toBe(0);
    expect(result.log).toEqual([]);
  });

  test('an empty fresh pending list runs no check and dispatches nothing', () => {
    const result = dispatch({ pending: '[]' });
    expect(result.status, result.stderr).toBe(0);
    expect(result.log).toEqual([pendingCall]);
  });

  test('a failed pending lookup fails before checking publisher files or dispatching', () => {
    const result = dispatch({ pendingStatus: 2 });
    expect(result.status).toBe(2);
    expect(result.log).toEqual([pendingCall]);
  });

  test('a failed publisher file check for the first native binding dispatches and watches nothing', () => {
    const result = dispatch({ failCheckAt: 1 });
    expect(result.status).toBe(1);
    expect(result.stdout).toContain(`::error::Dispatching the publish of @betteroffice/${NATIVE_FORMATS[0]}-native failed.`);
    expect(result.log).toEqual([pendingCall, 'check-publisher-files']);
  });

  test('a failed publisher file check stops native dispatches and still watches the first run', () => {
    const result = dispatch({ failCheckAt: 2 });
    expect(result.status).toBe(1);
    expect(result.stdout).toContain(`::error::Dispatching the publish of @betteroffice/${NATIVE_FORMATS[1]}-native failed.`);
    expect(result.log).toEqual([
      pendingCall, 'check-publisher-files', post(NATIVE_FORMATS[0]!), 'check-publisher-files',
      visibility(runIds[0]!), watchRun(runIds[0]!)
    ]);
  });

  test.each([['returns an error', 1], ['returns an empty run ID', 0]] as const)(
    'other native runs dispatch and are watched when a POST %s', (_, dispatchStatus) => {
      const result = dispatch({ dispatchStatus });
      expect(result.status).toBe(1);
      expect(result.stdout).toContain(`::error::Dispatching the publish of @betteroffice/${NATIVE_FORMATS[1]}-native failed.`);
      const calls = [pendingCall, ...NATIVE_FORMATS.flatMap((name) => ['check-publisher-files', post(name)])];
      expect(result.log.slice(0, calls.length)).toEqual(calls);
      expect(result.log.slice(calls.length).sort()).toEqual(runCalls(runIds.filter((_, index) => index !== 1)));
    }
  );

  test('an invalid publish list fails before dispatch', () => {
    const result = dispatch({ publish: 'invalid' });
    expect(result.status).not.toBe(0);
    expect(result.log).toEqual([]);
  });

  test('publisher is dispatch-only and uses token-free OIDC', () => {
    expect(Object.keys(publish.on)).toEqual(['workflow_dispatch']);
    expect(publish.on.workflow_dispatch.inputs.dry_run.default).toBe(true);
    expect(publish.name).toBe('Publish a native package');
    expect(publish['run-name']).toContain('native package');
    const job = publish.jobs.publish;
    expect(job.needs).toBe('dist');
    expect(job.permissions['id-token']).toBe('write');
    expect(job.environment).toBe('npm-${{ inputs.binding }}');
    const refusal = job.steps.find((step: any) => step.name === 'Refuse an npm token');
    expect(refusal.env.TOKEN).toBe('${{ secrets.NPM_TOKEN }}');
    expect(refusal.run).toContain('[ -n "$TOKEN" ]');
    expect(refusal.run).toContain('NPM_TOKEN');
    expect(refusal.run).toContain('exit 1');
    const validate = job.steps.find((step: any) => step.name === 'Validate packages');
    const upload = job.steps.find((step: any) => step.name === 'Publish packages');
    expect(validate.if).toBe("inputs.canary_version == '' && inputs.dry_run");
    expect(validate.run).toContain('--dry-run --no-gh-release');
    expect(upload.if).toBe("${{ inputs.canary_version == '' && !inputs.dry_run && steps.npm.outputs.online == 'false' }}");
    expect(upload.run).toBe('npm publish --access public');
  });

  test('uploads of one package follow one another, dry runs and canaries never wait for them', () => {
    const { group, ...rest } = publish.jobs.publish.concurrency;
    expect(rest).toEqual({ 'cancel-in-progress': false, queue: 'max' });
    expect(group).toBe("publish-native-${{ (inputs.canary_version != '' || inputs.dry_run) && github.run_id || inputs.binding }}");
    expect(publish.concurrency).toBeUndefined();
    expect(publish.jobs.dist.concurrency).toBeUndefined();
  });

  // Runs the two shell steps around the upload with a stand-in for the look at npm, which answers in turn.
  function aroundUpload(answers: string[], uploadFails: boolean) {
    const steps = publish.jobs.publish.steps;
    const look = steps.find((step: any) => step.id === 'npm');
    const upload = steps.find((step: any) => step.id === 'upload');
    const check = steps.find((step: any) => step.name === 'Check npm after a failed upload');
    expect(steps.indexOf(look)).toBeLessThan(steps.indexOf(upload));
    expect(steps.indexOf(check)).toBe(steps.indexOf(upload) + 1);
    expect([look.env.BINDING, check.env.BINDING]).toEqual(['${{ inputs.binding }}', '${{ inputs.binding }}']);
    expect([look.if, check.if, upload['continue-on-error']]).toEqual([
      "${{ inputs.canary_version == '' && !inputs.dry_run }}", "steps.upload.outcome == 'failure'", true
    ]);
    const directory = mkdtempSync(join(tmpdir(), 'native-publish-'));
    try {
      const tool = (name: string, text: string) => writeFileSync(join(directory, name), `#!/bin/sh\n${text}\n`, { mode: 0o755 });
      tool('sleep', `echo "$1" >> '${join(directory, 'pauses')}'`);
      tool('node', `[ "$*" = 'scripts/native-bindings.mjs --online docx' ] || exit 9
answer=$(head -n 1 '${join(directory, 'answers')}')
sed 1d '${join(directory, 'answers')}' > '${join(directory, 'rest')}'
mv '${join(directory, 'rest')}' '${join(directory, 'answers')}'
[ "$answer" = unreadable ] && exit 1
echo "$answer"`);
      for (const file of ['output', 'pauses']) writeFileSync(join(directory, file), '');
      writeFileSync(join(directory, 'answers'), answers.map((answer) => `${answer}\n`).join(''));
      const step = (run: string) => spawnSync('bash', ['-eo', 'pipefail', '-c', run], {
        encoding: 'utf8',
        env: { PATH: `${directory}:${process.env.PATH}`, BINDING: 'docx', GITHUB_OUTPUT: join(directory, 'output') }
      }).status;
      if (step(look.run) !== 0) return { uploads: 0, green: false };
      if (readFileSync(join(directory, 'output'), 'utf8') === 'online=true\n') return { uploads: 0, green: true };
      expect(readFileSync(join(directory, 'output'), 'utf8')).toBe('online=false\n');
      return { uploads: 1, green: !uploadFails || step(check.run) === 0 };
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  }

  test.each([
    ['a version that npm lacks is uploaded', ['false'], false, { uploads: 1, green: true }],
    ['a second start that finds the version uploads nothing and ends green', ['true'], false, { uploads: 0, green: true }],
    ['a second start that npm answers late is refused by npm, finds the version and ends green', ['false', 'false', 'true'], true, { uploads: 1, green: true }],
    ['a failed upload of a version that npm never lists ends red', ['false', 'false', 'false', 'false', 'false'], true, { uploads: 1, green: false }],
    ['a failed upload survives an npm that cannot be read for a moment', ['false', 'unreadable', 'true'], true, { uploads: 1, green: true }],
    ['npm that cannot be read before the upload ends red without one', ['unreadable'], false, { uploads: 0, green: false }]
  ])('%s', (_, answers, uploadFails, expected) => {
    expect(aroundUpload(answers, uploadFails)).toEqual(expected);
  });

  test('publisher downloads the loader before assembling and checking packages', () => {
    const steps = publish.jobs.publish.steps;
    const download = steps.find(
      (step: any) =>
        step.uses === 'actions/download-artifact@v8' &&
        step.with.pattern === '${{ inputs.binding }}-native.*'
    );
    expect(download.with).toEqual({
      pattern: '${{ inputs.binding }}-native.*',
      path: 'bindings/${{ inputs.binding }}-native/artifacts',
      'merge-multiple': true
    });
    const loader = steps.find(
      (step: any) =>
        step.uses === 'actions/download-artifact@v8' &&
        step.with.name === '${{ inputs.binding }}-native-loader'
    );
    expect(loader.with).toEqual({
      name: '${{ inputs.binding }}-native-loader',
      path: 'bindings/${{ inputs.binding }}-native'
    });
    expect(steps.indexOf(loader)).toBe(steps.indexOf(download) + 1);
    expect(steps.indexOf(loader)).toBeLessThan(
      steps.findIndex((step: any) => step.name === 'Assemble packages')
    );
    expect(steps.indexOf(loader)).toBeLessThan(
      steps.findIndex((step: any) => step.name === 'Check root contents')
    );
  });

  test('publisher checks root contents after dropping private and before publishing', () => {
    const steps = publish.jobs.publish.steps;
    const makePublic = steps.find((step: any) => step.name === 'Make the root publishable');
    expect(makePublic.run).toBe('npm pkg delete private');
    expect(makePublic['working-directory']).toBe('bindings/${{ inputs.binding }}-native');
    expect(makePublic.if).toBeUndefined();
    const entries = steps.find((step: any) => step.name === 'Build the JS entries');
    const fontPackages = steps.find((step: any) => step.name === 'Build the font packages');
    expect(fontPackages.run).toContain('(cd packages/fonts && bunx tsdown)');
    expect(steps.indexOf(fontPackages)).toBe(steps.indexOf(entries) - 1);
    expect(entries.run).toBe('bun run --cwd bindings/${{ inputs.binding }}-native --if-present build:js');
    const pin = steps.find((step: any) => step.name === 'Pin workspace dependencies');
    expect(pin.run).toBe('bun scripts/rewrite-workspace-deps.ts');
    expect(pin.if).toBeUndefined();
    expect(steps.indexOf(entries)).toBeLessThan(steps.indexOf(pin));
    expect(steps.indexOf(pin)).toBe(steps.indexOf(makePublic) - 1);
    const contents = steps.find((step: any) => step.name === 'Check root contents');
    expect(contents.run).toBe(
      `npm pack --dry-run --json | jq -e --slurpfile manifest package.json '(["index.js", "index.d.ts"] + [$manifest[0].exports // {} | .. | strings | ltrimstr("./")]) - [.[0].files[].path] == []'`
    );
    expect(contents['working-directory']).toBe('bindings/${{ inputs.binding }}-native');
    expect(contents.if).toBeUndefined();
    expect(steps.indexOf(contents)).toBe(steps.indexOf(makePublic) + 1);
    expect(steps.indexOf(contents)).toBeLessThan(
      steps.findIndex((step: any) => step.name === 'Validate packages')
    );
    expect(steps.indexOf(contents)).toBeLessThan(
      steps.findIndex((step: any) => step.name === 'Publish packages')
    );
  });

  test('dist builds exactly the declared targets at the requested commit', () => {
    const job = dist.jobs.bindings;
    const targets = job.strategy.matrix.platform.map((platform: any) => platform.target);
    expect(targets).toHaveLength(8);
    for (const path of NATIVE_PACKAGES) {
      const manifest = JSON.parse(
        readFileSync(new URL(`../${path}/package.json`, import.meta.url), 'utf8')
      );
      expect([...targets].sort()).toEqual([...manifest.napi.targets].sort());
    }
    expect(job.steps[0]).toEqual({
      uses: 'actions/checkout@v7.0.1',
      with: { ref: '${{ inputs.sha }}' }
    });
    expect(job.steps[1]).toEqual({
      uses: 'actions/checkout@v7.0.1',
      if: "endsWith(matrix.platform.target, '-linux-gnu')",
      with: {
        ref: '${{ github.workflow_sha }}',
        path: '.glibc-tools',
        'sparse-checkout': 'scripts/cargo-glibc.sh\nscripts/glibc-floor.mjs\n',
        'sparse-checkout-cone-mode': false,
        'persist-credentials': false
      }
    });
    expect(job['timeout-minutes']).toBe('${{ matrix.platform.timeout || 45 }}');
    expect(job.strategy.matrix.platform.filter((platform: any) => platform.timeout)).toEqual([
      { os: 'macos-15-intel', target: 'x86_64-apple-darwin', timeout: 75 }
    ]);
    expect(publish.jobs.dist.uses).toBe('./.github/workflows/native-dist.yml');
    expect(publish.jobs.dist.with).toEqual({
      binding: '${{ inputs.binding }}',
      sha: '${{ inputs.sha }}'
    });
    expect(publish.jobs.publish.steps[0].with.ref).toBe('${{ inputs.sha }}');
    const pin = job.steps.find((step: any) => step.id === 'rust-pin');
    expect(pin.shell).toBe('bash');
    expect(pin.run).toContain('rust-toolchain.toml');
    expect(pin.run).toContain('toolchain=stable');
    const toolchain = job.steps.find((step: any) => step.uses?.startsWith('dtolnay/rust-toolchain@'));
    expect(toolchain.with).toEqual({
      toolchain: '${{ steps.rust-pin.outputs.toolchain }}',
      targets: '${{ matrix.platform.target }}',
      components: 'clippy, rustfmt'
    });
    const cache = job.steps.find((step: any) => step.uses === 'Swatinem/rust-cache@v2');
    expect(cache.with).toEqual({
      workspaces: 'bindings',
      key:
        "${{ inputs.binding }}-native-${{ matrix.platform.target }}${{ endsWith(matrix.platform.target, '-linux-gnu') && " +
        "format('-zig-{0}-{1}-{2}-{3}', matrix.platform.os, env.ZIG_VERSION, env.ZIGBUILD_VERSION, " +
        "hashFiles('.glibc-tools/scripts/cargo-glibc.sh', '.glibc-tools/scripts/glibc-floor.mjs')) || '' }}",
      'save-if': "${{ github.ref == 'refs/heads/main' }}"
    });
    const build = job.steps.find((step: any) => step.name === 'Build binding');
    expect(build.run).toBe(
      "bunx napi build --cwd bindings/${{ inputs.binding }}-native --platform --target ${{ matrix.platform.target }} --release ${{ matrix.platform.zig && '--cross-compile' || '' }} -- --locked"
    );
  });

  test('dist builds GNU Linux binaries with zig at the glibc floor and checks it', () => {
    const job = dist.jobs.bindings;
    expect(job.strategy.matrix.platform.filter((platform: any) => platform.target.endsWith('-linux-gnu'))).toEqual([
      { os: 'ubuntu-24.04-arm', target: 'aarch64-unknown-linux-gnu', zig: true },
      { os: 'ubuntu-24.04', target: 'x86_64-unknown-linux-gnu', zig: true }
    ]);
    const cache = job.steps.find((step: any) => step.uses === 'Swatinem/rust-cache@v2');
    expect(cache.with.key).toBe(
      "${{ inputs.binding }}-native-${{ matrix.platform.target }}${{ endsWith(matrix.platform.target, '-linux-gnu') && " +
      "format('-zig-{0}-{1}-{2}-{3}', matrix.platform.os, env.ZIG_VERSION, env.ZIGBUILD_VERSION, " +
      "hashFiles('.glibc-tools/scripts/cargo-glibc.sh', '.glibc-tools/scripts/glibc-floor.mjs')) || '' }}"
    );
    const build = job.steps.findIndex((step: any) => step.name === 'Build binding');
    expect(job.steps[build - 1]).toEqual({
      name: 'Pin the glibc floor',
      if: "endsWith(matrix.platform.target, '-linux-gnu')",
      shell: 'bash',
      run: 'echo "CARGO=$PWD/.glibc-tools/scripts/cargo-glibc.sh" >> "$GITHUB_ENV"'
    });
    const wrapper = readFileSync(new URL('./cargo-glibc.sh', import.meta.url), 'utf8');
    expect(wrapper).toContain('import { GLIBC_FLOOR }');
    expect(wrapper).toContain('*-unknown-linux-gnu) arg="$arg.$floor"');
    expect(wrapper).toContain('unset CARGO');
    expect(statSync(new URL('./cargo-glibc.sh', import.meta.url)).mode & 0o111).not.toBe(0);
    expect(job.steps[build + 1]).toEqual({
      name: 'Check glibc floor',
      if: "endsWith(matrix.platform.target, '-linux-gnu')",
      shell: 'bash',
      run: 'node .glibc-tools/scripts/glibc-floor.mjs bindings/${{ inputs.binding }}-native/betteroffice-${{ inputs.binding }}-native.*.node'
    });
    expect(GLIBC_FLOOR).toBe('2.17');
  });

  test('dist cross-compiles musl with zig and Windows arm64 with MSVC on GitHub-hosted runners', () => {
    const platforms = dist.jobs.bindings.strategy.matrix.platform;
    const entry = (target: string) => platforms.find((platform: any) => platform.target === target);
    for (const target of ['x86_64-unknown-linux-musl', 'aarch64-unknown-linux-musl']) {
      expect(entry(target)).toEqual({ os: 'ubuntu-latest', target, zig: true, cross: true });
    }
    expect(entry('aarch64-pc-windows-msvc')).toEqual({ os: 'windows-latest', target: 'aarch64-pc-windows-msvc', cross: true });
    const steps = dist.jobs.bindings.steps;
    const zig = steps.find((step: any) => step.uses?.startsWith('mlugg/setup-zig@'));
    const zigbuild = steps.find((step: any) => step.uses?.startsWith('taiki-e/install-action@'));
    expect(zig.if).toBe('matrix.platform.zig');
    expect(zigbuild.if).toBe('matrix.platform.zig');
    const lastZig = steps.findLastIndex((step: any) => step.uses?.startsWith('mlugg/setup-zig@'));
    expect(steps.indexOf(zigbuild)).toBeGreaterThan(lastZig);
    expect(steps.findIndex((step: any) => step.name === 'Build binding')).toBeGreaterThan(steps.indexOf(zigbuild));
    expect(zig.with.version).toBe('${{ env.ZIG_VERSION }}');
    expect(zigbuild.with.tool).toBe('cargo-zigbuild@${{ env.ZIGBUILD_VERSION }}');
    const testing = steps.find((step: any) => step.name === 'Test binding');
    expect(testing.if).toBe('${{ !matrix.platform.cross }}');
    const config = readFileSync(new URL('../bindings/.cargo/config.toml', import.meta.url), 'utf8');
    for (const target of ['x86_64-unknown-linux-musl', 'aarch64-unknown-linux-musl']) {
      expect(config).toContain(`[target.${target}]\nrustflags = ["-C", "target-feature=-crt-static"]`);
    }
  });

  test('dist bounds the zig setup and tries it a second time unless the pinned zig is already installed', () => {
    const steps = dist.jobs.bindings.steps;
    const setups = steps.filter((step: any) => step.uses?.startsWith('mlugg/setup-zig@'));
    expect(setups).toHaveLength(2);
    const [first, second] = setups;
    for (const setup of setups) {
      expect(setup.uses).toMatch(/^mlugg\/setup-zig@[0-9a-f]{40}$/);
      expect(setup['timeout-minutes']).toBe(8);
      expect(setup.with).toEqual({ version: '${{ env.ZIG_VERSION }}' });
    }
    expect(first.id).toBe('setup-zig');
    expect(first['continue-on-error']).toBe(true);
    expect(second['continue-on-error']).toBeUndefined();
    const check = steps[steps.indexOf(first) + 1];
    expect(steps[steps.indexOf(first) + 2]).toBe(second);
    expect(check).toEqual({
      name: 'Check the installed Zig',
      id: 'zig-installed',
      if: "matrix.platform.zig && steps.setup-zig.outcome != 'success'",
      shell: 'bash',
      run: 'if version=$(zig version 2>/dev/null) && [ "$version" = "$ZIG_VERSION" ]; then\n  echo "usable=true" >> "$GITHUB_OUTPUT"\nfi\n'
    });
    expect(second.if).toBe(
      "matrix.platform.zig && steps.setup-zig.outcome != 'success' && steps.zig-installed.outputs.usable != 'true'"
    );
    expect(dist.jobs.bindings.env.ZIG_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    expect(dist.jobs.bindings['timeout-minutes']).toBe('${{ matrix.platform.timeout || 45 }}');
  });

  test('dist loads each musl binary in Node on Alpine', () => {
    const job = dist.jobs['musl-smoke'];
    expect(job.needs).toBe('bindings');
    expect(job.if).toBeUndefined();
    expect(job['continue-on-error']).toBeUndefined();
    expect(job.strategy.matrix.include).toEqual([
      { os: 'ubuntu-latest', target: 'x86_64-unknown-linux-musl' },
      { os: 'ubuntu-24.04-arm', target: 'aarch64-unknown-linux-musl' }
    ]);
    const steps = job.steps;
    for (const step of steps) expect(step.if).toBeUndefined();
    expect(steps[0].with.ref).toBe('${{ inputs.sha }}');
    const binary = steps.find((step: any) => step.with?.name === '${{ inputs.binding }}-native.${{ matrix.target }}');
    const loader = steps.find((step: any) => step.with?.name === '${{ inputs.binding }}-native-loader');
    expect(binary.with.path).toBe('bindings/${{ inputs.binding }}-native');
    expect(loader.with.path).toBe('bindings/${{ inputs.binding }}-native');
    const smoke = steps.find((step: any) => step.name === 'Smoke test on Alpine');
    expect(smoke['continue-on-error']).toBeUndefined();
    expect(smoke.run).toContain('node:24-alpine');
    expect(smoke.run).toContain('node scripts/native-raw-smoke.mjs ${{ inputs.binding }}');
  });

  test('dist loads the Windows arm64 binary in Node on Windows arm64', () => {
    const job = dist.jobs['windows-arm64-smoke'];
    expect(job.needs).toBe('bindings');
    expect(job.if).toBeUndefined();
    expect(job['continue-on-error']).toBeUndefined();
    expect(job['runs-on']).toBe('windows-11-arm');
    expect(job['timeout-minutes']).toBe(15);
    expect(job.defaults.run.shell).toBe('bash');
    expect(job.steps).toEqual([
      { uses: 'actions/checkout@v7.0.1', with: { ref: '${{ inputs.sha }}' } },
      {
        uses: 'actions/download-artifact@v8',
        with: {
          name: '${{ inputs.binding }}-native.aarch64-pc-windows-msvc',
          path: 'bindings/${{ inputs.binding }}-native'
        }
      },
      {
        uses: 'actions/download-artifact@v8',
        with: {
          name: '${{ inputs.binding }}-native-loader',
          path: 'bindings/${{ inputs.binding }}-native'
        }
      },
      { uses: 'actions/setup-node@v7.2.0', with: { 'node-version': '24', architecture: 'arm64' } },
      { name: 'Smoke test on Windows ARM64', run: 'node scripts/native-raw-smoke.mjs ${{ inputs.binding }}' }
    ]);
    for (const step of job.steps) expect(step.if).toBeUndefined();
    expect(publish.jobs.publish.needs).toBe('dist');
  });

  test('dist checks the glibc floor and loads each GNU Linux artifact on Debian 12 and Debian 11', () => {
    expect(dist.jobs['gnu-smoke']).toBeUndefined();
    const steps = dist.jobs.bindings.steps;
    const entries = steps.findIndex((step: any) => step.name === 'Build the JS entries');
    expect(steps[entries + 1]).toEqual({
      name: 'Smoke test on Debian 12',
      if: "endsWith(matrix.platform.target, '-linux-gnu')",
      shell: 'bash',
      run: `docker run --rm -v "$PWD:/work" -w /work node:24-bookworm-slim sh -c 'node .glibc-tools/scripts/glibc-floor.mjs bindings/\${{ inputs.binding }}-native/betteroffice-\${{ inputs.binding }}-native.*.node && node scripts/native-raw-smoke.mjs \${{ inputs.binding }}'`
    });
    expect(steps[entries + 2]).toEqual({
      name: 'Smoke test on Debian 11',
      if: "endsWith(matrix.platform.target, '-linux-gnu')",
      shell: 'bash',
      run: `docker run --rm -v "$PWD:/work" -w /work node:22-bullseye-slim sh -c 'node .glibc-tools/scripts/glibc-floor.mjs bindings/\${{ inputs.binding }}-native/betteroffice-\${{ inputs.binding }}-native.*.node && node scripts/native-raw-smoke.mjs \${{ inputs.binding }}'`
    });
  });

  test('dist uploads the generated loader from GNU Linux x64 after testing', () => {
    const steps = dist.jobs.bindings.steps;
    const loader = steps.find(
      (step: any) =>
        step.uses === 'actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9' &&
        step.with.name === '${{ inputs.binding }}-native-loader'
    );
    expect(loader.if).toBe("matrix.platform.target == 'x86_64-unknown-linux-gnu'");
    expect(loader.with).toEqual({
      name: '${{ inputs.binding }}-native-loader',
      path: 'bindings/${{ inputs.binding }}-native/index.js\nbindings/${{ inputs.binding }}-native/dist\n',
      'if-no-files-found': 'error',
      overwrite: true
    });
    const binary = steps.find(
      (step: any) =>
        step.uses === 'actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9' &&
        step.with.name === '${{ inputs.binding }}-native.${{ matrix.platform.target }}'
    );
    const testing = steps.find((step: any) => step.name === 'Test binding');
    expect(testing.run).toBe("bun test bindings/${{ inputs.binding }}-native/index.test.ts ${{ inputs.binding != 'xlsx' && format('bindings/{0}-native/png.test.ts', inputs.binding) || '' }}");
    expect(testing['continue-on-error']).toBeUndefined();
    expect(dist.jobs.bindings['continue-on-error']).toBeUndefined();
    const entries = steps.find((step: any) => step.name === 'Build the JS entries');
    const fontPackages = steps.find((step: any) => step.name === 'Build the font packages');
    expect(fontPackages.run).toContain('(cd packages/fonts && bunx tsdown)');
    expect(steps.indexOf(fontPackages)).toBe(steps.indexOf(entries) - 1);
    expect(entries.run).toBe('bun run --cwd bindings/${{ inputs.binding }}-native --if-present build:js');
    expect(steps.indexOf(entries)).toBeLessThan(steps.indexOf(testing));
    const fonts = steps.find((step: any) => step.name === 'Build the font packages');
    expect(fonts.run).toContain("bun run --filter '@betteroffice/fonts-latin' --filter '@betteroffice/fonts-intl' --filter '@betteroffice/fonts-cjk' build");
    expect(fonts.run).toContain('(cd packages/fonts && bunx tsdown)');
    expect(fonts.shell).toBe('bash');
    expect(steps.indexOf(fonts)).toBeLessThan(steps.indexOf(testing));
    expect(steps.indexOf(loader)).toBe(steps.indexOf(binary) + 1);
    expect(steps.indexOf(loader)).toBeGreaterThan(steps.indexOf(testing));
  });

  test('CI runs every test file of the bindings, by name or with its folder', () => {
    const root = new URL('../bindings/', import.meta.url);
    const folders = readdirSync(root, { withFileTypes: true }).filter((entry) => entry.isDirectory()).map(({ name }) => `bindings/${name}/`);
    const files = ['bindings/', ...folders].flatMap((folder) => readdirSync(new URL(`../${folder}`, import.meta.url))
      .filter((name) => name.endsWith('.test.ts')).map((name) => folder + name));
    const asked = Object.values(ci.jobs).flatMap((job: any) => (job.steps ?? []).flatMap((step: any) =>
      String(step.run ?? '').split('\n').filter((line) => line.includes('bun test ')).flatMap((line) => line.match(/(?:\$package|bindings)\/[\w./-]*/g) ?? [])
    )).flatMap((path) => path.startsWith('$package/') ? folders.filter((folder) => folder.endsWith('-native/')).map((folder) => folder + path.slice('$package/'.length)) : [path]);
    expect(files.length).toBeGreaterThan(30);
    expect(files.filter((file) => !asked.some((path) => path === file || path.endsWith('/') && file.startsWith(path)))).toEqual([]);
  });

  test('every native dist upload can replace the first attempt artifact', () => {
    const uploads = Object.values(dist.jobs).flatMap((job: any) =>
      (job.steps ?? []).filter((step: any) => step.uses?.startsWith('actions/upload-artifact@'))
    );
    expect(uploads).toHaveLength(2);
    for (const upload of uploads) {
      expect(upload.uses).toBe('actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9');
      expect(upload.with.overwrite).toBe(true);
    }
  });

  test('CI runs each native package check in exactly one shard after shared setup', () => {
    const { strategy, steps } = ci.jobs['native-packages'];
    expect(strategy).toEqual({
      'fail-fast': false,
      matrix: {
        include: [
          { shard: 'docx-1', limit: 45 },
          { shard: 'docx-2', limit: 45 },
          { shard: 'xlsx', limit: 30 },
          { shard: 'pptx', limit: 30 },
        ],
      },
    });
    const shards: string[] = strategy.matrix.include.map((entry: any) => entry.shard);
    const declarations = steps.findIndex((step: any) => step.name === 'Check native declarations');
    expect(declarations).toBeGreaterThan(-1);
    for (const step of steps.slice(0, declarations + 1)) {
      if (step.id !== 'native' && step.id !== 'wasm') expect(step.if, step.name ?? step.uses).toBeUndefined();
    }
    const tested = new Set<string>();
    const checks = steps.slice(declarations + 1).map((step: any) => {
      const matches = shards.filter((shard) => step.if === `matrix.shard == '${shard}'`);
      expect(matches, step.name).toHaveLength(1);
      if (step.run.startsWith('bun test ')) tested.add(matches[0]);
      return [step.name, matches[0]];
    });
    expect(tested).toEqual(new Set(shards));
    expect(checks).toEqual([
      ['Test the xlsx packages on the native engine', 'xlsx'],
      ['Check engine surface', 'pptx'],
      ['Test the pptx packages on the native engine', 'pptx'],
      ['Test the first half of the docx packages on the native engine', 'docx-1'],
      ['Test the second half of the docx packages on the native engine', 'docx-2'],
      ['Test the agents package on the native engine', 'pptx'],
      ['Test the command-line package on the native engine', 'pptx'],
      ['Check native and wasm parity', 'pptx'],
      ['Check runtimes', 'pptx'],
    ]);
  });

  test('CI builds every path and checks declarations and all three runtimes', () => {
    const api = ci.jobs.packages.steps.find((step: any) => step.name === 'Check API surface');
    expect(api.run).toContain('bun scripts/api-surface.ts --check pptx-native');
    const buildJob = ci.jobs['native-build'];
    const parityJob = ci.jobs['native-parity'];
    const packageJob = ci.jobs['native-packages'];
    expect(ci.jobs.native.strategy).toBeUndefined();
    expect(buildJob.strategy).toBeUndefined();
    expect(parityJob.strategy).toBeUndefined();
    for (const job of [buildJob, parityJob, packageJob]) {
      expect(job.steps[0].uses).toBe('actions/checkout@v7.0.1');
      const bun = job.steps.find((step: any) => step.uses === 'oven-sh/setup-bun@v2');
      expect(bun.with['bun-version']).toBe('1.4.3');
      const runtime = job.steps.find((step: any) => step.uses?.startsWith('actions/setup-node@'));
      expect(runtime.with['node-version']).toBe('24');
      expect(job.steps.some((step: any) => step.run === 'bun install --frozen-lockfile')).toBe(true);
    }
    expect(buildJob.steps.some((step: any) => step.uses === './.github/actions/rust-toolchain')).toBe(true);
    const toolchain = parityJob.steps.find((step: any) => step.uses === './.github/actions/rust-toolchain');
    expect(toolchain.with.targets).toBe('wasm32-unknown-unknown');
    for (const [job, generation] of [[buildJob, 'native-build-v1'], [parityJob, 'native-parity-v1']]) {
      const cache = job.steps.find((step: any) => step.uses === 'jdx/mr-boxington-action@b3ef673bd77c5426927fe8836c6185cdae04c2dd');
      expect(cache.with).toEqual({
        version: '1.31.0',
        'github-cache-mode': 'objects',
        'cache-links': false,
        'isolate-objects-cache': isolateObjectsCache,
        'cache-generation': generation
      });
    }
    expect(parityJob.steps.some((step: any) => step.uses === './.github/actions/wasm-toolchain')).toBe(true);
    expect(parityJob.steps.some((step: any) => step.with?.tool === 'wasm-pack@0.15.0')).toBe(true);
    const wasmCache = parityJob.steps.find((step: any) => step.with?.path === 'target/wasm-pack');
    expect(wasmCache.with.key).toBe('wasm-pack-parity-${{ steps.wasm.outputs.key }}');
    expect(packageJob.env.DENO_VERSION).toBe('2.9.0');
    const deno = packageJob.steps.find((step: any) => step.uses === 'denoland/setup-deno@v2');
    expect(deno.with['deno-version']).toBe('${{ env.DENO_VERSION }}');
    const denoCache = packageJob.steps.find((step: any) => step.name === 'Restore the Deno binary');
    expect(denoCache.uses).toBe('actions/cache@v6.1.0');
    expect(denoCache.with).toEqual({
      path: '${{ runner.tool_cache }}/deno/${{ env.DENO_VERSION }}',
      key: 'deno-${{ runner.environment }}-${{ runner.os }}-${{ runner.arch }}-${{ env.DENO_VERSION }}',
    });
    expect(packageJob.steps.indexOf(denoCache)).toBe(packageJob.steps.indexOf(deno) - 1);
    const featureGuard = buildJob.steps.find((step: any) => step.name === 'Check the bundled Latin faces stay out of the native bindings');
    expect(featureGuard.run).toBe('node scripts/native-feature-guard.mjs');
    const build = buildJob.steps.find((step: any) => step.name === 'Build and test');
    expect(build.run).toContain('for package in $(node scripts/native-bindings.mjs --paths); do');
    expect(build.run.indexOf('(cd packages/fonts && bunx tsdown)')).toBeLessThan(build.run.indexOf('for package in'));
    expect(build.run).toContain('bunx napi build --cwd "$package" --platform --release -- --locked');
    expect(build.run).not.toContain('bunx napi build --cwd "$package" --platform -- --locked');
    expect(build.run).toContain('bun run --cwd "$package" --if-present build:js');
    expect(build.run.indexOf('build:js')).toBeLessThan(build.run.indexOf('bun test "$package/index.test.ts"'));
    expect(build.run.indexOf('(cd packages/fonts && bunx tsdown)')).toBeGreaterThan(-1);
    expect(build.run.indexOf('(cd packages/fonts && bunx tsdown)')).toBeLessThan(build.run.indexOf('bun test "$package/index.test.ts"'));
    const nesting = buildJob.steps.find((step: any) => step.name === 'Test default and depth-128 DOCX native addons');
    expect(nesting.env).toEqual({ BETTEROFFICE_REQUIRE_NESTING_128: '1' });
    expect(nesting.run).toBe('bun test bindings/docx-native/deepNesting.test.ts\nbun scripts/build-docx-native-nesting-128.ts\nbun test bindings/docx-native/deepNesting128.test.ts\n');
    expect(buildJob.steps.indexOf(build)).toBeLessThan(buildJob.steps.indexOf(nesting));
    const nativeDeclarations = packageJob.steps.find((step: any) => step.name === 'Check native declarations');
    expect(nativeDeclarations.run).toContain('(cd packages/xlsx && bunx tsdown)');
    expect(nativeDeclarations.run).toContain('cmp "packages/xlsx/dist/$file" "bindings/xlsx-native/dist/$file"');
    expect(nativeDeclarations.run).toContain('(cd packages/pptx && bunx tsdown)');
    expect(nativeDeclarations.run).toContain('declarations packages/pptx/dist >');
    expect(nativeDeclarations.run).toContain('declarations bindings/pptx-native/dist >');
    expect(nativeDeclarations.run).toContain('cmp "packages/pptx/dist/$file" "bindings/pptx-native/dist/$file"');
    expect(packageJob.needs).toEqual(['native-build', 'native-parity']);
    const wasm = parityJob.steps.find((step: any) => step.name === 'Build wasm for parity');
    expect(wasm.run).toContain('bun run --filter @betteroffice/xlsx build:wasm');
    expect(wasm.run).toContain('bun run --filter @betteroffice/pptx build:wasm');
    expect(wasm.run).toContain('bun run --filter @betteroffice/docx build:wasm');
    expect(wasm.run).toContain('bun run build:docx-wasm --parity');
    expect(wasm.run).toContain('bun run --filter @betteroffice/vsdx build:wasm');
    const parity = packageJob.steps.find((step: any) => step.name === 'Check native and wasm parity');
    expect(parity.run).toBe(
      'bun test bindings/xlsx-native/parity.test.ts bindings/pptx-native/parity.test.ts bindings/xlsx-native/engine.test.ts bindings/xlsx-native/pdf.test.ts bindings/pptx-native/engine.test.ts bindings/docx-native/ bindings/pptx-native/png.test.ts bindings/engine-parity/docx.test.ts bindings/engine-parity/xlsx.test.ts bindings/engine-parity/pptx.test.ts bindings/engine-parity/harness.test.ts bindings/pptx-native/pdf.test.ts\nbun test bindings/raw-surface.test.ts\n'
    );
    const fonts = parityJob.steps.find((step: any) => step.name === 'Build the font packages and decoder');
    expect(fonts.run).toBe('bun run build:fonts');
    const crateSave = parityJob.steps.find((step: any) => step.name === 'Check the crate save against the product save');
    expect(crateSave.env).toEqual({ DOCX_CRATE_PARITY_DIR: '${{ runner.temp }}/docx-crate-parity' });
    expect(crateSave.run).toBe(
      'bun test bindings/engine-parity/docx-crate-save.test.ts\ncargo test --locked -p betteroffice-docx --test wasm_parity -- --ignored\n'
    );
    expect(parityJob.steps.indexOf(wasm)).toBeLessThan(parityJob.steps.indexOf(crateSave));
    expect(parityJob.steps.indexOf(fonts)).toBeLessThan(parityJob.steps.indexOf(crateSave));
    const revisionIds = parityJob.steps.find((step: any) => step.name === 'Check native DOCX revision IDs against the product save');
    expect(revisionIds.env).toEqual({ DOCX_REVISION_IDS_DIR: '${{ runner.temp }}/docx-revision-ids' });
    expect(revisionIds.run).toContain('bun test bindings/engine-parity/docx-revision-ids.test.ts || bun_status=$?');
    expect(revisionIds.run).toContain('cargo test --locked -p betteroffice-docx-edit --test revision_ids_parity -- --ignored || cargo_status=$?');
    expect(revisionIds.run).toContain('exit $(( bun_status || cargo_status ))');
    expect(parityJob.steps.indexOf(revisionIds)).toBe(parityJob.steps.indexOf(crateSave) + 1);
    const xlsx = packageJob.steps.find(
      (step: any) => step.name === 'Test the xlsx packages on the native engine'
    );
    expect(xlsx.run).toContain(
      'bun test --isolate --preload ./scripts/native-engine-preload.ts packages/xlsx/ packages/xlsx-i18n/ packages/xlsx-react scripts/parity/parity.test.ts scripts/native-engine.test.ts'
    );
    expect(packageJob.steps.indexOf(xlsx)).toBeLessThan(packageJob.steps.indexOf(parity));
    const docxHalves = packageJob.steps.filter((step: any) => step.name?.endsWith('half of the docx packages on the native engine'));
    expect(docxHalves.map((step: any) => step.run)).toEqual([1, 2].map((half) =>
      `bun test --isolate --shard=${half}/2 --preload ./scripts/native-engine-preload.ts packages/docx/ packages/docx-i18n/ packages/docx-react/`
    ));
    expect(packageJob.steps.indexOf(xlsx)).toBeLessThan(packageJob.steps.indexOf(docxHalves[0]));
    const pptx = packageJob.steps.find(
      (step: any) => step.name === 'Test the pptx packages on the native engine'
    );
    expect(pptx.run).toContain(
      'bun test --isolate --preload ./scripts/native-engine-preload.ts packages/pptx/ packages/pptx-i18n/ packages/pptx-react/'
    );
    const agents = packageJob.steps.find(
      (step: any) => step.name === 'Test the agents package on the native engine'
    );
    expect(agents.run).toBe('bun test --isolate --preload ./scripts/native-engine-preload.ts packages/agents/');
    expect(packageJob.steps.indexOf(pptx)).toBeLessThan(packageJob.steps.indexOf(docxHalves[0]));
    expect(packageJob.steps.indexOf(docxHalves[0])).toBeLessThan(packageJob.steps.indexOf(agents));
    const surface = packageJob.steps.find((step: any) => step.name === 'Check engine surface');
    expect(surface.run).toContain('bun scripts/check-engine-surface.ts pptx-metafile');
    const root = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
    expect(root.scripts.test).not.toContain('bindings');
    expect(root.scripts.test).toContain('scripts');
    expect(nativeDeclarations.run).toContain('(cd packages/docx && bunx tsdown)');
    expect(nativeDeclarations.run).toContain('for asset in edit/docx_edit parse/docx_parse query/docx_query opc/ooxml_opc preflight/docx_preflight; do');
    expect(nativeDeclarations.run).toContain('test "$(dirname "$chunk")" = packages/docx/dist');
    expect(nativeDeclarations.run).toContain("find . -type f");
    expect(nativeDeclarations.run).toContain("-name '*.d.ts' -o -name '*.d.mts'");
    expect(nativeDeclarations.run).toContain('cmp "$RUNNER_TEMP/docx-declarations.txt" "$RUNNER_TEMP/docx-native-declarations.txt"');
    expect(nativeDeclarations.run).toContain('cmp "packages/docx/dist/$declaration" "bindings/docx-native/dist/$declaration"');
    const declarations = buildJob.steps.find((step: any) => step.name === 'Check generated declarations');
    expect(declarations.run).toBe("git diff --exit-code -- 'bindings/*-native/index.d.ts'");
    expect(buildJob.steps.indexOf(build)).toBeLessThan(buildJob.steps.indexOf(declarations));
    const smoke = packageJob.steps.find((step: any) => step.name === 'Check runtimes');
    expect(smoke.run).toContain('bun scripts/native-export-keys.ts > "$BETTEROFFICE_EXPORT_KEYS"');
    expect(smoke.run).toContain('if [ -d "$package/dist" ]; then cp -R "$package/dist" "$package_dir/"; fi');
    expect(smoke.run).toContain('node scripts/native-bindings-smoke.mjs');
    expect(smoke.run).toContain('(cd packages/docx && bun scripts/copy-assets.ts)');
    expect(smoke.run).toContain('node scripts/node-worker-sessions-smoke.mjs\n');
    expect(smoke.run).toContain('node scripts/node-worker-sessions-smoke.mjs --keep-alive');
    expect(smoke.run).toContain('bun scripts/worker-bundling-smoke.mjs');
    expect(smoke.run).toContain('node scripts/check-webpack-exports.mjs --node-import $(node scripts/native-bindings.mjs --paths)');
    expect(smoke.run).toContain('\nnode scripts/check-node-require.mjs $(node scripts/native-bindings.mjs --paths)\n');
    expect(smoke.run).toContain('\ntimeout 300 bun scripts/node-worker-sessions-smoke.mjs\n');
    expect(smoke.run).toContain('\ntimeout 300 deno run --no-config --node-modules-dir=manual --allow-read --allow-env --allow-ffi scripts/node-worker-sessions-smoke.mjs\n');
    expect(smoke.run).not.toMatch(/(?:^|\n)(?:bun|deno run)[^\n]*node-worker-sessions-smoke/);
    expect(smoke.run).toContain('bun scripts/native-bindings-smoke.mjs');
    expect(smoke.run).toContain('for package in $(node scripts/native-bindings.mjs --paths); do');
    expect(smoke.run).toContain('$smoke_dir/node_modules/@betteroffice/$format');
    expect(smoke.run).toContain('cp scripts/native-bindings-smoke.mjs "$smoke_dir/smoke.mjs"');
    expect(smoke.run).toContain(
      'deno run --no-config --node-modules-dir=manual --allow-read --allow-env --allow-ffi "$smoke_dir/smoke.mjs" "$PWD"'
    );
  });

  test('CI transfers the native bindings and WASM outputs from their producing attempts', () => {
    const packageJob = ci.jobs['native-packages'];
    const verify = packageJob.steps.find((step: any) => step.name === 'Verify the build artifacts');
    const artifacts = [
      {
        producer: 'native-build', downloadId: 'native', name: 'native-bindings', ready: 'Check generated declarations',
        paths: ['bindings/*-native/index.js', 'bindings/*-native/betteroffice-*-native.*.node', 'bindings/*-native/dist'],
      },
      {
        producer: 'native-parity', downloadId: 'wasm', name: 'native-wasm', ready: 'Build the font packages and decoder',
        paths: [
          'packages/xlsx/src/wasm/generated', 'packages/pptx/src/wasm/generated', 'packages/docx/src/wasm/generated',
          'packages/docx/src/wasm/generated-parity', 'packages/vsdx/src/wasm/generated',
          'packages/fonts/dist', 'packages/fonts-*/dist', 'packages/fonts/src/decoder/fontpack.wasm',
          'target/vsdx-parity-png',
        ],
      },
    ];
    for (const { producer, downloadId, name, ready, paths } of artifacts) {
      const { steps, outputs } = ci.jobs[producer];
      const record = steps.find((step: any) => step.id === 'artifact');
      expect(record.env.ARTIFACT_NAME).toBe(`${name}-\${{ github.run_id }}-\${{ github.run_attempt }}`);
      expect(record.run).toContain(`printf '%s\\n' "$GITHUB_SHA" > ${name}.sha`);
      expect(record.run).toContain('printf \'name=%s\\n\' "$ARTIFACT_NAME" >> "$GITHUB_OUTPUT"');
      expect(outputs).toEqual({ 'artifact-name': '${{ steps.artifact.outputs.name }}' });
      const upload = steps.find((step: any) => step.uses === 'actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9');
      expect(upload.with).toEqual({
        name: '${{ steps.artifact.outputs.name }}',
        path: [`${name}.sha`, ...paths, ''].join('\n'),
        'if-no-files-found': 'error',
        'retention-days': 1,
      });
      expect(steps.indexOf(record)).toBeGreaterThan(steps.findIndex((step: any) => step.name === ready));
      expect(steps.indexOf(upload)).toBe(steps.indexOf(record) + 1);
      const download = packageJob.steps.find((step: any) => step.id === downloadId);
      expect(download.uses).toBe('actions/download-artifact@9000827ccba6bdab643e8b6fd33ac0654aef8333');
      expect(download['continue-on-error']).toBe(true);
      expect(download.if).toBe(`needs.${producer}.outputs.artifact-name != ''`);
      expect(download.with).toEqual({ name: `\${{ needs.${producer}.outputs.artifact-name }}`, path: '.' });
      expect(packageJob.steps.indexOf(download)).toBeLessThan(packageJob.steps.indexOf(verify));
    }
    expect(verify.env).toEqual({ NATIVE_DOWNLOAD: '${{ steps.native.outcome }}', WASM_DOWNLOAD: '${{ steps.wasm.outcome }}' });
    expect(verify.if).toBeUndefined();
    expect(verify['continue-on-error']).toBeUndefined();
    expect(packageJob.steps.indexOf(verify)).toBeLessThan(packageJob.steps.findIndex((step: any) => step.name === 'Check native declarations'));
    for (const job of [packageJob, ci.jobs.native]) {
      expect(job.steps.some((step: any) => step.uses?.startsWith('actions/upload-artifact@'))).toBe(false);
    }
  });

  test.each(['native-bindings', 'native-wasm'])('CI rejects a missing or stale %s artifact', (artifact) => {
    const { run } = ci.jobs['native-packages'].steps.find((step: any) => step.name === 'Verify the build artifacts');
    const cwd = mkdtempSync(join(tmpdir(), 'native-ci-artifacts-'));
    const sha = 'a'.repeat(40);
    const marker = join(cwd, `${artifact}.sha`);
    const other = artifact === 'native-bindings' ? 'native-wasm' : 'native-bindings';
    try {
      writeFileSync(join(cwd, `${other}.sha`), `${sha}\n`);
      for (const { recorded, outcome, error } of [
        { recorded: undefined, outcome: 'success', error: 'artifact or commit file is missing' },
        { recorded: 'b'.repeat(40), outcome: 'success', error: 'artifact commit does not match' },
        { recorded: sha, outcome: 'failure', error: 'artifact or commit file is missing' },
        { recorded: sha, outcome: 'skipped', error: 'artifact or commit file is missing' },
        { recorded: sha, outcome: 'success', error: undefined },
      ]) {
        if (recorded !== undefined) writeFileSync(marker, `${recorded}\n`);
        const result = spawnSync('bash', ['--noprofile', '--norc', '-eo', 'pipefail', '-c', run], {
          cwd,
          env: {
            ...process.env,
            GITHUB_SHA: sha,
            NATIVE_DOWNLOAD: artifact === 'native-bindings' ? outcome : 'success',
            WASM_DOWNLOAD: artifact === 'native-wasm' ? outcome : 'success',
          },
          encoding: 'utf8',
        });
        expect(result.status).toBe(error ? 1 : 0);
        if (error) expect(result.stdout).toContain(`::error::${artifact} ${error}`);
      }
    } finally {
      rmSync(cwd, { recursive: true, force: true });
    }
  });

  test('package assembly runs on filtered pushes and toolchain pull requests and builds every format', () => {
    expect(packages.name).toBe('Native packages');
    expect(Object.keys(packages.on).sort()).toEqual(['pull_request', 'push', 'workflow_dispatch']);
    expect(packages.on.pull_request.paths).toEqual(['rust-toolchain.toml']);
    expect(packages.on.push.branches).toEqual(['main']);
    expect(packages.on.push.paths).toEqual([
      'bindings/*-native/**',
      'scripts/native-bindings.mjs',
      'scripts/native-bindings-smoke.mjs',
      'scripts/native-raw-smoke.mjs',
      'scripts/glibc-floor.mjs',
      'scripts/cargo-glibc.sh',
      'scripts/native-engine.ts',
      'packages/xlsx/src/**',
      'packages/xlsx/package.json',
      'packages/pptx/src/**',
      'packages/pptx/package.json',
      'packages/docx/src/**',
      'packages/docx/package.json',
      'shared/**',
      'scripts/version-packages.mjs',
      'scripts/workspace-ranges.mjs',
      'rust-toolchain.toml',
      '.github/workflows/native-packages.yml',
      '.github/workflows/native-dist.yml',
      '.github/workflows/publish-native.yml'
    ]);
    expect(packages.permissions).toEqual({ contents: 'read' });
    expect(packages.concurrency['cancel-in-progress']).toBe(
      "${{ github.event_name == 'pull_request' }}"
    );
    const job = packages.jobs.dist;
    expect(job.needs).toBe('newest');
    expect(job.if).toBe("${{ !cancelled() && needs.newest.outputs.superseded != 'true' }}");
    expect(job.strategy.matrix.binding).toEqual(NATIVE_FORMATS);
    expect(job.uses).toBe('./.github/workflows/native-dist.yml');
    expect(job.with).toEqual({
      binding: '${{ matrix.binding }}',
      sha: '${{ github.event.pull_request.head.sha || github.sha }}'
    });
  });

  test('package assembly validates and packs all six packages without uploading', () => {
    const job = packages.jobs.assemble;
    expect(job.needs).toBe('dist');
    expect(job.name).toBe('Assemble ${{ matrix.binding }}-native');
    expect(job.strategy.matrix.binding).toEqual(NATIVE_FORMATS);
    expect(job.steps[0].with.ref).toBe('${{ github.event.pull_request.head.sha || github.sha }}');
    const bun = job.steps.find((step: any) => step.uses === 'oven-sh/setup-bun@v2');
    expect(bun.with['bun-version']).toBe('1.4.3');
    const runtime = job.steps.find((step: any) => step.uses?.startsWith('actions/setup-node@'));
    expect(runtime.with['node-version']).toBe('24');
    expect(job.steps.some((step: any) => step.run === 'bun install --frozen-lockfile')).toBe(true);
    const download = job.steps.find(
      (step: any) =>
        step.uses === 'actions/download-artifact@v8' &&
        step.with.pattern === '${{ matrix.binding }}-native.*'
    );
    expect(download.with).toEqual({
      pattern: '${{ matrix.binding }}-native.*',
      path: 'bindings/${{ matrix.binding }}-native/artifacts',
      'merge-multiple': true
    });
    const loader = job.steps.find(
      (step: any) =>
        step.uses === 'actions/download-artifact@v8' &&
        step.with.name === '${{ matrix.binding }}-native-loader'
    );
    expect(loader.with).toEqual({
      name: '${{ matrix.binding }}-native-loader',
      path: 'bindings/${{ matrix.binding }}-native'
    });
    const artifacts = job.steps.find((step: any) => step.name === 'Assemble packages');
    expect(artifacts.run).toBe('bunx napi artifacts --cwd bindings/${{ matrix.binding }}-native');
    const makePublic = job.steps.find((step: any) => step.name === 'Make the root publishable');
    expect(makePublic.run).toBe('npm pkg delete private');
    expect(makePublic['working-directory']).toBe('bindings/${{ matrix.binding }}-native');
    const validate = job.steps.find((step: any) => step.name === 'Validate packages');
    expect(validate.run).toBe(
      'bunx napi pre-publish --cwd bindings/${{ matrix.binding }}-native --tag-style npm --dry-run --no-gh-release'
    );
    expect(job.steps.indexOf(loader)).toBe(job.steps.indexOf(download) + 1);
    expect(job.steps.indexOf(loader)).toBeLessThan(job.steps.indexOf(artifacts));
    expect(job.steps.indexOf(artifacts)).toBeLessThan(job.steps.indexOf(makePublic));
    expect(job.steps.indexOf(makePublic)).toBeLessThan(job.steps.indexOf(validate));
    const entries = job.steps.find((step: any) => step.name === 'Build the JS entries');
    const fontPackages = job.steps.find((step: any) => step.name === 'Build the font packages');
    expect(fontPackages.run).toContain('(cd packages/fonts && bunx tsdown)');
    expect(job.steps.indexOf(fontPackages)).toBe(job.steps.indexOf(entries) - 1);
    expect(entries.run).toBe('bun run --cwd bindings/${{ matrix.binding }}-native --if-present build:js');
    expect(job.steps.indexOf(artifacts)).toBeLessThan(job.steps.indexOf(entries));
    const pin = job.steps.find((step: any) => step.name === 'Pin workspace dependencies');
    expect(pin.run).toBe('bun scripts/rewrite-workspace-deps.ts');
    expect(job.steps.indexOf(entries)).toBeLessThan(job.steps.indexOf(pin));
    expect(job.steps.indexOf(pin)).toBe(job.steps.indexOf(makePublic) - 1);
    const pack = job.steps.find((step: any) => step.name === 'Check package contents');
    expect(pack['working-directory']).toBe('bindings/${{ matrix.binding }}-native');
    expect(pack.run).toStartWith(
      `npm pack --dry-run --json | jq -e --slurpfile manifest package.json '(["index.js", "index.d.ts"] + [$manifest[0].exports // {} | .. | strings | ltrimstr("./")]) - [.[0].files[].path] == []'\n` +
        'npm pack --dry-run\n'
    );
    expect(pack.run).toContain('for package in npm/*; do');
    expect(pack.run).toContain('(cd "$package" && npm pack --dry-run)');
    expect(job.steps.indexOf(loader)).toBeLessThan(job.steps.indexOf(pack));
    expect(job.steps.indexOf(validate)).toBeLessThan(job.steps.indexOf(pack));
    expect(job.steps.indexOf(entries)).toBeLessThan(job.steps.indexOf(pack));
  });
});

describe('native package public names', () => {
  const read = (path: string) => readFileSync(new URL(`../${path}`, import.meta.url), 'utf8');
  const distWorkflowText = read('.github/workflows/native-dist.yml');

  test('root manifests carry the -native public name and binary', () => {
    for (const path of NATIVE_PACKAGES) {
      const manifest = JSON.parse(read(`${path}/package.json`));
      const format = path.replace(/^bindings\//, '').replace(/-native$/, '');
      expect(manifest.name).toBe(`@betteroffice/${format}-native`);
      expect(manifest.napi.packageName).toBe(`@betteroffice/${format}-native`);
      expect(manifest.napi.binaryName).toBe(`betteroffice-${format}-native`);
      expect(manifest.description).toContain('Node.js, Bun and Deno');
      expect(manifest.keywords).toContain('deno');
    }
  });

  test('every package built with the drawing crates carries the notice of Hyperfly', () => {
    const notice = read('packages/docx/LICENSES/Apache-2.0-Hyperfly.txt');
    const bindings = readdirSync(new URL('../bindings/', import.meta.url));
    const wheels = bindings.filter((name) => existsSync(new URL(`../bindings/${name}/pyproject.toml`, import.meta.url)));
    const platforms = NATIVE_PACKAGES.flatMap((path) => readdirSync(new URL(`../${path}/npm`, import.meta.url)).map((platform) => `${path}/npm/${platform}`));
    const packages = ['docx', 'pptx', 'vsdx', 'xlsx'].map((format) => `packages/${format}/LICENSES`);
    expect(wheels.length).toBeGreaterThan(3);
    for (const path of [...packages, ...platforms, ...wheels.map((name) => `bindings/${name}/licenses`)]) {
      expect(read(`${path}/Apache-2.0-Hyperfly.txt`), path).toBe(notice);
    }
    for (const name of wheels) expect(read(`bindings/${name}/pyproject.toml`), name).toContain('"licenses/Apache-2.0-Hyperfly.txt"');
  });

  test('the mimalloc notice carries both upstream copyrights', () => {
    const notice = read('bindings/docx-native/npm/linux-x64-gnu/MIT-mimalloc.txt');
    expect(notice).toContain('Copyright (c) 2018-2025 Microsoft Corporation, Daan Leijen');
    expect(notice).toContain('Copyright 2019 Octavian Oncescu');
    expect(notice.match(/THE SOFTWARE IS PROVIDED "AS IS"/gi)).toHaveLength(2);
  });

  test('platform packages match the root binary and version', () => {
    for (const path of NATIVE_PACKAGES) {
      const manifest = JSON.parse(read(`${path}/package.json`));
      const format = path.replace(/^bindings\//, '').replace(/-native$/, '');
      for (const identity of readdirSync(new URL(`../${path}/npm`, import.meta.url))) {
        const platform = JSON.parse(read(`${path}/npm/${identity}/package.json`));
        expect(platform.version).toBe(manifest.version);
        expect(platform.name.startsWith(`@betteroffice/${format}-native-`)).toBe(true);
        const triple = platform.name.replace(`@betteroffice/${format}-native-`, '');
        expect(identity).toBe(triple);
        expect(platform.main).toBe(`${manifest.napi.binaryName}.${triple}.node`);
        const allocator = format === 'xlsx' ? [] : ['MIT-mimalloc.txt'];
        expect(platform.files).toEqual([platform.main, 'BSD-3-Clause-Zstandard.txt', 'MIT-wuff.txt', 'Apache-2.0-Hyperfly.txt', ...allocator]);
        for (const notice of allocator) {
          expect(read(`${path}/npm/${identity}/${notice}`)).toBe(read('bindings/docx-native/npm/linux-x64-gnu/MIT-mimalloc.txt'));
        }
        expect(read(`${path}/npm/${identity}/BSD-3-Clause-Zstandard.txt`))
          .toBe(read('crates/betteroffice-fonts/vendor/zstd/LICENSE'));
        expect(read(`${path}/npm/${identity}/MIT-wuff.txt`)).toBe(read('packages/fonts/LICENSES/MIT-wuff.txt'));
        expect(platform.description).toBe(manifest.description);
        expect(platform.keywords).toEqual(manifest.keywords);
      }
    }
  });

  test('ignores generated native loaders and keeps declarations', () => {
    expect(read('.gitignore').split('\n')).toContain('bindings/*-native/index.js');
    const result = spawnSync(
      'git',
      [
        'check-ignore',
        '--no-index',
        '--',
        ...NATIVE_PACKAGES.flatMap((path) => [`${path}/index.js`, `${path}/index.d.ts`])
      ],
      { cwd: fileURLToPath(new URL('../', import.meta.url)), encoding: 'utf8' }
    );
    expect(result.status).toBe(0);
    expect(result.stdout.trim().split('\n')).toEqual(
      NATIVE_PACKAGES.map((path) => `${path}/index.js`)
    );
  }, 30_000);

  test('every native function catches panics, so a panic fails its call instead of aborting the process', () => {
    for (const path of NATIVE_PACKAGES) {
      const source = read(`${path}/src/engine.rs`);
      const functions = [...source.matchAll(/#\[napi(\((?:[^\]]|\n)*?\))?\]\s*(?:(?:\/\/\/[^\n]*\n\s*|#\[[^\n]*\]\s*)*)pub\s+fn\s+(\w+)/g)];
      expect(functions.length).toBeGreaterThan(0);
      expect(functions.filter((match) => !match[1]?.includes('catch_unwind')).map((match) => match[2])).toEqual([]);
    }
  });

  test('panic test hooks stay out of shipped binaries and still run in CI', () => {
    const ci = Bun.YAML.parse(read('.github/workflows/ci.yml')) as any;
    const hooks = ci.jobs['native-hooks'];
    expect(hooks.name).toBe('Native panic hooks');
    expect(hooks['timeout-minutes']).toBe(30);
    expect(hooks.needs).toBe('route');
    expect(hooks.if).toBe("${{ !cancelled() && needs.route.outputs.superseded != 'true' }}");
    expect(hooks.steps.find((step: any) => step.uses === 'jdx/mr-boxington-action@b3ef673bd77c5426927fe8836c6185cdae04c2dd').with)
      .toEqual({
        version: '1.31.0',
        'github-cache-mode': 'objects',
        'cache-links': false,
        'isolate-objects-cache': isolateObjectsCache,
        'cache-generation': 'native-hooks-v1'
      });
    const panics = hooks.steps.find((step: any) => step.name === 'Test panics through the test hooks');
    expect(panics.env.BETTEROFFICE_NATIVE_TEST_HOOKS).toBe('1');
    expect(panics.run).toContain('bunx napi build --cwd "$package" --platform --profile hooks --features test-hooks -- --locked');
    expect(panics.run).toContain('bun test "$package/panic.test.ts"');
    for (const id of ['native', 'native-build', 'native-packages', 'native-parity']) {
      expect(JSON.stringify(ci.jobs[id])).not.toContain('test-hooks');
    }
    const profile = Bun.TOML.parse(read('bindings/Cargo.toml')) as any;
    expect(profile.profile.hooks).toEqual({ inherits: 'release', lto: false });
    expect(profile.profile.release.panic).toBeUndefined();
    expect(distWorkflowText).not.toContain('test-hooks');
    for (const path of NATIVE_PACKAGES) {
      expect(read(`${path}/Cargo.toml`)).toContain('test-hooks = []');
      expect(read(`${path}/Cargo.toml`)).not.toMatch(/default\s*=.*test-hooks/);
      expect(read(`${path}/index.d.ts`)).not.toContain('ForTest');
    }
  });

  test('the dist workflow collects the renamed binaries', () => {
    expect(distWorkflowText).toContain('betteroffice-${{ inputs.binding }}-native.*.node');
  });
});

describe('native packages retry', () => {
  const retry = Bun.YAML.parse(
    readFileSync(new URL('../.github/workflows/native-packages-retry.yml', import.meta.url), 'utf8')
  ) as any;
  const packages = Bun.YAML.parse(
    readFileSync(new URL('../.github/workflows/native-packages.yml', import.meta.url), 'utf8')
  ) as any;
  const job = retry.jobs.rerun;
  const step = job.steps[0];
  const repo = 'openooxml/betteroffice';
  const runUrl = `https://github.com/${repo}/actions/runs/77`;
  const sourceRun = ['.github/workflows/native-packages.yml', 'push', 'main', repo, '1', 'completed', 'cancelled'];
  const runCall = `api repos/${repo}/actions/runs/77 --jq [.path, .event, .head_branch, .head_repository.full_name, .run_attempt, .status, .conclusion] | @tsv`;
  const queueCall = (state: string) =>
    `api repos/${repo}/actions/workflows/native-packages.yml/runs?branch=main&status=${state}&per_page=1 --jq .total_count`;
  const jobsCall = `api --paginate repos/${repo}/actions/runs/77/attempts/1/jobs?per_page=100 --jq .jobs[] | select(.conclusion == "failure" or .conclusion == "cancelled") | [.id, .conclusion, .name] | @tsv`;
  const annotationsCall = (id: number) => `api --paginate repos/${repo}/check-runs/${id}/annotations?per_page=100 --jq .[].message | tojson`;
  const rerunCall = `api --method POST repos/${repo}/actions/runs/77/rerun-failed-jobs --silent`;
  const queueCalls = ['requested', 'queued', 'pending', 'waiting'].map(queueCall);

  // GitHub's == compares strings case-insensitively and coerces a number against a string.
  const equal = (left: unknown, right: unknown) =>
    typeof left === 'string' && typeof right === 'string'
      ? left.toLowerCase() === right.toLowerCase()
      : typeof left === 'number' || typeof right === 'number'
        ? Number(left) === Number(right)
        : left === right;

  const triggered = (run: Record<string, unknown>, helperAttempt: unknown = 1) => {
    const event = {
      path: '.github/workflows/native-packages.yml',
      event: 'push',
      head_branch: 'main',
      head_repository: { full_name: repo },
      run_attempt: 1,
      conclusion: 'cancelled',
      ...run
    };
    const value = (operand: string) =>
      operand.startsWith("'")
        ? operand.slice(1, -1)
        : /^\d+$/.test(operand)
          ? Number(operand)
          : operand === 'github.repository'
            ? repo
            : operand === 'github.run_attempt'
              ? helperAttempt
              : operand.replace(/^github\.event\.workflow_run\./, '').split('.').reduce((at: any, key) => at?.[key], event);
    const operands: unknown[] = [];
    const condition = String(job.if).replace(
      /([\w.]+|'[^']*')\s*==\s*([\w.]+|'[^']*')/g,
      (_, left: string, right: string) => `equal(operands[${operands.push(value(left)) - 1}], operands[${operands.push(value(right)) - 1}])`
    );
    expect(condition).not.toContain('github.');
    expect(condition).not.toContain("'");
    return new Function('equal', 'operands', `return (${condition});`)(equal, operands) as boolean;
  };

  function rerun({
    run = sourceRun, queue = {}, jobs = [], annotations = {}, fail = ''
  }: {
    run?: string[]; queue?: Record<string, number>; jobs?: [number, string, string][];
    annotations?: Record<number, string[]>; fail?: string;
  }) {
    const directory = mkdtempSync(join(tmpdir(), 'native-retry-'));
    try {
      const log = join(directory, 'gh.log');
      const summary = join(directory, 'summary.md');
      writeFileSync(log, '');
      writeFileSync(summary, '');
      writeFileSync(join(directory, 'run'), run.join('\t'));
      writeFileSync(join(directory, 'jobs'), jobs.map((row) => row.join('\t')).join('\n'));
      for (const [id, messages] of Object.entries(annotations)) {
        writeFileSync(join(directory, `annotations-${id}`), messages.map((message) => JSON.stringify(message)).join('\n'));
      }
      writeFileSync(
        join(directory, 'gh'),
        [
          '#!/bin/sh',
          `echo "$@" >> "${log}"`,
          ...(fail ? [`case "$*" in *${JSON.stringify(fail)}*) exit 1 ;; esac`] : []),
          'case "$*" in',
          `  *"actions/runs/77 --jq"*) cat "${directory}/run" ;;`,
          ...Object.entries(queue).map(([state, count]) => `  *"status=${state}&"*) echo ${count} ;;`),
          '  *"&status="*) echo 0 ;;',
          `  *"/attempts/1/jobs?"*) cat "${directory}/jobs" ;;`,
          `  *"/check-runs/"*) id=$(echo "$*" | sed 's|.*check-runs/\\([0-9]*\\)/.*|\\1|'); cat "${directory}/annotations-$id" 2>/dev/null || true ;;`,
          '  *rerun-failed-jobs*) ;;',
          '  *) exit 9 ;;',
          'esac'
        ].join('\n'),
        { mode: 0o755 }
      );
      const result = spawnSync('bash', ['--noprofile', '--norc', '-eo', 'pipefail', '-c', step.run], {
        encoding: 'utf8',
        env: {
          ...process.env,
          PATH: `${directory}:${process.env.PATH}`,
          REPO: repo,
          RUN_ID: '77',
          RUN_URL: runUrl,
          GITHUB_STEP_SUMMARY: summary
        }
      });
      const calls = readFileSync(log, 'utf8').trim().split('\n').filter(Boolean);
      return { ...result, calls, posted: calls.includes(rerunCall), summary: readFileSync(summary, 'utf8').trim() };
    } finally {
      rmSync(directory, { recursive: true, force: true });
    }
  }

  test('follows completed Native packages runs on main only', () => {
    expect(packages.name).toBe('Native packages');
    expect(retry.on).toEqual({
      workflow_run: { workflows: ['Native packages'], types: ['completed'], branches: ['main'] }
    });
    expect(Object.keys(retry.jobs)).toEqual(['rerun']);
    expect(retry.concurrency).toEqual({
      group: '${{ github.workflow }}-${{ github.event.workflow_run.id }}',
      'cancel-in-progress': false
    });
  });

  test('the token can re-run Actions jobs and read annotations, nothing else', () => {
    expect(retry.permissions).toEqual({});
    expect(job.permissions).toEqual({ actions: 'write', checks: 'read' });
  });

  test('one bash step and no action: nothing from the triggering run is checked out or executed', () => {
    expect(job['runs-on']).toBe('ubuntu-latest');
    expect(job['timeout-minutes']).toBe(5);
    expect(job.steps).toHaveLength(1);
    expect(step.uses).toBeUndefined();
    expect(step.shell).toBe('bash');
    expect(step.env).toEqual({
      GH_TOKEN: '${{ github.token }}',
      REPO: '${{ github.repository }}',
      RUN_ID: '${{ github.event.workflow_run.id }}',
      RUN_URL: '${{ github.event.workflow_run.html_url }}'
    });
    expect(step.run).not.toContain('${{');
  });

  test('acts only on a failed or cancelled first attempt of a push to main in this repository', () => {
    expect(triggered({})).toBe(true);
    expect(triggered({ conclusion: 'failure' })).toBe(true);
    expect(triggered({ run_attempt: '1' })).toBe(true);
    for (const conclusion of ['success', 'skipped', 'neutral', 'timed_out', 'action_required', 'startup_failure', null]) {
      expect(triggered({ conclusion }), String(conclusion)).toBe(false);
    }
    for (const event of ['pull_request', 'pull_request_target', 'workflow_dispatch', 'schedule', 'workflow_run']) {
      expect(triggered({ event }), event).toBe(false);
    }
    expect(triggered({ head_branch: 'release/0.4.x' })).toBe(false);
    expect(triggered({ head_repository: { full_name: 'someone/betteroffice' } })).toBe(false);
    expect(triggered({ path: '.github/workflows/other.yml' })).toBe(false);
  });

  test('a second attempt is never re-run, so a failure that repeats stays red', () => {
    for (const run_attempt of [2, 3, '2']) {
      expect(triggered({ run_attempt })).toBe(false);
      expect(triggered({ run_attempt, conclusion: 'failure' })).toBe(false);
    }
  });

  test('a re-run of this helper never requests another attempt', () => {
    expect(triggered({}, 2)).toBe(false);
    expect(triggered({ conclusion: 'failure' }, 2)).toBe(false);
  });

  test.each([
    ['attempt 2 already exists', ['.github/workflows/native-packages.yml', 'push', 'main', repo, '2', 'completed', 'failure'], 'is on attempt 2 (completed), so it was already re-run.'],
    ['attempt 2 is running', ['.github/workflows/native-packages.yml', 'push', 'main', repo, '2', 'in_progress', ''], 'is on attempt 2 (in_progress), so it was already re-run.'],
    ['the branch differs in case', ['.github/workflows/native-packages.yml', 'push', 'Main', repo, '1', 'completed', 'failure'], "is not a push to main of this repository's Native packages workflow."],
    ['the workflow file differs', ['.github/workflows/other.yml', 'push', 'main', repo, '1', 'completed', 'failure'], "is not a push to main of this repository's Native packages workflow."],
    ['the head is a fork', ['.github/workflows/native-packages.yml', 'push', 'main', 'someone/betteroffice', '1', 'completed', 'failure'], "is not a push to main of this repository's Native packages workflow."]
  ])('checks the live run right before re-running: not when %s', (_, run, reason) => {
    const result = rerun({ run, jobs: [[10, 'failure', 'dist (docx) / aarch64-apple-darwin']] });
    expect(result.status, result.stderr).toBe(0);
    expect(result.calls).toEqual([...queueCalls, jobsCall, runCall]);
    expect(result.summary).toBe(`Not re-run: ${runUrl} ${reason}`);
  });

  test('accepts a live path that names its ref', () => {
    const result = rerun({
      run: ['.github/workflows/native-packages.yml@main', 'push', 'main', repo, '1', 'completed', 'failure'],
      jobs: [[10, 'failure', 'dist (docx) / aarch64-apple-darwin']]
    });
    expect(result.status, result.stderr).toBe(0);
    expect(result.calls).toEqual([...queueCalls, jobsCall, runCall, rerunCall]);
  });

  test.each(['requested', 'queued', 'pending', 'waiting'])('does not displace a newer %s run of the queue', (state) => {
    const result = rerun({ queue: { [state]: 1 }, jobs: [[10, 'failure', 'dist (docx) / aarch64-apple-darwin']] });
    expect(result.status, result.stderr).toBe(0);
    expect(result.posted).toBe(false);
    expect(result.summary).toBe(
      `Not re-run: another Native packages run on main is ${state}.`
    );
  });

  test('re-runs a job the provider cancelled without a reason and says so in the summary', () => {
    const result = rerun({
      jobs: [[10, 'cancelled', 'dist (pptx) / x86_64-apple-darwin']],
      annotations: { 10: ['The operation was canceled.'] }
    });
    expect(result.status, result.stderr).toBe(0);
    expect(result.calls).toEqual([...queueCalls, jobsCall, annotationsCall(10), runCall, rerunCall]);
    expect(result.summary).toBe(
      `Requested one re-run of ${runUrl}; attempt 1 (${runUrl}/attempts/1) ended with: dist (pptx) / x86_64-apple-darwin (cancelled).`
    );
  });

  test('re-runs failed jobs without reading their annotations', () => {
    const result = rerun({
      run: ['.github/workflows/native-packages.yml', 'push', 'main', repo, '1', 'completed', 'failure'],
      jobs: [[10, 'failure', 'dist (docx) / aarch64-apple-darwin'], [11, 'cancelled', 'dist (docx) / x86_64-apple-darwin']],
      annotations: { 11: ['The job was not acquired by Runner of type hosted even after multiple attempts'] }
    });
    expect(result.status, result.stderr).toBe(0);
    expect(result.calls).toEqual([...queueCalls, jobsCall, annotationsCall(11), runCall, rerunCall]);
    expect(result.summary).toBe(
      `Requested one re-run of ${runUrl}; attempt 1 (${runUrl}/attempts/1) ended with: dist (docx) / aarch64-apple-darwin (failure), dist (docx) / x86_64-apple-darwin (cancelled).`
    );
  });

  test.each([
    ['a person', 'The run was canceled by @octocat.'],
    ['a bot', 'The run was canceled by @dependabot[bot].'],
    ['a newer run', 'Canceling since a higher priority waiting request for Native packages-refs/heads/main exists'],
    ['a newer run of a quoted group', "Canceling since a higher priority waiting request for 'native-main' exists"]
  ])('does not re-run a run cancelled by %s', (_, message) => {
    const result = rerun({
      jobs: [[10, 'cancelled', 'dist (docx) / aarch64-apple-darwin'], [11, 'cancelled', 'dist (xlsx) / aarch64-apple-darwin']],
      annotations: { 10: ['The operation was canceled.'], 11: ['The operation was canceled.', message] }
    });
    expect(result.status, result.stderr).toBe(0);
    expect(result.posted).toBe(false);
    expect(result.summary).toBe(`Not re-run: ${runUrl} was stopped on purpose: ${message}`);
  });

  test.each([
    'The run was canceled by octocat.',
    'The run was canceled by @octocat. Again',
    'Note: The run was canceled by @octocat.',
    'The run was canceled by @octocat.\nThe operation was canceled.',
    'Canceling since a higher priority waiting request exists'
  ])('treats an unrecognised message as infrastructure and re-runs once: %j', (message) => {
    const result = rerun({ jobs: [[10, 'cancelled', 'dist (docx) / aarch64-apple-darwin']], annotations: { 10: [message] } });
    expect(result.status, result.stderr).toBe(0);
    expect(result.posted).toBe(true);
  });

  test('a run with no failed or cancelled job is not re-run', () => {
    const result = rerun({});
    expect(result.status, result.stderr).toBe(0);
    expect(result.posted).toBe(false);
    expect(result.summary).toBe(`Not re-run: ${runUrl}/attempts/1 has no failed or cancelled job.`);
  });

  test.each([
    ['the live run', 'actions/runs/77 --jq'],
    ['the queue', 'status=pending&'],
    ['the jobs', '/attempts/1/jobs?'],
    ['the annotations', '/check-runs/10/'],
    ['the re-run', 'rerun-failed-jobs']
  ])('a failed API call for %s fails the job and claims no retry', (_, fail) => {
    const result = rerun({ jobs: [[10, 'cancelled', 'dist (docx) / aarch64-apple-darwin']], fail });
    expect(result.status).not.toBe(0);
    expect(result.calls.at(-1)).toContain(fail);
    expect(result.summary).toBe(`No re-run confirmed: a GitHub API call for ${runUrl} failed.`);
  });
});
