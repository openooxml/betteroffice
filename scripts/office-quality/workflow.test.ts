import { spawnSync } from 'node:child_process';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { expect, test } from 'bun:test';
import { JOB_TIMEOUT_MINUTES } from './shards.mjs';
import { CHANNELS, ENGINE_TIMEOUT, HELPER_TIMEOUT, PARALLELISM, SHARD_SIZE, ROUNDTRIP_MATRICES, MAX_MATRIX_JOBS, roundtripMatrices, roundtripShards } from './roundtrip.mjs';

const workflowText = await readFile(new URL('../../.github/workflows/visual-fidelity.yml', import.meta.url), 'utf8');
const workflow = Bun.YAML.parse(workflowText) as any;
const { prepare, measure, publish, renumber } = workflow.jobs;
const sourceCheckout = (job: any, path = '.source/native-source') =>
  job.steps.find((step: any) => step.uses?.startsWith('actions/checkout@') && step.with?.path === path);

test('one frozen plan feeds independent format jobs at the same source revision', () => {
  expect(prepare['timeout-minutes']).toBe(20);
  expect(workflow.on.workflow_dispatch.inputs.collection.default).toBe('office-quality');
  expect(workflow.on.workflow_dispatch.inputs.corpus_origin.default).toBe('');
  expect(workflow.env.QUALITY_CORPUS_ORIGIN).toBe('${{ inputs.corpus_origin }}');
  const plan = prepare.steps.find((step: any) => step.id === 'plan');
  expect(plan.env.QUALITY_COLLECTION).toBeUndefined();
  expect(plan.run.split('\n').slice(0, 2)).toEqual([
    `collection=$(jq -r '.inputs | .collection // "${workflow.on.workflow_dispatch.inputs.collection.default}"' "$GITHUB_EVENT_PATH")`,
    'QUALITY_COLLECTION="$collection" node scripts/office-quality/private-step.mjs plan -- node scripts/office-quality/plan.mjs',
  ]);
  expect(prepare.outputs.formats).toBe('${{ steps.plan.outputs.formats }}');
  expect(measure.needs).toBe('prepare');
  expect(prepare.outputs['measure-shards']).toBe('${{ steps.plan.outputs.measure-shards }}');
  expect(prepare.steps.find((step: any) => step.id === 'plan').run)
    .toContain('measure-shards=${JSON.stringify(measureMatrix(plan))}');
  expect(measure.strategy).toEqual({
    'fail-fast': false,
    'max-parallel': "${{ fromJSON(needs.prepare.outputs.parallel)['measure'] }}",
    matrix: { include: '${{ fromJSON(needs.prepare.outputs.measure-shards) }}' },
  });
  const checkout = measure.steps.find((step: any) => step.uses?.startsWith('actions/checkout@'));
  expect(checkout.with.ref).toBe('${{ needs.prepare.outputs.source-sha }}');
  const evaluate = measure.steps.find(
    (step: any) => step.run === 'node scripts/office-quality/private-step.mjs measure -- node scripts/office-quality/run.mjs'
  );
  const exclude = measure.steps.findIndex((step: any) => step.name === 'Keep workflow tools out of measured source status');
  expect(exclude).toBeGreaterThan(measure.steps.indexOf(sourceCheckout(measure, '.workflow-tools')));
  expect(exclude).toBeLessThan(measure.steps.indexOf(evaluate));
  expect(measure.steps[exclude].run).toContain('git rev-parse --git-path info/exclude');
  expect(measure.steps[exclude].run).toContain("printf '\\n/.workflow-tools/\\n' >> \"$exclude\"");
  expect(evaluate.env.QUALITY_PLAN).toBe('${{ runner.temp }}/fidelity-plan/plan.json');
  expect(evaluate.env.QUALITY_FORMAT).toBe('${{ matrix.format }}');
  expect(evaluate.env.QUALITY_SHARD).toBe('${{ matrix.shard }}');
});

test('every job feeding the report runs on the runner image the plan recorded', () => {
  expect(prepare['runs-on']).toBe('ubuntu-24.04');
  expect(prepare.outputs['runner-image']).toBe('${{ steps.runner.outputs.image }}');
  for (const name of publish.needs.filter((name: string) => name !== 'prepare')) {
    const [guard] = workflow.jobs[name].steps;
    expect(workflow.jobs[name]['runs-on']).toBe('ubuntu-24.04');
    expect(guard.env.PLANNED_IMAGE).toBe('${{ needs.prepare.outputs.runner-image }}');
    expect(guard.run).toContain('"$ImageVersion" != "$PLANNED_IMAGE"');
  }
});

test('only the reconciler publishes reports and renders after every format succeeds', () => {
  expect(publish.needs).toEqual(['prepare', 'measure', 'docx-benchmark', 'xlsx-benchmark', 'pptx-benchmark', 'xlsx-fidelity', 'roundtrip-a', 'roundtrip-b', 'timing']);
  expect(publish.if).not.toContain('always()');
  expect(
    measure.steps.some((step: any) => step.run?.includes('publish-renders.mjs'))
  ).toBe(false);
  const merge = publish.steps.findIndex((step: any) => step.run?.includes('merge.mjs'));
  const renders = publish.steps.findIndex((step: any) =>
    step.run?.includes('publish-renders.mjs')
  );
  const runtime = publish.steps.findIndex((step: any) =>
    step.uses?.startsWith('oven-sh/setup-bun@')
  );
  const readme = publish.steps.findIndex(
    (step: any) => step.name === README_WRITER
  );
  expect(merge).toBeGreaterThan(-1);
  expect(runtime).toBeGreaterThan(merge);
  expect(runtime).toBeLessThan(renders);
  expect(publish.steps[runtime].if).toBe(publish.steps[renders].if);
  expect(publish.steps[renders].run).toBe('bun scripts/office-quality/publish-renders.mjs');
  expect(publish.steps[renders].env.CLOUDFLARE_API_TOKEN).toBe('${{ secrets.CLOUDFLARE_API_TOKEN }}');
  expect(publish.steps.some((step: any) => step.run?.includes('wrangler'))).toBe(false);
  expect(renders).toBeGreaterThan(merge);
  expect(readme).toBeGreaterThan(renders);
  expect(publish.steps[renders]['continue-on-error']).toBeUndefined();
  expect(publish.steps[1].env.SOURCE_SHA).toBe('${{ needs.prepare.outputs.source-sha }}');
});

test('every measure shard has its own artifacts, and the reconciler collects them by pattern', () => {
  const downloads = publish.steps.filter(
    (step: any) => step.uses?.startsWith('actions/download-artifact@')
  );
  expect(downloads.filter((step: any) => step.with.pattern).map((step: any) => [step.with.pattern, step.with.path, step.if])).toEqual([
    ['visual-fidelity-report-*', '${{ runner.temp }}/fidelity-parts', '${{ !inputs.private_corpus }}'],
    ['visual-fidelity-renders-*', '${{ runner.temp }}/fidelity-parts', "inputs.publish_renders && inputs.corpus_origin == ''"],
    ['docx-benchmark-report-*', '${{ runner.temp }}/fidelity-parts', expect.any(String)],
    ['xlsx-benchmark-report-*', '${{ runner.temp }}/fidelity-parts', expect.any(String)],
    ['pptx-benchmark-report-*', '${{ runner.temp }}/fidelity-parts', expect.any(String)],
    ['xlsx-fidelity-report-*', '${{ runner.temp }}/fidelity-parts', expect.any(String)],
    ['roundtrip-report-*', '${{ runner.temp }}/fidelity-parts', expect.any(String)],
  ]);
  expect(downloads.some((step: any) => String(step.with.name ?? '').startsWith('visual-fidelity-re'))).toBe(false);
  for (const step of downloads.filter((step: any) => step.with.pattern)) expect(step.with['merge-multiple']).toBeUndefined();
  const uploads = measure.steps.filter((step: any) => step.uses?.startsWith('actions/upload-artifact@'));
  expect(uploads.map((step: any) => step.with.name)).toEqual([
    'visual-fidelity-report-${{ matrix.format }}-${{ matrix.shard }}',
    'visual-fidelity-renders-${{ matrix.format }}-${{ matrix.shard }}',
  ]);
});

test('native builds and paired DOCX shards are isolated from browser measurements', () => {
  const build = workflow.jobs['native-build'];
  const benchmark = workflow.jobs['docx-benchmark'];
  expect(build.needs).toBe('prepare');
  expect(build.strategy.matrix.channel).toEqual(['published', 'commit']);
  expect(sourceCheckout(build).with.ref).toContain('needs.prepare.outputs.docx-published-source');
  expect(benchmark.needs).toEqual(['prepare', 'native-build', 'libreoffice-archive']);
  expect(benchmark.strategy.matrix.shard).toBe('${{ fromJSON(needs.prepare.outputs.docx-shards) }}');
  expect(benchmark['runs-on']).toBe('ubuntu-24.04');
  expect(benchmark.steps.some((step: any) => step.run?.includes('playwright'))).toBe(false);
  expect(benchmark.steps.some((step: any) => step.run?.includes('chmod +x'))).toBe(true);
  expect(build.steps.find((step: any) => step.name === 'Compile the complete native DOCX CLI').run)
    .toContain('if [ "$CHANNEL" = "commit" ]; then options+=(--lines); fi');
  const selfTest = benchmark.steps.find((step: any) => step.name === 'Check DOCX first divergence on synthetic pages');
  expect(selfTest.run).toBe('python scripts/office-quality/first_divergence.py --self-test');
  expect(benchmark.steps.indexOf(selfTest)).toBeLessThan(benchmark.steps.findIndex((step: any) =>
    step.name === 'Measure native CLI times and LibreOffice fidelity'));
  expect(publish.if).toContain("needs.docx-benchmark.result == 'success'");
  const merge = publish.steps.find((step: any) => step.run?.includes('merge.mjs'));
  expect(merge.env.QUALITY_REQUIRE_DOCX_BENCHMARK).toBe('true');
});


test('XLSX calculation and PPTX LibreOffice run independently and gate publication', () => {
  const xlsx = workflow.jobs['xlsx-benchmark'];
  const pptx = workflow.jobs['pptx-benchmark'];
  expect(xlsx.needs).toEqual(['prepare', 'xlsx-native-build', 'libreoffice-archive']);
  expect(xlsx.strategy.matrix.shard).toBe('${{ fromJSON(needs.prepare.outputs.xlsx-shards) }}');
  expect(pptx.needs).toEqual(['prepare', 'pptx-native-build', 'libreoffice-archive']);
  expect(pptx.strategy).toEqual({ 'fail-fast': false, 'max-parallel': "${{ fromJSON(needs.prepare.outputs.parallel)['pptx-benchmark'] }}",
    matrix: { shard: '${{ fromJSON(needs.prepare.outputs.pptx-shards) }}' } });
  expect(prepare.outputs['pptx-shards']).toBe('${{ steps.plan.outputs.pptx-shards }}');
  expect(pptx.steps.find((step: any) => String(step.run ?? '').includes('pptx-benchmark.mjs')).env.QUALITY_SHARD).toBe('${{ matrix.shard }}');
  expect(pptx.steps.filter((step: any) => step.uses?.startsWith('actions/upload-artifact@')).map((step: any) => step.with.name))
    .toEqual(['pptx-benchmark-report-${{ matrix.shard }}', 'pptx-benchmark-diagnostics-${{ matrix.shard }}']);
  expect(publish.steps.find((step: any) => step.with?.pattern === 'pptx-benchmark-report-*')).toBeDefined();
  expect(sourceCheckout(workflow.jobs['pptx-native-build']).with.ref).toContain('needs.prepare.outputs.pptx-published-source');
  expect(pptx.steps.find((step: any) => step.run?.includes('pptx_benchmark.py')).env.QUALITY_NATIVE).toBe('${{ runner.temp }}/native');
  expect(publish.if).toContain("needs.xlsx-benchmark.result == 'success'");
  expect(publish.if).toContain("needs.pptx-benchmark.result == 'success'");
  const merge = publish.steps.find((step: any) => step.run?.includes('merge.mjs'));
  expect(merge.env.QUALITY_REQUIRE_PPTX_BENCHMARK).toBe('true');
  expect(merge.env.QUALITY_REQUIRE_XLSX_BENCHMARK).toBe('true');
  const builds = workflow.jobs['xlsx-native-build'];
  expect(builds.strategy.matrix.channel).toEqual(['published','commit']);
  expect(sourceCheckout(builds).with.ref).toContain('needs.prepare.outputs.xlsx-published-source');
});


test('XLSX fidelity covers every planned workbook independently of calculation workers', () => {
  const fidelity = workflow.jobs['xlsx-fidelity'];
  expect(fidelity.needs).toEqual(['prepare', 'libreoffice-archive']);
  expect(fidelity.strategy.matrix.shard).toBe('${{ fromJSON(needs.prepare.outputs.xlsx-fidelity-shards) }}');
  expect(fidelity.if).toBe("contains(fromJSON(needs.prepare.outputs.formats), 'xlsx')");
  expect(publish.if).toContain("needs.xlsx-fidelity.result == 'success'");
  expect(publish.steps.find((step: any) => step.run?.includes('merge.mjs')).env.QUALITY_REQUIRE_XLSX_FIDELITY).toBe('true');
});


test('native parse/edit/save probes run independently and gate the final report', () => {
  const build = workflow.jobs['roundtrip-build'];
  expect(build.needs).toBe('prepare');
  expect(build.strategy.matrix.include).toBe('${{ fromJSON(needs.prepare.outputs.roundtrip-builds) }}');
  expect(sourceCheckout(build, '.source/roundtrip-source').with.ref).toBe('${{ matrix.source }}');
  expect(workflow.jobs.roundtrip).toBeUndefined();
  const [first, second] = ['a', 'b'].map(half => {
    const probe = workflow.jobs[`roundtrip-${half}`];
    expect(prepare.outputs[`roundtrip-shards-${half}`]).toBe(`\${{ steps.plan.outputs.roundtrip-shards-${half} }}`);
    expect(probe.needs).toEqual(['prepare', 'roundtrip-build', 'libreoffice-archive']);
    expect(probe.strategy).toEqual({'fail-fast': false, 'max-parallel': `\${{ fromJSON(needs.prepare.outputs.parallel)['roundtrip-${half}'] }}`,
      matrix: {include: `\${{ fromJSON(needs.prepare.outputs.roundtrip-shards-${half}) }}`}});
    expect(probe.env.LO_PYTHON).toBe('/opt/libreoffice26.2/program/python');
    expect(probe.steps.some((step: any) => step.run?.includes('install-libreoffice.sh'))).toBe(true);
    return probe;
  });
  expect(prepare.outputs['roundtrip-shards']).toBeUndefined();
  expect(prepare.steps.find((step: any) => step.id === 'plan').run).toContain('roundtripMatrices(plan)');
  expect(first.if).toBeUndefined();
  expect(second.if).toBe("needs.prepare.outputs.roundtrip-shards-b != '[]'");
  expect(second.steps).toEqual(first.steps);
  expect(second.env).toEqual(first.env);
  expect(second['timeout-minutes']).toBe(first['timeout-minutes']);
  expect(publish.if).toContain("needs.roundtrip-a.result == 'success'");
  expect(publish.if).toContain("(needs.prepare.outputs.roundtrip-shards-b == '[]' || needs.roundtrip-b.result == 'success')");
  expect(publish.steps.find((step: any) => step.run?.includes('merge.mjs')).env.QUALITY_REQUIRE_ROUNDTRIP).toBe('true');
});

test('a shard of the slowest possible samples still finishes inside the job timeout', () => {
  const probe = workflow.jobs['roundtrip-a'];
  const worstSeconds =
    Math.ceil(SHARD_SIZE / PARALLELISM) *
    (CHANNELS.length * (ENGINE_TIMEOUT + HELPER_TIMEOUT) + HELPER_TIMEOUT);
  expect(worstSeconds).toBe(44 * 60);
  expect(probe['timeout-minutes']).toBeGreaterThan(worstSeconds / 60);
  expect(worstSeconds).toBeLessThan(probe['timeout-minutes'] * 60 * 0.75);
});

test('a custom corpus origin never publishes renders, and a dispatch asking for both fails before planning', () => {
  const RENDERS = "inputs.publish_renders && inputs.corpus_origin == ''";
  const guard = prepare.steps.find((step: any) => step.name === 'Keep custom-origin runs off the public render viewer');
  expect(guard.if).toBe("inputs.corpus_origin != '' && inputs.publish_renders");
  expect(guard.run).toContain('exit 1');
  expect(prepare.steps.indexOf(guard)).toBeLessThan(prepare.steps.findIndex((step: any) => step.id === 'plan'));
  const gated = Object.values<any>(workflow.jobs).flatMap((job) => job.steps ?? [])
    .filter((step: any) => step !== guard && step.name !== 'Keep report-only runs off the public render viewer' &&
      String(step.if ?? '').includes('publish_renders'));
  expect(gated.length).toBe(4);
  for (const step of gated) expect(String(step.if).startsWith(RENDERS)).toBe(true);
  const publishing = publish.steps.find((step: any) => String(step.run ?? '').includes('publish-renders.mjs'));
  expect(publishing.if).toBe(`${RENDERS} && !inputs.private_corpus && github.repository == 'openooxml/betteroffice'`);
  const reconcile = publish.steps.find((step: any) => step.name === 'Reconcile the format reports');
  expect(reconcile.env.QUALITY_REQUIRE_RENDERS).toBe(`\${{ ${RENDERS} }}`);
});

const steps = Object.entries<any>(workflow.jobs).flatMap(([job, definition]) =>
  (definition.steps ?? []).map((step: any) => ({ job, step })));
const CORPUS_FREE = new Set(['build-native.mjs', 'build-format.mjs', 'build-roundtrip.mjs', 'native-fonts.ts',
  'install-libreoffice.sh', 'fetch-libreoffice.sh', 'asset-cache.mjs', 'publish-renders.mjs', 'shards.mjs', 'readme.mjs', 'first_divergence.py']);
const BINARY_ARTIFACTS = new Map<string, readonly string[]>([
  ...['docx', 'pptx', 'xlsx'].map((format) => [
    format + '-native-${{ matrix.channel }}',
    ['${{ runner.temp }}/native/${{ matrix.channel }}/' + format + '-native-bench',
      '${{ runner.temp }}/native/${{ matrix.channel }}/build.json',
      ...(format === 'docx' ? ["${{ matrix.channel == 'commit' && format('{0}/native/commit/docx-native-lines', runner.temp) || '' }}"] : [])],
  ] as const),
  ['docx-native-fonts', ['${{ runner.temp }}/native-fonts']],
  ['roundtrip-native-${{ matrix.format }}-${{ matrix.channel }}', [
    '${{ runner.temp }}/roundtrip-native/${{ matrix.format }}-roundtrip-bench',
    '${{ runner.temp }}/roundtrip-native/build.json',
  ]],
]);
const README = '${{ inputs.private_corpus && inputs.publish_readme && !inputs.report_only }}';
const README_WRITER = 'Replace the generated README benchmark block';
const PRIVATE_OFF = /(^|&& |^\$\{\{ )!inputs\.private_corpus( &&|$| \}\}$)/;
const NUMBERED_OK = "inputs.private_corpus && steps.numbered.outcome == 'success'";
const NUMBERED_PATHS = ['numbered.json', 'large-set-numbered.json', 'first-divergence.json']
  .map((file) => '${{ runner.temp }}/fidelity-numbered/' + file + '\n').join('');
const MEASUREMENT = "github.ref == 'refs/heads/main' && inputs.renumber_run == ''";
const RENUMBER = "github.ref == 'refs/heads/main' && inputs.private_corpus && inputs.renumber_run != ''";
const NUMBERING_ENV = {
  BENCHMARK_NUMBERING_KEY: '${{ secrets.BENCHMARK_NUMBERING_KEY }}',
  PRIVATE_R2_READ_SECRET: '${{ secrets.PRIVATE_R2_READ_SECRET }}',
  QUALITY_REPORT: '${{ runner.temp }}/fidelity-report/report.json',
  QUALITY_AGGREGATE: '${{ runner.temp }}/fidelity-report/aggregate.json',
  QUALITY_OUTPUT: '${{ runner.temp }}/fidelity-numbered',
};

test('renumbering skips measurement and publication', () => {
  expect(workflow.on.workflow_dispatch.inputs.renumber_run).toMatchObject({ default: '', type: 'string' });
  expect(renumber.if).toBe(RENUMBER);
  for (const [name, job] of Object.entries<any>(workflow.jobs)) {
    if (name === 'renumber') continue;
    if (name === 'publish') expect(job.if).toContain("inputs.renumber_run == ''");
    else if (!job.needs) expect(job.if).toBe(MEASUREMENT);
    else {
      expect([job.needs].flat()).toContain('prepare');
      if (job.if?.includes('!cancelled()')) expect(job.if).toContain("needs.prepare.result == 'success'");
    }
  }
});

test('large images require explicit private dispatch and repository opt-in', () => {
  expect(workflow.on.workflow_dispatch.inputs.publish_large_images).toMatchObject({ default: false, type: 'boolean' });
  const upload = measure.steps.find((step: any) => step.name === 'Publish large-set page images');
  const attach = publish.steps.find((step: any) => step.name === 'Attach the large-set image manifest');
  const switches = "inputs.private_corpus && inputs.publish_large_images && vars.BENCHMARK_LARGE_IMAGES == 'true' && !inputs.report_only";
  expect(upload.if).toBe(switches);
  expect(attach.if).toBe(`${switches} && steps.numbered.outcome == 'success'`);
  for (const step of [upload, attach])
    expect(step.env).toMatchObject({
      PUBLISH_LARGE_IMAGES: '${{ inputs.publish_large_images }}',
      BENCHMARK_LARGE_IMAGES: '${{ vars.BENCHMARK_LARGE_IMAGES }}',
    });
  expect(upload.run).toContain('bun scripts/office-quality/publish-large-images.mjs');
  expect(measure.steps.indexOf(upload)).toBeGreaterThan(measure.steps.findIndex((step: any) => step.run?.includes('run.mjs')));
  expect(measure.steps.indexOf(upload)).toBeLessThan(measure.steps.findIndex((step: any) => step.name === 'Keep the report in the private bucket'));
  expect(publish.steps.indexOf(attach)).toBeGreaterThan(publish.steps.findIndex((step: any) => step.id === 'numbered'));
  expect(publish.steps.indexOf(attach)).toBeLessThan(publish.steps.findIndex((step: any) => step.with?.name === 'visual-fidelity-numbered'));
});

test('private corpus runs are an explicit input that refuses sample lists and render publishing', () => {
  expect(workflow.on.workflow_dispatch.inputs.private_corpus).toEqual({
    description: 'Private corpus run with aggregate and numbered results',
    default: false, required: false, type: 'boolean',
  });
  expect(workflow.env.QUALITY_PRIVATE).toBe("${{ inputs.private_corpus && 'true' || 'false' }}");
  const guard = prepare.steps.find((step: any) => step.name === 'Refuse private sample lists, custom origins and render publishing');
  expect(prepare.steps.indexOf(guard)).toBeLessThan(prepare.steps.findIndex((step: any) => step.id === 'plan'));
  expect(guard.if).toBe('inputs.private_corpus');
  expect(guard.env).toEqual({
    SAMPLES_GIVEN: "${{ inputs.samples != '' }}",
    PUBLISH_RENDERS: '${{ inputs.publish_renders }}',
    ORIGIN_GIVEN: "${{ inputs.corpus_origin != '' }}",
  });
  expect(guard.run).toContain('[ "$ORIGIN_GIVEN" != false ]');
  expect(guard.run).toContain('exit 1');
});

test('collection expressions appear only in conditions and public asset cache selection', () => {
  const collection = /\binputs\s*(?:\.\s*collection\b|\[\s*['"]collection['"]\s*\])/i;
  const cache = "          QUALITY_ASSET_CACHE: ${{ !inputs.private_corpus && inputs.corpus_origin == '' && inputs.collection == 'office-quality' && format('{0}/fidelity-assets', runner.temp) || '' }}";
  let section = '';
  const unexpected = [];
  for (const [index, line] of workflowText.split('\n').entries()) {
    if (/^ {0,8}\S/.test(line)) section = line;
    if (collection.test(line) && !/^(?: {4}| {8}| {6}- )if: /.test(line) &&
        !(section === '        env:' && line === cache)) unexpected.push(`${index + 1}: ${line.trim()}`);
  }
  expect(unexpected).toEqual([]);
});

test('every corpus reader and private bucket command runs through the private-step wrapper', () => {
  const labels: string[] = [];
  let bucketCommands = 0;
  const bucketWrapper = /^(?:cd "\$RUNNER_TEMP" && QUALITY_PRIVATE_LOGS="\$RUNNER_TEMP\/private-store-logs" )?node (?:scripts\/office-quality\/private-step\.mjs|"\$GITHUB_WORKSPACE\/scripts\/office-quality\/private-step\.mjs") (?:fetch-plan|fetch-reports|keep-report|keep-diagnostics|keep-logs) -- node (?:scripts\/office-quality\/private-store\.mjs|"\$GITHUB_WORKSPACE\/scripts\/office-quality\/private-store\.mjs"|"\$store") (?:get|put) (?:(?!\$\()[^;&|`])+$/;
  for (const { job, step } of steps) {
    for (const line of String(step.run ?? '').split('\n')) {
      const command = line.trim();
      if (command === 'store=scripts/office-quality/private-store.mjs') continue;
      if (/private-store\.mjs|\$(?:store\b|\{store\})/.test(command)) {
        expect(command.replace(/^if \$\{\{ [^;]+ \}\}; then (.+); fi$/, '$1')).toMatch(bucketWrapper);
        bucketCommands += 1;
        continue;
      }
      const invoked = [...line.matchAll(/\b(?:node|python3?|bun|bash) scripts\/office-quality\/([\w.-]+\.(?:mjs|py|ts|sh))/g)].map((match) => match[1]);
      if (!invoked.length || invoked.every((name) => CORPUS_FREE.has(name))) continue;
      const wrapped = command.match(/^(?:QUALITY_COLLECTION="\$collection" )?node scripts\/office-quality\/private-step\.mjs ([a-z0-9-]+) -- (node|python|bun) scripts\/office-quality\/[\w.-]+$/);
      expect({ job, command, wrapped: Boolean(wrapped) }).toEqual({ job, command, wrapped: true });
      labels.push(`${job}/${wrapped![1]}`);
    }
  }
  expect(bucketCommands).toBeGreaterThan(20);
  expect(labels.length).toBe(22);
  expect(new Set(labels).size).toBe(labels.length);
});

test('all artifact uploads keep private plans, raw reports, renders and diagnostics out of GitHub', () => {
  const privateUploads = [];
  for (const { job, step } of steps) {
    const uses = String(step.uses ?? '');
    if (uses.startsWith('actions/upload-artifact@')) {
      const binaryPaths = BINARY_ARTIFACTS.get(step.with.name);
      if (binaryPaths && step.with.path.trim().split('\n').every((path: string) => binaryPaths.includes(path))) continue;
      if (step.if === 'inputs.private_corpus' || step.if === NUMBERED_OK || workflow.jobs[job].if === RENUMBER) {
        privateUploads.push({ job, if: step.if, ...step.with });
        continue;
      }
      expect({ job, name: step.with.name, if: step.if }).toEqual({ job, name: step.with.name, if: expect.stringMatching(PRIVATE_OFF) });
      expect(step.if).not.toContain('||');
    }
    if (uses.startsWith('actions/cache') && step.with.path.includes('fidelity-assets') || step.id === 'asset-cache' || String(step.run ?? '').includes('publish-renders.mjs') ||
        ['oven-sh/setup-bun@0c5077e51419868618aeaa5fe8019c62421857d6'].includes(uses) && job === 'publish' ||
        false)
      expect({ job, name: step.name ?? uses, if: step.if }).toEqual({ job, name: step.name ?? uses, if: expect.stringMatching(PRIVATE_OFF) });
    if (step.name === 'Detect a changed report') expect(step.if).toBe(README);
    if (step.name === README_WRITER) expect(step.if).toBe(README);
    const cache = step.env?.QUALITY_ASSET_CACHE;
    if (cache !== undefined) expect(cache).toStartWith('${{ !inputs.private_corpus && ');
  }
  expect(privateUploads.sort((a, b) => a.name.localeCompare(b.name))).toEqual([
    { job: 'publish', if: 'inputs.private_corpus', name: 'visual-fidelity', path: AGGREGATE_ONLY, 'if-no-files-found': 'error', 'retention-days': 30 },
    { job: 'publish', if: NUMBERED_OK, name: 'visual-fidelity-numbered', path: NUMBERED_PATHS, 'if-no-files-found': 'ignore', 'retention-days': 30 },
    { job: 'renumber', if: undefined, name: 'visual-fidelity-numbered', path: NUMBERED_PATHS, 'if-no-files-found': 'error', 'retention-days': 30 },
  ]);
  const mint = publish.steps.find((step: any) => step.name === 'Mint the bot token');
  const mintPr = publish.steps.find((step: any) => step.name === 'Mint the bot token for a pull request');
  const commit = publish.steps.find((step: any) => step.name === 'Commit only the generated README');
  expect([mint.if, mintPr.if, commit.if]).toEqual([
    "steps.changed.outputs.value == 'true' && !inputs.readme_pr",
    "steps.changed.outputs.value == 'true' && inputs.readme_pr",
    "steps.changed.outputs.value == 'true'",
  ]);
  expect([mint.id, mintPr.id]).toEqual(['bot', 'botpr']);
  expect(mint.uses).toBe('actions/create-github-app-token@f418cff399f7aef4c2f0ad47e25ca7a6abbdd6fc');
  expect(mintPr.uses).toBe(mint.uses);
  expect(mint.with['permission-pull-requests']).toBeUndefined();
  expect(mintPr.with).toEqual({ ...mint.with, 'permission-pull-requests': 'write' });
  expect(commit.env.GH_TOKEN).toBe('${{ steps.bot.outputs.token || steps.botpr.outputs.token }}');
});

test('direct README publishing retries fast-forward pushes of only the generated commit', () => {
  const commit = publish.steps.find((step: any) => step.name === 'Commit only the generated README');
  const script = String(commit.run);
  const [beforeElse, directPush] = script.split('\nelse\n');
  expect(script).toStartWith('set -euo pipefail\n');
  expect(beforeElse.split('if [ "$README_PR" = true ]; then\n')[1]).toBe([
    '  head_branch="benchmarks/readme-$GITHUB_RUN_ID-$GITHUB_RUN_ATTEMPT"',
    '  git push origin "HEAD:refs/heads/$head_branch"',
    '  gh pr create --base "$TARGET_BRANCH" --head "$head_branch" \\',
    "    --title 'docs(ci): refresh benchmarks' \\",
    '    --body "Generated by the Benchmarks workflow run at $GITHUB_SERVER_URL/$GITHUB_REPOSITORY/actions/runs/$GITHUB_RUN_ID."',
  ].join('\n'));
  expect(directPush).toContain('readme_commit=$(git rev-parse HEAD)\n  for attempt in 1 2 3; do\n    if ! git fetch origin "refs/heads/$TARGET_BRANCH"; then\n      sleep $((attempt * 10))\n      continue\n    fi');
  expect(directPush).toContain('target_head=$(git rev-parse FETCH_HEAD)\n    if git diff --quiet "$target_head" "$readme_commit" -- README.md scripts/office-quality/large-set.json scripts/office-quality/large-set-numbered.json; then\n      echo "$TARGET_BRANCH already carries this benchmark README block"\n      exit 0\n    fi');
  expect(directPush).toContain('if [ "$target_head" != "$(git rev-parse HEAD^)" ]; then\n      git checkout --detach "$target_head"');
  expect(directPush).toContain('if ! git cherry-pick "$readme_commit"; then');
  expect(directPush).toContain('git cherry-pick --abort\n          echo "::error::the benchmark README block conflicts with changes on $TARGET_BRANCH since the measured commit; the report stays in the run artifacts"');
  expect(directPush).toContain('changed_paths=$(git diff --name-only --no-renames HEAD^ HEAD)');
  expect(directPush).toMatch(/case "\$path" in\s+README\.md\|scripts\/office-quality\/large-set\.json\|scripts\/office-quality\/large-set-numbered\.json\) ;;\s+\*\).*exit 1 ;;/);
  expect(directPush).toContain('done <<< "$changed_paths"');
  expect(directPush).toContain('if git push origin "HEAD:refs/heads/$TARGET_BRANCH"; then\n      exit 0\n    fi\n  done\n  exit 1\nfi');
  expect(script.match(/git push [^\n]*/g)).toEqual([
    'git push origin "HEAD:refs/heads/$head_branch"',
    'git push origin "HEAD:refs/heads/$TARGET_BRANCH"; then',
  ]);
});

test('private numbering writes summaries on success and reports failure after README publishing', () => {
  const numbering = publish.steps.find((step: any) => step.name === 'Number per-document results');
  expect(numbering.id).toBe('numbered');
  expect(numbering.if).toBe('inputs.private_corpus');
  expect(numbering['continue-on-error']).toBe(true);
  expect(numbering.env).toEqual(NUMBERING_ENV);
  expect(numbering.run).toBe('node scripts/office-quality/private-step.mjs numbered -- node scripts/office-quality/numbered.mjs');
  expect(steps.filter(({ step }) => 'BENCHMARK_NUMBERING_KEY' in (step.env ?? {})).map(({ step }) => step.name))
    .toEqual(['Publish large-set page images', numbering.name, 'Number the archived per-document results']);
  expect(publish.steps.indexOf(numbering)).toBeGreaterThan(publish.steps.findIndex((step: any) => step.run?.includes('merge.mjs')));
  for (const format of ['docx', 'pptx', 'xlsx']) {
    const fragment = `"$RUNNER_TEMP/fidelity-numbered/${format}.md"`;
    const summary = publish.steps.find((step: any) => step.name === `Summarise numbered ${format.toUpperCase()} results`);
    expect(summary.if).toBe(NUMBERED_OK);
    expect(summary.run).toBe(`if [ -f ${fragment} ]; then cat ${fragment} >> "$GITHUB_STEP_SUMMARY"; fi`);
    expect(publish.steps.indexOf(summary)).toBeGreaterThan(publish.steps.indexOf(numbering));
  }
  const divergence = publish.steps.find((step: any) => step.name === 'Summarise DOCX first pagination divergence');
  expect(divergence.if).toBe(NUMBERED_OK);
  expect(divergence.run).toBe('if [ -f "$RUNNER_TEMP/fidelity-numbered/first-divergence.md" ]; then cat "$RUNNER_TEMP/fidelity-numbered/first-divergence.md" >> "$GITHUB_STEP_SUMMARY"; fi');
  expect(publish.steps.indexOf(divergence)).toBeGreaterThan(publish.steps.indexOf(numbering));
  const failure = publish.steps.at(-1);
  expect(failure.if).toBe("always() && inputs.private_corpus && steps.numbered.outcome == 'failure'");
  expect(failure.run.trim()).toBe("echo 'numbered rows failed'\nexit 1");
  expect(publish.steps.at(-2).name).toBe('Commit only the generated README');
});

test('only the approved summary steps can write summaries in private runs', () => {
  expect(steps.filter(({ step }) => !PRIVATE_OFF.test(step.if ?? '') && /\bGITHUB_STEP_SUMMARY\b/.test(step.run ?? ''))
    .map(({ job, step }) => `${job}/${step.name}`)).toEqual([
    'prepare/Freeze the corpus and package versions',
    "docx-benchmark/Build this checkout's DOCX package and install the published one",
    'publish/Summarise scored documents and the generated section',
    'publish/Summarise numbered DOCX results',
    'publish/Summarise numbered PPTX results',
    'publish/Summarise numbered XLSX results',
    'publish/Summarise DOCX first pagination divergence',
  ]);
});

const ENVIRONMENT = { name: "${{ inputs.private_corpus && 'private-corpus' || '' }}", deployment: false };
const READ = {
  PRIVATE_R2_ENDPOINT: '${{ secrets.PRIVATE_R2_ENDPOINT }}',
  PRIVATE_R2_READ_KEY_ID: '${{ secrets.PRIVATE_R2_READ_KEY_ID }}',
  PRIVATE_R2_READ_SECRET: '${{ secrets.PRIVATE_R2_READ_SECRET }}',
};
const WRITE = {
  PRIVATE_R2_ENDPOINT: '${{ secrets.PRIVATE_R2_ENDPOINT }}',
  PRIVATE_R2_WRITE_KEY_ID: '${{ secrets.PRIVATE_R2_WRITE_KEY_ID }}',
  PRIVATE_R2_WRITE_SECRET: '${{ secrets.PRIVATE_R2_WRITE_SECRET }}',
};
const PRIVATE_ON = /^(always\(\) && )?inputs\.private_corpus$/;
const privateKeys = (env: any) => Object.fromEntries(Object.entries(env ?? {}).filter(([key]) => key.startsWith('PRIVATE_R2_')));
const stores = steps.flatMap(({ job, step }) => [...String(step.run ?? '').matchAll(/(?:private-store\.mjs"?|"\$store") (put|get) (?:--optional )?('[^']+'|(?:[a-z0-9-]|\$\{\{ [a-z.]+ \}\})+)(?: "([^"]+)")?/g)]
  .map((match) => ({ job, step, mode: match[1], name: match[2].replace(/'/g, ''), path: match[3] })));

test('renumbering validates the run ID and only fetches, numbers and uploads that archived report', () => {
  expect(renumber.environment).toEqual(publish.environment);
  expect(renumber.environment).toEqual(ENVIRONMENT);
  expect(renumber.permissions ?? workflow.permissions).toEqual({ contents: 'read' });
  expect(renumber.env).toEqual({ QUALITY_RENUMBER_RUN: '${{ inputs.renumber_run }}' });
  expect(workflow.defaults.run.shell).toBe('bash');
  expect(renumber.defaults).toBeUndefined();
  expect(renumber.steps).toEqual([
    { name: 'Validate the archived run ID', run: '[[ "$QUALITY_RENUMBER_RUN" =~ ^[1-9][0-9]{0,19}$ ]]' },
    { uses: expect.stringMatching(/^actions\/checkout@[a-f0-9]{40}$/),
      with: { ref: '${{ github.sha }}', 'persist-credentials': false } },
    { uses: expect.stringMatching(/^actions\/setup-node@[a-f0-9]{40}$/), with: { 'node-version': '24' } },
    { name: 'Fetch the archived private report', env: READ, run: [
      'export GITHUB_RUN_ID="$QUALITY_RENUMBER_RUN"',
      'node scripts/office-quality/private-step.mjs fetch-reports -- node scripts/office-quality/private-store.mjs get visual-fidelity "$RUNNER_TEMP/fidelity-report"',
      '',
    ].join('\n') },
    { name: 'Number the archived per-document results', env: NUMBERING_ENV,
      run: 'node scripts/office-quality/private-step.mjs numbered -- node scripts/office-quality/numbered.mjs' },
    { uses: expect.stringMatching(/^actions\/upload-artifact@[a-f0-9]{40}$/), with: {
      name: 'visual-fidelity-numbered',
      path: NUMBERED_PATHS,
      'if-no-files-found': 'error', 'retention-days': 30,
    } },
  ]);
});

test('private runs take their secrets from a main-only environment without deployment records', () => {
  const corpusJobs = Object.entries<any>(workflow.jobs).filter(([, job]) =>
    (job.steps ?? []).some((step: any) => /private-(step|store)\.mjs/.test(String(step.run ?? ''))));
  expect(corpusJobs.map(([name]) => name).sort()).toEqual(
    ['docx-benchmark', 'measure', 'prepare', 'publish', 'pptx-benchmark', 'renumber', 'roundtrip-a', 'roundtrip-b', 'timing', 'xlsx-benchmark', 'xlsx-fidelity'].sort());
  for (const [, job] of corpusJobs) expect(job.environment).toEqual(ENVIRONMENT);
  for (const [name, job] of Object.entries<any>(workflow.jobs))
    if (!corpusJobs.some(([corpus]) => corpus === name)) expect({ name, environment: job.environment }).toEqual({ name, environment: undefined });
  expect(prepare.if).toBe(MEASUREMENT);
  expect(JSON.stringify(workflow.env)).not.toContain('PRIVATE_R2');
  for (const job of Object.values<any>(workflow.jobs)) expect(JSON.stringify(job.env ?? {})).not.toContain('PRIVATE_R2');
});

test('read keys reach only corpus readers and bucket reads, write keys only bucket writes', () => {
  let readers = 0;
  for (const { job, step } of steps) {
    const keys = privateKeys(step.env);
    const run = String(step.run ?? '');
    const label = { job, name: step.name ?? step.uses };
    if (!Object.keys(keys).length) {
      expect({ ...label, store: run.includes('private-store.mjs') }).toEqual({ ...label, store: false });
      continue;
    }
    if (run.includes('private-store.mjs')) {
      if (job === 'renumber') expect(workflow.jobs[job].if).toBe(RENUMBER);
      else expect({ ...label, if: step.if }).toEqual({ ...label, if: expect.stringMatching(PRIVATE_ON) });
      const modes = new Set(stores.filter((store) => store.step === step).map((store) => store.mode));
      expect([...modes]).toHaveLength(1);
      expect(keys).toEqual(modes.has('put') ? WRITE : READ);
    } else if (run.includes('numbered.mjs') || step.name === 'Publish large-set page images') {
      expect(keys).toEqual({ PRIVATE_R2_READ_SECRET: READ.PRIVATE_R2_READ_SECRET });
    } else {
      expect({ ...label, run }).toEqual({ ...label, run: expect.stringMatching(/private-step\.mjs (plan|measure|[a-z-]+-stage) -- node /) });
      expect(keys).toEqual(READ);
      readers += 1;
    }
  }
  expect(readers).toBe(9);
  const checks = measure.steps.find((step: any) => step.name === 'Check benchmark scripts');
  expect(checks.env).toEqual({ QUALITY_PRIVATE: 'false' });
});

test('every public raw-document artifact has a private bundle of the same name and directory', () => {
  const normalize = (path: string) => path.replace('${{ runner.temp }}', '$RUNNER_TEMP').replace('$parts', '$RUNNER_TEMP/fidelity-parts');
  for (const { job, step } of steps) {
    const uses = String(step.uses ?? '');
    if (uses.startsWith('actions/upload-artifact@') && PRIVATE_OFF.test(step.if ?? '') && !step.with.name.startsWith('visual-fidelity-renders-'))
      expect({ job, name: step.with.name, put: stores.some((store) => store.job === job && store.mode === 'put' && store.name === step.with.name) })
        .toEqual({ job, name: step.with.name, put: true });
    if (uses.startsWith('actions/download-artifact@') && PRIVATE_OFF.test(step.if ?? '') && !String(step.with.name ?? '').startsWith('visual-fidelity-renders-')) {
      const name = step.with.name ?? step.with.pattern;
      const matches = stores.filter((store) => store.job === job && store.mode === 'get' && store.name === name);
      expect({ job, name, paths: matches.map((store) => normalize(store.path!)) }).toEqual({ job, name, paths: [normalize(step.with.path)] });
    }
  }
  const puts = stores.filter((store) => store.mode === 'put').map((store) => `${store.job}/${store.name}`);
  expect(new Set(puts).size).toBe(puts.length);
  for (const job of ['prepare', 'measure', 'docx-benchmark', 'xlsx-benchmark', 'pptx-benchmark', 'xlsx-fidelity', 'roundtrip-a', 'timing', 'publish'])
    expect(stores.some((store) => store.job === job && store.mode === 'put' && store.name.startsWith('logs-') &&
      store.step.if === 'always() && inputs.private_corpus')).toBe(true);
});

test('private runs pin measured source and workflow tools to their respective commits', () => {
  const checkout = prepare.steps.find((step: any) => step.uses?.startsWith('actions/checkout@'));
  expect(checkout.with.ref).toBe('${{ inputs.private_corpus && github.sha || inputs.branch }}');
  const pin = prepare.steps.find((step: any) => step.id === 'source');
  expect(pin.env).toEqual({ TARGET_BRANCH: '${{ inputs.branch }}', PRIVATE_CORPUS: '${{ inputs.private_corpus }}' });
  const publishCheckout = publish.steps.find((step: any) => step.uses?.startsWith('actions/checkout@'));
  expect(publishCheckout.with.ref).toBe('${{ (inputs.private_corpus || !inputs.readme_pr) && needs.prepare.outputs.source-sha || inputs.branch }}');
  for (const [name, job] of Object.entries<any>(workflow.jobs)) {
    if (job.environment === undefined || name === 'prepare' || name === 'publish') continue;
    for (const step of job.steps ?? []) {
      if (!step.uses?.startsWith('actions/checkout@')) continue;
      const ref = name === 'renumber' ? '${{ github.sha }}' :
        step.with?.path === '.workflow-tools' ? '${{ github.workflow_sha }}' : '${{ needs.prepare.outputs.source-sha }}';
      expect(step.with?.ref, name).toBe(ref);
    }
  }
});

test('the pin step refuses private runs on another branch or commit', async () => {
  const pin = prepare.steps.find((step: any) => step.id === 'source');
  const root = await mkdtemp(join(tmpdir(), 'pin-step-'));
  const git = (...args: string[]) => spawnSync('git', ['-c', 'user.name=t', '-c', 'user.email=t@example.com', ...args], { cwd: root, encoding: 'utf8' });
  try {
    git('init', '-q');
    git('commit', '-q', '--allow-empty', '-m', 'one');
    const first = git('rev-parse', 'HEAD').stdout.trim();
    git('commit', '-q', '--allow-empty', '-m', 'two');
    const head = git('rev-parse', 'HEAD').stdout.trim();
    const run = (branch: string, sha: string) => {
      const output = join(root, 'output');
      const result = spawnSync('bash', ['--noprofile', '--norc', '-eo', 'pipefail', '-c', pin.run], {
        cwd: root,
        encoding: 'utf8',
        env: { PATH: process.env.PATH, TARGET_BRANCH: branch, PRIVATE_CORPUS: 'true', GITHUB_SHA: sha, GITHUB_OUTPUT: output },
      });
      const written = spawnSync('cat', [output], { encoding: 'utf8' }).stdout;
      spawnSync('rm', ['-f', output]);
      return { status: result.status, refused: result.stdout.includes('::error::'), written };
    };
    expect(run('main', head)).toEqual({ status: 0, refused: false, written: `sha=${head}\n` });
    expect(run('', head)).toEqual({ status: 0, refused: false, written: `sha=${head}\n` });
    expect(run('feature', head)).toEqual({ status: 1, refused: true, written: '' });
    expect(run('main-copy', head)).toEqual({ status: 1, refused: true, written: '' });
    expect(run('main', first)).toEqual({ status: 1, refused: true, written: '' });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
}, 30_000);

const AGGREGATE_ONLY = '${{ runner.temp }}/fidelity-report/section.md\n${{ runner.temp }}/fidelity-report/aggregate.json\n';
test('a private run commits the README only when publish_readme asks for it', () => {
  expect(workflow.on.workflow_dispatch.inputs.publish_readme).toEqual({
    description: "Private corpus run: commit this run's aggregate-only section to the README",
    default: false, required: false, type: 'boolean',
  });
  const guard = prepare.steps.find((step: any) => step.name === 'Keep README publishing to private runs');
  expect(guard.if).toBe('inputs.publish_readme && (!inputs.private_corpus || inputs.report_only)');
  expect(guard.run).toContain('exit 1');
  expect(prepare.steps.indexOf(guard)).toBeLessThan(prepare.steps.findIndex((step: any) => step.id === 'plan'));
  const merge = publish.steps.find((step: any) => String(step.run ?? '').includes('merge.mjs'));
  expect(merge.env?.QUALITY_PRIVATE ?? workflow.env.QUALITY_PRIVATE).toBe("${{ inputs.private_corpus && 'true' || 'false' }}");
});

test('only private runs can commit the README and report-only runs skip publishing', () => {
  expect(workflow.on.workflow_dispatch.inputs.report_only).toEqual({
    description: "Keep the results in this run's artifacts; never commit the README or publish renders",
    default: false, required: false, type: 'boolean',
  });
  const guard = prepare.steps.find((step: any) => step.name === 'Keep report-only runs off the public render viewer');
  expect(guard.if).toBe('inputs.report_only && inputs.publish_renders');
  expect(guard.run).toContain('exit 1');
  expect(prepare.steps.indexOf(guard)).toBeLessThan(prepare.steps.findIndex((step: any) => step.id === 'plan'));
  const readme = publish.steps.filter((step: any) => [README_WRITER, 'Detect a changed report'].includes(step.name));
  expect(readme.map((step: any) => step.if)).toEqual([README, README]);
  for (const step of publish.steps.filter((step: any) => /README|bot token/.test(step.name ?? '') && !readme.includes(step)))
    expect(step.if.replace(/ && !?inputs\.readme_pr$/, '')).toBe("steps.changed.outputs.value == 'true'");
});

test('only a private run with publish_readme stages the README and both data files together', () => {
  const runUrl = '--run-url "$GITHUB_SERVER_URL/$GITHUB_REPOSITORY/actions/runs/$GITHUB_RUN_ID"';
  const writers = steps.filter(({ step }) => String(step.run ?? '').includes('readme.mjs'))
    .map(({ job, step }) => ({ job, name: step.name, if: step.if, run: String(step.run).trim().split('\n').at(-1) }));
  expect(writers).toEqual([
    { job: 'publish', name: README_WRITER, if: README,
      run: `node .workflow-tools/scripts/office-quality/readme.mjs --as large "$RUNNER_TEMP/fidelity-report/aggregate.json" ${runUrl} --run-attempt "$GITHUB_RUN_ATTEMPT" --date "$BENCHMARK_RUN_DATE" README.md` },
  ]);
  const writer = publish.steps.find((step: any) => step.name === README_WRITER);
  expect(writer.env).toMatchObject({
    BENCHMARK_RUN_DATE: '${{ needs.prepare.outputs.run-date }}',
    QUALITY_LARGE_SET_SUMMARY: '${{ runner.temp }}/fidelity-report/large-set.json',
    QUALITY_LARGE_SET_NUMBERED: '${{ runner.temp }}/fidelity-numbered/large-set-numbered.json',
    NUMBERED_OUTCOME: '${{ steps.numbered.outcome }}',
  });
  expect(writer.run).toContain('if [ "$NUMBERED_OUTCOME" != success ] || [ ! -s "$QUALITY_LARGE_SET_NUMBERED" ]; then');
  expect(writer.run.indexOf('exit 1')).toBeLessThan(writer.run.indexOf('readme.mjs'));
  const staging = steps.filter(({ step }) => /git add[^\n]*README\.md/.test(step.run ?? ''));
  expect(staging).toHaveLength(1);
  expect(staging[0]).toMatchObject({ job: 'publish', step: { id: 'changed', if: README } });
  expect(staging[0].step.run).toContain([
    'cp "$RUNNER_TEMP/fidelity-report/large-set.json" scripts/office-quality/large-set.json',
    'cp "$RUNNER_TEMP/fidelity-numbered/large-set-numbered.json" scripts/office-quality/large-set-numbered.json',
    'git add -- README.md scripts/office-quality/large-set.json scripts/office-quality/large-set-numbered.json',
  ].join('\n'));
  expect(publish.needs).toContain('prepare');
  expect(prepare.outputs['run-date']).toBe('${{ steps.run-date.outputs.date }}');
  expect(String(prepare.steps.find((step: any) => step.id === 'run-date')?.run ?? '').trim()).toBe('echo "date=$(date -u +%F)" >> "$GITHUB_OUTPUT"');
});

test('the workflow has no separate chart input', () => {
  expect(workflow.on.workflow_dispatch.inputs.large_chart).toBeUndefined();
});

test('the README writer runs from the workflow revision, not the measured branch', () => {
  const [branch] = publish.steps.filter((step: any) => step.uses?.startsWith('actions/checkout@'));
  const tools = publish.steps.filter((step: any) => step.uses?.startsWith('actions/checkout@') && step.with?.ref === '${{ github.workflow_sha }}');
  expect(tools.map((step: any) => ({ uses: step.uses, if: step.if, with: step.with }))).toEqual([{
    uses: branch.uses,
    if: README,
    with: expect.objectContaining({
      ref: '${{ github.workflow_sha }}',
      path: '.workflow-tools',
      'sparse-checkout': expect.stringMatching(/^scripts\/office-quality\n?$/),
      'persist-credentials': false,
    }),
  }]);
  const writers = publish.steps.filter((step: any) => step.name === README_WRITER);
  expect(writers).toHaveLength(1);
  for (const writer of writers) {
    expect(publish.steps.indexOf(tools[0])).toBeLessThan(publish.steps.indexOf(writer));
    expect(String(writer.run).trim().split('\n').at(-1)).toStartWith('node .workflow-tools/scripts/office-quality/readme.mjs ');
    expect(String(writer.run).split('.workflow-tools').length).toBe(2);
  }
  const users = publish.steps.filter((step: any) => JSON.stringify(step).includes('.workflow-tools'));
  expect(users).toEqual([tools[0], ...writers]);
});

test('the reconciled artifact always carries the aggregate, and the private bundle keeps it too', () => {
  const uploads = publish.steps.filter((step: any) => step.uses?.startsWith('actions/upload-artifact@') && step.with.name === 'visual-fidelity');
  expect(uploads.map((step: any) => [step.if, step.with.path])).toEqual([
    ['${{ !inputs.private_corpus }}', '${{ runner.temp }}/fidelity-report/report.json\n' + AGGREGATE_ONLY + '${{ runner.temp }}/fidelity-report/failures.json\n'],
    ['inputs.private_corpus', AGGREGATE_ONLY],
  ]);
  const commit = publish.steps.findIndex((step: any) => step.name === 'Commit only the generated README');
  for (const upload of uploads) expect(publish.steps.indexOf(upload)).toBeLessThan(commit);
  const keep = publish.steps.find((step: any) => step.name === 'Keep the reconciled report in the private bucket');
  expect(keep.run).toContain('private-store.mjs" put visual-fidelity report.json section.md aggregate.json failures.json');
});

test('private runs time a seeded sample per format, sequentially on one runner each, and gate the report on it', () => {
  const timing = workflow.jobs.timing;
  expect(timing.needs).toEqual(['prepare', 'native-build', 'xlsx-native-build', 'pptx-native-build', 'libreoffice-archive']);
  expect(timing.if).toContain('inputs.private_corpus');
  expect(timing.if).toContain("needs.prepare.outputs.timing-formats != '[]'");
  expect(timing.if).toStartWith('!cancelled()');
  expect(prepare.outputs['timing-formats']).toBe('${{ steps.plan.outputs.timing-formats }}');
  expect(prepare.steps.find((step: any) => step.id === 'plan').run).toContain('timing-formats=${JSON.stringify(timingFormats(plan))}');
  expect(timing.strategy).toEqual({ 'fail-fast': false, 'max-parallel': "${{ fromJSON(needs.prepare.outputs.parallel)['timing'] }}",
    matrix: { format: '${{ fromJSON(needs.prepare.outputs.timing-formats) }}' } });
  const downloads = timing.steps.filter((step: any) => step.uses?.startsWith('actions/download-artifact@')).map((step: any) => step.with.name);
  expect(downloads).toEqual(['${{ matrix.format }}-native-published', '${{ matrix.format }}-native-commit']);
  const measured = timing.steps.find((step: any) => String(step.run ?? '').includes('timing.py'));
  expect(measured.run).toBe('node scripts/office-quality/private-step.mjs timing -- python scripts/office-quality/timing.py');
  expect(timing.steps.some((step: any) => step.uses?.startsWith('actions/upload-artifact@'))).toBe(false);
  expect(publish.if).toContain("(!inputs.private_corpus || needs.prepare.outputs.timing-formats == '[]' || needs.timing.result == 'success')");
  const merge = publish.steps.find((step: any) => step.run?.includes('merge.mjs'));
  expect(merge.env.QUALITY_REQUIRE_TIMING).toBe('${{ inputs.private_corpus }}');
  const fetch = publish.steps.find((step: any) => step.name === 'Fetch the format reports from the private bucket');
  expect(fetch.run).toContain(`node "$store" get 'timing-report-*' "$parts"`);
  expect(stores.some((store) => store.job === 'timing' && store.mode === 'put' && store.name === 'timing-report-${{ matrix.format }}')).toBe(true);
});

test('the roundtrip matrices cover every file of a corpus-sized plan for all three channels', () => {
  const ids = (format: string, count: number) => Array.from({ length: count }, (_, index) => ({ id: `${format}-${index}`, format }));
  for (const sizes of [{ docx: 1776, pptx: 656, xlsx: 3297 }, { docx: 1823, pptx: 674, xlsx: 3526 }, { docx: 2667, pptx: 2667, xlsx: 2666 }]) {
    const samples = Object.entries(sizes).flatMap(([format, count]) => ids(format, count));
    const plan = { formats: Object.keys(sizes), samples };
    const shards = roundtripShards(plan);
    expect(shards.every((shard: any) => shard.ids.length >= 1 && shard.ids.length <= SHARD_SIZE)).toBe(true);
    expect(shards.flatMap((shard: any) => shard.ids).sort()).toEqual(samples.map((sample) => sample.id).sort());
    const matrices = roundtripMatrices(plan);
    expect(matrices).toHaveLength(ROUNDTRIP_MATRICES);
    for (const matrix of matrices) expect(matrix.length).toBeLessThanOrEqual(MAX_MATRIX_JOBS);
    const jobs = matrices.flat().map(({ format, shard }: any) => `${format}/${shard}`);
    expect(new Set(jobs).size).toBe(shards.length);
    expect(jobs.sort()).toEqual(shards.map(({ format, shard }: any) => `${format}/${shard}`).sort());
  }
  expect(CHANNELS).toEqual(['published', 'commit', 'libreoffice']);
});

test('planning prints every benchmark job shard count and planned minutes against the timeout', () => {
  const plan = prepare.steps.find((step: any) => step.id === 'plan').run;
  expect(plan).toContain('benchmarkShardPlan(plan)');
  expect(plan).toContain('GITHUB_STEP_SUMMARY');
  expect(plan).toContain('pptx-shards=${JSON.stringify(pptxShards(plan).map((_, index) => index))}');
  for (const name of ['docx-benchmark', 'xlsx-benchmark', 'pptx-benchmark', 'xlsx-fidelity'])
    expect({ name, timeout: workflow.jobs[name]['timeout-minutes'] }).toEqual({ name, timeout: JOB_TIMEOUT_MINUTES });
});

test('every benchmark job prints its wall time next to its planned work, even when a step fails', () => {
  for (const name of ['docx-benchmark', 'xlsx-benchmark', 'pptx-benchmark', 'xlsx-fidelity']) {
    const steps = workflow.jobs[name].steps;
    expect(steps[1]).toEqual({ name: 'Record the job start', run: 'echo "QUALITY_JOB_STARTED=$(date +%s)" >> "$GITHUB_ENV"' });
    expect(steps.at(-1)).toEqual({ name: 'Compare the wall time with the planned work', if: 'always()',
      env: { QUALITY_PLAN: '${{ runner.temp }}/fidelity-plan/plan.json' }, run: `node scripts/office-quality/shards.mjs wall ${name} "\${{ matrix.shard }}"` });
  }
});

test('a private run bounds its concurrent benchmark jobs by max_parallel; public runs are unbounded', () => {
  expect(workflow.on.workflow_dispatch.inputs.max_parallel).toEqual({
    description: "Private corpus run: most benchmark jobs held at once, leaving the rest of the plan's concurrent jobs to pull request CI",
    default: 12, required: false, type: 'number',
  });
  const plan = prepare.steps.find((step: any) => step.id === 'plan');
  expect(plan.env.MAX_PARALLEL).toBe('${{ inputs.max_parallel }}');
  expect(plan.run).toContain("parallelPlan(plan, { privateRun: process.env.QUALITY_PRIVATE === 'true', total: Number(process.env.MAX_PARALLEL) })");
  expect(plan.run).toContain('parallelSummary(plan, parallel)');
  expect(prepare.outputs.parallel).toBe('${{ steps.plan.outputs.parallel }}');
  for (const name of ['measure', 'docx-benchmark', 'xlsx-benchmark', 'pptx-benchmark', 'xlsx-fidelity', 'roundtrip-a', 'roundtrip-b', 'timing'])
    expect({ name, cap: workflow.jobs[name].strategy['max-parallel'] }).toEqual({ name, cap: `\${{ fromJSON(needs.prepare.outputs.parallel)['${name}'] }}` });
});

test('the reconciler fails on a channel that scored nothing, and the summary leads with scored counts even when it fails', () => {
  const reconcile = publish.steps.find((step: any) => step.name === 'Reconcile the format reports');
  expect(reconcile.env.QUALITY_REQUIRE_COVERAGE).toBe('true');
  expect(reconcile.env.QUALITY_COVERAGE).toBe('${{ runner.temp }}/coverage.md');
  expect(reconcile.env.QUALITY_RUN_DATE).toBe('${{ needs.prepare.outputs.run-date }}');
  expect(reconcile.run).toBe('node scripts/office-quality/private-step.mjs merge -- node scripts/office-quality/merge.mjs');
  const summary = publish.steps[publish.steps.indexOf(reconcile) + 1];
  expect(summary.name).toBe('Summarise scored documents and the generated section');
  expect(summary.if).toBe('always()');
  expect(summary.run.indexOf('coverage.md')).toBeLessThan(summary.run.indexOf('section.md'));
});

test('planning states which font package each channel renders with', () => {
  const plan = prepare.steps.find((step: any) => step.id === 'plan').run;
  expect(plan).toContain("published channel: @betteroffice/fonts@${version}, ${plan.fonts_basis?.[format] === 'release-commit' ? 'the fonts release from the same release commit as' : 'the latest fonts release published before'} @betteroffice/${format}@${plan.versions[format]}");
  expect(plan).toContain('commit channel: the font packages of this checkout');
  expect(plan).toContain('### Font sources');
});

test('one job fetches the LibreOffice archive into a cache every LibreOffice job restores before installing', () => {
  const CACHE = 'actions/cache/restore@55cc8345863c7cc4c66a329aec7e433d2d1c52a9';
  const archive = workflow.jobs['libreoffice-archive'];
  expect(archive.needs).toBeUndefined();
  expect(archive.if).toBe(MEASUREMENT);
  expect(archive['runs-on']).toBe('ubuntu-24.04');
  expect(archive['timeout-minutes']).toBe(130);
  expect(archive.outputs.key).toBe('${{ steps.pin.outputs.key }}');
  const names = archive.steps.map((step: any) => step.name ?? step.uses);
  const restore = archive.steps.find((step: any) => step.id === 'restore');
  const fetch = archive.steps.find((step: any) => String(step.run ?? '').includes('fetch-libreoffice.sh'));
  const save = archive.steps.find((step: any) => String(step.uses ?? '').startsWith('actions/cache/save@'));
  expect(archive.steps.find((step: any) => step.id === 'pin').run).toContain('key=libreoffice-${LO_VERSION}-${LO_SHA256}');
  expect(restore).toMatchObject({ uses: CACHE, with: { path: '~/.cache/libreoffice-archive', key: '${{ steps.pin.outputs.key }}' } });
  expect(fetch.if).toBe("steps.restore.outputs.cache-hit != 'true'");
  expect(save).toMatchObject({ if: fetch.if, with: { path: '~/.cache/libreoffice-archive', key: '${{ steps.pin.outputs.key }}' } });
  expect(names.indexOf(save.name)).toBe(names.indexOf(fetch.name) + 1);
  const installers = Object.entries<any>(workflow.jobs).filter(([, job]) =>
    (job.steps ?? []).some((step: any) => String(step.run ?? '').includes('install-libreoffice.sh')));
  expect(installers.map(([name]) => name).sort()).toEqual(
    ['docx-benchmark', 'pptx-benchmark', 'roundtrip-a', 'roundtrip-b', 'timing', 'xlsx-benchmark', 'xlsx-fidelity']);
  for (const [name, job] of installers) {
    expect({ name, needs: job.needs }).toEqual({ name, needs: expect.arrayContaining(['prepare', 'libreoffice-archive']) });
    expect(job['runs-on']).toBe(archive['runs-on']);
    const install = job.steps.findIndex((step: any) => String(step.run ?? '').includes('install-libreoffice.sh'));
    expect({ name, restore: job.steps[install - 2] }).toEqual({ name, restore: {
      name: 'Restore the LibreOffice archive', id: 'restore-libreoffice', uses: CACHE,
      with: { path: '~/.cache/libreoffice-archive', key: '${{ needs.libreoffice-archive.outputs.key }}' } } });
    const fallback = job.steps[install - 1];
    expect({ name, fallback: fallback.name, if: fallback.if, env: fallback.env }).toEqual({
      name, fallback: 'Fetch and verify the LibreOffice archive on a cache miss', if: undefined, env: {
        CACHE_HIT: '${{ steps.restore-libreoffice.outputs.cache-hit }}', CACHE_KEY: '${{ needs.libreoffice-archive.outputs.key }}',
        LO_FETCH_BUDGET: '1200' } });
    expect(fallback['timeout-minutes'] * 60).toBeGreaterThan(Number(fallback.env.LO_FETCH_BUDGET));
    expect(fallback.run).toContain('if [ "$CACHE_HIT" = "true" ]; then');
    expect(fallback.run).toContain('echo "LibreOffice archive $CACHE_KEY restored from cache"');
    expect(fallback.run).toContain('echo "::warning::cache miss for $CACHE_KEY: fetching and verifying the pinned archive"');
    expect(fallback.run.indexOf('bash scripts/office-quality/fetch-libreoffice.sh')).toBeGreaterThan(fallback.run.indexOf('else'));
  }
});

test('every restore of the LibreOffice archive falls back to the verified fetch on a miss and only the archive job saves it', () => {
  const uses = (step: any, action: string) => String(step.uses ?? '').startsWith(`actions/cache/${action}@`)
    && step.with?.path === '~/.cache/libreoffice-archive';
  const jobs = Object.entries<any>(workflow.jobs).map(([name, job]) => ({ name, steps: job.steps ?? [] }));
  for (const { steps } of jobs)
    for (const step of steps) expect({ name: step.name, failOnMiss: step.with?.['fail-on-cache-miss'] }).toEqual({ name: step.name, failOnMiss: undefined });
  const restores = jobs.flatMap(({ name, steps }) => steps.flatMap((step: any, index: number) => uses(step, 'restore') ? [{ name, steps, index }] : []));
  expect(restores.length).toBe(8);
  for (const { name, steps, index } of restores) {
    const restore = steps[index];
    const fetch = steps[index + 1];
    expect({ name, fetches: String(fetch.run ?? '').includes('bash scripts/office-quality/fetch-libreoffice.sh') }).toEqual({ name, fetches: true });
    const gate = name === 'libreoffice-archive' ? fetch.if : fetch.env?.CACHE_HIT;
    const expected = name === 'libreoffice-archive'
      ? `steps.${restore.id}.outputs.cache-hit != 'true'`
      : `\${{ steps.${restore.id}.outputs.cache-hit }}`;
    expect({ name, gate }).toEqual({ name, gate: expected });
  }
  const savers = jobs.filter(({ steps }) => steps.some((step: any) => uses(step, 'save'))).map(({ name }) => name);
  expect(savers).toEqual(['libreoffice-archive']);
});
