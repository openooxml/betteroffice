import { readFile, rename, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { sanitizePng } from './large-image-png.mjs';
import { validateLargeImagesScope } from './large-images-scope.mjs';
import { measureShards } from './measure-shards.mjs';
import { FORMATS, numberedRunKey, parseCompactNumbered, validateCompactNumbered } from './numbered-data.mjs';
import { numberingKey, numberedToken, orderedNumberedSamples } from './numbered.mjs';
import { validatePlan } from './plan.mjs';
import { r2Options } from './r2.mjs';
import { reportComparison } from './readme.mjs';

export { sanitizePng };

const validRun = (run) => typeof run === 'string' && /^[1-9]\d*-[1-9]\d*$/.exec(run)?.[0] === run;

function selectDocuments(samples, key, scope) {
  const allTokens = new Set();
  const selected = new Map();
  for (const format of FORMATS) {
    const remaining = new Set(scope.allow[format]);
    orderedNumberedSamples(samples, key, format).forEach(({ sample }, index) => {
      if (typeof sample.id !== 'string' || !/^[a-z0-9-]+$/.test(sample.id))
        throw new Error('Invalid numbered image sample');
      const token = numberedToken(key, format, sample.id);
      if (allTokens.has(token)) throw new Error('Duplicate numbered token in frozen plan');
      allTokens.add(token);
      if (remaining.delete(token) || scope.mode === 'all')
        selected.set(sample.id, { format, n: index + 1, token });
    });
    if (scope.mode === 'allow-list' && remaining.size)
      throw new Error(`Unknown allow-listed token for ${format} in frozen plan`);
  }
  return selected;
}

export async function publishLargeImages({ plan, report, key, scope, run, readPage, put }) {
  if (scope.mode === 'none') return {};
  if (!validRun(run)) throw new Error('Invalid large-image run');
  const sha = plan.commit;
  if (typeof sha !== 'string' || sha.length !== 40 || !/^[a-f0-9]{40}$/.test(sha) || report.commit !== sha)
    throw new Error('Invalid large-image report commit');
  const selected = selectDocuments(plan.samples, key, scope);
  const images = {};
  for (const sample of report.samples) {
    const document = selected.get(sample.id);
    if (!document) continue;
    const { format, n, token } = document;
    if (sample.format !== format || images[format]?.[n]) throw new Error('Invalid large-image report sample');
    const comparison = reportComparison(sample, 'commit', sha);
    if (!comparison || comparison.status === 'failed') continue;
    const pages = Math.min(comparison.actual_pages, comparison.reference_pages);
    if (!Number.isSafeInteger(pages) || pages < 1) continue;
    for (let page = 1; page <= pages; page++) {
      const stem = `page_${String(page).padStart(4, '0')}`;
      const ours = sanitizePng(await readPage(sample.id, 'commit', `${stem}.png`), scope.max_width_px);
      const ref = sanitizePng(await readPage(sample.id, 'reference', `${stem}.png`), scope.max_width_px);
      const prefix = `large/${sha}/${run}/${format}/${token}/${stem}`;
      await put(`${prefix}.ours.png`, ours, 'image/png');
      await put(`${prefix}.ref.png`, ref, 'image/png');
    }
    (images[format] ??= {})[n] = { token, pages };
  }
  return images;
}

export function mergeLargeImageManifests(receipts) {
  const images = {};
  for (const receipt of receipts) {
    if (!receipt || Object.getPrototypeOf(receipt) !== Object.prototype)
      throw new Error('Missing large-image shard manifest');
    for (const format of FORMATS) {
      for (const [rank, image] of Object.entries(receipt[format] ?? {})) {
        const entries = images[format] ??= {};
        if (!/^[1-9]\d*$/.test(rank) || !Number.isSafeInteger(Number(rank))) throw new Error('Invalid large-image rank');
        if (Object.hasOwn(entries, rank)) throw new Error('Duplicate large-image rank in shard manifests');
        entries[rank] = image;
      }
    }
  }
  return images;
}

const load = async (path) => JSON.parse(await readFile(path, 'utf8'));

async function replaceJson(path, data) {
  const staging = `${path}.images.tmp`;
  await writeFile(staging, JSON.stringify(data) + '\n');
  await rename(staging, path);
}

export async function runLargeImages(environment, { scopeFile = new URL('large-images-scope.json', import.meta.url), put } = {}) {
  if (environment.PUBLISH_LARGE_IMAGES !== 'true' || environment.BENCHMARK_LARGE_IMAGES !== 'true' ||
      environment.QUALITY_PRIVATE !== 'true') return 0;
  const scope = validateLargeImagesScope(await load(scopeFile));
  if (scope.mode === 'none') return 0;
  const run = `${environment.GITHUB_RUN_ID}-${environment.GITHUB_RUN_ATTEMPT}`;
  if (!validRun(run)) throw new Error('Large-image publishing requires GITHUB_RUN_ID and GITHUB_RUN_ATTEMPT');
  const plan = validatePlan(await load(environment.QUALITY_PLAN));
  if (environment.QUALITY_IMAGE_PHASE === 'attach') {
    const path = environment.QUALITY_LARGE_SET_NUMBERED;
    const numbered = parseCompactNumbered(await readFile(path, 'utf8'));
    if (numbered.commit !== plan.commit) throw new Error('Large-image manifest does not match the numbered commit');
    if (numberedRunKey(numbered.run_url) !== run) throw new Error('Large-image manifest does not match the numbered run');
    const receipts = [];
    for (const { format, shard } of measureShards(plan)) {
      const report = await load(join(environment.QUALITY_PARTS, `visual-fidelity-report-${format}-${shard}`, 'report.json'));
      if (report.commit !== plan.commit || report.large_images_run !== run)
        throw new Error('Large-image manifest does not match the shard run');
      receipts.push(report.large_images);
    }
    const images = mergeLargeImageManifests(receipts);
    if (Object.keys(images).length) await replaceJson(path, validateCompactNumbered({ ...numbered, images }));
    return 0;
  }
  const key = numberingKey(environment);
  if (!key) throw new Error('Large image publishing requires a valid numbering key');
  const root = resolve(environment.QUALITY_OUTPUT);
  const path = join(root, 'report.json');
  const report = await load(path);
  let client;
  const upload = put ?? (async (objectKey, bytes, type) => {
    if (!client) {
      const { S3Client } = await import('bun');
      client = new S3Client(await r2Options({ ...environment, QUALITY_RENDER_BUCKET: 'betteroffice-fidelity' }));
    }
    await client.file(objectKey).write(bytes, { type });
  });
  const images = await publishLargeImages({
    plan, report, key, scope, run, put: upload,
    readPage: (id, side, page) => readFile(join(root, id, side, page)),
  });
  await replaceJson(path, { ...report, large_images_run: run, large_images: images });
  return 0;
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  try {
    process.exitCode = await runLargeImages(process.env);
  } catch (error) {
    process.stderr.write(`Large-image publishing failed: ${error.message}\n`);
    process.exitCode = 1;
  }
}
