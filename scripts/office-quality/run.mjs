import { execFile, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdir, readFile, readdir, writeFile } from 'node:fs/promises';
import { createServer } from 'node:net';
import { resolve } from 'node:path';
import { promisify } from 'node:util';
import { FORMATS, fontArmFailures, renderSection } from './readme.mjs';
import { measureSamples } from './results.mjs';
import { validateReferenceMetadata } from './reference.mjs';
import { download } from './download.mjs';
import { fetchAsset, resolveAssetCacheDir } from './asset-cache.mjs';
import { corpusOrigin } from './samples.mjs';
import { ABSENT, preparePlan, registryLoaders, selectPlanSamples, validatePlan } from './plan.mjs';
import { measureShard } from './measure-shards.mjs';

const execute = promisify(execFile);
const output = resolve(process.env.QUALITY_OUTPUT ?? '.source/office-quality/run');
const assetCache = resolveAssetCacheDir(process.env);
const python = process.env.QUALITY_PYTHON ?? 'python3';
const corpus = corpusOrigin();
if (
  (
    await command('git', [
      'status',
      '--porcelain',
      '--untracked-files=normal',
      '--',
      '.',
      ':!README.md',
      ':!scripts/office-quality/large-set.json',
    ])
  ).trim()
)
  throw new Error('Commit source changes before generating a revision-pinned report');
if ((await readdir(output).catch(() => [])).length)
  throw new Error('QUALITY_OUTPUT must be empty');
await mkdir(output, { recursive: true });

async function command(program, args, options = {}) {
  const result = await execute(program, args, {
    timeout: 660_000,
    maxBuffer: 16 * 1024 * 1024,
    ...options,
  });
  if (result.stderr) process.stderr.write(result.stderr);
  return result.stdout;
}

async function checkoutPlan() {
  const file = process.env.QUALITY_PLAN?.trim();
  const plan = file
    ? validatePlan(JSON.parse(await readFile(resolve(file), 'utf8')))
    : await preparePlan(process.env, { download, command, ...registryLoaders(download) });
  const [sourceSha, commit] = await Promise.all([
    command('git', ['rev-parse', 'HEAD']),
    command('git', ['log', '-1', '--format=%H', '--', '.', ':!README.md', ':!scripts/office-quality/large-set.json']),
  ]);
  if (sourceSha.trim() !== plan.source_sha || commit.trim() !== plan.commit)
    throw new Error('Fidelity plan does not match this checkout');
  return plan;
}

async function asset(entry, destination, sample, maximum = 32 * 1024 * 1024) {
  const bytes = await fetchAsset(entry, sample, download, {
    cacheDir: assetCache,
    origin: corpus,
    maximum,
  });
  await writeFile(destination, bytes);
}

async function reference({ id, format, metadata }) {
  const metadataUrl = `${corpus}/${id}/metadata.json`;
  if (!FORMATS.includes(format) || metadata.format !== format)
    throw new Error(`Unsupported frozen sample format: ${id}`);
  validateReferenceMetadata(metadata, id);
  const directory = resolve(output, id);
  await mkdir(resolve(directory, 'reference'), { recursive: true });
  const source = resolve(directory, `source.${metadata.format}`);
  await asset(metadata.source, source, id, 128 * 1024 * 1024);
  for (const [index, page] of metadata.reference_pages.entries()) {
    await asset(
      page,
      resolve(directory, 'reference', `page_${String(index + 1).padStart(4, '0')}.png`),
      id
    );
  }
  await writeFile(
    resolve(directory, 'reference/result.json'),
    JSON.stringify(metadata.reference)
  );
  return {
    id,
    format,
    metadata_url: metadataUrl,
    source_sha256: metadata.source.sha256,
    source,
    directory,
    capture_profile: metadata.reference.capture_profile ?? null,
    comparisons: [],
  };
}

function publishedFontsVersion(format, record = 'published_fonts', name = '@betteroffice/fonts') {
  const version = plan[record]?.[format];
  if (!/^\d+\.\d+\.\d+(?:[-+][\w.-]+)?$/.test(version ?? ''))
    throw new Error(`The plan does not record the ${name} release of published ${format}`);
  return version;
}

const publishedFontsCjkVersion = (format) =>
  publishedFontsVersion(format, 'published_fonts_cjk', '@betteroffice/fonts-cjk');

async function fontSource(format, channel) {
  if (channel === 'published')
    return {
      package: `@betteroffice/fonts@${publishedFontsVersion(format)}`,
      cjk: `@betteroffice/fonts-cjk@${publishedFontsCjkVersion(format)}`,
      copy: 'local release copy',
    };
  const { version } = JSON.parse(await readFile(resolve('packages/fonts/package.json'), 'utf8'));
  return { package: `@betteroffice/fonts@${version}`, copy: 'workspace' };
}

async function recordFonts(samples, format, channel) {
  const source = await fontSource(format, channel);
  for (const sample of samples) {
    const capture = JSON.parse(
      await readFile(resolve(sample.directory, channel, 'result.json'), 'utf8').catch(() => 'null')
    );
    const comparison = sample.comparisons.find((entry) => entry.channel === channel);
    if (comparison)
      comparison.fonts = {
        ...source,
        ...(format === 'docx' ? { measured: true, capture: capture?.status ?? 'error' } : {}),
        ...(capture?.status === 'ok' ? capture.font_faces ?? {} : {}),
      };
  }
}

/** DOCX arms whose completed captures did not load an advertised face, recorded no font loads, or do not exist (named). */
function fontFailures(samples) {
  const failures = [];
  for (const channel of ['published', 'commit']) {
    const arm = fontArmFailures(samples, channel);
    console.log(arm.line);
    failures.push(...arm.failures);
  }
  return failures;
}

async function packageRoot(name, version, packages = resolve(output, 'packages')) {
  const directory = resolve(packages, name.replace('@betteroffice/', ''));
  await mkdir(directory, { recursive: true });
  const result = JSON.parse(
    await command('npm', [
      'pack',
      `${name}@${version}`,
      '--ignore-scripts',
      '--json',
      '--pack-destination',
      directory,
    ])
  );
  const archive = result[0].filename;
  if (!/^[\w.-]+\.tgz$/.test(archive)) throw new Error('Invalid npm tarball filename');
  const integrity = `sha512-${createHash('sha512').update(await readFile(resolve(directory, archive))).digest('base64')}`;
  const registered = (await command('npm', ['view', `${name}@${version}`, 'dist.integrity'])).trim();
  if (integrity !== registered)
    throw new Error(`${name}@${version} tarball integrity ${integrity} does not match the registry's ${registered || 'missing value'}`);
  console.log(`${name}@${version} integrity ${integrity} (matches the registry)`);
  await command('tar', [
    '-xzf',
    resolve(directory, archive),
    '-C',
    directory,
    '--strip-components=1',
  ]);
  return directory;
}

async function publishedFontRoots(format) {
  const latin = plan.published_fonts_latin?.[format];
  const intl = plan.published_fonts_intl?.[format];
  const packages = latin ? resolve(output, 'packages', `${format}-fonts`) : undefined;
  const version = publishedFontsVersion(format);
  const fonts = await packageRoot('@betteroffice/fonts', version, packages);
  const { dependencies } = JSON.parse(await readFile(resolve(fonts, 'package.json'), 'utf8'));
  const declaredLatin = dependencies?.['@betteroffice/fonts-latin'];
  if (declaredLatin !== latin)
    throw new Error(`@betteroffice/fonts@${version} declares @betteroffice/fonts-latin ${declaredLatin ?? '(none)'}, but the ${format} plan pins ${latin ?? '(none)'}`);
  const roots = {
    QUALITY_FONTS_ROOT: fonts,
    QUALITY_FONTS_CJK_ROOT: await packageRoot('@betteroffice/fonts-cjk', publishedFontsCjkVersion(format), packages),
  };
  if (latin) {
    roots.QUALITY_FONTS_LATIN_ROOT = await packageRoot('@betteroffice/fonts-latin', latin, packages);
    if (intl && intl !== ABSENT)
      roots.QUALITY_FONTS_INTL_ROOT = await packageRoot('@betteroffice/fonts-intl', intl, packages);
  }
  return roots;
}

async function viewer(overrides = {}) {
  const socket = createServer();
  await new Promise((done, fail) => {
    socket.once('error', fail);
    socket.listen(0, '127.0.0.1', done);
  });
  const port = socket.address().port;
  await new Promise((done) => socket.close(done));
  const env = { ...process.env, QUALITY_PORT: String(port) };
  delete env.QUALITY_PACKAGE_ROOT;
  delete env.QUALITY_REACT_ROOT;
  delete env.QUALITY_FONT_ASSETS;
  delete env.QUALITY_FONTS_ROOT;
  delete env.QUALITY_FONTS_CJK_ROOT;
  delete env.QUALITY_FONTS_LATIN_ROOT;
  delete env.QUALITY_FONTS_INTL_ROOT;
  Object.assign(env, overrides);
  const child = spawn(process.execPath, ['scripts/docx-quality/server.mjs'], {
    env,
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  child.stderr.on('data', (data) => process.stderr.write(data));
  try {
    await new Promise((done, fail) => {
      const timer = setTimeout(() => fail(new Error('Viewer startup timed out')), 30_000);
      let text = '';
      child.stdout.on('data', (data) => {
        text += data;
        if (text.includes(`http://127.0.0.1:${port}/`)) {
          clearTimeout(timer);
          done();
        }
      });
      child.once('error', (error) => {
        clearTimeout(timer);
        fail(error);
      });
      child.once('exit', (code) => {
        clearTimeout(timer);
        fail(new Error(`Viewer exited: ${code}`));
      });
    });
    return { child, url: `http://127.0.0.1:${port}` };
  } catch (error) {
    child.kill();
    throw error;
  }
}

const plan = await checkoutPlan();
const requestedFormat = process.env.QUALITY_FORMAT?.trim() || null;
const { formats: selectedFormats, samples: formatSamples } = selectPlanSamples(
  plan,
  requestedFormat
);
const requestedShard = process.env.QUALITY_SHARD?.trim() || null;
if (requestedShard !== null && (!requestedFormat || !/^(0|[1-9][0-9]{0,3})$/.test(requestedShard)))
  throw new Error('QUALITY_SHARD needs QUALITY_FORMAT and a shard index');
const shardIds = requestedShard === null ? null : new Set(measureShard(plan, requestedFormat, Number(requestedShard)).samples);
const selectedPlanSamples = shardIds ? formatSamples.filter((sample) => shardIds.has(sample.id)) : formatSamples;
const samples = [];
for (const sample of selectedPlanSamples) samples.push(await reference(sample));
for (const format of selectedFormats) {
  const reactVersion = format === 'docx' ? plan.react_version : null;
  const roots = {
    QUALITY_PACKAGE_ROOT: await packageRoot(
      `@betteroffice/${format}`,
      plan.versions[format]
    ),
    ...(reactVersion
      ? {
          QUALITY_REACT_ROOT: await packageRoot(
            '@betteroffice/docx-react',
            plan.react_version
          ),
        }
      : {}),
    ...await publishedFontRoots(format),
  };
  for (const channel of ['published', 'commit']) {
    const server = await viewer({
      QUALITY_FORMAT: format,
      ...(channel === 'published'
        ? roots
        : // The commit channel renders with the fonts this checkout ships,
          // which the pinned CDN only carries once they are published.
          { QUALITY_FONT_ASSETS: resolve('packages/fonts-latin/assets') }),
    });
    try {
      await measureSamples(
        samples.filter((sample) => sample.format === format),
        {
          channel,
          version: channel === 'published' ? plan.versions[format] : undefined,
          renderer_source_commit: channel === 'commit' ? plan.commit : undefined,
        },
        {
          capture: (sample) =>
            command(
              process.execPath,
              [
                'scripts/docx-quality/browser-task.mjs',
                sample.source,
                resolve(sample.directory, channel),
                'cdn',
                `${server.url}/?format=${format}`,
              ],
              {
                env: {
                  ...process.env,
                  QUALITY_CAPTURE_CONFIG: JSON.stringify(sample.capture_profile),
                  ...(channel === 'published'
                    ? { QUALITY_PUBLISHED_FONTS: publishedFontsVersion(format) }
                    : {}),
                  QUALITY_ENGINE_LABEL:
                    channel === 'published'
                      ? `@betteroffice/${format}@${plan.versions[format]}${
                          reactVersion
                            ? `; @betteroffice/docx-react@${plan.react_version}`
                            : ''
                        }`
                      : plan.commit,
                },
              }
            ),
          compare: async (sample) => {
            const difference = resolve(sample.directory, `${channel}-diff`);
            await command(python, [
              'scripts/office-quality/compare.py',
              resolve(sample.directory, 'reference'),
              resolve(sample.directory, channel),
              '--out',
              difference,
            ]);
            return JSON.parse(await readFile(resolve(difference, 'score.json'), 'utf8'));
          },
        }
      );
    } finally {
      server.child.kill();
    }
    await recordFonts(samples.filter((sample) => sample.format === format), format, channel);
  }
  if (format === 'xlsx' && process.env.BO_XLSX_PAGINATE === '1') {
    const native = resolve(output, 'xlsx-print-native');
    await command(process.execPath, [
      'scripts/office-quality/build-format.mjs',
      'xlsx-print',
      '.',
      native,
    ]);
    for (const sample of samples.filter((sample) => sample.format === 'xlsx')) {
      const directory = resolve(sample.directory, 'commit-paginated');
      try {
        await command(resolve(native, 'xlsx-print-bench'), [sample.source, directory]);
      } catch (error) {
        await mkdir(directory, { recursive: true });
        await writeFile(
          resolve(directory, 'result.json'),
          JSON.stringify(
            {
              status: 'error',
              sample_id: sample.id,
              message: error.stderr?.trim() || error.message,
            },
            null,
            2,
          ) + '\n',
        );
      }
    }
  }
}
const docxSamples = samples.filter((sample) => sample.format === 'docx');
const fontProblems = docxSamples.length ? fontFailures(docxSamples) : [];
const report = {
  source_sha: plan.source_sha,
  commit: plan.commit,
  versions: plan.versions,
  react_version: plan.react_version,
  ...(requestedFormat ? { format: requestedFormat } : {}),
  ...(requestedShard !== null ? { shard: Number(requestedShard) } : {}),
  samples: samples.map(({ source, directory, ...sample }) => sample),
};
await writeFile(resolve(output, 'report.json'), JSON.stringify(report, null, 2) + '\n');
await writeFile(resolve(output, 'section.md'), renderSection(report));
console.log(`Generated ${resolve(output, 'section.md')}`);
if (fontProblems.length) throw new Error(`Font check failed: ${fontProblems.join('; ')}`);
