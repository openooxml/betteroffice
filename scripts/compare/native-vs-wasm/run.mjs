import { spawnSync } from 'node:child_process';
import { open, stat } from 'node:fs/promises';
import { cpus, loadavg } from 'node:os';
import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const fixtures = {
  xlsx: [
    'packages/xlsx/test-fixtures/sample.xlsx',
    'crates/betteroffice-xlsx/tests/fixtures/column-style-undo.xlsx',
  ],
  docx: [
    'packages/docx/src/yrs/__fixtures__/comment-ranges/structure.docx',
    'crates/docx-edit/tests/fixtures/header-footer-reservation/continuous-title-page-at-page-break.docx',
  ],
  pptx: [
    'crates/pptx-render/tests/fixtures/picture-crop-mask.pptx',
    'crates/pptx-render/tests/fixtures/chart-legend.pptx',
  ],
};
const synthetic = { xlsx: 'synthetic-50000.xlsx', docx: 'synthetic-3000.docx', pptx: 'synthetic-150.pptx' };

const args = process.argv.slice(2);
const [docsDir, outJsonl, flag, roundsArg] = args;
const rounds = args.length === 2 ? 9 : Number(roundsArg);
if (!docsDir || !outJsonl || (args.length !== 2 && (args.length !== 4 || flag !== '--rounds' || !/^\d+$/.test(roundsArg)))
  || !Number.isSafeInteger(rounds) || rounds < 1) {
  throw new Error('Usage: run.mjs <docsDir> <outJsonl> [--rounds 9]');
}

const root = fileURLToPath(new URL('../../../', import.meta.url));
const sampleScript = fileURLToPath(new URL('./sample.mjs', import.meta.url));
const cpuModel = cpus()[0]?.model ?? null;
const documents = Object.entries(fixtures).flatMap(([format, paths]) => [
  { format, doc: synthetic[format], path: resolve(docsDir, synthetic[format]) },
  ...paths.map(doc => ({ format, doc, path: resolve(root, doc) })),
]);
for (const { path } of documents) {
  if (!(await stat(path)).isFile()) throw new Error(`Expected a document file at ${path}`);
}

function childSample(engine, { format, path }) {
  const child = spawnSync(process.execPath, [sampleScript, engine, format, path], { encoding: 'utf8' });
  if (!child.error && child.status === 0) {
    try {
      const sample = JSON.parse(child.stdout);
      if (sample?.format === format && sample.engine === engine && sample.doc === path && Array.isArray(sample.errors)) {
        return sample;
      }
    } catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
    }
  }
  const message = child.error?.message ?? (child.status === 0
    ? 'Child did not produce one matching JSON record'
    : `Child exited with ${child.signal ?? child.status}`);
  return {
    format, engine, initMs: null, open: null, edit: null, save: null, layout: null, export: null,
    peakRssFirstMiB: null, peakRssMiB: null,
    errors: [{ phase: 'child', step: 'sample', message, stderr: child.stderr?.trim() }],
  };
}

const output = await open(outJsonl, 'wx');
try {
  const writeLine = row => output.appendFile(`${JSON.stringify(row)}\n`);
  await writeLine({ type: 'header', commit: process.env.BENCH_COMMIT ?? null, nodeVersion: process.version, rounds });
  for (let round = 1; round <= rounds; round += 1) {
    const order = round % 2 === 1 ? ['native', 'wasm'] : ['wasm', 'native'];
    for (const document of documents) {
      for (const engine of order) {
        const loadAverage = loadavg();
        const sample = childSample(engine, document);
        await writeLine({ ...sample, doc: document.doc, round, loadAverage, cpuModel });
        if (sample.errors.length) {
          process.stderr.write(`Round ${round} ${engine} ${document.doc} ${JSON.stringify(sample.errors)}\n`);
          process.exitCode = 1;
        }
      }
    }
  }
} finally {
  await output.close();
}
