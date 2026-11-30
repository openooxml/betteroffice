import { readFile, writeFile } from 'node:fs/promises';

const [input, ...extra] = process.argv.slice(2);
if (!input || extra.length) throw new Error('Usage: summarize.mjs <jsonl>');

const metrics = {
  initMs: 'Init', open: 'Open', edit: 'Edits', save: 'Save', layout: 'Layout', export: 'Export',
  peakRssFirstMiB: 'Peak RSS after warm-up', peakRssMiB: 'Peak RSS at end',
};
const operations = ['open', 'edit', 'save', 'layout', 'export'];
const minimumPairs = 6;
const resamples = 10_000;
const seed = 2181;

function quantile(sorted, probability) {
  const index = (sorted.length - 1) * probability;
  const lower = Math.floor(index);
  return sorted[lower] + (sorted[Math.ceil(index)] - sorted[lower]) * (index - lower);
}

function median(values) {
  return values.length ? quantile(values.toSorted((a, b) => a - b), 0.5) : null;
}

function bootstrap(ratios) {
  let state = seed;
  const estimates = Array.from({ length: resamples }, () => {
    const draw = ratios.map(() => {
      state = (state * 16807) % 2147483647;
      return ratios[Math.floor(state / 2147483647 * ratios.length)];
    });
    return median(draw);
  }).sort((a, b) => a - b);
  return [quantile(estimates, 0.025), quantile(estimates, 0.975)];
}

function value(sample, metric) {
  const measurement = sample?.[metric];
  if (!Number.isFinite(measurement) || measurement <= 0) return null;
  const errors = sample.errors;
  if (metric === 'peakRssMiB' && errors.length) return null;
  if (metric === 'peakRssFirstMiB' && errors.some(({ phase }) => phase !== 'measurement')) return null;
  const operation = operations.indexOf(metric);
  if (operation >= 0 && errors.some(({ phase, step }) => {
    const failed = operations.indexOf(step);
    return phase === 'warmup' && failed >= 0 && failed <= operation;
  })) return null;
  return measurement;
}

function summarizeMetric(pairs, metric) {
  const native = [];
  const wasm = [];
  const ratios = [];
  let nativeSamples = 0;
  let wasmSamples = 0;
  for (const pair of pairs.values()) {
    const a = value(pair.native, metric);
    const b = value(pair.wasm, metric);
    if (a !== null) nativeSamples += 1;
    if (b !== null) wasmSamples += 1;
    if (a === null || b === null) continue;
    native.push(a);
    wasm.push(b);
    ratios.push(a / b);
  }
  const ci95 = ratios.length >= minimumPairs ? bootstrap(ratios) : null;
  const verdict = ci95 === null ? 'insufficient pairs' : ci95[1] < 1 ? 'native lower'
    : ci95[0] > 1 ? 'wasm lower' : 'no clear difference';
  return {
    unit: metric.startsWith('peakRss') ? 'MiB' : 'ms',
    medianNative: median(native), medianWasm: median(wasm), nativeSamples, wasmSamples,
    pairedRounds: ratios.length, ratioNativeWasm: median(ratios), ci95, verdict,
  };
}

const lines = (await readFile(input, 'utf8')).split(/\r?\n/).filter(line => line.trim());
const [header, ...samples] = lines.map(line => JSON.parse(line));
if (header?.type !== 'header' || !samples.length) throw new Error('Expected a header and sample records');
const documents = new Map();
const errors = [];
for (const sample of samples) {
  const { format, doc, engine, round } = sample;
  if (!['xlsx', 'docx', 'pptx'].includes(format) || typeof doc !== 'string'
    || !['native', 'wasm'].includes(engine) || !Number.isSafeInteger(round) || round < 1
    || !Array.isArray(sample.errors)) {
    throw new Error(`Invalid sample record: ${JSON.stringify(sample)}`);
  }
  const key = JSON.stringify([format, doc]);
  if (!documents.has(key)) documents.set(key, { format, doc, rounds: new Map() });
  const rounds = documents.get(key).rounds;
  if (!rounds.has(round)) rounds.set(round, {});
  const pair = rounds.get(round);
  if (pair[engine]) throw new Error(`Duplicate ${engine} sample for ${doc} in round ${round}`);
  pair[engine] = sample;
  for (const error of sample.errors) errors.push({ format, doc, engine, round, ...error });
}

const results = [...documents.values()].map(({ format, doc, rounds }) => ({
  format, doc, metrics: Object.fromEntries(Object.keys(metrics).map(metric => [metric, summarizeMetric(rounds, metric)])),
}));
const output = `${input.replace(/\.jsonl$/i, '')}.summary.json`;
await writeFile(output, `${JSON.stringify({ header, bootstrap: { seed, resamples }, results, errors }, null, 2)}\n`);

const number = value => value === null ? '—' : value.toFixed(2);
for (const format of new Set(results.map(result => result.format))) {
  console.log(`## ${format.toUpperCase()}\n`);
  console.log('| Document | Operation | WebAssembly | Native | Native / WebAssembly (95% CI) | Pairs | Verdict |');
  console.log('|---|---|---:|---:|---:|---:|---|');
  for (const result of results.filter(result => result.format === format)) {
    const doc = result.doc.replaceAll('|', '\\|').replace(/[\r\n]/g, ' ');
    for (const [metric, summary] of Object.entries(result.metrics)) {
      const { unit, medianWasm, medianNative, pairedRounds, ratioNativeWasm, ci95, verdict } = summary;
      const wasm = medianWasm === null ? '—' : `${number(medianWasm)} ${unit}`;
      const native = medianNative === null ? '—' : `${number(medianNative)} ${unit}`;
      const ratio = ci95 === null ? number(ratioNativeWasm) : `${number(ratioNativeWasm)} (${ci95.map(number).join(' to ')})`;
      console.log(`| ${doc} | ${metrics[metric]} | ${wasm} | ${native} | ${ratio} | ${pairedRounds} | ${verdict} |`);
    }
  }
  console.log('');
}
if (errors.length) console.error(`${errors.length} sample errors are listed in ${output}`);
