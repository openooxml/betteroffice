import { checkDocx } from './samples/check-docx.ts';
import { checkPptx } from './samples/check-pptx.ts';
import { calculate, checkXlsx } from './samples/check-xlsx.ts';
import { compareParts, elementChanges, engineVersion, textDifferences } from './samples/compare.ts';
import { buildDocx, docxSamples } from './samples/docx.ts';
import { checkFormulas } from './samples/formulas.ts';
import { write } from './samples/package.ts';
import { buildPptx, pptxSamples } from './samples/pptx.ts';
import { buildXlsx, xlsxSamples } from './samples/xlsx.ts';

const root = new URL('..', import.meta.url).pathname;

interface Outcome {
  saved: Uint8Array;
  reopened: boolean;
  editFound: boolean;
  problem?: string;
  extra?: Record<string, unknown>;
}

console.debug = () => {};

const samples: Record<string, unknown>[] = [];
const failed: string[] = [];

async function record(
  format: 'pptx' | 'docx' | 'xlsx',
  sample: { id: string; title: string; description: string; edit: { label: string } },
  bytes: Uint8Array,
  check: () => Promise<Outcome>,
): Promise<void> {
  const file = `samples/${format}/${sample.id}.${format}`;
  write(`${root}public/${file}`, bytes);
  const { saved, reopened, editFound, problem, extra } = await check();
  const parts = compareParts(bytes, saved);
  samples.push({
    id: `${format}/${sample.id}`,
    format,
    file: `/${file}`,
    title: sample.title,
    description: sample.description,
    bytes: bytes.length,
    edit: sample.edit.label,
    ...parts,
    elementCountChanges: elementChanges(bytes, saved, parts.partsChanged),
    differences: textDifferences(bytes, saved, parts.partsChanged),
    reopened,
    editFound,
    ...extra,
    ...(problem ? { problem } : {}),
  });
  if (problem || !reopened || !editFound) failed.push(file);
  console.log(`${file}: ${parts.partsIdentical}/${parts.partsTotal} parts identical, edit found: ${editFound}${problem ? `, PROBLEM: ${problem}` : ''}`);
}

for (const sample of pptxSamples) {
  const bytes = buildPptx(sample);
  await record('pptx', sample, bytes, () => checkPptx(bytes, sample.edit));
}

for (const sample of docxSamples) {
  const bytes = buildDocx(sample);
  await record('docx', sample, bytes, () => checkDocx(bytes, sample.edit));
}

for (const sample of xlsxSamples) {
  const bytes = await buildXlsx(sample, calculate);
  await record('xlsx', sample, bytes, () => checkXlsx(bytes, sample.edit));
}

write(
  `${root}content/generated/samples.json`,
  `${JSON.stringify(
    {
      engine: Object.fromEntries(['pptx', 'docx', 'xlsx'].map((name) => [`@betteroffice/${name}`, engineVersion(name)])),
      samples,
    },
    null,
    2,
  )}\n`,
);

const formulas = await checkFormulas();
write(`${root}content/generated/formulas.json`, `${JSON.stringify(formulas, null, 2)}\n`);
const equal = formulas.examples.filter((example) => example.equal).length;
const calculated = formulas.categories.reduce((sum, category) => sum + category.functions.length, 0);
console.log(
  `formulas: ${calculated} functions calculated, ${formulas.notCalculated.length} not, ${equal} of ${formulas.examples.length} examples equal`,
);
if (failed.length) {
  console.error(`Not saved, reopened and found again: ${failed.join(', ')}`);
  process.exit(1);
}
