import { execFileSync } from 'node:child_process';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fixture } from '../../agents/test/fixture';

const engine = process.argv[2] ?? 'auto';
if (!['auto', 'native', 'wasm'].includes(engine)) throw new Error('Choose auto, native, or wasm.');
const directory = await mkdtemp(join(tmpdir(), 'betteroffice-cli-startup-'));
try {
  const file = join(directory, 'small.docx');
  await writeFile(file, await fixture());
  const cli = resolve(import.meta.dir, '../dist/cli.js');
  const timings = Array.from({ length: 10 }, () => {
    const start = performance.now();
    execFileSync('node', [cli, 'outline', file, '--engine', engine, '--quiet'], { stdio: ['ignore', 'ignore', 'inherit'] });
    return performance.now() - start;
  }).sort((a, b) => a - b);
  const median = (timings[4] + timings[5]) / 2;
  console.log(`${engine} median ${median.toFixed(1)} ms`);
} finally {
  await rm(directory, { recursive: true, force: true });
}
