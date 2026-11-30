import { test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const addon = new URL('./target/betteroffice-docx-native-nesting-128.node', import.meta.url);
const required = process.env.BETTEROFFICE_REQUIRE_NESTING_128 === '1';

test.skipIf(!required && !existsSync(addon))('native depth-128 cases on Node and a default Node worker', () => {
  if (!existsSync(addon)) throw new Error(`Missing depth-128 addon: ${fileURLToPath(addon)}`);
  const script = fileURLToPath(new URL('./deepNesting.worker.mjs', import.meta.url));
  const result = spawnSync('node', [script, '128'], { encoding: 'utf8', timeout: 240_000 });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(result.stderr || `Node exited with ${result.signal}`);
}, 245_000);
