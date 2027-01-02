import { beforeAll, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { expectNestedGroups } from './__fixtures__/nestedGroups';
import { initWasm } from './loader';

beforeAll(async () => {
  await initWasm(readFileSync(new URL('./generated/pptx_wasm_bg.wasm', import.meta.url)));
}, 30_000);

test('groups nest as deep as the editor allows, and a deeper deck leaves the engine as it was', expectNestedGroups, 30_000);
