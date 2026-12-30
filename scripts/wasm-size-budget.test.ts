import { describe, expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { brotliCompressSync, constants } from 'node:zlib';

const ROOT = resolve(import.meta.dir, '..');
// CI builds the modules before this file runs and sets this so a missing module fails.
const REQUIRED = process.env.BETTEROFFICE_REQUIRE_WASM === '1';

interface Budget {
  name: string;
  wasm: string;
  raw: number;
  /** Bytes at brotli quality 5. */
  br: number;
}

/** At most about 5 % above each module's size in the CI build (16 codegen units; the shipped build uses 1 and is smaller). */
const BUDGETS: Budget[] = [
  { name: 'docx edit', wasm: 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm', raw: 30_160_000, br: 8_750_000 },
  { name: 'docx parse', wasm: 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm', raw: 11_700_000, br: 3_550_000 },
  { name: 'docx query', wasm: 'packages/docx/src/wasm/generated/query/docx_query_bg.wasm', raw: 895_000, br: 275_000 },
  { name: 'docx opc', wasm: 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm', raw: 480_000, br: 195_000 },
  { name: 'docx preflight', wasm: 'packages/docx/src/wasm/generated/preflight/docx_preflight_bg.wasm', raw: 256_000, br: 98_000 },
];

function built(path: string): boolean {
  return REQUIRED || existsSync(resolve(ROOT, path));
}

describe('wasm size budgets', () => {
  for (const engine of BUDGETS) {
    test.skipIf(!built(engine.wasm))(`${engine.name} stays within its raw size budget`, () => {
      const bytes = readFileSync(resolve(ROOT, engine.wasm));
      expect(bytes.byteLength).toBeLessThanOrEqual(engine.raw);
    }, 30_000);

    test.skipIf(!built(engine.wasm))(`${engine.name} stays within its brotli size budget`, () => {
      const bytes = readFileSync(resolve(ROOT, engine.wasm));
      const wire = brotliCompressSync(bytes, {
        params: {
          [constants.BROTLI_PARAM_QUALITY]: 5,
          [constants.BROTLI_PARAM_SIZE_HINT]: bytes.byteLength,
        },
      });
      expect(wire.byteLength).toBeLessThanOrEqual(engine.br);
    }, 30_000);
  }
});
