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

/**
 * At most about 5 % above each artifact's size in the CI build (`bun run build:wasm` on the
 * 16-codegen-unit default; xlsx builds with one codegen unit, as its publish build does). The docx modules have
 * their own budgets in `wasm-size-budget.test.ts`. Brotli quality 5 can jump by about 40 KB between
 * builds of nearly the same raw size, which the brotli budgets of xlsx and pptx leave room for.
 */
const BUDGETS: Budget[] = [
  { name: 'pptx', wasm: 'packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm', raw: 8_840_000, br: 2_910_000 },
  { name: 'pptx editor core', wasm: 'packages/pptx/src/wasm/generated/pptx_wasm_lean_bg.wasm', raw: 8_245_000, br: 2_750_000 },
  { name: 'pptx preflight', wasm: 'packages/pptx/src/wasm/generated/preflight/pptx_preflight_bg.wasm', raw: 179_000, br: 71_600 },
  { name: 'pptx metafile svg', wasm: 'packages/pptx/src/wasm/generated/metafile_svg_wasm_bg.wasm', raw: 318_000, br: 145_000 },
  { name: 'xlsx', wasm: 'packages/xlsx/src/wasm/generated/xlsx_wasm_bg.wasm', raw: 13_030_000, br: 4_335_000 },
  { name: 'xlsx lean', wasm: 'packages/xlsx/src/wasm/generated/xlsx_wasm_lean_bg.wasm', raw: 12_095_000, br: 4_082_000 },
  { name: 'xlsx preflight', wasm: 'packages/xlsx/src/wasm/generated/preflight/xlsx_preflight_bg.wasm', raw: 223_000, br: 94_700 },
  { name: 'vsdx', wasm: 'packages/vsdx/src/wasm/generated/vsdx_wasm_bg.wasm', raw: 4_525_000, br: 1_585_000 },
];

function built(path: string): boolean {
  return REQUIRED || existsSync(resolve(ROOT, path));
}

describe('wasm artifact size budgets', () => {
  for (const artifact of BUDGETS) {
    test.skipIf(!built(artifact.wasm))(`${artifact.name} stays within its raw size budget`, () => {
      const bytes = readFileSync(resolve(ROOT, artifact.wasm));
      expect(bytes.byteLength).toBeLessThanOrEqual(artifact.raw);
    }, 30_000);

    test.skipIf(!built(artifact.wasm))(`${artifact.name} stays within its brotli size budget`, () => {
      const bytes = readFileSync(resolve(ROOT, artifact.wasm));
      const wire = brotliCompressSync(bytes, {
        params: {
          [constants.BROTLI_PARAM_QUALITY]: 5,
          [constants.BROTLI_PARAM_SIZE_HINT]: bytes.byteLength,
        },
      });
      expect(wire.byteLength).toBeLessThanOrEqual(artifact.br);
    }, 30_000);
  }
});
