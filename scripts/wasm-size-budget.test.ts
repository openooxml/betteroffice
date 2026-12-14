import { describe, expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { brotliCompressSync, constants } from 'node:zlib';

const ROOT = resolve(import.meta.dir, '..');
const MIB = 1024 * 1024;
// CI builds the modules before this file runs and sets this so a missing module fails.
const REQUIRED = process.env.BETTEROFFICE_REQUIRE_WASM === '1';

interface Budget {
  name: string;
  wasm: string;
  /** Bytes the build emits, before any transport encoding. */
  raw: number;
  /** Bytes on the wire at brotli quality 5, the quality a CDN serves a large asset at. */
  br: number;
}

/**
 * Ceilings for the docx engine modules, measured on the artifacts
 * `bun run build:docx-wasm` emits (`wasm-bindgen`, before `wasm-opt`), rounded up
 * to give ~5 % headroom over their size at the time of writing. Crossing one is
 * a decision, not an accident: lower a budget in the change that shrinks a
 * module, raise it in the change that grows one, and say what grew and why.
 *
 * `docx_edit` carries the weight: 24.8 MiB raw / 7.2 MiB brotli, the largest
 * asset the editor ships, and the first frame of an opened document waits for it
 * (see #3253 and the pass dispatch in
 * `packages/docx-react/src/components/DocxEditor/hooks/useLayoutPipeline.ts`).
 * Its render-only counterpart, `docx_parse`, is 9.9 MiB / 3.1 MiB.
 */
const BUDGETS: Budget[] = [
  { name: 'docx edit', wasm: 'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm', raw: 26 * MIB, br: 7.6 * MIB },
  { name: 'docx parse', wasm: 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm', raw: 10.5 * MIB, br: 3.25 * MIB },
  { name: 'docx query', wasm: 'packages/docx/src/wasm/generated/query/docx_query_bg.wasm', raw: 0.75 * MIB, br: 0.25 * MIB },
  { name: 'docx opc', wasm: 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm', raw: 0.45 * MIB, br: 0.19 * MIB },
  { name: 'docx preflight', wasm: 'packages/docx/src/wasm/generated/preflight/docx_preflight_bg.wasm', raw: 0.42 * MIB, br: 0.22 * MIB },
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

    test.skipIf(!built(engine.wasm))(`${engine.name} stays within its brotli budget at CDN quality`, () => {
      const bytes = readFileSync(resolve(ROOT, engine.wasm));
      const wire = brotliCompressSync(bytes, {
        params: {
          // Quality 5, not the 11 of a release artifact: a CDN serves large
          // assets here, and q11 costs minutes on a module this size.
          [constants.BROTLI_PARAM_QUALITY]: 5,
          [constants.BROTLI_PARAM_SIZE_HINT]: bytes.byteLength,
        },
      });
      expect(wire.byteLength).toBeLessThanOrEqual(engine.br);
    }, 30_000);
  }
});
