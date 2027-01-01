import { describe, expect, test } from 'bun:test';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const ROOT = resolve(import.meta.dir, '..');
// CI builds the modules before this file runs and sets this so a missing module fails.
const REQUIRED = process.env.BETTEROFFICE_REQUIRE_WASM === '1';

const ENGINES = [
  'packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm',
  'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm',
  'packages/docx/src/wasm/generated/query/docx_query_bg.wasm',
  'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm',
  'packages/docx/src/wasm/generated/preflight/docx_preflight_bg.wasm',
  'packages/xlsx/src/wasm/generated/xlsx_wasm_bg.wasm',
  'packages/xlsx/src/wasm/generated/xlsx_wasm_lean_bg.wasm',
  'packages/xlsx/src/wasm/generated/preflight/xlsx_preflight_bg.wasm',
  'packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm',
  'packages/pptx/src/wasm/generated/pptx_wasm_lean_bg.wasm',
  'packages/pptx/src/wasm/generated/preflight/pptx_preflight_bg.wasm',
  'packages/pptx/src/wasm/generated/metafile_svg_wasm_bg.wasm',
  'packages/vsdx/src/wasm/generated/vsdx_wasm_bg.wasm',
  'packages/fonts/dist/decoder/fontpack.wasm',
];

/** The features a module says it uses. */
function features(path: string): string[] {
  const module = new WebAssembly.Module(readFileSync(resolve(ROOT, path)));
  const [section] = WebAssembly.Module.customSections(module, 'target_features');
  if (!section) return [];
  const bytes = new Uint8Array(section);
  const names: string[] = [];
  // A count, then for each feature a sign (+ used, - not allowed), a length and a name, all below 128.
  for (let at = 1; at < bytes.length; at += 2 + bytes[at + 1]!) {
    expect(bytes[at + 1]).toBeLessThan(128);
    const name = new TextDecoder().decode(bytes.subarray(at + 2, at + 2 + bytes[at + 1]!));
    if (bytes[at] === 0x2b) names.push(name);
  }
  expect(bytes[0]).toBeLessThan(128);
  return names;
}

describe('SIMD in the shipped modules', () => {
  for (const engine of ENGINES) {
    test.skipIf(!REQUIRED && !existsSync(resolve(ROOT, engine)))(`${engine} has SIMD that every supported browser runs`, () => {
      expect(features(engine)).toContain('simd128');
      expect(features(engine)).not.toContain('relaxed-simd');
    }, 30_000);
  }
});
