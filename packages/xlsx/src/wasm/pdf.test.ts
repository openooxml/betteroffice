/**
 * The wasm workbook exports the same PDF report shape as the native binding.
 */

import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { initWasm, openWorkbook } from './loader';

const FIXTURE = resolve(import.meta.dir, '../../test-fixtures/sample.xlsx');
const WASM = resolve(import.meta.dir, './generated/xlsx_wasm_bg.wasm');

describe('wasm PDF export', () => {
  beforeAll(() => initWasm(new Uint8Array(readFileSync(WASM))));

  it('prints a worksheet to a PDF with page sources and warnings', async () => {
    const handle = openWorkbook(new Uint8Array(readFileSync(FIXTURE)));
    try {
      const result = await handle.exportPdf!(JSON.stringify({ sheets: [0] }));
      expect(new TextDecoder().decode(result.bytes.slice(0, 5))).toBe('%PDF-');
      expect(result.bytes.length).toBeGreaterThan(1000);
      expect(result.pageSources.length).toBeGreaterThan(0);
      expect(result.pageSources[0]).toEqual({ sheet: 0, page: 0 });
      expect(Array.isArray(result.warnings)).toBe(true);
    } finally {
      handle.dispose();
    }
  });

  it('refuses malformed or unknown options with pdf-invalid', async () => {
    const handle = openWorkbook(new Uint8Array(readFileSync(FIXTURE)));
    try {
      for (const options of ['{', '{"bogus":true}', '[]']) {
        const refusal = await handle
          .exportPdf!(options)
          .then(() => undefined, (error: unknown) => String(error));
        expect(refusal).toContain('pdf-invalid');
      }
    } finally {
      handle.dispose();
    }
  });
});
