import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import initWasm, * as wasm from './generated/pptx_wasm.js';

const font = new Uint8Array(readFileSync(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const deck = new Uint8Array(readFileSync(new URL('../../../../apps/demo/public/betteroffice-demo.pptx', import.meta.url)));

beforeAll(async () => {
  await initWasm({ module_or_path: readFileSync(new URL('./generated/pptx_wasm_bg.wasm', import.meta.url)) });
}, 30_000);

test('wasm renderer exports slides as vector PDF', () => {
  const doc = wasm.PptxDocument.openCollaborative(deck, 42);
  const renderer = new wasm.PptxRenderer();
  try {
    for (const family of ['Calibri', 'Liberation Sans', 'Arial']) {
      renderer.registerFont(family, false, false, font);
    }
    const pdf = renderer.exportPdf(doc, JSON.stringify({ slides: [0], title: 'Wasm smoke' }));
    expect(String.fromCharCode(...pdf.bytes.slice(0, 5))).toBe('%PDF-');
    expect(pdf.bytes.length).toBeGreaterThan(1000);
    expect(pdf.warnings).toEqual([]);
    let refusal = '';
    try {
      renderer.exportPdf(doc, '{"slides":[]}');
    } catch (error) {
      refusal = String(error);
    }
    expect(refusal).toContain('pdf-invalid');
  } finally {
    renderer.free();
    doc.free();
  }
});
